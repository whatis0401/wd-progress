import { useState, useEffect, useRef, useCallback } from "react";

// ─── Apps Script API ──────────────────────────────────────────
const GAS_URL = "https://script.google.com/macros/s/AKfycbwsiomxJ5rB8dVRciy8OGmU6b0R6dunX8mnXWDwgzhVgwytTu6mOu6DbeBVYC7CRc2tTw/exec";
// ─── 身分驗證 ─────────────────────────────────────────────────
// 通行碼只存在使用者裝置與 Apps Script 指令碼屬性，原始碼不含任何密碼
const KEY_STORE="wd_team_key";
let memKey="";
const getKey=()=>{try{return localStorage.getItem(KEY_STORE)||memKey;}catch(e){return memKey;}};
const setKey=k=>{memKey=k;try{if(k)localStorage.setItem(KEY_STORE,k);else localStorage.removeItem(KEY_STORE);}catch(e){}};
const AUTH_TEXT={AUTH_REQUIRED:"需要團隊通行碼",AUTH_FAILED:"團隊通行碼不正確",SERVER_NOT_CONFIGURED:"後端尚未完成密碼設定"};
class AuthError extends Error{constructor(code){super(AUTH_TEXT[code]);this.code=code;}}
let authListener=null;
let backendCache=null; // {at, promise}

const postGas=body=>gasFetch(GAS_URL,{method:"POST",headers:{"Content-Type":"text/plain"},body:JSON.stringify(body)});
// 後端是否支援驗證。舊版後端會把這個請求當成一般讀取，因此不會產生任何寫入
function backendHasAuth(){
  const c=backendCache;
  if(c&&(c.value===true||Date.now()-c.at<60000))return c.promise;
  const entry={at:Date.now(),value:null};
  entry.promise=gasFetch(`${GAS_URL}?action=authStatus&sheet=Members&_=${Date.now()}`,{cache:"no-store"})
    .then(r=>(entry.value=!!(r&&r.wdAuth===1)))
    .catch(e=>{if(backendCache===entry)backendCache=null;throw e;});
  backendCache=entry;
  return entry.promise;
}
const authCode=res=>res&&res.success===false&&AUTH_TEXT[res.error]?res.error:"";
function rejectAuth(code){if(authListener)authListener(code);throw new AuthError(code);}
// 所有後端請求的單一入口：新版後端附帶通行碼，舊版後端維持原格式
async function gasCall(body,legacyGetUrl){
  for(let attempt=0;;attempt++){
    const secured=await backendHasAuth();
    const res=secured?await postGas({...body,key:getKey()})
      :legacyGetUrl?await gasFetch(legacyGetUrl,{cache:"no-store"}):await postGas(body);
    const code=authCode(res);
    if(!code)return res;
    if(!secured&&attempt===0){backendCache=null;continue;} // 後端剛升級，重新偵測
    rejectAuth(code);
  }
}

async function uploadImage(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=async(e)=>{
      try{
        const base64=e.target.result.split(",")[1];
        const mimeType=file.type;
        const fileName=`wd_${Date.now()}_${file.name}`;
        resolve(await gasCall({action:"uploadImage",base64,fileName,mimeType}));
      }catch(err){reject(err);}
    };
    reader.readAsDataURL(file);
  });
}

async function deleteImage(fileId){
  try{
    await gasCall({action:"deleteImage",fileId});
  }catch(e){
    // 即使 Drive 刪除失敗，也不影響資料庫記錄移除
    console.warn("Drive delete failed:",e);
  }
}

async function gasFetch(url,options){
  const ctrl=new AbortController(),timer=setTimeout(()=>ctrl.abort(),90000);
  try{
    const r=await fetch(url,{...options,signal:ctrl.signal});
    if(!r.ok)throw new Error(`連線失敗（${r.status}）`);
    const text=await r.text();
    try{return JSON.parse(text);}catch(e){throw new Error("Apps Script 回傳格式錯誤");}
  }catch(e){
    if(e.name==="AbortError")throw new Error("連線逾時");
    throw e;
  }finally{clearTimeout(timer);}
}
async function sheetGet(s){return gasCall({action:"read",readSheet:s},`${GAS_URL}?sheet=${encodeURIComponent(s)}&_=${Date.now()}`);}
async function sheetPut(s,v){
  const res=await gasCall({sheet:s,values:v});
  if(res&&(res.success===false||res.error))throw new Error(String(res.error||"寫入失敗"));
  return res;
}
// strict=false 時，選用工作表讀取失敗只略過（不會以空白覆蓋）
async function readSheets(names,strict){
  const out={};
  await Promise.all(names.map(async s=>{
    try{out[s]=checkSheet(s,await sheetGet(s));}
    catch(e){if(strict||e instanceof AuthError||!OPTIONAL_SHEETS.includes(s))throw e;console.warn(e);}
  }));
  return out;
}

// ─── 資料轉換 ─────────────────────────────────────────────────
const sliceDate = s => s ? s.toString().slice(0,10) : "";
const toId = v => Number.isFinite(Number(v)) ? Number(v) : String(v);

function rowsToProjects(pRows,tRows,rRows){
  const tasks=rowsToTasks(tRows), repairs=rowsToRepairs(rRows);
  return pRows.slice(1).filter(r=>r[0]).map(r=>({
    id:r[0]||"", name:r[1]||"", type:r[2]||"室內", status:r[3]||"規劃中",
    client:r[4]||"", clientDetail:r[9]||"",
    start:sliceDate(r[5]), end:sliceDate(r[6]),
    members:r[7]?r[7].split(",").map(s=>s.trim()):[],
    archived:r[8]==="TRUE"||r[8]===true,
    milestones:r[10]?(() =>{try{return JSON.parse(r[10]);}catch(e){return{design:defaultDesignMS(),construction:defaultConstructionMS()};}})():{design:defaultDesignMS(),construction:defaultConstructionMS()},
    template:r[11]||"",
    tasks:tasks.filter(t=>t.projectId===r[0]),
    repairs:repairs.filter(rep=>rep.projectId===r[0]),
  }));
}
function rowsToTasks(rows){
  // 自動偵測欄位格式：第一列是 header
  const header=rows[0]||[];
  const ownerIdx=header.findIndex(h=>h==="owners"||h==="owner"); // 相容新舊格式
  const imagesIdx=header.findIndex(h=>h==="images");

  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]), projectId:r[1]||"", name:r[2]||"",
    // 相容：owner 舊格式（單一字串）或 owners 新格式（逗號分隔）
    owners:r[ownerIdx>=0?ownerIdx:3]?r[ownerIdx>=0?ownerIdx:3].split(",").map(s=>s.trim()).filter(Boolean):[],
    due:sliceDate(r[4]), done:r[5]==="TRUE"||r[5]===true, note:r[6]||"",
    category:r[7]||"設計",
    subtasks:r[8]?(() => { try { const p=JSON.parse(r[8]); return Array.isArray(p)?p:[]; } catch(e){ return []; } })():[],
    updatedAt:r[9]||"",
    images:imagesIdx>=0&&r[imagesIdx]?(() => { try { const p=JSON.parse(r[imagesIdx]); return Array.isArray(p)?p:[]; } catch(e){ return []; } })():[],
  }));
}
function rowsToRepairs(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]), projectId:r[1]||"", desc:r[2]||"", status:r[3]||"待安排", note:r[4]||"",
    assignedDate:sliceDate(r[5]), owner:r[6]||"",
  }));
}
function rowsToMembers(rows){return rows.slice(1).filter(r=>r[0]&&(r[1]==="TRUE"||r[1]===true)).map(r=>r[0]);}
function rowsToTemplates(rows){return rows.slice(1).filter(r=>r[0]).map(r=>({name:r[0],tasks:r[1]?(() =>{try{const p=JSON.parse(r[1]);return Array.isArray(p)?p:[];}catch(e){return[];}})():[]}));}

function projectsToRows(projects){
  const h=["id","name","type","status","client","start","end","members","archived","clientDetail","milestones","template"];
  return[h,...projects.map(p=>[p.id,p.name,p.type,p.status,p.client||"",p.start,p.end,(p.members||[]).join(","),p.archived?"TRUE":"FALSE",p.clientDetail||"",JSON.stringify(p.milestones||{}),p.template||""])];
}
function tasksToRows(projects){
  const h=["id","projectId","name","owners","due","done","note","category","subtasks","updatedAt","images"];
  return[h,...projects.flatMap(p=>p.tasks.map(t=>[t.id,p.id,t.name,(t.owners||[]).join(","),t.due||"",t.done?"TRUE":"FALSE",t.note||"",t.category||"設計",JSON.stringify(t.subtasks||[]),t.updatedAt||"",JSON.stringify(t.images||[])]))];
}
function repairsToRows(projects){
  const h=["id","projectId","desc","status","note","assignedDate","owner"];
  return[h,...projects.flatMap(p=>(p.repairs||[]).map(r=>[r.id,p.id,r.desc,r.status,r.note||"",r.assignedDate||"",r.owner||""]))];
}
function rowsToCustomRepairs(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({id:toId(r[0]),desc:r[1]||"",status:r[2]||"待安排",note:r[3]||"",assignedDate:r[4]||"",owner:r[5]||"",customProjectName:r[6]||""}));
}
function rowsToAdminTasks(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]),name:r[1]||"",
    owners:r[2]?r[2].split(",").map(s=>s.trim()).filter(Boolean):[],
    due:sliceDate(r[3]),done:r[4]==="TRUE"||r[4]===true,
    note:r[5]||"",updatedAt:r[6]||"",
  }));
}
function customRepairsToRows(list){
  return[["id","desc","status","note","assignedDate","owner","customProjectName"],...list.map(r=>[r.id,r.desc,r.status,r.note||"",r.assignedDate||"",r.owner||"",r.customProjectName||""])];
}
function adminTasksToRows(list){
  return[["id","name","owners","due","done","note","updatedAt"],...list.map(t=>[t.id,t.name,(t.owners||[]).join(","),t.due||"",t.done?"TRUE":"FALSE",t.note||"",t.updatedAt||""])];
}
function membersToRows(members){return[["name","active"],...members.map(m=>[m,"TRUE"])];}
function templatesToRows(templates){return[["name","tasks"],...templates.map(t=>[t.name,JSON.stringify(t.tasks)])];}

// ─── 預設里程碑 ───────────────────────────────────────────────
function defaultDesignMS(){return[{id:1,label:"簽約",done:false},{id:2,label:"初步設計完成",done:false},{id:3,label:"細部設計完成",done:false},{id:4,label:"總體設計完成",done:false}];}
function defaultConstructionMS(){return[{id:1,label:"簽約",done:false},{id:2,label:"基礎工程進場",done:false},{id:3,label:"結構工程進場",done:false},{id:4,label:"細部工程進場",done:false},{id:5,label:"完工",done:false}];}

// ═══ 同步引擎（開始）════════════════════════════════════════════
// 原則：只把「我實際改過的內容」套用到 Google Sheets 最新資料上，未改過的儲存格一律保留遠端原值。
//   base = 最後一次確認的工作表內容；mine = 目前畫面；theirs = 寫入前重新讀取的最新資料
const SHEET_HEADERS={
  Projects:["id","name","type","status","client","start","end","members","archived","clientDetail","milestones","template"],
  Tasks:["id","projectId","name","owners","due","done","note","category","subtasks","updatedAt","images"],
  Repairs:["id","projectId","desc","status","note","assignedDate","owner"],
  Members:["name","active"],
  Templates:["name","tasks"],
  CustomRepairs:["id","desc","status","note","assignedDate","owner","customProjectName"],
  AdminTasks:["id","name","owners","due","done","note","updatedAt"],
};
const ALL_SHEETS=Object.keys(SHEET_HEADERS);
const CASE_SHEETS=["Projects","Tasks","Repairs"]; // 案件相關工作表需一起讀取
const OPTIONAL_SHEETS=["Templates","CustomRepairs","AdminTasks"];
const SHEET_KEYS={Projects:["id"],Tasks:["projectId","id"],Repairs:["projectId","id"],Members:["name"],Templates:["name"],CustomRepairs:["id"],AdminTasks:["id"]};
const SHEET_REQUIRED={Projects:["id","name"],Tasks:["id","projectId","name"],Repairs:["id","projectId"],Members:["name"],Templates:["name"],CustomRepairs:["id"],AdminTasks:["id"]};
const JSON_COLS=["milestones","subtasks","images","tasks"];
const SET_COLS=["members","owners"];

const cellStr=v=>v===null||v===undefined?"":String(v);
const normId=v=>{const s=cellStr(v).trim();return s!==""&&Number.isFinite(Number(s))?String(Number(s)):s;};
const colAt=(header,col)=>{const i=header.indexOf(col);return i>=0?i:(col==="owners"?header.indexOf("owner"):-1);};
const stable=v=>JSON.stringify(v,(k,x)=>x&&typeof x==="object"&&!Array.isArray(x)?Object.keys(x).sort().reduce((o,key)=>{o[key]=x[key];return o;},{}):x);
const same=(a,b)=>stable(a)===stable(b);
function readJson(s){if(cellStr(s).trim()==="")return{ok:true,value:undefined};try{return{ok:true,value:JSON.parse(s)};}catch(e){return{ok:false};}}
function normCell(col,v){
  if(JSON_COLS.includes(col)){const j=readJson(v);return j.ok?stable(j.value)||"":cellStr(v);}
  if(SET_COLS.includes(col))return cellStr(v).split(",").map(s=>s.trim()).filter(Boolean).sort().join(",");
  return cellStr(v);
}

// 依表頭名稱整理欄位順序（缺少的欄位補空字串）
function alignRows(sheet,rows){
  const cols=SHEET_HEADERS[sheet];
  if(!rows||!rows.length)return[cols];
  const header=rows[0].map(cellStr);
  const idx=cols.map((c,i)=>{const j=colAt(header,c);return j>=0?j:(header[i]===""?i:-1);});
  return[cols,...rows.slice(1).map(r=>idx.map(j=>j>=0?(r[j]??""):""))];
}
// 驗證讀取結果；格式不符時中止，避免以錯誤資料覆寫工作表
function checkSheet(sheet,rows){
  if(!Array.isArray(rows)||!rows.every(Array.isArray))throw new Error(`${sheet} 讀取結果格式錯誤`);
  const empty=!rows.length||(rows.length===1&&rows[0].every(c=>cellStr(c)===""));
  if(empty){if(OPTIONAL_SHEETS.includes(sheet))return[];throw new Error(`${sheet} 讀取結果為空白`);}
  const original=rows[0].map(cellStr);
  // 空白表頭依欄位位置補上名稱，讓讀取與寫入對應到同一欄
  const header=original.map((c,i)=>{const name=SHEET_HEADERS[sheet][i];return c===""&&name&&!original.includes(name)?name:c;});
  if(!SHEET_REQUIRED[sheet].every(c=>header.includes(c)))throw new Error(`${sheet} 讀取結果欄位不符`);
  return[header,...rows.slice(1)];
}
const dataCount=rows=>(rows||[]).slice(1).filter(r=>cellStr(r[0])!=="").length;
// 僅檢查核心工作表；修繕、行政任務等筆數少，全部刪除屬正常操作
const GUARDED_SHEETS=["Projects","Tasks","Members"];
function isShrunk(sheet,before,after){const a=dataCount(before),b=dataCount(after);return GUARDED_SHEETS.includes(sheet)&&((a>=3&&b===0)||(a>=6&&b<a/2));}

function indexRows(sheet,rows){
  const header=(rows&&rows[0]?rows[0]:SHEET_HEADERS[sheet]).map(cellStr);
  const map=new Map(),seen={};
  (rows||[]).slice(1).forEach(r=>{
    if(cellStr(r[0])==="")return;
    const obj={};SHEET_HEADERS[sheet].forEach(c=>{const i=colAt(header,c);obj[c]=i>=0?cellStr(r[i]):"";});
    let key=SHEET_KEYS[sheet].map(c=>c==="id"?normId(obj[c]):obj[c]).join("\u0001");
    seen[key]=(seen[key]||0)+1;if(seen[key]>1)key+=`\u0001#${seen[key]}`;
    map.set(key,{obj,row:r});
  });
  return{header,map};
}
const rowSame=(a,b)=>Object.keys(a).every(c=>c==="updatedAt"||normCell(c,a[c])===normCell(c,b[c]));

// 子任務、圖片、里程碑等巢狀資料的三方合併（依 id 比對）
const itemId=x=>x&&typeof x==="object"?(x.id??x.fileId):undefined;
const isIdList=v=>Array.isArray(v)&&v.every(x=>itemId(x)!==undefined);
const isPlain=v=>!!v&&typeof v==="object"&&!Array.isArray(v);
function merge3(base,mine,theirs,prefer){
  if(same(mine,base))return{value:theirs,conflict:false};
  if(same(theirs,base)||same(mine,theirs))return{value:mine,conflict:false};
  const pick={value:prefer==="mine"?mine:theirs,conflict:true};
  const asList=v=>v===undefined?[]:v;
  if([base,mine,theirs].every(v=>isIdList(asList(v)))){
    const toMap=v=>new Map(asList(v).map(x=>[String(itemId(x)),x]));
    const B=toMap(base),M=toMap(mine),T=toMap(theirs),out=new Map();let conflict=false;
    new Set([...T.keys(),...M.keys()]).forEach(k=>{
      const r=merge3(B.get(k),M.get(k),T.get(k),prefer);
      conflict=conflict||r.conflict;if(r.value!==undefined)out.set(k,r.value);
    });
    let order=[...T.keys()].filter(k=>out.has(k));
    const seqB=[...B.keys()].filter(k=>M.has(k)),seqM=[...M.keys()].filter(k=>B.has(k));
    if(!same(seqB,seqM)){const moved=[...M.keys()].filter(k=>order.includes(k));let n=0;order=order.map(k=>M.has(k)?moved[n++]:k);}
    [...M.keys()].forEach(k=>{if(out.has(k)&&!order.includes(k))order.push(k);});
    return{value:order.map(k=>out.get(k)),conflict};
  }
  if(isPlain(mine)&&isPlain(theirs)&&(base===undefined||isPlain(base))){
    const out={};let conflict=false;
    new Set([...Object.keys(theirs),...Object.keys(mine)]).forEach(k=>{
      const r=merge3(base?.[k],mine[k],theirs[k],prefer);
      conflict=conflict||r.conflict;if(r.value!==undefined)out[k]=r.value;
    });
    return{value:out,conflict};
  }
  return pick;
}

const changedCols=(a,b)=>Object.keys(b).filter(c=>c!=="updatedAt"&&normCell(c,a[c])!==normCell(c,b[c]));
function orderChanged(o,m){
  const a=[...o.map.keys()].filter(k=>m.map.has(k)),b=[...m.map.keys()].filter(k=>o.map.has(k));
  return a.some((k,i)=>k!==b[i]);
}
function isSheetDirty(sheet,orig,mine){
  const o=indexRows(sheet,orig),m=indexRows(sheet,mine);
  if(o.map.size!==m.map.size)return true;
  for(const[k,v]of m.map){const p=o.map.get(k);if(!p||changedCols(p.obj,v.obj).length)return true;}
  return orderChanged(o,m);
}
const dirtySheets=(orig,mine)=>ALL_SHEETS.filter(s=>isSheetDirty(s,orig[s],mine[s]));

// 單一工作表合併：回傳要寫回的內容（以最新原始資料 raw 為底）與衝突清單
function mergeSheet(sheet,orig,mine,theirs,raw){
  const o=indexRows(sheet,orig),m=indexRows(sheet,mine),t=indexRows(sheet,theirs);
  const src=raw&&raw.length?raw:[SHEET_HEADERS[sheet]];
  const rawIdx=indexRows(sheet,src);
  const header=src[0].map(cellStr);
  const rows=src.slice(1).map(r=>[...r]);
  const rowOf=new Map([...rawIdx.map].map(([k,v])=>[k,rows[src.indexOf(v.row)-1]]));
  const removed=new Set(),conflicts=[];
  const setCell=(row,col,val)=>{
    let i=colAt(header,col);
    if(i<0){header.push(col);i=header.length-1;}
    while(row.length<header.length)row.push("");
    row[i]=val;
  };
  const append=(key,obj)=>{const row=header.map(()=>"");SHEET_HEADERS[sheet].forEach(c=>setCell(row,c,obj[c]));rows.push(row);rowOf.set(key,row);};
  new Set([...o.map.keys(),...m.map.keys()]).forEach(key=>{
    const O=o.map.get(key)?.obj,M=m.map.get(key)?.obj,T=t.map.get(key)?.obj;
    const add=(type,extra)=>conflicts.push({sheet,key,type,orig:O,mine:M,theirs:T,...extra});
    if(O&&!M){ // 我刪除
      if(!T)return;
      if(rowSame(O,T))removed.add(rowOf.get(key));else add("deletedByMe");
    }else if(!O){ // 我新增
      if(!T){const row=rowOf.get(key);if(row)SHEET_HEADERS[sheet].forEach(c=>setCell(row,c,M[c]));else append(key,M);}
      else if(!rowSame(M,T))add("exists");
    }else{ // 我修改
      const cols=changedCols(O,M);
      if(!cols.length)return;
      const row=rowOf.get(key);
      if(!T||!row){add("deletedByThem");return;}
      const clash=[];let applied=false;
      cols.forEach(c=>{
        if(normCell(c,M[c])===normCell(c,T[c]))return;
        const rawVal=row[colAt(header,c)];
        if(JSON_COLS.includes(c)){
          if(!readJson(rawVal).ok){add("broken",{cols:[c]});return;}
          const[b,mi,th]=[O[c],M[c],T[c]].map(v=>readJson(v).value);
          const keep=merge3(b,mi,th,"theirs");
          if(!same(keep.value,th)){setCell(row,c,JSON.stringify(keep.value));applied=true;}
          if(keep.conflict)clash.push(c);
        }else if(normCell(c,T[c])===normCell(c,O[c])){setCell(row,c,M[c]);applied=true;}
        else clash.push(c);
      });
      if(applied&&SHEET_HEADERS[sheet].includes("updatedAt"))setCell(row,"updatedAt",M.updatedAt>T.updatedAt?M.updatedAt:T.updatedAt);
      if(clash.length)add("field",{cols:clash});
    }
  });
  let out=rows.filter(r=>!removed.has(r));
  if(orderChanged(o,m)){ // 套用我的拖曳排序
    const wanted=[...m.map.keys()].map(k=>rowOf.get(k)).filter(r=>r&&!removed.has(r));
    const slots=new Set(wanted);let n=0;
    out=out.map(r=>slots.has(r)?wanted[n++]:r);
  }
  return{rows:[header,...out.map(r=>{const c=[...r];while(c.length<header.length)c.push("");return c;})],conflicts};
}

const caseId=(sheet,obj)=>sheet==="Projects"?obj.id:obj.projectId;
function caseRows(tables,pid){
  const out={};
  CASE_SHEETS.forEach(s=>{out[s]=[...indexRows(s,tables[s]).map].filter(([,v])=>caseId(s,v.obj)===pid);});
  return out;
}
function replaceCase(tables,pid,source){
  CASE_SHEETS.forEach(s=>{
    const keep=(tables[s]||[SHEET_HEADERS[s]]).slice(1).filter(r=>cellStr(r[s==="Projects"?0:1])!==pid);
    const add=source?(source[s]||[]).slice(1).filter(r=>cellStr(r[s==="Projects"?0:1])===pid):[];
    tables[s]=[SHEET_HEADERS[s],...keep,...add];
  });
}
// 案件層級衝突：整案處理，避免只刪掉或只寫入一部分
function guardCases(orig,mine,theirs){
  const adj={...mine},conflicts=[];
  const ids=t=>new Set([...indexRows("Projects",t.Projects).map.values()].map(v=>v.obj.id));
  const O=ids(orig),M=ids(mine),T=ids(theirs);
  const touched=(from,to,pid)=>CASE_SHEETS.some(s=>{
    const a=new Map(caseRows(from,pid)[s]);
    return caseRows(to,pid)[s].some(([k,v])=>!a.has(k)||!rowSame(a.get(k).obj,v.obj));
  });
  const pack=(tables,pid)=>{const t={};replaceCase(t,pid,tables);return t;};
  const projectOf=(tables,pid)=>[...indexRows("Projects",tables.Projects).map.values()].find(v=>v.obj.id===pid)?.obj;
  const nameOf=(tables,pid)=>projectOf(tables,pid)?.name||pid;
  new Set([...O,...M]).forEach(pid=>{
    if(O.has(pid)&&!M.has(pid)&&T.has(pid)&&touched(orig,theirs,pid)){
      replaceCase(adj,pid,orig);
      conflicts.push({sheet:"Projects",type:"caseDeleteBlocked",pid,name:nameOf(theirs,pid)});
    }else if(O.has(pid)&&M.has(pid)&&!T.has(pid)&&(touched(orig,mine,pid))){
      conflicts.push({sheet:"Projects",type:"caseGone",pid,name:nameOf(mine,pid),pack:pack(mine,pid)});
      replaceCase(adj,pid,orig);
    }else if(!O.has(pid)&&M.has(pid)&&T.has(pid)&&!rowSame(projectOf(mine,pid),projectOf(theirs,pid))){
      conflicts.push({sheet:"Projects",type:"caseIdTaken",pid,name:nameOf(mine,pid),pack:pack(mine,pid)});
      replaceCase(adj,pid,null);
    }
  });
  return{adj,conflicts};
}
function planMerge(sheets,orig,mine,theirs,raw){
  const hasCases=sheets.some(s=>CASE_SHEETS.includes(s));
  const{adj,conflicts}=hasCases?guardCases(orig,mine,theirs):{adj:mine,conflicts:[]};
  const rows={},all=[...conflicts];
  sheets.forEach(s=>{const r=mergeSheet(s,orig[s],adj[s],theirs[s],raw[s]);rows[s]=r.rows;all.push(...r.conflicts);});
  return{rows,conflicts:all};
}

// 使用者在衝突視窗選擇「保留我的版本」時，套用到目前畫面
function applyMine(tables,c,now){
  const next={...tables};
  if(c.type==="caseDeleteBlocked"){replaceCase(next,c.pid,null);return next;}
  if(c.type==="caseGone"){replaceCase(next,c.pid,c.pack);return next;}
  if(c.type==="caseIdTaken"){
    const used=new Set([...indexRows("Projects",tables.Projects).map.values()].map(v=>v.obj.id));
    let id=c.pid;
    while(used.has(id))id=/\d+$/.test(id)?id.replace(/\d+$/,n=>String(Number(n)+1).padStart(n.length,"0")):`${id}-2`;
    CASE_SHEETS.forEach(s=>{
      const col=s==="Projects"?0:1;
      const moved=c.pack[s].slice(1).map(r=>r.map((v,i)=>i===col?id:v));
      next[s]=[...(next[s]||[SHEET_HEADERS[s]]),...moved];
    });
    return next;
  }
  const s=c.sheet,cols=SHEET_HEADERS[s];
  const list=[...indexRows(s,tables[s]).map];
  const objToRow=obj=>cols.map(col=>obj[col]??"");
  let rows=list.map(([,v])=>v.row);
  const at=list.findIndex(([k])=>k===c.key);
  if(c.type==="deletedByMe"){if(at>=0)rows.splice(at,1);}
  else if(c.type==="deletedByThem"){if(at<0)rows.push(objToRow(c.mine));}
  else if(c.type==="field"||c.type==="exists"){
    if(at<0)rows.push(objToRow(c.mine));
    else{
      const current=list[at][1].obj,values={};
      (c.type==="field"?c.cols:cols).forEach(col=>{
        // 巢狀資料只覆蓋衝突項目，保留對方新增的其他內容
        values[col]=c.type==="field"&&JSON_COLS.includes(col)
          ?JSON.stringify(merge3(readJson(c.orig[col]).value,readJson(c.mine[col]).value,readJson(current[col]).value,"mine").value)
          :c.mine[col];
      });
      rows[at]=objToRow({...current,...values,...(cols.includes("updatedAt")?{updatedAt:now}:{})});
    }
  }
  next[s]=[cols,...rows];
  return next;
}
// 寫入前後內容是否不同
function isSheetChanged(before,after){
  const text=rows=>stable((rows||[]).map(r=>r.map(cellStr)));
  if(!before?.length&&after.length<=1)return false;
  return text(before)!==text(after);
}
// 畫面狀態 ⇄ 工作表
function buildState(tables){
  const a=s=>alignRows(s,tables[s]);
  return{
    projects:rowsToProjects(a("Projects"),a("Tasks"),a("Repairs")),
    members:rowsToMembers(a("Members")),
    templates:rowsToTemplates(a("Templates")),
    customRepairs:rowsToCustomRepairs(a("CustomRepairs")),
    adminTasks:rowsToAdminTasks(a("AdminTasks")),
  };
}
function serializeState(s){
  return{
    Projects:projectsToRows(s.projects),Tasks:tasksToRows(s.projects),Repairs:repairsToRows(s.projects),
    Members:membersToRows(s.members),Templates:templatesToRows(s.templates),
    CustomRepairs:customRepairsToRows(s.customRepairs),AdminTasks:adminTasksToRows(s.adminTasks),
  };
}
// ═══ 同步引擎（結束）════════════════════════════════════════════

// ─── 色彩系統 ─────────────────────────────────────────────────
function buildColors(hex){
  let r=parseInt(hex.slice(1,3),16)/255,g=parseInt(hex.slice(3,5),16)/255,b=parseInt(hex.slice(5,7),16)/255;
  const max=Math.max(r,g,b),min=Math.min(r,g,b);let h,s,l=(max+min)/2;
  if(max===min){h=s=0;}else{const d=max-min;s=l>0.5?d/(2-max-min):d/(max+min);switch(max){case r:h=(g-b)/d+(g<b?6:0);break;case g:h=(b-r)/d+2;break;default:h=(r-g)/d+4;}h/=6;}
  const hDeg=Math.round(h*360);
  const hsl=(hh,ss,ll)=>{const h2=hh/360,s2=ss/100,l2=ll/100;if(s2===0){const v=Math.round(l2*255);return`#${v.toString(16).padStart(2,"0").repeat(3)}`;}const q=l2<0.5?l2*(1+s2):l2+s2-l2*s2,p=2*l2-q;const c=(t)=>{if(t<0)t+=1;if(t>1)t-=1;if(t<1/6)return p+(q-p)*6*t;if(t<1/2)return q;if(t<2/3)return p+(q-p)*(2/3-t)*6;return p;};return`#${[h2+1/3,h2,h2-1/3].map(t=>Math.round(c(t)*255).toString(16).padStart(2,"0")).join("")}`;};
  const sl=Math.round(s*100),ll2=Math.round(l*100);
  return{bg:hsl(hDeg,Math.max(sl-10,5),Math.min(ll2+8,88)),bgSunk:hsl(hDeg,Math.max(sl-12,5),Math.max(ll2-5,30)),bgRaised:hsl(hDeg,Math.max(sl-8,5),Math.min(ll2+14,92)),bgHover:hsl(hDeg,Math.max(sl-6,5),Math.min(ll2+18,95)),border:hsl(hDeg,Math.max(sl-15,5),Math.max(ll2-12,30)),borderLight:hsl(hDeg,Math.max(sl-12,5),Math.max(ll2-4,40)),ink:hsl(hDeg,Math.min(sl+10,40),Math.max(ll2-55,8)),inkMid:hsl(hDeg,Math.min(sl+5,30),Math.max(ll2-42,18)),inkSoft:hsl(hDeg,Math.max(sl-5,10),Math.max(ll2-28,30)),inkFaint:hsl(hDeg,Math.max(sl-10,5),Math.max(ll2-18,40)),accent:hsl(hDeg,Math.min(sl+15,55),Math.max(ll2-40,12)),accentMid:hsl(hDeg,Math.min(sl+10,45),Math.max(ll2-28,22)),accentText:hsl(hDeg,Math.max(sl-15,5),Math.min(ll2+30,88)),ok:hsl(140,40,Math.max(ll2-35,18)),warn:hsl(20,55,Math.max(ll2-30,25)),today:hsl(30,45,Math.max(ll2-32,20))};
}
const DEFAULT_HEX="#BDC0BA";
let C=buildColors((()=>{try{return localStorage.getItem("wd_colorHex")||DEFAULT_HEX;}catch(e){return DEFAULT_HEX;}})());

// ─── 常數 ─────────────────────────────────────────────────────
const STATUS_LIST=["規劃中","進行中","暫停","完成"];
const REPAIR_STATUS=["待安排","已安排","處理中","已完成"];
const TASK_CATEGORIES=["設計","工程","行政"];
const SHORT=n=>(n&&n.length>1)?n.slice(1):n||"?";
const INIT=n=>(n&&n.length>0)?n[0]:"?";

const pct=t=>!t.length?0:Math.round(t.filter(x=>x.done).length/t.length*100);
const daysLeft=e=>{if(!e)return 0;const d=Math.ceil((new Date(e)-new Date())/86400000);return isNaN(d)?0:d;};
const typeTag=t=>t==="建築"?"A":"I";
const fmt=s=>{if(!s)return"—";return s.toString().slice(0,10).replace(/-/g,"/");};
const isPayment=n=>n&&n.includes("請款");
function hexToRgb(h){return{r:parseInt(h.slice(1,3),16),g:parseInt(h.slice(3,5),16),b:parseInt(h.slice(5,7),16)};}
function rgbToHex(r,g,b){return`#${[r,g,b].map(v=>Math.round(v).toString(16).padStart(2,"0")).join("")}`;}
function rgbToCmyk(r,g,b){r/=255;g/=255;b/=255;const k=1-Math.max(r,g,b);if(k===1)return{c:0,m:0,y:0,k:100};return{c:Math.round((1-r-k)/(1-k)*100),m:Math.round((1-g-k)/(1-k)*100),y:Math.round((1-b-k)/(1-k)*100),k:Math.round(k*100)};}
function cmykToHex(c,m,y,k){return rgbToHex(255*(1-c/100)*(1-k/100),255*(1-m/100)*(1-k/100),255*(1-y/100)*(1-k/100));}
function ganttRange(items){const validItems=items.filter(p=>p.start&&p.end);if(!validItems.length){const now=new Date();return{min:now,max:now,days:1};}const ds=validItems.flatMap(p=>[new Date(p.start),new Date(p.end)]).filter(d=>!isNaN(d));if(!ds.length){const now=new Date();return{min:now,max:now,days:1};}const mn=new Date(Math.min(...ds));mn.setDate(1);const mx=new Date(Math.max(...ds));mx.setMonth(mx.getMonth()+1,1);return{min:mn,max:mx,days:Math.max((mx-mn)/86400000,1)};}
function monthList(s,e){const r=[],c=new Date(s.getFullYear(),s.getMonth(),1),limit=new Date(e);limit.setMonth(limit.getMonth()+1);while(c<=limit&&r.length<60){r.push(new Date(c));c.setMonth(c.getMonth()+1);}return r.length?r:[new Date(s)];}

// ─── UI 元件 ──────────────────────────────────────────────────
function Avatar({name,size=20,members}){
  const idx=members?members.indexOf(name):0;
  const hues=[200,140,30,280,340,60];
  return(<span style={{display:"inline-flex",alignItems:"center",justifyContent:"center",width:size,height:size,borderRadius:"50%",background:`hsl(${hues[Math.max(idx,0)%hues.length]},30%,35%)`,fontSize:size*0.44,color:"#e8e8e8",flexShrink:0,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}>{INIT(name)}</span>);
}
function StatusBadge({status}){
  const s={"進行中":{bg:C.accent,color:C.accentText,bd:C.accent},"規劃中":{bg:"transparent",color:C.inkSoft,bd:C.border},"暫停":{bg:"transparent",color:C.inkFaint,bd:C.borderLight},"完成":{bg:C.ok,color:"#e8e8e8",bd:C.ok}}[status]||{bg:"transparent",color:C.inkFaint,bd:C.borderLight};
  return(<span style={{fontSize:10,color:s.color,background:s.bg,border:`1px solid ${s.bd}`,padding:"2px 8px",borderRadius:2,letterSpacing:"0.07em",whiteSpace:"nowrap"}}>{status}</span>);
}
function TabBar({tabs,active,onChange}){
  return(<div style={{display:"flex",borderBottom:`1px solid ${C.border}`}}>{tabs.map(([k,l])=>(<button key={k} onClick={()=>onChange(k)} style={{background:"none",border:"none",borderBottom:`2px solid ${active===k?C.accent:"transparent"}`,color:active===k?C.ink:C.inkFaint,fontSize:12,padding:"7px 14px 10px",cursor:"pointer",letterSpacing:"0.06em",marginBottom:-1,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}>{l}</button>))}</div>);
}
function Field({label,children}){return(<div><div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.14em",marginBottom:5}}>{label}</div>{children}</div>);}
function Modal({title,onClose,children,wide}){
  return(<div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.35)",zIndex:100,display:"flex",alignItems:"center",justifyContent:"center",padding:16}}><div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:8,width:"100%",maxWidth:wide?640:480,maxHeight:"88vh",overflow:"auto",boxShadow:"0 8px 32px rgba(0,0,0,0.18)"}}><div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"14px 20px",borderBottom:`1px solid ${C.border}`,position:"sticky",top:0,background:C.bgRaised,zIndex:1}}><span style={{fontSize:13,color:C.ink,fontWeight:500}}>{title}</span><button onClick={onClose} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:18,padding:"2px 6px"}}>×</button></div><div style={{padding:"18px 20px"}}>{children}</div></div></div>);
}
function SavingBadge({saving,error,syncing,onRetry}){
  if(!saving&&!error&&!syncing)return null;
  const failed=error&&!saving;
  return(
    <div style={{position:"fixed",bottom:16,right:16,maxWidth:"calc(100vw - 32px)",padding:"7px 12px",background:failed?C.warn:C.accent,color:C.accentText,borderRadius:4,fontSize:11,zIndex:200,boxShadow:"0 2px 8px rgba(0,0,0,0.2)",display:"flex",alignItems:"center",gap:8}}>
      {syncing&&!saving&&!failed&&<span style={{width:6,height:6,borderRadius:"50%",background:C.accentText,opacity:0.7,display:"inline-block"}}/>}
      <span>{failed?`尚未同步：${error}`:saving?"儲存中…":"同步中"}</span>
      {failed&&<button onClick={onRetry} style={{...bSt("transparent",C.accentText,C.accentText),padding:"2px 10px",fontSize:11,flexShrink:0}}>重試</button>}
    </div>
  );
}
function bSt(bg,bd,color){bg=bg||C.bgSunk;bd=bd||C.border;color=color||C.inkMid;return{background:bg,border:`1px solid ${bd}`,color,padding:"6px 14px",borderRadius:4,cursor:"pointer",fontSize:12,letterSpacing:"0.04em",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"};}
function iSt(extra){return{background:C.bgHover,border:`1px solid ${C.border}`,color:C.ink,padding:"8px 10px",borderRadius:4,fontSize:12,outline:"none",width:"100%",boxSizing:"border-box",minHeight:42,WebkitAppearance:"none",appearance:"none",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif",...extra};}
function sSt(extra){return{background:C.bgHover,border:`1px solid ${C.border}`,color:C.ink,padding:"8px 10px",borderRadius:4,fontSize:12,outline:"none",width:"100%",boxSizing:"border-box",minHeight:42,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif",...extra};}

// ─── GanttChart ───────────────────────────────────────────────
function GanttChart({projects,members}){
  const valid=projects.filter(p=>p.start&&p.end);
  if(!valid.length)return null;
  const{min,max,days:td}=ganttRange(valid);
  const ms=monthList(min,max);
  const today=new Date();
  const tp=Math.max(0,Math.min(100,(today-min)/86400000/td*100));
  const bL=d=>Math.max(0,(new Date(d)-min)/86400000/td*100);
  const bW=(s,e)=>Math.max(0.5,bL(e)-bL(s));
  return(<div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,overflow:"auto"}}><div style={{minWidth:520}}><div style={{display:"flex",borderBottom:`1px solid ${C.border}`}}><div style={{width:200,flexShrink:0,borderRight:`1px solid ${C.border}`,padding:"9px 14px",fontSize:10,color:C.inkSoft}}>專案</div><div style={{flex:1,display:"flex",position:"relative"}}>{ms.map((m,i)=>(<div key={i} style={{flex:1,padding:"9px 0 9px 6px",fontSize:10,color:C.inkSoft,borderRight:`1px solid ${C.borderLight}`}}>{m.getFullYear()===today.getFullYear()?`${m.getMonth()+1}月`:`${String(m.getFullYear()).slice(2)}/${m.getMonth()+1}`}</div>))}<div style={{position:"absolute",top:0,bottom:0,left:`${tp}%`,width:1,background:C.today,opacity:0.6}}/></div></div>{valid.map((p,pi)=>{const pc=pct(p.tasks);return(<div key={p.id} style={{display:"flex",alignItems:"center",borderBottom:pi<valid.length-1?`1px solid ${C.borderLight}`:"none",minHeight:50}}><div style={{width:200,flexShrink:0,padding:"8px 14px",borderRight:`1px solid ${C.border}`,display:"flex",flexDirection:"column",gap:3}}><div style={{display:"flex",alignItems:"center",gap:6}}><span style={{width:15,height:15,borderRadius:2,background:C.accent,display:"flex",alignItems:"center",justifyContent:"center",fontSize:8,color:C.accentText,flexShrink:0}}>{typeTag(p.type)}</span><span style={{fontSize:12,color:C.ink,fontWeight:500}}>{p.name}</span></div><div style={{fontSize:9,color:C.inkFaint,paddingLeft:21}}>{p.id}</div></div><div style={{flex:1,position:"relative",height:50,display:"flex",alignItems:"center"}}>{ms.map((_,i)=><div key={i} style={{position:"absolute",top:0,bottom:0,left:`${i/ms.length*100}%`,width:1,background:C.borderLight,opacity:0.5}}/>)}<div style={{position:"absolute",top:0,bottom:0,left:`${tp}%`,width:1,background:C.today,opacity:0.3}}/><div style={{position:"absolute",left:`${bL(p.start)}%`,width:`${bW(p.start,p.end)}%`,height:20,borderRadius:3,background:C.bgSunk,border:`1px solid ${C.border}`,overflow:"hidden"}}><div style={{width:`${pc}%`,height:"100%",background:C.accentMid,transition:"width 0.8s"}}/></div>{p.tasks.filter(t=>t.due).map(t=>(<div key={t.id} title={`${t.name}·${(t.owners||[]).join("、")}`} style={{position:"absolute",left:`calc(${bL(t.due)}% - 3px)`,width:7,height:7,borderRadius:"50%",background:t.done?C.ok:C.inkSoft,border:`1px solid ${t.done?C.ok:C.border}`,top:"50%",transform:"translateY(-50%)",zIndex:1,cursor:"default"}}/>))}{pc>6&&<span style={{position:"absolute",left:`calc(${bL(p.start)}% + 7px)`,fontSize:9,color:C.accentText,zIndex:2}}>{pc}%</span>}</div></div>);})} <div style={{display:"flex",borderTop:`1px solid ${C.borderLight}`,padding:"5px 0 5px 200px",fontSize:9,color:C.today}}><div style={{flex:1,position:"relative"}}><span style={{position:"absolute",left:`${tp}%`,transform:"translateX(-50%)"}}>TODAY</span></div></div></div></div>);
}

function ProjectGantt({project,members}){
  const tasks=project.tasks.filter(t=>t.due);
  if(!tasks.length||!project.start||!project.end)return<div style={{padding:"32px",textAlign:"center",color:C.inkFaint,fontSize:12}}>尚無任務或期限</div>;
  const all=[new Date(project.start),new Date(project.end),...tasks.map(t=>new Date(t.due))];
  let mn=new Date(Math.min(...all));mn.setDate(1);let mx=new Date(Math.max(...all));mx.setMonth(mx.getMonth()+1,1);
  const td=Math.max((mx-mn)/86400000,1),ms=monthList(mn,mx),today=new Date();
  const tp=Math.max(0,Math.min(100,(today-mn)/86400000/td*100));
  const pOf=d=>Math.max(0,Math.min(100,(new Date(d)-mn)/86400000/td*100));
  return(<div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,overflow:"auto"}}><div style={{minWidth:460}}><div style={{display:"flex",borderBottom:`1px solid ${C.border}`}}><div style={{width:160,flexShrink:0,borderRight:`1px solid ${C.border}`,padding:"9px 14px",fontSize:10,color:C.inkSoft}}>任務</div><div style={{flex:1,display:"flex",position:"relative"}}>{ms.map((m,i)=><div key={i} style={{flex:1,padding:"9px 0 9px 5px",fontSize:10,color:C.inkSoft,borderRight:`1px solid ${C.borderLight}`}}>{m.getMonth()+1}月</div>)}<div style={{position:"absolute",top:0,bottom:0,left:`${tp}%`,width:1,background:C.today,opacity:0.5}}/></div></div>{tasks.map((t,i)=>{const ov=!t.done&&new Date(t.due)<today;const dp=pOf(t.due);return(<div key={t.id} style={{display:"flex",alignItems:"center",minHeight:36,borderBottom:i<tasks.length-1?`1px solid ${C.borderLight}`:"none"}}><div style={{width:160,flexShrink:0,padding:"5px 14px",borderRight:`1px solid ${C.border}`,display:"flex",alignItems:"center",gap:6}}><div style={{width:12,height:12,border:`1px solid ${t.done?C.ok:C.border}`,borderRadius:2,background:t.done?C.ok:"transparent",flexShrink:0}}/><span style={{fontSize:11,color:t.done?C.inkFaint:C.inkMid,textDecoration:t.done?"line-through":"none",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{t.name}</span></div><div style={{flex:1,position:"relative",height:36,display:"flex",alignItems:"center"}}>{ms.map((_,mi)=><div key={mi} style={{position:"absolute",top:0,bottom:0,left:`${mi/ms.length*100}%`,width:1,background:C.borderLight,opacity:0.4}}/>)}<div style={{position:"absolute",top:0,bottom:0,left:`${tp}%`,width:1,background:C.today,opacity:0.3}}/><div title={`期限：${t.due}`} style={{position:"absolute",left:`calc(${dp}% - 5px)`,width:10,height:10,borderRadius:"50%",zIndex:1,background:t.done?C.ok:ov?C.warn:C.inkSoft,border:`1px solid ${t.done?C.ok:ov?C.warn:C.border}`}}/><div style={{position:"absolute",left:`calc(${dp}% + 10px)`}}>{(t.owners||[]).slice(0,2).map((o,i)=><Avatar key={i} name={o} size={14} members={members}/>)}</div></div></div>);})} </div></div>);
}

// ─── MilestonePanel ───────────────────────────────────────────
function MilestonePanel({milestones,onChange}){
  const[editing,setEditing]=useState(false);
  const[local,setLocal]=useState(JSON.parse(JSON.stringify(milestones)));
  const msKey=JSON.stringify(milestones);
  const startRef=useRef(milestones); // 本次變更的起點
  useEffect(()=>{
    if(!editing)setLocal(JSON.parse(JSON.stringify(milestones)));
  },[msKey]);

  function toggleMS(type,id){
    const next={...local,[type]:local[type].map(m=>m.id===id?{...m,done:!m.done}:m)};
    setLocal(next);onChange(editing?startRef.current:local,next);startRef.current=next;
  }
  function addMS(type){
    const next={...local,[type]:[...local[type],{id:Date.now(),label:"新里程碑",done:false}]};
    setLocal(next);
  }
  function updateLabel(type,id,label){
    setLocal({...local,[type]:local[type].map(m=>m.id===id?{...m,label}:m)});
  }
  function removeMS(type,id){
    const next={...local,[type]:local[type].filter(m=>m.id!==id)};
    setLocal(next);
  }
  function save(){onChange(startRef.current,local);setEditing(false);}
  function startEdit(){const cur=JSON.parse(JSON.stringify(milestones));startRef.current=cur;setLocal(cur);setEditing(true);}

  return(
    <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"14px 18px",marginBottom:14,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
        <span style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.14em"}}>專案里程碑</span>
        <button onClick={()=>editing?save():startEdit()} style={{...bSt(),padding:"3px 10px",fontSize:11}}>{editing?"儲存":"編輯"}</button>
      </div>
      {[["design","設計階段"],["construction","工程階段"]].map(([type,label])=>(
        <div key={type} style={{marginBottom:12}}>
          <div style={{fontSize:10,color:C.inkSoft,marginBottom:6,letterSpacing:"0.06em"}}>{label}</div>
          <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
            {local[type].map(m=>(
              <div key={m.id} style={{display:"flex",alignItems:"center",gap:5,padding:"5px 10px",background:m.done?C.ok+"22":C.bgSunk,border:`1px solid ${m.done?C.ok:C.border}`,borderRadius:4}}>
                <div onClick={()=>toggleMS(type,m.id)} style={{width:14,height:14,border:`1.5px solid ${m.done?C.ok:C.border}`,borderRadius:3,cursor:"pointer",background:m.done?C.ok:"transparent",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>
                  {m.done&&<span style={{fontSize:9,color:"#e8e8e8"}}>✓</span>}
                </div>
                {editing
                  ?<input value={m.label} onChange={e=>updateLabel(type,m.id,e.target.value)} style={{...iSt({width:90,padding:"2px 5px",fontSize:11})}}/>
                  :<span style={{fontSize:11,color:m.done?C.ok:C.inkMid,textDecoration:m.done?"line-through":"none"}}>{m.label}</span>
                }
                {editing&&<button onClick={()=>removeMS(type,m.id)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:13,padding:"0 2px"}}>×</button>}
              </div>
            ))}
            {editing&&<button onClick={()=>addMS(type)} style={{...bSt(),padding:"4px 10px",fontSize:11}}>＋</button>}
          </div>
        </div>
      ))}
    </div>
  );
}

// ─── TaskDetail Modal ─────────────────────────────────────────

// ─── ImageSection 元件 ───────────────────────────────────────
function NewTaskImageUpload({images,onUpload,onDelete}){
  const[uploading,setUploading]=useState(false);
  const inputRef=useRef(null);
  return(
    <div style={{marginBottom:10}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:6}}>
        <span style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em"}}>附加圖片（選填）</span>
        <button type="button" onClick={()=>inputRef.current.click()} disabled={uploading}
          style={{...bSt(),padding:"3px 10px",fontSize:11,opacity:uploading?0.6:1}}>
          {uploading?"上傳中…":"＋ 圖片"}
        </button>
        <input ref={inputRef} type="file" accept="image/*" multiple style={{display:"none"}}
          onChange={async e=>{
            setUploading(true);
            for(const f of Array.from(e.target.files)){
              if(f.size>10*1024*1024){alert(`「${f.name}」超過 10MB，已略過`);continue;}
              await onUpload(f);
            }
            setUploading(false);
            e.target.value="";
          }}/>
      </div>
      {(images||[]).length>0&&(
        <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
          {(images||[]).map((img,i)=>(
            <div key={i} style={{position:"relative",width:72,height:72,borderRadius:4,overflow:"hidden",border:`1px solid ${C.border}`,flexShrink:0}}>
              <img src={img.thumbUrl} alt="" style={{width:"100%",height:"100%",objectFit:"cover",cursor:"pointer"}} onClick={()=>window.open(img.viewUrl,"_blank")}/>
              <button type="button" onClick={()=>onDelete(img.fileId,i)}
                style={{position:"absolute",top:2,right:2,background:"rgba(0,0,0,0.55)",border:"none",color:"#fff",borderRadius:"50%",width:18,height:18,cursor:"pointer",fontSize:12,display:"flex",alignItems:"center",justifyContent:"center",padding:0,lineHeight:1}}>×</button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

function ImageSection({images,onUpload,onDelete,uploading}){
  const inputRef=useRef(null);
  return(
    <div style={{marginBottom:16}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
        <span style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em"}}>圖片紀錄</span>
        <button onClick={()=>inputRef.current.click()} disabled={uploading}
          style={{...bSt(),padding:"3px 10px",fontSize:11,opacity:uploading?0.6:1}}>
          {uploading?"上傳中…":"＋ 上傳圖片"}
        </button>
        <input ref={inputRef} type="file" accept="image/*" multiple style={{display:"none"}}
          onChange={e=>{Array.from(e.target.files).forEach(f=>onUpload(f));e.target.value="";}}/>
      </div>
      {(images||[]).length===0&&(
        <div style={{fontSize:11,color:C.inkFaint,textAlign:"center",padding:"12px 0"}}>尚無圖片，點上傳加入施工紀錄</div>
      )}
      <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
        {(images||[]).map((img,i)=>(
          <div key={i} style={{position:"relative",width:90,height:90,borderRadius:4,overflow:"hidden",border:`1px solid ${C.border}`,flexShrink:0}}>
            <img src={img.thumbUrl} alt={img.fileName||"圖片"} style={{width:"100%",height:"100%",objectFit:"cover",cursor:"pointer"}}
              onClick={()=>window.open(img.viewUrl,"_blank")}
              onError={e=>{e.target.style.display="none";}}/>
            <button onClick={()=>onDelete(img.fileId,i)}
              style={{position:"absolute",top:2,right:2,background:"rgba(0,0,0,0.55)",border:"none",color:"#fff",borderRadius:"50%",width:18,height:18,cursor:"pointer",fontSize:12,display:"flex",alignItems:"center",justifyContent:"center",padding:0,lineHeight:1}}>×</button>
          </div>
        ))}
      </div>
    </div>
  );
}

function TaskDetailModal({task,onClose,onUpdate,members,onReorderSub}){
  // task 為最新資料；onUpdate 接收「修改函式」，避免以舊快照覆蓋他人或本次上傳期間的變更
  const liveTask=task;
  const mapSubs=fn=>onUpdate(t=>({...t,subtasks:fn(t.subtasks||[])}));
  const sameImage=(img,i,fileId,idx)=>fileId?img.fileId===fileId:i===idx;
  const[newSub,setNewSub]=useState("");
  const[editSubId,setEditSubId]=useState(null);
  const[editSubName,setEditSubName]=useState("");
  const subDragRef=useRef(null);
  const subDragOverRef=useRef(null);
  const[subDraggingId,setSubDraggingId]=useState(null);
  const[subDragOverId,setSubDragOverId]=useState(null);
  const[uploading,setUploading]=useState(false);
  const[subUploadingId,setSubUploadingId]=useState(null);

  function addSub(){
    if(!newSub.trim())return;
    const sub={id:Date.now(),name:newSub.trim(),done:false,images:[]};
    mapSubs(list=>[...list,sub]);setNewSub("");
  }
  function toggleSub(id){mapSubs(list=>list.map(s=>s.id===id?{...s,done:!s.done}:s));}
  function delSub(id){mapSubs(list=>list.filter(s=>s.id!==id));}
  function startEditSub(s){setEditSubId(s.id);setEditSubName(s.name);}
  function saveEditSub(id){
    if(!editSubName.trim())return;
    const name=editSubName.trim();
    mapSubs(list=>list.map(s=>s.id===id?{...s,name}:s));
    setEditSubId(null);setEditSubName("");
  }

  // 任務圖片上傳
  const[uploadError,setUploadError]=useState("");
  async function handleUploadImage(file){
    setUploading(true);
    setUploadError("");
    try{
      if(file.size>10*1024*1024){
        setUploadError("檔案過大，請選擇 10MB 以下的圖片");
        return;
      }
      const result=await uploadImage(file);
      if(result.success){
        const newImage={fileId:result.fileId,viewUrl:result.viewUrl,thumbUrl:result.thumbUrl,fileName:result.fileName};
        onUpdate(t=>({...t,images:[...(t.images||[]),newImage]}));
      }else{
        setUploadError("上傳失敗：請確認 Apps Script 已重新部署");
      }
    }catch(e){
      console.error(e);
      setUploadError("上傳失敗："+e.message);
    }
    finally{setUploading(false);}
  }

  // 任務圖片刪除
  async function handleDeleteImage(fileId,idx){
    onUpdate(t=>({...t,images:(t.images||[]).filter((img,i)=>!sameImage(img,i,fileId,idx))}));
    await deleteImage(fileId);
  }

  // 子任務圖片上傳
  async function handleUploadSubImage(subId,file){
    setSubUploadingId(subId);
    try{
      const result=await uploadImage(file);
      if(result.success){
        const img={fileId:result.fileId,viewUrl:result.viewUrl,thumbUrl:result.thumbUrl,fileName:result.fileName};
        mapSubs(list=>list.map(s=>s.id===subId?{...s,images:[...(s.images||[]),img]}:s));
      }
    }catch(e){console.error(e);}
    finally{setSubUploadingId(null);}
  }

  // 子任務圖片刪除
  async function handleDeleteSubImage(subId,fileId,idx){
    mapSubs(list=>list.map(s=>s.id===subId?{...s,images:(s.images||[]).filter((img,i)=>!sameImage(img,i,fileId,idx))}:s));
    await deleteImage(fileId);
  }

  return(
    <Modal title={liveTask.name} onClose={onClose} wide>
      {/* 任務資訊 */}
      <div style={{display:"flex",gap:10,marginBottom:14,flexWrap:"wrap"}}>
        <div style={{fontSize:11,color:C.inkSoft}}>負責：{(liveTask.owners||[]).join("、")||"未指派"}</div>
        {liveTask.due&&<div style={{fontSize:11,color:C.inkSoft}}>期限：{fmt(liveTask.due)}</div>}
        <div style={{fontSize:11,color:C.inkSoft}}>類別：{liveTask.category}</div>
        {liveTask.note&&<div style={{fontSize:11,color:C.inkFaint}}>備註：{liveTask.note}</div>}
      </div>

      {/* 圖片區塊 */}
      <ImageSection images={liveTask.images||[]} onUpload={handleUploadImage} onDelete={handleDeleteImage} uploading={uploading}/>
      {uploadError&&<div style={{fontSize:11,color:C.warn,marginBottom:8,padding:"6px 10px",background:C.warn+"22",borderRadius:4}}>{uploadError}</div>}

      {/* 子任務 */}
      <div style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:8}}>子任務</div>
      <div style={{display:"flex",flexDirection:"column",gap:4,marginBottom:12}}>
        {[...(liveTask.subtasks||[]).filter(s=>!s.done),...(liveTask.subtasks||[]).filter(s=>s.done)].map(s=>(
          <div key={s.id}
            draggable
            onDragStart={()=>{subDragRef.current=s.id;setSubDraggingId(s.id);}}
            onDragOver={e=>{e.preventDefault();subDragOverRef.current=s.id;setSubDragOverId(s.id);}}
            onDragEnd={()=>{setSubDraggingId(null);setSubDragOverId(null);subDragRef.current=null;subDragOverRef.current=null;}}
            onDrop={()=>{if(subDragRef.current&&subDragOverRef.current&&subDragRef.current!==subDragOverRef.current){onReorderSub&&onReorderSub(subDragRef.current,subDragOverRef.current);}setSubDraggingId(null);setSubDragOverId(null);subDragRef.current=null;subDragOverRef.current=null;}}
            style={{background:C.bg,border:`1px solid ${subDragOverId===s.id&&subDraggingId!==s.id?C.accent:C.border}`,borderRadius:4,opacity:subDraggingId===s.id?0.3:s.done?0.5:1,transition:"opacity 0.15s,border-color 0.15s",boxShadow:subDragOverId===s.id&&subDraggingId!==s.id?"0 0 0 2px "+C.accent+"44":"none",cursor:"grab"}}>
            <div style={{display:"flex",alignItems:"center",gap:8,padding:"7px 10px"}}>
              <div onClick={()=>toggleSub(s.id)} style={{width:14,height:14,border:`1.5px solid ${s.done?C.ok:C.border}`,borderRadius:3,cursor:"pointer",background:s.done?C.ok:"transparent",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>
                {s.done&&<span style={{fontSize:9,color:"#e8e8e8"}}>✓</span>}
              </div>
              {editSubId===s.id
                ?<input value={editSubName} onChange={e=>setEditSubName(e.target.value)}
                    onKeyDown={e=>{if(e.key==="Enter")saveEditSub(s.id);if(e.key==="Escape")setEditSubId(null);}}
                    style={{...iSt({flex:1,padding:"3px 7px",fontSize:12})}} autoFocus/>
                :<span style={{flex:1,fontSize:12,color:s.done?C.inkFaint:C.ink,textDecoration:s.done?"line-through":"none"}}>{s.name}</span>
              }
              {/* 子任務圖片數量 */}
              {(s.images||[]).length>0&&<span style={{fontSize:10,color:C.inkFaint}}>📷 {s.images.length}</span>}
              {editSubId===s.id
                ?<><button onClick={()=>saveEditSub(s.id)} style={{background:"none",border:"none",color:C.ok,cursor:"pointer",fontSize:13}}>✓</button>
                  <button onClick={()=>setEditSubId(null)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:14}}>✕</button></>
                :<><button onClick={()=>startEditSub(s)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:12,padding:"2px 3px"}}>✎</button>
                  <button onClick={()=>delSub(s.id)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:14}}>×</button></>
              }
            </div>
            {/* 子任務圖片區塊 */}
            {!s.done&&(
              <div style={{padding:"0 10px 8px 36px"}}>
                <ImageSection images={s.images||[]} onUpload={f=>handleUploadSubImage(s.id,f)} onDelete={(fId,i)=>handleDeleteSubImage(s.id,fId,i)} uploading={subUploadingId===s.id}/>
              </div>
            )}
          </div>
        ))}
        {(liveTask.subtasks||[]).length===0&&<div style={{fontSize:11,color:C.inkFaint,textAlign:"center",padding:"12px"}}>尚無子任務</div>}
      </div>
      <div style={{display:"flex",gap:8}}>
        <input value={newSub} onChange={e=>setNewSub(e.target.value)} placeholder="新增子任務" style={{...iSt(),flex:1}}
          onKeyDown={e=>{if(e.key==="Enter")addSub();}}/>
        <button onClick={addSub} style={bSt(C.accent,C.accent,C.accentText)}>新增</button>
      </div>
    </Modal>
  );
}

// 回傳表單中實際改過的欄位
function changedFields(before,after){
  return Object.fromEntries(Object.keys(after).filter(k=>!same(before[k],after[k])).map(k=>[k,after[k]]));
}

// ─── ConflictModal ────────────────────────────────────────────
const SHEET_LABEL={Projects:"案件",Tasks:"任務",Repairs:"修繕",Members:"人員",Templates:"範本",CustomRepairs:"修繕",AdminTasks:"行政任務"};
const COL_LABEL={name:"名稱",type:"類型",status:"狀態",client:"業主",start:"開始日期",end:"預計完成",members:"負責人員",archived:"封存",clientDetail:"業主細部資訊",milestones:"里程碑",template:"範本",projectId:"案件編號",owners:"負責人",owner:"負責人",due:"期限",done:"完成",note:"備註",category:"類別",subtasks:"子任務",images:"圖片",desc:"修繕項目",assignedDate:"預約日期",customProjectName:"案件名稱",active:"啟用",tasks:"範本任務"};
function describeCell(col,v){
  if(col==="done"||col==="archived"||col==="active")return v==="TRUE"?"是":"否";
  if(JSON_COLS.includes(col)){
    const j=readJson(v).value;
    if(col==="milestones")return[["design","設計"],["construction","工程"]].map(([k,l])=>`${l}：${(j?.[k]||[]).map(m=>`${m.done?"☑":"☐"}${m.label}`).join(" ")||"—"}`).join("\n");
    if(!Array.isArray(j)||!j.length)return"—";
    if(col==="images")return`${j.length} 張`;
    return j.map(x=>`${col==="subtasks"?(x.done?"☑ ":"☐ "):""}${x.name}${(x.images||[]).length?`（圖片 ${x.images.length}）`:""}`).join("\n");
  }
  return v||"—";
}
function ConflictModal({conflict:c,count,onResolve}){
  const obj=c.theirs||c.mine||{};
  const title=c.name||obj.name||obj.desc||"";
  const kind=SHEET_LABEL[c.sheet]||"資料";
  const text={
    field:`${kind}「${title}」的下列欄位，在您編輯期間也被其他人修改。目前保留對方版本，請選擇：`,
    exists:`${kind}「${title}」已由其他人新增或修改，內容與您的不同。`,
    deletedByThem:`${kind}「${title}」已被其他人刪除，您的修改尚未寫入。`,
    deletedByMe:`您刪除的${kind}「${title}」在此期間被其他人修改，目前仍保留。`,
    broken:`${kind}「${title}」的原始資料格式異常。為避免資料遺失，這項修改未寫入，請至 Google Sheets 檢查。`,
    caseDeleteBlocked:`案件「${title}」在您刪除期間被其他人更新，已暫停刪除。`,
    caseGone:`案件「${title}」已被其他人刪除，您的修改尚未寫入。`,
    caseIdTaken:`案件編號 ${c.pid} 已被其他人使用，您的案件「${title}」尚未建立。`,
  }[c.type];
  const buttons={
    field:["保留我的版本","接受對方版本"],exists:["保留我的版本","接受對方版本"],
    deletedByThem:["還原並保留我的版本","接受刪除"],deletedByMe:["仍要刪除","保留對方版本"],
    broken:[null,"知道了"],caseDeleteBlocked:["仍要刪除","保留案件"],
    caseGone:["還原此案件","接受刪除"],caseIdTaken:["以新編號建立","放棄這筆"],
  }[c.type];
  const cols=c.type==="field"?c.cols:c.type==="exists"?Object.keys(c.mine).filter(k=>k!=="updatedAt"&&normCell(k,c.mine[k])!==normCell(k,c.theirs[k])):[];
  const time=o=>o?.updatedAt&&!isNaN(new Date(o.updatedAt))?new Date(o.updatedAt).toLocaleString("zh-TW"):"";
  return(
    <Modal title={`⚠️ 資料衝突${count>1?`（共 ${count} 項）`:""}`} onClose={()=>onResolve(false)} wide>
      <div style={{fontSize:12,color:C.inkSoft,marginBottom:14}}>{text}</div>
      {cols.length>0&&(
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:14}}>
          {[["你的版本",c.mine,C.border,C.inkFaint],["對方版本",c.theirs,C.accent,C.accent]].map(([label,o,border,color])=>(
            <div key={label} style={{background:C.bgSunk,border:`1px solid ${border}`,borderRadius:6,padding:"12px 14px",minWidth:0}}>
              <div style={{fontSize:10,color,letterSpacing:"0.12em",marginBottom:8}}>{label}</div>
              {cols.map(col=>(
                <div key={col} style={{marginBottom:6}}>
                  <div style={{fontSize:10,color:C.inkFaint}}>{COL_LABEL[col]||col}</div>
                  <div style={{fontSize:11,color:C.ink,whiteSpace:"pre-wrap",wordBreak:"break-word"}}>{describeCell(col,o[col])}</div>
                </div>
              ))}
              {time(o)&&<div style={{fontSize:9,color:C.inkFaint,marginTop:8}}>修改時間：{time(o)}</div>}
            </div>
          ))}
        </div>
      )}
      <div style={{display:"flex",gap:8,justifyContent:"flex-end",flexWrap:"wrap"}}>
        {buttons[0]&&<button onClick={()=>onResolve(true)} style={bSt()}>{buttons[0]}</button>}
        <button onClick={()=>onResolve(false)} style={bSt(C.accent,C.accent,C.accentText)}>{buttons[1]}</button>
      </div>
      <div style={{fontSize:10,color:C.inkFaint,marginTop:10,textAlign:"right"}}>關閉視窗等同選擇「{buttons[1]}」</div>
    </Modal>
  );
}

// ─── EditInfoModal ────────────────────────────────────────────
function EditInfoModal({proj,onClose,onSave}){
  const[f,setF]=useState({name:proj.name,client:proj.client||"",clientDetail:proj.clientDetail||"",start:proj.start,end:proj.end,type:proj.type,members:proj.members||[]});
  const initial=useRef(f);
  return(
    <Modal title="編輯專案資訊" onClose={onClose}>
      <div style={{display:"flex",flexDirection:"column",gap:14}}>
        <Field label="專案名稱"><input value={f.name} onChange={e=>setF({...f,name:e.target.value})} style={iSt()}/></Field>
        <Field label="業主"><input value={f.client} onChange={e=>setF({...f,client:e.target.value})} style={iSt()}/></Field>
        <Field label="業主細部資訊"><textarea value={f.clientDetail} onChange={e=>setF({...f,clientDetail:e.target.value})} placeholder="停車格號碼、樓層位置…" style={{...iSt(),height:72,resize:"vertical"}}/></Field>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
          <Field label="開始日期"><input type="date" value={f.start} onChange={e=>setF({...f,start:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
          <Field label="預計完成"><input type="date" value={f.end} onChange={e=>setF({...f,end:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
        </div>
        <div style={{display:"flex",gap:8,justifyContent:"flex-end",marginTop:4}}>
          <button onClick={onClose} style={bSt()}>取消</button>
          <button onClick={()=>onSave(changedFields(initial.current,f))} style={bSt(C.accent,C.accent,C.accentText)}>儲存</button>
        </div>
      </div>
    </Modal>
  );
}

// ─── TemplateModal ────────────────────────────────────────────
function TemplateModal({proj,templates,onClose,onSaveTemplate,onApplyTemplate}){
  const[saveName,setSaveName]=useState(proj.name+"範本");
  return(
    <Modal title="專案範本" onClose={onClose}>
      <div style={{marginBottom:20}}>
        <div style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:10}}>儲存目前任務為範本</div>
        <div style={{display:"flex",gap:8}}>
          <input value={saveName} onChange={e=>setSaveName(e.target.value)} placeholder="範本名稱" style={{...iSt(),flex:1}}/>
          <button onClick={()=>onSaveTemplate(saveName)} style={bSt(C.accent,C.accent,C.accentText)}>儲存範本</button>
        </div>
      </div>
      {templates.length>0&&(
        <div>
          <div style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:10}}>套用現有範本</div>
          <div style={{display:"flex",flexDirection:"column",gap:6}}>
            {templates.map((t,i)=>(
              <div key={i} style={{display:"flex",alignItems:"center",gap:8,padding:"10px 14px",background:C.bg,border:`1px solid ${C.border}`,borderRadius:4}}>
                <span style={{flex:1,fontSize:12,color:C.ink}}>{t.name}</span>
                <span style={{fontSize:11,color:C.inkFaint}}>{t.tasks.length} 個任務</span>
                <button onClick={()=>onApplyTemplate(t)} style={{...bSt(),padding:"4px 10px",fontSize:11}}>套用</button>
              </div>
            ))}
          </div>
        </div>
      )}
    </Modal>
  );
}

// ─── ColorPanel ───────────────────────────────────────────────
function ColorPanel({onClose,onApply,currentHex}){
  const[mode,setMode]=useState("hex");
  const[hex,setHex]=useState(currentHex);
  const[rgb,setRgb]=useState(hexToRgb(currentHex));
  const[cmyk,setCmyk]=useState(()=>{const r=hexToRgb(currentHex);return rgbToCmyk(r.r,r.g,r.b);});
  function syncH(h){if(!/^#[0-9a-fA-F]{6}$/.test(h))return;const r=hexToRgb(h);setRgb(r);setCmyk(rgbToCmyk(r.r,r.g,r.b));setHex(h);}
  function syncR(r){const h=rgbToHex(r.r,r.g,r.b);setHex(h);setCmyk(rgbToCmyk(r.r,r.g,r.b));setRgb(r);}
  function syncC(cm){const h=cmykToHex(cm.c,cm.m,cm.y,cm.k);setHex(h);const r=hexToRgb(h);setRgb(r);setCmyk(cm);}
  const pv=buildColors(hex);
  const presets=["#BDC0BA","#C4B9A8","#A8BAC4","#B8C4A8","#C4A8B8","#C4C4A8","#A8A8A8"];
  return(<Modal title="調整主色調" onClose={onClose}><div style={{marginBottom:14}}><div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.14em",marginBottom:8}}>預設色票</div><div style={{display:"flex",gap:8,flexWrap:"wrap"}}>{presets.map(c=>(<div key={c} onClick={()=>syncH(c)} style={{width:28,height:28,borderRadius:4,background:c,border:`2px solid ${hex===c?C.accent:C.border}`,cursor:"pointer"}}/>))}</div></div><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:14}}><input type="color" value={hex} onChange={e=>syncH(e.target.value)} style={{width:42,height:42,border:`1px solid ${C.border}`,borderRadius:4,cursor:"pointer",padding:2,background:"none"}}/><span style={{fontSize:11,color:C.inkSoft}}>直接選色</span></div><div style={{display:"flex",gap:4,marginBottom:12}}>{["hex","rgb","cmyk"].map(m=>(<button key={m} onClick={()=>setMode(m)} style={{...bSt(mode===m?C.accent:"transparent",mode===m?C.accent:C.border,mode===m?C.accentText:C.inkSoft),padding:"4px 10px",fontSize:11,textTransform:"uppercase"}}>{m}</button>))}</div>{mode==="hex"&&<Field label="HEX"><input value={hex} onChange={e=>syncH(e.target.value)} placeholder="#BDC0BA" style={iSt()}/></Field>}{mode==="rgb"&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:8}}>{["r","g","b"].map(k=>(<Field key={k} label={k.toUpperCase()}><input type="number" min={0} max={255} value={rgb[k]} onChange={e=>syncR({...rgb,[k]:Number(e.target.value)})} style={iSt()}/></Field>))}</div>}{mode==="cmyk"&&<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:8}}>{["c","m","y","k"].map(k=>(<Field key={k} label={k.toUpperCase()}><input type="number" min={0} max={100} value={cmyk[k]} onChange={e=>syncC({...cmyk,[k]:Number(e.target.value)})} style={iSt()}/></Field>))}</div>}<div style={{marginTop:14,padding:"10px 14px",borderRadius:6,background:pv.bg,border:`1px solid ${pv.border}`}}><div style={{fontSize:9,color:pv.inkFaint,marginBottom:6}}>預覽</div><div style={{display:"flex",gap:8,alignItems:"center"}}><span style={{background:pv.accent,color:pv.accentText,fontSize:11,padding:"4px 10px",borderRadius:3}}>按鈕</span><span style={{background:pv.bgRaised,border:`1px solid ${pv.border}`,color:pv.ink,fontSize:11,padding:"4px 10px",borderRadius:3}}>卡片</span><span style={{fontSize:12,color:pv.ink}}>文字</span></div></div><div style={{display:"flex",gap:8,marginTop:14,justifyContent:"flex-end"}}><button onClick={onClose} style={bSt()}>取消</button><button onClick={()=>onApply(hex)} style={bSt(C.accent,C.accent,C.accentText)}>套用</button></div></Modal>);
}

function MemberPanel({members,onClose,onSave}){
  const[list,setList]=useState([...members]);
  const initial=useRef([...members]);
  const[n,setN]=useState("");
  return(<Modal title="人員管理" onClose={onClose}><div style={{display:"flex",flexDirection:"column",gap:5,marginBottom:14}}>{list.map((m,i)=>(<div key={i} style={{display:"flex",alignItems:"center",gap:8,padding:"8px 12px",background:C.bg,border:`1px solid ${C.border}`,borderRadius:4}}><Avatar name={m} size={22} members={list}/><span style={{flex:1,fontSize:13,color:C.ink}}>{m}</span><button onClick={()=>setList(list.filter((_,j)=>j!==i))} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:15}}>×</button></div>))}</div><div style={{display:"flex",gap:8}}><input value={n} onChange={e=>setN(e.target.value)} placeholder="新增人員姓名" style={{...iSt(),flex:1}} onKeyDown={e=>{if(e.key==="Enter"&&n.trim()){setList([...list,n.trim()]);setN("");}}} /><button onClick={()=>{if(n.trim()){setList([...list,n.trim()]);setN("");}}} style={bSt(C.accent,C.accent,C.accentText)}>新增</button></div><div style={{display:"flex",gap:8,marginTop:14,justifyContent:"flex-end"}}><button onClick={onClose} style={bSt()}>取消</button><button onClick={()=>onSave(list,initial.current)} style={bSt(C.accent,C.accent,C.accentText)}>儲存</button></div></Modal>);
}

function OverdueModal({projects,onClose}){
  const items=projects.flatMap(p=>p.tasks.filter(t=>t.due&&!t.done&&t.due<new Date().toISOString().slice(0,10)).map(t=>({proj:p.name,projId:p.id,task:t.name,owners:t.owners||[],due:t.due})));
  return(<Modal title={`逾期任務（${items.length}）`} onClose={onClose}>{items.length===0?<div style={{color:C.inkFaint,fontSize:12,textAlign:"center",padding:"20px"}}>目前沒有逾期任務</div>:<div style={{display:"flex",flexDirection:"column",gap:5}}>{items.map((it,i)=>(<div key={i} style={{padding:"10px 14px",background:C.bg,border:`1px solid ${C.border}`,borderRadius:5}}><div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{fontSize:12,color:C.ink,fontWeight:500}}>{it.task}</span><span style={{fontSize:10,color:C.warn}}>逾期 {Math.abs(daysLeft(it.due))} 天</span></div><div style={{display:"flex",gap:10,fontSize:11,color:C.inkSoft,flexWrap:"wrap"}}><span>{it.projId}·{it.proj}</span><span>{(it.owners||[]).join("、")}</span><span>{fmt(it.due)}</span></div></div>))}</div>}</Modal>);
}
function PaymentModal({projects,onClose}){
  const items=projects.flatMap(p=>p.tasks.filter(t=>isPayment(t.name)).map(t=>({proj:p.name,projId:p.id,task:t.name,owners:t.owners||[],due:t.due,done:t.done})));
  return(<Modal title={`工程請款（${items.filter(i=>!i.done).length} 待處理）`} onClose={onClose}>{items.length===0?<div style={{color:C.inkFaint,fontSize:12,textAlign:"center",padding:"20px"}}>目前無請款任務</div>:<div style={{display:"flex",flexDirection:"column",gap:5}}>{items.map((it,i)=>(<div key={i} style={{padding:"10px 14px",background:C.bg,border:`1px solid ${it.done?C.borderLight:C.border}`,borderRadius:5,opacity:it.done?0.55:1}}><div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{fontSize:12,color:C.ink,fontWeight:500,textDecoration:it.done?"line-through":"none"}}>{it.task}</span><span style={{fontSize:10,color:it.done?C.ok:it.due&&daysLeft(it.due)<0?C.warn:C.inkSoft}}>{it.done?"已完成":it.due?daysLeft(it.due)<0?`逾期 ${Math.abs(daysLeft(it.due))}天`:`剩 ${daysLeft(it.due)}天`:""}</span></div><div style={{display:"flex",gap:10,fontSize:11,color:C.inkSoft,flexWrap:"wrap"}}><span>{it.projId}·{it.proj}</span><span>{(it.owners||[]).join("、")}</span>{it.due&&<span>{fmt(it.due)}</span>}</div></div>))}</div>}</Modal>);
}
function RepairModal({projects,customRepairs,onClose,onUpdate}){
  const projectItems=projects.flatMap(p=>(p.repairs||[]).map(r=>({...r,proj:p.name,projId:p.id})));
  const customItems=(customRepairs||[]).map(r=>({...r,proj:r.customProjectName||"手動輸入案件",projId:"__custom__"}));
  const items=[...projectItems,...customItems].filter(i=>i.status!=="已完成");
  return(<Modal title={`修繕進行（${items.length}）`} onClose={onClose}>{items.length===0?<div style={{color:C.inkFaint,fontSize:12,textAlign:"center",padding:"20px"}}>目前無修繕記錄</div>:<div style={{display:"flex",flexDirection:"column",gap:5}}>{items.map((it,i)=>(<div key={i} style={{padding:"10px 14px",background:C.bg,border:`1px solid ${C.border}`,borderRadius:5}}><div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:it.note?5:0}}><div><div style={{fontSize:12,color:C.ink,fontWeight:500,marginBottom:2}}>{it.desc}</div><div style={{fontSize:11,color:C.inkSoft}}>{it.projId}·{it.proj}</div></div><select value={it.status} onChange={e=>onUpdate(it.projId,it.id,e.target.value)} style={{...sSt({width:"auto",padding:"4px 8px",fontSize:11})}}>{REPAIR_STATUS.map(s=><option key={s}>{s}</option>)}</select></div>{it.note&&<div style={{fontSize:11,color:C.inkFaint,padding:"5px 8px",background:C.bgSunk,borderRadius:3,marginTop:5}}>{it.note}</div>}</div>))}</div>}</Modal>);
}

// ─── EditTaskRow ──────────────────────────────────────────────
function EditTaskRow({task,onSave,onCancel,members}){
  const[f,setF]=useState({name:task.name,owners:task.owners||[],due:task.due||"",note:task.note||"",category:task.category||"設計"});
  const initial=useRef(f);
  return(
    <div style={{padding:"10px 13px",background:C.bgHover,border:`1px solid ${C.border}`,borderRadius:5,display:"flex",flexDirection:"column",gap:8}}>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
        <Field label="任務名稱"><input value={f.name} onChange={e=>setF({...f,name:e.target.value})} style={iSt()}/></Field>
        <Field label="期限（選填）"><input type="date" value={f.due} onChange={e=>setF({...f,due:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
        <Field label="類別"><select value={f.category} onChange={e=>setF({...f,category:e.target.value})} style={sSt()}>{TASK_CATEGORIES.map(c=><option key={c}>{c}</option>)}</select></Field>
        <Field label="備註"><input value={f.note} onChange={e=>setF({...f,note:e.target.value})} placeholder="選填" style={iSt()}/></Field>
      </div>
      <Field label="負責人（可多選）">
        <div style={{padding:"8px 10px",background:C.bgHover,border:`1px solid ${C.border}`,borderRadius:4,minHeight:42}}>
          {members.length===0
            ?<span style={{fontSize:11,color:C.inkFaint}}>載入中…</span>
            :<div style={{display:"flex",flexWrap:"wrap",gap:6}}>
              {members.map(m=>{
                const sel=(f.owners||[]).includes(m);
                return(
                  <button type="button" key={m}
                    onClick={()=>setF(prev=>{const cur=prev.owners||[];return{...prev,owners:sel?cur.filter(x=>x!==m):[...cur,m]};})}
                    style={{...bSt(sel?C.accent:"transparent",sel?C.accent:C.border,sel?C.accentText:C.inkMid),padding:"4px 12px",fontSize:12,display:"flex",alignItems:"center",gap:5}}>
                    <Avatar name={m} size={14} members={members}/>{m}
                  </button>
                );
              })}
            </div>
          }
        </div>
      </Field>
      <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
        <button onClick={()=>onSave(changedFields(initial.current,f))} style={{...bSt(C.accent,C.accent,C.accentText),padding:"5px 14px",fontSize:11}}>儲存</button>
        <button onClick={onCancel} style={{...bSt(),padding:"5px 14px",fontSize:11}}>取消</button>
      </div>
    </div>
  );
}

const EMPTY_DATA={projects:[],members:[],templates:[],customRepairs:[],adminTasks:[]};

// ─── 主元件 ──────────────────────────────────────────────────
// ─── 通行碼畫面 ───────────────────────────────────────────────
function KeyGate({code,onDone}){
  const[value,setValue]=useState("");
  const[busy,setBusy]=useState(false);
  const[msg,setMsg]=useState("");
  async function submit(){
    const k=value.trim();
    if(!k||busy)return;
    setBusy(true);setMsg("");
    try{
      const res=await postGas({action:"login",key:k});
      if(res&&res.success===true){setKey(k);onDone();return;}
      setMsg(AUTH_TEXT[res&&res.error]||"驗證失敗，請稍後再試");
    }catch(e){setMsg(e.message||"連線失敗");}
    setBusy(false);
  }
  return(
    <div style={{position:"fixed",inset:0,zIndex:300,background:C.bg,display:"flex",alignItems:"center",justifyContent:"center",padding:16,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}>
      <div role="dialog" aria-label="團隊通行碼" style={{width:"100%",maxWidth:320,background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:20,display:"flex",flexDirection:"column",gap:12}}>
        <div style={{fontSize:11,letterSpacing:"0.12em",color:C.inkSoft}}>whatis Design</div>
        <div style={{fontSize:14,color:C.ink}}>請輸入團隊通行碼</div>
        <div style={{fontSize:11,color:C.inkSoft}}>{code==="AUTH_REQUIRED"?"每台裝置只需輸入一次。":AUTH_TEXT[code]}</div>
        <input type="password" autoComplete="current-password" aria-label="通行碼" value={value} autoFocus
          onChange={e=>{setValue(e.target.value);setMsg("");}} onKeyDown={e=>{if(e.key==="Enter")submit();}} style={iSt()}/>
        {msg&&<div style={{fontSize:11,color:C.warn}}>{msg}</div>}
        <button type="button" onClick={submit} disabled={busy} style={bSt(C.accent,C.accent,C.accentText)}>{busy?"驗證中…":"確認"}</button>
      </div>
    </div>
  );
}

function AdminLogin({onClose,onSuccess}){
  const[value,setValue]=useState("");
  const[busy,setBusy]=useState(false);
  const[msg,setMsg]=useState("");
  async function submit(){
    if(!value||busy)return;
    setBusy(true);setMsg("");
    try{
      if(!await backendHasAuth()){setMsg("後端尚未更新，暫時無法驗證管理員密碼");setBusy(false);return;}
      const res=await gasCall({action:"checkAdmin",adminKey:value});
      if(res&&res.success===true){onSuccess();return;}
      setMsg(res&&res.error==="ADMIN_FAILED"?"密碼錯誤，請再試一次":res&&res.error==="ADMIN_NOT_CONFIGURED"?"後端尚未設定管理員密碼":"驗證失敗，請稍後再試");
    }catch(e){setMsg(e.message||"連線失敗");}
    setBusy(false);
  }
  return(
    <Modal title="管理員登入" onClose={onClose}>
      <div style={{display:"flex",flexDirection:"column",gap:12}}>
        <Field label="請輸入管理員密碼">
          <input type="password" value={value} onChange={e=>{setValue(e.target.value);setMsg("");}}
            onKeyDown={e=>{if(e.key==="Enter")submit();}} placeholder="輸入密碼" style={iSt()} autoFocus/>
        </Field>
        {msg&&<div style={{fontSize:11,color:C.warn}}>{msg}</div>}
        <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
          <button onClick={onClose} style={bSt()}>取消</button>
          <button onClick={submit} disabled={busy} style={bSt(C.accent,C.accent,C.accentText)}>{busy?"驗證中…":"登入"}</button>
        </div>
      </div>
    </Modal>
  );
}

export default function App(){
  const[colorHex,setColorHex]=useState(()=>{try{return localStorage.getItem("wd_colorHex")||DEFAULT_HEX;}catch(e){return DEFAULT_HEX;}});
  const[data,setData]=useState(EMPTY_DATA);
  const{projects,members,templates,customRepairs,adminTasks}=data;
  const[loading,setLoading]=useState(true);
  const[loadError,setLoadError]=useState("");
  const[saving,setSaving]=useState(false);
  const[saveError,setSaveError]=useState("");
  const[syncing,setSyncing]=useState(false); // 背景同步中
  const[view,setView]=useState("overview");
  const[selected,setSelected]=useState(null);
  const[detailTab,setDetailTab]=useState("tasks");
  const[oTab,setOTab]=useState("list");
  const[showAdd,setShowAdd]=useState(false);
  const[editTask,setEditTask]=useState(null);
  const[taskDetail,setTaskDetail]=useState(null);
  const[newTask,setNewTask]=useState({name:"",owners:[],due:"",note:"",category:"設計",images:[]}); // owner 在 members 載入後由 useEffect 補上
  const[newProj,setNewProj]=useState({name:"",type:"室內",client:"",clientDetail:"",start:"",end:"",members:[]});
  const[customId,setCustomId]=useState("");
  const[editingId,setEditingId]=useState(false);
  const[dupIdError,setDupIdError]=useState(false);
  const[mounted,setMounted]=useState(false);
  const[confirmDel,setConfirmDel]=useState(null);
  const[confirmDeleteProject,setConfirmDeleteProject]=useState(null);
  const[conflicts,setConflicts]=useState([]); // 待使用者處理的資料衝突
  const[modal,setModal]=useState(null);
  const[showFuncMenu,setShowFuncMenu]=useState(false);
  const[showArchive,setShowArchive]=useState(false);
  const[newRepair,setNewRepair]=useState({desc:"",note:""});
  const[showAddRepair,setShowAddRepair]=useState(false);
  const[isAdmin,setIsAdmin]=useState(false);
  const[showAdminLogin,setShowAdminLogin]=useState(false);
  const[authCodeNeeded,setAuthCodeNeeded]=useState(""); // 非空字串時顯示通行碼畫面
  const[taskCatFilter,setTaskCatFilter]=useState("全部");
  const[collapsedCats,setCollapsedCats]=useState({});
  const[showEditInfo,setShowEditInfo]=useState(false);
  const[showTemplate,setShowTemplate]=useState(false);
  const[newRepairGlobal,setNewRepairGlobal]=useState({projectId:"",customProjectName:"",desc:"",note:"",assignedDate:"",owner:""});
  const[showAddRepairGlobal,setShowAddRepairGlobal]=useState(false);
  const[editRepairId,setEditRepairId]=useState(null);
  const[editRepairData,setEditRepairData]=useState(null);
  const[confirmRepairId,setConfirmRepairId]=useState(null);
  const funcRef=useRef(null);
  const saveTimer=useRef(null);
  const dataRef=useRef(EMPTY_DATA);   // 目前畫面資料（永遠最新）
  const baseRef=useRef(null);         // 最後一次確認的工作表內容
  const savingRef=useRef(false);
  const syncingRef=useRef(false);
  const editVersion=useRef(0);
  const lastSync=useRef(0);

  useEffect(()=>{setTimeout(()=>setMounted(true),60);},[]);
  useEffect(()=>{C=buildColors(colorHex);setMounted(m=>!m);setTimeout(()=>setMounted(m=>!m),10);},[colorHex]);
  useEffect(()=>{function h(e){if(funcRef.current&&!funcRef.current.contains(e.target))setShowFuncMenu(false);}document.addEventListener("mousedown",h);return()=>document.removeEventListener("mousedown",h);},[]);
  useEffect(()=>{authListener=setAuthCodeNeeded;loadAll();return()=>{authListener=null;};},[]);
  useEffect(()=>{if(members.length>0&&(newTask.owners||[]).length===0)setNewTask(t=>({...t,owners:[members[0]]}));},[members]);
  // 目前檢視的案件若已被刪除，返回總覽
  useEffect(()=>{if(!loading&&view==="detail"&&selected&&!projects.some(p=>p.id===selected))goBack();},[projects,view,selected,loading]);

  // 每 2 分鐘、切回畫面、恢復網路時同步；尚有未寫入變更時離開頁面會提醒
  // （以下函式只使用 ref 與 setState，可安全地在首次掛載時綁定）
  useEffect(()=>{
    const timer=setInterval(syncRemote,120000);
    const onVisible=()=>{if(document.visibilityState==="visible"&&Date.now()-lastSync.current>30000)syncRemote();};
    const onLeave=e=>{if(savingRef.current||pendingSheets().length){e.preventDefault();e.returnValue="";}};
    document.addEventListener("visibilitychange",onVisible);
    window.addEventListener("online",syncRemote);
    window.addEventListener("beforeunload",onLeave);
    return()=>{clearInterval(timer);clearTimeout(saveTimer.current);saveTimer.current=null;document.removeEventListener("visibilitychange",onVisible);window.removeEventListener("online",syncRemote);window.removeEventListener("beforeunload",onLeave);};
  },[]);

  function replaceData(next){dataRef.current=next;setData(next);}
  // 使用者的修改：更新畫面並排程儲存
  function userSet(key,value){
    const prev=dataRef.current;
    replaceData({...prev,[key]:typeof value==="function"?value(prev[key]):value});
    editVersion.current++;
    scheduleSave();
  }
  const setProjects=v=>userSet("projects",v);
  const setMembers=v=>userSet("members",v);
  const setTemplates=v=>userSet("templates",v);
  const setCustomRepairs=v=>userSet("customRepairs",v);
  const setAdminTasks=v=>userSet("adminTasks",v);

  async function loadAll(){
    setLoading(true);setLoadError("");
    try{
      const fresh=await readSheets(ALL_SHEETS,false);
      baseRef.current=fresh;replaceData(buildState(fresh));lastSync.current=Date.now();
    }catch(e){console.error(e);setLoadError(e.message||"讀取失敗");}
    finally{setLoading(false);}
  }

  function pendingSheets(){
    if(!baseRef.current)return[];
    return dirtySheets(serializeState(buildState(baseRef.current)),serializeState(dataRef.current));
  }
  function scheduleSave(delay=800){
    clearTimeout(saveTimer.current);
    saveTimer.current=setTimeout(()=>{saveTimer.current=null;runSave();},delay);
  }
  function addConflicts(list){if(list.length)setConflicts(q=>[...q,...list]);}

  // 先讀取最新資料 → 套用本次變更 → 只寫回有變更的工作表（同一時間只執行一次）
  async function runSave(){
    if(savingRef.current||!baseRef.current)return;
    clearTimeout(saveTimer.current);saveTimer.current=null;
    const snapshot=serializeState(dataRef.current);
    const orig=serializeState(buildState(baseRef.current));
    const dirty=dirtySheets(orig,snapshot);
    if(!dirty.length){setSaveError("");return;}
    savingRef.current=true;editVersion.current++;setSaving(true);
    const done={};let found=[],failure=null;
    try{
      const names=ALL_SHEETS.filter(s=>dirty.includes(s)||(CASE_SHEETS.includes(s)&&dirty.some(d=>CASE_SHEETS.includes(d))));
      const fresh=await readSheets(names,true);
      const shrunk=names.find(s=>isShrunk(s,baseRef.current[s],fresh[s]));
      if(shrunk)throw new Error(`${shrunk} 資料筆數異常減少，已停止寫入，請重新整理頁面確認`);
      const theirs=serializeState(buildState({...baseRef.current,...fresh}));
      const plan=planMerge(names,orig,snapshot,theirs,fresh);
      found=plan.conflicts;
      for(const s of names){
        if(isSheetChanged(fresh[s],plan.rows[s]))await sheetPut(s,plan.rows[s]);
        done[s]=plan.rows[s];
      }
    }catch(e){console.error(e);failure=e;}

    // 更新基準，並保留儲存期間使用者新做的修改
    const written=Object.keys(done);
    if(written.length){
      const nextBase={...baseRef.current,...done};
      const confirmed=serializeState(buildState(nextBase));
      const current=serializeState(dataRef.current);
      const rebased=planMerge(written,snapshot,current,confirmed,confirmed);
      baseRef.current=nextBase;
      replaceData(buildState({...current,...rebased.rows}));
      const settled=c=>c.type.startsWith("case")?CASE_SHEETS.every(s=>done[s]):!!done[c.sheet];
      addConflicts([...found.filter(settled),...rebased.conflicts]);
    }
    savingRef.current=false;setSaving(false);
    if(failure){setSaveError(failure.message||"儲存失敗");scheduleSave(20000);}
    else{setSaveError("");lastSync.current=Date.now();if(pendingSheets().length)scheduleSave();}
  }

  async function syncRemote(){
    if(!baseRef.current||savingRef.current||syncingRef.current)return;
    if(pendingSheets().length){runSave();return;}
    syncingRef.current=true;setSyncing(true);
    const version=editVersion.current;
    try{
      const fresh=await readSheets(ALL_SHEETS,false);
      if(version!==editVersion.current||savingRef.current)return; // 期間有新操作，放棄本次結果
      const shrunk=Object.keys(fresh).find(s=>isShrunk(s,baseRef.current[s],fresh[s]));
      if(shrunk){setSaveError(`${shrunk} 資料筆數異常減少，請重新整理頁面確認`);return;}
      baseRef.current={...baseRef.current,...fresh};
      replaceData(buildState(baseRef.current));
      setSaveError("");lastSync.current=Date.now();
    }catch(e){console.warn(e);}
    finally{syncingRef.current=false;setSyncing(false);}
  }

  function resolveConflict(keepMine){
    const c=conflicts[0];
    setConflicts(q=>q.slice(1));
    if(!c||!keepMine)return;
    replaceData(buildState(applyMine(serializeState(dataRef.current),c,new Date().toISOString())));
    editVersion.current++;
    scheduleSave();
  }

  const proj=selected?projects.find(p=>p.id===selected):null;

  function updateProjects(next){setProjects(next);}
  function applyColor(hex){C=buildColors(hex);setColorHex(hex);try{localStorage.setItem("wd_colorHex",hex);}catch(e){}setModal(null);}
  function saveMembers(list,initial){
    setMembers(cur=>[...cur.filter(m=>!(initial.includes(m)&&!list.includes(m))),...list.filter(m=>!initial.includes(m)&&!cur.includes(m))]);
    setModal(null);
  }
  function updateRepair(pid,rid,status){updateGlobalRepair(pid,rid,{status});}

  // ── 行政任務管理 ──
  function addAdminTask(task){
    const now=new Date().toISOString();
    const item={id:Date.now(),name:task.name,owners:task.owners||[],due:task.due||"",done:false,note:task.note||"",updatedAt:now};
    setAdminTasks(prev=>[...prev,item]);
  }
  function toggleAdminTask(id){setAdminTasks(prev=>prev.map(t=>t.id===id?{...t,done:!t.done,updatedAt:new Date().toISOString()}:t));}
  function updateAdminTask(id,updates){setAdminTasks(prev=>prev.map(t=>t.id===id?{...t,...updates,updatedAt:new Date().toISOString()}:t));}
  function deleteAdminTask(id){setAdminTasks(prev=>prev.filter(t=>t.id!==id));}

  // ── 全域修繕管理 ──
  function moveGlobalRepair(oldPid,rid,newData){
    const item={id:Date.now(),desc:newData.desc,note:newData.note||"",status:newData.status||"待安排",assignedDate:newData.assignedDate||"",owner:newData.owner||""};
    const newPid=newData.projectId;
    if(oldPid==="__custom__")setCustomRepairs(prev=>prev.filter(r=>r.id!==rid));
    setProjects(prev=>prev.map(p=>{
      if(p.id===oldPid)return{...p,repairs:(p.repairs||[]).filter(r=>r.id!==rid)};
      if(p.id===newPid)return{...p,repairs:[...(p.repairs||[]),item]};
      return p;
    }));
    if(newPid==="__custom__")setCustomRepairs(prev=>[...prev,{...item,customProjectName:newData.customProjectName||""}]);
  }

  function addGlobalRepair(repair){
    const now=Date.now();
    const newRepairItem={id:now,desc:repair.desc,note:repair.note||"",status:"待安排",assignedDate:repair.assignedDate||"",owner:repair.owner||""};

    if(repair.projectId==="__custom__"){
      // 手動輸入：存入 customRepairs（獨立 state，不污染 Projects）
      const customName=repair.customProjectName||"手動輸入案件";
      setCustomRepairs(prev=>[...prev,{...newRepairItem,customProjectName:customName}]);
    }else{
      const pid=repair.projectId;
      const next=projects.map(p=>p.id===pid?{...p,repairs:[...(p.repairs||[]),newRepairItem]}:p);
      updateProjects(next);
    }
  }
  function updateGlobalRepair(pid,rid,updates){
    if(pid==="__custom__"){
      setCustomRepairs(prev=>prev.map(r=>r.id===rid?{...r,...updates}:r));
      return;
    }
    const next=projects.map(p=>p.id===pid?{...p,repairs:(p.repairs||[]).map(r=>r.id===rid?{...r,...updates}:r)}:p);
    updateProjects(next);
  }
  function deleteGlobalRepair(pid,rid){
    if(pid==="__custom__"){
      setCustomRepairs(prev=>prev.filter(r=>r.id!==rid));
      return;
    }
    const next=projects.map(p=>p.id===pid?{...p,repairs:(p.repairs||[]).filter(r=>r.id!==rid)}:p);
    updateProjects(next);
  }

  function addProject(){
    if(!newProj.name||!newProj.start||!newProj.end)return;
    const yr=new Date().getFullYear().toString().slice(2);
    const n=String(projects.filter(p=>p.type===newProj.type).length+1).padStart(2,"0");
    const autoId=`${newProj.type==="建築"?"A":"I"}_${yr}${n}`;
    const finalId=editingId&&customId.trim()?customId.trim():autoId;
    // 驗證 ID 不重複
    if(projects.some(p=>p.id===`WD_${finalId}`)){
      setDupIdError(true);return;
    }
    setDupIdError(false);
    const next=[...projects,{...newProj,id:`WD_${finalId}`,status:"規劃中",tasks:[],repairs:[],archived:false,milestones:{design:defaultDesignMS(),construction:defaultConstructionMS()},template:""}];
    updateProjects(next);setNewProj({name:"",type:"室內",client:"",clientDetail:"",start:"",end:"",members:[]});setCustomId("");setEditingId(false);setView("overview");
  }

  function addTask(pid){
    if(!newTask.name)return;
    const now=new Date().toISOString();
    const next=projects.map(p=>p.id===pid?{...p,tasks:[...p.tasks,{id:Date.now(),...newTask,owners:newTask.owners||[],done:false,subtasks:[],images:newTask.images||[],updatedAt:now}]}:p);
    updateProjects(next);setNewTask({name:"",owners:members.length>0?[members[0]]:[],due:"",note:"",category:"設計",images:[]});setShowAdd(false);
  }

  function toggle(pid,tid){const now=new Date().toISOString();updateProjects(projects.map(p=>p.id===pid?{...p,tasks:p.tasks.map(t=>t.id===tid?{...t,done:!t.done,updatedAt:now}:t)}:p));}
  function delTask(pid,tid){updateProjects(projects.map(p=>p.id===pid?{...p,tasks:p.tasks.filter(t=>t.id!==tid)}:p));setConfirmDel(null);}
  function saveEdit(pid,tid,u){if(Object.keys(u).length){const now=new Date().toISOString();updateProjects(projects.map(p=>p.id===pid?{...p,tasks:p.tasks.map(t=>t.id===tid?{...t,...u,updatedAt:now}:t)}:p));}setEditTask(null);}
  function updateTaskDetail(pid,tid,change){const now=new Date().toISOString();setProjects(prev=>prev.map(p=>p.id===pid?{...p,tasks:p.tasks.map(t=>t.id===tid?{...change(t),updatedAt:now}:t)}:p));}
  function addRepair(pid){if(!newRepair.desc)return;updateProjects(projects.map(p=>p.id===pid?{...p,repairs:[...(p.repairs||[]),{id:Date.now(),desc:newRepair.desc,note:newRepair.note,status:"待安排"}]}:p));setNewRepair({desc:"",note:""});setShowAddRepair(false);}
  function updateMilestones(pid,from,to){setProjects(prev=>prev.map(p=>p.id===pid?{...p,milestones:merge3(from,to,p.milestones,"mine").value}:p));}
  function reorderTasks(pid, fromId, toId){
    const next=projects.map(p=>{
      if(p.id!==pid)return p;
      const tasks=[...p.tasks];
      const fromIdx=tasks.findIndex(t=>t.id===fromId);
      const toIdx=tasks.findIndex(t=>t.id===toId);
      if(fromIdx===-1||toIdx===-1)return p;
      const[moved]=tasks.splice(fromIdx,1);
      tasks.splice(toIdx,0,moved);
      return{...p,tasks};
    });
    setProjects(next);
  }

  function reorderSubtasks(pid, tid, fromId, toId){
    const next=projects.map(p=>{
      if(p.id!==pid)return p;
      return{...p,tasks:p.tasks.map(t=>{
        if(t.id!==tid)return t;
        const subs=[...(t.subtasks||[])];
        const fromIdx=subs.findIndex(s=>s.id===fromId);
        const toIdx=subs.findIndex(s=>s.id===toId);
        if(fromIdx===-1||toIdx===-1)return t;
        const[moved]=subs.splice(fromIdx,1);
        subs.splice(toIdx,0,moved);
        return{...t,subtasks:subs};
      })};
    });
    setProjects(next);
  }

  function archiveProject(pid){updateProjects(projects.map(p=>p.id===pid?{...p,archived:true,status:"完成"}:p));goBack();}
  function saveEditInfo(pid,f){updateProjects(projects.map(p=>p.id===pid?{...p,...f}:p));setShowEditInfo(false);}
  function saveTemplate(name){
    if(!proj)return;
    const taskData=proj.tasks.map(t=>({name:t.name,category:t.category,note:t.note}));
    const next=[...templates.filter(t=>t.name!==name),{name,tasks:taskData}];
    setTemplates(next);setShowTemplate(false);
  }
  function applyTemplate(tpl){
    if(!proj)return;
    const newTasks=tpl.tasks.map((t,i)=>({id:Date.now()+i,projectId:proj.id,name:t.name,owner:members[0]||"",due:"",done:false,note:t.note||"",category:t.category||"設計",subtasks:[],images:[],owners:t.owners||[members[0]||""],updatedAt:new Date().toISOString()}));
    updateProjects(projects.map(p=>p.id===proj.id?{...p,tasks:[...p.tasks,...newTasks]}:p));
    setShowTemplate(false);
  }
  function goBack(){setView("overview");setSelected(null);setShowAdd(false);setEditTask(null);setConfirmDel(null);setTaskDetail(null);setShowEditInfo(false);setShowTemplate(false);setDetailTab("tasks");setTaskCatFilter("全部");setShowAddRepair(false);setCollapsedCats({});setConfirmDeleteProject(null);}
  function toggleCat(cat){setCollapsedCats(c=>({...c,[cat]:!c[cat]}));}

  const activeProjects=projects.filter(p=>!p.archived);
  const archivedProjects=projects.filter(p=>p.archived);
  const today=new Date().toISOString().slice(0,10);
  const overdueT=activeProjects.reduce((a,p)=>a+p.tasks.filter(t=>t.due&&!t.done&&t.due<today).length,0);
  // 修繕進行：合併所有專案修繕 + 手動修繕，排除已完成
  const allRepairsForBadge=[
    ...[...activeProjects,...projects.filter(p=>p.archived)].flatMap(p=>(p.repairs||[]).map(r=>({...r,projId:p.id}))),
    ...(customRepairs||[]).map(r=>({...r,projId:"__custom__"}))
  ];
  const repairT=allRepairsForBadge.filter(r=>r.status!=="已完成").length;
  const adminT=adminTasks.filter(t=>!t.done).length;
  const payT=activeProjects.reduce((a,p)=>a+p.tasks.filter(t=>isPayment(t.name)&&!t.done).length,0);
  const totalT=activeProjects.reduce((a,p)=>a+p.tasks.length,0);
  const doneT=activeProjects.reduce((a,p)=>a+p.tasks.filter(t=>t.done).length,0);

  const yr=new Date().getFullYear().toString().slice(2);
  const nn=String(projects.filter(p=>p.type===newProj.type).length+1).padStart(2,"0");
  const autoId=`${newProj.type==="建築"?"A":"I"}_${yr}${nn}`;
  const displayId=editingId?customId:autoId;

  // 任務分類篩選
  const liveDetail=taskDetail&&proj?proj.tasks.find(t=>t.id===taskDetail.id):null;
  const filteredTasks=(proj?.tasks||[]).filter(t=>taskCatFilter==="全部"||t.category===taskCatFilter);
  // groupedTasks removed (unused)

  // 通行碼通過後：尚未讀到資料就重新讀取，否則續傳未儲存的修改
  function afterLogin(){
    setAuthCodeNeeded("");
    if(!baseRef.current)loadAll();
    else if(pendingSheets().length)runSave();
    else syncRemote();
  }
  const keyGate=authCodeNeeded?<KeyGate code={authCodeNeeded} onDone={afterLogin}/>:null;
  function signOutDevice(){
    if(pendingSheets().length||savingRef.current){setSaveError("尚有未儲存的變更，請待儲存完成後再清除通行碼");return;}
    setKey("");window.location.reload();
  }

  if(keyGate&&!baseRef.current)return keyGate;

  if(loading)return(<div style={{minHeight:"100vh",background:C.bg,display:"flex",alignItems:"center",justifyContent:"center",flexDirection:"column",gap:10}}><div style={{fontSize:13,color:C.inkSoft,letterSpacing:"0.1em"}}>載入中…</div><div style={{fontSize:10,color:C.inkFaint}}>正在從 Google Sheets 讀取資料</div></div>);

  if(loadError)return(<div style={{minHeight:"100vh",background:C.bg,display:"flex",alignItems:"center",justifyContent:"center",flexDirection:"column",gap:12,padding:16,textAlign:"center",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}><div style={{fontSize:13,color:C.inkMid}}>資料讀取失敗：{loadError}</div><div style={{fontSize:11,color:C.inkFaint}}>為避免覆蓋既有資料，讀取成功前暫停編輯。</div><button onClick={loadAll} style={bSt(C.accent,C.accent,C.accentText)}>重新讀取</button></div>);

  return(
    <div style={{minHeight:"100vh",background:C.bg,color:C.ink,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif",display:"flex",flexDirection:"column"}}>
      {keyGate}
      <SavingBadge saving={saving} error={saveError} syncing={syncing} onRetry={()=>{if(pendingSheets().length)runSave();else syncRemote();}}/>

      {/* Modals */}
      {modal==="color"&&<ColorPanel onClose={()=>setModal(null)} onApply={applyColor} currentHex={colorHex}/>}
      {modal==="member"&&<MemberPanel members={members} onClose={()=>setModal(null)} onSave={saveMembers}/>}
      {modal==="overdue"&&<OverdueModal projects={activeProjects} onClose={()=>setModal(null)}/>}
      {modal==="payment"&&<PaymentModal projects={activeProjects} onClose={()=>setModal(null)}/>}
      {modal==="repair"&&<RepairModal projects={[...activeProjects,...projects.filter(p=>p.archived)]} customRepairs={customRepairs} onClose={()=>setModal(null)} onUpdate={updateRepair}/>}
      {liveDetail&&<TaskDetailModal key={liveDetail.id} task={liveDetail} onClose={()=>setTaskDetail(null)} onUpdate={change=>updateTaskDetail(proj.id,liveDetail.id,change)} members={members} onReorderSub={(fId,tId)=>reorderSubtasks(proj.id,liveDetail.id,fId,tId)}/>}
      {/* 衝突解決 Modal */}
      {conflicts.length>0&&<ConflictModal conflict={conflicts[0]} count={conflicts.length} onResolve={resolveConflict}/>}
      {showAdminLogin&&<AdminLogin onClose={()=>setShowAdminLogin(false)} onSuccess={()=>{setIsAdmin(true);setShowAdminLogin(false);}}/>}
      {showEditInfo&&proj&&<EditInfoModal proj={proj} onClose={()=>setShowEditInfo(false)} onSave={f=>saveEditInfo(proj.id,f)}/>}
      {showTemplate&&proj&&<TemplateModal proj={proj} templates={templates} onClose={()=>setShowTemplate(false)} onSaveTemplate={saveTemplate} onApplyTemplate={applyTemplate}/>}

      {/* Header */}
      <header style={{background:C.bgSunk,borderBottom:`1px solid ${C.border}`,padding:"0 12px",height:52,display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:20,gap:8}}>
        <div style={{display:"flex",alignItems:"center",gap:8,flex:1,minWidth:0}}>
          <span style={{fontSize:10,letterSpacing:"0.12em",color:C.inkSoft,fontWeight:500,flexShrink:0}}>whatis</span>
          <span style={{color:C.border,fontSize:14,fontWeight:100,flexShrink:0}}>|</span>
          <span style={{fontSize:12,color:C.inkMid,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",minWidth:0}}>{view==="overview"?"專案進度總表":view==="new"?"新增專案":proj?.name}</span>
          {view==="detail"&&proj&&<span style={{flexShrink:0}}><StatusBadge status={proj.status}/></span>}
          {isAdmin&&<span style={{fontSize:9,color:C.warn,border:`1px solid ${C.warn}`,padding:"2px 6px",borderRadius:2,letterSpacing:"0.06em",flexShrink:0}}>管理員</span>}
        </div>
        <div style={{display:"flex",gap:4,alignItems:"center",flexShrink:0}}>
          {view!=="overview"&&<button onClick={goBack} style={bSt()}>← 返回</button>}
          {view==="overview"&&<button onClick={()=>setView("new")} style={bSt(C.accent,C.accent,C.accentText)}>＋ 新增專案</button>}
          {view==="detail"&&<button onClick={()=>{setShowAdd(true);setDetailTab("tasks");}} style={bSt(C.accent,C.accent,C.accentText)}>＋ 新增任務</button>}
          <button onClick={()=>window.open(window.location.href,"wd-float","width=420,height=640,resizable=yes,scrollbars=yes,toolbar=no,menubar=no,location=no,status=no")} style={{background:"none",border:"none",color:C.inkMid,cursor:"pointer",padding:"6px 8px",fontSize:13,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif",letterSpacing:"0.02em"}} title="開啟小視窗">⊞&#xFE0E;</button>
          <div style={{position:"relative"}} ref={funcRef}>
            <button onClick={()=>setShowFuncMenu(!showFuncMenu)} style={{background:"none",border:"none",color:C.inkMid,cursor:"pointer",padding:"6px 10px",fontSize:14,fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}>⚙&#xFE0E;</button>
            {showFuncMenu&&(<div style={{position:"absolute",right:0,top:"calc(100% + 6px)",background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,minWidth:140,boxShadow:"0 4px 16px rgba(0,0,0,0.12)",zIndex:30}}>{[{icon:"🎨",label:"調整配色",action:()=>{setModal("color");setShowFuncMenu(false);}},{icon:"👥",label:"人員管理",action:()=>{setModal("member");setShowFuncMenu(false);}},{icon:"🔄",label:"重新整理",action:()=>{syncRemote();setShowFuncMenu(false);}},{icon:isAdmin?"🔓":"🔐",label:isAdmin?"登出管理員":"管理員登入",action:()=>{if(isAdmin){setIsAdmin(false);}else{setShowAdminLogin(true);}setShowFuncMenu(false);}},...(getKey()?[{icon:"🔑",label:"清除本機通行碼",action:()=>{setShowFuncMenu(false);signOutDevice();}}]:[])].map(item=>(<button key={item.label} onClick={item.action} style={{display:"flex",alignItems:"center",gap:8,width:"100%",padding:"10px 14px",background:"none",border:"none",color:C.inkMid,cursor:"pointer",fontSize:12,textAlign:"left",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}><span>{item.icon}</span><span>{item.label}</span></button>))}</div>)}
          </div>
        </div>
      </header>

      <main style={{flex:1,padding:"14px",maxWidth:1060,width:"100%",margin:"0 auto",boxSizing:"border-box"}}>

        {/* ══ 總表 ══ */}
        {view==="overview"&&(<div style={{opacity:mounted?1:0,transition:"opacity 0.5s"}}>
          <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8,marginBottom:20}}>
            {[{label:"進行中",value:activeProjects.filter(p=>p.status==="進行中").length,sub:"個專案",click:null},{label:"任務完成",value:`${doneT}／${totalT}`,sub:"",click:null},{label:"逾期任務",value:overdueT,sub:"個",warn:overdueT>0,click:()=>setModal("overdue")},{label:"修繕進行",value:repairT,sub:"項",warn:repairT>0,click:()=>{setOTab("repairs");}},{label:"行政待辦",value:adminT,sub:"項",warn:adminT>0,click:()=>setOTab("admin")},{label:"待請款",value:payT,sub:"筆",warn:payT>0,click:()=>setModal("payment")}].map(s=>(<div key={s.label} onClick={s.click||undefined} style={{background:C.bgRaised,border:`1px solid ${s.warn?"#A07060":C.border}`,borderRadius:6,padding:"12px 14px",boxShadow:"0 1px 3px rgba(0,0,0,0.08)",cursor:s.click?"pointer":"default",transition:"background 0.15s"}} onMouseEnter={e=>{if(s.click)e.currentTarget.style.background=C.bgHover;}} onMouseLeave={e=>{if(s.click)e.currentTarget.style.background=C.bgRaised;}}><div style={{fontSize:22,fontWeight:300,color:s.warn?C.warn:C.ink,letterSpacing:"-0.02em"}}>{s.value}</div><div style={{fontSize:9,color:C.inkFaint,marginTop:3,letterSpacing:"0.1em"}}>{s.label}{s.sub?` ${s.sub}`:""}</div>{s.click&&<div style={{fontSize:9,color:C.inkFaint,marginTop:2}}>點擊查看 →</div>}</div>))}
          </div>
          <TabBar tabs={[["list","清單"],["gantt","甘特圖"],["repairs","修繕管理"],["admin","行政任務"]]} active={oTab} onChange={setOTab}/>
          {oTab==="list"&&(<div style={{display:"flex",flexDirection:"column",gap:6,marginTop:8}}>
            {activeProjects.map((p,i)=>{const pc=pct(p.tasks);const days=daysLeft(p.end);return(<div key={p.id} onClick={()=>{setSelected(p.id);setView("detail");setDetailTab("tasks");setTaskDetail(null);setEditTask(null);setConfirmDel(null);}} style={{padding:"13px 14px",background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,cursor:"pointer",boxShadow:"0 1px 2px rgba(0,0,0,0.06)",opacity:mounted?1:0,transform:mounted?"none":"translateY(5px)",transition:`opacity 0.4s ${i*0.06}s, transform 0.4s ${i*0.06}s, background 0.15s`}} onMouseEnter={e=>e.currentTarget.style.background=C.bgHover} onMouseLeave={e=>e.currentTarget.style.background=C.bgRaised}><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}><span style={{width:20,height:20,borderRadius:3,background:C.accent,display:"flex",alignItems:"center",justifyContent:"center",fontSize:8,color:C.accentText,flexShrink:0}}>{typeTag(p.type)}</span><span style={{fontSize:10,color:C.inkFaint,flexShrink:0}}>{p.id}</span><span style={{fontSize:13,color:C.ink,fontWeight:500,flex:1}}>{p.name}</span><StatusBadge status={p.status}/></div><div style={{display:"flex",alignItems:"center",gap:8,marginBottom:6}}><div style={{flex:1,height:3,background:C.bgSunk,borderRadius:2}}><div style={{width:`${pc}%`,height:"100%",background:pc===100?C.ok:C.accentMid,borderRadius:2,transition:"width 0.7s"}}/></div><span style={{fontSize:10,color:C.inkFaint,flexShrink:0}}>{pc}%</span><span style={{fontSize:10,color:C.inkFaint}}>·</span><span style={{fontSize:10,color:C.inkSoft,flexShrink:0}}>{fmt(p.end)}</span><span style={{fontSize:10,color:days<0?C.warn:days<30?"#7A6A30":C.inkFaint,flexShrink:0}}>{days<0?`逾 ${Math.abs(days)}天`:`剩 ${days}天`}</span></div>{p.members&&p.members.length>0&&(<div style={{display:"flex",alignItems:"center",gap:4}}><span style={{fontSize:9,color:C.inkFaint,marginRight:2}}>負責</span>{p.members.map((m,mi)=>(<div key={mi} style={{display:"flex",alignItems:"center",gap:3}}><Avatar name={m} size={15} members={members}/><span style={{fontSize:10,color:C.inkSoft}}>{SHORT(m)}</span></div>))}</div>)}</div>);})}
          </div>)}
          {oTab==="gantt"&&<div style={{marginTop:4}}><GanttChart projects={activeProjects} members={members}/></div>}

          {/* ══ 修繕管理 Tab ══ */}
          {oTab==="admin"&&(<AdminTaskTab
            tasks={adminTasks}
            members={members}
            onAdd={addAdminTask}
            onToggle={toggleAdminTask}
            onUpdate={updateAdminTask}
            onDelete={deleteAdminTask}
          />)}

          {oTab==="repairs"&&(<RepairTab
            projects={[...activeProjects,...archivedProjects]}
            customRepairs={customRepairs}
            members={members}
            showAddRepairGlobal={showAddRepairGlobal}
            setShowAddRepairGlobal={setShowAddRepairGlobal}
            newRepairGlobal={newRepairGlobal}
            setNewRepairGlobal={setNewRepairGlobal}
            editRepairId={editRepairId}
            setEditRepairId={setEditRepairId}
            editRepairData={editRepairData}
            setEditRepairData={setEditRepairData}
            confirmRepairId={confirmRepairId}
            setConfirmRepairId={setConfirmRepairId}
            onAdd={addGlobalRepair}
            onUpdate={updateGlobalRepair}
            onDelete={deleteGlobalRepair}
            onMoveRepair={moveGlobalRepair}
          />)}

          {archivedProjects.length>0&&(<div style={{marginTop:20}}><button onClick={()=>setShowArchive(!showArchive)} style={{display:"flex",alignItems:"center",gap:6,background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:11,padding:"6px 0",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif"}}><span style={{transition:"transform 0.2s",display:"inline-block",transform:showArchive?"rotate(90deg)":"rotate(0deg)"}}>▶</span>封存案件（{archivedProjects.length}）</button>{showArchive&&(<div style={{display:"flex",flexDirection:"column",gap:4,marginTop:6}}>{archivedProjects.map(p=>(<div key={p.id} style={{padding:"10px 14px",background:C.bgSunk,border:`1px solid ${C.borderLight}`,borderRadius:5,display:"flex",alignItems:"center",gap:8}}><span style={{width:17,height:17,borderRadius:2,background:C.inkFaint,display:"flex",alignItems:"center",justifyContent:"center",fontSize:7,color:C.bg}}>{typeTag(p.type)}</span><span style={{fontSize:10,color:C.inkFaint}}>{p.id}</span><span style={{fontSize:12,color:C.inkSoft,flex:1}}>{p.name}</span><span style={{fontSize:10,color:C.inkFaint}}>{fmt(p.end)}</span><button onClick={e=>{e.stopPropagation();updateProjects(projects.map(pp=>pp.id===p.id?{...pp,archived:false,status:"進行中"}:pp));}} style={{...bSt(),padding:"3px 8px",fontSize:10,flexShrink:0}}>恢復</button>{isAdmin&&(confirmDeleteProject===p.id
  ?<><button onClick={e=>{e.stopPropagation();updateProjects(projects.filter(pp=>pp.id!==p.id));setConfirmDeleteProject(null);}} style={{...bSt(),padding:"3px 8px",fontSize:10,flexShrink:0,color:C.warn,borderColor:C.warn}}>確認刪除</button>
    <button onClick={e=>{e.stopPropagation();setConfirmDeleteProject(null);}} style={{...bSt(),padding:"3px 8px",fontSize:10,flexShrink:0}}>取消</button></>
  :<button onClick={e=>{e.stopPropagation();setConfirmDeleteProject(p.id);}} style={{...bSt(),padding:"3px 8px",fontSize:10,flexShrink:0,color:C.warn,borderColor:C.warn}}>刪除</button>
)}</div>))}</div>)}</div>)}
        </div>)}

        {/* ══ 詳情 ══ */}
        {view==="detail"&&proj&&(<div style={{opacity:mounted?1:0,transition:"opacity 0.3s"}}>

          {/* 資訊欄 */}
          <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"14px 18px",marginBottom:10,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:10}}>
              <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,flex:1}}>
                {[["案件編號",proj.id],["業主",proj.client||"—"],["類型",proj.type]].map(([l,v])=>(<div key={l}><div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:4}}>{l}</div><div style={{fontSize:12,color:C.inkMid}}>{v}</div></div>))}
              </div>
              <button onClick={()=>setShowEditInfo(true)} style={{...bSt(),padding:"4px 10px",fontSize:11,marginLeft:10,flexShrink:0}}>編輯</button>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(2,1fr)",gap:12,marginBottom:proj.clientDetail?10:0}}>
              {[["開始",fmt(proj.start)],["預計完成",fmt(proj.end)]].map(([l,v])=>(<div key={l}><div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:4}}>{l}</div><div style={{fontSize:12,color:C.inkMid}}>{v}</div></div>))}
            </div>
            {proj.clientDetail&&<div style={{fontSize:11,color:C.inkFaint,padding:"6px 10px",background:C.bgSunk,borderRadius:3}}>{proj.clientDetail}</div>}
          </div>

          {/* 任務完成總覽 */}
          <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"12px 18px",marginBottom:10,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
            <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
              <span style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em"}}>整體進度</span>
              <span style={{fontSize:10,color:C.inkSoft}}>{proj.tasks.filter(t=>t.done).length}/{proj.tasks.length} 完成 · {pct(proj.tasks)}%</span>
            </div>
            <div style={{height:3,background:C.bgSunk,borderRadius:2,marginBottom:0}}><div style={{width:`${pct(proj.tasks)}%`,height:"100%",background:C.accentMid,borderRadius:2,transition:"width 0.8s"}}/></div>
          </div>

          {/* 里程碑 */}
          <MilestonePanel key={proj.id} milestones={proj.milestones||{design:defaultDesignMS(),construction:defaultConstructionMS()}} onChange={(from,to)=>updateMilestones(proj.id,from,to)}/>

          {/* 狀態 + 操作 */}
          <div style={{display:"flex",gap:6,marginBottom:12,alignItems:"center",flexWrap:"wrap"}}>
            <span style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginRight:4}}>狀態</span>
            {STATUS_LIST.map(s=>(<button key={s} onClick={()=>updateProjects(projects.map(p=>p.id===proj.id?{...p,status:s}:p))} style={{...bSt(proj.status===s?C.accent:"transparent",proj.status===s?C.accent:C.border,proj.status===s?C.accentText:C.inkSoft),padding:"4px 10px",fontSize:11}}>{s}</button>))}
            <div style={{flex:1}}/>
            <button onClick={()=>setShowTemplate(true)} style={{...bSt(),padding:"4px 10px",fontSize:11}}>📋 範本</button>
            <button onClick={()=>archiveProject(proj.id)} style={{...bSt(),padding:"4px 10px",fontSize:11,color:C.warn}}>封存</button>
          </div>

          <TabBar tabs={[["tasks","任務清單"],["gantt_local","甘特圖"]]} active={detailTab} onChange={setDetailTab}/>

          {/* ── 任務清單 ── */}
          {detailTab==="tasks"&&(<div style={{marginTop:8}}>
            {/* 新增表單 */}
            {showAdd&&(<div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"12px 14px",marginBottom:8,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
              <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
                <Field label="任務名稱"><input placeholder="輸入任務名稱" value={newTask.name} onChange={e=>setNewTask({...newTask,name:e.target.value})} style={iSt()}/></Field>
                <Field label="期限（選填）"><input type="date" value={newTask.due} onChange={e=>setNewTask({...newTask,due:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
                <Field label="類別"><select value={newTask.category} onChange={e=>setNewTask({...newTask,category:e.target.value})} style={sSt()}>{TASK_CATEGORIES.map(c=><option key={c}>{c}</option>)}</select></Field>
                <Field label="備註"><input placeholder="選填" value={newTask.note} onChange={e=>setNewTask({...newTask,note:e.target.value})} style={iSt()}/></Field>
              </div>
              {/* 負責人多選 */}
              <Field label="負責人（可多選）">
                <div style={{padding:"8px 10px",background:C.bgHover,border:`1px solid ${C.border}`,borderRadius:4,minHeight:42}}>
                  {members.length===0
                    ?<span style={{fontSize:11,color:C.inkFaint}}>載入人員中…</span>
                    :<div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                      {members.map(m=>{const sel=(newTask.owners||[]).includes(m);return(
                        <button type="button" key={m}
                          onClick={()=>setNewTask(prev=>{const cur=prev.owners||[];return {...prev,owners:sel?cur.filter(x=>x!==m):[...cur,m]};})}
                          style={{...bSt(sel?C.accent:"transparent",sel?C.accent:C.border,sel?C.accentText:C.inkMid),padding:"4px 12px",fontSize:12,display:"flex",alignItems:"center",gap:5}}>
                          <Avatar name={m} size={14} members={members}/>{m}
                        </button>
                      );})}
                    </div>
                  }
                </div>
              </Field>
              {/* 上傳圖片 */}
              <NewTaskImageUpload images={newTask.images||[]} onUpload={async(file)=>{
                const result=await uploadImage(file);
                if(result.success){setNewTask(prev=>({...prev,images:[...(prev.images||[]),{fileId:result.fileId,viewUrl:result.viewUrl,thumbUrl:result.thumbUrl,fileName:result.fileName}]}));}
              }} onDelete={async(fileId,i)=>{
                setNewTask(prev=>({...prev,images:(prev.images||[]).filter((_,idx)=>idx!==i)}));
                await deleteImage(fileId);
              }}/>
              <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
                <button type="button" onClick={()=>addTask(proj.id)} style={bSt(C.accent,C.accent,C.accentText)}>確認新增</button>
                <button type="button" onClick={()=>setShowAdd(false)} style={bSt()}>取消</button>
              </div>
            </div>)}

            {/* 分類篩選 */}
            <div style={{display:"flex",gap:6,marginBottom:8}}>
              {["全部",...TASK_CATEGORIES].map(cat=>(<button key={cat} onClick={()=>{setTaskCatFilter(cat);setConfirmDel(null);setEditTask(null);}} style={{...bSt(taskCatFilter===cat?C.accent:"transparent",taskCatFilter===cat?C.accent:C.border,taskCatFilter===cat?C.accentText:C.inkSoft),padding:"4px 12px",fontSize:11}}>{cat}</button>))}
            </div>

            {/* 任務列表 */}
            {taskCatFilter==="全部"
              ? TASK_CATEGORIES.map(cat=>{
                  const catTasks=proj.tasks.filter(t=>t.category===cat);
                  if(!catTasks.length)return null;
                  return(
                    <div key={cat} style={{marginBottom:8}}>
                      <button onClick={()=>toggleCat(cat)} style={{display:"flex",alignItems:"center",gap:6,background:"none",border:"none",color:C.inkSoft,cursor:"pointer",fontSize:11,padding:"5px 0",fontFamily:"'微軟正黑體','Microsoft JhengHei',sans-serif",marginBottom:4}}>
                        <span style={{transition:"transform 0.2s",display:"inline-block",transform:collapsedCats[cat]?"rotate(-90deg)":"rotate(0deg)"}}>▾</span>
                        {cat}（{catTasks.filter(t=>t.done).length}/{catTasks.length}）
                      </button>
                      {!collapsedCats[cat]&&<TaskList tasks={catTasks} proj={proj} members={members} editTask={editTask} confirmDel={confirmDel} setEditTask={setEditTask} setConfirmDel={setConfirmDel} toggle={toggle} delTask={delTask} saveEdit={saveEdit} setTaskDetail={setTaskDetail} onReorder={(fId,tId)=>reorderTasks(proj.id,fId,tId)}/>}
                    </div>
                  );
                })
              : <TaskList tasks={filteredTasks} proj={proj} members={members} editTask={editTask} confirmDel={confirmDel} setEditTask={setEditTask} setConfirmDel={setConfirmDel} toggle={toggle} delTask={delTask} saveEdit={saveEdit} setTaskDetail={setTaskDetail} onReorder={(fId,tId)=>reorderTasks(proj.id,fId,tId)}/>
            }
            {proj.tasks.length===0&&<div style={{padding:"32px",textAlign:"center",color:C.inkFaint,fontSize:12}}>尚無任務</div>}
          </div>)}


          {detailTab==="gantt_local"&&<div style={{marginTop:8}}><ProjectGantt project={proj} members={members}/></div>}
        </div>)}

        {/* ══ 新增專案 ══ */}
        {view==="new"&&(<div style={{maxWidth:540,margin:"0 auto",opacity:mounted?1:0,transition:"opacity 0.3s"}}>
          <div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.22em",marginBottom:20}}>NEW PROJECT</div>
          <div style={{display:"flex",flexDirection:"column",gap:14}}>
            <Field label="專案名稱"><input placeholder="例：山居案" value={newProj.name} onChange={e=>setNewProj({...newProj,name:e.target.value})} style={iSt()}/></Field>
            <Field label="業主 / 委託方"><input placeholder="選填" value={newProj.client} onChange={e=>setNewProj({...newProj,client:e.target.value})} style={iSt()}/></Field>
            <Field label="業主細部資訊"><textarea placeholder="停車格號碼、樓層位置…（選填）" value={newProj.clientDetail} onChange={e=>setNewProj({...newProj,clientDetail:e.target.value})} style={{...iSt({height:64,resize:"vertical"})}}/></Field>
            <Field label="類型"><div style={{display:"flex",gap:8}}>{["室內","建築"].map(t=>(<button key={t} onClick={()=>setNewProj({...newProj,type:t})} style={{...bSt(newProj.type===t?C.accent:"transparent",newProj.type===t?C.accent:C.border,newProj.type===t?C.accentText:C.inkMid),flex:1,padding:"9px"}}>{t}</button>))}</div></Field>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12}}>
              <Field label="開始日期"><input type="date" value={newProj.start} onChange={e=>setNewProj({...newProj,start:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
              <Field label="預計完成"><input type="date" value={newProj.end} onChange={e=>setNewProj({...newProj,end:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
            </div>
            <Field label="負責人員"><div style={{display:"flex",flexWrap:"wrap",gap:6}}>{members.map(m=>{const sel=newProj.members.includes(m);return(<button key={m} onClick={()=>setNewProj({...newProj,members:sel?newProj.members.filter(x=>x!==m):[...newProj.members,m]})} style={{...bSt(sel?C.accent:"transparent",sel?C.accent:C.border,sel?C.accentText:C.inkMid),padding:"5px 12px",display:"flex",alignItems:"center",gap:5}}><Avatar name={m} size={14} members={members}/>{m}</button>);})}</div></Field>
            <div>
              <div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.14em",marginBottom:6}}>案件編號</div>
              <div style={{display:"flex",alignItems:"center",gap:8,padding:"10px 14px",background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:4}}>
                <span style={{fontSize:11,color:C.inkSoft,flex:1}}>WD_{editingId?<input value={customId} onChange={e=>setCustomId(e.target.value)} style={{...iSt({display:"inline-block",width:100,padding:"2px 6px",fontSize:11,marginLeft:2})}}/>:<span style={{color:C.inkMid,fontWeight:500}}>{displayId}</span>}</span>
                <button onClick={()=>{setEditingId(!editingId);if(!editingId)setCustomId(displayId);setDupIdError(false);}} style={{...bSt(),padding:"4px 10px",fontSize:11}}>{editingId?"確認":"修改"}</button>
              </div>
              <div style={{fontSize:10,color:C.inkFaint,marginTop:4}}>格式：類型_年度＋件號，例如 I_2603</div>
              {dupIdError&&<div style={{fontSize:11,color:C.warn,marginTop:4}}>此案件編號已存在，請修改</div>}
            </div>
            <button onClick={addProject} style={{...bSt(C.accent,C.accent,C.accentText),padding:"12px",fontSize:13}}>建立專案</button>
          </div>
        </div>)}
      </main>

      <footer style={{background:C.bgSunk,borderTop:`1px solid ${C.border}`,padding:"9px 16px",display:"flex",justifyContent:"space-between",fontSize:10,color:C.inkFaint,letterSpacing:"0.08em"}}>
        <span>何為設計有限公司 · whatis Design</span>
        <span>工作進度追蹤系統 v0.8{saving?" · 儲存中…":""}</span>
      </footer>
    </div>
  );
}

// ─── AdminTaskTab 元件 ───────────────────────────────────────
function AdminTaskTab({tasks,members,onAdd,onToggle,onUpdate,onDelete}){
  const[showAdd,setShowAdd]=useState(false);
  const[newTask,setNewTask]=useState({name:"",owners:[],due:"",note:""});
  const[editId,setEditId]=useState(null);
  const[editData,setEditData]=useState(null);
  const editStart=useRef(null); // 開啟編輯時的內容
  const[confirmId,setConfirmId]=useState(null);
  const today=new Date().toISOString().slice(0,10);
  const active=[...tasks.filter(t=>!t.done).sort((a,b)=>{if(!a.due)return 1;if(!b.due)return -1;return a.due.localeCompare(b.due);})];
  const done=tasks.filter(t=>t.done);

  function handleAdd(){
    if(!newTask.name.trim())return;
    onAdd(newTask);
    setNewTask({name:"",owners:[],due:"",note:""});
    setShowAdd(false);
  }

  return(
    <div style={{marginTop:8}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
        <span style={{fontSize:10,color:C.inkFaint,letterSpacing:"0.12em"}}>公司行政任務（不計入專案）</span>
        <button type="button" onClick={()=>setShowAdd(!showAdd)} style={bSt(C.accent,C.accent,C.accentText)}>＋ 新增</button>
      </div>

      {/* 新增表單 */}
      {showAdd&&(
        <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"14px 16px",marginBottom:12,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
            <Field label="任務名稱"><input placeholder="輸入任務名稱" value={newTask.name} onChange={e=>setNewTask({...newTask,name:e.target.value})} style={iSt()} onKeyDown={e=>{if(e.key==="Enter")handleAdd();}}/></Field>
            <Field label="期限（選填）"><input type="date" value={newTask.due} onChange={e=>setNewTask({...newTask,due:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
            <Field label="備註"><input placeholder="選填" value={newTask.note} onChange={e=>setNewTask({...newTask,note:e.target.value})} style={iSt()}/></Field>
          </div>
          <Field label="負責人（可多選）">
            <div style={{padding:"8px 10px",background:C.bgHover,border:`1px solid ${C.border}`,borderRadius:4,minHeight:42,marginBottom:8}}>
              {members.length===0
                ?<span style={{fontSize:11,color:C.inkFaint}}>載入中…</span>
                :<div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                  {members.map(m=>{const sel=(newTask.owners||[]).includes(m);return(
                    <button type="button" key={m}
                      onClick={()=>setNewTask(prev=>{const cur=prev.owners||[];return{...prev,owners:sel?cur.filter(x=>x!==m):[...cur,m]};})}
                      style={{...bSt(sel?C.accent:"transparent",sel?C.accent:C.border,sel?C.accentText:C.inkMid),padding:"4px 12px",fontSize:12,display:"flex",alignItems:"center",gap:5}}>
                      <Avatar name={m} size={14} members={members}/>{m}
                    </button>
                  );})}
                </div>
              }
            </div>
          </Field>
          <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
            <button type="button" onClick={handleAdd} style={bSt(C.accent,C.accent,C.accentText)}>確認新增</button>
            <button type="button" onClick={()=>setShowAdd(false)} style={bSt()}>取消</button>
          </div>
        </div>
      )}

      {/* 任務列表 */}
      {!tasks.length&&<div style={{padding:"32px",textAlign:"center",color:C.inkFaint,fontSize:12}}>尚無行政任務</div>}
      <div style={{display:"flex",flexDirection:"column",gap:6}}>
        {active.length>0&&<div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:2}}>待辦（{active.length}）</div>}
        {active.map(t=>{
          const overdue=t.due&&t.due<today;
          if(editId===t.id&&editData){
            return(
              <div key={t.id} style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"12px 14px"}}>
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
                  <Field label="任務名稱"><input value={editData.name} onChange={e=>setEditData({...editData,name:e.target.value})} style={iSt()}/></Field>
                  <Field label="期限"><input type="date" value={editData.due||""} onChange={e=>setEditData({...editData,due:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
                  <Field label="備註"><input value={editData.note||""} onChange={e=>setEditData({...editData,note:e.target.value})} style={iSt()}/></Field>
                </div>
                <Field label="負責人">
                  <div style={{padding:"8px 10px",background:C.bgHover,border:`1px solid ${C.border}`,borderRadius:4,minHeight:42,marginBottom:8}}>
                    <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                      {members.map(m=>{const sel=(editData.owners||[]).includes(m);return(
                        <button type="button" key={m}
                          onClick={()=>setEditData(prev=>{const cur=prev.owners||[];return{...prev,owners:sel?cur.filter(x=>x!==m):[...cur,m]};})}
                          style={{...bSt(sel?C.accent:"transparent",sel?C.accent:C.border,sel?C.accentText:C.inkMid),padding:"4px 12px",fontSize:12,display:"flex",alignItems:"center",gap:5}}>
                          <Avatar name={m} size={14} members={members}/>{m}
                        </button>
                      );})}
                    </div>
                  </div>
                </Field>
                <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
                  <button type="button" onClick={()=>{const changes=changedFields(editStart.current,editData);if(Object.keys(changes).length)onUpdate(t.id,changes);setEditId(null);setEditData(null);}} style={bSt(C.accent,C.accent,C.accentText)}>儲存</button>
                  <button type="button" onClick={()=>{setEditId(null);setEditData(null);}} style={bSt()}>取消</button>
                </div>
              </div>
            );
          }
          return(
            <div key={t.id} style={{background:C.bgRaised,border:`1px solid ${overdue?C.warn:C.border}`,borderRadius:6,padding:"11px 14px",boxShadow:"0 1px 2px rgba(0,0,0,0.05)"}}>
              <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
                <div onClick={()=>onToggle(t.id)} style={{width:15,height:15,border:`1.5px solid ${C.border}`,borderRadius:3,cursor:"pointer",background:"transparent",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>
                  <span style={{fontSize:9,color:C.inkFaint,opacity:0}}>✓</span>
                </div>
                <span style={{flex:1,fontSize:13,color:C.ink,fontWeight:500}}>{t.name}</span>
                {overdue&&<span style={{fontSize:10,color:C.warn}}>⚠ 逾期</span>}
                <button type="button" onClick={()=>{editStart.current={name:t.name,owners:t.owners||[],due:t.due||"",note:t.note||""};setEditId(t.id);setEditData(editStart.current);setConfirmId(null);}} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:13,padding:"2px 3px"}}>✎</button>
                {confirmId===t.id
                  ?<><button type="button" onClick={()=>{onDelete(t.id);setConfirmId(null);}} style={{background:"none",border:"none",color:C.warn,cursor:"pointer",fontSize:10,padding:"2px 3px"}}>確認</button>
                    <button type="button" onClick={()=>setConfirmId(null)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:12,padding:"2px 3px"}}>✕</button></>
                  :<button type="button" onClick={()=>setConfirmId(t.id)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:15,padding:"2px 3px"}}>×</button>
                }
              </div>
              <div style={{display:"flex",gap:10,flexWrap:"wrap",alignItems:"center",paddingLeft:23}}>
                {(t.owners||[]).map((o,i)=>(<div key={i} style={{display:"flex",alignItems:"center",gap:3}}><Avatar name={o} size={13} members={members}/><span style={{fontSize:11,color:C.inkSoft}}>{SHORT(o)}</span></div>))}
                {t.due&&<span style={{fontSize:11,color:overdue?C.warn:C.inkSoft}}>{fmt(t.due)}</span>}
                {t.note&&<span style={{fontSize:11,color:C.inkFaint}}>· {t.note}</span>}
              </div>
            </div>
          );
        })}

        {done.length>0&&<div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginTop:8,marginBottom:2}}>已完成（{done.length}）</div>}
        {done.map(t=>(
          <div key={t.id} style={{background:C.bgRaised,border:`1px solid ${C.borderLight}`,borderRadius:6,padding:"10px 14px",opacity:0.5}}>
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <div onClick={()=>onToggle(t.id)} style={{width:15,height:15,border:`1.5px solid ${C.ok}`,borderRadius:3,cursor:"pointer",background:C.ok,display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>
                <span style={{fontSize:9,color:"#e8e8e8"}}>✓</span>
              </div>
              <span style={{flex:1,fontSize:13,color:C.inkFaint,textDecoration:"line-through"}}>{t.name}</span>
              <button type="button" onClick={()=>{if(confirmId===t.id){onDelete(t.id);setConfirmId(null);}else setConfirmId(t.id);}} style={{background:"none",border:"none",color:confirmId===t.id?C.warn:C.inkFaint,cursor:"pointer",fontSize:confirmId===t.id?10:15,padding:"2px 3px"}}>{confirmId===t.id?"確認刪除":"×"}</button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── RepairTab 元件 ──────────────────────────────────────────
function startRepairEdit(r){
  const form={projectId:r.projId,desc:r.desc,note:r.note||"",assignedDate:r.assignedDate||"",owner:r.owner||"",status:r.status};
  return{...form,_orig:form};
}
function RepairTab({
  projects,
  customRepairs,
  members,
  showAddRepairGlobal,
  setShowAddRepairGlobal,
  newRepairGlobal,
  setNewRepairGlobal,
  editRepairId,
  setEditRepairId,
  editRepairData,
  setEditRepairData,
  confirmRepairId,
  setConfirmRepairId,
  onAdd,
  onUpdate,
  onDelete,
  onMoveRepair
}){

  const projectRepairs=projects.flatMap(p=>(p.repairs||[]).map(r=>({...r,projName:p.name,projId:p.id,projArchived:p.archived||false})));
  const manualRepairs=(customRepairs||[]).map(r=>({...r,projName:r.customProjectName||"手動輸入案件",projId:"__custom__",projArchived:false,isCustom:true}));
  const allRepairs=[...projectRepairs,...manualRepairs];
  const active=allRepairs.filter(r=>r.status!=="已完成").sort((a,b)=>{if(!a.assignedDate)return 1;if(!b.assignedDate)return -1;return a.assignedDate.localeCompare(b.assignedDate);});
  const done=allRepairs.filter(r=>r.status==="已完成");
  const sorted=[...active,...done];

  function handleAdd(){
    if(!newRepairGlobal.projectId||!newRepairGlobal.desc)return;
    if(newRepairGlobal.projectId==="__custom__"&&!newRepairGlobal.customProjectName.trim())return;
    onAdd(newRepairGlobal);
    setNewRepairGlobal({projectId:"",customProjectName:"",desc:"",note:"",assignedDate:"",owner:""});
    setShowAddRepairGlobal(false);
  }

  function handleSaveEdit(r){
    const{_orig,...form}=editRepairData;
    const changes=changedFields(_orig,form);
    if(changes.projectId){
      // 換案件：以最新內容加上本次修改，一次完成移除與新增
      onMoveRepair(r.projId,r.id,{desc:r.desc,note:r.note,status:r.status,assignedDate:r.assignedDate,owner:r.owner,...changes});
    }else if(Object.keys(changes).length){
      onUpdate(r.projId,r.id,changes);
    }
    setEditRepairId(null);setEditRepairData(null);
  }

  return(
    <div style={{marginTop:8}}>
      {/* 新增按鈕 */}
      <div style={{display:"flex",justifyContent:"flex-end",marginBottom:10}}>
        <button onClick={()=>setShowAddRepairGlobal(!showAddRepairGlobal)} style={bSt(C.accent,C.accent,C.accentText)}>＋ 新增修繕</button>
      </div>

      {/* 新增表單 */}
      {showAddRepairGlobal&&(
        <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"14px 16px",marginBottom:12,boxShadow:"0 1px 3px rgba(0,0,0,0.07)"}}>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
            <Field label="關聯案件">
              <select value={newRepairGlobal.projectId} onChange={e=>setNewRepairGlobal({...newRepairGlobal,projectId:e.target.value,customProjectName:""})} style={sSt()}>
                <option value="">請選擇案件</option>
                {projects.map(p=>(<option key={p.id} value={p.id}>{p.id} · {p.name}{p.projArchived?" (封存)":""}</option>))}
                <option value="__custom__">＋ 手動輸入</option>
              </select>
              {newRepairGlobal.projectId==="__custom__"&&(
                <input placeholder="輸入案件名稱" value={newRepairGlobal.customProjectName} onChange={e=>setNewRepairGlobal({...newRepairGlobal,customProjectName:e.target.value})} style={{...iSt(),marginTop:6}}/>
              )}
            </Field>
            <Field label="修繕項目"><input placeholder="例：浴室防水滲漏" value={newRepairGlobal.desc} onChange={e=>setNewRepairGlobal({...newRepairGlobal,desc:e.target.value})} style={iSt()}/></Field>
            <Field label="負責人">
              <select value={newRepairGlobal.owner} onChange={e=>setNewRepairGlobal({...newRepairGlobal,owner:e.target.value})} style={sSt()}>
                <option value="">指派負責人</option>
                {members.map(m=><option key={m}>{m}</option>)}
              </select>
            </Field>
            <Field label="預約日期"><input type="date" value={newRepairGlobal.assignedDate} onChange={e=>setNewRepairGlobal({...newRepairGlobal,assignedDate:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
            <Field label="備註"><input placeholder="選填" value={newRepairGlobal.note} onChange={e=>setNewRepairGlobal({...newRepairGlobal,note:e.target.value})} style={iSt()}/></Field>
          </div>
          <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
            <button onClick={handleAdd} style={bSt(C.accent,C.accent,C.accentText)}>確認新增</button>
            <button onClick={()=>setShowAddRepairGlobal(false)} style={bSt()}>取消</button>
          </div>
        </div>
      )}

      {/* 修繕列表 */}
      {!sorted.length&&<div style={{padding:"32px",textAlign:"center",color:C.inkFaint,fontSize:12}}>尚無修繕記錄</div>}
      <div style={{display:"flex",flexDirection:"column",gap:6}}>
        {active.length>0&&<div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginBottom:2}}>進行中（{active.length}）</div>}
        {active.map(r=><RepairCard key={`${r.projId}-${r.id}`} r={r} projects={projects} members={members} isEditing={editRepairId===`${r.projId}-${r.id}`} editData={editRepairData} setEditData={setEditRepairData} onStartEdit={()=>{setEditRepairId(`${r.projId}-${r.id}`);setEditRepairData(startRepairEdit(r));setConfirmRepairId(null);}} onSave={()=>handleSaveEdit(r)} onCancel={()=>{setEditRepairId(null);setEditRepairData(null);}} onStatusChange={s=>onUpdate(r.projId,r.id,{status:s})} onDelete={()=>onDelete(r.projId,r.id)} confirmId={confirmRepairId} setConfirmId={setConfirmRepairId}/>)}
        {done.length>0&&<div style={{fontSize:9,color:C.inkFaint,letterSpacing:"0.12em",marginTop:8,marginBottom:2}}>已完成（{done.length}）</div>}
        {done.map(r=><RepairCard key={`${r.projId}-${r.id}`} r={r} projects={projects} members={members} isEditing={editRepairId===`${r.projId}-${r.id}`} editData={editRepairData} setEditData={setEditRepairData} onStartEdit={()=>{setEditRepairId(`${r.projId}-${r.id}`);setEditRepairData(startRepairEdit(r));setConfirmRepairId(null);}} onSave={()=>handleSaveEdit(r)} onCancel={()=>{setEditRepairId(null);setEditRepairData(null);}} onStatusChange={s=>onUpdate(r.projId,r.id,{status:s})} onDelete={()=>onDelete(r.projId,r.id)} confirmId={confirmRepairId} setConfirmId={setConfirmRepairId}/>)}
      </div>
    </div>
  );
}

function RepairCard({r,projects,members,isEditing,editData,setEditData,onStartEdit,onSave,onCancel,onStatusChange,onDelete,confirmId,setConfirmId}){
  const repairKey=`${r.projId}-${r.id}`;
  const overdue=r.assignedDate&&r.status!=="已完成"&&new Date(r.assignedDate)<new Date();
  if(isEditing&&editData){
    return(
      <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"12px 14px",boxShadow:"0 1px 2px rgba(0,0,0,0.05)"}}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:8,marginBottom:8}}>
          <Field label="關聯案件">
            <select value={editData.projectId} onChange={e=>setEditData({...editData,projectId:e.target.value})} style={sSt()}>
              {projects.map(p=>(<option key={p.id} value={p.id}>{p.id} · {p.name}</option>))}
            </select>
          </Field>
          <Field label="修繕項目"><input value={editData.desc} onChange={e=>setEditData({...editData,desc:e.target.value})} style={iSt()}/></Field>
          <Field label="負責人">
            <select value={editData.owner||""} onChange={e=>setEditData({...editData,owner:e.target.value})} style={sSt()}>
              <option value="">未指派</option>
              {members.map(m=><option key={m}>{m}</option>)}
            </select>
          </Field>
          <Field label="預約日期"><input type="date" value={editData.assignedDate||""} onChange={e=>setEditData({...editData,assignedDate:e.target.value})} style={{...iSt(),minHeight:40,WebkitAppearance:"none"}}/></Field>
          <Field label="狀態">
            <select value={editData.status} onChange={e=>setEditData({...editData,status:e.target.value})} style={sSt()}>
              {REPAIR_STATUS.map(s=><option key={s}>{s}</option>)}
            </select>
          </Field>
          <Field label="備註"><input value={editData.note||""} onChange={e=>setEditData({...editData,note:e.target.value})} placeholder="選填" style={iSt()}/></Field>
        </div>
        <div style={{display:"flex",gap:6,justifyContent:"flex-end"}}>
          <button onClick={onSave} style={bSt(C.accent,C.accent,C.accentText)}>儲存</button>
          <button onClick={onCancel} style={bSt()}>取消</button>
        </div>
      </div>
    );
  }
  return(
    <div style={{background:C.bgRaised,border:`1px solid ${C.border}`,borderRadius:6,padding:"12px 14px",boxShadow:"0 1px 2px rgba(0,0,0,0.05)",opacity:r.status==="已完成"?0.55:1}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:6}}>
        <div style={{flex:1}}>
          <div style={{fontSize:13,color:C.ink,fontWeight:500,marginBottom:3,textDecoration:r.status==="已完成"?"line-through":"none"}}>{r.desc}</div>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",alignItems:"center"}}>
            <span style={{fontSize:10,color:C.inkFaint}}>
              {r.projId.startsWith("REPAIR_")?r.projName:`${r.projId} · ${r.projName}`}
            </span>
            {r.projArchived&&!r.projId.startsWith("REPAIR_")&&<span style={{fontSize:9,color:C.inkFaint,border:`1px solid ${C.borderLight}`,padding:"1px 5px",borderRadius:2}}>封存</span>}
            {r.projId.startsWith("REPAIR_")&&<span style={{fontSize:9,color:C.inkSoft,border:`1px solid ${C.borderLight}`,padding:"1px 5px",borderRadius:2}}>手動輸入</span>}
          </div>
        </div>
        <div style={{display:"flex",gap:4,alignItems:"center",flexShrink:0,marginLeft:8}}>
          <select value={r.status} onChange={e=>onStatusChange(e.target.value)} style={{...sSt({width:"auto",padding:"4px 8px",fontSize:11})}}>
            {REPAIR_STATUS.map(s=><option key={s}>{s}</option>)}
          </select>
          <button onClick={onStartEdit} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:13,padding:"2px 4px"}}>✎</button>
                {confirmId===repairKey
                  ?<><button onClick={onDelete} style={{background:"none",border:"none",color:C.warn,cursor:"pointer",fontSize:10,padding:"2px 3px"}}>確認</button>
                    <button onClick={()=>setConfirmId(null)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:12,padding:"2px 3px"}}>取消</button></>
                  :<button onClick={()=>setConfirmId(repairKey)} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:15,padding:"2px 4px"}}>×</button>
                }
        </div>
      </div>
      <div style={{display:"flex",gap:10,flexWrap:"wrap",alignItems:"center"}}>
        {r.owner&&<div style={{display:"flex",alignItems:"center",gap:4}}><Avatar name={r.owner} size={14} members={members}/><span style={{fontSize:11,color:C.inkSoft}}>{SHORT(r.owner)}</span></div>}
        {r.assignedDate&&<span style={{fontSize:11,color:overdue?C.warn:C.inkSoft}}>{overdue?"⚠ ":""}{fmt(r.assignedDate)}</span>}
        {r.note&&<span style={{fontSize:11,color:C.inkFaint}}>· {r.note}</span>}
      </div>
    </div>
  );
}

// ─── TaskList 子元件 ──────────────────────────────────────────────
function TaskList({tasks,proj,members,editTask,confirmDel,setEditTask,setConfirmDel,toggle,delTask,saveEdit,setTaskDetail,onReorder}){
  const sortedTasks=[...tasks.filter(t=>!t.done),...tasks.filter(t=>t.done)];
  const dragRef=useRef(null);
  const dragOverRef=useRef(null);
  const[draggingId,setDraggingId]=useState(null);
  const[dragOverId,setDragOverId]=useState(null);
  return(
    <div style={{display:"flex",flexDirection:"column",gap:4}}>
      {sortedTasks.map(t=>{
        const overdue=t.due&&!t.done&&t.due<new Date().toISOString().slice(0,10);
        const isPay=isPayment(t.name);
        const subDone=(t.subtasks||[]).filter(s=>s.done).length;
        const subTotal=(t.subtasks||[]).length;
        if(editTask===t.id)return<EditTaskRow key={t.id} task={t} onSave={u=>saveEdit(proj.id,t.id,u)} onCancel={()=>setEditTask(null)} members={members}/>;
        return(
          <div key={t.id}
          draggable
          onDragStart={()=>{dragRef.current=t.id;setDraggingId(t.id);}}
          onDragOver={e=>{e.preventDefault();dragOverRef.current=t.id;setDragOverId(t.id);}}
          onDragEnd={()=>{setDraggingId(null);setDragOverId(null);dragRef.current=null;dragOverRef.current=null;}}
          onDrop={()=>{if(dragRef.current&&dragOverRef.current&&dragRef.current!==dragOverRef.current){onReorder&&onReorder(dragRef.current,dragOverRef.current);}setDraggingId(null);setDragOverId(null);dragRef.current=null;dragOverRef.current=null;}}
          style={{padding:"10px 13px",background:C.bgRaised,border:`1px solid ${dragOverId===t.id&&draggingId!==t.id?C.accent:isPay?"#A07060":C.border}`,borderRadius:5,opacity:draggingId===t.id?0.3:t.done?0.5:1,transition:"opacity 0.15s, border-color 0.15s, transform 0.15s",boxShadow:dragOverId===t.id&&draggingId!==t.id?"0 0 0 2px "+C.accent+"44":"0 1px 2px rgba(0,0,0,0.05)",cursor:"grab",transform:dragOverId===t.id&&draggingId!==t.id?"translateY(-2px)":"none"}}>
            <div style={{display:"flex",alignItems:"center",gap:7,marginBottom:subTotal>0?5:0}}>
              <div onClick={()=>toggle(proj.id,t.id)} style={{width:15,height:15,border:`1.5px solid ${t.done?C.ok:C.border}`,borderRadius:3,cursor:"pointer",background:t.done?C.ok:"transparent",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>
                {t.done&&<span style={{fontSize:9,color:"#e8e8e8"}}>✓</span>}
              </div>
              <span onClick={()=>setTaskDetail(t)} style={{fontSize:13,color:t.done?C.inkFaint:C.ink,textDecoration:t.done?"line-through":"none",flex:1,cursor:"pointer"}}>{t.name}</span>
              {isPay&&<span style={{fontSize:9,color:C.warn,border:`1px solid ${C.warn}`,padding:"1px 5px",borderRadius:2,flexShrink:0}}>請款</span>}
              <span style={{fontSize:10,color:t.done?C.inkFaint:overdue?C.warn:C.inkSoft,flexShrink:0}}>{t.done?"完成":overdue?"逾期":"進行中"}</span>
              <button onClick={()=>{setEditTask(t.id);setConfirmDel(null);}} style={{background:"none",border:"none",color:C.inkFaint,cursor:"pointer",fontSize:13,padding:"2px 3px",flexShrink:0}}>✎</button>
              {confirmDel===t.id?<button onClick={()=>delTask(proj.id,t.id)} style={{background:"none",border:"none",color:C.warn,cursor:"pointer",fontSize:10,padding:"2px 3px",flexShrink:0}}>確認刪除</button>:<button onClick={()=>setConfirmDel(t.id)} style={{background:"none",border:"none",color:C.border,cursor:"pointer",fontSize:15,padding:"2px 3px",flexShrink:0}}>×</button>}
            </div>
            <div style={{display:"flex",alignItems:"center",gap:8,paddingLeft:22,flexWrap:"wrap"}}>
              {(t.owners||[]).map((o,i)=>(<div key={i} style={{display:"flex",alignItems:"center",gap:3}}><Avatar name={o} size={14} members={members}/><span style={{fontSize:11,color:C.inkSoft}}>{SHORT(o)}</span></div>))}
              {t.due&&<><span style={{fontSize:10,color:C.inkFaint}}>·</span><span style={{fontSize:11,color:overdue?C.warn:C.inkSoft,flexShrink:0}}>{fmt(t.due)}{overdue?" ▲":""}</span></>}
              {t.note&&<><span style={{fontSize:10,color:C.inkFaint}}>·</span><span style={{fontSize:11,color:C.inkFaint,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{t.note}</span></>}
              {(t.images||[]).length>0&&<span style={{fontSize:10,color:C.inkFaint}}>· 📷 {t.images.length}</span>}
              {subTotal>0&&<span style={{fontSize:10,color:C.inkFaint,marginLeft:"auto"}}>子任務 {subDone}/{subTotal}</span>}
            </div>
          </div>
        );
      })}
    </div>
  );
}
