import { useState, useEffect, useRef, createContext, useContext, Fragment, Component } from "react";
import { createPortal } from "react-dom";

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
    .then(r=>{entry.notes=!!(r&&r.notes===1);return(entry.value=!!(r&&r.wdAuth===1));})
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

// ─── 案件近況（獨立工作表，只新增不覆蓋，不經過合併引擎）──────────
async function notesSupported(){await backendHasAuth();return!!(backendCache&&backendCache.notes);}
async function readNotes(){
  const res=await gasCall({action:"readNotes"});
  if(!res||res.success!==true||!Array.isArray(res.rows))throw new Error("案件近況讀取失敗");
  const[header=[],...rows]=res.rows;
  const at=name=>header.indexOf(name);
  if(rows.length&&(at("id")<0||at("projectId")<0||at("text")<0))throw new Error("案件近況欄位不符");
  const cell=(r,name)=>at(name)>=0?String(r[at(name)]??""):"";
  return rows.filter(r=>cell(r,"id")&&cell(r,"voided").toUpperCase()!=="TRUE")
    .map(r=>({id:cell(r,"id"),projectId:cell(r,"projectId"),text:cell(r,"text"),by:cell(r,"by"),createdAt:cell(r,"createdAt")}));
}
async function sendNote(op){
  const res=await gasCall(op.type==="void"?{action:"voidNote",id:op.id}:{action:"appendNote",note:op.note});
  if(res&&res.success===true)return;
  if(op.type==="void"&&res&&res.error==="NOTE_NOT_FOUND")return;
  const err=new Error(res&&res.error==="BUSY"?"後端忙碌中，稍後自動重送":"案件近況寫入失敗");
  err.fatal=!!(res&&res.error==="INVALID_NOTE");
  throw err;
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
const txt = v => v ? String(v) : "";
const isItem = x => !!x && typeof x === "object";
const cleanItems = (list,key) => Array.isArray(list) ? list.filter(isItem).map(x=>({...x,[key]:txt(x[key])})) : [];
function cleanMilestones(m){
  if(!isItem(m))return{design:defaultDesignMS(),construction:defaultConstructionMS()};
  const out={...m};
  ["design","construction"].forEach(k=>{if(k in out)out[k]=cleanItems(out[k],"label");});
  return out;
}

function rowsToProjects(pRows,tRows,rRows){
  const tasks=rowsToTasks(tRows), repairs=rowsToRepairs(rRows);
  return pRows.slice(1).filter(r=>r[0]).map(r=>({
    id:txt(r[0]), name:txt(r[1]), type:txt(r[2])||"室內", status:txt(r[3])||"規劃中",
    client:txt(r[4]), clientDetail:txt(r[9]),
    start:sliceDate(r[5]), end:sliceDate(r[6]),
    members:r[7]?txt(r[7]).split(",").map(s=>s.trim()):[],
    archived:r[8]==="TRUE"||r[8]===true,
    milestones:r[10]?(() =>{try{return cleanMilestones(JSON.parse(r[10]));}catch(e){return{design:defaultDesignMS(),construction:defaultConstructionMS()};}})():{design:defaultDesignMS(),construction:defaultConstructionMS()},
    template:txt(r[11]),
    tasks:tasks.filter(t=>t.projectId===txt(r[0])),
    repairs:repairs.filter(rep=>rep.projectId===txt(r[0])),
  }));
}
function rowsToTasks(rows){
  // 自動偵測欄位格式：第一列是 header
  const header=rows[0]||[];
  const ownerIdx=header.findIndex(h=>h==="owners"||h==="owner"); // 相容新舊格式
  const imagesIdx=header.findIndex(h=>h==="images");
  const doneAtIdx=header.findIndex(h=>h==="doneAt");

  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]), projectId:txt(r[1]), name:txt(r[2]),
    // 相容：owner 舊格式（單一字串）或 owners 新格式（逗號分隔）
    owners:r[ownerIdx>=0?ownerIdx:3]?txt(r[ownerIdx>=0?ownerIdx:3]).split(",").map(s=>s.trim()).filter(Boolean):[],
    due:sliceDate(r[4]), done:r[5]==="TRUE"||r[5]===true, note:txt(r[6]),
    category:txt(r[7])||"設計",
    subtasks:r[8]?(() => { try { return cleanItems(JSON.parse(r[8]),"name"); } catch(e){ return []; } })():[],
    updatedAt:txt(r[9]),
    doneAt:doneAtIdx>=0?sliceDate(r[doneAtIdx]):"",
    images:imagesIdx>=0&&r[imagesIdx]?(() => { try { const p=JSON.parse(r[imagesIdx]); return Array.isArray(p)?p.filter(isItem):[]; } catch(e){ return []; } })():[],
  }));
}
function rowsToRepairs(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]), projectId:txt(r[1]), desc:txt(r[2]), status:txt(r[3])||"待安排", note:txt(r[4]),
    assignedDate:sliceDate(r[5]), owner:txt(r[6]),
  }));
}
function rowsToMembers(rows){return rows.slice(1).filter(r=>r[0]&&(r[1]==="TRUE"||r[1]===true)).map(r=>String(r[0]));}
function rowsToTemplates(rows){return rows.slice(1).filter(r=>r[0]).map(r=>({name:String(r[0]),tasks:r[1]?(() =>{try{return cleanItems(JSON.parse(r[1]),"name");}catch(e){return[];}})():[]}));}

function projectsToRows(projects){
  const h=["id","name","type","status","client","start","end","members","archived","clientDetail","milestones","template"];
  return[h,...projects.map(p=>[p.id,p.name,p.type,p.status,p.client||"",p.start,p.end,(p.members||[]).join(","),p.archived?"TRUE":"FALSE",p.clientDetail||"",JSON.stringify(p.milestones||{}),p.template||""])];
}
function tasksToRows(projects){
  const h=["id","projectId","name","owners","due","done","note","category","subtasks","updatedAt","images","doneAt"];
  return[h,...projects.flatMap(p=>p.tasks.map(t=>[t.id,p.id,t.name,(t.owners||[]).join(","),t.due||"",t.done?"TRUE":"FALSE",t.note||"",t.category||"設計",JSON.stringify(t.subtasks||[]),t.updatedAt||"",JSON.stringify(t.images||[]),t.doneAt||""]))];
}
function repairsToRows(projects){
  const h=["id","projectId","desc","status","note","assignedDate","owner"];
  return[h,...projects.flatMap(p=>(p.repairs||[]).map(r=>[r.id,p.id,r.desc,r.status,r.note||"",r.assignedDate||"",r.owner||""]))];
}
function rowsToCustomRepairs(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({id:toId(r[0]),desc:txt(r[1]),status:txt(r[2])||"待安排",note:txt(r[3]),assignedDate:txt(r[4]),owner:txt(r[5]),customProjectName:txt(r[6])}));
}
function rowsToAdminTasks(rows){
  return rows.slice(1).filter(r=>r[0]).map(r=>({
    id:toId(r[0]),name:txt(r[1]),
    owners:r[2]?txt(r[2]).split(",").map(s=>s.trim()).filter(Boolean):[],
    due:sliceDate(r[3]),done:r[4]==="TRUE"||r[4]===true,
    note:txt(r[5]),updatedAt:txt(r[6]),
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
  Tasks:["id","projectId","name","owners","due","done","note","category","subtasks","updatedAt","images","doneAt"],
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
  const removed=new Set(),conflicts=[],added=[];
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
      if(!T){const row=rowOf.get(key);if(row)SHEET_HEADERS[sheet].forEach(c=>setCell(row,c,M[c]));else{append(key,M);added.push(key);}}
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
        else if(c!=="doneAt")clash.push(c); // 完成日期跟著「完成」欄位處理
      });
      if(applied&&SHEET_HEADERS[sheet].includes("updatedAt"))setCell(row,"updatedAt",M.updatedAt>T.updatedAt?M.updatedAt:T.updatedAt);
      if(clash.length)add("field",{cols:clash});
    }
  });
  let out=rows.filter(r=>!removed.has(r));
  if(added.length){ // 我新增的列：放回畫面上的相對位置（同一案件內），其他人的列順序不變
    const keys=[...m.map.keys()],pending=new Set(added);
    const group=k=>SHEET_KEYS[sheet].length>1?m.map.get(k).obj.projectId:"";
    keys.filter(k=>pending.has(k)).forEach(key=>{
      const row=rowOf.get(key),at=keys.indexOf(key);
      const usable=k=>!pending.has(k)&&group(k)===group(key)&&out.includes(rowOf.get(k));
      let prev,next;
      for(let i=at-1;i>=0&&!prev;i--)if(usable(keys[i]))prev=rowOf.get(keys[i]);
      for(let i=at+1;i<keys.length&&!prev&&!next;i++)if(usable(keys[i]))next=rowOf.get(keys[i]);
      pending.delete(key);
      if(!prev&&!next)return;
      out.splice(out.indexOf(row),1);
      out.splice(prev?out.indexOf(prev)+1:out.indexOf(next),0,row);
    });
  }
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
      const picked=c.type==="field"&&c.cols.includes("done")&&cols.includes("doneAt")?[...c.cols,"doneAt"]:c.type==="field"?c.cols:cols;
      picked.forEach(col=>{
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
const FONT="'微軟正黑體','Microsoft JhengHei','PingFang TC','Noto Sans TC',sans-serif";
const ACCENT_STORE="wd_accent";
const DEFAULT_ACCENT="#333333";
const isHex=h=>/^#[0-9a-fA-F]{6}$/.test(h||"");
function hexToRgb(h){return{r:parseInt(h.slice(1,3),16),g:parseInt(h.slice(3,5),16),b:parseInt(h.slice(5,7),16)};}
function rgbToHex(r,g,b){return`#${[r,g,b].map(v=>Math.max(0,Math.min(255,Math.round(v||0))).toString(16).padStart(2,"0")).join("")}`;}
function rgbToCmyk(r,g,b){r/=255;g/=255;b/=255;const k=1-Math.max(r,g,b);if(k===1)return{c:0,m:0,y:0,k:100};return{c:Math.round((1-r-k)/(1-k)*100),m:Math.round((1-g-k)/(1-k)*100),y:Math.round((1-b-k)/(1-k)*100),k:Math.round(k*100)};}
function cmykToHex(c,m,y,k){return rgbToHex(255*(1-c/100)*(1-k/100),255*(1-m/100)*(1-k/100),255*(1-y/100)*(1-k/100));}
// 主色上的文字顏色：依亮度選深色或白色，維持可讀性
function inkOn(hex){const{r,g,b}=hexToRgb(hex);const f=v=>{v/=255;return v<=0.03928?v/12.92:Math.pow((v+0.055)/1.055,2.4);};const l=0.2126*f(r)+0.7152*f(g)+0.0722*f(b);return l>0.32?"#1f1f1f":"#ffffff";}
const loadAccent=()=>{try{const v=localStorage.getItem(ACCENT_STORE);return isHex(v)?v:DEFAULT_ACCENT;}catch(e){return DEFAULT_ACCENT;}};
function paintAccent(doc,hex){const s=doc.documentElement.style;s.setProperty("--accent",hex);s.setProperty("--accent-ink",inkOn(hex));}

// ─── 常數 ─────────────────────────────────────────────────────
const STATUS_LIST=["規劃中","進行中","暫停","完成"];
const REPAIR_STATUS=["待安排","已安排","處理中","已完成"];
const TASK_CATEGORIES=["設計","工程","行政"];
const APP_VERSION="1.0.1";
const NOTE_MAX=500;
const ME_STORE="wd_me";
const readStore=(k,fallback="")=>{try{return localStorage.getItem(k)??fallback;}catch(e){return fallback;}};
const writeStore=(k,v)=>{try{if(v===""||v==null)localStorage.removeItem(k);else localStorage.setItem(k,v);}catch(e){}};

let lastId=0;
const newId=()=>{let n=Date.now();if(n<=lastId)n=lastId+1;lastId=n;return n;};
const nowIso=()=>new Date().toISOString();
// Enter 送出前排除中文輸入法選字
const composing=e=>!!(e.nativeEvent?.isComposing||e.isComposing||e.keyCode===229);
const isEnter=e=>e.key==="Enter"&&!composing(e);

// ─── 日期（一律以本機日期計算）───────────────────────────────
const isoDay=d=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;
const today=()=>isoDay(new Date());
const addDays=n=>{const d=new Date();d.setDate(d.getDate()+n);return isoDay(d);};
const dayNum=v=>{const m=/^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(v||"");return m?Date.UTC(+m[1],+m[2]-1,+m[3])/86400000:NaN;};
const daysTo=v=>dayNum(v)-dayNum(today()); // 無效日期回傳 NaN
const shortDate=v=>{const m=/^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(v||"");if(!m)return v||"";return(+m[1]===new Date().getFullYear()?"":`${m[1]}/`)+`${+m[2]}/${+m[3]}`;};
const dueText=v=>{if(!v)return"";const n=daysTo(v);return n===0?"今天":n===1?"明天":shortDate(v);};
const fmtDate=v=>v?String(v).slice(0,10).replace(/-/g,"/"):"—";
const isLate=(due,done)=>!!due&&!done&&daysTo(due)<0;
const localParts=iso=>{const d=new Date(iso);if(isNaN(d))return{date:"",time:""};return{date:isoDay(d),time:`${String(d.getHours()).padStart(2,"0")}:${String(d.getMinutes()).padStart(2,"0")}`};};
const isPayment=n=>!!n&&n.includes("請款");
const sortByDue=(a,b)=>(a.due||"9999").localeCompare(b.due||"9999");

// ─── 快速輸入解析：@人員、今天／明天／週三／下週一／12/5 ─────
const escapeRe=s=>s.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");
function parseQuick(text,members,ignored){
  const owners=[];let title=String(text||"");
  const names=[];
  (members||[]).forEach(m=>{names.push([m,m]);if(m.length>1){const s=m.slice(1);if(!members.includes(s)&&members.filter(x=>x.slice(1)===s).length===1)names.push([s,m]);}});
  names.sort((a,b)=>b[0].length-a[0].length).forEach(([alias,name])=>{
    title=title.replace(new RegExp(`[@＠]${escapeRe(alias)}`,"g"),()=>{if(!owners.includes(name))owners.push(name);return" ";});
  });
  let due="",token="";
  const m=title.match(/今天|明天|後天|下週[一二三四五六日]|週[一二三四五六日]|(^|\s)\d{1,2}\/\d{1,2}(?=\s|$)/);
  if(m&&m[0].trim()!==ignored){
    const k=m[0].trim(),now=new Date();
    let d=new Date(now.getFullYear(),now.getMonth(),now.getDate());
    const dow=(d.getDay()+6)%7,week="一二三四五六日";
    if(k==="明天")d.setDate(d.getDate()+1);
    else if(k==="後天")d.setDate(d.getDate()+2);
    else if(k.startsWith("下週"))d.setDate(d.getDate()-dow+7+week.indexOf(k[2]));
    else if(k.startsWith("週"))d.setDate(d.getDate()+(week.indexOf(k[1])-dow+7)%7);
    else if(k!=="今天"){
      const[mm,dd]=k.split("/").map(Number),x=new Date(d.getFullYear(),mm-1,dd);
      if(x.getMonth()!==mm-1||x.getDate()!==dd)d=null;
      else{if(x<d)x.setFullYear(x.getFullYear()+1);d=x;}
    }
    const rest=title.replace(m[0]," ").trim();
    if(d&&rest){due=isoDay(d);token=k;title=rest;}
  }
  return{title:title.replace(/\s+/g," ").trim(),due,token,owners};
}

// ─── 超連結與資料夾路徑 ───────────────────────────────────────
const LINK_RE=/(https?:\/\/(?:[\/=][㐀-鿿]+|[A-Za-z0-9\-._~:\/?#\[\]@!$&'()*+,;=%|{}^])+)|(?:smb|afp|file):\/\/[^\s"<>，。；]+|\\\\[^\\\s"<>|，。；]+(?:\\[^"<>|\r\n，。；]*)?|[A-Za-z]:\\[^"<>|\r\n，。；]*/g;
// 將文字拆成一般文字、網址（可點擊）、伺服器／本機路徑（可複製）
function splitLinks(text){
  const s=String(text??""),out=[],re=new RegExp(LINK_RE.source,"g");let last=0,m;
  while((m=re.exec(s))){
    const type=m[1]?"url":"path";let v=m[0];
    if(type==="path"&&/^[A-Za-z]:/.test(v)&&/[A-Za-z]/.test(s[m.index-1]||""))continue;
    if(type==="path")v=v.trimEnd();
    else{
      const extra=(o,c)=>v.endsWith(c)&&v.split(o).length<v.split(c).length;
      while(/[.,;:!?'*]$/.test(v)||extra("(",")")||extra("[","]")||extra("{","}"))v=v.slice(0,-1);
      if(/^https?:\/*$/.test(v))continue;
    }
    if(m.index>last)out.push({type:"text",value:s.slice(last,m.index)});
    out.push({type,value:v});last=m.index+v.length;re.lastIndex=last;
  }
  if(last<s.length)out.push({type:"text",value:s.slice(last)});
  return out;
}
function linksIn(texts){
  const seen=new Set(),out=[];
  texts.forEach(t=>splitLinks(t).forEach(p=>{if(p.type!=="text"&&!seen.has(p.value)){seen.add(p.value);out.push(p);}}));
  return out;
}
async function copyText(v,doc=document){
  try{await(doc.defaultView||window).navigator.clipboard.writeText(v);return true;}
  catch(e){
    try{
      const el=doc.createElement("textarea");el.value=v;el.style.position="fixed";el.style.opacity="0";
      doc.body.appendChild(el);el.select();const ok=doc.execCommand("copy");el.remove();return ok;
    }catch(err){return false;}
  }
}

// ─── 案件摘要（案件狀態總覽用）───────────────────────────────
const msTracks=p=>[["design","設計",p.milestones?.design||[]],["construction","工程",p.milestones?.construction||[]]];
function caseSummary(p,repairCount,latestNote){
  const open=p.tasks.filter(t=>!t.done);
  const next=open.filter(t=>t.due).sort(sortByDue)[0];
  const running=p.status==="進行中"||p.status==="規劃中";
  const closed=p.status==="完成";
  const late=closed?0:open.filter(t=>isLate(t.due)).length;
  const pay=open.filter(t=>isPayment(t.name)).length;
  const left=p.end&&!isNaN(daysTo(p.end))?daysTo(p.end):null;
  const endSoon=running&&left!==null&&left<=14;
  const stamps=[...p.tasks.map(t=>t.updatedAt),latestNote?.createdAt].filter(Boolean).map(s=>localParts(s).date).filter(Boolean).sort();
  const idle=stamps.length?Math.max(0,-daysTo(stamps[stamps.length-1])):null;
  const tracks=msTracks(p);
  const cur=tracks.map(([,label,list])=>({label,m:list.find(m=>!m.done)})).find(x=>x.m);
  const hasMs=tracks.some(([,,list])=>list.length);
  const alerts=[];
  const alert=(on,text,warn)=>{if(on)alerts.push({text,warn});};
  alert(late,`逾期 ${late}`,true);
  alert(endSoon,left<0?`逾結案日 ${-left} 天`:left===0?"今天結案":`剩 ${left} 天結案`,true);
  alert(running&&!next,"缺下一步",true);
  alert(pay,`待請款 ${pay}`,false);
  alert(repairCount,`修繕中 ${repairCount}`,false);
  alert(running&&idle!==null&&idle>14,"久未更新",false);
  const unassigned=open.filter(t=>!(t.owners||[]).length).length;
  const nextName=next?next.name:open.length?"尚未設定日期":"沒有待辦任務";
  const nextMeta=next?[(next.owners||[]).join("、")||"未指派",dueText(next.due)+(isLate(next.due)?"（逾期）":""),`待辦共 ${open.length} 項`].join(" · ")
    :open.length?`待辦共 ${open.length} 項`+(unassigned?` · ${unassigned} 項未指派`:"")
    :idle===null?"":idle?`最後異動 ${idle} 天前`:"今天有異動";
  const count=closed||left===null?"":left<0?`逾 ${-left} 天`:`剩 ${left} 天`;
  return{running,next,nextName,nextMeta,nextWarn:!!next&&!closed&&isLate(next.due),noNext:!next&&!closed,
    stage:cur?`${cur.label} · ${cur.m.label}`:hasMs?"里程碑已全部完成":"尚未設定里程碑",tracks,
    counts:tracks.map(([,label,list])=>`${label} ${list.filter(m=>m.done).length}/${list.length}`).join(" · "),
    alerts,count,countWarn:!closed&&left!==null&&left<0,endSoon,open};
}
const nextCaseCode=(projects,type)=>{
  const prefix=`WD_${type==="建築"?"A":"I"}_${String(new Date().getFullYear()).slice(2)}`;
  const max=projects.reduce((n,p)=>{const rest=String(p.id).startsWith(prefix)?String(p.id).slice(prefix.length):"";return/^\d+$/.test(rest)?Math.max(n,Number(rest)):n;},0);
  return`${prefix}${String(max+1).padStart(2,"0")}`.slice(3);
};

// ─── 樣式（黑灰白、細線、圓角 4–6px；主色可於設定調整）──────
const CSS=`
:root{--accent:#333333;--accent-ink:#ffffff;--ink:#333;--mid:#555;--soft:#666;--faint:#767676;--line:#e0e0e0;--edge:#ccc;--panel:#f5f5f5;--sel:#eee;--warn:#a9503f}
*{box-sizing:border-box}
html,body{margin:0;padding:0;background:#fff;color:var(--ink);font-family:${FONT};font-size:14px;-webkit-text-size-adjust:100%}
input,textarea,select,button{font-family:inherit;color:inherit}
input,textarea,select{font-size:13px;background:#fff;border:1px solid var(--edge);border-radius:4px;padding:0 10px;height:36px;min-width:0;max-width:100%}
textarea{height:auto;padding:8px 10px;line-height:1.6;resize:vertical;width:100%}
input:focus,textarea:focus,select:focus{outline:1px solid #888}
button{cursor:pointer;font-size:13px}
button:disabled{cursor:default;opacity:.55}
button:focus-visible,a:focus-visible,label:focus-within{outline:2px solid #888}
a{color:var(--mid);word-break:break-all}a:hover{color:var(--ink)}
h1{font-size:16px;margin:0;letter-spacing:.04em}
h2{font-size:12px;margin:0;color:var(--soft);letter-spacing:.08em;font-weight:700}
.app{min-height:100vh;min-height:100dvh;display:flex;flex-direction:column}
.top{position:sticky;top:0;z-index:30;background:#fff;border-bottom:1px solid var(--line);display:flex;align-items:center;flex-wrap:wrap;gap:6px 16px;padding:10px 16px;padding-top:max(10px,env(safe-area-inset-top))}
.brand{font-size:17px;letter-spacing:.08em;font-weight:700}
.nav{display:flex;flex-wrap:wrap;gap:4px}
.nav button{border:0;background:transparent;border-radius:4px;padding:6px 14px}
.nav button[aria-current="page"]{background:var(--accent);color:var(--accent-ink)}
.grow{flex:1;min-width:0}
.btn{border:1px solid var(--edge);border-radius:4px;background:#fff;padding:7px 14px;line-height:1.4;white-space:nowrap}
.btn.dark{background:var(--accent);border-color:var(--accent);color:var(--accent-ink)}
.btn.small{padding:3px 10px;font-size:12px}
.btn.warn{color:var(--warn);border-color:var(--warn)}
.plain{border:0;background:transparent;padding:0;text-align:left}
.chips{display:flex;flex-wrap:wrap;gap:6px;align-items:center}
.chip{border:1px solid var(--edge);border-radius:4px;background:#fff;padding:5px 12px;font-size:12px;white-space:nowrap}
.chip.on{background:var(--accent);border-color:var(--accent);color:var(--accent-ink)}
.label{font-size:12px;color:var(--soft)}
.hint{font-size:12px;color:var(--faint)}
.warntext{color:var(--warn);font-weight:700}
.field{display:flex;flex-direction:column;gap:5px;font-size:12px;color:var(--soft);min-width:0}
.field input,.field select,.field textarea{width:100%;color:var(--ink)}
.row2{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(180px,100%),1fr));gap:12px}
/* iOS 的日期欄位有固定寬度，需解除才能依欄寬顯示 */
@supports (-webkit-touch-callout:none){
  input[type=date]{-webkit-appearance:none;appearance:none;display:flex;align-items:center;min-width:0;max-width:100%}
  input[type=date]::-webkit-date-and-time-value{text-align:left;margin:0}
}
.card{border:1px solid var(--line);border-radius:6px;padding:14px 16px;display:flex;flex-direction:column;gap:10px;min-width:0}
.main{flex:1;width:100%;max-width:1180px;margin:0 auto;padding:16px;display:flex;flex-direction:column;gap:14px;min-width:0}
.main.narrow{max-width:900px}
.foot{border-top:1px solid var(--line);padding:9px 16px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;font-size:11px;color:var(--faint);letter-spacing:.06em}
.link{border:0;background:transparent;padding:4px 0;color:var(--mid);text-align:left}
.badge{border:1px solid #888;border-radius:3px;padding:1px 7px;font-size:11px;white-space:nowrap}
.badge.warn{border-color:var(--warn);color:var(--warn)}
.fold{width:26px;height:28px;flex:none;border:0;background:transparent;color:var(--soft);padding:0}
.spacer26{width:26px;flex:none}
.check{width:18px;height:18px;flex:none;border:1.5px solid #888;border-radius:4px;background:#fff;color:#fff;font-size:11px;line-height:1;padding:0;display:inline-flex;align-items:center;justify-content:center}
.check.on{background:#666;border-color:#666}
.handle{display:inline-flex;align-items:center;justify-content:center;width:18px;height:28px;flex:none;cursor:grab;touch-action:none;user-select:none;-webkit-user-select:none;-webkit-touch-callout:none;color:#888}
.dragging{opacity:.45}
.drop-before{box-shadow:inset 0 3px 0 var(--accent)}
.drop-after{box-shadow:inset 0 -3px 0 var(--accent)}
.drop-into{background:var(--sel)}
.done-text{color:#6b6b6b;text-decoration:line-through}
.clash{flex-basis:100%;border:1px solid var(--warn);border-radius:4px;padding:6px 10px;font-size:12px;display:flex;flex-wrap:wrap;gap:6px;align-items:center;color:var(--ink);background:#fff}
.clash span{flex:1;min-width:140px;word-break:break-all}

/* 任務清單 */
.tasks{flex:1;display:flex;align-items:stretch;min-width:0}
.cases{width:200px;flex:none;background:var(--panel);border-right:1px solid var(--line);padding:14px 10px;display:flex;flex-direction:column;gap:2px}
.cases button{border:0;background:transparent;border-radius:4px;text-align:left;padding:8px 10px;display:flex;gap:8px;justify-content:space-between}
.cases button.on{background:#fff;font-weight:700}
.list{flex:1;min-width:0;padding:16px;display:flex;flex-direction:column;gap:14px}
.side{width:380px;flex:none;border-left:1px solid var(--line);padding:14px 16px;position:sticky;top:var(--top,57px);align-self:flex-start;max-height:calc(100vh - var(--top,57px));overflow:auto;display:flex;flex-direction:column;gap:14px}
.quick{border:1px solid var(--edge);border-radius:6px;padding:10px 12px;display:flex;flex-direction:column;gap:8px}
.quick>input{border:0;padding:0;font-size:15px;width:100%;height:30px}
.quick>input:focus{outline:0}
.group{display:flex;flex-direction:column;border-radius:4px}
.group-head{display:flex;align-items:center;gap:6px;min-height:28px}
.titem{border-bottom:1px solid #eee}
.trow{display:flex;align-items:center;flex-wrap:wrap;gap:8px;padding:3px 4px;border-radius:4px;min-height:38px}
.trow.sel{background:var(--sel)}
.trow input.title,.srow input.title{flex:1 1 140px;border:0;background:transparent;padding:0 4px;height:30px;font-size:14px}
.trow input.title:focus,.srow input.title:focus{outline:0;background:#fff;box-shadow:0 0 0 1px #bbb}
.meta{font-size:12px;color:var(--soft);white-space:nowrap}
.subs{padding:0 0 8px 54px;display:flex;flex-direction:column}
.srow{display:flex;align-items:center;flex-wrap:wrap;gap:8px;min-height:32px}
.srow input.title{font-size:13px;height:28px}
.addline{border:0;border-radius:0;background:transparent;font-size:13px;padding:0 4px;height:34px;width:100%}
.donebox{border-top:1px solid var(--line);padding-top:8px;display:flex;flex-direction:column}
.donerow{display:flex;align-items:center;gap:10px;min-height:36px;color:#6b6b6b}
.donerow button.name{flex:1;min-width:0;border:0;background:transparent;text-align:left;color:#6b6b6b;text-decoration:line-through;padding:4px 0}
.help{background:var(--panel);border-bottom:1px solid var(--line);padding:8px 16px;display:flex;flex-wrap:wrap;gap:6px 18px;font-size:12px;color:var(--mid)}
.detail-title{width:100%;font-size:16px;font-weight:700}
.thumbs{display:flex;flex-wrap:wrap;gap:8px}
.thumb{display:flex;flex-direction:column;align-items:center;gap:2px}
.thumb img{width:82px;height:82px;object-fit:cover;border:1px solid var(--line);border-radius:4px;display:block}
.thumb .link{font-size:11px;padding:0}
.upload{border:1px dashed #bbb;border-radius:4px;padding:8px 12px;font-size:13px;cursor:pointer;text-align:center;align-self:flex-start;position:relative}
.upload input{position:absolute;width:1px;height:1px;opacity:0}
.subedit{margin:4px 0 8px 27px;background:var(--panel);border-radius:4px;padding:10px;display:flex;flex-direction:column;gap:8px}
.linkbox{background:var(--panel);border-radius:4px;padding:8px 10px;display:flex;flex-direction:column;gap:6px;font-size:12px}
.linkbox>div{display:flex;gap:8px;align-items:flex-start;word-break:break-all}

/* 總覽 */
.stats{display:grid;grid-template-columns:repeat(6,1fr);gap:8px}
.stat{border:1px solid var(--line);border-radius:6px;background:#fff;padding:10px 12px;display:flex;flex-direction:column;gap:2px;text-align:left}
.stat b{font-size:20px}
.stat.on{border-color:var(--accent)}
.stat.alert b{color:var(--warn)}
.tabs{display:flex;border-bottom:1px solid var(--line);flex-wrap:wrap}
.tabs button{border:0;border-bottom:2px solid transparent;background:transparent;color:var(--soft);padding:8px 14px;margin-bottom:-1px}
.tabs button.on{border-bottom-color:var(--accent);color:var(--ink);font-weight:700}
.items>div{display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap;padding:6px 0;border-bottom:1px solid #eee;font-size:13px}
.table{border:1px solid var(--line);border-radius:6px;overflow:hidden}
.table .tr{display:grid;grid-template-columns:1.5fr 1.5fr 1.5fr 1fr .9fr;gap:6px 12px;width:100%;padding:12px 14px;border:0;border-bottom:1px solid var(--line);background:#fff;text-align:left;align-items:start}
.table .tr.th{background:var(--panel);font-size:12px;color:var(--soft);padding:8px 14px}
.table .tr:last-child{border-bottom:0}
.table .tr.sel{background:var(--panel)}
.table .tr>span{display:flex;flex-direction:column;gap:3px;min-width:0;word-break:break-word}
.table .tr>span.alerts{flex-direction:row;flex-wrap:wrap;align-content:flex-start;gap:4px}
.table .tr>span.noteline{grid-column:1/-1;flex-direction:row;gap:10px;font-size:12px;align-items:baseline}
.table .tr>span.noteline .t{flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.segs{display:flex;gap:2px;align-items:center}
.segs i{flex:1;height:5px;background:#e0e0e0;border-radius:1px}
.segs i.on{background:#555}
.segs s{width:6px;flex:none}
.peek{position:fixed;top:0;right:0;bottom:0;width:420px;max-width:100%;z-index:40;background:#fff;border-left:1px solid var(--edge);display:flex;flex-direction:column;box-shadow:-6px 0 18px rgba(0,0,0,.08)}
.peek>header,.peek>footer{padding:12px 16px;display:flex;gap:10px;align-items:center;border-bottom:1px solid var(--line)}
.peek>header{padding-top:max(12px,env(safe-area-inset-top))}
.peek>footer{border-bottom:0;border-top:1px solid var(--line)}
.peek>.body{flex:1;overflow:auto;padding:14px 16px;display:flex;flex-direction:column;gap:16px}
.peektask{border-bottom:1px solid #eee;padding:6px 0;display:flex;flex-direction:column;gap:6px}
.msitem{display:flex;align-items:center;gap:8px}
.msitem .name{font-size:13px}
.progress{height:4px;background:#eee;border-radius:2px}
.progress div{height:100%;background:#555;border-radius:2px}
.casegrid{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:14px;align-items:start}
.col{display:flex;flex-direction:column;gap:14px;min-width:0}
.kv{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px}
.kv>div{display:flex;flex-direction:column;gap:2px;word-break:break-word}
.pre{white-space:pre-wrap;word-break:break-word;background:var(--panel);border-radius:4px;padding:8px 10px;font-size:13px}
.note-latest{display:flex;flex-direction:column;gap:2px;font-size:14px;word-break:break-word}
.note-old{display:flex;flex-direction:column;gap:2px;border-bottom:1px solid #eee;padding:6px 0;font-size:13px;word-break:break-word}
.inline{display:flex;gap:6px;align-items:center}
.inline>input,.inline>select{flex:1}

/* 甘特圖 */
.gantt-wrap{border:1px solid var(--line);border-radius:6px;overflow:auto}
.gantt{min-width:560px}
.gantt .gr{display:flex;border-bottom:1px solid #eee;min-height:40px}
.gantt .gname{width:190px;flex:none;border:0;border-right:1px solid var(--line);background:#fff;padding:5px 10px;text-align:left;display:flex;flex-direction:column;justify-content:center;font-size:12px;position:sticky;left:0;z-index:2}
.gantt .gtrack{flex:1;position:relative}
.gantt .gm{position:absolute;top:0;bottom:0;border-left:1px solid #eee;font-size:11px;color:var(--faint);padding:4px 3px;white-space:nowrap;overflow:hidden}
.gantt .bar{position:absolute;top:50%;height:10px;margin-top:-5px;background:#ddd;border-radius:2px;overflow:hidden}
.gantt .bar div{height:100%;background:#888}
.gantt .dot{position:absolute;top:50%;width:8px;height:8px;margin:-4px 0 0 -4px;border-radius:50%;background:#333}
.gantt .dot.late{background:var(--warn)}.gantt .dot.done{background:#bbb}
.gantt .now{position:absolute;top:0;bottom:0;border-left:1px solid var(--warn)}
.gantt-legend{display:flex;gap:14px;flex-wrap:wrap;padding:6px 10px;font-size:11px;color:var(--faint);position:sticky;left:0;width:max-content;max-width:100%}

/* 修繕、行政 */
.entry{border-bottom:1px solid #eee;padding:8px 0;display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center}
.entry .what{flex:1 1 220px;min-width:0;display:flex;flex-direction:column;gap:2px;word-break:break-word}
.entry .link{padding:4px 2px}
.entry.repair select{width:112px}
.entry.admin{flex-wrap:nowrap}.entry.admin .what{flex:1 1 0}.entry.admin>button{flex:none}
.swatch{width:30px;height:30px;border:1px solid var(--edge);border-radius:4px;padding:0}
.swatch[aria-pressed="true"]{box-shadow:0 0 0 2px #fff,0 0 0 3px var(--ink)}
input[type=color]{width:44px;height:34px;padding:2px}
.quad{display:grid;grid-template-columns:repeat(auto-fit,minmax(70px,1fr));gap:8px}
.preview{border:1px solid var(--edge);border-radius:4px;padding:6px 14px;font-size:13px}

/* 浮層 */
.overlay{position:fixed;inset:0;z-index:100;background:rgba(0,0,0,.38);display:flex;align-items:center;justify-content:center;padding:16px}
.dialog{width:100%;max-width:480px;max-height:90vh;overflow:auto;background:#fff;border:1px solid var(--line);border-radius:8px;padding:18px;display:flex;flex-direction:column;gap:12px}
.dialog.wide{max-width:640px}
.versions{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.versions>div{background:var(--panel);border:1px solid var(--line);border-radius:6px;padding:10px 12px;min-width:0;font-size:12px;display:flex;flex-direction:column;gap:6px;word-break:break-word}
.versions>div.theirs{border-color:var(--accent)}
.canvas{max-width:100%;max-height:52vh;align-self:center;border:1px solid var(--line);touch-action:none;cursor:crosshair}
.fixedpill{position:fixed;right:16px;bottom:16px;z-index:200;max-width:calc(100vw - 32px);display:flex;align-items:center;gap:10px;border-radius:4px;padding:7px 12px;font-size:12px;background:var(--accent);color:var(--accent-ink);box-shadow:0 2px 8px rgba(0,0,0,.18)}
.fixedpill.fail{background:var(--warn);color:#fff}
.fixedpill button{border:1px solid currentColor;background:transparent;color:inherit;border-radius:4px;padding:2px 10px;font-size:12px}
.toast{position:fixed;left:50%;bottom:62px;transform:translateX(-50%);z-index:190;display:flex;align-items:center;gap:12px;max-width:calc(100vw - 24px);background:#222;color:#fff;border-radius:6px;padding:9px 14px;font-size:13px}
.toast span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.toast button{border:0;background:transparent;color:#fff;text-decoration:underline;white-space:nowrap;padding:2px 4px}
.update{position:fixed;left:50%;top:70px;transform:translateX(-50%);z-index:210;display:flex;align-items:center;gap:12px;white-space:nowrap;background:#fff;border:1px solid var(--accent);border-radius:6px;padding:9px 14px;font-size:13px}
.center{min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;padding:16px;text-align:center}
.noteview{flex:1;min-height:0;width:100%;max-width:520px;margin:0 auto;display:flex;flex-direction:column}
.noteview>header{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:8px 12px;background:var(--panel);border-bottom:1px solid var(--line)}
.noteview select{width:100%}
.notelist{flex:1;min-height:0;overflow:auto;padding:0 12px 64px}
.notelist .entry{flex-wrap:nowrap}
.notelist .what{flex:1 1 0}
.floating{height:100vh;display:flex;flex-direction:column}

/* 手機版面（760px 以下） */
.bottomnav{display:none}
@media (max-width:760px){
  html,body{font-size:15px}
  input,select{height:44px;font-size:16px}
  .row2{grid-template-columns:minmax(0,1fr)}
  textarea{font-size:16px}
  .btn{min-height:44px;font-size:14px}
  .btn.small{min-height:36px}
  .chip{min-height:40px;font-size:13px}
  .link{min-height:36px}
  .fold{width:36px;height:44px}
  .spacer26{width:0}
  .handle{width:36px;height:44px}
  .check{width:24px;height:24px;border-radius:5px;font-size:14px}
  .top{padding-left:12px;padding-right:12px;flex-wrap:nowrap}
  .top .nav{display:none}
  .top select{flex:1}
  .main{padding:12px;padding-bottom:84px}
  .foot{display:none}
  .bottomnav{display:flex;position:fixed;left:0;right:0;bottom:0;z-index:35;background:#fff;border-top:1px solid var(--line);padding-bottom:env(safe-area-inset-bottom)}
  .bottomnav button{flex:1;min-height:54px;border:0;background:transparent;color:var(--mid);font-size:13px}
  .bottomnav button[aria-current="page"]{color:var(--ink);font-weight:700;box-shadow:inset 0 3px 0 var(--accent)}
  .tasks{display:block}
  .list{padding:10px 10px 150px}
  .trow{flex-wrap:nowrap;gap:4px;padding:2px 0;min-height:52px}
  .trow .open,.srow .open{flex:1;min-width:0;border:0;background:transparent;text-align:left;padding:6px 2px;display:flex;flex-direction:column;gap:2px;min-height:44px;justify-content:center}
  .trow .open>span,.srow .open>span{overflow-wrap:anywhere}
  .srow{flex-wrap:nowrap;gap:4px;min-height:48px}
  .subs{padding-left:26px}
  .addline{height:44px;font-size:16px}
  .donerow{min-height:48px}
  .capturebar{position:fixed;left:0;right:0;bottom:calc(55px + env(safe-area-inset-bottom));z-index:34;padding:8px 12px;background:#fff}
  .capturebar button{width:100%;height:50px;border:0;border-radius:6px;background:var(--accent);color:var(--accent-ink);font-size:16px;letter-spacing:.08em}
  .sheet{position:fixed;inset:0;z-index:50;background:#fff;display:flex;flex-direction:column;overflow:auto}
  .sheet>header{position:sticky;top:0;z-index:2;background:#fff;border-bottom:1px solid var(--line);padding:8px 12px;padding-top:max(8px,env(safe-area-inset-top));display:flex;align-items:center;gap:10px}
  .sheet>.body{padding:12px 14px 40px;display:flex;flex-direction:column;gap:14px}
  .stats{grid-template-columns:repeat(3,1fr)}
  .table{border:0;display:flex;flex-direction:column;gap:10px;overflow:visible}
  .table .tr{display:flex;flex-direction:column;border:1px solid var(--line)!important;border-radius:6px;gap:8px}
  .table .tr.th{display:none}
  .table .tr>span.noteline{flex-direction:column;gap:2px;order:-1}
  .table .tr>span.noteline .t{white-space:normal}
  .table .tr>span:first-child{order:-2}
  .peek{width:100%;border-left:0;z-index:50}
  .casegrid{grid-template-columns:1fr}
  .versions{grid-template-columns:1fr}
  .toast{bottom:136px}
  .fixedpill{bottom:auto;top:8px;right:8px}
  .gantt .gname{width:120px}
}
@media (min-width:761px) and (max-width:1100px){
  .cases{width:150px}
  .side{width:300px}
  .table .tr{grid-template-columns:1.4fr 1.4fr 1.4fr 1fr}
  .table .tr>span:nth-child(5){grid-column:4}
  .stats{grid-template-columns:repeat(3,1fr)}
}
`;

// ─── 共用狀態與工具 ───────────────────────────────────────────
const AppContext=createContext(null);
const useApp=()=>useContext(AppContext);
function useMobile(){
  const query="(max-width:760px)";
  const[mobile,setMobile]=useState(()=>window.matchMedia(query).matches);
  useEffect(()=>{const m=window.matchMedia(query),h=()=>setMobile(m.matches);m.addEventListener("change",h);return()=>m.removeEventListener("change",h);},[]);
  return mobile;
}
// 讓指定輸入框在下一次畫面更新後取得焦點
let wantFocus="";
function applyFocus(){
  if(!wantFocus)return;
  const el=document.querySelector(`[data-focus="${wantFocus}"]`);
  if(!el)return;
  wantFocus="";el.focus();
  try{el.setSelectionRange(el.value.length,el.value.length);}catch(e){}
}
function focusKey(k){wantFocus=k;setTimeout(applyFocus,0);setTimeout(applyFocus,80);}

// ─── 即時編輯欄位 ─────────────────────────────────────────────
// 停頓、按 Enter、離開欄位時寫入；若編輯期間同一欄位被他人修改，改由使用者選擇，不直接覆蓋
const editors=new Set();
const flushEdits=()=>editors.forEach(f=>f());
let onDroppedEdit=null;
function TextEdit({value,onCommit,multiline,allowEmpty,onKeyDown,onEmptyBackspace,onBlur,delay=1200,...rest}){
  const[draft,setDraft]=useState(null);
  const[clash,setClash]=useState(false);
  const state=useRef({draft:null,from:value,timer:null});
  const latest=useRef(null);latest.current={value,onCommit,allowEmpty};
  const api=useRef(null);
  if(!api.current){
    const reset=()=>{const s=state.current;clearTimeout(s.timer);s.draft=null;setDraft(null);setClash(false);};
    const flush=()=>{
      const s=state.current,{value,onCommit,allowEmpty}=latest.current;
      clearTimeout(s.timer);
      if(s.draft===null||s.draft===s.from)return"same";
      if(!allowEmpty&&!s.draft.trim())return"empty";
      if(value!==s.from&&value!==s.draft){setClash(true);return"clash";}
      s.from=s.draft;onCommit(s.draft);return"saved";
    };
    api.current={flush,reset};
  }
  const{flush,reset}=api.current;
  useEffect(()=>{
    editors.add(flush);
    return()=>{if(flush()==="clash"&&onDroppedEdit)onDroppedEdit(state.current.draft);editors.delete(flush);};
  },[]);
  useEffect(()=>{
    const s=state.current;
    if(s.draft!==null&&(s.draft===s.from||s.draft===value)&&value!==s.from){s.from=value;reset();}
  },[value]);
  const Tag=multiline?"textarea":"input";
  return(<>
    <Tag {...rest} value={draft??value}
      onChange={e=>{const v=e.target.value,s=state.current;if(s.draft===null)s.from=value;s.draft=v;setDraft(v);clearTimeout(s.timer);s.timer=setTimeout(flush,delay);}}
      onBlur={e=>{const r=flush();if(r!=="clash")reset();if(onBlur)onBlur(e);}}
      onKeyDown={e=>{
        if(composing(e))return;
        if(e.key==="Backspace"&&onEmptyBackspace&&(state.current.draft??value)===""){e.preventDefault();reset();onEmptyBackspace();return;}
        if(e.key==="Enter"&&!multiline)flush();
        if(e.key==="Escape"){reset();e.stopPropagation();return;}
        if(onKeyDown)onKeyDown(e,state.current.draft??value,flush);
      }}/>
    {clash&&<div className="clash" role="alert">
      <span>其他人剛把此欄改為「{value||"（空白）"}」</span>
      <button type="button" className="btn small" onClick={()=>{const s=state.current;latest.current.onCommit(s.draft);s.from=s.draft;reset();}}>用我的</button>
      <button type="button" className="btn small" onClick={()=>{state.current.from=value;reset();}}>用對方的</button>
    </div>}
  </>);
}
// 日期欄位：年份輸入完整後才寫入
function DateEdit({value,onCommit,...rest}){
  const[draft,setDraft]=useState(null);
  return(<input type="date" {...rest} value={draft??value??""}
    onChange={e=>{const v=e.target.value;if(v===""||v>="2000-01-01"){setDraft(null);onCommit(v);}else setDraft(v);}}
    onBlur={()=>setDraft(null)}/>);
}
// 尚未送出的新增文字（切換畫面後仍保留）
const draftStore=new Map();
function useStoredDraft(key){
  const[,force]=useState(0);
  return[draftStore.get(key)||"",v=>{if(v)draftStore.set(key,v);else draftStore.delete(key);force(n=>n+1);}];
}
// 固定的新增列：Enter 新增後留在原處繼續輸入
function AddLine({id,placeholder,onAdd,onUp,className="addline",label}){
  const[text,setText]=useStoredDraft(id);
  return(<input className={className} data-focus={id} aria-label={label||placeholder} enterKeyHint="send" placeholder={placeholder} value={text}
    onChange={e=>setText(e.target.value)}
    onKeyDown={e=>{
      if(composing(e))return;
      if(e.key==="Enter"){e.preventDefault();if(onAdd(text)!==false)setText("");}
      else if(e.key==="ArrowUp"&&onUp){e.preventDefault();onUp();}
    }}/>);
}
// 插入中的新列：Enter 送出並開下一列，離開欄位時有文字就送出
function DraftInput({focusId,placeholder,initial="",onSubmit,onClose,onTab,onBackspaceEmpty}){
  const[text,setText]=useState(initial);
  const sent=useRef(false);
  function submit(next){if(sent.current)return;sent.current=true;onSubmit(text,next);}
  return(<input className="title" data-focus={focusId} aria-label={placeholder} placeholder={placeholder} enterKeyHint="enter" value={text} autoFocus
    onChange={e=>setText(e.target.value)}
    onBlur={()=>{if(sent.current)return;if(text.trim())submit(false);else onClose();}}
    onKeyDown={e=>{
      if(composing(e))return;
      if(e.key==="Enter"){e.preventDefault();if(text.trim())submit(true);else onClose();}
      else if(e.key==="Escape"){sent.current=true;onClose();}
      else if(e.key==="Tab"&&onTab){if(onTab(text,e.shiftKey)){sent.current=true;e.preventDefault();}}
      else if(e.key==="Backspace"&&!text&&onBackspaceEmpty){e.preventDefault();sent.current=true;onBackspaceEmpty();}
    }}/>);
}

// ─── 小元件 ───────────────────────────────────────────────────
function Chips({options,isOn,onPick,label}){
  return(<div className="chips" role="group" aria-label={label}>
    {label&&<span className="label">{label}</span>}
    {options.map(o=>{const value=typeof o==="string"?o:o.value,text=typeof o==="string"?o:o.label;const on=isOn(value);
      return<button type="button" key={value} className={on?"chip on":"chip"} aria-pressed={on} onClick={()=>onPick(value)}>{text}</button>;})}
  </div>);
}
// 已不在名單上的負責人仍列出，避免看不到、取消不了
function MemberChips({members,selected,onChange,label="負責人"}){
  const list=[...members,...(selected||[]).filter(m=>!members.includes(m))];
  return<Chips label={label} options={list} isOn={m=>(selected||[]).includes(m)}
    onPick={m=>onChange((selected||[]).includes(m)?selected.filter(x=>x!==m):[...(selected||[]),m])}/>;
}
function PathCopy({value}){
  const[msg,setMsg]=useState("");
  async function copy(e){e.stopPropagation();setMsg(await copyText(value,e.target.ownerDocument)?"已複製":"複製失敗");setTimeout(()=>setMsg(""),1500);}
  return<button type="button" className="btn small" onClick={copy}>{msg||"複製路徑"}</button>;
}
function Linkified({text}){
  return splitLinks(text).map((p,i)=>
    p.type==="url"?<a key={i} href={p.value} target="_blank" rel="noopener noreferrer" onClick={e=>e.stopPropagation()}>{p.value}</a>
    :p.type==="path"?<span key={i} style={{wordBreak:"break-all"}}>{p.value} <PathCopy value={p.value}/></span>
    :<span key={i}>{p.value}</span>);
}
function LinkList({texts}){
  const links=linksIn(texts);
  if(!links.length)return null;
  return(<div className="linkbox"><span className="label">連結與路徑</span>
    {links.map(l=>(<div key={l.value}>{l.type==="url"
      ?<a href={l.value} target="_blank" rel="noopener noreferrer">{l.value}</a>
      :<><span className="grow">{l.value}</span><PathCopy value={l.value}/></>}</div>))}
  </div>);
}
function Check({done,onClick,label="標記完成"}){
  return<button type="button" className={done?"check on":"check"} aria-label={label} aria-pressed={done} onClick={onClick}>{done?"✓":""}</button>;
}
function Fold({open,onClick,label}){
  return<button type="button" className="fold" aria-label={label} aria-expanded={open} onClick={onClick}>{open?"▾":"▸"}</button>;
}
function Dialog({label,wide,onClose,children}){
  useEffect(()=>{const h=e=>{if(e.key==="Escape"&&onClose)onClose();};window.addEventListener("keydown",h);return()=>window.removeEventListener("keydown",h);},[onClose]);
  return(<div className="overlay"><div role="dialog" aria-label={label} className={wide?"dialog wide":"dialog"}>{children}</div></div>);
}

// ─── 拖曳排序（僅由左側把手開始，滑鼠與觸控共用）───────────────
// 可放置的位置標上 data-dz（群組）、data-id、data-cat
function useDragSort(){
  const[view,setView]=useState(null); // {group,id,over}
  const ref=useRef(null);
  function hit(){
    const d=ref.current;if(!d||!d.moved)return;
    const el=document.elementFromPoint(d.x,d.y)?.closest(`[data-dz="${d.group}"]`);
    let over=null;
    if(el){
      const r=el.getBoundingClientRect(),id=el.dataset.id||"";
      if(id!==String(d.id))over={id,cat:el.dataset.cat||"",after:id?d.y>r.top+r.height/2:d.y>r.top+44};
    }
    d.over=over;
    setView(v=>v&&JSON.stringify(v.over)===JSON.stringify(over)?v:{group:d.group,id:d.id,over});
  }
  function end(apply){
    const d=ref.current;if(!d)return;
    ref.current=null;clearInterval(d.timer);setView(null);
    if(apply&&d.moved&&d.over)d.drop(d.over);
  }
  useEffect(()=>()=>{if(ref.current)clearInterval(ref.current.timer);},[]);
  const handle=(group,id,drop)=>({
    onPointerDown:e=>{
      if(e.button>0)return;
      end(false);e.preventDefault();
      try{e.currentTarget.setPointerCapture(e.pointerId);}catch(x){}
      ref.current={group,id,drop,pointer:e.pointerId,x:e.clientX,y:e.clientY,startY:e.clientY,moved:false,over:null,
        timer:setInterval(()=>{const d=ref.current;if(!d||!d.moved)return;const v=d.y<110?-12:d.y>window.innerHeight-90?12:0;if(v){window.scrollBy(0,v);hit();}},30)};
      setView({group,id,over:null});
    },
    onPointerMove:e=>{const d=ref.current;if(!d||e.pointerId!==d.pointer)return;d.x=e.clientX;d.y=e.clientY;if(Math.abs(d.y-d.startY)>6)d.moved=true;hit();},
    onPointerUp:()=>end(true),
    onPointerCancel:()=>end(false),
    onLostPointerCapture:()=>end(false),
  });
  const mark=(group,id,cat="")=>{
    if(!view||view.group!==group)return"";
    if(id&&String(view.id)===String(id))return" dragging";
    const o=view.over;if(!o)return"";
    if(id)return String(o.id)===String(id)?(o.after?" drop-after":" drop-before"):"";
    return!o.id&&o.cat===cat?" drop-into":"";
  };
  return{handle,mark};
}
function Handle(props){
  return(<span className="handle" role="button" aria-label="拖曳排序" title="拖曳排序" {...props}>
    <svg width="8" height="14" viewBox="0 0 8 14" fill="currentColor" aria-hidden="true">{[2,7,12].map(y=>(<g key={y}><circle cx="2" cy={y} r="1.2"/><circle cx="6" cy={y} r="1.2"/></g>))}</svg>
  </span>);
}

// ─── 照片 ─────────────────────────────────────────────────────
function Photos({images,target,addLabel="＋ 照片"}){
  const{ops,addFiles,uploading}=useApp();
  const[confirm,setConfirm]=useState("");
  const key=(img,i)=>img.fileId||`i${i}`;
  const busy=uploading[`${target.tid}:${target.sid||""}`]||0;
  return(<div className="col" style={{gap:8}}>
    {(images||[]).length>0&&<div className="thumbs">{images.map((img,i)=>(<div className="thumb" key={key(img,i)}>
      <a href={img.viewUrl||img.thumbUrl} target="_blank" rel="noopener noreferrer"><img src={img.thumbUrl} alt={img.fileName||"照片"}/></a>
      {confirm===key(img,i)
        ?<span><button type="button" className="link warntext" onClick={()=>{ops.removeImage(target,img,i);setConfirm("");}}>確認移除</button>　<button type="button" className="link" onClick={()=>setConfirm("")}>取消</button></span>
        :<button type="button" className="link" onClick={()=>setConfirm(key(img,i))}>移除</button>}
    </div>))}</div>}
    <label className="upload">{busy?`上傳中…（${busy}）`:addLabel}
      <input type="file" accept="image/*" multiple onChange={e=>{addFiles(e.target.files,target);e.target.value="";}}/>
    </label>
  </div>);
}

// ─── 子任務 ───────────────────────────────────────────────────
const sortSubs=subs=>[...subs.filter(s=>!s.done),...subs.filter(s=>s.done)];
const subLabel=s=>[dueText(s.due),(s.owners||[]).join("、"),(s.images||[]).length?`圖 ${s.images.length}`:"",s.note?"備註":""].filter(Boolean).join(" · ");
function addSubFromText(ops,members,pid,tid,text,after){
  const p=parseQuick(text,members);
  if(!p.title)return false;
  return ops.addSub(pid,tid,{name:p.title,due:p.due,owners:p.owners},after);
}
function SubFields({pid,tid,sub}){
  const{ops,members}=useApp();
  const patch=v=>ops.patchSub(pid,tid,sub.id,v);
  return(<div className="subedit">
    <label className="field">期限<DateEdit value={sub.due||""} onCommit={due=>patch({due})}/></label>
    <MemberChips members={members} selected={sub.owners||[]} onChange={owners=>patch({owners})}/>
    <TextEdit multiline allowEmpty rows={2} aria-label="子任務備註" placeholder="備註（選填）" value={sub.note||""} onCommit={note=>patch({note})}/>
    <Photos images={sub.images||[]} target={{pid,tid,sid:sub.id}} addLabel="＋ 子任務照片"/>
  </div>);
}

// ─── 任務詳情 ─────────────────────────────────────────────────
function TaskDetail({pid,task,onClose,mobile}){
  const{ops,members,addFiles}=useApp();
  const[folded,setFolded]=useState(false);
  const[editing,setEditing]=useState(null);
  const drag=useDragSort();
  const patch=v=>ops.patchTask(pid,task.id,v);
  const subs=sortSubs(task.subtasks||[]);
  const canFold=subs.length>=2;
  const group=`psub${task.id}`;
  const header=(<>
    <button type="button" className="btn" onClick={()=>ops.toggleTask(pid,task.id)}>{task.done?`已完成${task.doneAt?` ${shortDate(task.doneAt)}`:""}（點此還原）`:"標記完成"}</button>
    <span className="hint grow">修改即時生效</span>
  </>);
  const body=(<>
    <TextEdit className="detail-title" aria-label="任務名稱" value={task.name} onCommit={name=>patch({name})}/>
    <Chips label="類別" options={categoriesOf([task])} isOn={c=>(task.category||"設計")===c} onPick={c=>{if(c!==task.category)ops.moveTask(pid,task.id,"",c,true);}}/>
    <label className="field">期限<DateEdit value={task.due} onCommit={due=>patch({due})}/></label>
    <MemberChips members={members} selected={task.owners} onChange={owners=>patch({owners})}/>
    <TextEdit multiline allowEmpty rows={4} data-focus="note" aria-label="備註" placeholder="備註、尺寸、現場狀況…" value={task.note} onCommit={note=>patch({note})}/>
    <LinkList texts={[task.name,task.note,...subs.flatMap(s=>[s.name,s.note])]}/>
    <div className="col" style={{gap:2}}>
      <div className="group-head">
        {canFold&&<Fold open={!folded} label="展開或收合子任務清單" onClick={()=>setFolded(!folded)}/>}
        <span className="label">子任務 {subs.length?`${subs.filter(s=>s.done).length}/${subs.length}`:""}</span>
      </div>
      {(!canFold||!folded)&&<>
        {subs.map(s=>(<div key={s.id} className={`titem${drag.mark(group,s.id)}`} data-dz={group} data-id={s.id}>
          <div className="srow">
            <Handle {...drag.handle(group,s.id,o=>ops.moveSub(pid,task.id,s.id,o.id,o.after))}/>
            <Check done={s.done} label="切換子任務完成" onClick={()=>ops.toggleSub(pid,task.id,s.id)}/>
            {mobile
              ?<button type="button" className="open" aria-expanded={editing===s.id} onClick={()=>setEditing(editing===s.id?null:s.id)}>
                <span className={s.done?"done-text":""}>{s.name}</span><span className="meta">{subLabel(s)||"期限／負責人"}</span></button>
              :<>
                <TextEdit className={s.done?"title done-text":"title"} data-focus={`p${s.id}`} aria-label="子任務名稱" value={s.name} onCommit={name=>ops.patchSub(pid,task.id,s.id,{name})}
                  onEmptyBackspace={()=>{ops.removeSub(pid,task.id,s.id);focusKey("padd");}}/>
                <button type="button" className="chip" aria-expanded={editing===s.id} aria-label="設定子任務期限與負責人" onClick={()=>setEditing(editing===s.id?null:s.id)}>{subLabel(s)||"期限／負責人"}</button>
                <button type="button" className="link" aria-label="刪除子任務" onClick={()=>ops.removeSub(pid,task.id,s.id)}>×</button>
              </>}
          </div>
          {editing===s.id&&<>
            {mobile&&<div className="subedit" style={{marginBottom:0}}><label className="field">子任務名稱<TextEdit value={s.name} onCommit={name=>ops.patchSub(pid,task.id,s.id,{name})}/></label></div>}
            <SubFields pid={pid} tid={task.id} sub={s}/>
            {mobile&&<div className="chips" style={{padding:"0 0 8px 27px"}}>
              <button type="button" className="btn warn" onClick={()=>{ops.removeSub(pid,task.id,s.id);setEditing(null);}}>刪除子任務</button>
              <button type="button" className="btn" onClick={()=>setEditing(null)}>完成編輯</button></div>}
          </>}
        </div>))}
        <AddLine id="padd" placeholder="＋ 新增子任務，可輸入 @人員 明天" onAdd={text=>addSubFromText(ops,members,pid,task.id,text)}/>
      </>}
    </div>
    <div className="col" style={{gap:6}}>
      <span className="label">{mobile?"照片":"照片：點一下此面板後按 Ctrl + V，或直接拖入"}</span>
      <Photos images={task.images||[]} target={{pid,tid:task.id}}/>
    </div>
    <button type="button" className="btn warn" style={{alignSelf:"flex-start"}} onClick={()=>{ops.removeTask(pid,task.id);onClose();}}>刪除此任務</button>
  </>);
  if(mobile)return(<div className="sheet" role="dialog" aria-label="任務詳情">
    <header><button type="button" className="btn" onClick={onClose}>‹ 返回</button>{header}</header>
    <div className="body">{body}</div>
  </div>);
  return(<aside className="side" tabIndex={0} aria-label="任務詳情"
    onDragOver={e=>e.preventDefault()} onDrop={e=>{e.preventDefault();addFiles(e.dataTransfer.files,{pid,tid:task.id});}}>
    <div className="inline">{header}<button type="button" className="btn small" aria-label="關閉詳情" onClick={onClose}>×</button></div>
    {body}
  </aside>);
}

// ─── 任務清單 ─────────────────────────────────────────────────
const categoriesOf=tasks=>[...TASK_CATEGORIES,...new Set(tasks.map(t=>t.category||"設計").filter(c=>!TASK_CATEGORIES.includes(c)))];

function TaskPage({pid,tid,capture}){
  const{projects,members,ops,nav,mobile,addFiles}=useApp();
  const active=projects.filter(p=>!p.archived);
  const project=projects.find(p=>p.id===pid)||active.find(p=>p.status==="進行中")||active[0]||null;
  const[open,setOpen]=useState({});
  const[closed,setClosed]=useState({});
  const[draftRow,setDraftRow]=useState(null); // {cat,after} 或 {tid,after}
  const[addingSub,setAddingSub]=useState(null);
  const[showDone,setShowDone]=useState(false);
  const[help,setHelp]=useState(false);
  const[cat,setCat]=useState("設計");
  const[quick,setQuick]=useStoredDraft(`quick:${project?.id}`);
  const[ignored,setIgnored]=useState("");
  const drag=useDragSort();
  useEffect(()=>{setDraftRow(null);setAddingSub(null);},[project?.id]);
  useEffect(()=>{if(project)writeStore("wd_case",project.id);},[project?.id]);
  useEffect(applyFocus);

  if(!project)return(<main className="main"><p className="hint">尚無案件，請先在「總覽」新增案件。</p></main>);
  const id=project.id;
  const listCases=[...active,...(project.archived?[project]:[])];
  const pending=project.tasks.filter(t=>!t.done);
  const done=project.tasks.filter(t=>t.done).sort((a,b)=>(b.doneAt||b.updatedAt||"").localeCompare(a.doneAt||a.updatedAt||""));
  const selected=project.tasks.find(t=>String(t.id)===String(tid))||null;
  const cats=categoriesOf(project.tasks);
  const parsed=parseQuick(quick,members,ignored);
  const select=taskId=>{if(String(taskId)!==String(tid))nav.setTask(id,taskId);};

  function addToCat(category,text,after){
    const p=parseQuick(text,members);
    if(!p.title)return false;
    return ops.addTask(id,{name:p.title,due:p.due,owners:p.owners,category},after);
  }
  function quickAdd(openNote){
    if(!parsed.title)return;
    const added=ops.addTask(id,{name:parsed.title,due:parsed.due,owners:parsed.owners,category:cat});
    setQuick("");setIgnored("");setClosed(c=>({...c,[id+cat]:false}));
    if(openNote){nav.setTask(id,added);focusKey("note");}else focusKey("quick");
  }
  const rowsIn=category=>pending.filter(t=>(t.category||"設計")===category);

  function indent(task){
    const list=rowsIn(task.category||"設計"),i=list.findIndex(t=>t.id===task.id);
    if(i<1)return false;
    if((task.subtasks||[]).length){ops.say("含有子任務的項目無法再降一層");return true;}
    ops.indentTask(id,task.id,list[i-1].id);
    setOpen(o=>({...o,[list[i-1].id]:true}));focusKey(`s${task.id}`);
    return true;
  }
  function taskKeys(task,e,text,flush){
    const list=rowsIn(task.category||"設計"),i=list.findIndex(t=>t.id===task.id);
    if(e.key==="Enter"){e.preventDefault();if(text.trim())setDraftRow({cat:task.category||"設計",after:task.id,n:newId()});}
    else if(e.key==="Tab"&&!e.shiftKey){flush();if(indent(task))e.preventDefault();}
    else if(e.key==="ArrowUp"&&list[i-1]){e.preventDefault();focusKey(`t${list[i-1].id}`);}
    else if(e.key==="ArrowDown"&&list[i+1]){e.preventDefault();focusKey(`t${list[i+1].id}`);}
  }
  function subKeys(task,sub,e,text,flush){
    const list=sortSubs(task.subtasks||[]),i=list.findIndex(s=>s.id===sub.id),up=list[i-1],down=list[i+1];
    if(e.key==="Enter"){e.preventDefault();if(text.trim())setDraftRow({tid:task.id,after:sub.id,n:newId()});}
    else if(e.key==="Tab"&&e.shiftKey){e.preventDefault();flush();ops.outdentSub(id,task.id,sub.id);focusKey(`t${sub.id}`);}
    else if(e.key==="ArrowUp"){e.preventDefault();focusKey(up?`s${up.id}`:`t${task.id}`);}
    else if(e.key==="ArrowDown"){e.preventDefault();focusKey(down?`s${down.id}`:`add${task.id}`);}
  }

  // 插入中的新任務／子任務列
  const taskDraft=()=>{
    const d=draftRow;
    return(<div className="titem" key={`d${d.n}`}><div className="trow">
      <span className="spacer26"/><span className="check" aria-hidden="true"/>
      <DraftInput focusId={`d${d.n}`} placeholder="新任務" initial={d.text}
        onSubmit={(text,next)=>{const added=addToCat(d.cat,text,d.after);setDraftRow(next&&added?{cat:d.cat,after:added,n:newId()}:null);}}
        onClose={()=>setDraftRow(null)}
        onBackspaceEmpty={()=>{setDraftRow(null);focusKey(`t${d.after}`);}}
        onTab={(text,shift)=>{
          if(shift)return false;
          setDraftRow({tid:d.after,after:null,text,n:newId()});setOpen(o=>({...o,[d.after]:true}));return true;
        }}/>
    </div></div>);
  };
  const subDraft=task=>{
    const d=draftRow;
    return(<div className="srow" key={`d${d.n}`}><span className="check" aria-hidden="true"/>
      <DraftInput focusId={`d${d.n}`} placeholder="新子任務" initial={d.text}
        onSubmit={(text,next)=>{const added=addSubFromText(ops,members,id,task.id,text,d.after);setDraftRow(next&&added?{tid:task.id,after:added,n:newId()}:null);}}
        onClose={()=>setDraftRow(null)}
        onBackspaceEmpty={()=>{setDraftRow(null);focusKey(d.after?`s${d.after}`:`t${task.id}`);}}
        onTab={(text,shift)=>{
          if(!shift)return false;
          setDraftRow({cat:task.category||"設計",after:task.id,text,n:newId()});return true;
        }}/>
    </div>);
  };

  function renderTask(t){
    const subs=sortSubs(t.subtasks||[]);
    const canFold=subs.length>=2;
    const drafting=draftRow&&draftRow.tid===t.id;
    const showSubs=drafting||subs.length===1||(canFold&&!!open[t.id])||(!subs.length&&addingSub===t.id);
    const nLinks=linksIn([t.name,t.note,...subs.map(s=>s.name)]).length;
    const info=[subs.length?`${subs.filter(s=>s.done).length}/${subs.length}`:"",(t.images||[]).length?`圖 ${t.images.length}`:"",nLinks?`連結 ${nLinks}`:""].filter(Boolean);
    const dueEl=t.due?<span className={isLate(t.due)?"meta warntext":"meta"}>{dueText(t.due)}</span>:null;
    const fold=<Fold open={showSubs} label="展開或收合子任務" onClick={()=>setOpen(o=>({...o,[t.id]:!o[t.id]}))}/>;
    const group=`sub${t.id}`;
    const subHandle=s=><Handle {...drag.handle(group,s.id,o=>ops.moveSub(id,t.id,s.id,o.id,o.after))}/>;
    return(<div className="titem" key={t.id}>
      <div className={`trow${String(tid)===String(t.id)&&!mobile?" sel":""}${drag.mark("task",t.id)}`} data-dz="task" data-id={t.id}>
        <Handle {...drag.handle("task",t.id,o=>ops.moveTask(id,t.id,o.id,o.cat,o.after))}/>
        {!mobile&&(canFold?fold:<span className="spacer26"/>)}
        <Check done={false} onClick={()=>ops.toggleTask(id,t.id)}/>
        {mobile?<>
          <button type="button" className="open" onClick={()=>select(t.id)}>
            <span>{t.name}</span>
            <span className="chips" style={{gap:8}}>{isPayment(t.name)&&<span className="badge">請款</span>}{dueEl}{t.owners.length>0&&<span className="meta">{t.owners.join("、")}</span>}{info.length>0&&<span className="meta">{info.join("　")}</span>}</span>
          </button>
          {canFold?fold:<span className="spacer26"/>}
        </>:<>
          <TextEdit className="title" data-focus={`t${t.id}`} aria-label="任務名稱" value={t.name} onFocus={()=>select(t.id)}
            onCommit={name=>ops.patchTask(id,t.id,{name})} onKeyDown={(e,text,flush)=>taskKeys(t,e,text,flush)}
            onEmptyBackspace={(t.subtasks||[]).length||t.note||(t.images||[]).length?undefined:()=>{const list=rowsIn(t.category||"設計"),i=list.findIndex(x=>x.id===t.id),to=list[i-1]||list[i+1];ops.removeTask(id,t.id);focusKey(to?`t${to.id}`:"quick");}}/>
          {!subs.length&&String(tid)===String(t.id)&&addingSub!==t.id&&<button type="button" className="btn small" onClick={()=>{setAddingSub(t.id);focusKey(`add${t.id}`);}}>＋ 子任務</button>}
          {isPayment(t.name)&&<span className="badge">請款</span>}
          {info.length>0&&<span className="meta">{info.join("　")}</span>}
          {dueEl}
          {t.owners.length>0&&<span className="meta">{t.owners.join("、")}</span>}
          <button type="button" className="link" aria-label="開啟詳情" onClick={()=>select(t.id)}>›</button>
        </>}
      </div>
      {showSubs&&<div className="subs">
        {subs.map(s=>(<Fragment key={s.id}>
          <div className={`srow${drag.mark(group,s.id)}`} data-dz={group} data-id={s.id}>
            {subHandle(s)}
            <Check done={s.done} label="切換子任務完成" onClick={()=>ops.toggleSub(id,t.id,s.id)}/>
            {mobile
              ?<button type="button" className="open" onClick={()=>select(t.id)}><span className={s.done?"done-text":""}>{s.name}</span>{subLabel(s)&&<span className="meta">{subLabel(s)}</span>}</button>
              :<>
                <TextEdit className={s.done?"title done-text":"title"} data-focus={`s${s.id}`} aria-label="子任務名稱" value={s.name} onFocus={()=>select(t.id)}
                  onCommit={name=>ops.patchSub(id,t.id,s.id,{name})} onKeyDown={(e,text,flush)=>subKeys(t,s,e,text,flush)}
                  onEmptyBackspace={s.note||(s.images||[]).length?undefined:()=>{const i=subs.findIndex(x=>x.id===s.id);ops.removeSub(id,t.id,s.id);focusKey(subs[i-1]?`s${subs[i-1].id}`:`t${t.id}`);}}/>
                {s.due&&<span className={isLate(s.due,s.done)?"meta warntext":"meta"}>{dueText(s.due)}</span>}
                {(s.owners||[]).length>0&&<span className="meta">{s.owners.join("、")}</span>}
              </>}
          </div>
          {drafting&&draftRow.after===s.id&&subDraft(t)}
        </Fragment>))}
        {drafting&&!subs.some(s=>s.id===draftRow.after)&&subDraft(t)}
        <AddLine id={`add${t.id}`} placeholder="＋ 新增子任務，可輸入 @人員 明天" onAdd={text=>addSubFromText(ops,members,id,t.id,text)}
          onUp={()=>{const last=subs[subs.length-1];focusKey(last?`s${last.id}`:`t${t.id}`);}}/>
      </div>}
      {draftRow&&draftRow.cat&&draftRow.after===t.id&&taskDraft()}
    </div>);
  }

  const picker=(<select aria-label="選擇案件" value={id} onChange={e=>nav.go("tasks",e.target.value)}>
    {listCases.map(p=><option key={p.id} value={p.id}>{p.name}（{p.tasks.filter(t=>!t.done).length}）</option>)}
  </select>);

  return(<>
    {help&&!mobile&&<div className="help">
      <span><b>Enter</b> 在下方新增下一筆</span><span><b>Tab</b> 變成上一筆的子任務</span><span><b>Shift + Tab</b> 子任務升回任務</span>
      <span><b>空白列按 Backspace</b> 刪除</span><span><b>↑ ↓</b> 切換列</span><span><b>快速列 Shift + Enter</b> 新增後直接寫備註</span>
      <span><b>@人員</b> 指派 · <b>今天／明天／週三／下週一／12/5</b> 設期限</span><span><b>照片</b> 點右側面板後 Ctrl + V，或拖入</span>
      <span><b>左側六點把手</b> 拖曳排序，或拖到其他類別</span><span><b>完成的任務</b> 集中到最下方，再點一次即可還原</span>
    </div>}
    <div className="tasks" onPaste={e=>{
      if(!selected)return;
      const files=Array.from(e.clipboardData?.items||[]).filter(i=>i.kind==="file").map(i=>i.getAsFile());
      if(files.length&&addFiles(files,{pid:id,tid:selected.id}))e.preventDefault();
    }}>
      {!mobile&&<nav className="cases" aria-label="案件">
        <span className="label" style={{padding:"0 10px 6px"}}>案件</span>
        {listCases.map(p=>(<button type="button" key={p.id} className={p.id===id?"on":""} aria-pressed={p.id===id} onClick={()=>nav.go("tasks",p.id)}>
          <span>{p.name}{p.archived?"（封存）":""}</span><span className="hint">{p.tasks.filter(t=>!t.done).length}</span></button>))}
      </nav>}
      <main className="list">
        {mobile?picker:<>
          <div className="inline"><h1 className="grow">{project.name}</h1>
            <button type="button" className="link" onClick={()=>nav.go("case",id)}>案件資訊 →</button>
            <button type="button" className="btn small" aria-expanded={help} onClick={()=>setHelp(!help)}>操作提示</button></div>
          <section className="quick" aria-label="快速新增">
            <input data-focus="quick" aria-label="快速新增任務" placeholder="輸入任務後按 Enter，例如：確認磁磚數量 @人員 明天" value={quick} onChange={e=>setQuick(e.target.value)}
              onKeyDown={e=>{if(isEnter(e)){e.preventDefault();quickAdd(e.shiftKey);}}}/>
            <div className="chips">
              <Chips options={TASK_CATEGORIES} isOn={c=>c===cat} onPick={c=>{setCat(c);focusKey("quick");}}/>
              {parsed.due&&<button type="button" className="chip" aria-label="取消辨識到的期限" onClick={()=>{setIgnored(parsed.token);focusKey("quick");}}>期限 {dueText(parsed.due)} ×</button>}
              {parsed.owners.length>0&&<span className="meta">指派 {parsed.owners.join("、")}</span>}
              <span className="grow"/>
              <button type="button" className="btn dark" onClick={()=>quickAdd(false)}>新增</button>
            </div>
          </section>
        </>}
        {cats.map(c=>{
          const list=rowsIn(c),foldable=list.length>=2,shown=!foldable||!closed[id+c];
          return(<section key={c} className={`group${drag.mark("task","",c)}`} data-dz="task" data-cat={c}>
            <div className="group-head">
              {foldable&&<Fold open={shown} label="展開或收合類別" onClick={()=>setClosed(x=>({...x,[id+c]:shown}))}/>}
              <h2>{c} · {list.length}</h2>
            </div>
            {shown&&<>
              {list.map(renderTask)}
              {draftRow&&draftRow.cat===c&&!list.some(t=>t.id===draftRow.after)&&taskDraft()}
              <AddLine id={`cat:${id}:${c}`} placeholder={`＋ 在「${c}」新增任務`} onAdd={text=>addToCat(c,text)}/>
            </>}
          </section>);
        })}
        {done.length>0&&<section className="donebox" aria-label="已完成">
          <div className="group-head">
            {done.length>=2&&<Fold open={showDone} label="展開或收合已完成" onClick={()=>setShowDone(!showDone)}/>}
            <h2>已完成 · {done.length}</h2>
          </div>
          {(done.length===1||showDone)&&done.map(t=>(<div key={t.id} className={`donerow${String(tid)===String(t.id)&&!mobile?" drop-into":""}`}>
            <Check done label="還原為未完成" onClick={()=>ops.toggleTask(id,t.id)}/>
            <button type="button" className="name" onClick={()=>select(t.id)}>{t.name}</button>
            <span className="meta">{[t.category,t.owners.join("、"),t.doneAt?`${shortDate(t.doneAt)} 完成`:""].filter(Boolean).join(" · ")}</span>
          </div>))}
        </section>}
      </main>
      {!mobile&&(selected
        ?<TaskDetail key={selected.id} pid={id} task={selected} onClose={()=>nav.setTask(id,"")}/>
        :<aside className="side" style={{alignSelf:"stretch",maxHeight:"none"}}><p className="hint" style={{textAlign:"center",marginTop:40}}>點選任一任務<br/>在這裡查看與編輯詳情</p></aside>)}
    </div>
    {mobile&&selected&&<TaskDetail key={selected.id} mobile pid={id} task={selected} onClose={nav.closeTask}/>}
    {mobile&&!selected&&!capture&&<div className="capturebar"><button type="button" onClick={nav.openCapture}>＋ 記一筆</button></div>}
    {mobile&&capture&&!selected&&<CaptureSheet project={project} onClose={nav.closeCapture}/>}
  </>);
}

// ─── 手機快速記錄 ─────────────────────────────────────────────
function CaptureSheet({project,onClose}){
  const{ops,members,addFiles}=useApp();
  const[text,setText]=useStoredDraft(`capture:${project.id}`);
  const[cat,setCat]=useState("工程");
  const[due,setDue]=useState("");
  const[owners,setOwners]=useState([]);
  const[files,setFiles]=useState([]);
  const[recent,setRecent]=useState([]);
  const input=useRef(null);
  const monday=((8-new Date().getDay())%7)||7;
  const parsed=parseQuick(text,members);
  function save(){
    if(!parsed.title){input.current?.focus();return;}
    const who=[...new Set([...owners,...parsed.owners])];
    const added=ops.addTask(project.id,{name:parsed.title,due:parsed.due||due,owners:who,category:cat});
    if(files.length)addFiles(files,{pid:project.id,tid:added});
    setRecent(r=>[{id:added,text:[parsed.title,cat,dueText(parsed.due||due),who.join("、"),files.length?`照片 ${files.length}`:""].filter(Boolean).join(" · ")},...r].slice(0,5));
    setText("");setFiles([]);input.current?.focus();
  }
  return(<div className="sheet" role="dialog" aria-label="記一筆">
    <header><strong className="grow">記到「{project.name}」</strong><button type="button" className="btn" onClick={onClose}>完成</button></header>
    <div className="body">
      <input ref={input} autoFocus aria-label="任務內容" enterKeyHint="send" placeholder="例：確認磁磚數量 明天" value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>{if(isEnter(e)){e.preventDefault();save();}}}/>
      <Chips label="類別" options={TASK_CATEGORIES} isOn={c=>c===cat} onPick={setCat}/>
      <Chips label="期限" options={[{value:addDays(0),label:"今天"},{value:addDays(1),label:"明天"},{value:addDays(monday),label:"下週一"}]} isOn={v=>v===(parsed.due||due)} onPick={v=>setDue(due===v?"":v)}/>
      <label className="field">其他日期<DateEdit value={parsed.due||due} onCommit={setDue}/></label>
      <MemberChips members={members} selected={owners} onChange={setOwners}/>
      <label className="upload">拍照／選圖{files.length?`（已選 ${files.length} 張）`:""}
        <input type="file" accept="image/*" multiple onChange={e=>{const list=Array.from(e.target.files);setFiles(f=>[...f,...list]);e.target.value="";}}/></label>
      {files.length>0&&<button type="button" className="link" onClick={()=>setFiles([])}>清除已選照片</button>}
      <button type="button" className="btn dark" onClick={save}>記下，繼續下一筆</button>
      {recent.length>0&&<div className="col" style={{gap:4}}><span className="label">剛剛記下</span>{recent.map(r=><span key={r.id} className="meta" style={{whiteSpace:"normal"}}>{r.text}</span>)}</div>}
    </div>
  </div>);
}

// ─── 甘特圖 ───────────────────────────────────────────────────
function Gantt({rows,empty="尚無可顯示的期程"}){
  const wrap=useRef(null);
  const ready=rows.length>0;
  // 開啟時捲到今天附近（手機版寬度有限）
  useEffect(()=>{
    const el=wrap.current,line=el&&el.querySelector(".now");
    if(line)el.scrollLeft=Math.max(0,line.getBoundingClientRect().left-el.getBoundingClientRect().left+el.scrollLeft-el.clientWidth*0.7);
  },[ready]);
  const dates=rows.flatMap(r=>[r.start,r.end,...(r.dots||[]).map(d=>d.due)]).map(dayNum).filter(n=>!isNaN(n));
  if(!dates.length)return<p className="hint">{empty}</p>;
  const first=new Date(Math.min(...dates)*86400000),last=new Date(Math.max(...dates)*86400000);
  const month=(d,k)=>Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+k,1)/86400000;
  const min=month(first,0),max=month(last,1),span=Math.max(max-min,1);
  const at=n=>Math.max(0,Math.min(100,(n-min)/span*100));
  const months=[];
  for(let i=0;i<60&&month(first,i)<max;i++){const s=month(first,i),d=new Date(s*86400000);months.push({key:s,label:`${d.getUTCMonth()===0||i===0?`${d.getUTCFullYear()}/`:""}${d.getUTCMonth()+1}月`,left:at(s),width:at(month(first,i+1))-at(s)});}
  const nowAt=dayNum(today());
  return(<div className="gantt-wrap" ref={wrap}><div className="gantt" style={{minWidth:Math.max(560,months.length*64+190)}}>
    <div className="gr" style={{minHeight:26}}><span className="gname label">名稱</span><div className="gtrack">{months.map(m=><span key={m.key} className="gm" style={{left:`${m.left}%`,width:`${m.width}%`}}>{m.label}</span>)}</div></div>
    {rows.map(r=>{
      const s=dayNum(r.start),e=dayNum(r.end),bar=!isNaN(s)&&!isNaN(e);
      return(<div className="gr" key={r.key}>
        <button type="button" className="gname" onClick={r.open} disabled={!r.open} style={r.open?null:{opacity:1}}><span className={r.done?"done-text":""}>{r.name}</span>{r.sub&&<span className="hint">{r.sub}</span>}</button>
        <div className="gtrack">
          {bar&&<div className="bar" title={`${fmtDate(r.start)} – ${fmtDate(r.end)}`} style={{left:`${at(s)}%`,width:`${Math.max(0.6,at(e)-at(s))}%`}}><div style={{width:`${r.pct||0}%`}}/></div>}
          {(r.dots||[]).filter(d=>!isNaN(dayNum(d.due))).map((d,i)=><span key={i} className={d.done?"dot done":isLate(d.due)?"dot late":"dot"} style={{left:`${at(dayNum(d.due))}%`}} title={`${d.title}（${fmtDate(d.due)}）`}/>)}
          {nowAt>=min&&nowAt<=max&&<span className="now" style={{left:`${at(nowAt)}%`}}/>}
        </div>
      </div>);
    })}
    <div className="gantt-legend"><span>紅線：今天</span><span>黑點：任務期限</span><span>紅點：逾期</span><span>灰點：已完成</span></div>
  </div></div>);
}
const percent=list=>list.length?Math.round(list.filter(t=>t.done).length/list.length*100):0;

// ─── 案件近況 ─────────────────────────────────────────────────
const noteMeta=n=>{const{date,time}=localParts(n.createdAt);if(!date)return n.by;const age=-daysTo(date);return`${n.by} · ${age===0?`今天 ${time}`:`${shortDate(date)}（${age} 天前）`}${n.pending?" · 尚未送出":""}`;};
const noteStale=n=>{const{date}=localParts(n?.createdAt);return!!date&&-daysTo(date)>14;};
function NoteBlock({project}){
  const{notes,members,me,setMe}=useApp();
  const list=notes.byProject.get(project.id)||[];
  const latest=list[list.length-1];
  const[text,setText]=useStoredDraft(`note:${project.id}`);
  const[older,setOlder]=useState(false);
  const[ask,setAsk]=useState(false);
  const running=project.status==="進行中"||project.status==="規劃中";
  function save(){
    const value=text.trim();
    if(!value||notes.status!=="ready")return;
    if(!me){setAsk(true);return;}
    notes.add(project.id,value,me);setText("");setAsk(false);
  }
  return(<div className="col" style={{gap:8}}>
    <h2>近況</h2>
    {notes.status==="off"?<span className="hint">近況功能尚未啟用（需更新後端程式）。</span>
    :notes.status==="loading"?<span className="hint">讀取中…</span>:<>
      {notes.status==="error"&&<span className="warntext" style={{fontSize:12}}>近況讀取失敗 <button type="button" className="btn small" onClick={notes.reload}>重試</button></span>}
      {latest?<div className="note-latest"><span><Linkified text={latest.text}/></span><span className={running&&noteStale(latest)?"meta warntext":"meta"}>{noteMeta(latest)}</span></div>
        :notes.status==="ready"&&<span className="hint">尚無近況</span>}
      {notes.status==="ready"&&<>
        <div className="inline"><input aria-label="新增近況" enterKeyHint="send" maxLength={NOTE_MAX} placeholder="新增一則，例：等業主確認材質" value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>{if(isEnter(e)){e.preventDefault();save();}}}/>
          <button type="button" className="btn" onClick={save}>新增</button></div>
        {text.trim()&&<span className="hint">尚未儲存，按 Enter 或「新增」</span>}
        {ask&&!me&&<span className="warntext" style={{fontSize:12}}>請先選擇記錄人</span>}
        <Chips label="記錄人" options={members} isOn={m=>m===me} onPick={m=>{setMe(m);setAsk(false);}}/>
      </>}
      {list.length>1&&<>
        <button type="button" className="link" aria-expanded={older} onClick={()=>setOlder(!older)}>{older?"▾":"▸"} 先前紀錄（{list.length-1}）</button>
        {older&&<div>{list.slice(0,-1).reverse().map(n=>{const{date,time}=localParts(n.createdAt);return(<div className="note-old" key={n.id}><span><Linkified text={n.text}/></span><span className="meta">{n.by} · {fmtDate(date)} {time}</span></div>);})}</div>}
      </>}
    </>}
  </div>);
}

// ─── 里程碑 ───────────────────────────────────────────────────
const msOf=p=>p.milestones&&p.milestones.design&&p.milestones.construction?p.milestones:{design:p.milestones?.design||[],construction:p.milestones?.construction||[],...p.milestones};
function MilestoneChecks({project}){
  const{ops}=useApp();
  const ms=msOf(project);
  const toggle=(type,mid)=>ops.updateMilestones(project.id,ms,{...ms,[type]:ms[type].map(m=>m.id===mid?{...m,done:!m.done}:m)});
  return msTracks(project).map(([type,label,list])=>(<div key={type} className="col" style={{gap:4}}>
    <span className="label">{label}　{list.filter(m=>m.done).length}/{list.length}</span>
    {list.map(m=>(<div key={m.id} className="msitem"><Check done={m.done} label={m.label} onClick={()=>toggle(type,m.id)}/><span className={m.done?"name done-text":"name"}>{m.label}</span></div>))}
  </div>));
}
function MilestoneCard({project}){
  const{ops}=useApp();
  const[draft,setDraft]=useState(null); // {from,local}
  const copy=v=>JSON.parse(JSON.stringify(v));
  const ms=draft?draft.local:msOf(project);
  const change=(type,fn)=>setDraft(d=>({...d,local:{...d.local,[type]:fn(d.local[type]||[])}}));
  return(<section className="card">
    <div className="inline"><h2 className="grow">里程碑</h2>
      {draft?<>
        <button type="button" className="btn small" onClick={()=>setDraft(null)}>取消</button>
        <button type="button" className="btn small dark" onClick={()=>{ops.updateMilestones(project.id,draft.from,draft.local);setDraft(null);}}>儲存</button>
      </>:<button type="button" className="btn small" onClick={()=>{const cur=copy(msOf(project));setDraft({from:cur,local:copy(cur)});}}>編輯</button>}
    </div>
    {draft?[["design","設計"],["construction","工程"]].map(([type,label])=>(<div key={type} className="col" style={{gap:6}}>
      <span className="label">{label}</span>
      {(ms[type]||[]).map(m=>(<div key={m.id} className="inline">
        <Check done={m.done} label={m.label} onClick={()=>change(type,l=>l.map(x=>x.id===m.id?{...x,done:!x.done}:x))}/>
        <input aria-label="里程碑名稱" value={m.label} onChange={e=>change(type,l=>l.map(x=>x.id===m.id?{...x,label:e.target.value}:x))}/>
        <button type="button" className="link" aria-label="刪除里程碑" onClick={()=>change(type,l=>l.filter(x=>x.id!==m.id))}>×</button>
      </div>))}
      <button type="button" className="btn small" style={{alignSelf:"flex-start"}} onClick={()=>change(type,l=>[...l,{id:newId(),label:"新里程碑",done:false}])}>＋ 里程碑</button>
    </div>)):<MilestoneChecks project={project}/>}
  </section>);
}
const Alerts=({list})=>list.map(a=><span key={a.text} className={a.warn?"badge warn":"badge"}>{a.text}</span>);
function StatusChips({project}){
  const{ops}=useApp();
  return<Chips options={STATUS_LIST} isOn={s=>s===project.status} onPick={status=>ops.patchProject(project.id,{status})}/>;
}

// ─── 案件側邊面板 ─────────────────────────────────────────────
function PeekPanel({project,summary,onClose}){
  const{ops,members,nav}=useApp();
  const open=summary.open;
  function add(text){
    const p=parseQuick(text,members);
    if(!p.title)return false;
    const category=msOf(project).design.some(m=>!m.done)?"設計":"工程";
    ops.addTask(project.id,{name:p.title,due:p.due,owners:p.owners,category});
  }
  return(<aside className="peek" role="dialog" aria-label={project.name}>
    <header><span className="col grow" style={{gap:2}}><strong>{project.name}</strong><span className="meta">{project.id} · {fmtDate(project.end)}　<span className={summary.countWarn?"warntext":""}>{summary.count}</span></span></span>
      <button type="button" className="btn" onClick={onClose}>關閉</button></header>
    <div className="body">
      <StatusChips project={project}/>
      {summary.alerts.length>0&&<div className="chips"><Alerts list={summary.alerts}/></div>}
      <NoteBlock key={project.id} project={project}/>
      <section className="col" style={{gap:8}}><h2>里程碑</h2><MilestoneChecks project={project}/></section>
      <section className="col" style={{gap:0}}>
        <h2>未完成任務</h2>
        {[...open].sort(sortByDue).map(t=>(<div className="peektask" key={t.id}>
          <div className="inline"><Check done={false} onClick={()=>ops.toggleTask(project.id,t.id)}/>
            <button type="button" className="plain grow" onClick={()=>nav.go("tasks",project.id,{t:t.id})}>{t.name}</button><span className="meta">{t.category}</span></div>
          <div className="inline"><DateEdit aria-label="期限" value={t.due} onCommit={due=>ops.patchTask(project.id,t.id,{due})}/>
            <span className={isLate(t.due)?"meta warntext":"meta"}>{t.due?isLate(t.due)?"逾期":dueText(t.due):"未設期限"}</span></div>
          <MemberChips label="" members={members} selected={t.owners} onChange={owners=>ops.patchTask(project.id,t.id,{owners})}/>
        </div>))}
        {!open.length&&<span className="hint">沒有待辦任務</span>}
        <AddLine key={project.id} id={`peek:${project.id}`} placeholder="新增任務，按 Enter" onAdd={add}/>
      </section>
    </div>
    <footer><button type="button" className="btn dark" onClick={()=>nav.go("case",project.id)}>開啟完整案件頁</button><button type="button" className="link" onClick={()=>nav.go("tasks",project.id)}>任務清單</button></footer>
  </aside>);
}

// ─── 總覽 ─────────────────────────────────────────────────────
const allRepairs=(projects,customRepairs)=>[
  ...projects.flatMap(p=>(p.repairs||[]).map(r=>({...r,projectId:p.id,caseName:p.name,caseCode:p.id,archived:p.archived}))),
  ...(customRepairs||[]).map(r=>({...r,projectId:"__custom__",caseName:r.customProjectName||"手動輸入案件",caseCode:"",archived:false})),
];
const taskMeta=t=>[t.caseName,(t.owners||[]).join("、"),t.due?shortDate(t.due):"未設期限"].filter(Boolean).join(" · ");

function HomePage({tab,peek,panel}){
  const{projects,customRepairs,adminTasks,members,notes,nav,ops,me,isAdmin,openAdminLogin,mobile}=useApp();
  const[showRest,setShowRest]=useState(false);
  const[showArchive,setShowArchive]=useState(false);
  const[confirmDel,setConfirmDel]=useState("");
  const[person,setPerson]=useState("");
  const active=projects.filter(p=>!p.archived),archived=projects.filter(p=>p.archived);
  const tasks=active.flatMap(p=>p.tasks.map(t=>({...t,projectId:p.id,caseName:p.name})));
  const late=tasks.filter(t=>isLate(t.due,t.done)).sort(sortByDue);
  const pay=tasks.filter(t=>isPayment(t.name)&&!t.done).sort(sortByDue);
  const repairs=allRepairs(projects,customRepairs).filter(r=>r.status!=="已完成");
  const admin=adminTasks.filter(t=>!t.done).sort(sortByDue);
  const summaries=active.map(p=>{
    const list=notes.byProject.get(p.id)||[],latest=list[list.length-1];
    return{p,latest,s:caseSummary(p,repairs.filter(r=>r.projectId===p.id).length,latest)};
  });
  const order=(a,b)=>(b.s.alerts.some(x=>x.warn)-a.s.alerts.some(x=>x.warn))||(a.p.end||"9999").localeCompare(b.p.end||"9999");
  const running=summaries.filter(x=>x.s.running).sort(order),rest=summaries.filter(x=>!x.s.running).sort(order);
  const peeked=projects.find(p=>p.id===peek);
  const view=tab||"status";

  const stats=[
    {key:"running",label:"進行中案件",value:active.filter(p=>p.status==="進行中").length},
    {key:"done",label:"任務完成",value:`${tasks.filter(t=>t.done).length}／${tasks.length}`},
    {key:"late",label:"逾期任務",value:late.length,alert:late.length>0},
    {key:"repair",label:"修繕進行",value:repairs.length},
    {key:"admin",label:"行政待辦",value:admin.length},
    {key:"pay",label:"待請款",value:pay.length},
  ];
  const panels={
    late:{title:`逾期任務（${late.length}）`,items:late.map(t=>({key:`${t.projectId}${t.id}`,title:t.name,meta:`${taskMeta(t)} · 逾期 ${-daysTo(t.due)} 天`,warn:true,go:()=>nav.go("tasks",t.projectId,{t:t.id})}))},
    pay:{title:`工程請款（${pay.length} 待處理）`,items:pay.map(t=>({key:`${t.projectId}${t.id}`,title:t.name,meta:taskMeta(t),warn:isLate(t.due),go:()=>nav.go("tasks",t.projectId,{t:t.id})}))},
    repair:{title:`修繕進行（${repairs.length}）`,items:repairs.map(r=>({key:`${r.projectId}${r.id}`,title:r.desc,meta:[r.caseName,r.status,r.owner||"未指派",r.assignedDate?shortDate(r.assignedDate):""].filter(Boolean).join(" · "),warn:isLate(r.assignedDate),go:()=>nav.go("repair")}))},
    admin:{title:`行政待辦（${admin.length}）`,items:admin.map(t=>({key:t.id,title:t.name,meta:[(t.owners||[]).join("、")||"未指派",t.due?shortDate(t.due):"未設期限"].join(" · "),warn:isLate(t.due),go:()=>nav.go("admin")}))},
  };

  const row=({p,s,latest})=>(<button type="button" key={p.id} className={peek===p.id?"tr sel":"tr"} onClick={()=>nav.openPeek(p.id)}>
    <span><strong>{p.name}</strong><span className="meta">{p.status} · {p.members.filter(Boolean).join("、")||"未指派"}</span><span className="hint">{p.id}</span></span>
    <span><span>{s.stage}</span><span className="segs">{s.tracks.map(([type,,list],i)=><Fragment key={type}>{i>0&&<s/>}{list.map(m=><i key={m.id} className={m.done?"on":""} title={m.label+(m.done?"（完成）":"")}/>)}</Fragment>)}</span><span className="hint">{s.counts}</span></span>
    <span><span className="hint">下一步</span><span className={s.noNext?"warntext":""}>{s.nextName}</span><span className={s.nextWarn?"meta warntext":"meta"} style={{whiteSpace:"normal"}}>{s.nextMeta}</span></span>
    <span className="alerts"><Alerts list={s.alerts}/></span>
    <span><span>{fmtDate(p.end)}</span>{!s.endSoon&&<span className={s.countWarn?"meta warntext":"meta"}>{s.count}</span>}</span>
    {notes.status!=="off"&&<span className="noteline"><span className="hint">近況</span><span className={latest?"t":"t hint"}>{latest?latest.text:"尚無近況"}</span>{latest&&<span className={s.running&&noteStale(latest)?"meta warntext":"meta"}>{noteMeta(latest)}</span>}</span>}
  </button>);

  const personName=person||me||members[0]||"未指派";
  function personGroups(){
    const mine=owners=>personName==="未指派"?!(owners||[]).length:(owners||[]).includes(personName);
    const items=[];
    active.forEach(p=>p.tasks.filter(t=>!t.done).forEach(t=>{
      if(mine(t.owners))items.push({key:`${p.id}:${t.id}`,title:t.name,source:`${p.name} · ${t.category}`,due:t.due,toggle:()=>ops.toggleTask(p.id,t.id),open:()=>nav.go("tasks",p.id,{t:t.id})});
      if(personName!=="未指派")(t.subtasks||[]).filter(s=>!s.done&&mine(s.owners)).forEach(s=>items.push({key:`${p.id}:${t.id}:${s.id}`,title:s.name,source:`${p.name} · ${t.name}（子任務）`,due:s.due,toggle:()=>ops.toggleSub(p.id,t.id,s.id),open:()=>nav.go("tasks",p.id,{t:t.id})}));
    }));
    admin.filter(t=>mine(t.owners)).forEach(t=>items.push({key:`m${t.id}`,title:t.name,source:"行政任務",due:t.due,toggle:()=>ops.toggleAdmin(t.id),open:()=>nav.go("admin")}));
    repairs.filter(r=>personName==="未指派"?!r.owner:r.owner===personName).forEach(r=>items.push({key:`r${r.projectId}${r.id}`,title:r.desc,source:`${r.caseName} · 修繕（${r.status}）`,due:r.assignedDate,open:()=>nav.go("repair")}));
    items.sort(sortByDue);
    return[["逾期",x=>x.due&&daysTo(x.due)<0],["7 天內",x=>x.due&&daysTo(x.due)>=0&&daysTo(x.due)<=7],["之後",x=>x.due&&daysTo(x.due)>7],["未排期",x=>!x.due||isNaN(daysTo(x.due))]]
      .map(([name,test])=>({name,items:items.filter(test)})).filter(g=>g.items.length);
  }
  const groups=view==="person"?personGroups():[];

  return(<main className="main">
    {mobile&&<div className="inline"><h1 className="grow">專案進度</h1><button type="button" className="btn dark" onClick={()=>nav.go("new")}>＋ 案件</button></div>}
    <div className="stats">{stats.map(x=>(<button type="button" key={x.key} className={`stat${panel===x.key?" on":""}${x.alert?" alert":""}`} aria-expanded={panels[x.key]?panel===x.key:undefined}
      onClick={()=>{if(panels[x.key])nav.setPanel(panel===x.key?"":x.key);}}><span className="label">{x.label}</span><b>{x.value}</b></button>))}</div>
    {panels[panel]&&<section className="card">
      <div className="inline"><h2 className="grow">{panels[panel].title}</h2><button type="button" className="btn small" onClick={()=>nav.setPanel("")}>收合</button></div>
      <div className="items">{panels[panel].items.map(i=>(<div key={i.key}><button type="button" className="plain" onClick={i.go}>{i.title}</button><span className={i.warn?"meta warntext":"meta"}>{i.meta}</span></div>))}</div>
      {!panels[panel].items.length&&<span className="hint">目前沒有項目</span>}
    </section>}
    <div className="tabs">{[["status","案件狀態"],["gantt","甘特圖"],["person","個人任務"]].map(([k,l])=><button type="button" key={k} className={view===k?"on":""} onClick={()=>nav.setTab(k)}>{l}</button>)}</div>

    {view==="status"&&<div className="table">
      <div className="tr th"><span>案件</span><span>目前階段</span><span>下一步</span><span>提醒</span><span>預計完成</span></div>
      {running.map(row)}
      {!running.length&&<div className="tr"><span className="hint">沒有進行中或規劃中的案件</span></div>}
      {rest.length>0&&<><button type="button" className="link" style={{padding:"8px 14px"}} aria-expanded={showRest} onClick={()=>setShowRest(!showRest)}>{showRest?"▾":"▸"} 暫停與完成（{rest.length}）</button>{showRest&&rest.map(row)}</>}
    </div>}

    {view==="gantt"&&<Gantt rows={active.map(p=>({key:p.id,name:p.name,sub:p.members.filter(Boolean).join("、"),start:p.start,end:p.end,pct:percent(p.tasks),
      dots:p.tasks.filter(t=>t.due).map(t=>({due:t.due,done:t.done,title:t.name})),open:()=>nav.go("case",p.id,{tab:"gantt"})}))}/>}

    {view==="person"&&<div className="col">
      <Chips label="人員" options={[...members,"未指派"]} isOn={m=>m===personName} onPick={setPerson}/>
      {groups.map(g=>(<section key={g.name} className="col" style={{gap:0}}>
        <h2>{g.name} · {g.items.length}</h2>
        {g.items.map(i=>(<div className="entry" key={i.key}>
          {i.toggle?<Check done={false} onClick={i.toggle}/>:<span style={{width:18}}/>}
          <div className="what"><button type="button" className="plain" onClick={i.open}>{i.title}</button><span className="meta" style={{whiteSpace:"normal"}}>{i.source}</span></div>
          <span className={isLate(i.due)?"meta warntext":"meta"}>{i.due?dueText(i.due):"未設期限"}</span>
        </div>))}
      </section>))}
      {!groups.length&&<span className="hint">沒有未完成項目</span>}
    </div>}

    {archived.length>0&&<section className="col" style={{gap:4}}>
      <div className="inline"><button type="button" className="link grow" aria-expanded={showArchive} onClick={()=>setShowArchive(!showArchive)}>{showArchive?"▾":"▸"} 封存案件（{archived.length}）</button>
        {showArchive&&!isAdmin&&<button type="button" className="btn small" onClick={openAdminLogin}>管理員登入</button>}</div>
      {showArchive&&archived.map(p=>(<div className="entry" key={p.id}>
        <div className="what"><button type="button" className="plain" onClick={()=>nav.go("case",p.id)}>{p.name}</button><span className="meta">{p.id} · {fmtDate(p.end)}</span></div>
        <button type="button" className="btn small" onClick={()=>ops.patchProject(p.id,{archived:false,status:"進行中"})}>恢復</button>
        {isAdmin&&(confirmDel===p.id
          ?<><button type="button" className="btn small warn" onClick={()=>{ops.deleteProject(p.id);setConfirmDel("");}}>確認刪除（含任務與修繕）</button><button type="button" className="btn small" onClick={()=>setConfirmDel("")}>取消</button></>
          :<button type="button" className="btn small warn" onClick={()=>setConfirmDel(p.id)}>刪除</button>)}
      </div>))}
    </section>}
    {peeked&&<PeekPanel key={peeked.id} project={peeked} summary={(summaries.find(x=>x.p.id===peeked.id)||{s:caseSummary(peeked,0)}).s} onClose={nav.closePeek}/>}
  </main>);
}

// ─── 案件頁 ───────────────────────────────────────────────────
function CaseInfoCard({project}){
  const{ops,members}=useApp();
  const[form,setForm]=useState(null);
  const initial=useRef(null);
  const set=patch=>setForm(f=>({...f,...patch}));
  function start(){const f={name:project.name,client:project.client||"",clientDetail:project.clientDetail||"",start:project.start,end:project.end,type:project.type,members:project.members.filter(Boolean)};initial.current=f;setForm(f);}
  if(!form)return(<section className="card">
    <div className="inline"><h2 className="grow">案件資訊</h2><button type="button" className="btn small" onClick={start}>編輯</button></div>
    <div className="kv">{[["案件編號",project.id],["業主",project.client||"—"],["類型",project.type],["開始日期",fmtDate(project.start)],["預計完成",fmtDate(project.end)],["負責人員",project.members.filter(Boolean).join("、")||"未指派"]].map(([k,v])=><div key={k}><span className="label">{k}</span><span>{v}</span></div>)}</div>
    {project.clientDetail&&<div className="pre"><Linkified text={project.clientDetail}/></div>}
  </section>);
  return(<section className="card">
    <h2>編輯案件資訊</h2>
    <div className="row2">
      <label className="field">專案名稱<input value={form.name} onChange={e=>set({name:e.target.value})}/></label>
      <label className="field">業主<input value={form.client} onChange={e=>set({client:e.target.value})}/></label>
      <label className="field">開始日期<input type="date" value={form.start} onChange={e=>set({start:e.target.value})}/></label>
      <label className="field">預計完成<input type="date" value={form.end} onChange={e=>set({end:e.target.value})}/></label>
    </div>
    <label className="field">業主細部資訊<textarea rows={3} value={form.clientDetail} onChange={e=>set({clientDetail:e.target.value})} placeholder="停車格號碼、樓層位置…"/></label>
    <Chips label="類型" options={["室內","建築"]} isOn={t=>t===form.type} onPick={type=>set({type})}/>
    <MemberChips label="負責人員" members={members} selected={form.members} onChange={v=>set({members:v})}/>
    <div className="chips" style={{justifyContent:"flex-end"}}>
      <button type="button" className="btn" onClick={()=>setForm(null)}>取消</button>
      <button type="button" className="btn dark" disabled={!form.name.trim()} onClick={()=>{const changed=changedFields(initial.current,form);if(Object.keys(changed).length)ops.patchProject(project.id,changed);setForm(null);}}>儲存</button>
    </div>
  </section>);
}
function CasePage({pid,tab}){
  const{projects,customRepairs,templates,notes,ops,nav,mobile}=useApp();
  const project=projects.find(p=>p.id===pid);
  const[tplName,setTplName]=useState(project?`${project.name}範本`:"");
  const[confirmArchive,setConfirmArchive]=useState(false);
  if(!project)return null;
  const list=notes.byProject.get(project.id)||[];
  const repairs=allRepairs(projects,customRepairs).filter(r=>r.projectId===project.id&&r.status!=="已完成");
  const s=caseSummary(project,repairs.length,list[list.length-1]);
  const view=tab||"info";
  const done=project.tasks.filter(t=>t.done).length;
  const noDue=project.tasks.filter(t=>!t.due&&!t.done).length;
  const info=<CaseInfoCard key="info" project={project}/>,ms=<MilestoneCard key="ms" project={project}/>;
  const status=(<section key="status" className="card">
    <h2>目前狀態</h2><StatusChips project={project}/>
    <NoteBlock project={project}/>
    <div className="col" style={{gap:2}}><span className="label">下一步</span><span className={s.noNext?"warntext":""}>{s.nextName}</span><span className={s.nextWarn?"meta warntext":"meta"}>{s.nextMeta}</span></div>
    <div className="chips">{s.alerts.length?<Alerts list={s.alerts}/>:<span className="hint">沒有待處理提醒</span>}</div>
    <div className="col" style={{gap:4}}><div className="inline"><span className="label grow">任務完成度</span><span className="meta">{done}/{project.tasks.length}</span></div><div className="progress"><div style={{width:`${percent(project.tasks)}%`}}/></div></div>
  </section>);
  const tpl=(<section key="tpl" className="card">
    <h2>專案範本</h2>
    <div className="inline"><input aria-label="範本名稱" value={tplName} onChange={e=>setTplName(e.target.value)}/><button type="button" className="btn" disabled={!tplName.trim()||!project.tasks.length} onClick={()=>ops.saveTemplate(project,tplName.trim())}>儲存為範本</button></div>
    {templates.map(t=>(<div className="inline" key={t.name}><span className="grow">{t.name}<span className="hint">　{t.tasks.length} 個任務</span></span><button type="button" className="btn small" onClick={()=>ops.applyTemplate(project.id,t)}>套用</button></div>))}
  </section>);
  const archive=(<section key="archive" className="card">
    <h2>封存</h2>
    {project.archived?<button type="button" className="btn" style={{alignSelf:"flex-start"}} onClick={()=>ops.patchProject(project.id,{archived:false,status:"進行中"})}>恢復為進行中</button>
      :confirmArchive?<div className="chips"><span className="meta">封存後狀態改為「完成」</span><button type="button" className="btn warn" onClick={()=>{ops.patchProject(project.id,{archived:true,status:"完成"});nav.go("home");}}>確認封存</button><button type="button" className="btn" onClick={()=>setConfirmArchive(false)}>取消</button></div>
      :<button type="button" className="btn warn" style={{alignSelf:"flex-start"}} onClick={()=>setConfirmArchive(true)}>封存案件</button>}
  </section>);
  const chips=projects.filter(p=>!p.archived||p.id===pid);
  return(<main className="main">
    <div className="chips"><button type="button" className="link" onClick={()=>nav.go("home")}>‹ 返回總覽</button>
      {!mobile&&chips.map(p=><button type="button" key={p.id} className={p.id===pid?"chip on":"chip"} onClick={()=>nav.go("case",p.id,{tab:view})}>{p.name}</button>)}</div>
    <div className="chips" style={{gap:12}}><h1>{project.name}</h1><span className="meta">{project.id}</span><span className="badge">{project.status}</span><span className={s.countWarn?"meta warntext":"meta"}>{s.count}</span></div>
    <div className="tabs">{[["info","案件資訊"],["gantt","甘特圖"]].map(([k,l])=><button type="button" key={k} className={view===k?"on":""} onClick={()=>nav.setTab(k)}>{l}</button>)}
      <button type="button" onClick={()=>nav.go("tasks",pid)}>任務清單 →</button></div>
    {view==="info"&&(mobile?<div className="col">{status}{info}{ms}{tpl}{archive}</div>
      :<div className="casegrid"><div className="col">{info}{ms}</div><div className="col">{status}{tpl}{archive}</div></div>)}
    {view==="gantt"&&<div className="col">
      <Gantt empty="尚無案件起訖日或任務期限" rows={[
        ...(project.start&&project.end?[{key:"case",name:"案件期程",sub:`${shortDate(project.start)} – ${shortDate(project.end)}`,start:project.start,end:project.end,pct:percent(project.tasks)}]:[]),
        ...project.tasks.filter(t=>t.due).sort(sortByDue).map(t=>({key:t.id,name:t.name,sub:t.owners.join("、"),done:t.done,dots:[{due:t.due,done:t.done,title:t.name}],open:()=>nav.go("tasks",pid,{t:t.id})})),
      ]}/>
      {noDue>0&&<span className="hint">另有 {noDue} 項未完成任務尚未設定期限</span>}
    </div>}
  </main>);
}

// ─── 新增案件 ─────────────────────────────────────────────────
function NewCasePage(){
  const{projects,members,ops,nav}=useApp();
  const[form,setForm]=useState({name:"",type:"室內",client:"",clientDetail:"",start:"",end:"",members:[]});
  const[custom,setCustom]=useState(null);
  const[error,setError]=useState("");
  const set=patch=>{setForm(f=>({...f,...patch}));setError("");};
  const auto=nextCaseCode(projects,form.type);
  function create(){
    if(!form.name.trim()||!form.start||!form.end){setError("請填寫專案名稱、開始日期與預計完成");return;}
    const id=`WD_${custom!==null&&custom.trim()?custom.trim():auto}`;
    if(projects.some(p=>p.id===id)){setError("此案件編號已存在，請修改");return;}
    ops.addProject({...form,name:form.name.trim(),id});
    nav.go("home");
  }
  return(<main className="main narrow" style={{maxWidth:640}}>
    <div className="chips"><button type="button" className="link" onClick={()=>nav.go("home")}>‹ 返回總覽</button><h1>新增案件</h1></div>
    <label className="field">專案名稱（必填）<input value={form.name} onChange={e=>set({name:e.target.value})} placeholder="例：山居案"/></label>
    <label className="field">業主／委託方<input value={form.client} onChange={e=>set({client:e.target.value})} placeholder="選填"/></label>
    <label className="field">業主細部資訊<textarea rows={3} value={form.clientDetail} onChange={e=>set({clientDetail:e.target.value})} placeholder="停車格號碼、樓層位置…（選填）"/></label>
    <Chips label="類型" options={["室內","建築"]} isOn={t=>t===form.type} onPick={type=>set({type})}/>
    <div className="row2">
      <label className="field">開始日期（必填）<input type="date" value={form.start} onChange={e=>set({start:e.target.value})}/></label>
      <label className="field">預計完成（必填）<input type="date" value={form.end} onChange={e=>set({end:e.target.value})}/></label>
    </div>
    <MemberChips label="負責人員" members={members} selected={form.members} onChange={v=>set({members:v})}/>
    <div className="col" style={{gap:6}}><span className="label">案件編號</span>
      <div className="inline"><span>WD_</span>{custom===null?<strong className="grow">{auto}</strong>:<input aria-label="自訂案件編號" value={custom} onChange={e=>{setCustom(e.target.value);setError("");}}/>}
        <button type="button" className="btn small" onClick={()=>{setCustom(custom===null?auto:null);setError("");}}>{custom===null?"修改":"改回自動"}</button></div>
      <span className="hint">格式：類型_年度＋件號，例如 I_2603</span>
    </div>
    {error&&<span className="warntext" role="alert">{error}</span>}
    <button type="button" className="btn dark" onClick={create}>建立專案</button>
  </main>);
}

// ─── 修繕 ─────────────────────────────────────────────────────
const CUSTOM="__custom__";
const blankRepair={projectId:"",customProjectName:"",desc:"",note:"",assignedDate:"",status:"待安排",owner:""};
function RepairForm({initial,saveLabel,onSave,onCancel}){
  const{projects,members}=useApp();
  const[form,setForm]=useState(initial);
  const[error,setError]=useState("");
  const set=patch=>{setForm(f=>({...f,...patch}));setError("");};
  const owners=[...members,...(form.owner&&!members.includes(form.owner)?[form.owner]:[])];
  function submit(){
    if(!form.projectId){setError("請選擇關聯案件");return;}
    if(form.projectId===CUSTOM&&!form.customProjectName.trim()){setError("請輸入案件名稱");return;}
    if(!form.desc.trim()){setError("請輸入修繕項目");return;}
    onSave({...form,desc:form.desc.trim(),customProjectName:form.projectId===CUSTOM?form.customProjectName.trim():""});
  }
  const enter=e=>{if(isEnter(e)){e.preventDefault();submit();}};
  return(<div className="card" style={{background:"#f5f5f5"}}>
    <div className="row2">
      <label className="field">關聯案件<select value={form.projectId} onChange={e=>set({projectId:e.target.value})}>
        <option value="">請選擇案件</option>
        {projects.map(p=><option key={p.id} value={p.id}>{p.id} · {p.name}{p.archived?"（封存）":""}</option>)}
        <option value={CUSTOM}>手動輸入</option>
      </select></label>
      {form.projectId===CUSTOM&&<label className="field">案件名稱<input value={form.customProjectName} onChange={e=>set({customProjectName:e.target.value})} onKeyDown={enter} placeholder="輸入案件名稱"/></label>}
      <label className="field">修繕項目<input value={form.desc} onChange={e=>set({desc:e.target.value})} onKeyDown={enter} placeholder="例：浴室防水滲漏"/></label>
      <label className="field">預約日期<input type="date" value={form.assignedDate} onChange={e=>set({assignedDate:e.target.value})}/></label>
      <label className="field">狀態<select value={form.status} onChange={e=>set({status:e.target.value})}>{REPAIR_STATUS.map(s=><option key={s}>{s}</option>)}</select></label>
      <label className="field">備註<input value={form.note} onChange={e=>set({note:e.target.value})} onKeyDown={enter} placeholder="選填"/></label>
    </div>
    <Chips label="負責人" options={owners} isOn={m=>m===form.owner} onPick={m=>set({owner:form.owner===m?"":m})}/>
    {error&&<span className="warntext" role="alert">{error}</span>}
    <div className="chips" style={{justifyContent:"flex-end"}}><button type="button" className="btn" onClick={onCancel}>取消</button><button type="button" className="btn dark" onClick={submit}>{saveLabel}</button></div>
  </div>);
}
function RepairRow({item}){
  const{ops}=useApp();
  const[editing,setEditing]=useState(null); // 開啟編輯當下的內容
  if(editing)return(<RepairForm initial={editing} saveLabel="儲存" onCancel={()=>setEditing(null)} onSave={form=>{
    const changed=changedFields(editing,form);
    if(Object.keys(changed).length)ops.updateRepair(editing.projectId,item.id,changed);
    setEditing(null);
  }}/>);
  const done=item.status==="已完成";
  return(<div className="entry repair">
    <div className="what">
      <span className={done?"done-text":""}>{item.desc}</span>
      <span className="meta" style={{whiteSpace:"normal"}}>{item.caseCode?`${item.caseCode} · `:""}{item.caseName}{item.projectId===CUSTOM?<> <span className="badge">手動輸入</span></>:item.archived?<> <span className="badge">封存</span></>:""}{item.note&&<> · <Linkified text={item.note}/></>}</span>
    </div>
    <span className="meta">{item.owner||"未指派"}</span>
    <span className={isLate(item.assignedDate,done)?"meta warntext":"meta"}>{item.assignedDate?`${fmtDate(item.assignedDate)}${isLate(item.assignedDate,done)?"（逾期）":""}`:"未排日期"}</span>
    <select aria-label="修繕狀態" value={item.status} onChange={e=>ops.updateRepair(item.projectId,item.id,{status:e.target.value},true)}>{REPAIR_STATUS.map(s=><option key={s}>{s}</option>)}</select>
    <span className="chips">
      <button type="button" className="btn small" onClick={()=>setEditing({...blankRepair,projectId:item.projectId,customProjectName:item.customProjectName||"",desc:item.desc,note:item.note||"",assignedDate:item.assignedDate||"",status:item.status,owner:item.owner||""})}>編輯</button>
      <button type="button" className="btn small" onClick={()=>ops.removeRepair(item.projectId,item.id)}>刪除</button>
    </span>
  </div>);
}
function RepairPage(){
  const{projects,customRepairs,ops}=useApp();
  const[adding,setAdding]=useState(false);
  const[showDone,setShowDone]=useState(false);
  const items=allRepairs(projects,customRepairs).map(r=>({...r,assignedDate:sliceDate(r.assignedDate)}));
  const byDate=(a,b)=>(a.assignedDate||"9999").localeCompare(b.assignedDate||"9999");
  const open=items.filter(r=>r.status!=="已完成").sort(byDate),done=items.filter(r=>r.status==="已完成").sort((a,b)=>byDate(b,a));
  return(<main className="main">
    <div className="inline"><h1 className="grow">修繕</h1><button type="button" className="btn dark" onClick={()=>setAdding(!adding)}>＋ 新增修繕</button></div>
    {adding&&<RepairForm initial={blankRepair} saveLabel="確認新增" onCancel={()=>setAdding(false)} onSave={form=>{ops.addRepair(form);setAdding(false);}}/>}
    <section className="col" style={{gap:0}}>
      <h2>進行中 · {open.length}</h2>
      {open.map(r=><RepairRow key={`${r.projectId}:${r.id}`} item={r}/>)}
      {!open.length&&<span className="hint" style={{padding:"20px 0",textAlign:"center"}}>目前沒有進行中的修繕</span>}
    </section>
    {done.length>0&&<section className="donebox">
      <button type="button" className="link" style={{minHeight:40}} aria-expanded={showDone} onClick={()=>setShowDone(!showDone)}>{showDone?"▾":"▸"} 已完成 · {done.length}</button>
      {showDone&&done.map(r=><RepairRow key={`${r.projectId}:${r.id}`} item={r}/>)}
    </section>}
  </main>);
}

// ─── 公司行政任務 ─────────────────────────────────────────────
function AdminRow({task}){
  const{ops,members}=useApp();
  const[form,setForm]=useState(null);
  const initial=useRef(null);
  const set=patch=>setForm(f=>({...f,...patch}));
  if(form){
    const save=()=>{if(!form.name.trim())return;const changed=changedFields(initial.current,form);if(Object.keys(changed).length)ops.patchAdmin(task.id,changed);setForm(null);};
    const enter=e=>{if(isEnter(e)){e.preventDefault();save();}};
    return(<div className="card" style={{background:"#f5f5f5"}}>
      <label className="field">任務名稱<input value={form.name} onChange={e=>set({name:e.target.value})} onKeyDown={enter}/></label>
      <div className="row2">
        <label className="field">期限（選填）<input type="date" value={form.due} onChange={e=>set({due:e.target.value})}/></label>
        <label className="field">備註<input value={form.note} onChange={e=>set({note:e.target.value})} onKeyDown={enter} placeholder="選填"/></label>
      </div>
      <MemberChips label="負責人（可多選）" members={members} selected={form.owners} onChange={owners=>set({owners})}/>
      <div className="chips" style={{justifyContent:"flex-end"}}><button type="button" className="btn" onClick={()=>setForm(null)}>取消</button><button type="button" className="btn dark" disabled={!form.name.trim()} onClick={save}>儲存</button></div>
    </div>);
  }
  return(<div className="entry admin">
    <Check done={task.done} label="切換完成" onClick={()=>ops.toggleAdmin(task.id)}/>
    <div className="what"><span className={task.done?"done-text":""}>{task.name}</span>{task.note&&<span className="meta" style={{whiteSpace:"normal"}}><Linkified text={task.note}/></span>}
      <span className="chips" style={{gap:8}}><span className="meta">{(task.owners||[]).join("、")||"未指派"}</span>{task.due&&<span className={isLate(task.due,task.done)?"meta warntext":"meta"}>{dueText(task.due)}{isLate(task.due,task.done)?"（逾期）":""}</span>}</span></div>
    <button type="button" className="btn small" onClick={()=>{const f={name:task.name,due:task.due||"",note:task.note||"",owners:task.owners||[]};initial.current=f;setForm(f);}}>編輯</button>
    <button type="button" className="btn small" onClick={()=>ops.removeAdmin(task.id)}>刪除</button>
  </div>);
}
function AdminPage(){
  const{adminTasks,members,ops}=useApp();
  const[name,setName]=useStoredDraft("admin:new");
  const[due,setDue]=useState("");
  const[note,setNote]=useState("");
  const[owners,setOwners]=useState([]);
  const[showDone,setShowDone]=useState(false);
  const open=adminTasks.filter(t=>!t.done).sort(sortByDue),done=adminTasks.filter(t=>t.done);
  function add(){
    if(!name.trim())return;
    ops.addAdmin({name:name.trim(),due,note:note.trim(),owners});
    setName("");setDue("");setNote("");setOwners([]);
  }
  const enter=e=>{if(isEnter(e)){e.preventDefault();add();}};
  return(<main className="main">
    <h1>公司行政任務 <span className="hint">不計入專案</span></h1>
    <div className="card" style={{background:"#f5f5f5"}}>
      <input aria-label="任務名稱" enterKeyHint="send" placeholder="新增行政任務，按 Enter 加入" value={name} onChange={e=>setName(e.target.value)} onKeyDown={enter}/>
      <div className="row2">
        <label className="field">期限（選填）<input type="date" value={due} onChange={e=>setDue(e.target.value)}/></label>
        <label className="field">備註<input value={note} onChange={e=>setNote(e.target.value)} onKeyDown={enter} placeholder="選填"/></label>
      </div>
      <div className="chips"><MemberChips label="負責人（可多選）" members={members} selected={owners} onChange={setOwners}/><span className="grow"/><button type="button" className="btn dark" onClick={add}>加入</button></div>
    </div>
    <section className="col" style={{gap:0}}>
      <h2>待辦 · {open.length}</h2>
      {open.map(t=><AdminRow key={t.id} task={t}/>)}
      {!open.length&&<span className="hint" style={{padding:"20px 0",textAlign:"center"}}>目前沒有待辦行政任務</span>}
    </section>
    {done.length>0&&<section className="donebox">
      <button type="button" className="link" style={{minHeight:40}} aria-expanded={showDone} onClick={()=>setShowDone(!showDone)}>{showDone?"▾":"▸"} 已完成 · {done.length}</button>
      {showDone&&done.map(t=><AdminRow key={t.id} task={t}/>)}
    </section>}
  </main>);
}

// ─── 設定 ─────────────────────────────────────────────────────
function MemberCard(){
  const{members,ops}=useApp();
  const[edit,setEdit]=useState(null); // {initial,list}
  const[name,setName]=useState("");
  const list=edit?edit.list:members;
  const change=fn=>setEdit(e=>{const base=e||{initial:members,list:members};return{initial:base.initial,list:fn(base.list)};});
  const add=()=>{const n=name.trim();if(!n)return;if(!list.includes(n))change(l=>l.includes(n)?l:[...l,n]);setName("");};
  const dirty=edit&&!same(edit.initial,edit.list);
  return(<section className="card">
    <h2>人員管理</h2>
    {list.map(m=>(<div className="entry" key={m}><span className="what">{m}</span><button type="button" className="btn small" onClick={()=>change(l=>l.filter(x=>x!==m))}>移除</button></div>))}
    <div className="inline"><input aria-label="新增人員姓名" placeholder="新增人員姓名，按 Enter 加入" value={name} onChange={e=>setName(e.target.value)} onKeyDown={e=>{if(isEnter(e)){e.preventDefault();add();}}}/><button type="button" className="btn" onClick={add}>新增</button></div>
    {dirty&&<div className="chips" style={{justifyContent:"flex-end"}}><span className="warntext grow" style={{fontSize:12}}>名單尚未儲存</span>
      <button type="button" className="btn" onClick={()=>setEdit(null)}>取消</button>
      <button type="button" className="btn dark" onClick={()=>{ops.saveMembers(edit.list,edit.initial);setEdit(null);}}>儲存</button></div>}
  </section>);
}
function TemplateCard(){
  const{templates}=useApp();
  const[open,setOpen]=useState("");
  return(<section className="card">
    <h2>專案範本</h2>
    {templates.map(t=>(<div key={t.name} className="col" style={{gap:4}}>
      <button type="button" className="link" style={{minHeight:36,textAlign:"left"}} aria-expanded={open===t.name} onClick={()=>setOpen(open===t.name?"":t.name)}>{open===t.name?"▾":"▸"} {t.name}（{t.tasks.length} 個任務）</button>
      {open===t.name&&t.tasks.map((x,i)=><span key={i} className="meta" style={{paddingLeft:20,whiteSpace:"normal"}}>{x.category||"設計"}　{x.name}</span>)}
    </div>))}
    {!templates.length&&<span className="hint">尚無範本</span>}
    <span className="hint">儲存與套用範本：在各案件的「案件資訊」頁。</span>
  </section>);
}
const ACCENT_PRESETS=["#333333","#BDC0BA","#C4B9A8","#A8BAC4","#B8C4A8","#C4A8B8","#C4C4A8","#A8A8A8"];
function AccentCard(){
  const{accent,setAccent}=useApp();
  const fromHex=hex=>{const rgb=hexToRgb(hex);return{hex,text:hex,rgb,cmyk:rgbToCmyk(rgb.r,rgb.g,rgb.b)};};
  const[value,setValue]=useState(()=>fromHex(accent));
  const[mode,setMode]=useState("hex");
  const clamp=(v,max)=>Math.max(0,Math.min(max,Number(v)||0));
  const setRgb=rgb=>{const hex=rgbToHex(rgb.r,rgb.g,rgb.b);setValue({hex,text:hex,rgb,cmyk:rgbToCmyk(rgb.r,rgb.g,rgb.b)});};
  const setCmyk=cmyk=>{const hex=cmykToHex(cmyk.c,cmyk.m,cmyk.y,cmyk.k);setValue({hex,text:hex,rgb:hexToRgb(hex),cmyk});};
  const dirty=value.hex.toLowerCase()!==accent.toLowerCase();
  return(<section className="card">
    <h2>調整主色</h2>
    <div className="chips" style={{gap:12}}>{ACCENT_PRESETS.map(c=><button type="button" key={c} className="swatch" aria-label={`色票 ${c}`} aria-pressed={value.hex.toLowerCase()===c.toLowerCase()} style={{background:c}} onClick={()=>setValue(fromHex(c))}/>)}</div>
    <div className="chips"><input type="color" aria-label="直接選色" value={value.hex.toLowerCase()} onChange={e=>setValue(fromHex(e.target.value))}/>
      <Chips options={[{value:"hex",label:"HEX"},{value:"rgb",label:"RGB"},{value:"cmyk",label:"CMYK"}]} isOn={m=>m===mode} onPick={setMode}/></div>
    {mode==="hex"&&<label className="field">HEX<input value={value.text} onChange={e=>{const text=e.target.value;setValue(v=>isHex(text)?fromHex(text):{...v,text});}}/></label>}
    {mode==="rgb"&&<div className="quad">{["r","g","b"].map(k=><label className="field" key={k}>{k.toUpperCase()}<input type="number" min={0} max={255} value={value.rgb[k]} onChange={e=>setRgb({...value.rgb,[k]:clamp(e.target.value,255)})}/></label>)}</div>}
    {mode==="cmyk"&&<div className="quad">{["c","m","y","k"].map(k=><label className="field" key={k}>{k.toUpperCase()}<input type="number" min={0} max={100} value={value.cmyk[k]} onChange={e=>setCmyk({...value.cmyk,[k]:clamp(e.target.value,100)})}/></label>)}</div>}
    <div className="chips"><span className="hint">預覽</span><span className="preview" style={{background:value.hex,color:inkOn(value.hex)}}>主要按鈕</span><span className="grow"/>
      {dirty&&<><button type="button" className="btn" onClick={()=>setValue(fromHex(accent))}>取消</button><button type="button" className="btn dark" onClick={()=>setAccent(value.hex)}>套用</button></>}</div>
    <span className="hint">只套用於這台裝置。</span>
  </section>);
}
function SettingsPage(){
  const{members,me,setMe,isAdmin,openAdminLogin,logoutAdmin,refresh,openPopout,openNote,install,signOut,hasKey,mobile}=useApp();
  const[confirmClear,setConfirmClear]=useState(false);
  const[help,setHelp]=useState(false);
  return(<main className="main">
    <h1>設定</h1>
    <div className="casegrid">
      <div className="col">
        <MemberCard/>
        <TemplateCard/>
      </div>
      <div className="col">
        <section className="card">
          <h2>此裝置</h2>
          <Chips label="我是" options={members} isOn={m=>m===me} onPick={m=>setMe(m===me?"":m)}/>
          <span className="hint">用於案件近況的記錄人，以及「個人任務」「便籤」的預設人員。</span>
          <div className="chips">
            <button type="button" className="btn" onClick={refresh}>重新整理資料</button>
            {!mobile&&<button type="button" className="btn" onClick={openPopout}>開啟小視窗</button>}
            <button type="button" className="btn" onClick={openNote}>開啟便籤</button>
            {install.state!=="installed"&&<button type="button" className="btn dark" onClick={()=>{if(install.state==="ready")install.prompt();else setHelp(!help);}}>安裝成 App</button>}
            {hasKey&&!confirmClear&&<button type="button" className="btn" onClick={()=>setConfirmClear(true)}>清除本機通行碼</button>}
          </div>
          {install.state==="installed"&&<span className="hint">目前以 App 開啟。</span>}
          {help&&install.state==="manual"&&<div className="note-old">
            <span>電腦（Chrome 或 Edge）：點網址列右側的安裝圖示；或開啟瀏覽器右上角選單，選「安裝 whatis 工作進度」（Chrome 位於「投放、儲存及分享」，Edge 位於「應用程式」）。</span>
            <span>iPhone：以 Safari 開啟，點「分享」→「加入主畫面」。</span>
            <span>Android：Chrome 選單 →「安裝應用程式」或「加到主畫面」。</span>
          </div>}
          {confirmClear&&<div className="chips"><span>清除後需重新輸入團隊通行碼</span><button type="button" className="btn warn" onClick={()=>{setConfirmClear(false);signOut();}}>確認清除</button><button type="button" className="btn" onClick={()=>setConfirmClear(false)}>取消</button></div>}
        </section>
        <AccentCard/>
        <section className="card">
          <h2>管理員</h2>
          {isAdmin?<div className="chips"><span className="badge">管理員</span><span className="hint grow">可刪除封存案件</span><button type="button" className="btn" onClick={logoutAdmin}>登出管理員</button></div>
            :<button type="button" className="btn" style={{alignSelf:"flex-start"}} onClick={openAdminLogin}>管理員登入</button>}
        </section>
      </div>
    </div>
  </main>);
}

// ─── 便籤 ─────────────────────────────────────────────────────
function NoteView(){
  const{projects,members,me,ops}=useApp();
  const active=projects.filter(p=>!p.archived);
  const[person,setPerson]=useState(()=>me||"全部");
  const[pid,setPid]=useState(()=>readStore("wd_case"));
  const[text,setText]=useStoredDraft("sticky:new");
  const target=active.find(p=>p.id===pid)||active.find(p=>p.status==="進行中")||active[0];
  const items=active.flatMap(p=>p.tasks.filter(t=>!t.done&&(person==="全部"||(t.owners||[]).includes(person))).map(t=>({...t,pid:p.id,source:p.name}))).sort(sortByDue);
  function add(){
    if(!target)return;
    const parsed=parseQuick(text,members);
    if(!parsed.title)return;
    ops.addTask(target.id,{name:parsed.title,due:parsed.due,owners:[...new Set([...(person==="全部"?[]:[person]),...parsed.owners])],category:"行政"});
    setText("");
  }
  return(<div className="noteview">
    <header><strong>whatis 便籤</strong><span className="hint">未完成 {items.length}</span></header>
    <div className="col" style={{gap:6,padding:"8px 12px",borderBottom:"1px solid #e0e0e0"}}>
      <Chips label="人員" options={["全部",...members]} isOn={m=>m===person} onPick={setPerson}/>
      <select aria-label="記到哪個案件" value={target?.id||""} onChange={e=>setPid(e.target.value)}>{active.map(p=><option key={p.id} value={p.id}>{p.name}</option>)}</select>
      <input aria-label="快速新增任務" enterKeyHint="send" placeholder="輸入任務，按 Enter 加入「行政」" value={text} onChange={e=>setText(e.target.value)} onKeyDown={e=>{if(isEnter(e)){e.preventDefault();add();}}}/>
    </div>
    <div className="notelist">
      {items.map(t=>(<div className="entry" key={`${t.pid}:${t.id}`}>
        <Check done={false} onClick={()=>ops.toggleTask(t.pid,t.id,true)}/>
        <div className="what"><span>{t.name}</span><span className="meta">{t.source}</span></div>
        {t.due&&<span className={isLate(t.due)?"meta warntext":"meta"}>{dueText(t.due)}</span>}
      </div>))}
      {!items.length&&<p className="hint" style={{textAlign:"center"}}>沒有未完成任務</p>}
    </div>
  </div>);
}

// ─── 通行碼與管理員 ───────────────────────────────────────────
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
  return(<div className="overlay" style={{background:"#fff",zIndex:300}}>
    <div role="dialog" aria-label="團隊通行碼" className="dialog" style={{maxWidth:340}}>
      <span className="label">whatis Design</span>
      <h1>請輸入團隊通行碼</h1>
      <span className="hint">{code==="AUTH_REQUIRED"?"每台裝置只需輸入一次。":AUTH_TEXT[code]}</span>
      <input type="password" autoComplete="current-password" aria-label="通行碼" value={value} autoFocus
        onChange={e=>{setValue(e.target.value);setMsg("");}} onKeyDown={e=>{if(isEnter(e))submit();}}/>
      {msg&&<span className="warntext" role="alert">{msg}</span>}
      <button type="button" className="btn dark" onClick={submit} disabled={busy}>{busy?"驗證中…":"確認"}</button>
    </div>
  </div>);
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
  return(<Dialog label="管理員登入" onClose={onClose}>
    <h1>管理員登入</h1>
    <label className="field">請輸入管理員密碼<input type="password" autoComplete="off" value={value} autoFocus
      onChange={e=>{setValue(e.target.value);setMsg("");}} onKeyDown={e=>{if(isEnter(e))submit();}} placeholder="輸入密碼"/></label>
    {msg&&<span className="warntext" role="alert">{msg}</span>}
    <div className="chips" style={{justifyContent:"flex-end"}}><button type="button" className="btn" onClick={onClose}>取消</button><button type="button" className="btn dark" onClick={submit} disabled={busy}>{busy?"驗證中…":"登入"}</button></div>
  </Dialog>);
}

// ─── 資料衝突 ─────────────────────────────────────────────────
function changedFields(before,after){
  return Object.fromEntries(Object.keys(after).filter(k=>!same(before[k],after[k])).map(k=>[k,after[k]]));
}
const SHEET_LABEL={Projects:"案件",Tasks:"任務",Repairs:"修繕",Members:"人員",Templates:"範本",CustomRepairs:"修繕",AdminTasks:"行政任務"};
const COL_LABEL={name:"名稱",type:"類型",status:"狀態",client:"業主",start:"開始日期",end:"預計完成",members:"負責人員",archived:"封存",clientDetail:"業主細部資訊",milestones:"里程碑",template:"範本",projectId:"案件編號",owners:"負責人",owner:"負責人",due:"期限",done:"完成",doneAt:"完成日期",note:"備註",category:"類別",subtasks:"子任務",images:"圖片",desc:"修繕項目",assignedDate:"預約日期",customProjectName:"案件名稱",active:"啟用",tasks:"範本任務"};
function describeCell(col,v){
  if(col==="done"||col==="archived"||col==="active")return v==="TRUE"?"是":"否";
  if(JSON_COLS.includes(col)){
    const j=readJson(v).value;
    if(col==="milestones")return[["design","設計"],["construction","工程"]].map(([k,l])=>`${l}：${(j?.[k]||[]).map(m=>`${m.done?"☑":"☐"}${m.label}`).join(" ")||"—"}`).join("\n");
    if(!Array.isArray(j)||!j.length)return"—";
    if(col==="images")return`${j.length} 張`;
    return j.map(x=>col==="subtasks"
      ?`${x.done?"☑":"☐"} ${[x.name,x.due?shortDate(x.due):"",(x.owners||[]).join("、"),x.note,(x.images||[]).length?`圖片 ${x.images.length}`:""].filter(Boolean).join(" · ")}`
      :x.name).join("\n");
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
  return(<Dialog label="資料衝突" wide onClose={()=>onResolve(false)}>
    <h1>資料衝突{count>1?`（共 ${count} 項）`:""}</h1>
    <span>{text}</span>
    {cols.length>0&&<div className="versions">{[["你的版本",c.mine,""],["對方版本",c.theirs,"theirs"]].map(([label,o,cls])=>(<div key={label} className={cls}>
      <strong>{label}</strong>
      {cols.map(col=>(<div key={col}><span className="label">{COL_LABEL[col]||col}</span><div style={{whiteSpace:"pre-wrap"}}>{describeCell(col,o[col])}</div></div>))}
      {time(o)&&<span className="hint">修改時間：{time(o)}</span>}
    </div>))}</div>}
    <div className="chips" style={{justifyContent:"flex-end"}}>
      {buttons[0]&&<button type="button" className="btn" onClick={()=>onResolve(true)}>{buttons[0]}</button>}
      <button type="button" className="btn dark" onClick={()=>onResolve(false)}>{buttons[1]}</button>
    </div>
    <span className="hint" style={{textAlign:"right"}}>關閉視窗等同選擇「{buttons[1]}」</span>
  </Dialog>);
}

// ─── 照片上傳前標註 ───────────────────────────────────────────
const IMAGE_LIMIT=10*1024*1024;
const PEN_COLORS=[["紅","#b23b2e"],["黑","#111111"],["白","#ffffff"]];
function Annotator({item,remaining,onAdd,onSkip}){
  const canvas=useRef(null);
  const base=useRef(null);
  const strokes=useRef([]);
  const pen=useRef(null);
  const busy=useRef(false);
  const[color,setColor]=useState(PEN_COLORS[0][1]);
  const[state,setState]=useState("loading"); // loading | ready | broken
  const big=item.file.size>IMAGE_LIMIT;
  function paint(){
    const cv=canvas.current,img=base.current;if(!cv||!img)return;
    const g=cv.getContext("2d");
    g.fillStyle="#fff";g.fillRect(0,0,cv.width,cv.height);
    g.drawImage(img,0,0,cv.width,cv.height);
    g.lineCap="round";g.lineJoin="round";g.lineWidth=Math.max(3,cv.width/160);
    strokes.current.forEach(s=>{g.strokeStyle=s.color;g.beginPath();g.moveTo(...s.points[0]);s.points.forEach(p=>g.lineTo(...p));g.stroke();});
  }
  useEffect(()=>{
    const url=URL.createObjectURL(item.file),img=new Image();
    let alive=true;
    img.onload=()=>{
      if(!alive)return;
      const cv=canvas.current,k=Math.min(1,1600/Math.max(img.width,img.height));
      cv.width=Math.max(1,Math.round(img.width*k));cv.height=Math.max(1,Math.round(img.height*k));
      base.current=img;setState("ready");paint();
    };
    img.onerror=()=>{if(alive)setState("broken");};
    img.src=url;
    return()=>{alive=false;URL.revokeObjectURL(url);};
  },[]);
  const point=e=>{const cv=canvas.current,r=cv.getBoundingClientRect();return[(e.clientX-r.left)*cv.width/r.width,(e.clientY-r.top)*cv.height/r.height];};
  function finish(marked){
    if(busy.current)return;
    const useCanvas=state==="ready"&&((marked&&strokes.current.length>0)||big);
    if(!useCanvas){busy.current=true;onAdd(item.file);return;}
    if(!marked){strokes.current=[];paint();}
    busy.current=true;
    canvas.current.toBlob(blob=>{
      if(!blob){busy.current=false;return;}
      const name=`${(item.file.name||"photo").replace(/\.[^.]+$/,"")}.jpg`;
      onAdd(new File([blob],name,{type:"image/jpeg"}));
    },"image/jpeg",0.9);
  }
  const blocked=state==="broken"&&big;
  return(<Dialog label="照片標註" wide>
    <div className="chips"><h1>上傳前標註</h1><span className="hint">直接在照片上畫線{remaining>0?`　還有 ${remaining} 張`:""}</span></div>
    {state==="loading"&&<span className="hint">讀取照片中…</span>}
    {state==="broken"&&<span className={big?"warntext":"hint"}>{big?"此照片超過 10MB 且無法在此縮小，請改用較小的檔案。":"此格式無法預覽，可直接加入原檔。"}</span>}
    <canvas ref={canvas} className="canvas" aria-label="照片標註畫布" style={{display:state==="ready"?"block":"none"}}
      onPointerDown={e=>{e.preventDefault();try{e.currentTarget.setPointerCapture(e.pointerId);}catch(x){}pen.current={color,points:[point(e)]};strokes.current.push(pen.current);paint();}}
      onPointerMove={e=>{if(!pen.current)return;pen.current.points.push(point(e));paint();}}
      onPointerUp={()=>{pen.current=null;}} onPointerCancel={()=>{pen.current=null;}}/>
    {big&&state==="ready"&&<span className="hint">原始照片超過 10MB，將縮小後上傳。</span>}
    {state==="ready"&&<div className="chips">
      <Chips label="顏色" options={PEN_COLORS.map(([label,value])=>({label,value}))} isOn={v=>v===color} onPick={setColor}/>
      <button type="button" className="btn" onClick={()=>{strokes.current.pop();paint();}}>上一步</button>
      <button type="button" className="btn" onClick={()=>{strokes.current=[];paint();}}>清除</button>
    </div>}
    <div className="chips" style={{justifyContent:"flex-end"}}>
      <button type="button" className="btn" onClick={onSkip}>取消這張</button>
      <button type="button" className="btn" disabled={state==="loading"||blocked} onClick={()=>finish(false)}>不標註加入</button>
      {state==="ready"&&<button type="button" className="btn dark" onClick={()=>finish(true)}>完成並加入</button>}
    </div>
  </Dialog>);
}

// ─── 提示與狀態 ───────────────────────────────────────────────
function Toast(){
  const{toast,dismissToast}=useApp();
  if(!toast)return null;
  return(<div className="toast" role="status" key={toast.id}>
    <span>{toast.text}</span>
    {toast.undo&&<button type="button" onClick={()=>{dismissToast();toast.undo();}}>復原</button>}
    {toast.action&&<button type="button" onClick={()=>{dismissToast();toast.action.run();}}>{toast.action.label}</button>}
    <button type="button" aria-label="關閉提示" style={{textDecoration:"none"}} onClick={dismissToast}>×</button>
  </div>);
}
const cacheTime=at=>{const d=new Date(at);return Number.isNaN(d.getTime())?"上次":`${d.getMonth()+1}/${d.getDate()} ${String(d.getHours()).padStart(2,"0")}:${String(d.getMinutes()).padStart(2,"0")} `;};
function SaveStatus({saving,error,syncing,stale,onRetry}){
  if(!saving&&!error&&!syncing&&!stale)return null;
  const failed=(error&&!saving)||(stale&&stale.failed);
  const text=error&&!saving?`尚未同步：${error}`
    :stale?(stale.failed?`尚未連線，顯示 ${cacheTime(stale.at)}的資料；修改需連線後才會寫入`:`更新中…顯示 ${cacheTime(stale.at)}的資料`)
    :saving?"儲存中…":"同步中";
  return(<div className={failed?"fixedpill fail":"fixedpill"} role="status">
    <span>{text}</span>
    {failed&&<button type="button" onClick={onRetry}>重試</button>}
  </div>);
}
// 網站更新後提示重新整理，避免舊分頁繼續使用舊版程式
function UpdateNotice(){
  const[stale,setStale]=useState(false);
  useEffect(()=>{
    const bundle=s=>(s.match(/\/assets\/index-[\w-]+\.js/)||[])[0];
    const current=bundle(Array.from(document.scripts,el=>el.getAttribute("src")||"").join(" "));
    if(!current)return; // 開發模式不檢查
    let alive=true;
    async function check(){
      if(document.hidden)return;
      try{
        const r=await fetch(`/?v=${Date.now()}`,{cache:"no-store"});
        if(!r.ok)return;
        const latest=bundle(await r.text());
        if(alive&&latest&&latest!==current)setStale(true);
      }catch(e){console.warn(e);}
    }
    const timer=setInterval(check,5*60*1000);
    document.addEventListener("visibilitychange",check);
    check();
    return()=>{alive=false;clearInterval(timer);document.removeEventListener("visibilitychange",check);};
  },[]);
  if(!stale)return null;
  return(<div className="update" role="status"><span>系統有新版本</span><button type="button" className="btn dark" onClick={()=>window.location.reload()}>重新整理</button></div>);
}
function LoadScreen({error,onRetry}){
  if(error===null)return(<div className="center"><span>載入中…</span><span className="hint">正在從 Google Sheets 讀取資料</span></div>);
  return(<div className="center"><span>資料讀取失敗：{error}</span><span className="hint">為避免覆蓋既有資料，讀取成功前暫停編輯。</span><button type="button" className="btn dark" onClick={onRetry}>重新讀取</button></div>);
}

// ─── 網址路由（手機返回鍵可關閉面板）─────────────────────────
const safeDecode=s=>{try{return decodeURIComponent(s);}catch(e){return s;}};
function parseHash(){
  const raw=window.location.hash.replace(/^#\/?/,""),cut=raw.indexOf("?");
  const path=cut<0?raw:raw.slice(0,cut),query=cut<0?"":raw.slice(cut+1);
  const[view,...rest]=path.split("/");
  return{view:view||"home",id:rest.length?safeDecode(rest.join("/")):"",q:Object.fromEntries(new URLSearchParams(query))};
}
function buildHash(view,id,q){
  const s=new URLSearchParams(Object.entries(q||{}).filter(([,v])=>v!==""&&v!=null)).toString();
  return`#/${view}${id?`/${encodeURIComponent(id)}`:""}${s?`?${s}`:""}`;
}
function useRoute(mobile){
  const[route,setRoute]=useState(parseHash);
  useEffect(()=>{
    const h=()=>setRoute(parseHash());
    window.addEventListener("popstate",h);window.addEventListener("hashchange",h);
    return()=>{window.removeEventListener("popstate",h);window.removeEventListener("hashchange",h);};
  },[]);
  const write=(method,hash,state)=>{window.history[method](state,"",hash);setRoute(parseHash());};
  const push=(hash,state=null)=>write("pushState",hash,state);
  const replace=hash=>write("replaceState",hash,window.history.state);
  // 修改目前畫面的參數
  const patch=(q,asPanel)=>{
    const cur=parseHash(),next=buildHash(cur.view,cur.id,{...cur.q,...q});
    if(asPanel)push(next,{panel:true});else replace(next);
  };
  const closePanel=keys=>{
    if(window.history.state?.panel)window.history.back();
    else patch(Object.fromEntries(keys.map(k=>[k,""])));
  };
  const nav={
    go(view,id="",q){push(buildHash(view,id,q));window.scrollTo(0,0);},
    setTab:tab=>patch({tab}),
    setPanel:panel=>patch({panel}),
    openPeek:pid=>patch({peek:pid},mobile&&!parseHash().q.peek),
    closePeek:()=>closePanel(["peek"]),
    setTask(pid,taskId){
      if(!taskId){closePanel(["t"]);return;}
      const cur=parseHash(),next=buildHash("tasks",pid,{t:taskId});
      if(mobile&&!cur.q.t&&!cur.q.q)push(next,{panel:true});else replace(next);
    },
    closeTask:()=>closePanel(["t"]),
    openCapture:()=>patch({q:"1"},true),
    closeCapture:()=>closePanel(["q"]),
  };
  return[route,nav];
}

// ─── 安裝成 App ───────────────────────────────────────────────
let installEvent=null;
const installListeners=new Set();
window.addEventListener("beforeinstallprompt",e=>{e.preventDefault();installEvent=e;installListeners.forEach(f=>f(e));});
function useInstall(){
  const standalone=()=>window.matchMedia("(display-mode: standalone)").matches||window.navigator.standalone===true;
  const[event,setEvent]=useState(installEvent);
  const[installed,setInstalled]=useState(standalone);
  useEffect(()=>{
    const done=()=>{installEvent=null;setEvent(null);setInstalled(true);};
    installListeners.add(setEvent);setEvent(installEvent);
    window.addEventListener("appinstalled",done);
    return()=>{installListeners.delete(setEvent);window.removeEventListener("appinstalled",done);};
  },[]);
  return{
    state:installed?"installed":event?"ready":"manual",
    async prompt(){
      if(!event)return;
      try{event.prompt();await event.userChoice;}catch(e){console.warn(e);}
      installEvent=null;setEvent(null);
    },
  };
}

// ─── 案件近況：送出佇列（存在本機，網路中斷時保留並重送）──────
const NOTE_QUEUE="wd_pending_notes";
let noteMemory=[];
const readQueue=()=>{try{const v=JSON.parse(localStorage.getItem(NOTE_QUEUE)||"[]");return Array.isArray(v)?v:[];}catch(e){return noteMemory;}};
const writeQueue=list=>{noteMemory=list;writeStore(NOTE_QUEUE,list.length?JSON.stringify(list):"");};
const opKey=op=>`${op.type}:${op.type==="void"?op.id:op.note.id}`;
// ─── 裝置快取：只存伺服器已確認的內容，開啟時先顯示，再向伺服器更新 ──
const DATA_CACHE="wd_data_cache",NOTES_CACHE="wd_notes_cache";
function readCache(){
  try{
    const c=JSON.parse(localStorage.getItem(DATA_CACHE)||"null");
    if(!c||c.v!==APP_VERSION||!c.tables)return null;
    const tables={};
    for(const s of ALL_SHEETS){
      if(c.tables[s])tables[s]=checkSheet(s,c.tables[s]);
      else if(!OPTIONAL_SHEETS.includes(s))return null;
    }
    buildState(tables); // 內容無法轉換時改走一般讀取
    return{at:c.at,tables};
  }catch(e){console.warn(e);return null;}
}
const writeCache=(tables,at)=>writeStore(DATA_CACHE,JSON.stringify({v:APP_VERSION,at,tables}));
const clearCache=()=>{writeStore(DATA_CACHE,"");writeStore(NOTES_CACHE,"");};
function readNotesCache(){
  try{const v=JSON.parse(localStorage.getItem(NOTES_CACHE)||"null");return Array.isArray(v)?v.filter(isItem):null;}catch(e){console.warn(e);return null;}
}

function useNotes(say){
  const[cached]=useState(readNotesCache);
  const[server,setServer]=useState(cached||[]);
  const[queue,setQueue]=useState(readQueue);
  const[status,setStatus]=useState(cached?"ready":"loading");
  const ref=useRef({sending:"",version:0,timer:null});
  useEffect(()=>{if(status==="ready")writeStore(NOTES_CACHE,JSON.stringify(server));else if(status==="off")writeStore(NOTES_CACHE,"");},[server,status]);
  const enqueue=op=>{const next=[...readQueue(),op];writeQueue(next);setQueue(next);};
  const dequeue=op=>{const next=readQueue().filter(x=>opKey(x)!==opKey(op));writeQueue(next);setQueue(next);};
  async function load(){
    const r=ref.current,version=r.version;
    try{
      if(!await notesSupported()){setStatus("off");return;}
      const list=await readNotes();
      if(version!==r.version)return; // 讀取期間有新寫入，保留目前內容
      setServer(list);setStatus("ready");
    }catch(e){console.warn(e);setStatus(s=>s==="ready"?s:"error");}
  }
  async function flush(){
    const r=ref.current;
    if(r.sending)return;
    clearTimeout(r.timer);
    while(readQueue().length){
      const op=readQueue()[0]; // 每筆獨立保存，畫面更新函式稍後執行時仍指向同一筆
      r.sending=opKey(op);
      try{
        if(!await notesSupported())break;
        await sendNote(op);
        r.version++;
        if(op.type==="void")setServer(l=>l.filter(n=>n.id!==op.id));
        else setServer(l=>l.some(n=>n.id===op.note.id)?l:[...l,op.note]);
        dequeue(op);
      }catch(e){
        console.warn(e);
        if(e.fatal){dequeue(op);say("一則近況的內容格式不符，未能儲存",{sticky:true,action:{label:"複製內容",run:()=>copyText(op.note?.text||"")}});continue;}
        r.timer=setTimeout(flush,20000);
        break;
      }finally{r.sending="";}
    }
  }
  function undo(id){
    const pending=readQueue().find(op=>op.type==="append"&&op.note.id===id);
    if(pending&&ref.current.sending!==opKey(pending)){dequeue(pending);return;}
    enqueue({type:"void",id});flush();
  }
  function add(projectId,text,by){
    const note={id:`n${Date.now().toString(36)}_${Math.random().toString(36).slice(2,8)}`,projectId,text:text.slice(0,NOTE_MAX),by,createdAt:nowIso()};
    enqueue({type:"append",note});
    say("已新增近況",{undo:()=>undo(note.id)});
    flush();
  }
  const refresh=()=>flush().then(load);
  const voided=new Set(queue.filter(op=>op.type==="void").map(op=>op.id));
  const sent=new Set(server.map(n=>n.id));
  const all=[...server,...queue.filter(op=>op.type==="append"&&!sent.has(op.note.id)).map(op=>({...op.note,pending:true}))].filter(n=>!voided.has(n.id));
  const byProject=new Map();
  all.sort((a,b)=>String(a.createdAt).localeCompare(String(b.createdAt))).forEach(n=>{if(!byProject.has(n.projectId))byProject.set(n.projectId,[]);byProject.get(n.projectId).push(n);});
  useEffect(()=>()=>clearTimeout(ref.current.timer),[]);
  return{status,byProject,pending:queue.length,add,refresh,reload:()=>{setStatus("loading");refresh();}};
}

// ─── 清單工具 ─────────────────────────────────────────────────
const sameId=(a,b)=>String(a)===String(b);
function insertAfter(list,item,after){
  const i=list.findIndex(x=>sameId(x.id,after)),next=[...list];
  next.splice(i<0?next.length:i+1,0,item);
  return next;
}
function insertAt(list,item,index){
  if(list.some(x=>sameId(x.id,item.id)))return list;
  const next=[...list];next.splice(Math.min(index,next.length),0,item);return next;
}
const newTask=fields=>({id:newId(),name:"",owners:[],due:"",done:false,note:"",category:"設計",subtasks:[],updatedAt:nowIso(),doneAt:"",images:[],...fields});

// ─── 主元件 ───────────────────────────────────────────────────
const EMPTY_DATA={projects:[],members:[],templates:[],customRepairs:[],adminTasks:[]};
const NAV=[["home","總覽"],["tasks","任務清單"],["repair","修繕"],["admin","行政"],["settings","設定"]];
function AppRoot(){
  const mobile=useMobile();
  const[route,nav]=useRoute(mobile);
  const[data,setData]=useState(EMPTY_DATA);
  const{projects,members,templates,customRepairs,adminTasks}=data;
  const[loading,setLoading]=useState(true);
  const[loadError,setLoadError]=useState("");
  const[saving,setSaving]=useState(false);
  const[saveError,setSaveError]=useState("");
  const[syncing,setSyncing]=useState(false); // 背景同步中
  const[conflicts,setConflicts]=useState([]); // 待使用者處理的資料衝突
  const[isAdmin,setIsAdmin]=useState(false);
  const[showAdminLogin,setShowAdminLogin]=useState(false);
  const[authCodeNeeded,setAuthCodeNeeded]=useState(""); // 非空字串時顯示通行碼畫面
  const[toast,setToast]=useState(null);
  const[queue,setQueue]=useState([]);       // 待標註的照片
  const[uploading,setUploading]=useState({});
  const[accent,setAccentState]=useState(loadAccent);
  const[me,setMeState]=useState(()=>readStore(ME_STORE));
  const[pip,setPip]=useState(null);         // 便籤浮動視窗
  const saveTimer=useRef(null);
  const toastTimer=useRef(null);
  const dataRef=useRef(EMPTY_DATA);   // 目前畫面資料（永遠最新）
  const baseRef=useRef(null);         // 最後一次確認的工作表內容
  const savingRef=useRef(false);
  const syncingRef=useRef(false);
  const editVersion=useRef(0);
  const lastSync=useRef(0);
  const busyRef=useRef(0);            // 尚未完成的照片（待標註＋上傳中）
  const live=useRef(null);            // 供只綁定一次的事件使用最新函式
  const install=useInstall();
  const[stale,setStale]=useState(null);     // 目前顯示裝置快取時：{at, failed}
  const staleRef=useRef(false);
  const refreshingRef=useRef(false);
  const retryTimer=useRef(null);

  function dismissToast(){clearTimeout(toastTimer.current);setToast(null);}
  function say(text,extra={}){
    clearTimeout(toastTimer.current);
    const id=newId();
    setToast({id,text,...extra});
    if(!extra.sticky)toastTimer.current=setTimeout(()=>setToast(t=>t&&t.id===id?null:t),6000);
  }
  const notes=useNotes(say);

  // ── 同步 ──────────────────────────────────────────────────
  function replaceData(next){dataRef.current=next;setData(next);}
  // 使用者的修改：更新畫面並排程儲存
  function userSet(key,value){
    const prev=dataRef.current;
    replaceData({...prev,[key]:typeof value==="function"?value(prev[key]):value});
    editVersion.current++;
    scheduleSave();
  }
  async function loadAll(){
    const cached=baseRef.current?null:readCache();
    if(cached){
      baseRef.current=cached.tables;replaceData(buildState(cached.tables));
      staleRef.current=true;setStale({at:cached.at,failed:false});
      setLoadError("");setLoading(false);
      notes.refresh();
      return refreshCached();
    }
    setLoading(true);setLoadError("");
    try{
      const fresh=await readSheets(ALL_SHEETS,false);
      baseRef.current=fresh;replaceData(buildState(fresh));lastSync.current=Date.now();
      writeCache(fresh,lastSync.current);
      notes.refresh();
    }catch(e){console.error(e);setLoadError(e.message||"讀取失敗");}
    finally{setLoading(false);}
  }
  const withCaseSheets=dirty=>ALL_SHEETS.filter(s=>dirty.includes(s)||(CASE_SHEETS.includes(s)&&dirty.some(d=>CASE_SHEETS.includes(d))));
  // 以快取開啟後向伺服器更新。更新完成前不寫入；期間的修改保留，套用到最新資料後再儲存
  async function refreshCached(){
    if(!staleRef.current||refreshingRef.current)return;
    refreshingRef.current=true;clearTimeout(retryTimer.current);
    setStale(s=>s&&{...s,failed:false});
    try{
      const fresh=await readSheets(ALL_SHEETS,false);
      if(!staleRef.current)return;
      const oldBase=baseRef.current,nextBase={...oldBase,...fresh};
      const orig=serializeState(buildState(oldBase)),mine=serializeState(dataRef.current);
      const dirty=dirtySheets(orig,mine);
      let next=buildState(nextBase),found=[];
      if(dirty.length){
        const shrunk=Object.keys(fresh).find(s=>isShrunk(s,oldBase[s],fresh[s]));
        if(shrunk){setSaveError(`${shrunk} 資料筆數異常減少，已停止寫入，請重新整理頁面確認`);return;}
        const theirs=serializeState(next);
        const plan=planMerge(withCaseSheets(dirty),orig,mine,theirs,theirs);
        next=buildState({...theirs,...plan.rows});found=plan.conflicts;
      }
      baseRef.current=nextBase;staleRef.current=false;
      replaceData(next);setStale(null);setSaveError("");
      lastSync.current=Date.now();writeCache(nextBase,lastSync.current);
      addConflicts(found);
      if(pendingSheets().length)scheduleSave();
    }catch(e){
      console.warn(e);
      if(!(e instanceof AuthError)){setStale(s=>s&&{...s,failed:true});retryTimer.current=setTimeout(()=>live.current.refreshCached(),15000);}
    }finally{refreshingRef.current=false;}
  }
  // 通行碼被拒：清除快取；尚無修改時一併移除畫面上的快取資料
  function onAuthRejected(code){
    clearCache();
    if(staleRef.current&&!pendingSheets().length){
      staleRef.current=false;setStale(null);clearTimeout(retryTimer.current);
      baseRef.current=null;replaceData(EMPTY_DATA);
    }
    setAuthCodeNeeded(code);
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
    if(staleRef.current){refreshCached();return;}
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
      baseRef.current=nextBase;writeCache(nextBase,Date.now());
      replaceData(buildState({...current,...rebased.rows}));
      const settled=c=>c.type.startsWith("case")?CASE_SHEETS.every(s=>done[s]):!!done[c.sheet];
      addConflicts([...found.filter(settled),...rebased.conflicts]);
    }
    savingRef.current=false;setSaving(false);
    if(failure){setSaveError(failure.message||"儲存失敗");scheduleSave(20000);}
    else{setSaveError("");lastSync.current=Date.now();if(pendingSheets().length)scheduleSave();}
  }

  async function syncRemote(){
    if(!baseRef.current)return;
    notes.refresh();
    if(staleRef.current){refreshCached();return;}
    if(savingRef.current||syncingRef.current)return;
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
      setSaveError("");lastSync.current=Date.now();writeCache(baseRef.current,lastSync.current);
    }catch(e){console.warn(e);}
    finally{syncingRef.current=false;setSyncing(false);}
  }
  function resolveConflict(keepMine){
    const c=conflicts[0];
    setConflicts(q=>q.slice(1));
    if(!c||!keepMine)return;
    replaceData(buildState(applyMine(serializeState(dataRef.current),c,nowIso())));
    editVersion.current++;
    scheduleSave();
  }
  live.current={syncRemote,runSave,pendingSheets,say,notesPending:notes.pending,refreshCached,onAuthRejected};

  useEffect(()=>{authListener=code=>live.current.onAuthRejected(code);loadAll();return()=>{authListener=null;clearTimeout(retryTimer.current);};},[]);
  // 每 2 分鐘、切回畫面、恢復網路時同步；尚有未寫入變更時離開頁面會提醒
  useEffect(()=>{
    const sync=()=>live.current.syncRemote();
    const timer=setInterval(sync,120000);
    const onVisible=()=>{
      if(document.visibilityState==="visible"){if(Date.now()-lastSync.current>30000)sync();return;}
      flushEdits();
      if(live.current.pendingSheets().length)live.current.runSave();
    };
    const onLeave=e=>{
      flushEdits();
      if(savingRef.current||busyRef.current||live.current.notesPending||live.current.pendingSheets().length){e.preventDefault();e.returnValue="";}
    };
    document.addEventListener("visibilitychange",onVisible);
    window.addEventListener("online",sync);
    window.addEventListener("beforeunload",onLeave);
    onDroppedEdit=text=>live.current.say("有一段修改未寫入（其他人同時修改了此欄）",{sticky:true,action:{label:"複製我的內容",run:()=>copyText(text)}});
    return()=>{clearInterval(timer);clearTimeout(saveTimer.current);saveTimer.current=null;onDroppedEdit=null;document.removeEventListener("visibilitychange",onVisible);window.removeEventListener("online",sync);window.removeEventListener("beforeunload",onLeave);};
  },[]);
  useEffect(()=>{
    if(import.meta.env.PROD&&"serviceWorker"in navigator)navigator.serviceWorker.register("/sw.js").catch(e=>console.warn(e));
  },[]);
  useEffect(()=>{paintAccent(document,accent);if(pip)paintAccent(pip.document,accent);},[accent,pip]);
  // 目前檢視的案件若已不存在，返回總覽
  useEffect(()=>{if(!loading&&!loadError&&!stale&&route.view==="case"&&!projects.some(p=>p.id===route.id))nav.go("home");},[loading,loadError,stale,projects,route.view,route.id]);

  // ── 資料操作 ──────────────────────────────────────────────
  const getProject=pid=>dataRef.current.projects.find(p=>p.id===pid);
  const getTask=(pid,tid)=>getProject(pid)?.tasks.find(t=>sameId(t.id,tid));
  const editProject=(pid,fn)=>userSet("projects",list=>list.map(p=>p.id===pid?fn(p):p));
  const editTasks=(pid,fn)=>editProject(pid,p=>({...p,tasks:fn(p.tasks)}));
  const editTask=(pid,tid,fn)=>editTasks(pid,list=>list.map(t=>sameId(t.id,tid)?{...fn(t),updatedAt:nowIso()}:t));
  const editSubs=(pid,tid,fn)=>editTask(pid,tid,t=>({...t,subtasks:fn(t.subtasks||[])}));
  const doneFields=done=>({done,doneAt:done?today():""});
  const repairList=pid=>pid===CUSTOM?dataRef.current.customRepairs:getProject(pid)?.repairs||[];
  const editRepairs=(pid,fn)=>pid===CUSTOM?userSet("customRepairs",fn):editProject(pid,p=>({...p,repairs:fn(p.repairs||[])}));
  const repairShape=(pid,item)=>{const{projectId,customProjectName,...rest}=item;return pid===CUSTOM?{...rest,customProjectName:customProjectName||""}:rest;};

  const ops={
    say,
    addTask(pid,{name,due,owners,category},after){
      const task=newTask({name,due:due||"",owners:owners||[],category:category||"設計"});
      editTasks(pid,list=>insertAfter(list,task,after));
      return task.id;
    },
    patchTask:(pid,tid,patch)=>editTask(pid,tid,t=>({...t,...patch})),
    toggleTask(pid,tid){
      const t=getTask(pid,tid);if(!t)return;
      editTask(pid,tid,x=>({...x,...doneFields(!t.done)}));
      if(!t.done)say(`已完成「${t.name}」`,{undo:()=>editTask(pid,tid,x=>({...x,done:false,doneAt:t.doneAt||""}))});
    },
    removeTask(pid,tid){
      const list=getProject(pid)?.tasks||[],index=list.findIndex(t=>sameId(t.id,tid));
      if(index<0)return;
      const item=list[index];
      editTasks(pid,l=>l.filter(t=>!sameId(t.id,tid)));
      say(`已刪除「${item.name}」`,{undo:()=>editTasks(pid,l=>insertAt(l,item,index))});
    },
    moveTask(pid,tid,targetId,cat,after){
      editTasks(pid,list=>{
        const task=list.find(t=>sameId(t.id,tid));
        if(!task||(targetId&&sameId(targetId,tid)))return list;
        const target=targetId?list.find(t=>sameId(t.id,targetId)):null;
        const category=target?target.category||"設計":cat||task.category||"設計";
        const rest=list.filter(t=>t!==task);
        const group=rest.filter(t=>(t.category||"設計")===category&&!t.done);
        const at=target?rest.indexOf(target)+(after?1:0):!group.length?rest.length:after?rest.indexOf(group[group.length-1])+1:rest.indexOf(group[0]);
        rest.splice(at,0,category===(task.category||"設計")?task:{...task,category,updatedAt:nowIso()});
        return rest;
      });
    },
    // 任務變成另一個任務的子任務（保留期限、負責人、備註與照片）
    indentTask(pid,tid,prevId){
      editTasks(pid,list=>{
        const task=list.find(t=>sameId(t.id,tid)),prev=list.find(t=>sameId(t.id,prevId));
        if(!task||!prev||(task.subtasks||[]).length)return list;
        const sub={id:task.id,name:task.name,done:!!task.done,doneAt:task.doneAt||"",due:task.due||"",owners:task.owners||[],note:task.note||"",images:task.images||[]};
        return list.filter(t=>t!==task).map(t=>t===prev?{...t,subtasks:[...(t.subtasks||[]),sub],updatedAt:nowIso()}:t);
      });
    },
    outdentSub(pid,tid,sid){
      editTasks(pid,list=>{
        const parent=list.find(t=>sameId(t.id,tid)),sub=(parent?.subtasks||[]).find(s=>sameId(s.id,sid));
        if(!sub)return list;
        const task=newTask({id:list.some(t=>sameId(t.id,sub.id))?newId():sub.id,name:sub.name,owners:sub.owners||[],due:sub.due||"",done:!!sub.done,doneAt:sub.doneAt||"",note:sub.note||"",category:parent.category||"設計",images:sub.images||[]});
        return insertAfter(list.map(t=>t===parent?{...t,subtasks:t.subtasks.filter(s=>s!==sub),updatedAt:nowIso()}:t),task,parent.id);
      });
    },
    addSub(pid,tid,{name,due,owners},after){
      const sub={id:newId(),name,done:false,doneAt:"",due:due||"",owners:owners||[],note:"",images:[]};
      editSubs(pid,tid,l=>insertAfter(l,sub,after));
      return sub.id;
    },
    patchSub:(pid,tid,sid,patch)=>editSubs(pid,tid,l=>l.map(s=>sameId(s.id,sid)?{...s,...patch}:s)),
    toggleSub:(pid,tid,sid)=>editSubs(pid,tid,l=>l.map(s=>sameId(s.id,sid)?{...s,...doneFields(!s.done)}:s)),
    removeSub(pid,tid,sid){
      const list=getTask(pid,tid)?.subtasks||[],index=list.findIndex(s=>sameId(s.id,sid));
      if(index<0)return;
      const item=list[index];
      editSubs(pid,tid,l=>l.filter(s=>!sameId(s.id,sid)));
      say(`已刪除子任務「${item.name}」`,{undo:()=>editSubs(pid,tid,l=>insertAt(l,item,index))});
    },
    moveSub(pid,tid,sid,targetId,after){
      editSubs(pid,tid,list=>{
        const sub=list.find(s=>sameId(s.id,sid));
        if(!sub||sameId(targetId,sid))return list;
        const rest=list.filter(s=>s!==sub),i=rest.findIndex(s=>sameId(s.id,targetId));
        if(i<0)return list;
        rest.splice(i+(after?1:0),0,sub);
        return rest;
      });
    },
    removeImage({pid,tid,sid},img,index){
      const keep=l=>(l||[]).filter((x,i)=>img.fileId?x.fileId!==img.fileId:i!==index);
      if(sid)editSubs(pid,tid,l=>l.map(s=>sameId(s.id,sid)?{...s,images:keep(s.images)}:s));
      else editTask(pid,tid,t=>({...t,images:keep(t.images)}));
      if(img.fileId)deleteImage(img.fileId);
    },

    patchProject:(pid,patch)=>editProject(pid,p=>({...p,...patch})),
    updateMilestones:(pid,from,to)=>editProject(pid,p=>({...p,milestones:merge3(from,to,p.milestones,"mine").value})),
    addProject(form){
      userSet("projects",list=>[...list,{...form,status:"規劃中",tasks:[],repairs:[],archived:false,milestones:{design:defaultDesignMS(),construction:defaultConstructionMS()},template:""}]);
      say(`已建立「${form.name}」`);
    },
    deleteProject(pid){if(isAdmin)userSet("projects",list=>list.filter(p=>p.id!==pid));},
    saveTemplate(project,name){
      const tasks=project.tasks.map(t=>({name:t.name,category:t.category,note:t.note}));
      userSet("templates",list=>[...list.filter(t=>t.name!==name),{name,tasks}]);
      say(`已儲存範本「${name}」`);
    },
    applyTemplate(pid,template){
      const added=template.tasks.map(t=>newTask({name:t.name,owners:t.owners||[],note:t.note||"",category:t.category||"設計"}));
      const ids=new Set(added.map(t=>t.id));
      editTasks(pid,list=>[...list,...added]);
      say(`已套用範本，新增 ${added.length} 個任務`,{undo:()=>editTasks(pid,list=>list.filter(t=>!ids.has(t.id)))});
    },
    saveMembers(list,initial){
      userSet("members",cur=>[...cur.filter(m=>!(initial.includes(m)&&!list.includes(m))),...list.filter(m=>!initial.includes(m)&&!cur.includes(m))]);
    },

    addRepair(form){
      const pid=form.projectId;
      editRepairs(pid,l=>[...l,repairShape(pid,{...form,id:newId()})]);
    },
    updateRepair(pid,rid,changes,notify){
      const item=repairList(pid).find(r=>sameId(r.id,rid));
      if(!item){say("這筆修繕已被移除，修改未寫入");return;}
      const to=changes.projectId||pid;
      const merged=repairShape(to,{...item,...changes});
      if(to===pid)editRepairs(pid,l=>l.map(r=>sameId(r.id,rid)?merged:r));
      else{ // 改掛到其他案件：沿用同一筆編號
        editRepairs(pid,l=>l.filter(r=>!sameId(r.id,rid)));
        editRepairs(to,l=>[...l,merged]);
      }
      if(notify&&changes.status&&changes.status!==item.status)say(`「${item.desc}」改為「${changes.status}」`,{undo:()=>editRepairs(to,l=>l.map(r=>sameId(r.id,rid)?{...r,status:item.status}:r))});
    },
    removeRepair(pid,rid){
      const list=repairList(pid),index=list.findIndex(r=>sameId(r.id,rid));
      if(index<0)return;
      const item=list[index];
      editRepairs(pid,l=>l.filter(r=>!sameId(r.id,rid)));
      say(`已刪除「${item.desc}」`,{undo:()=>editRepairs(pid,l=>insertAt(l,item,index))});
    },

    addAdmin:fields=>userSet("adminTasks",l=>[...l,{owners:[],due:"",note:"",...fields,id:newId(),done:false,updatedAt:nowIso()}]),
    patchAdmin:(id,patch)=>userSet("adminTasks",l=>l.map(t=>sameId(t.id,id)?{...t,...patch,updatedAt:nowIso()}:t)),
    toggleAdmin(id){
      const t=dataRef.current.adminTasks.find(x=>sameId(x.id,id));if(!t)return;
      ops.patchAdmin(id,{done:!t.done});
      if(!t.done)say(`已完成「${t.name}」`,{undo:()=>ops.patchAdmin(id,{done:false})});
    },
    removeAdmin(id){
      const list=dataRef.current.adminTasks,index=list.findIndex(t=>sameId(t.id,id));
      if(index<0)return;
      const item=list[index];
      userSet("adminTasks",l=>l.filter(t=>!sameId(t.id,id)));
      say(`已刪除「${item.name}」`,{undo:()=>userSet("adminTasks",l=>insertAt(l,item,index))});
    },
  };

  // ── 照片 ──────────────────────────────────────────────────
  function addFiles(files,target){
    const images=Array.from(files||[]).filter(f=>f&&/^image\//.test(f.type));
    if(!images.length)return false;
    busyRef.current+=images.length;
    setQueue(q=>[...q,...images.map(file=>({id:newId(),file,target}))]);
    return true;
  }
  async function upload(target,file){
    const{pid,tid,sid}=target,key=`${tid}:${sid||""}`;
    const count=n=>setUploading(u=>({...u,[key]:Math.max(0,(u[key]||0)+n)}));
    busyRef.current++;count(1);
    try{
      const res=await uploadImage(file);
      if(!res||res.success!==true)throw new Error("請確認 Apps Script 部署狀態");
      const image={fileId:res.fileId,viewUrl:res.viewUrl,thumbUrl:res.thumbUrl,fileName:res.fileName};
      const task=getTask(pid,tid);
      if(!task||(sid&&!(task.subtasks||[]).some(s=>sameId(s.id,sid)))){deleteImage(res.fileId);say("任務已不存在，照片未加入");return;}
      if(sid)editSubs(pid,tid,l=>l.map(s=>sameId(s.id,sid)?{...s,images:[...(s.images||[]),image]}:s));
      else editTask(pid,tid,t=>({...t,images:[...(t.images||[]),image]}));
    }catch(e){
      console.error(e);
      say(`照片上傳失敗：${e.message}`,{sticky:true,action:{label:"重試",run:()=>upload(target,file)}});
    }finally{busyRef.current--;count(-1);}
  }
  function nextPhoto(file){
    const item=queue[0];if(!item)return;
    setQueue(q=>q.filter(x=>x.id!==item.id));
    busyRef.current--;
    if(file)upload(item.target,file);
  }

  // ── 裝置功能 ──────────────────────────────────────────────
  const setMe=v=>{setMeState(v);writeStore(ME_STORE,v);};
  const setAccent=hex=>{if(!isHex(hex))return;setAccentState(hex);writeStore(ACCENT_STORE,hex);};
  const openPopout=()=>window.open(window.location.href,"wd-float","width=420,height=640,resizable=yes,scrollbars=yes");
  async function openNote(){
    if(mobile){nav.go("note");return;}
    if(window.documentPictureInPicture){
      try{
        if(pip){pip.focus();return;}
        const w=await window.documentPictureInPicture.requestWindow({width:360,height:520});
        const style=w.document.createElement("style");style.textContent=CSS;w.document.head.appendChild(style);
        w.document.title="whatis 便籤";w.document.documentElement.lang="zh-Hant";
        w.addEventListener("pagehide",()=>setPip(null));
        setPip(w);return;
      }catch(e){console.warn(e);}
    }
    if(!window.open(`${window.location.pathname}#/note`,"wd-note","width=380,height=560,resizable=yes"))nav.go("note");
  }
  // 通行碼通過後：尚未讀到資料就重新讀取，否則續傳未儲存的修改
  function afterLogin(){
    setAuthCodeNeeded("");
    if(!baseRef.current)loadAll();
    else syncRemote();
  }
  function signOut(){
    if(savingRef.current||busyRef.current||notes.pending||pendingSheets().length){say("尚有未儲存的變更，請待儲存完成後再清除通行碼");return;}
    setKey("");clearCache();window.location.reload();
  }

  const context={projects,members,templates,customRepairs,adminTasks,ops,nav,mobile,addFiles,uploading,notes,me,setMe,
    isAdmin,openAdminLogin:()=>setShowAdminLogin(true),logoutAdmin:()=>setIsAdmin(false),accent,setAccent,
    refresh:syncRemote,openPopout,openNote,install,signOut,hasKey:!!getKey(),toast,dismissToast};

  const keyGate=authCodeNeeded?<KeyGate code={authCodeNeeded} onDone={afterLogin}/>:null;
  let screen;
  if(keyGate&&!baseRef.current)screen=keyGate;
  else if(loading)screen=<LoadScreen error={null}/>;
  else if(loadError)screen=<LoadScreen error={loadError} onRetry={loadAll}/>;
  else{
    const view=route.view;
    const section=view==="case"||view==="new"?"home":view;
    const navButtons=NAV.map(([k,label])=>(<button type="button" key={k} aria-current={section===k?"page":undefined} onClick={()=>nav.go(k)}>{label}</button>));
    const page=view==="case"?<CasePage key={route.id} pid={route.id} tab={route.q.tab}/>
      :view==="new"?<NewCasePage/>
      :view==="tasks"?<TaskPage pid={route.id||readStore("wd_case")} tid={route.q.t||""} capture={route.q.q==="1"}/>
      :view==="repair"?<RepairPage/>
      :view==="admin"?<AdminPage/>
      :view==="settings"?<SettingsPage/>
      :<HomePage tab={route.q.tab} peek={route.q.peek} panel={route.q.panel}/>;
    screen=(<>
      {view==="note"?<div className="floating">
        {(mobile||!window.opener)&&<div style={{padding:"6px 12px"}}><button type="button" className="link" onClick={()=>nav.go("home")}>‹ 返回總覽</button></div>}
        <NoteView/>
      </div>
      :<div className="app">
        <header className="top">
          <span className="brand">whatis</span>
          <nav className="nav" aria-label="主選單">{navButtons}</nav>
          <span className="grow"/>
          {isAdmin&&<span className="badge warn">管理員</span>}
          {!mobile&&<>
            {install.state==="ready"&&<button type="button" className="btn" onClick={install.prompt}>安裝 App</button>}
            <button type="button" className="btn" onClick={openNote}>便籤</button>
            <button type="button" className="btn" onClick={openPopout} title="開啟小視窗">小視窗</button>
            <button type="button" className="btn dark" onClick={()=>nav.go("new")}>＋ 新增案件</button>
          </>}
        </header>
        {page}
        <footer className="foot"><span>何為設計有限公司 · whatis Design</span><span>工作進度追蹤系統 v{APP_VERSION}</span></footer>
        <nav className="bottomnav" aria-label="主選單（手機）">{navButtons}</nav>
      </div>}
      {keyGate}
      <UpdateNotice/>
      <SaveStatus saving={saving} error={saveError} syncing={syncing} stale={stale} onRetry={()=>{if(pendingSheets().length)runSave();else syncRemote();}}/>
      {queue[0]&&<Annotator key={queue[0].id} item={queue[0]} remaining={queue.length-1} onAdd={nextPhoto} onSkip={()=>nextPhoto(null)}/>}
      {conflicts.length>0&&<ConflictModal conflict={conflicts[0]} count={conflicts.length} onResolve={resolveConflict}/>}
      {showAdminLogin&&<AdminLogin onClose={()=>setShowAdminLogin(false)} onSuccess={()=>{setIsAdmin(true);setShowAdminLogin(false);}}/>}
      <Toast/>
      {pip&&createPortal(<><NoteView/><Toast/></>,pip.document.body)}
    </>);
  }
  return(<AppContext.Provider value={context}><style>{CSS}</style>{screen}</AppContext.Provider>);
}

// 畫面發生未預期錯誤時顯示說明，避免整頁空白（資料仍在 Google Sheets）
class ErrorBoundary extends Component{
  constructor(props){super(props);this.state={error:null};}
  static getDerivedStateFromError(error){return{error};}
  componentDidCatch(error){console.error(error);}
  render(){
    const{error}=this.state;
    if(!error)return this.props.children;
    return(<div role="alert" style={{minHeight:"100vh",display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",gap:12,padding:24,textAlign:"center",color:"#333",fontFamily:'"Microsoft JhengHei","微軟正黑體",sans-serif'}}>
      <strong>畫面發生錯誤</strong>
      <span style={{fontSize:13,color:"#666"}}>請重新整理。若持續發生，請回報下列訊息：{String(error.message||error)}</span>
      <button type="button" style={{minHeight:40,padding:"0 18px",background:"#333",color:"#fff",border:0,borderRadius:4}} onClick={()=>{window.location.hash="";window.location.reload();}}>重新整理</button>
    </div>);
  }
}
export default function App(){return<ErrorBoundary><AppRoot/></ErrorBoundary>;}
