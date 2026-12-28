import {teamURL,teamKey} from "./team-config.mjs";
import {DAY,midnight} from "./model.mjs";

const base=teamURL.replace(/\/+$/,"");
const secret=/^sb_secret_/.test(teamKey)||(()=>{try{return JSON.parse(atob(teamKey.split(".")[1])).role==="service_role"}catch{return false}})();
export const configured=/^https?:\/\//.test(base)&&Boolean(teamKey)&&!secret;
const key="team-desk-session";
let session=null, refreshing=null;
export const team={self:"",members:[],tasks:[],othersCanEdit:false,loadedAt:0,truncated:false,lastImport:null};
try{session=JSON.parse(localStorage.getItem(key))}catch{}

export const signedIn=()=>Boolean(session?.refresh);
export const myId=()=>session?.id||"";
export const me=()=>team.members.find(m=>m.id===team.self);
export const mine=()=>me()?.id||"";
export const isAdmin=()=>Boolean(me()?.is_admin)&&me().user_id===myId();
const askedByMe=task=>Boolean(me())&&task.by===mine();
export const canWork=task=>Boolean(me())&&(task.list===mine()||isAdmin()||team.othersCanEdit||askedByMe(task));
export const canDelete=task=>isAdmin()||askedByMe(task);

function clear(){
  session=null;localStorage.removeItem(key);
  Object.assign(team,{self:"",members:[],tasks:[],othersCanEdit:false,loadedAt:0,truncated:false,lastImport:null});
}
function keep(result){
  session={access:result.access_token,refresh:result.refresh_token,expires:Date.now()+result.expires_in*1000,id:result.user.id,email:result.user.email||""};
  localStorage.setItem(key,JSON.stringify(session));
}
class TeamError extends Error{constructor(message,status){super(message);this.status=status}}
async function send(path,{method="GET",body,token,prefer}={}){
  let response;
  try{
    response=await fetch(base+path,{method,cache:"no-store",signal:AbortSignal.timeout(15000),headers:{apikey:teamKey,...(token?{Authorization:"Bearer "+token}:{}),...(body?{"Content-Type":"application/json"}:{}),...(prefer?{Prefer:prefer}:{})},...(body?{body:JSON.stringify(body)}:{})});
  }catch{throw new TeamError("通信できませんでした。電波を確認してください。",0)}
  const text=await response.text();let data=null;
  try{data=text?JSON.parse(text):null}catch{}
  if(response.ok)return data;
  const code=data?.error_code||data?.code||"";
  const message=code==="invalid_credentials"?"メールアドレスかパスワードが違います。"
    :code==="P0001"?data.message
    :code==="same_password"?"今と違うパスワードを入力してください。"
    :code==="weak_password"?"もっと長く、推測されにくいパスワードにしてください。"
    :code==="signup_disabled"||code==="anonymous_provider_disabled"?"招待リンクでの参加が、まだ有効になっていません。管理者に連絡してください。"
    :response.status===429?"試した回数が多すぎます。少し待ってください。"
    :response.status===403?"この操作をする権限がありません。"
    :response.status>=500?"保存場所が応答していません。しばらくしてから試してください。"
    :"操作を完了できませんでした。（"+(code||response.status)+"）";
  throw new TeamError(message,response.status);
}
// 更新用トークンは1回しか使えないため、複数タブでも同時に更新しない。
function refresh(){
  const run=async()=>{
    try{session=JSON.parse(localStorage.getItem(key))}catch{}
    if(!session)throw new TeamError("もう一度ログインしてください。",401);
    if(session.expires-Date.now()>60000)return;
    try{keep(await send("/auth/v1/token?grant_type=refresh_token",{method:"POST",body:{refresh_token:session.refresh}}))}
    catch(error){if(error.status>=400&&error.status<500&&error.status!==429){clear();throw new TeamError("ログインの期限が切れました。もう一度ログインしてください。",401)}throw error}
  };
  refreshing||=(navigator.locks?navigator.locks.request("team-desk-session",run):run()).finally(()=>{refreshing=null});
  return refreshing;
}
async function api(path,options={}){
  if(!session)throw new TeamError("ログインしてください。",401);
  if(session.expires-Date.now()<60000)await refresh();
  const token=session.access;
  try{return await send(path,{...options,token})}
  catch(error){
    if(error.status!==401||!session)throw error;
    if(session.access===token){session.expires=0;localStorage.setItem(key,JSON.stringify(session));await refresh()}
    return send(path,{...options,token:session.access});
  }
}
export async function login(email,password){
  clear();keep(await send("/auth/v1/token?grant_type=password",{method:"POST",body:{email:email.trim(),password}}));
}
export async function logout(){
  const token=session?.access;clear();
  if(token)await send("/auth/v1/logout?scope=local",{method:"POST",token}).catch(()=>{});
}
// 招待リンク（…#join=合言葉）。合言葉はURLの#より後ろに置き、サイトのサーバーへは送らない。
const inviteKey="team-desk-invite";
export function readInvite(text){return String(text).match(/(?:#join=|^\s*)([0-9a-f]{64})(?![0-9a-f])/)?.[1]||""}
export function inviteCode(){
  const fromLink=readInvite(location.hash);
  try{if(fromLink)localStorage.setItem(inviteKey,fromLink);return fromLink||localStorage.getItem(inviteKey)||""}catch{return fromLink}
}
export function rememberInvite(code){try{code?localStorage.setItem(inviteKey,code):localStorage.removeItem(inviteKey)}catch{}}
export const inviteLink=code=>location.origin+location.pathname+"#join="+code;
export const joinNames=code=>send("/rest/v1/rpc/desk_join_names",{method:"POST",body:{p_code:code}});
export async function join(code,member){
  // 名前だけで入る人は、この端末専用の匿名の身分証を作る。
  if(!session)keep(await send("/auth/v1/signup",{method:"POST",body:{data:{}}}));
  await api("/rest/v1/rpc/desk_join",{method:"POST",body:{p_code:code,p_member:member}});
}
export const invite=(action,kick=false)=>api("/rest/v1/rpc/desk_invite",{method:"POST",body:{p_action:action,p_kick:kick}});
export const email=()=>session?.email||"";
export const changePassword=password=>api("/auth/v1/user",{method:"PUT",body:{password}});
export async function load(){
  const who=myId(), since=new Date(midnight(Date.now())-6*DAY).toISOString();
  const [self,members,settings,imports,tasks]=await Promise.all([
    api("/rest/v1/rpc/desk_me",{method:"POST",body:{}}),
    api("/rest/v1/desk_members?select=id,user_id,name,is_admin,excel_name&active=is.true&order=created_at.asc"),
    api("/rest/v1/desk_settings?select=others_can_edit"),
    api("/rest/v1/desk_imports?select=imported_at,member_name&order=id.desc&limit=1"),
    api("/rest/v1/desk_tasks?select=id,member_id,title,notes,due,started_at,completed_at,created_member,detail,progress,from_excel&or="+encodeURIComponent('(completed_at.is.null,completed_at.gte."'+since+'")')+"&order=completed_at.desc.nullsfirst,created_at.asc&limit=1000")
  ]);
  if(who!==myId())return;
  members.sort((a,b)=>(b.id===self)-(a.id===self));
  const visible=new Set(members.map(m=>m.id));
  Object.assign(team,{self:self||"",members,othersCanEdit:Boolean(settings[0]?.others_can_edit),loadedAt:Date.now(),truncated:tasks.length>=1000,lastImport:imports[0]||null,
    tasks:tasks.filter(t=>visible.has(t.member_id)).map(t=>({id:t.id,list:t.member_id,title:t.title,notes:t.notes,due:t.due||"",started:t.started_at,completed:t.completed_at,by:t.created_member,detail:t.detail,progress:t.progress,excel:t.from_excel}))});
}
export const insertTask=(member,task)=>api("/rest/v1/desk_tasks",{method:"POST",prefer:"return=minimal",body:{member_id:member,title:task.title,notes:task.notes,due:task.due||null}});
async function change(task,method,body,filter=""){
  const rows=await api("/rest/v1/desk_tasks?id=eq."+encodeURIComponent(task.id)+filter+"&select=id",{method,prefer:"return=representation",body});
  if(!rows?.length)throw new TeamError("ほかの人が先に変えたか、変更する権限がありません。",409);
}
export const finishTask=task=>change(task,"PATCH",{completed_at:new Date().toISOString()},"&completed_at=is.null");
export const reopenTask=task=>change(task,"PATCH",{completed_at:null});
export const startTask=(task,on)=>change(task,"PATCH",{started_at:on?new Date().toISOString():null});
export const deleteTask=task=>change(task,"DELETE");
export const saveMember=(id,name,mail,admin)=>api("/rest/v1/rpc/desk_save_member",{method:"POST",body:{p_member:id||null,p_name:name,p_email:mail,p_admin:admin}});
export const removeMember=id=>api("/rest/v1/rpc/desk_remove_member",{method:"POST",body:{p_member:id}});
export const setSharing=value=>api("/rest/v1/rpc/desk_set_sharing",{method:"POST",body:{p_others_can_edit:value}});
export const formerNames=async()=>(await api("/rest/v1/desk_members?select=name,excel_name&active=is.false")).flatMap(m=>[m.name,m.excel_name]).filter(Boolean);
// DAYTONEでは完了、前回取り込んだExcelでは未完了のもの。Excelに書き写されると、次の取り込みで自動的に外れる。
export async function doneNotInExcel(){
  const pick="/rest/v1/desk_tasks?select=member_id,title,detail,notes,progress,due,completed_at,from_excel&excel_done=is.";
  const [mine,written]=await Promise.all([api(pick+"false&completed_at=not.is.null&order=completed_at.asc&limit=1000"),api(pick+"true&from_excel=is.true&order=completed_at.desc.nullslast&limit=1000")]);
  const same=t=>t.member_id+"\n"+t.title.normalize("NFKC").toLowerCase().replace(/\s+/g,""),known=new Set(written.map(same));
  return mine.filter(t=>t.from_excel||!known.has(same(t)));
}
export const importExcel=(todo,people,apply,remove)=>api("/rest/v1/rpc/desk_import_excel",{method:"POST",body:{p_rows:todo.rows,p_people:people,p_modified:todo.modified,p_apply:apply,p_remove:remove}});
