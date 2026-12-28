import {DAY,day,clock,midnight,mins,estimate,nextEvent,dueTasks,suggestion,groups,scheduleAllocation,weekly} from "./model.mjs";
import {demoData,saveDemoTasks} from "./demo.mjs";
import * as T from "./team.mjs";import {readTodo,nameKey} from "./excel.mjs";import {todoBook,itemOf} from "./export.mjs";
const $=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const safeLink=(url,label)=>{try{let u=new URL(url);if(u.protocol!=="https:")return "";return '<a href="'+esc(u.href)+'" target="_blank" rel="noopener noreferrer">'+esc(label)+'</a>'}catch{return ""}};
const paths={calendar:"M4 6h16v14H4z M4 10h16 M8 3v5 M16 3v5",check:"M4 12l5 5L20 6",plus:"M12 4v16 M4 12h16",mic:"M9 6a3 3 0 016 0v6a3 3 0 01-6 0z M5 11v1a7 7 0 0014 0v-1 M12 19v3 M8 22h8",folder:"M3 7V5h7l2 3h9v12H3z"};document.querySelectorAll("[data-icon]").forEach(i=>i.innerHTML='<svg class="icon" aria-hidden="true" viewBox="0 0 24 24"><path d="'+paths[i.dataset.icon]+'"/></svg>');
const empty=()=>({events:[],tasks:[],lists:[]});
let mode=T.signedIn()&&localStorage.getItem("team-desk-show-demo")!=="on"?"team":"demo";
let viewing="",board="all",data=mode==="demo"?demoData():empty(),version=0,busy=false,writing=false,failure="",modal="",displayDay=day();
function teamData(){
  if(!T.team.members.some(m=>m.id===viewing))viewing=T.mine();
  return {events:[],tasks:T.team.tasks.filter(t=>t.list===viewing),lists:T.team.members.map(m=>({id:m.id,title:m.name}))};
}
const nameOf=id=>T.team.members.find(m=>m.id===id)?.name||"";
const lateDays=(t,now=Date.now())=>!t.completed&&t.due&&t.due<day(now)?Math.round((midnight(now)-midnight(Date.parse(t.due+"T00:00:00+09:00")))/DAY):0;
const shortDate=d=>Number(d.slice(5,7))+"/"+Number(d.slice(8));
// 期限が古い順。期限なしは最後にする。
const openTasks=list=>list.filter(t=>!t.completed).sort((a,b)=>(a.due||"9999").localeCompare(b.due||"9999")||a.title.localeCompare(b.title,"ja"));
const doing=t=>t.started&&!t.completed?'<span class="doing">進行中</span>':"";
function dueText(t,now=Date.now()){
  const late=lateDays(t,now);
  if(late)return "期限超過 "+late+"日";
  const left=Math.round((midnight(Date.parse(t.due+"T00:00:00+09:00"))-midnight(now))/DAY);
  return left?"あと"+left+"日":"今日まで";
}
function changeMode(m){version++;mode=m;busy=false;failure="";localStorage.setItem("team-desk-show-demo",m==="demo"?"on":"off");data=m==="demo"?demoData():teamData();render()}
const stateMsg=s=>{$("feedback").textContent=s};const modalMsg=s=>{$("modalStatus").textContent=s};
function openModal(name,html){modal=name;$("dialogTitle").textContent=name;$("body").innerHTML=html;modalMsg("");if(!$("dialog").open)$("dialog").showModal()}
function closeModal(){if(writing)return;$("dialog").close()}
$("close").onclick=closeModal;$("dialog").oncancel=e=>{if(writing)e.preventDefault()};$("dialog").onclose=()=>{modal=""};
function travelKey(e){return "team-desk-travel-"+mode+"-"+e.id}
function travel(e){const v=localStorage.getItem(travelKey(e));return v==="off"?null:v!==null?Number(v):null}
function eventRow(e,now){const different=day(e.start)!==day(now);return (different?day(e.start).slice(5).replace("-","/")+" ":"")+(e.allDay?"終日":clock(e.start))}
function taskRows(list,all=false){
  if(!list.length)return '<p class="empty">'+(mode==="team"&&!T.team.loadedAt?"ログイン後にタスクを表示します。":"対象のタスクはありません。")+"</p>";
  const inTeam=mode==="team";
  return list.map(t=>{
    const i=data.tasks.indexOf(t),n=estimate(t),late=inTeam?lateDays(t):0,info=[late?"超過"+late+"日":all&&t.due?(inTeam?shortDate(t.due):t.due):"",n?n+"分":""].filter(Boolean).join(" · ");
    return '<div class="item"><button class="tick" data-task="'+i+'" aria-label="'+esc(t.title+"を完了")+'" '+(writing||Boolean(t.completed)||inTeam&&!T.canWork(t)?"disabled":"")+'><span>'+(t.completed?"✓":"")+'</span></button>'
      +(inTeam?'<button type="button" class="taskname taskopen" data-open="'+esc(t.id)+'">'+esc(t.title)+doing(t)+'</button>':'<span class="taskname">'+esc(t.title)+'</span>')
      +'<small'+(late?' class="late"':"")+'>'+esc(info)+'</small>'
      +(t.completed||inTeam&&viewing!==T.mine()?'':'<button class="task-focus smallbtn" data-task-focus="'+i+'" aria-label="'+esc(t.title+"に25分集中")+'">集中</button>')+'</div>';
  }).join("");
}
function graph(now){const values=weekly(data.tasks,now),max=3*Math.ceil(Math.max(3,...values.map(x=>x.n))/3),points=values.map((x,i)=>[32+i*68,108-85*x.n/max]);const total=values.reduce((sum,item)=>sum+item.n,0);$("trendMetric").textContent=total+" 件";const path=points.map(p=>p.join(",")).join(" ");$("trend").innerHTML='<svg class="graphsvg" viewBox="0 0 466 139" role="img" aria-label="'+esc(values.map(x=>x.date+" "+x.n+"件").join("、"))+'"><defs><linearGradient id="wash" x2="0" y2="1" gradientUnits="objectBoundingBox"><stop stop-color="#737674" stop-opacity=".55"/><stop offset="1" stop-color="#d7d9d6" stop-opacity=".1"/></linearGradient></defs>'+[0,1,2,3].map(i=>{const y=108-i*85/3;return '<line x1="32" x2="440" y1="'+y+'" y2="'+y+'" stroke="#555854" stroke-dasharray="3 4"/><text x="3" y="'+(y+4)+'">'+Math.round(max*i/3)+'</text>'}).join("")+'<polygon class="fill" points="32,108 '+path+' 440,108"/><polyline pathLength="1" points="'+path+'" stroke="#eeeFEB" stroke-width="2.3" fill="none"/>'+points.map(([x,y],i)=>'<circle cx="'+x+'" cy="'+y+'" r="3.4" fill="#303230" stroke="#eeeFEB" stroke-width="2"/><text text-anchor="middle" x="'+x+'" y="132">'+values[i].date.slice(5).replace("-","/")+'</text>').join("")+"</svg>"}
const colors=["#eeeFEB","#a1a39e","#666a65"];
function allocation(now){const sums=scheduleAllocation(data.events,now),total=sums.reduce((a,b)=>a+b,0);let acc=0;const parts=sums.map((n,i)=>{const p=acc;acc+=total?n/total*100:0;return colors[i]+" "+p+"% "+acc+"%"});$("allocation").innerHTML='<div class="alloc"><div class="donut" style="background:'+(total?"conic-gradient("+parts.join(",")+")":colors[2])+'"><span>'+mins(total)+'</span></div><div class="legend">'+sums.map((n,i)=>'<div class="legendrow"><span class="dot" style="background:'+colors[i]+'"></span><b>'+groups[i]+"</b><span>"+mins(n)+"</span></div>").join("")+"</div></div>"}
function updateDial(event, departure, now) {
  const started = event && event.start <= now;
  const target = started ? event.end : departure ?? event?.start;
  const remaining = event ? Math.max(0, Math.ceil((target - now) / 60000)) : 0;
  $("dialLabel").textContent = !event ? "集中タイマー" : started ? "終了まで" : departure !== null ? "出発まで" : "開始まで";
  $("dialValue").textContent = event ? String(remaining) : "25:00";
  $("dialUnit").textContent = event ? "分" : "";
  $("orbit").dataset.minutes = String(event ? remaining : 25);
  document.querySelector(".day-ruler").style.setProperty("--now",((now-midnight(now))/DAY*100)+"%");
  $("orbit").dispatchEvent(new Event("countdownchange"));
}
function renderWeek(now) {
  const container=$("weekDates"), today=day(now);
  if(container.dataset.today===today)return;
  const weekDay=new Date(today+"T00:00:00Z").getUTCDay();
  const monday=midnight(now)-((weekDay+6)%7)*DAY;
  container.replaceChildren(...["月","火","水","木","金","土","日"].map((name,i)=>{
    const date=day(monday+i*DAY), tile=document.createElement("time"), number=document.createElement("b");
    tile.dateTime=date;tile.textContent=name;tile.setAttribute("aria-label",date+" "+name+"曜日");
    if(date===today)tile.setAttribute("aria-current","date");
    number.textContent=String(Number(date.slice(-2)));tile.append(number);return tile;
  }));
  container.dataset.today=today;
}
// 続きがある一覧は、下の端を薄くして知らせる。
function markMore(){for(const id of ["tasks","timeline"]){const box=$(id);box.toggleAttribute("data-more",box.scrollHeight-box.scrollTop-box.clientHeight>6)}}
for(const id of ["tasks","timeline"]){$(id).addEventListener("scroll",markMore,{passive:true});new ResizeObserver(markMore).observe($(id))}
$("addFirstTask").onclick=()=>addTask();
function render(){const now=Date.now();$("clock").textContent=clock(now);$("date").textContent=new Date(now).toLocaleDateString("ja-JP",{month:"long",day:"numeric",weekday:"short",timeZone:"Asia/Tokyo"});$("sampleMode").textContent=mode==="demo"?"チームのデスクへ":"サンプルを見る";$("sampleMode").disabled=writing||busy;const ready=mode==="team"&&T.signedIn();
 $("source").textContent=mode==="demo"?"サンプル案件":!ready?"チーム · 要ログイン":busy&&!T.team.loadedAt?"チーム · 読み込み中":failure?"チーム · 未更新":T.team.loadedAt?"チーム · "+clock(T.team.loadedAt):"チーム";
 $("connect").textContent=!T.signedIn()?T.inviteCode()?"参加する":"ログイン":"チーム設定";$("sync").hidden=!ready;$("sync").disabled=busy||writing;
 $("add").disabled=writing||mode==="team"&&(!T.team.loadedAt||!T.me());renderTeam(ready,now);
 const e=nextEvent(data.events,now),trip=e?travel(e):null,depart=e&&trip!==null?e.start-(trip+15)*60000:null,minutes=e?Math.max(0,Math.floor(((depart??e.start)-now)/60000)):null,tip=e&&day(e.start)===day(now)?suggestion(data.tasks,minutes??0,now):null;
 const upcoming=nextEvent(data.events.filter(x=>x.start>now),now);
 const departure=upcoming && travel(upcoming)!==null ? upcoming.start-(travel(upcoming)+15)*60000 : null;
 const target=departure>now?departure:upcoming?.start;
 $("orbit").dataset.nextTarget=target||"";
 $("orbit").dataset.nextLabel=departure>now?"次の出発まで":"次の予定まで";
 $("orbit").dataset.completed=mode==="demo"?String(weekly(data.tasks,now).at(-1).n):T.team.loadedAt?String(weekly(T.team.tasks.filter(t=>t.list===T.mine()),now).at(-1).n):"";
 document.dispatchEvent(new Event("deskschedule"));
 renderWeek(now);
 $("weekDates").hidden=Boolean(e);
 $("addFirstTask").hidden=(mode==="team"?openTasks(data.tasks):dueTasks(data.tasks,now)).length>0 || (mode==="team"&&(!T.team.loadedAt||!T.me()));
 updateDial(e,depart,now);
 $("event").innerHTML=e?'<div class="event-name"><time>'+eventRow(e,now)+'</time><span class="event-title">'+esc(e.title)+'</span></div><div class="meta">'+esc(e.location||"場所の指定なし")+'</div><div class="event-foot"><span class="accent">'+(e.start<=now?"進行中":depart!==null?clock(depart)+" 出発"+(depart<=now?" · 出発時刻を過ぎました":""):"開始 "+clock(e.start))+'</span>'+safeLink(e.meet,"会議に参加")+(e.start>now?'<button class="smallbtn" data-travel="'+data.events.indexOf(e)+'">移動設定</button>':"")+'</div>'+(tip?'<div class="tip">今できること · '+esc(tip.title)+"（"+estimate(tip)+"分）</div>":""):'<p class="empty">'+"今日・明日の時間指定の予定はありません。"+"</p>";
 $("tasks").innerHTML=mode==="team"?taskRows(openTasks(data.tasks),true):taskRows(dueTasks(data.tasks,now));graph(now);allocation(now);
 const current=data.events.filter(x=>x.start<midnight(now)+DAY&&x.end>midnight(now));$("timeline").innerHTML=current.length?current.map(x=>'<button class="moment" data-event="'+data.events.indexOf(x)+'" aria-current="'+(x===e)+'"><time>'+eventRow(x,now)+'</time><span class="moment-title">'+esc(x.title)+"</span></button>").join(""):'<span class="meta">予定がありません</span>';
 renderTeamPanels(now);markMore();
 if(modal==="タスク一覧")showTasks()
}
function showTasks(){const now=Date.now(),who=mode==="team"&&viewing!==T.mine()?nameOf(viewing)+"さんのタスク":"",due=dueTasks(data.tasks,now),later=data.tasks.filter(t=>!t.completed&&t.due>day(now)),done=data.tasks.filter(t=>t.completed&&day(t.completed)===day(now));openModal("タスク一覧",[["今日・期限超過・期限なし",due],["今後",later],["本日完了",done]].map(([s,l])=>'<p class="task-group">'+s+" · "+l.length+'</p>'+taskRows(l,true)).join(""));if(who)$("dialogTitle").textContent=who}
function renderTeam(ready,now){
  const bar=$("teamBar");bar.hidden=!ready||!T.team.members.length;
  const last=T.team.lastImport,monday=midnight(now)-((new Date(day(now)+"T00:00:00Z").getUTCDay()+6)%7)*DAY;
  $("importExcel").hidden=!ready||!T.me();$("importExcel").disabled=writing;
  // 今週（月曜日から）まだ取り込んでいなければ、目立たせる。
  const waiting=!last||Date.parse(last.imported_at)<monday;
  $("importExcel").classList.toggle("waiting",waiting);
  $("importExcel").textContent=waiting?"今週のExcel":"Excel "+shortDate(day(Date.parse(last.imported_at)));
  $("importExcel").setAttribute("aria-label",waiting?"今週のExcelを取り込む・書き出す":"Excelを取り込む・書き出す。前回は "+shortDate(day(Date.parse(last.imported_at))));
  if(bar.hidden)return;
  const markup=T.team.members.map(m=>{
    const open=openTasks(T.team.tasks.filter(t=>t.list===m.id)).length;
    return '<button type="button" data-member="'+esc(m.id)+'" aria-pressed="'+(m.id===viewing)+'" aria-label="'+esc(m.name+(m.id===T.mine()?"（自分）":"")+" 未完了 "+open+"件")+'">'+esc(m.name)+'<small>'+open+'</small></button>';
  }).join("");
  if(bar.dataset.markup===markup)return;
  const focused=bar.contains(document.activeElement)?document.activeElement.dataset.member:"";
  const left=bar.scrollLeft;bar.dataset.markup=markup;bar.innerHTML=markup;bar.scrollLeft=left;
  if(focused)bar.querySelector('[data-member="'+CSS.escape(focused)+'"]')?.focus({preventScroll:true});
}
function showMember(id){
  viewing=id;data=teamData();stateMsg("");$("tasks").scrollTop=0;render();
  const bar=$("teamBar"),chip=bar.querySelector('[aria-pressed="true"]');
  if(chip)bar.scrollLeft=chip.offsetLeft-bar.offsetLeft-(bar.clientWidth-chip.offsetWidth)/2;
}
// 見本の「今日の予定」と同じ形（時刻の場所に期限、取引先の場所に担当者）。
function boardRow(t,who,same){
  const late=lateDays(t);
  return '<button type="button" class="moment board-row" data-open="'+esc(t.id)+'"'+(t.started?' aria-current="true"':"")+'><time'+(same?' class="same"':"")+'>'+(t.due?t.due.slice(5).replace("-","/"):"--/--")+'</time><b class="who">'+esc(who)+'</b><span class="moment-title">'+esc(t.title)+'</span>'+(t.started?"<small>進行中</small>":"")+(late?'<small class="late">超過'+late+"日</small>":"")+'</button>';
}
// 予定を持たないチーム版では、同じ枠に期限・抱え込み具合・みんなの動きを出す。
function renderTeamPanels(now){
  const inTeam=mode==="team",ready=inTeam&&T.team.loadedAt&&T.me();
  $("eventHead").textContent=inTeam?"次の期限":"次の予定";
  $("allocationHead").textContent=inTeam?"みんなの抱え込み具合":"今日の時間配分";
  $("allocationNote").textContent=inTeam?"未完了の件数":"予定ベース";
  $("timelineHead").hidden=inTeam;$("boardTabs").hidden=!inTeam;
  $("tasksHead").textContent=inTeam&&ready&&viewing!==T.mine()?nameOf(viewing)+"さんのタスク":inTeam?"自分のタスク":"今日のタスク";
  $("allocation").classList.toggle("team-load",Boolean(ready));$("timeline").classList.toggle("team-board",Boolean(ready));
  $("boardTabs").querySelectorAll("button").forEach(b=>b.setAttribute("aria-pressed",String(b.dataset.board===board)));
  $("eventNote").textContent="";
  if(!inTeam)return;
  if(!ready){
    const wait='<p class="empty">ログイン後に表示します。</p>';
    $("trendMetric").textContent="";for(const id of ["event","trend","allocation","timeline"])$(id).innerHTML=wait;
    return;
  }
  // 今日以降で期限が近い順に3つ。足りないときは、超過したものを近い順に足す。
  const dated=openTasks(data.tasks).filter(t=>t.due),passed=dated.filter(t=>lateDays(t,now)),near=dated.filter(t=>!lateDays(t,now)).slice(0,3);
  const next=[...(near.length<3?passed.slice(near.length-3):[]),...near];
  $("eventNote").innerHTML=passed.length?'<span class="late">超過'+passed.length+"件</span>":"";
  $("event").innerHTML=next.length?next.map(t=>'<button type="button" class="next-row" data-open="'+esc(t.id)+'"><time>'+(t.due===day(now)?"今日":shortDate(t.due))+'</time><span class="next-title">'+esc(t.title)+'</span><small'+(lateDays(t,now)?' class="late"':"")+'>'+(lateDays(t,now)?"超過"+lateDays(t,now)+"日":dueText(t,now))+'</small></button>').join(""):'<p class="empty">期限のある未完了タスクはありません。</p>';
  // 見本の「今日の時間配分」と同じ円グラフ。色は灰色の濃淡だけにし、見ている人だけ水色にする。
  const loads=T.team.members.map(m=>{const list=openTasks(T.team.tasks.filter(t=>t.list===m.id));return {m,n:list.length,late:list.filter(t=>lateDays(t,now)).length}});
  const total=loads.reduce((sum,x)=>sum+x.n,0),overdue=loads.reduce((sum,x)=>sum+x.late,0),others=loads.filter(x=>x.m.id!==viewing);
  const color=x=>x.m.id===viewing?"var(--ice)":"hsl(150 4% calc(var(--pie,1)*"+Math.round(90-others.indexOf(x)*58/Math.max(1,others.length-1))+"%))";
  let at=0;const gap=loads.filter(x=>x.n).length>1?.5:0;
  const parts=loads.filter(x=>x.n).map(x=>{const from=at,to=at+=x.n/total*100;return color(x)+" "+from+"% "+(to-gap)+"%,transparent "+(to-gap)+"% "+to+"%"});
  $("allocationNote").innerHTML=(overdue?'<span class="late">超過'+overdue+"件</span>":"未完了");
  $("allocation").innerHTML='<div class="alloc"><div class="donut" role="img" aria-label="未完了 合計'+total+'件" style="background:'+(total?"conic-gradient("+parts.join(",")+")":"#565c59")+'"><span>'+total+'件</span></div><div class="legend'+(loads.length>4?" two":"")+'">'+loads.map(x=>'<button type="button" class="legendrow load" data-member="'+esc(x.m.id)+'" aria-label="'+esc(x.m.name+" 未完了 "+x.n+"件"+(x.late?" うち期限超過 "+x.late+"件":""))+'"><span class="dot" style="background:'+color(x)+'"></span><b>'+esc(x.m.name)+'</b><span>'+x.n+'件</span></button>').join("")+'</div></div>';
  const asked=board==="asked",list=openTasks(T.team.tasks.filter(t=>!asked||t.by===T.mine()&&t.list!==T.mine()));
  if(!asked)list.sort((a,b)=>Boolean(b.started)-Boolean(a.started));
  $("timeline").innerHTML=list.length?list.map((t,i)=>boardRow(t,nameOf(t.list),i>0&&list[i-1].due===t.due)).join(""):'<p class="empty">'+(asked?"ほかの人に頼んだ、未完了のタスクはありません。":"未完了のタスクはありません。")+"</p>";
}
function openTask(id){
  const t=T.team.tasks.find(x=>x.id===id);if(!t||writing)return;
  const asker=t.by&&T.team.members.find(m=>m.id===t.by),work=T.canWork(t),n=estimate(t);
  const facts=[["担当",nameOf(t.list)],["頼んだ人",asker&&asker.id!==t.list?asker.name:""],["期限",t.due?t.due.replaceAll("-","/"):"なし"],["見込み",n?n+"分":""],["備考",t.detail],["進捗状況",t.progress],["元データ",t.excel?"Excelから取り込み":""]].filter(([,v])=>v);
  openModal("タスク",'<h3 class="task-title">'+esc(t.title)+'</h3><p class="task-badges">'+(t.completed?'<span class="doing">完了</span>':(t.due?"<b"+(lateDays(t)?' class="late"':"")+">"+dueText(t)+"</b>":"")+doing(t))+'</p><dl class="facts">'+facts.map(([k,v])=>"<dt>"+k+"</dt><dd>"+esc(v)+"</dd>").join("")+'</dl><div class="task-actions">'
    +(work&&!t.completed?'<button type="button" class="secondary" data-act="start">'+(t.started?"進行中をやめる":"進行中にする")+'</button><button type="button" class="primaryaction" data-act="done">完了</button>':"")
    +(work&&t.completed?'<button type="button" class="secondary" data-act="reopen">未完了に戻す</button>':"")
    +(T.canDelete(t)?'<button type="button" class="danger" data-act="delete">削除</button>':"")+'</div>'
    +(work?"":'<p class="note">進行中・完了にできるのは、担当者・頼んだ人・管理者です。</p>')+(t.excel&&!t.completed&&work?'<p class="note">ここで完了にしても、Excelの完了日は変わりません。Excelにも入れてください。</p>':""));
  const acts={start:[()=>T.startTask(t,!t.started),t.started?"進行中をやめました。":"進行中にしました。"],done:[()=>T.finishTask(t),"完了しました。"],reopen:[()=>T.reopenTask(t),"未完了に戻しました。"],delete:[()=>T.deleteTask(t),"削除しました。"]};
  $("body").querySelectorAll("[data-act]").forEach(button=>button.onclick=()=>{
    const name=button.dataset.act;
    if(name==="delete"&&!button.dataset.sure){button.dataset.sure="1";button.textContent="本当に削除";modalMsg("削除すると元に戻せません。");return}
    const [action,text]=acts[name];
    run(button,action,async()=>{closeModal();await sync();if(!failure)stateMsg(text)});
  });
}
let inflight=null;
function sync(quiet=false){
  if(inflight)return inflight;
  return inflight=syncNow(quiet).finally(()=>{inflight=null});
}
async function syncNow(quiet){
  if(mode!=="team"||writing)return;
  if(!T.signedIn()){if(!quiet)settings();return}
  busy=true;const v=version;if(!quiet)render();
  try{
    await T.load();if(v!==version)return;
    failure=T.me()?"":T.email()?"まだメンバーに登録されていません。管理者に連絡してください。":"もう一度、招待リンクから参加してください。";
    if(!T.me()&&!T.email()&&!quiet&&!$("dialog").open)joinForm();
    if(T.team.truncated)stateMsg("タスクが多いため、一部だけ表示しています。");
  }catch(error){if(v!==version)return;failure=error.message}
  finally{if(v===version){busy=false;data=teamData();if(failure)stateMsg(failure);else if($("feedback").dataset.failed)stateMsg("");$("feedback").dataset.failed=failure?"1":"";render()}}
}
async function run(button,action,done){
  if(writing)return;writing=true;button.disabled=true;modalMsg("");
  try{await inflight;await action();writing=false;await done?.()}catch(error){writing=false;modalMsg(error.message)}
  finally{writing=false;button.disabled=false;render()}
}
function settings(){
  if(writing||$("dialog").open)return;
  if(document.documentElement.dataset.privacy==="on")return;
  if(!T.configured){openModal("ログイン","<p>チームの保存場所がまだ接続されていません。今はサンプルだけを試せます。</p>");return}
  if(!T.signedIn()||T.team.loadedAt&&!T.me()&&!T.email()){T.inviteCode()?joinForm():loginForm();return}
  teamSettings();
}
async function joinForm(){
  const code=T.inviteCode();if(!code){loginForm();return}
  openModal("チームに参加",'<div id="joinBox"><p class="empty">確認中…</p></div><button type="button" class="textlink" id="useLogin">管理者の方・メールアドレスで入る方</button>');
  $("useLogin").onclick=loginForm;
  const box=$("joinBox");
  try{
    const names=await T.joinNames(code);if(!box.isConnected)return;
    if(!names.length){box.innerHTML='<p class="note">選べる名前がまだありません。管理者に、名前の登録を頼んでください。</p>';return}
    box.innerHTML='<p class="note">自分の名前を選んでください。この端末では、次から自動で入れます。</p><div class="join-names">'+names.map(n=>'<button type="button" class="secondary" data-join="'+esc(n.id)+'">'+esc(n.name)+'</button>').join("")+'</div>';
    box.querySelectorAll("[data-join]").forEach(button=>button.onclick=()=>run(button,()=>T.join(code,button.dataset.join),async()=>{viewing="";closeModal();stateMsg("");changeMode("team");await sync()}));
  }catch(error){if(box.isConnected){box.replaceChildren();modalMsg(error.message);if(error.status===400)T.rememberInvite("")}}
}
async function showInvite(action="show",kick=false){
  const box=$("inviteBox");if(!box)return;
  let code;
  try{code=await T.invite(action,kick)}catch(error){modalMsg(error.message);if(action==="show")box.querySelector(".empty")?.replaceChildren("読み込めませんでした。");return false}
  if(!box.isConnected)return;
  const link=code?T.inviteLink(code):"";
  box.innerHTML='<h3>招待リンク</h3>'+(code
    ?'<p class="note">リンクを開いて名前を選ぶだけで、チームに入れます。<b>リンクを知っている人は誰でも全員のタスクを見られます。</b>メンバー以外には送らないでください。</p><label class="field">招待リンク<input id="inviteLink" readonly value="'+esc(link)+'"></label><div class="task-actions"><button type="button" class="primaryaction" id="inviteCopy">コピー</button>'+(navigator.share?'<button type="button" class="secondary" id="inviteShare">送る</button>':"")+'<button type="button" class="secondary" data-invite="new">作り直す</button><button type="button" class="danger" data-invite="stop">止める</button></div><label class="checkline"><input type="checkbox" id="inviteKick">作り直す・止めるときに、リンクで入った全員を締め出す</label>'
    :'<p class="note">まだありません。作ると、リンクを開いて名前を選ぶだけでチームに入れるようになります。</p><button type="button" class="primaryaction" data-invite="new">招待リンクを作る</button>');
  if(code){
    $("inviteLink").onfocus=e=>e.target.select();
    $("inviteCopy").onclick=async()=>{try{await navigator.clipboard.writeText(link);modalMsg("コピーしました。")}catch{$("inviteLink").focus();modalMsg("リンクを長押ししてコピーしてください。")}};
    if($("inviteShare"))$("inviteShare").onclick=()=>navigator.share({title:"DAYTONE チーム",url:link}).catch(()=>{});
  }
  box.querySelectorAll("[data-invite]").forEach(button=>button.onclick=()=>{
    const next=button.dataset.invite;
    if(code&&!button.dataset.sure){button.dataset.sure="1";button.textContent=next==="new"?"本当に作り直す":"本当に止める";modalMsg("今のリンクは使えなくなります。");return}
    button.disabled=true;const all=Boolean($("inviteKick")?.checked);
    showInvite(next,all).then(ok=>ok===false?button.disabled=false:modalMsg(next==="new"?"新しい招待リンクを作りました。":"招待リンクを止めました。"));
  });
}
function loginForm(){
  openModal("ログイン",'<p class="note">管理者から受け取ったメールアドレスとパスワードを入力してください。</p><form id="loginForm"><label class="field">メールアドレス<input id="loginEmail" type="email" autocomplete="username" autocapitalize="none" required></label><label class="field">パスワード<input id="loginPassword" type="password" autocomplete="current-password" required></label><button class="primaryaction" type="submit">ログイン</button></form><section class="team-section"><h3>招待リンクをもらった方</h3><form id="pasteForm"><label class="field">招待リンクを貼り付ける<input id="pasteLink" autocapitalize="none" autocomplete="off" required></label><button class="secondary" type="submit">名前を選ぶ</button></form></section>');
  $("pasteForm").onsubmit=e=>{e.preventDefault();const code=T.readInvite($("pasteLink").value);if(!code){modalMsg("招待リンクではないようです。リンク全体を貼り付けてください。");return}T.rememberInvite(code);joinForm()};
  $("loginForm").onsubmit=e=>{e.preventDefault();run(e.target.querySelector("button"),()=>T.login($("loginEmail").value,$("loginPassword").value),async()=>{viewing="";closeModal();stateMsg("");changeMode("team");await sync()})};
}
function teamSettings(edit=""){
  const admin=T.isAdmin(), target=T.team.members.find(m=>m.id===edit), rows=T.team.members.map(m=>'<div class="member-row"><span>'+esc(m.name)+(m.is_admin?"（管理者）":"")+(m.user_id?"":'<small class="no-login">ログインなし</small>')+'</span><button type="button" class="smallbtn" data-edit="'+esc(m.id)+'">変更</button>'+(m.id===T.mine()?"<small>自分</small>":'<button type="button" class="smallbtn" data-remove="'+esc(m.id)+'">外す</button>')+'</div>').join("");
  openModal("チーム設定",'<p class="note">'+(T.email()?esc(T.email())+" でログイン中":esc(T.me()?.name||"")+"さんとして参加中（招待リンク）")+'</p>'
    +(admin?'<section class="team-section" id="inviteBox"><h3>招待リンク</h3><p class="empty">読み込み中…</p></section><section class="team-section"><h3>メンバー（'+T.team.members.length+'人）</h3>'+rows+'</section><section class="team-section"><h3>'+(target?esc(target.name)+"さんを変更":"メンバーを追加")+'</h3><form id="memberForm"><label class="field">表示する名前<input id="memberName" maxlength="30" autocomplete="off" required value="'+esc(target?.name||"")+'"></label><label class="field">メールアドレス（ログインする人だけ）<input id="memberEmail" type="email" autocapitalize="none" autocomplete="off" placeholder="'+(target?.user_id?"変えないときは空のまま":"空なら名前だけで登録")+'"></label><label class="checkline"><input type="checkbox" id="memberAdmin"'+(target?.is_admin?" checked":"")+(target&&target.id===T.mine()?" disabled":"")+'>管理者にする（ログインする人だけ）</label><button class="primaryaction" type="submit">'+(target?"変更する":"登録する")+'</button>'+(target?'<button type="button" class="secondary" id="cancelEdit">やめる</button>':"")+'</form><p class="note">まだアプリを使っていない人も、名前だけで登録してタスクを割り当てられます。後から「変更」でメールアドレスを付けられます。</p></section><section class="team-section"><h3>編集できる範囲</h3><label class="checkline"><input type="checkbox" id="sharing">全員が、ほかの人のタスクも進行中・完了にできる</label><p class="note">オフのときは、担当者・頼んだ人・管理者だけができます。タスクを頼むのは、いつでも全員ができます。</p></section>':'')
    +(!T.email()?'<p class="note">名前を間違えて選んだときは、参加をやめてから、招待リンクをもう一度開いてください。</p>':'<section class="team-section"><h3>パスワードを変える</h3><form id="passwordForm"><input type="email" autocomplete="username" value="'+esc(T.email())+'" hidden><label class="field">新しいパスワード（10文字以上）<input id="newPassword" type="password" autocomplete="new-password" minlength="10" required></label><button class="secondary" type="submit">変更する</button></form></section>')+'<button id="logout" class="secondary">'+(T.email()?"ログアウト":"参加をやめる")+'</button>');
  const reopen=async text=>{await sync();if(modal==="チーム設定"){teamSettings();modalMsg(text)}};
  if($("passwordForm"))$("passwordForm").onsubmit=e=>{e.preventDefault();run(e.target.querySelector("button"),()=>T.changePassword($("newPassword").value),()=>{e.target.reset();modalMsg("パスワードを変更しました。")})};
  $("logout").onclick=()=>{T.logout();closeModal();stateMsg("");viewing="";changeMode("demo")};
  if(!admin)return;
  showInvite();
  $("sharing").checked=T.team.othersCanEdit;
  $("sharing").onchange=e=>run(e.target,()=>T.setSharing(e.target.checked),()=>reopen("変更しました。")).then(()=>{if($("sharing"))$("sharing").checked=T.team.othersCanEdit});
  $("memberForm").onsubmit=e=>{e.preventDefault();run(e.target.querySelector("button"),()=>T.saveMember(target?.id,$("memberName").value,$("memberEmail").value,$("memberAdmin").checked),()=>reopen(target?"変更しました。":"登録しました。"))};
  if(target){$("memberForm").scrollIntoView({block:"center"});$("cancelEdit").onclick=()=>teamSettings()}
  $("body").querySelectorAll("[data-edit]").forEach(button=>button.onclick=()=>teamSettings(button.dataset.edit));
  $("body").querySelectorAll("[data-remove]").forEach(button=>button.onclick=()=>{
    if(!button.dataset.sure){button.dataset.sure="1";button.textContent="本当に外す";modalMsg("外してもタスクは残ります。同じ名前かメールアドレスで登録すると元に戻ります。");return}
    run(button,()=>T.removeMember(button.dataset.remove),()=>reopen("メンバーから外しました。"));
  });
}
const nameList=(list,limit=60)=>'<ul class="import-list">'+list.slice(0,limit).map(x=>"<li>"+esc(x.person?x.person+"："+x.title:x)+"</li>").join("")+(list.length>limit?"<li>ほか "+(list.length-limit)+"件</li>":"")+"</ul>";
// ここで完了にして、まだExcelに書かれていない分だけを、現業ToDoリストと同じ形で書き出す。
async function exportForm(){
  const box=$("exportBox");let list;
  try{list=await T.doneNotInExcel()}catch(error){if(box.isConnected)box.innerHTML='<h3>完了した分を書き出す</h3><p class="empty">'+esc(error.message)+"</p>";return}
  if(!box.isConnected)return;
  const groups=T.team.members.map(m=>({name:m.excel_name||m.name,tasks:list.filter(t=>t.member_id===m.id).map(t=>({...t,doneOn:day(Date.parse(t.completed_at))}))})).filter(g=>g.tasks.length),count=groups.reduce((n,g)=>n+g.tasks.length,0);
  box.innerHTML='<h3>完了した分を書き出す</h3>'+(count
    ?'<p class="note">DAYTONEで完了にして、まだExcelに完了日が入っていないタスクです。現業ToDoリストと同じ列で書き出します。</p><button type="button" class="primaryaction" id="exportApply">'+count+'件を書き出す</button><details class="import-fold export-list"><summary>書き出す内容</summary><ul class="import-list">'+groups.flatMap(g=>g.tasks.map(t=>"<li>"+esc(g.name+"｜"+itemOf(t))+"　完了 "+shortDate(t.doneOn)+"</li>")).join("")+'</ul></details><p class="note">元のExcelに完了日を書き写して取り込み直すと、ここから消えます。</p>'
    :'<p class="note">書き出すものはありません。DAYTONEで完了にしたタスクは、すべてExcelにも入っています。</p>');
  if(count)$("exportApply").onclick=async()=>{
    const name="現業ToDoリスト_完了分_"+day().replaceAll("-","")+".xlsx",file=new File([todoBook(groups)],name,{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
    // iPhone・iPadは共有の画面から「ファイルに保存」やメールへ。PCはそのまま保存する。
    if(matchMedia("(pointer:coarse)").matches&&navigator.canShare?.({files:[file]})){
      try{await navigator.share({files:[file]});modalMsg("書き出しました。");return}catch(error){if(error.name==="AbortError")return}
    }
    const url=URL.createObjectURL(file),link=document.createElement("a");link.href=url;link.download=name;document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);modalMsg("「"+name+"」を保存しました。");
  };
}
function importForm(){
  if(writing||mode!=="team"||!T.me())return;
  const last=T.team.lastImport;
  openModal("Excel",'<section class="excel-part"><h3>取り込む</h3><p class="note">'+(last?"前回："+new Date(last.imported_at).toLocaleString("ja-JP",{month:"numeric",day:"numeric",hour:"2-digit",minute:"2-digit",timeZone:"Asia/Tokyo"})+" "+esc(last.member_name)+"さん":"まだ取り込んでいません。")+'</p><label class="field">現業ToDoリスト（.xlsx）を選ぶ<input type="file" id="excelFile" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label><p class="note">選んだだけでは変わりません。次の画面で内容を確かめてから取り込みます。</p><div id="importPreview" aria-live="polite"></div></section><section class="team-section" id="exportBox"><h3>完了した分を書き出す</h3><p class="empty">確認中…</p></section>');
  exportForm();
  $("excelFile").onchange=async e=>{
    const file=e.target.files[0],box=$("importPreview");if(!file)return;
    box.innerHTML='<p class="empty">読み取り中…</p>';modalMsg("");
    try{
      const todo=await readTodo(file),former=new Set((await T.formerNames()).map(nameKey));
      const people=todo.people.map(name=>{
        const known=T.team.members.find(m=>m.excel_name===name)||T.team.members.find(m=>!m.excel_name&&nameKey(m.name)===nameKey(name));
        return {name,member:known?.id||null,skip:!known&&former.has(nameKey(name)),known:Boolean(known),left:!known&&former.has(nameKey(name))};
      });
      if($("importPreview")===box)await previewImport(box,todo,people);
    }catch(error){box.replaceChildren();modalMsg(error.message||"ファイルを読み取れませんでした。")}
    finally{e.target.value=""}
  };
}
async function previewImport(box,todo,people){
  const plain=()=>people.map(({name,member,skip})=>({name,member,skip}));
  const plan=await T.importExcel(todo,plain(),false,false);
  if(!box.isConnected)return;
  const unknown=people.filter(p=>!p.known),line=(label,n)=>n?"<dt>"+label+"</dt><dd>"+n+"件</dd>":"";
  const changes=plan.added+plan.added_done+plan.edited+plan.finished+plan.reopened;
  const fold=(title,list,text="")=>list.length?'<details class="import-fold"><summary>'+title+"（"+list.length+"件）</summary>"+(text?'<p class="note">'+text+"</p>":"")+nameList(list)+"</details>":"";
  box.innerHTML='<h3 class="task-title">'+esc(todo.people.length)+"人・"+todo.rows.length+"件を読みました</h3>"
    +(plan.older?'<p class="import-warn">前回取り込んだものより古いファイルのようです。最新版か確かめてください。</p>':"")
    +(unknown.length?'<div class="import-people"><p class="note">チームにいない担当者です。どうするか選んでください。</p>'+unknown.map(p=>'<label class="field">'+esc(p.name)+(p.left?"（チームから外した人）":"")+'<select data-person="'+esc(p.name)+'"><option value="new">新しく登録する（名前だけ）</option><option value="skip">取り込まない</option>'+T.team.members.filter(m=>!people.some(x=>x!==p&&x.member===m.id)).map(m=>'<option value="'+esc(m.id)+'">'+esc(m.name)+"さんと同じ人</option>").join("")+"</select></label>").join("")+"</div>":"")
    +'<dl class="facts import-counts">'+line("新しいタスク",plan.added)+line("内容・期限が変わった",plan.edited)+line("完了になる",plan.finished)+line("未完了に戻る",plan.reopened)+line("完了済みとして追加",plan.added_done)+line("変わらない",plan.same)+"</dl>"
    +(todo.warnings.length?fold("確認してほしい行",todo.warnings):"")
    +fold("ここでは完了・Excelは未記入",plan.only_here,"完了のままにします。Excelにも完了日を入れてください。")
    +fold("Excelからなくなったタスク",plan.missing,T.isAdmin()?"":"残しておきます。消せるのは管理者だけです。")
    +(plan.missing.length&&T.isAdmin()?'<label class="checkline"><input type="checkbox" id="importRemove">なくなった'+plan.missing.length+"件を、ここからも消す</label>":"")
    +'<button type="button" class="primaryaction" id="importApply">'+(plan.older?"古いファイルのまま取り込む":changes?"取り込む":"変更なしで取り込み済みにする")+"</button>";
  box.querySelectorAll("[data-person]").forEach(select=>{
    const person=people.find(p=>p.name===select.dataset.person);
    select.value=person.skip?"skip":person.member||"new";
    select.onchange=async()=>{
      person.skip=select.value==="skip";person.member=/^(new|skip)$/.test(select.value)?null:select.value;
      box.querySelectorAll("select,button").forEach(x=>x.disabled=true);
      try{await previewImport(box,todo,people)}catch(error){modalMsg(error.message);box.querySelectorAll("select").forEach(x=>x.disabled=false)}
    };
  });
  $("importApply").onclick=e=>run(e.target,()=>T.importExcel(todo,plain(),true,Boolean($("importRemove")?.checked)),async()=>{closeModal();await sync();if(!failure)stateMsg("Excelを取り込みました。チーム全員に反映されます。")});
}
function addTask(){if(mode==="team"&&(!T.signedIn()||!data.lists.length)){settings();return}openModal("タスク追加",'<form id="form"><label class="field">タスク名<input required maxlength="300" id="title" placeholder="例：パンフの修正確認"></label><label class="field">'+(mode==="team"?"だれのタスク？":"リスト")+'<select id="list">'+data.lists.map(l=>'<option value="'+esc(l.id)+'">'+esc(l.title)+'</option>').join("")+'</select></label><label class="field">期限<input type="date" id="due"></label><label class="field">見込み時間（分）<input id="duration" type="number" min="1" max="999" step="1" placeholder="15"></label><button class="primaryaction" type="submit">追加する</button></form>');$("due").value=day();if(mode==="team")$("list").value=viewing;$("form").onsubmit=async ev=>{ev.preventDefault();if(writing)return;const title=$("title").value.trim(),due=$("due").value,minutes=$("duration").value,list=$("list").value;if(!title){modalMsg("タスク名を入力してください。");return}const notes=minutes?"目安："+minutes+"分":"";writing=true;const submit=ev.target.querySelector("button");submit.disabled=true;try{await inflight;if(mode==="team"){await T.insertTask(list,{title,notes,due});viewing=list}else{const updated=[...data.tasks,{id:crypto.randomUUID(),title,notes,due,list}];saveDemoTasks(updated);data.tasks=updated}writing=false;closeModal();if(mode==="team")await sync();else render();if(!failure)stateMsg("タスクを追加しました。")}catch(e){modalMsg(e.message+" 反映状態を確認してから再度操作してください。")}finally{writing=false;submit.disabled=false}}}
async function complete(t){if(!t||writing||t.completed)return;writing=true;render();try{await inflight;if(mode==="team")await T.finishTask(t);else{const updated=data.tasks.map(x=>x===t?{...x,completed:new Date().toISOString()}:x);saveDemoTasks(updated);data.tasks=updated}writing=false;if(mode==="team")await sync();else render();if(!failure)stateMsg("完了しました。")}catch(e){writing=false;if(mode==="team")await sync();stateMsg(e.message);modalMsg(e.message)}finally{writing=false;render()}}
function docs(e=nextEvent(data.events,Date.now())){openModal("会議資料",e?'<h3>'+esc(e.title)+'</h3><p class="note">'+eventRow(e,Date.now())+"　"+esc(e.location)+'</p><div class="data-list">'+(e.attachments?.map(a=>'<p>'+safeLink(a.url,a.title)+'</p>').join("")||"この予定に添付資料はありません。")+'</div><div class="inline-links">'+safeLink(e.meet,"会議に参加")+safeLink(e.url,"Googleカレンダーで開く")+'</div>':'<p>資料を表示する予定がありません。</p>')}
function travelForm(e){if(!e)return;openModal("移動時間",'<p>'+esc(e.title)+'</p><p class="note">到着は予定の15分前として、出発時刻を計算します。地図の経路検索は行いません。</p><form id="tripForm"><label class="field">見込み移動時間（分）<input required id="trip" type="number" min="0" max="720" step="1"></label><button class="primaryaction">保存</button><button type="button" id="noTrip" class="secondary">移動なし</button></form>');$("trip").value=travel(e)??"";$("tripForm").onsubmit=ev=>{ev.preventDefault();localStorage.setItem(travelKey(e),String(Number($("trip").value)));closeModal();render()};$("noTrip").onclick=()=>{localStorage.setItem(travelKey(e),"off");closeModal();render()}}
document.addEventListener("click",ev=>{const opener=ev.target.closest("[data-open]");if(opener){openTask(opener.dataset.open);return}const loadRow=ev.target.closest("#allocation [data-member]");if(loadRow){showMember(loadRow.dataset.member);return}const focusButton=ev.target.closest("[data-task-focus]");if(focusButton){const task=data.tasks[Number(focusButton.dataset.taskFocus)];if(task){if($("dialog").open)closeModal();document.dispatchEvent(new CustomEvent("desktaskfocus",{detail:task.title}))}return}const tr=ev.target.closest("[data-travel]");if(tr)travelForm(data.events[Number(tr.dataset.travel)]);const t=ev.target.closest("[data-task]"),e=ev.target.closest("[data-event]");if(t)complete(data.tasks[Number(t.dataset.task)]);if(e)docs(data.events[Number(e.dataset.event)])});
$("sampleMode").onclick=()=>{
  if(writing||busy)return;
  stateMsg("");
  if(mode==="demo"&&!T.signedIn()){settings();return}
  changeMode(mode==="demo"?"team":"demo");if(mode==="team")sync();
};
$("teamBar").onclick=e=>{const button=e.target.closest("[data-member]");if(button)showMember(button.dataset.member)};
$("boardTabs").onclick=e=>{const button=e.target.closest("[data-board]");if(button){board=button.dataset.board;$("timeline").scrollTop=0;render()}};
$("connect").onclick=settings;$("importExcel").onclick=importForm;$("sync").onclick=()=>sync();$("allTasks").onclick=showTasks;$("add").onclick=addTask;
function tick(){if(day()!==displayDay){displayDay=day();if(mode==="demo")data=demoData();else sync()}render()}
render();if(T.configured&&!T.signedIn()&&T.readInvite(location.hash))joinForm();else sync();setInterval(()=>{if(!document.hidden)tick()},30000);setInterval(()=>{if(!document.hidden&&!writing)sync(true)},30000);
document.addEventListener("visibilitychange",()=>{if(!document.hidden){tick();sync(true)}});
