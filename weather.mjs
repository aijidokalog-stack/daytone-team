import {day} from "./model.mjs";
import {regions} from "./regions.mjs";
import {defaultArea} from "./weather-config.mjs";

const $=id=>document.getElementById(id);
const key="team-desk-weather-area";
// 十勝と奄美の予報は、隣の予報区のファイルにまとめて掲載されている。
const sharedFile={"014030":"014100","460040":"460100"};
const areas=new Map(regions.flatMap(([office,officeName,list])=>list.map(([code,name])=>[code,{code,name,office,label:labelFor(officeName,name)}])));
let memory="", generation=0, fetchedAt=0, fetchedDay="";

function labelFor(officeName,name){
  if(name.startsWith("本島"))return "沖縄"+name;
  // 「南部」「内陸」などは、それだけではどこか分からないので県名を付ける。
  return /^[東西南北中]|内陸|沿岸/.test(name)&&!/地方$/.test(name) ? officeName.replace(/[都府県]$/,"")+name : name;
}
function selected(){
  let saved="";
  try{saved=localStorage.getItem(key)||""}catch{}
  return areas.get(saved)||areas.get(memory)||areas.get(defaultArea)||null;
}
function summary(text){
  return text.startsWith("晴")?"晴れ":text.startsWith("くもり")?"くもり":/^(雨か雪|雪か雨)/.test(text)?text.slice(0,3):/^[雨雪]/.test(text)?text[0]:text.slice(0,5);
}
function show(area,text,detail){
  const link=$("weather");
  link.textContent=text;link.title=detail;
  link.setAttribute("aria-label",text+"。"+detail);
  if(area){
    link.href="https://www.jma.go.jp/bosai/forecast/#area_type=offices&area_code="+area.office;
    link.target="_blank";
  }else{link.href="#";link.removeAttribute("target")}
}
async function refreshWeather(){
  const area=selected(), mine=++generation;
  if(!area){show(null,"天気の地域を選ぶ","外観の画面で地域を選べます");return}
  try{
    const file=sharedFile[area.office]||area.office;
    const response=await fetch("https://www.jma.go.jp/bosai/forecast/data/forecast/"+file+".json",{signal:AbortSignal.timeout(10000)});
    if(!response.ok)throw Error();
    const series=(await response.json())[0].timeSeries[0];
    if(mine!==generation)return;
    const index=series.timeDefines.findIndex(time=>day(time)===day());
    const text=series.areas.find(a=>a.area.code===area.code)?.weathers?.[index]?.replace(/\s+/g,"");
    if(!text)throw Error();
    show(area,area.label+"　"+summary(text),"気象庁予報 · "+text);
    fetchedAt=Date.now();fetchedDay=day();
  }catch{
    if(mine!==generation)return;
    fetchedAt=0;show(area,area.label+"の天気 ↗","気象庁で予報を確認");
  }
}
function fillAreas(office,code){
  const list=regions.find(r=>r[0]===office)?.[2]||[];
  $("weatherArea").replaceChildren(...list.map(([value,name])=>new Option(name,value)));
  $("weatherArea").disabled=!list.length;
  if(code)$("weatherArea").value=code;
}
function syncForm(){
  const area=selected();
  $("weatherOffice").value=area?.office||"";
  fillAreas(area?.office,area?.code);
}
function save(){
  const code=$("weatherArea").value;
  if(!areas.has(code))return;
  memory=code;
  try{localStorage.setItem(key,code)}catch{}
  show(areas.get(code),areas.get(code).label+"　取得中","気象庁で予報を確認");
  refreshWeather();
}
$("weatherOffice").replaceChildren(new Option("選択してください",""),...regions.map(([code,name])=>new Option(name,code)));
$("weatherOffice").options[0].disabled=true;
$("weatherOffice").onchange=e=>{fillAreas(e.target.value);save()};
$("weatherArea").onchange=save;
$("appearance").addEventListener("click",syncForm);
$("weather").addEventListener("click",e=>{
  if(selected())return;
  e.preventDefault();$("appearance").click();$("weatherOffice").focus();
});
syncForm();refreshWeather();
const refreshIfOld=()=>{if(!document.hidden&&selected()&&(Date.now()-fetchedAt>3600000||fetchedDay!==day()))refreshWeather()};
setInterval(refreshIfOld,300000);
document.addEventListener("visibilitychange",refreshIfOld);
