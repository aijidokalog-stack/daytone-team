// 現業ToDoリスト（.xlsx）を端末の中で読む。ファイルそのものは送らず、読み取った行だけを使う。
import {DAY,day} from "./model.mjs";

async function openZip(file){
  const buffer=await file.arrayBuffer(), view=new DataView(buffer), bytes=new Uint8Array(buffer), text=new TextDecoder();
  if(bytes[0]===0xD0&&bytes[1]===0xCF)throw Error("古い形式（.xls）か、パスワード付きのファイルです。パスワードなしの .xlsx で保存してから選んでください。");
  let end=buffer.byteLength-22;
  while(end>=0&&view.getUint32(end,true)!==0x06054b50)end--;
  if(end<0)throw Error("Excelファイル（.xlsx）ではないようです。");
  const entries=new Map();
  let at=view.getUint32(end+16,true);
  for(let i=view.getUint16(end+10,true);i>0;i--){
    const nameSize=view.getUint16(at+28,true);
    entries.set(text.decode(bytes.subarray(at+46,at+46+nameSize)),{method:view.getUint16(at+10,true),size:view.getUint32(at+20,true),full:view.getUint32(at+24,true),start:view.getUint32(at+42,true)});
    at+=46+nameSize+view.getUint16(at+30,true)+view.getUint16(at+32,true);
  }
  return async name=>{
    const e=entries.get(name);
    if(!e)return null;
    if(e.full>80e6)throw Error("ファイルが大きすぎます。");
    const start=e.start+30+view.getUint16(e.start+26,true)+view.getUint16(e.start+28,true), data=bytes.subarray(start,start+e.size);
    if(e.method&&!("DecompressionStream" in window))throw Error("このブラウザでは読めません。iPhoneやiPadを最新のiOSに更新してください。");
    const xml=e.method?await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).text():text.decode(data);
    return new DOMParser().parseFromString(xml,"application/xml");
  };
}
const all=(node,tag)=>node?[...node.getElementsByTagNameNS("*",tag)]:[];
const child=(node,tag)=>node?[...node.children].find(c=>c.localName===tag):null;
const isOn=node=>Boolean(node)&&!/^(0|false)$/.test(node.getAttribute("val")||"1");
// ふりがな（rPh）と、取り消し線を引いた部分は読まない。
const richText=node=>[...node.children].map(c=>c.localName==="t"?c.textContent:c.localName==="r"&&!isOn(child(child(c,"rPr"),"strike"))?child(c,"t")?.textContent||"":"").join("");
const columnOf=ref=>[...ref.replace(/\d+$/,"")].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);

async function readSheets(file){
  const read=await openZip(file), book=await read("xl/workbook.xml");
  if(!book)throw Error("Excelファイル（.xlsx）ではないようです。");
  const targets=new Map(all(await read("xl/_rels/workbook.xml.rels"),"Relationship").map(r=>[r.getAttribute("Id"),r.getAttribute("Target")]));
  const strings=all(await read("xl/sharedStrings.xml"),"si").map(richText);
  const styles=await read("xl/styles.xml"), fonts=all(all(styles,"fonts")[0],"font").map(f=>isOn(child(f,"strike")));
  const struck=all(all(styles,"cellXfs")[0],"xf").map(x=>fonts[Number(x.getAttribute("fontId"))]||false);
  const epoch=/^(1|true)$/.test(all(book,"workbookPr")[0]?.getAttribute("date1904")||"")?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
  const modified=all(await read("docProps/core.xml"),"modified")[0]?.textContent||"";
  if(all(book,"sheet")[0]?.getAttribute("name")==="完了分")throw Error("これは、DAYTONEから書き出した完了分のファイルです。元の現業ToDoリストを選んでください。");
  const sheets=[];
  for(const sheet of all(book,"sheet")){
    const id=[...sheet.attributes].find(a=>a.localName==="id"&&a.name!=="sheetId")?.value, target=targets.get(id)||"";
    const xml=await read(target.startsWith("/")?target.slice(1):"xl/"+target);
    if(!xml)continue;
    let last=0;
    sheets.push(all(xml,"row").map(row=>{
      const number=Number(row.getAttribute("r"))||last+1, cells=new Map();last=number;
      let column=0;
      for(const c of row.children){
        if(c.localName!=="c")continue;
        column=c.getAttribute("r")?columnOf(c.getAttribute("r")):column+1;
        const type=c.getAttribute("t"), raw=child(c,"v")?.textContent;
        let value=type==="s"?strings[Number(raw)]:type==="inlineStr"?richText(child(c,"is")):type==="e"?"":raw;
        if(value===undefined||value==="")continue;
        if(!type||type==="n")value=Number(value);
        const crossed=Boolean(struck[Number(c.getAttribute("s"))]);
        cells.set(column,{value,crossed});
      }
      return {number,cells};
    }));
  }
  return {sheets,epoch,modified:Number.isNaN(Date.parse(modified))?null:new Date(modified).toISOString()};
}

const pad=n=>String(n).padStart(2,"0");
const realDate=(y,m,d)=>{const t=new Date(Date.UTC(y,m-1,d));return t.getUTCMonth()===m-1&&t.getUTCDate()===d&&y>2000&&y<2100?y+"-"+pad(m)+"-"+pad(d):""};
function toDate(value,epoch){
  if(typeof value==="number"){const t=new Date(epoch+Math.floor(value)*DAY);return realDate(t.getUTCFullYear(),t.getUTCMonth()+1,t.getUTCDate())}
  const text=String(value).normalize("NFKC").trim();
  // 「2026/12/18」のほか、区切りが抜けた「202612/18」も読む。
  let m=text.match(/^(20\d\d)\s*[\/.\-年]?\s*(\d{1,2})\s*[\/.\-月]\s*(\d{1,2})日?$/);
  if(m)return realDate(+m[1],+m[2],+m[3]);
  m=text.match(/^(\d{1,2})\s*[\/月]\s*(\d{1,2})日?$/);
  if(!m)return "";
  // 年がないときは、今日に一番近い年にする。
  const now=Date.parse(day()+"T00:00:00Z"), year=Number(day().slice(0,4));
  return [year-1,year,year+1].map(y=>realDate(y,+m[1],+m[2])).filter(Boolean).sort((a,b)=>Math.abs(Date.parse(a)-now)-Math.abs(Date.parse(b)-now))[0]||"";
}
export const plainName=name=>{const n=name.normalize("NFKC").replace(/\s+/g,"");return n.replace(/(?:さん|くん|君|様|S)$/,"")||n};
export const nameKey=name=>plainName(name).replace(/[()]/g,"");
const keyOf=text=>text.normalize("NFKC").toLowerCase().replace(/\s+/g,"");
const heads={person:"担当",item:"項目",detail:"備考",progress:"進捗状況",due:"予定日",done:"完了日"};

export async function readTodo(file){
  const {sheets,epoch,modified}=await readSheets(file);
  let found=null;
  for(const rows of sheets){
    for(const row of rows.slice(0,30)){
      const at={};
      for(const [column,{value}] of row.cells)for(const key in heads)if(String(value).replace(/\s/g,"")===heads[key])at[key]??=column;
      if(at.person&&at.item&&at.due&&at.done){found={rows,at,head:row.number};break}
    }
    if(found)break;
  }
  if(!found)throw Error("「担当・項目・予定日・完了日」の見出しが見つかりません。現業ToDoリストのファイルか確認してください。");
  const {rows,at,head}=found, tasks=[], people=[], warnings=[];
  let person="", current=null;
  for(const row of rows){
    if(row.number<=head)continue;
    const cell=key=>{const c=at[key]&&row.cells.get(at[key]);return c&&!c.crossed?c.value:undefined};
    const text=key=>cell(key)===undefined?"":String(cell(key)).trim();
    const crossedItem=row.cells.get(at.item)?.crossed;
    if(text("person")){person=plainName(text("person"));current=null;if(!people.includes(person))people.push(person)}
    let item=text("item");const detail=text("detail"), progress=text("progress"), dueCell=cell("due"), doneCell=cell("done");
    if(crossedItem){warnings.push(row.number+"行目：取り消し線があるため、取り込みません。");current=null;continue}
    if(!item&&!detail&&!progress&&dueCell===undefined&&doneCell===undefined)continue;
    if(!person){warnings.push(row.number+"行目：担当者が分からないため、取り込みません。");continue}
    if(!item){
      if(dueCell===undefined&&doneCell===undefined){
        // 日付のない行は、すぐ上のタスクの備考・進捗の続き。
        if(!current){warnings.push(row.number+"行目：項目名がないため、取り込みません。");continue}
        if(detail)current.detail+=(current.detail?"\n":"")+detail;
        if(progress)current.progress+=(current.progress?"\n":"")+progress;
        continue;
      }
      item=current?.item||detail;
      if(!item){warnings.push(row.number+"行目：項目名がないため、取り込みません。");continue}
    }
    const due=dueCell===undefined?"":toDate(dueCell,epoch), doneOn=doneCell===undefined?"":toDate(doneCell,epoch);
    if(dueCell!==undefined&&!due)warnings.push(row.number+"行目「"+item+"」：予定日「"+dueCell+"」を日付として読めません。期限なしにします。");
    if(doneCell!==undefined&&!doneOn)warnings.push(row.number+"行目「"+item+"」：完了日「"+doneCell+"」を日付として読めません。今日の完了にします。");
    else if(typeof doneCell==="string")warnings.push(row.number+"行目「"+item+"」：完了日「"+doneCell+"」は "+doneOn.replaceAll("-","/")+" と読みました。");
    if(typeof dueCell==="string"&&due)warnings.push(row.number+"行目「"+item+"」：予定日「"+dueCell+"」は "+due.replaceAll("-","/")+" と読みました。");
    current={person,item,detail,progress,due,done:doneCell!==undefined,doneOn};tasks.push(current);
  }
  if(!tasks.length)throw Error("タスクの行が見つかりませんでした。");
  const count=new Map();
  for(const t of tasks){const k=t.person+"\n"+keyOf(t.item);count.set(k,(count.get(k)||0)+1)}
  return {people:people.filter(p=>tasks.some(t=>t.person===p)),warnings,modified,rows:tasks.map(t=>{
    // 同じ項目名が並ぶときは、備考を付けて見分けられるようにする。
    const note=t.detail.replace(/\s+/g," "), many=count.get(t.person+"\n"+keyOf(t.item))>1&&note;
    return {person:t.person,title:(t.item.replace(/\s+/g," ")+(many?"（"+(note.length>40?note.slice(0,40)+"…":note)+"）":"")).slice(0,300),item_key:keyOf(t.item),detail_key:keyOf(t.detail),detail:t.detail,progress:t.progress,due:t.due||null,done:t.done,done_on:t.doneOn||null};
  })};
}
