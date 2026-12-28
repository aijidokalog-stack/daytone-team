// DAYTONEで完了にした分を、現業ToDoリストと同じ形の .xlsx にする。端末の中だけで作る。
const DAYMS=86400000;
const xml=s=>String(s??"").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const serial=d=>Math.round((Date.parse(d+"T00:00:00Z")-Date.UTC(1899,11,30))/DAYMS);
const table=Uint32Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xedb88320^n>>>1:n>>>1;return n>>>0});
const crc=b=>{let c=0xffffffff;for(const x of b)c=table[(c^x)&255]^c>>>8;return(c^0xffffffff)>>>0};
// 圧縮なしのZIP。
function zip(files){
  const text=new TextEncoder(),parts=[],index=[];let at=0;
  for(const [name,body] of files){
    const n=text.encode(name),b=text.encode(body),sum=crc(b);
    const head=(size,sig)=>{const h=new DataView(new ArrayBuffer(size));h.setUint32(0,sig,true);return h};
    const fill=(h,o)=>{h.setUint16(o,20,true);h.setUint16(o+2,0x800,true);h.setUint16(o+8,0x21,true);h.setUint32(o+10,sum,true);h.setUint32(o+14,b.length,true);h.setUint32(o+18,b.length,true);h.setUint16(o+22,n.length,true)};
    const local=head(30,0x04034b50);fill(local,4);
    const central=head(46,0x02014b50);central.setUint16(4,20,true);fill(central,6);central.setUint32(42,at,true);
    parts.push(local,n,b);index.push(central,n);at+=30+n.length+b.length;
  }
  const size=index.reduce((s,x)=>s+x.byteLength,0),end=new DataView(new ArrayBuffer(22));
  end.setUint32(0,0x06054b50,true);end.setUint16(8,files.length,true);end.setUint16(10,files.length,true);end.setUint32(12,size,true);end.setUint32(16,at,true);
  return new Blob([...parts,...index,end],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
// 項目が同じで備考を付けて見分けていたものは、元の項目名に戻す。
export function itemOf(t){
  const note=(t.detail||"").replace(/\s+/g," "),tail=note?"（"+(note.length>40?note.slice(0,40)+"…":note)+"）":"";
  return tail&&t.title.endsWith(tail)&&t.title.length>tail.length?t.title.slice(0,-tail.length):t.title;
}
// groups: [{name, tasks:[{title,detail,progress,due,doneOn}]}]
export function todoBook(groups){
  const rows=[],row=(cells,ht="")=>{const r=rows.length+1;rows.push('<row r="'+r+'"'+(ht?' ht="'+ht+'" customHeight="1"':"")+">"+cells.map((c,i)=>c?c("ABCDEFGH"[i]+r,r):"").join("")+"</row>")};
  const s=(v,style)=>ref=>v?'<c r="'+ref+'" s="'+style+'" t="inlineStr"><is><t xml:space="preserve">'+xml(v)+"</t></is></c>":'<c r="'+ref+'" s="'+style+'"/>';
  const d=v=>ref=>v?'<c r="'+ref+'" s="5"><v>'+serial(v)+"</v></c>":'<c r="'+ref+'" s="5"/>';
  const show=(ref,r)=>'<c r="'+ref+'" s="0" t="str"><f>IF(F'+r+'="","表示",IF(ISNUMBER(F'+r+'),IF(TODAY()-F'+r+'&gt;=14,"非表示","表示"),"表示"))</f><v>表示</v></c>';
  row([s("現業ToDoリスト",1),null,null,null,s("",2),s("：完了",0)],29.45);
  row([s("概要",3),s("",3),s("",3),s("",3),s("日程",3),s("",3)],18);
  row([..."担当 項目 備考 進捗状況 予定日 完了日".split(" ").map(x=>s(x,3)),null,s("表示判定",0)],18);
  for(const g of groups){
    row([s(g.name,4),s("",3),s("",3),s("",3),d(""),d(""),null,show],18);
    for(const t of g.tasks)row([s("",4),s(itemOf(t),3),s(t.detail,3),s(t.progress,3),d(t.due),d(t.doneOn),null,show]);
  }
  const last=rows.length,head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',main="http://schemas.openxmlformats.org/spreadsheetml/2006/main",rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships",pack="http://schemas.openxmlformats.org/package/2006/";
  const font=(size,bold)=>"<font>"+(bold?"<b/>":"")+'<sz val="'+size+'"/><name val="Yu Gothic"/><family val="3"/><charset val="128"/></font>',side=n=>"<"+n+' style="thin"><color auto="1"/></'+n+">";
  const xf=(fmt,f,fill,border,align="")=>'<xf numFmtId="'+fmt+'" fontId="'+f+'" fillId="'+fill+'" borderId="'+border+'" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"'+(align?' applyAlignment="1">'+align+"</xf>":"/>");
  const wrap='<alignment vertical="center" wrapText="1"/>',left='<alignment horizontal="left" vertical="center"/>';
  return zip([
    ["[Content_Types].xml",head+'<Types xmlns="'+pack+'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
    ["_rels/.rels",head+'<Relationships xmlns="'+pack+'relationships"><Relationship Id="rId1" Type="'+rel+'/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ["xl/workbook.xml",head+'<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets><sheet name="完了分" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">完了分!$A$3:$H$'+last+'</definedName></definedNames><calcPr fullCalcOnLoad="1"/></workbook>'],
    ["xl/_rels/workbook.xml.rels",head+'<Relationships xmlns="'+pack+'relationships"><Relationship Id="rId1" Type="'+rel+'/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+rel+'/styles" Target="styles.xml"/></Relationships>'],
    ["xl/styles.xml",head+'<styleSheet xmlns="'+main+'"><fonts count="3">'+font(11)+font(16)+font(11,true)+'</fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFBFBFBF"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'+["left","right","top","bottom"].map(side).join("")+'<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6">'+[xf(0,0,0,0),xf(0,1,0,0,left),xf(0,0,2,0),xf(0,0,0,1,wrap),xf(0,2,0,1,left),xf(14,0,0,1,left)].join("")+'</cellXfs><cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFBFBFBF"/></patternFill></fill></dxf></dxfs></styleSheet>'],
    ["xl/worksheets/sheet1.xml",head+'<worksheet xmlns="'+main+'"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:H'+last+'"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="1" width="10.1" customWidth="1"/><col min="2" max="2" width="49.4" customWidth="1"/><col min="3" max="4" width="48.9" customWidth="1"/><col min="5" max="6" width="15.1" customWidth="1"/><col min="7" max="7" width="8.6" hidden="1" customWidth="1"/><col min="8" max="8" width="21.4" customWidth="1"/></cols><sheetData>'+rows.join("")+'</sheetData><autoFilter ref="A3:H'+last+'"/><mergeCells count="2"><mergeCell ref="A2:C2"/><mergeCell ref="E2:F2"/></mergeCells><conditionalFormatting sqref="A4:F'+last+'"><cfRule type="expression" dxfId="0" priority="1"><formula>$F4&lt;&gt;""</formula></cfRule></conditionalFormatting><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="8" orientation="landscape" fitToHeight="0"/></worksheet>']
  ]);
}
