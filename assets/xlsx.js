/* Lecteur / écrivain XLSX minimal pour des feuilles TABULAIRES (valeurs) uniquement.
   Aucun CDN ni serveur. Open XML ; fichiers .xlsx non chiffrés.
   Les cellules de type texte sont conservées comme texte, y compris les zéros initiaux. */
(function(root){
"use strict";
const enc=new TextEncoder(),dec=new TextDecoder(),NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main",RS="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const xml=s=>{const d=new DOMParser().parseFromString(s,"application/xml");if(d.getElementsByTagName("parsererror").length)throw Error("XML invalide / ungültig");return d};
const all=(el,name)=>[...el.getElementsByTagNameNS("*",name)];
const textOf=el=>all(el,"t").map(x=>x.textContent).join("");
const pathOf=(base,path)=>{const p=path.startsWith("/")?path.slice(1):base+"/"+path;const a=[];for(const part of p.split("/")){if(part==="..")a.pop();else if(part&&part!==".")a.push(part)}return a.join("/")};
async function unzip(buffer){
 const b=new Uint8Array(buffer),d=new DataView(b.buffer,b.byteOffset,b.byteLength);let e=-1;
 for(let i=b.length-22;i>=Math.max(0,b.length-65557);i--)if(d.getUint32(i,true)===0x06054b50){e=i;break}
 if(e<0)throw Error("Fichier XLSX invalide ou chiffré / ungültige oder verschlüsselte XLSX-Datei");
 const n=d.getUint16(e+10,true),out=new Map();let p=d.getUint32(e+16,true),total=0;
 for(let k=0;k<n;k++){
  if(p+46>b.length||d.getUint32(p,true)!==0x02014b50)throw Error("ZIP invalide");
  const flags=d.getUint16(p+8,true),method=d.getUint16(p+10,true),size=d.getUint32(p+20,true),unpacked=d.getUint32(p+24,true),nl=d.getUint16(p+28,true),xl=d.getUint16(p+30,true),cl=d.getUint16(p+32,true),offset=d.getUint32(p+42,true),name=dec.decode(b.subarray(p+46,p+46+nl));
  p+=46+nl+xl+cl;
  if(flags&1)throw Error("XLSX chiffré / verschlüsselt");
  if(!name.endsWith(".xml")&&!name.endsWith(".rels"))continue;
  total+=unpacked;if(total>150*1024*1024)throw Error("Classeur trop volumineux / Datei zu gross");
  if(offset+30>b.length||d.getUint32(offset,true)!==0x04034b50)throw Error("ZIP invalide");
  const start=offset+30+d.getUint16(offset+26,true)+d.getUint16(offset+28,true);
  if(start+size>b.length)throw Error("ZIP tronqué / unvollständig");
  const bytes=b.subarray(start,start+size);
  if(method===0)out.set(name,dec.decode(bytes));
  else if(method===8){
   if(!globalThis.DecompressionStream)throw Error("Navigateur trop ancien : utilisez Chrome, Edge ou Firefox récent.");
   const stream=new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
   out.set(name,await new Response(stream).text());
  }else throw Error("Compression ZIP non prise en charge");
 }
 return out;
}
function colIndex(addr){let v=0;for(const c of addr.match(/^[A-Z]+/i)?.[0]||"A")v=v*26+c.toUpperCase().charCodeAt(0)-64;return v-1}
async function read(buffer){
 const z=await unzip(buffer),get=n=>{if(!z.has(n))throw Error("XLSX : fichier manquant / Datei fehlt : "+n);return xml(z.get(n))};
 const wb=get("xl/workbook.xml"),rels=get("xl/_rels/workbook.xml.rels"),links=new Map(all(rels,"Relationship").map(r=>[r.getAttribute("Id"),r.getAttribute("Target")]));
 const ss=z.has("xl/sharedStrings.xml")?all(get("xl/sharedStrings.xml"),"si").map(textOf):[];
 const result=Object.create(null);
 for(const sheet of all(wb,"sheet")){
  const target=links.get(sheet.getAttributeNS(RS,"id")||sheet.getAttribute("r:id"));if(!target)throw Error("Feuille sans référence");
  const rows=all(get(pathOf("xl",target)),"row"),values=[];
  for(const row of rows){
   const a=[];let next=0;
   for(const c of all(row,"c")){
    const idx=c.hasAttribute("r")?colIndex(c.getAttribute("r")):next;next=idx+1;
    const type=c.getAttribute("t"),v=all(c,"v")[0]?.textContent??"";
    if(type==="inlineStr")a[idx]=textOf(c);
    else if(type==="s")a[idx]=ss[Number(v)]??"";
    else if(type==="b")a[idx]=v==="1"?"TRUE":"FALSE";
    else if(type==="e")throw Error("Cellule Excel en erreur / fehlerhafte Zelle: "+sheet.getAttribute("name")+"!"+c.getAttribute("r"));
    else {if(all(c,"f").length&&!all(c,"v").length)throw Error("Formule sans valeur calculée / Formel ohne Ergebnis");a[idx]=v}
   }
   if(a.some(x=>x!==undefined&&x!==""))values.push(a);
  }
  const headers=(values.shift()||[]).map(x=>(x??"").trim());
  if(new Set(headers.filter(Boolean)).size!==headers.filter(Boolean).length)throw Error("Colonnes en double / doppelte Spalten: "+sheet.getAttribute("name"));
  result[sheet.getAttribute("name")]={headers,rows:values.map(a=>Object.fromEntries(headers.flatMap((h,i)=>h?[[h,a[i]??""]]:[])))};
 }
 return result;
}
const esc=s=>String(s??"").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const col=n=>{let s="";for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s};
const crcTable=Uint32Array.from({length:256},(_,i)=>{let c=i;for(let j=0;j<8;j++)c=(c&1?0xedb88320:0)^(c>>>1);return c>>>0});
const crc=b=>{let c=0xffffffff;for(const v of b)c=crcTable[(c^v)&255]^(c>>>8);return(c^0xffffffff)>>>0};
function zip(entries){
 const parts=[],central=[];let offset=0,cs=0;
 for(const [name,data] of Object.entries(entries)){
  const n=enc.encode(name),b=enc.encode(data),check=crc(b),h=new Uint8Array(30+n.length),hd=new DataView(h.buffer);
  hd.setUint32(0,0x04034b50,true);hd.setUint16(4,20,true);hd.setUint16(6,0x800,true);hd.setUint32(14,check,true);hd.setUint32(18,b.length,true);hd.setUint32(22,b.length,true);hd.setUint16(26,n.length,true);h.set(n,30);parts.push(h,b);
  const c=new Uint8Array(46+n.length),cd=new DataView(c.buffer);cd.setUint32(0,0x02014b50,true);cd.setUint16(4,20,true);cd.setUint16(6,20,true);cd.setUint16(8,0x800,true);cd.setUint32(16,check,true);cd.setUint32(20,b.length,true);cd.setUint32(24,b.length,true);cd.setUint16(28,n.length,true);cd.setUint32(42,offset,true);c.set(n,46);central.push(c);offset+=h.length+b.length;cs+=c.length;
 }
 const e=new Uint8Array(22),ed=new DataView(e.buffer);ed.setUint32(0,0x06054b50,true);ed.setUint16(8,central.length,true);ed.setUint16(10,central.length,true);ed.setUint32(12,cs,true);ed.setUint32(16,offset,true);
 return new Blob([...parts,...central,e],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
function write(sheets){
 // Chaque feuille : {name, headers, rows}, rows = tableaux de valeurs ou objets.
 const types='http://schemas.openxmlformats.org/package/2006/content-types',rns='http://schemas.openxmlformats.org/package/2006/relationships';
 const e={};const head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
 e["[Content_Types].xml"]=head+'<Types xmlns="'+types+'"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+sheets.map((_,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join("")+'</Types>';
 e["_rels/.rels"]=head+'<Relationships xmlns="'+rns+'"><Relationship Id="rId1" Type="'+RS+'/officeDocument" Target="xl/workbook.xml"/></Relationships>';
 e["xl/workbook.xml"]=head+'<workbook xmlns="'+NS+'" xmlns:r="'+RS+'"><sheets>'+sheets.map((s,i)=>'<sheet name="'+esc(s.name.slice(0,31))+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join("")+'</sheets></workbook>';
 e["xl/_rels/workbook.xml.rels"]=head+'<Relationships xmlns="'+rns+'">'+sheets.map((_,i)=>'<Relationship Id="rId'+(i+1)+'" Type="'+RS+'/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join("")+'</Relationships>';
 sheets.forEach((s,i)=>{
  const rows=[s.headers,...s.rows.map(r=>Array.isArray(r)?r:s.headers.map(h=>r[h]))];
  e["xl/worksheets/sheet"+(i+1)+".xml"]=head+'<worksheet xmlns="'+NS+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+s.headers.map((h,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+Math.max(18,Math.min(55,h.length+5))+'" customWidth="1"/>').join("")+'</cols><sheetData>'+rows.map((r,k)=>'<row r="'+(k+1)+'">'+r.map((v,j)=>'<c r="'+col(j)+(k+1)+'" t="inlineStr"><is><t xml:space="preserve">'+esc(v)+'</t></is></c>').join("")+'</row>').join("")+'</sheetData><autoFilter ref="A1:'+col(Math.max(0,s.headers.length-1))+rows.length+'"/></worksheet>';
 });
 return zip(e);
}
root.Xlsx={read,write};
})(typeof window!=="undefined"?window:globalThis);
