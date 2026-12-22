/* Logique indépendante de l'interface, testable avec Node.js. */
(function(root){
"use strict";
const RUB_ID="ID Rubrik/Rubrique/Rubrica";
const AC=["rub_FR","gp_FR","pc_FR","Manquements possibles","Proposition de mesure","rub_DE","gp_DE","pc_DE","Mögliche Mängel","Vorschlag Massnahme",RUB_ID];
const A8=["catégorie","chapitre","sous_chapitre","Manquement","item","Réduction/mesure"];
const MAP=["acontrol","annexe8"];
const val=v=>String(v??"");
const clean=v=>val(v).trim();
const norm=v=>val(v).normalize("NFD").replace(/[\u0300-\u036f]/g,"").toLocaleLowerCase().replace(/\s+/g," ").trim();
const short=v=>clean(v).split(/\s+/)[0]||"";
const uniq=a=>[...new Set(a.filter(x=>clean(x)!==""))];
const exact=(rows,filters)=>rows.filter(r=>Object.entries(filters).every(([k,v])=>!v||r[k]===v));
const keys=l=>["rub_"+l,"gp_"+l,"pc_"+l,...(l==="FR"?["Manquements possibles","Proposition de mesure"]:["Mögliche Mängel","Vorschlag Massnahme"])];
function tab(headers,rows){return{headers,rows}}
function validateYear(sheets){
 const req={Acontrol:AC,Annexe8_FR:A8,Annexe8_DE:A8,Correspondances:MAP};
 for(const [n,cols] of Object.entries(req)){
  if(!sheets[n])throw Error("Feuille manquante / Fehlendes Blatt: "+n);
  const absent=cols.filter(c=>!sheets[n].headers.includes(c));
  if(absent.length)throw Error(n+" — colonnes manquantes / fehlende Spalten: "+absent.join(", "));
 }
 const convert=n=>sheets[n].rows.map(r=>Object.fromEntries(sheets[n].headers.filter(Boolean).map(k=>[k,val(r[k])])));
 const ac=convert("Acontrol"),fr=convert("Annexe8_FR"),de=convert("Annexe8_DE"),map=convert("Correspondances");
 if(!ac.length||!fr.length||!de.length)throw Error("Acontrol / Annexe8 : feuille vide / leeres Blatt");
 if(ac.some(r=>!clean(r[RUB_ID])||!clean(r.rub_FR)||!clean(r.rub_DE)))throw Error("Acontrol : identifiant ou rubrique vide / fehlende Rubrik-ID oder Rubrik");
 // Les lignes contenant une règle ou une mesure sans manquement explicite sont valides.
 for(const rows of [fr,de])if(rows.some(r=>!clean(r["catégorie"])||!clean(r.chapitre)))throw Error("Annexe8 : catégorie ou chapitre vide / fehlende Kategorie oder Kapitel");
 const ids=new Set(ac.map(r=>clean(r[RUB_ID]))),valid8=new Set([...fr,...de].flatMap(r=>[short(r.chapitre),short(r.sous_chapitre)])),warnings=[];
 const unknown=uniq(map.map(r=>clean(r.acontrol)).filter(x=>x&&!ids.has(x))), unknown8=uniq(map.map(r=>clean(r.annexe8)).filter(x=>x&&!valid8.has(x)));
 if(unknown.length)warnings.push("Acontrol ID: "+unknown.join(", "));
 if(unknown8.length)warnings.push("Annexe 8 ID: "+unknown8.join(", "));
 return {ac,a8:{FR:fr,DE:de},map:map.map(r=>({acontrol:clean(r.acontrol),annexe8:clean(r.annexe8)})),warnings,headers:{FR:sheets.Annexe8_FR.headers.filter(Boolean),DE:sheets.Annexe8_DE.headers.filter(Boolean)}};
}
function forward(data,lang,rub){
 const ids=new Set(data.ac.filter(r=>r["rub_"+lang]===rub).map(r=>clean(r[RUB_ID])));
 const targets=new Set(data.map.filter(r=>ids.has(r.acontrol)&&r.annexe8).map(r=>r.annexe8));
 return data.a8[lang].filter(r=>targets.has(short(r.chapitre))||targets.has(short(r.sous_chapitre)));
}
function reverse(data,lang,filters){
 const {chapitre,sous_chapitre}=filters;
 const a8=data.a8[lang];
 if(!chapitre&&!sous_chapitre)return{rows:[],level:""};
 let selected;
 if(sous_chapitre){
  selected=uniq(exact(a8,{"catégorie":filters["catégorie"],chapitre,sous_chapitre}).map(r=>r.chapitre)).map(short);
  const code=short(sous_chapitre);
  let matches=data.map.filter(r=>r.annexe8===code&&r.acontrol);
  if(matches.length)return resolve(matches,"sub");
  matches=data.map.filter(r=>selected.includes(r.annexe8)&&r.acontrol);
  return resolve(matches,"parent");
 }
 const code=short(chapitre);
 return resolve(data.map.filter(r=>r.acontrol&&(r.annexe8===code||r.annexe8.startsWith(code+"."))),"chapter");
 function resolve(matches,level){
  const ids=new Set(matches.map(r=>r.acontrol));
  return{rows:data.ac.filter(r=>ids.has(clean(r[RUB_ID]))),level,ids:[...ids]};
 }
}
const statuses=["new","del","diff"],levels=["rub","gp","pc"];
const diffKeys=statuses.flatMap(s=>levels.map(l=>s+"_"+l));
function diffHeaders(id,labels,older,newer){
 const [status,level]=id.split("_"),i=levels.indexOf(level);
 return status==="diff"?[labels[i],String(newer),String(older)]:labels.slice(0,i+1);
}
function readDiff(sheets,lang,older,newer,labels){
 const result={};
 for(const id of diffKeys){
  const s=sheets[lang+"_"+id],h=diffHeaders(id,labels,older,newer);
  if(!s)throw Error("Feuille manquante / Fehlendes Blatt: "+lang+"_"+id);
  if(s.headers.length!==h.length)throw Error(lang+"_"+id+": "+s.headers.length+" ≠ "+h.length);
  result[id]={headers:h,rows:s.rows.map(r=>Object.fromEntries(h.map((x,i)=>[x,val(r[s.headers[i]])])))};
 }
 return result;
}
// Comparaison automatique indicative. Les clés optionnelles rub_key/gp_key/pc_key
// priment sur les codes. Les archives issues de R sont privilégiées si présentes.
const stableRub=r=>clean(r.rub_key)||clean(r[RUB_ID]).replace(/_(?:v\d+[a-z]*|20\d{2})$/i,"");
function stablePart(r,kind,lang){
 const key=clean(r[kind+"_key"]);if(key)return key;
 const fr=clean(r[kind+"_FR"]),de=clean(r[kind+"_DE"]),s=short(fr||de);
 // Codes numériques ou alphanumériques structurés. Pas de rapprochement par '+'.
 if(/^(?:\d[\w.\-]*|[A-Za-z]+[-.]?\d[\w.\-]*|[A-Za-z]+[-][A-Za-z0-9]+)$/u.test(s))return s;
 return fr||de||clean(r[kind+"_"+lang]);
}
function entities(data,lang){
 const maps={rub:new Map(),gp:new Map(),pc:new Map()},warnings=[];
 const groups=new Map();
 for(const r of data.ac){
  const base=stableRub(r),id=clean(r[RUB_ID]);if(!groups.has(base))groups.set(base,new Set());groups.get(base).add(id);
 }
 for(const [k,ids] of groups)if(ids.size>1)warnings.push(k+": "+[...ids].join(", "));
 for(const r of data.ac){
  const base=stableRub(r),rub=groups.get(base).size>1?clean(r[RUB_ID]):base;
  const gp=stablePart(r,"gp",lang),pc=stablePart(r,"pc",lang);
  const vals=keys(lang).map(k=>clean(r[k]));
  const ids=[rub,JSON.stringify([rub,gp]),JSON.stringify([rub,gp,pc])];
  levels.forEach((level,i)=>{
   if(i===1&&(!vals[1]||vals[1]==="-"))return;
   if(i===2&&(!vals[2]||vals[2]==="-"))return;
   let entry=maps[level].get(ids[i]);if(!entry){entry={labels:vals.slice(0,i+1),versions:new Set(),content:new Set()};maps[level].set(ids[i],entry)}
   entry.versions.add(i===0?clean(r[RUB_ID]):"");
   // Seuls les libellés de leur niveau sont comparés pour rubriques et groupes.
   // Pour un PC, inclut les manquements et les propositions de mesures.
   entry.content.add(JSON.stringify(i===2?vals.slice(2):[vals[i]]));
  });
 }
 return{maps,warnings};
}
function describe(e,level){
 const a=[...e.content].sort().map(x=>{const row=JSON.parse(x);return row.filter(Boolean).join(" | ")});
 return (level==="rub"?[...e.versions].filter(Boolean).join(", ")+" — ":"")+a.join("\n");
}
function computeDiff(oldData,newData,lang,older,newer,labels){
 const a=entities(oldData,lang),b=entities(newData,lang),result={};
 for(const id of diffKeys)result[id]=tab(diffHeaders(id,labels,older,newer),[]);
 const add=(id,values)=>{const t=result[id];t.rows.push(Object.fromEntries(t.headers.map((h,i)=>[h,values[i]??""])))};
 for(const [i,level] of levels.entries()){
  const old=a.maps[level],now=b.maps[level];
  for(const [k,v] of now)if(!old.has(k))add("new_"+level,v.labels);else{
   const before=describe(old.get(k),level),after=describe(v,level);
   if(before!==after)add("diff_"+level,[v.labels.slice(0,i+1).join(" / "),after,before]);
  }
  for(const [k,v] of old)if(!now.has(k))add("del_"+level,v.labels);
 }
 return{result,warnings:uniq([...a.warnings,...b.warnings])};
}
root.Model={RUB_ID,AC,A8,MAP,keys,val,clean,norm,short,uniq,exact,tab,validateYear,forward,reverse,statuses,levels,diffKeys,diffHeaders,readDiff,computeDiff};
if(typeof module!=="undefined")module.exports=root.Model;
})(typeof window!=="undefined"?window:globalThis);
