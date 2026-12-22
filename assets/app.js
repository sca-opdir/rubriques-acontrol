/* Interface de consultation. Les données métier ne sont jamais modifiées ici. */
(function(){
"use strict";
const M=window.Model,X=window.Xlsx;
const $=id=>document.getElementById(id), content=$("content");
const dict={
 FR:{
 identity:"Référentiel des contrôles",year:"Année",navigation:"CONSULTATION",management:"MAINTENANCE",navAC:"Recherche Acontrol",navA8:"Recherche Annexe 8",navDiff:"Évolution annuelle",navData:"Données & fichiers",local:"Application sans serveur",footer:"Référentiel Acontrol et Annexe 8",contact:"Signaler une erreur",
 acTitle:"Rubriques Acontrol",acLead:"Rechercher les points de contrôle, les manquements et les propositions de mesure.",a8Title:"Annexe 8 de l’OPD",a8Lead:"Consulter les manquements et les schémas de réduction par catégorie et chapitre.",diffTitle:"Évolution des rubriques",diffLead:"Comparer le référentiel Acontrol entre deux années.",dataTitle:"Données et fichiers",dataLead:"Importer et actualiser les référentiels sans modifier le code de l’application.",
 rub:"Rubrique",gp:"Groupe de points",pc:"Point de contrôle",shortgp:"GP",shortpc:"PC",mang:"Manquements possibles",proposal:"Proposition de mesure",category:"Catégorie",chapter:"Chapitre",subchapter:"Sous-chapitre",defect:"Manquement",description:"Description",reduction:"Réduction/mesure",
 all:"Tous / Toutes",choiceSearch:"Rechercher une option…",reset:"Réinitialiser",results:"Résultats",rows:"lignes",tableSearch:"Rechercher dans le tableau…",colFilter:"Filtrer…",copy:"Copier",print:"Imprimer / PDF",csv:"CSV",excel:"Excel",noRows:"Aucun résultat pour ces filtres.",previous:"Précédent",next:"Suivant",page:"Page",perPage:"Lignes par page",of:"sur",copied:"Tableau copié.",copyFail:"La copie automatique est indisponible. Utilisez les exports.",popupFail:"Autorisez les fenêtres contextuelles pour imprimer.",loading:"Chargement des données…",error:"Impossible de charger les données",
 acMatch:"Correspondance dans l’Annexe 8",a8Match:"Correspondance dans Acontrol",acPrompt:"Sélectionnez une rubrique pour rechercher ses correspondances dans l’Annexe 8.",a8Prompt:"Sélectionnez un chapitre ou un sous-chapitre pour rechercher ses correspondances dans Acontrol.",noA8:"Aucune correspondance dans l’Annexe 8 pour cette rubrique, selon la table de correspondance de l’année.",noAC:"Aucune correspondance Acontrol à ce niveau. Vérifiez également les sous-chapitres.",parent:"Correspondance issue du chapitre parent",chapterMatch:"Correspondances du chapitre et de ses sous-chapitres",subMatch:"Correspondance du sous-chapitre",noSub:"Sans sous-chapitre",
 demo:"Données de démonstration fictives — ne pas utiliser pour les décisions de contrôle.",demoHelp:"Importez les classeurs de référence dans « Données & fichiers ».",dataWarnings:"Références de correspondance non trouvées dans les données :",
 from:"Année de départ",to:"Année d’arrivée",archive:"Comparaison issue du fichier historique R exporté ; résultats repris à l’identique.",auto:"Comparaison automatique indicative : codes de référence et contenu des points. À valider avant tout usage officiel.",choosePair:"Choisissez deux années différentes, dans l’ordre chronologique.",needYears:"Importez au moins deux années pour les comparer.",allStatus:"Tous les changements",new:"Nouveautés",del:"Suppressions",diff:"Modifications",new_rub:"Nouvelles rubriques",new_gp:"Nouveaux groupes de points",new_pc:"Nouveaux points de contrôle",del_rub:"Rubriques supprimées",del_gp:"Groupes de points supprimés",del_pc:"Points de contrôle supprimés",diff_rub:"Rubriques modifiées",diff_gp:"Groupes de points modifiés",diff_pc:"Points de contrôle modifiés",downloadAll:"Télécharger tous les changements",noChange:"Aucun changement pour cette sélection.",ambiguous:"Codes de rubrique ambigus : des identifiants complets ont été utilisés pour éviter de fusionner des rubriques.",
 importTitle:"Importer un classeur Excel",importHelp:"Sélectionnez un ou plusieurs fichiers acontrol_2023.xlsx, acontrol_2024.xlsx, etc. Les fichiers restent dans votre navigateur et sont disponibles pour cette session.",importButton:"Importer",template:"Télécharger un modèle Excel vide",demoExcel:"Télécharger un exemple fictif",yearsTitle:"Années disponibles",archiveTitle:"Comparaisons historiques",noArchives:"Aucun fichier historique ajouté. Le calcul automatique reste disponible.",schemaTitle:"Structure du classeur annuel",schemaHelp:"Quatre feuilles, en-têtes sur la première ligne. Conservez les identifiants comme texte (zéros initiaux).",schemaAC:"Contrôles bilingues et identifiant de rubrique",schemaA8:"Table Annexe 8, une feuille par langue",schemaMap:"Codes Acontrol et Annexe 8",localFile:"Import local",published:"Publié",demoSource:"Fictif",sessionOnly:"Les imports locaux ne modifient pas le dépôt GitHub. Pour publier une année, ajoutez le fichier au dossier data et actualisez manifest.json.",archiveHelp:"Les fichiers diff_2025_2026.xlsx (18 feuilles FR/DE) issus du script R permettent de reproduire les tableaux historiques.",imported:"Import réussi :",importError:"Import refusé :",invalidName:"Nom attendu : acontrol_AAAA.xlsx ou diff_AAAA_AAAA.xlsx",yearConflict:"Cette année existe déjà. Le fichier importé sera utilisé pour cette session.",format:"Format des données et déploiement : voir README.md."
 },DE:{
 identity:"Kontrollreferenz",year:"Jahr",navigation:"ABFRAGE",management:"PFLEGE",navAC:"Suche Acontrol",navA8:"Suche Anhang 8",navDiff:"Jahresvergleich",navData:"Daten & Dateien",local:"Anwendung ohne Server",footer:"Referenz Acontrol und Anhang 8",contact:"Fehler melden",
 acTitle:"Acontrol-Rubriken",acLead:"Kontrollpunkte, mögliche Mängel und Massnahmen suchen.",a8Title:"Anhang 8 der DZV",a8Lead:"Mängel und Kürzungsschemata nach Kategorie und Kapitel abfragen.",diffTitle:"Entwicklung der Rubriken",diffLead:"Den Acontrol-Referenzbestand zweier Jahre vergleichen.",dataTitle:"Daten und Dateien",dataLead:"Referenzdaten importieren und pflegen, ohne den Anwendungscode zu ändern.",
 rub:"Rubrik",gp:"Punktgruppe",pc:"Kontrollpunkt",shortgp:"PG",shortpc:"KP",mang:"Mögliche Mängel",proposal:"Vorschlag Massnahme",category:"Kategorie",chapter:"Kapitel",subchapter:"Unterkapitel",defect:"Mangel",description:"Beschreibung",reduction:"Kürzung/Massnahme",
 all:"Alle",choiceSearch:"Option suchen…",reset:"Zurücksetzen",results:"Ergebnisse",rows:"Zeilen",tableSearch:"In Tabelle suchen…",colFilter:"Filtern…",copy:"Kopieren",print:"Drucken / PDF",csv:"CSV",excel:"Excel",noRows:"Keine Ergebnisse für diese Filter.",previous:"Zurück",next:"Weiter",page:"Seite",perPage:"Zeilen pro Seite",of:"von",copied:"Tabelle kopiert.",copyFail:"Automatisches Kopieren nicht verfügbar. Verwenden Sie den Export.",popupFail:"Erlauben Sie Pop-up-Fenster zum Drucken.",loading:"Daten werden geladen…",error:"Daten konnten nicht geladen werden",
 acMatch:"Entsprechung in Anhang 8",a8Match:"Entsprechung in Acontrol",acPrompt:"Wählen Sie eine Rubrik, um Entsprechungen in Anhang 8 zu suchen.",a8Prompt:"Wählen Sie ein Kapitel oder Unterkapitel, um Entsprechungen in Acontrol zu suchen.",noA8:"Gemäss Zuordnungstabelle des Jahres besteht keine Entsprechung in Anhang 8 für diese Rubrik.",noAC:"Keine Acontrol-Entsprechung auf dieser Ebene. Prüfen Sie auch die Unterkapitel.",parent:"Entsprechung des übergeordneten Kapitels",chapterMatch:"Entsprechungen des Kapitels und seiner Unterkapitel",subMatch:"Entsprechung des Unterkapitels",noSub:"Ohne Unterkapitel",
 demo:"Fiktive Demodaten — nicht für Kontrollentscheide verwenden.",demoHelp:"Importieren Sie die Referenzdateien unter « Daten & Dateien ».",dataWarnings:"Zuordnungsreferenzen nicht in den Daten gefunden:",
 from:"Ausgangsjahr",to:"Zieljahr",archive:"Vergleich aus der exportierten historischen R-Datei; Ergebnisse unverändert übernommen.",auto:"Automatischer, unverbindlicher Vergleich nach Referenzcodes und Kontrollpunktinhalten. Vor amtlicher Nutzung prüfen.",choosePair:"Wählen Sie zwei unterschiedliche Jahre in chronologischer Reihenfolge.",needYears:"Importieren Sie mindestens zwei Jahre für den Vergleich.",allStatus:"Alle Änderungen",new:"Neu",del:"Entfernt",diff:"Geändert",new_rub:"Neue Rubriken",new_gp:"Neue Punktgruppen",new_pc:"Neue Kontrollpunkte",del_rub:"Entfernte Rubriken",del_gp:"Entfernte Punktgruppen",del_pc:"Entfernte Kontrollpunkte",diff_rub:"Geänderte Rubriken",diff_gp:"Geänderte Punktgruppen",diff_pc:"Geänderte Kontrollpunkte",downloadAll:"Alle Änderungen herunterladen",noChange:"Keine Änderungen für diese Auswahl.",ambiguous:"Mehrdeutige Rubrikcodes: Vollständige Identifikatoren verhindern das Zusammenführen von Rubriken.",
 importTitle:"Excel-Arbeitsmappe importieren",importHelp:"Wählen Sie eine oder mehrere Dateien acontrol_2023.xlsx, acontrol_2024.xlsx usw. Die Dateien bleiben im Browser und sind für diese Sitzung verfügbar.",importButton:"Importieren",template:"Leere Excel-Vorlage herunterladen",demoExcel:"Fiktives Beispiel herunterladen",yearsTitle:"Verfügbare Jahre",archiveTitle:"Historische Vergleiche",noArchives:"Keine historische Datei vorhanden. Automatischer Vergleich verfügbar.",schemaTitle:"Aufbau der Jahresdatei",schemaHelp:"Vier Blätter, Spaltenüberschriften in der ersten Zeile. Identifikatoren als Text speichern (führende Nullen).",schemaAC:"Zweisprachige Kontrollen und Rubrik-ID",schemaA8:"Anhang 8, ein Blatt je Sprache",schemaMap:"Acontrol- und Anhang-8-Codes",localFile:"Lokaler Import",published:"Publiziert",demoSource:"Fiktiv",sessionOnly:"Lokale Importe ändern das GitHub-Repository nicht. Zur Veröffentlichung einer Jahresdatei legen Sie sie in data ab und aktualisieren manifest.json.",archiveHelp:"Die aus R exportierten Dateien diff_2025_2026.xlsx (18 FR/DE-Blätter) reproduzieren historische Vergleiche.",imported:"Import erfolgreich:",importError:"Import abgelehnt:",invalidName:"Dateiname: acontrol_JJJJ.xlsx oder diff_JJJJ_JJJJ.xlsx",yearConflict:"Dieses Jahr existiert bereits. Die importierte Datei gilt für diese Sitzung.",format:"Datenformat und Veröffentlichung: siehe README.md."
 }};
let lang="FR",year="",view="acontrol",catalog=new Map(),archives=new Map(),cache=new Map(),archiveCache=new Map(),notice="",noticeType="info",renderToken=0,compareFrom="",compareTo="",compareStatus="all",filtersAC={},filtersA8={},matchedAC={},matchedA8={};
const t=k=>dict[lang][k]||k;
const el=(tag,cls,txt)=>{const n=document.createElement(tag);if(cls)n.className=cls;if(txt!==undefined)n.textContent=txt;return n};
const append=(parent,...children)=>{children.filter(Boolean).forEach(c=>parent.append(c));return parent};
const btn=(label,fn,cls="button")=>{const b=el("button",cls,label);b.type="button";b.addEventListener("click",fn);return b};
const unique=(rows,k)=>M.uniq(rows.map(r=>r[k]));
const isDemo=()=>[...catalog.values()].every(e=>e.demo);
const years=()=>[...catalog.keys()].sort((a,b)=>+a-+b);
const resetFilters=()=>{filtersAC={};filtersA8={};matchedAC={};matchedA8={}};
function notify(msg,kind="info"){notice=msg;noticeType=kind;showMessage()}
function showMessage(){const n=$("messages");n.replaceChildren();if(notice)n.append(el("div","notice "+noticeType,notice))}
function updateChrome(){
 document.documentElement.lang=lang.toLowerCase();document.querySelectorAll("[data-i18n]").forEach(n=>n.textContent=t(n.dataset.i18n));
 $("fr").classList.toggle("active",lang==="FR");$("de").classList.toggle("active",lang==="DE");
 $("fr").setAttribute("aria-pressed",lang==="FR");$("de").setAttribute("aria-pressed",lang==="DE");
 document.querySelectorAll("[data-view]").forEach(a=>{const active=a.dataset.view===view;a.classList.toggle("active",active);active?a.setAttribute("aria-current","page"):a.removeAttribute("aria-current")});
 $("year").setAttribute("aria-label",t("year"));$("year").replaceChildren(...years().slice().reverse().map(y=>{const opt=el("option","",y);opt.value=y;return opt}));$("year").value=year;$("year").disabled=view==="compare"||view==="data"||!year;
 const banner=$("banner");banner.hidden=!isDemo();banner.replaceChildren();if(!banner.hidden){const tx=el("div");append(tx,el("strong","",t("demo")),el("div","",t("demoHelp")));banner.append(tx)}
 showMessage();
}
function setLanguage(l){if(lang!==l){lang=l;resetFilters();notice="";render()}}
function setYear(y){year=y;resetFilters();notice="";render()}
function setView(clearNotice=true){const v=location.hash.slice(1);view=["acontrol","annexe","compare","data"].includes(v)?v:"acontrol";if(clearNotice)notice="";render()}
$("fr").addEventListener("click",()=>setLanguage("FR"));$("de").addEventListener("click",()=>setLanguage("DE"));$("year").addEventListener("change",e=>setYear(e.target.value));window.addEventListener("hashchange",setView);
function safePath(p){if(typeof p!=="string"||!/^data\/[A-Za-z0-9_.-]+\.(xlsx|json)$/i.test(p)||p.includes(".."))throw Error("Chemin de données invalide / ungültiger Datenpfad");return p}
async function fetchSheets(path){const r=await fetch(safePath(path));if(!r.ok)throw Error(path+" (HTTP "+r.status+")");return path.endsWith(".json")?r.json():X.read(await r.arrayBuffer())}
async function getData(y){
 if(cache.has(y))return cache.get(y);
 const entry=catalog.get(y);if(!entry)throw Error(y);
 const p=(async()=>M.validateYear(entry.demo?window.createDemo(+y):await fetchSheets(entry.file)))();
 cache.set(y,p);try{return await p}catch(e){cache.delete(y);throw e}
}
async function getArchive(older,newer){const id=older+"-"+newer;if(!archives.has(id))return null;if(archiveCache.has(id))return archiveCache.get(id);const p=fetchSheets(archives.get(id).file);archiveCache.set(id,p);try{return await p}catch(e){archiveCache.delete(id);throw e}}
function pageHead(title,desc,button){const h=el("div","page-head"),v=el("div");append(v,el("h1","",t(title)),el("p","lead",t(desc)));return append(h,v,button)}
function section(title,sub,tag){const s=el("section","section"),h=el("div","section-head"),left=el("div");append(left,el("h2","",title),sub?el("p","",sub):null);append(h,left,tag!==undefined?el("div","tag",tag):null);return append(s,h)}
function filterBox(columns=""){return el("div","filters "+columns)}
let filterId=0;
function selectFilter(container,label,options,current,change,{disabled=false,searchable=true,allowAll=true}={}){
 const wrap=el("div","filter"),lab=el("label","",label),select=el("select");select.id="flt-"+(++filterId);lab.htmlFor=select.id;
 const choices=options.map(v=>typeof v==="object"?v:{value:v,label:v});let search;
 const populate=q=>{
  let filtered=choices.filter(o=>!q||M.norm(o.label).includes(M.norm(q))||o.value===current);
  select.replaceChildren();
  if(allowAll){const o=el("option","",t("all"));o.value="";select.append(o)}
  for(const it of filtered){const o=el("option","",it.label);o.value=it.value;select.append(o)}
  select.value=choices.some(o=>o.value===current)?current:allowAll?"":choices[0]?.value??"";
 };
 append(wrap,lab);
 if(searchable&&choices.length>25&&!disabled){search=el("input","key-search");search.type="search";search.placeholder=t("choiceSearch");search.setAttribute("aria-label",label+" — "+t("choiceSearch"));search.addEventListener("input",()=>populate(search.value));wrap.append(search)}
 populate("");select.disabled=disabled;select.addEventListener("change",()=>change(select.value));append(wrap,select);container.append(wrap);
}
function changeFilter(obj,k,v,clears=[]){obj[k]=v;for(const c of clears)delete obj[c];render()}
function download(blob,name){const url=URL.createObjectURL(blob),a=el("a");a.href=url;a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),3000)}
function csvCell(v){let s=M.val(v);if(/^[\t\r\n ]*[=+@-]/.test(s)&&s!=="-")s="'"+s;return '"'+s.replace(/"/g,'""')+'"'}
function exportXlsx(cols,rows,name){download(X.write([{name:"Résultats",headers:cols.map(c=>c.label),rows:rows.map(r=>cols.map(c=>r[c.key]))}]),name+".xlsx")}
function filePrefix(name){return name+"_"+(view==="compare"?compareFrom+"-"+compareTo:year)+"_"+lang}
function printTable(title,cols,rows){
 const w=window.open("","_blank","width=1100,height=800");if(!w){notify(t("popupFail"),"error");return}
 const doc=w.document;doc.title=title;doc.documentElement.lang=lang.toLowerCase();
 const style=doc.createElement("style");style.textContent="@page{size:A4 landscape;margin:12mm}body{font:12px Arial;color:#223530}h1{font-size:18px}table{border-collapse:collapse;width:100%;font-size:10px}td,th{border:1px solid #cad6d1;padding:6px;white-space:pre-wrap;overflow-wrap:anywhere;vertical-align:top}th{background:#eaf1ed}thead{display:table-header-group}tr{break-inside:avoid}button{padding:8px;margin:10px 0}@media print{button{display:none}}";
 doc.head.append(style);const h=doc.createElement("h1");h.textContent=title+" — "+(view==="compare"?compareFrom+"–"+compareTo:year);doc.body.append(h);
 if(isDemo()){const p=doc.createElement("p");p.textContent=t("demo");doc.body.append(p)}
 const b=doc.createElement("button");b.textContent=t("print");b.onclick=()=>w.print();doc.body.append(b);
 const table=doc.createElement("table"),thead=doc.createElement("thead"),tr=doc.createElement("tr");for(const c of cols){const th=doc.createElement("th");th.textContent=c.label;tr.append(th)}thead.append(tr);table.append(thead);
 const body=doc.createElement("tbody");for(const r of rows){const tr=doc.createElement("tr");for(const c of cols){const td=doc.createElement("td");td.textContent=M.val(r[c.key]);tr.append(td)}body.append(tr)}table.append(body);doc.body.append(table);w.focus();setTimeout(()=>w.print(),150);
}
function dataTable(parent,rows,cols,title,filename){
 const outer=el("div","table-module"),toolbar=el("div","table-toolbar"),q=el("input","table-search"),exports=el("div","export-group");q.type="search";q.placeholder=t("tableSearch");q.setAttribute("aria-label",t("tableSearch")+" "+title);
 let colFilters={},sortKey="",ascending=true,page=0,size=10,filtered=rows,debounce;
 const wrap=el("div","table-wrap"),table=el("table"),head=el("thead"),tr=el("tr"),filterRow=el("tr","column-filters"),body=el("tbody"),sortButtons=[];
 for(const c of cols){
  const th=el("th"),sb=btn(c.label,()=>{if(sortKey===c.key)ascending=!ascending;else{sortKey=c.key;ascending=true}page=0;apply()},"sort-button");
  const arrow=el("span","","↕");sb.append(arrow);th.append(sb);tr.append(th);sortButtons.push({c,th,arrow});
  const fth=el("th"),ci=el("input");ci.type="search";ci.placeholder=t("colFilter");ci.setAttribute("aria-label",t("colFilter")+" "+c.label);ci.addEventListener("input",()=>{colFilters[c.key]=ci.value;page=0;schedule()});fth.append(ci);filterRow.append(fth);
 }
 append(head,tr,filterRow);append(table,head,body);wrap.append(table);
 const foot=el("div","table-footer"),count=el("span"),pager=el("div","pager"),sizeSelect=el("select","page-size");sizeSelect.setAttribute("aria-label",t("perPage"));
 [10,25,50,100].forEach(v=>{const opt=el("option","",String(v));opt.value=String(v);sizeSelect.append(opt)});
 sizeSelect.value=String(size);sizeSelect.onchange=()=>{size=+sizeSelect.value;page=0;apply()};
 const prev=btn("‹",()=>{page=Math.max(0,page-1);draw()});prev.setAttribute("aria-label",t("previous"));const next=btn("›",()=>{page++;draw()});next.setAttribute("aria-label",t("next"));const pageLabel=el("span");
 append(pager,el("span","",t("perPage")),sizeSelect,prev,pageLabel,next);append(foot,count,pager);
 function schedule(){clearTimeout(debounce);debounce=setTimeout(apply,100)}
 function apply(){
  const words=M.norm(q.value).split(" ").filter(Boolean);const cf=Object.entries(colFilters).map(([k,v])=>[k,M.norm(v)]).filter(([,v])=>v);
  filtered=rows.filter(r=>(!words.length||words.every(w=>cols.some(c=>M.norm(r[c.key]).includes(w))))&&cf.every(([k,v])=>M.norm(r[k]).includes(v)));
  if(sortKey)filtered=filtered.slice().sort((a,b)=>(ascending?1:-1)*M.val(a[sortKey]).localeCompare(M.val(b[sortKey]),lang==="FR"?"fr-CH":"de-CH",{numeric:true,sensitivity:"base"}));
  draw();
 }
 function draw(){
  const max=Math.max(1,Math.ceil(filtered.length/size));page=Math.min(page,max-1);
  body.replaceChildren();
  sortButtons.forEach(({c,th,arrow})=>{arrow.textContent=c.key===sortKey?(ascending?"↑":"↓"):"↕";th.setAttribute("aria-sort",c.key===sortKey?(ascending?"ascending":"descending"):"none")});
  if(!filtered.length){const row=el("tr"),cell=el("td","empty-cell",t("noRows"));cell.colSpan=cols.length;row.append(cell);body.append(row)}
  for(const r of filtered.slice(page*size,(page+1)*size)){const row=el("tr");for(const c of cols)row.append(el("td","",M.val(r[c.key])));body.append(row)}
  count.textContent=(filtered.length?String(page*size+1)+"–"+Math.min((page+1)*size,filtered.length):"0")+" "+t("of")+" "+filtered.length+" "+t("rows")+(filtered.length!==rows.length?" / "+rows.length:"");
  pageLabel.textContent=t("page")+" "+(page+1)+" / "+max;prev.disabled=page===0;next.disabled=page>=max-1;
 }
 q.addEventListener("input",()=>{page=0;schedule()});
 const flush=()=>{clearTimeout(debounce);apply()};
 append(exports,
 btn(t("copy"),async()=>{flush();const value=[cols.map(c=>c.label),...filtered.map(r=>cols.map(c=>M.val(r[c.key]).replace(/\t/g," ").replace(/\r?\n/g," ")))].map(a=>a.join("\t")).join("\n");try{await navigator.clipboard.writeText(value);notify(t("copied"))}catch{const a=el("textarea");a.value=value;a.style.position="fixed";a.style.left="-9999px";document.body.append(a);a.select();const ok=document.execCommand("copy");a.remove();notify(ok?t("copied"):t("copyFail"),ok?"info":"error")}}),
 btn(t("csv"),()=>{flush();download(new Blob(["\ufeff"+[cols.map(c=>c.label),...filtered.map(r=>cols.map(c=>r[c.key]))].map(a=>a.map(csvCell).join(";")).join("\r\n")],{type:"text/csv;charset=utf-8"}),filename+".csv")}),
 btn(t("excel"),()=>{flush();exportXlsx(cols,filtered,filename)}),
 btn(t("print"),()=>{flush();printTable(title,cols,filtered)}));
 append(toolbar,q,el("div","tool-spacer"),exports);append(outer,toolbar,wrap,foot);parent.append(outer);apply();
}
const acCols=()=>M.keys(lang).map((k,i)=>({key:k,label:t(["rub","shortgp","shortpc","mang","proposal"][i])}));
const a8Labels={"catégorie":"category",chapitre:"chapter",sous_chapitre:"subchapter",Manquement:"defect",item:"description","Réduction/mesure":"reduction"};
function a8Cols(data,rows,hide=[]){
 let h=data.headers[lang].filter(k=>!hide.includes(k));
 if(rows.length)h=h.filter(k=>rows.some(r=>M.clean(r[k]))||k==="Manquement");
 return h.map(k=>({key:k,label:a8Labels[k]?t(a8Labels[k]):k}));
}
function renderAC(data){
 const keys=M.keys(lang),[rk,gk,pk]=keys,all=data.ac;
 content.append(pageHead("acTitle","acLead",btn("↺ "+t("reset"),()=>{resetFilters();render()})));
 const base=section(t("results"),null,all.length.toLocaleString()+" "+t("rows")),f=filterBox();
 selectFilter(f,t("rub"),unique(all,rk),filtersAC[rk],v=>{matchedA8={};changeFilter(filtersAC,rk,v,[gk,pk])});
 const rubRows=M.exact(all,{[rk]:filtersAC[rk]});
 selectFilter(f,t("gp"),unique(rubRows,gk),filtersAC[gk],v=>changeFilter(filtersAC,gk,v,[pk]));
 const gpRows=M.exact(rubRows,{[gk]:filtersAC[gk]});
 selectFilter(f,t("pc"),unique(gpRows,pk),filtersAC[pk],v=>changeFilter(filtersAC,pk,v));
 base.append(f);dataTable(base,M.exact(all,filtersAC),acCols(),t("acTitle"),filePrefix("Acontrol"));content.append(base);
 const match=section(t("acMatch"),filtersAC[rk]||null);content.append(match);
 if(!filtersAC[rk]){match.append(el("p","match-empty",t("acPrompt")));return}
 const rows=M.forward(data,lang,filtersAC[rk]);
 if(!rows.length){match.append(el("p","match-empty",t("noA8")));return}
 const lines=unique(rows,"catégorie").join(" • ")+"\n"+unique(rows,"chapitre").join(" • ");match.append(el("div","match-context",lines));
 const fm=filterBox("two"),sk="sous_chapitre",mk="Manquement";
 selectFilter(fm,t("subchapter"),unique(rows,sk),matchedA8[sk],v=>changeFilter(matchedA8,sk,v,[mk]),{disabled:!unique(rows,sk).length});
 selectFilter(fm,t("defect"),unique(M.exact(rows,{[sk]:matchedA8[sk]}),mk),matchedA8[mk],v=>changeFilter(matchedA8,mk,v));
 match.append(fm);const shown=M.exact(rows,matchedA8);dataTable(match,shown,a8Cols(data,shown,["catégorie","chapitre"]),t("acMatch"),filePrefix("Correspondances_Annexe8"));
}
function renderA8(data){
 const rows=data.a8[lang],c="catégorie",ch="chapitre",sub="sous_chapitre",m="Manquement";
 content.append(pageHead("a8Title","a8Lead",btn("↺ "+t("reset"),()=>{resetFilters();render()})));
 const s=section(t("results"),null,rows.length.toLocaleString()+" "+t("rows")),f=filterBox("four");
 const opts=(k,other)=>unique(M.exact(rows,other),k);
 selectFilter(f,t("category"),unique(rows,c),filtersA8[c],v=>{matchedAC={};changeFilter(filtersA8,c,v,[ch,sub,m])});
 selectFilter(f,t("chapter"),opts(ch,{[c]:filtersA8[c],[sub]:filtersA8[sub]}),filtersA8[ch],v=>{matchedAC={};changeFilter(filtersA8,ch,v,[sub,m])});
 selectFilter(f,t("subchapter"),opts(sub,{[c]:filtersA8[c],[ch]:filtersA8[ch]}),filtersA8[sub],v=>{matchedAC={};changeFilter(filtersA8,sub,v,[m])});
 selectFilter(f,t("defect"),opts(m,{[c]:filtersA8[c],[ch]:filtersA8[ch],[sub]:filtersA8[sub]}),filtersA8[m],v=>changeFilter(filtersA8,m,v));
 s.append(f);const shown=M.exact(rows,filtersA8);dataTable(s,shown,a8Cols(data,shown,[...(filtersA8[c]?[c]:[]),...(filtersA8[ch]?[ch]:[])]),t("a8Title"),filePrefix("Annexe8"));content.append(s);
 const match=section(t("a8Match"),filtersA8[sub]||filtersA8[ch]||null);content.append(match);
 if(!filtersA8[ch]&&!filtersA8[sub]){match.append(el("p","match-empty",t("a8Prompt")));return}
 const result=M.reverse(data,lang,filtersA8),rk=M.keys(lang)[0];if(!result.rows.length){match.append(el("p","match-empty",t("noAC")));return}
 match.append(el("div","match-context",t(result.level==="parent"?"parent":result.level==="sub"?"subMatch":"chapterMatch")));
 const fm=filterBox();selectFilter(fm,t("rub"),unique(result.rows,rk),matchedAC[rk],v=>changeFilter(matchedAC,rk,v));match.append(fm);
 dataTable(match,M.exact(result.rows,matchedAC),acCols(),t("a8Match"),filePrefix("Correspondances_Acontrol"));
}
const labelDiff=()=>[t("rub"),t("gp"),t("pc")];
async function renderCompare(token){
 const ys=years();
 if(!ys.includes(compareTo))compareTo=ys.at(-1)||"";
 if(!ys.includes(compareFrom))compareFrom=ys.at(-2)||"";
 content.append(pageHead("diffTitle","diffLead"));
 const s=section(t("navDiff")),f=filterBox("two");
 selectFilter(f,t("from"),ys,compareFrom,v=>{compareFrom=v;render()},{allowAll:false,searchable:false});
 selectFilter(f,t("to"),ys,compareTo,v=>{compareTo=v;render()},{allowAll:false,searchable:false});s.append(f);content.append(s);
 if(ys.length<2||!compareFrom||!compareTo||+compareFrom>=+compareTo){s.append(el("p","match-empty",t(ys.length<2?"needYears":"choosePair")));return}
 const loading=el("div","loading",t("loading"));content.append(loading);
 const older=compareFrom,newer=compareTo;
 const [a,b,arch]=await Promise.all([getData(older),getData(newer),getArchive(older,newer)]);
 if(token!==renderToken)return;
 loading.remove();
 let result,warnings=[];
 if(arch)result=M.readDiff(arch,lang,older,newer,labelDiff());
 else{const d=M.computeDiff(a,b,lang,older,newer,labelDiff());result=d.result;warnings=d.warnings}
 content.append(el("div","notice info",t(arch?"archive":"auto")));
 if(warnings.length)content.append(el("div","notice",t("ambiguous")+" "+warnings.join("; ")));
 const summary=el("div","stats");
 for(const status of M.statuses){const card=el("div","stat "+status),total=M.levels.reduce((n,l)=>n+result[status+"_"+l].rows.length,0);append(card,el("strong","",String(total)),el("span","",t(status)));summary.append(card)}content.append(summary);
 const bar=el("div","tabs");
 for(const status of ["all",...M.statuses])bar.append(btn(t(status==="all"?"allStatus":status),()=>{compareStatus=status;render()},"button"+(compareStatus===status?" active":"")));
 bar.append(el("div","tool-spacer"));
 bar.append(btn("↓ "+t("downloadAll"),()=>download(X.write(M.diffKeys.map(id=>({name:id,headers:result[id].headers,rows:result[id].rows}))),filePrefix("Acontrol_changements")+".xlsx"),"button primary"));
 content.append(bar);let shown=0;
 for(const id of M.diffKeys){if(compareStatus!=="all"&&!id.startsWith(compareStatus+"_"))continue;const tbl=result[id];if(!tbl.rows.length)continue;shown++;const sectionEl=section(t(id),null,tbl.rows.length+" "+t("rows"));dataTable(sectionEl,tbl.rows,tbl.headers.map(h=>({key:h,label:h})),t(id),filePrefix(id));content.append(sectionEl)}
 if(!shown)content.append(el("div","loading",t("noChange")));
}
function makeTemplate(){
 return {Acontrol:M.tab([...M.AC,"rub_key","gp_key","pc_key"],[]),Annexe8_FR:M.tab(M.A8,[]),Annexe8_DE:M.tab(M.A8,[]),Correspondances:M.tab(M.MAP,[])};
}
function writeBook(sheets){return X.write(Object.entries(sheets).map(([name,s])=>({name,headers:s.headers,rows:s.rows})))}
async function importFiles(files){
 const ok=[],bad=[];
 for(const file of files){
  const n=file.name.match(/^acontrol_(\d{4})\.xlsx$/i),d=file.name.match(/^diff_(\d{4})[_-](\d{4})\.xlsx$/i);
  if(!n&&!d){bad.push(file.name+" : "+t("invalidName"));continue}
  try{
   const sheets=await X.read(await file.arrayBuffer());
   if(n){const y=n[1],data=M.validateYear(sheets);
    if(isDemo()){catalog.clear();cache.clear();archives.clear();archiveCache.clear();compareFrom="";compareTo=""}
    // A local change makes a published archive for that year potentially obsolete.
    for(const id of [...archives.keys()])if(id.split("-").includes(y)){archives.delete(id);archiveCache.delete(id)}
    catalog.set(y,{local:true,file:file.name});cache.set(y,Promise.resolve(data));year=y;ok.push(y);
   }else{
    const [older,newer]=d.slice(1);
    if(+older>=+newer)throw Error(t("choosePair"));
    M.readDiff(sheets,"FR",older,newer,["Rubrique","Groupe de points","Point de contrôle"]);
    M.readDiff(sheets,"DE",older,newer,["Rubrik","Punktgruppe","Kontrollpunkt"]);
    const id=older+"-"+newer;archives.set(id,{local:true,file:file.name});archiveCache.set(id,Promise.resolve(sheets));ok.push(id);
   }
  }catch(e){bad.push(file.name+" : "+e.message)}
 }
 resetFilters();
 notify([ok.length?t("imported")+" "+ok.join(", "):"",bad.length?t("importError")+" "+bad.join(" ; "):""].filter(Boolean).join(" | "),bad.length?"error":"info");render();
}
function renderData(){
 content.append(pageHead("dataTitle","dataLead"));
 const s=section(t("importTitle")),b=el("div","data-body");b.append(el("p","",t("importHelp")));
 const box=el("div","file-box"),inp=el("input");inp.type="file";inp.accept=".xlsx";inp.multiple=true;inp.setAttribute("aria-label",t("importTitle"));
 const imp=btn(t("importButton"),async()=>{imp.disabled=true;await importFiles([...inp.files].sort((a,b)=>Number(/^diff_/i.test(a.name))-Number(/^diff_/i.test(b.name))))},"button primary");imp.disabled=true;inp.onchange=()=>{imp.disabled=!inp.files.length};
 append(box,inp,imp);append(b,box);
 const actions=el("div","tabs");append(actions,btn(t("template"),()=>download(writeBook(makeTemplate()),"acontrol_"+(year||"2026")+".xlsx")),btn(t("demoExcel"),()=>download(writeBook(window.createDemo(2026)),"acontrol_2026_DEMO.xlsx")));b.append(actions);
 b.append(el("p","",t("archiveHelp")));s.append(b);content.append(s);
 const y=section(t("yearsTitle")),yb=el("div","data-body");
 for(const yr of years().reverse()){
  const e=catalog.get(yr),row=el("div","data-row"),l=el("div");append(l,el("b","",yr),el("small","",e.file||"DEMO"));append(row,l,el("span","tag",t(e.demo?"demoSource":e.local?"localFile":"published")),btn(t("navAC"),()=>{year=yr;resetFilters();location.hash="acontrol"}));yb.append(row)
 }
 append(yb,el("p","",t("sessionOnly")));y.append(yb);content.append(y);
 const a=section(t("archiveTitle")),ab=el("div","data-body");if(!archives.size)ab.append(el("p","",t("noArchives")));
 for(const [id,e] of archives){const row=el("div","data-row");append(row,el("b","",id),el("span","tag",e.file));ab.append(row)}a.append(ab);content.append(a);
 const schema=section(t("schemaTitle")),sb=el("div","data-body"),sl=el("div","schema-list");
 sb.append(el("p","",t("schemaHelp")));for(const [name,keys,description]of [["Acontrol",M.AC,"schemaAC"],["Annexe8_FR / Annexe8_DE",M.A8,"schemaA8"],["Correspondances",M.MAP,"schemaMap"]]){const r=el("div");append(r,el("b","",name+" — "+t(description)),el("div","",keys.join(" · ")));sl.append(r)}append(sb,sl,el("p","",t("format")));schema.append(sb);content.append(schema);
}
async function render(){
 const token=++renderToken;updateChrome();content.replaceChildren();
 try{
  if(view==="data"){renderData();return}
  if(view==="compare"){await renderCompare(token);return}
  content.append(el("div","loading",t("loading")));const d=await getData(year);if(token!==renderToken)return;content.replaceChildren();
  if(d.warnings.length)content.append(el("div","notice",t("dataWarnings")+" "+d.warnings.join(" ; ")));
  if(view==="acontrol")renderAC(d);else renderA8(d);
 }catch(e){if(token!==renderToken)return;content.replaceChildren(el("div","notice error",t("error")+" : "+e.message));console.error(e)}
}
async function init(){
 try{
  if(location.protocol==="file:")throw Error("file mode");
  const response=await fetch("data/manifest.json",{cache:"no-cache"});if(!response.ok)throw Error(response.status);const m=await response.json();
  for(const item of (m.years||[])){const y=String(item.year);if(!/^\d{4}$/.test(y)||catalog.has(y))throw Error("Année invalide / ungültiges Jahr: "+y);catalog.set(y,{file:safePath(item.file)})}
  for(const item of (m.comparisons||[])){const older=String(item.from),newer=String(item.to);if(!/^\d{4}$/.test(older)||!/^\d{4}$/.test(newer)||+older>=+newer)throw Error("Comparaison invalide");archives.set(older+"-"+newer,{file:safePath(item.file)})}
 }catch(e){catalog.clear();archives.clear();if(location.protocol!=="file:")notice="manifest.json : "+e.message;noticeType="error"}
 if(!catalog.size)for(const y of window.DEMO_YEARS)catalog.set(String(y),{demo:true});
 year=years().at(-1);setView(false);
}
init();
})();
