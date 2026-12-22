/* Données entièrement fictives : illustrent la structure, jamais des prescriptions. */
(function(root){
"use strict";
const M=root.Model;
function make(year){
 const ac=[],fr=[],de=[],mapping=[];
 const rubs=[
  ["DEMO.A_"+year,"Thème fictif : surfaces","Fiktives Thema: Flächen","1 Documents","1 Dokumente","1.01 Registre (exemple)","1.01 Register (Beispiel)","Dossier fictif incomplet","Fiktive Unterlagen unvollständig","Exemple uniquement","Nur Beispiel","A"],
  ["DEMO.B_2023","Thème fictif : animaux","Fiktives Thema: Tiere","2 Enregistrements","2 Aufzeichnungen","2.01 Liste (exemple)","2.01 Liste (Beispiel)","Information fictive manquante","Fiktive Angabe fehlt","Démonstration","Demonstration","B"],
  ["DEMO.C_2023","Thème fictif sans correspondance","Fiktives Thema ohne Zuordnung","-","-","1.01 Exemple isolé","1.01 Einzelbeispiel","Exemple de texte","Beispieltext","Aucune donnée réglementaire","Keine Rechtsdaten","C"],
 ];
 if(year===2023)rubs.push(["DEMO.D_2023","Ancien thème fictif","Altes fiktives Thema","3 Exemple","3 Beispiel","3.01 Ancien point","3.01 Alter Punkt","Texte de test","Testtext","Exemple","Beispiel","D"]);
 if(year>=2025)rubs.push(["DEMO.E_2025","Nouveau thème fictif","Neues fiktives Thema","4 Exemple","4 Beispiel","4.01 Nouveau point","4.01 Neuer Punkt","Texte de test","Testtext","Exemple","Beispiel","E"]);
 for(const [id,rubfr,rubde,gpfr,gpde,pcfr,pcde,mfr,mde,pfr,pde,key] of rubs){
  ac.push({[M.RUB_ID]:id,rub_FR:id+" "+rubfr,rub_DE:id+" "+rubde,gp_FR:gpfr,gp_DE:gpde,pc_FR:pcfr,pc_DE:pcde,"Manquements possibles":mfr,"Mögliche Mängel":mde,"Proposition de mesure":pfr,"Vorschlag Massnahme":pde,rub_key:key});
  if(key==="A")ac.push({...ac.at(-1),pc_FR:"1.02 "+(year>=2025?"Document mis à jour (fictif)":"Document (fictif)"),pc_DE:"1.02 "+(year>=2025?"Aktualisiertes Dokument (fiktiv)":"Dokument (fiktiv)"),"Manquements possibles":"Autre exemple","Mögliche Mängel":"Weiteres Beispiel"});
  if(key==="A")mapping.push({acontrol:id,annexe8:"D.1"});
  if(key==="B")mapping.push({acontrol:id,annexe8:"D.2.1"});
 }
 const a8row=(cat,ch,sub,m,item)=>({"catégorie":cat,chapitre:ch,sous_chapitre:sub,Manquement:m,item,"Réduction/mesure":year+" · "+(cat.startsWith("Catégorie")?"Valeur de test — non réglementaire":"Testwert — nicht rechtsverbindlich")});
 fr.push(a8row("Catégorie fictive","D.1 Exemple surfaces","D.1.1 Documents","Exemple 1","Description de démonstration"),a8row("Catégorie fictive","D.1 Exemple surfaces","D.1.2 Registre","Exemple 2","Description de démonstration"),a8row("Catégorie fictive","D.2 Exemple animaux","D.2.1 Liste","Exemple 3","Description de démonstration"));
 de.push(a8row("Fiktive Kategorie","D.1 Flächenbeispiel","D.1.1 Dokumente","Beispiel 1","Demonstrationsbeschreibung"),a8row("Fiktive Kategorie","D.1 Flächenbeispiel","D.1.2 Register","Beispiel 2","Demonstrationsbeschreibung"),a8row("Fiktive Kategorie","D.2 Tierbeispiel","D.2.1 Liste","Beispiel 3","Demonstrationsbeschreibung"));
 return {Acontrol:M.tab([...M.AC,"rub_key"],ac),Annexe8_FR:M.tab(M.A8,fr),Annexe8_DE:M.tab(M.A8,de),Correspondances:M.tab(M.MAP,mapping)};
}
root.DEMO_YEARS=[2023,2024,2025,2026];
root.createDemo=make;
})(window);
