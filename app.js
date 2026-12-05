'use strict';
const el=id=>document.getElementById(id);
const prefix='emia66:'+location.pathname.replace(/index\.html$/,'')+':';
const read=(k,f)=>JSON.parse(localStorage.getItem(prefix+k)??JSON.stringify(f));
const save=(k,v)=>localStorage.setItem(prefix+k,JSON.stringify(v));
const records=()=>Object.keys(localStorage).filter(k=>k.startsWith(prefix+'row:')).map(k=>JSON.parse(localStorage[k]));
const msg=s=>el('status').textContent=s;
const fields=['id','section','student','exercise','date','start','end','score','grade','mission','evaluator','comments'];
const labels=['Identifiant','Section','ASP évalué','Exercice','Date','Début','Fin','Note /20','Appréciation A–E','Évaluation mission','Cadre évaluateur','Commentaires'];
const groups={"Préparation matérielle": ["Carnet de combat", "Préparation de la carte (fuseaux, calques…)", "Préparation matérielle (caisse à sable, stylos, jumelles, boussole…)"], "Attitude de commandement": ["Ascendant (sur les CDG, sur la troupe, commandement, propositions au CDU)", "Sang froid (au CTC, lors des phases TAC)", "Sens de l'anticipation (déploiement, utilisation de FRAGO/points de SIT H+B)"], "Prise en compte de la mission / OI du CDS": ["Mise en garde de la section (WINGO EVD relancer l’action)", "Découpage de l'ennemi et positionnement (initial, ULT, ME, menaces complémentaires)", "Identification de la place de la section dans la manœuvre compagnie", "Identification et prise en compte des principales contraintes dans l'analyse (TRN, population, média,…)", "Compréhension du terme de mission (mission in extenso)", "Identification de l'effet majeur CDS (quoi ? Contre qui ? Où ? Délais ?), Fond et forme", "Respect de la cohérence des temps (T1, T2, T3, temps effet majeur, …)", "Compréhension de la mission reçue (analyse tactique, utilisation des cadres d’ordres, travail sur le T1 du CDU, détails du EMD, …)", "Qualité des conduites à tenir (prisonniers, DCD, blessé, IED, mines, logistiques, RDO, …)", "Contrôle de la compréhension des ordres par les subordonnés (utilisation du SOA, prendre les propositions des CDG, décider et CTRL). Rehearsal des CDG", "Expression de l'ordre face au terrain ou sur caisse à sable", "Respect du canevas de l'OI et utilisation du vocabulaire militaire (ordres exécutoires)", "Concision dans la transmission des ordres (MOICP/ZMSPCP, ordres clairs, commandement en conduite)"], "Exécution de la mission": ["Ordre de mouvement à la section (CTRL RDO, stade 2, équipement…)", "Travail topographique (CTRL du GPE TOPO…)", "Commandement des CDG et coordination de l'action des groupes", "Utilisation du terrain", "Modification et adaptation du dispositif de la section", "Respect des cadres d'ordres, qualité du FRAGO.", "Emploi du SOA (CTRL et proposition, doublure…)", "Suivi du réseau radio haut (attentif à la liaison radio) + réseau fluide et correct (procédure)", "CR au CDU (franchissement de L, de PPO, baptême terrain, fluidité des CR)", "Position du CDS dans l'action"], "Attitude en conduite": ["CRI au CDU en cas de prise à partie", "Riposte, analyse et OCA aux CDG", "CR élaboré ASAP au CDU", "Utilisation de la messagerie", "Gestion et synthèse des informations et des CR à son niveau"], "Fin d'action": ["Point de situation et bilan en fin d'action au CDU", "Dispositif provisoire", "Ordre de contrôle PAM", "Respect des délais donnés par le CDU, respect des délais que le CDS s’impose à lui-même"]};
const criteria=Object.values(groups).flat();
const ratings=['Très bien','Bien','Moyen','Non acquis'];
const keys=criteria.map((_,i)=>'c'+String(i+1).padStart(2,'0'));
fields.push(...keys);
labels.push(...criteria.map((v,i)=>(i+1)+'. '+v));
let pos=0;
for(const [group,items] of Object.entries(groups)){
 const panel=document.createElement('details'),summary=document.createElement('summary');
 summary.textContent=group;panel.append(summary);panel.open=pos===0;
 for(const item of items){
  const field=document.createElement('fieldset'),legend=document.createElement('legend'),key=keys[pos++];
  legend.textContent=pos+'. '+item;field.append(legend);
  for(const rating of ratings){
   const label=document.createElement('label'),input=document.createElement('input');
   input.type='radio';input.name=key;input.value=rating;input.required=true;
   label.append(input,document.createTextNode(rating));field.append(label);
  }panel.append(field);
 }el('grid').append(panel);
}
el('form').addEventListener('invalid',e=>{const panel=e.target.closest('details');if(panel)panel.open=true},true);
let draft=null,busy=false;
for(const k of ['url','key','evaluator','exercise','section']){
 el(k).value=read(k,el(k).value);
 el(k).oninput=()=>{save(k,el(k).value);if(['exercise','section'].includes(k))render()};
}
function render(){
 const local=records(), names=read('roster',{})[el('section').value]||[], selected=el('student').value;
 const all=local.concat(read('snapshot',{rows:[]}).rows);
 const normalize=s=>s.trim().toLocaleLowerCase('fr');
 el('student').replaceChildren(...names.map(name=>{
 const done=all.some(r=>r.section===el('section').value&&r.student===name&&normalize(r.exercise)===normalize(el('exercise').value));
 return new Option(name+' · '+(done?'Évalué':'À évaluer'),name)}));
 if(names.includes(selected))el('student').value=selected;
 el('pending').textContent=local.filter(r=>!r.sent).length+' en attente de synchronisation';
 el('rosterInfo').textContent=names.length+' élèves en '+el('section').value;
}
el('file').onchange=async e=>{try{
 const book=XLSX.read(await e.target.files[0].arrayBuffer()), roster={};
 for(const s of ['S1','S2','S3','S4']){
 const rows=XLSX.utils.sheet_to_json(book.Sheets[s]);
 roster[s]=rows.filter(r=>r.Nom&&r.Prénom).map(r=>[r.Grade,r.Nom,r.Prénom].filter(Boolean).join(' ').trim());
 if(!roster[s].length)throw Error('Feuille incomplète : '+s);
 }save('roster',roster);render();msg('Liste importée sur ce téléphone.');
 }catch(e){msg(e.message)}};
const clock=d=>[d.getHours(),d.getMinutes()].map(n=>String(n).padStart(2,'0')).join(':');
el('openForm').onclick=()=>{
 if(draft)return;
 const context=Object.fromEntries(['section','student','evaluator','exercise'].map(k=>[k,el(k).value.trim()]));
 if(Object.values(context).some(v=>!v))return msg('Renseignez la séance et sélectionnez un élève.');
 const now=new Date();draft={...context,id:crypto.randomUUID()};
 el('title').textContent=context.student+' · '+context.exercise;el('form').reset();
 el('date').value=new Date(now-now.getTimezoneOffset()*60000).toISOString().slice(0,10);el('start').value=clock(now);
 el('form').hidden=false;el('form').scrollIntoView();};
el('cancel').onclick=()=>{draft=null;el('form').hidden=true};
el('form').onsubmit=e=>{e.preventDefault();if(!draft)return;
 const row={...draft};for(const k of ['date','start','end','score','grade','mission','comments'])row[k]=el(k).value;
 for(const key of keys)row[key]=el('form').elements.namedItem(key).value;
 row.score=Number(row.score);row.end||=clock(new Date());
 try{save('row:'+row.id,row)}catch{return msg('Stockage indisponible. Gardez cette fiche ouverte.')}
 el('cancel').click();render();msg('Évaluation enregistrée sur ce téléphone.');sync();};
async function api(action,key,row){
 const url=el('url').value.trim();
 if(!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url))throw Error('Adresse Apps Script requise.');
 const result=await fetch(url,{method:'POST',body:JSON.stringify({action,key,row}),signal:AbortSignal.timeout(20000),credentials:'omit'});
 const data=await result.json();if(!data.ok)throw Error(data.error||'Accès refusé.');return data;
}
async function sync(){
 if(busy||!navigator.onLine)return;busy=true;
 try{for(const r of records().filter(r=>!r.sent)){
 if(r[keys[0]]){
 const version=await fetch(el('url').value,{cache:'no-store',signal:AbortSignal.timeout(15000)}).then(res=>res.json());
 if(version.version!==2)throw Error('Mettre à jour le déploiement Apps Script.');
 }
 const data=await api('save',el('key').value,Object.fromEntries(fields.map(k=>[k,r[k]])));
 if(data.id!==r.id)throw Error('Confirmation non reçue.');
 save('row:'+r.id,{...r,sent:true});}render();}
 catch(e){msg('Synchronisation en attente. '+e.message)}finally{busy=false;render()}
}
el('sync').onclick=sync;addEventListener('online',sync);addEventListener('storage',render);
async function digest(key){return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(key))),v=>v.toString(16).padStart(2,'0')).join('')}
el('export').onclick=async()=>{
 el('export').disabled=true;
 try{
 const key=el('admin').value;if(!key)throw Error('Saisissez la clé de consolidation.');
 const hash=await digest(key),url=el('url').value.trim();
 let snapshot=read('snapshot',null),live=false;
 if(snapshot?.url!==url)snapshot=null;
 if(navigator.onLine){try{const data=await api('list',key);
 if(!Array.isArray(data.rows))throw Error('Réponse incomplète.');
 snapshot={rows:data.rows,time:new Date().toISOString(),hash,url};save('snapshot',snapshot);live=true;
 }catch(e){if(e.message==='Accès refusé.')throw e;}}
 if(snapshot&&snapshot.hash!==hash)throw Error('Clé différente de celle de la dernière consolidation.');
 const stamp=snapshot?new Date(snapshot.time).toLocaleString('fr-FR'):'';
 const label=live?'Export consolidé — données centrales récupérées le '+stamp:snapshot?'Export local — dernière consolidation le '+stamp:'Export local — aucune consolidation antérieure';
 const central=new Map((snapshot?.rows||[]).map(r=>[r.id,r])),local=records();
 const count=local.filter(r=>!r.sent&&!central.has(r.id)).length;
 const rows=[...new Map([...local,...central.values()].map(r=>[r.id,r])).values()].sort((a,b)=>a.section.localeCompare(b.section)||a.student.localeCompare(b.student,'fr'));
 const book=XLSX.utils.book_new();
 for(const [name,cols] of [['Synthèse COMBRIG',[1,2,3,4,7,8,9,10,11]],['Détail des critères',[0,1,2,3,4,5,6,10,...keys.map((_,i)=>12+i),9,7,8,11]]]){
 const sheet=XLSX.utils.aoa_to_sheet([[label],[count+' évaluations locales en attente de synchronisation'],[],cols.map(i=>labels[i]),...rows.map(r=>cols.map(i=>r[fields[i]]))]);
 sheet['!cols']=cols.map(i=>({wch:[36,10,33,26,14,10,10,12,18,33,25,60][i]||48}));
 sheet['!autofilter']={ref:XLSX.utils.encode_range({s:{r:3,c:0},e:{r:3+rows.length,c:cols.length-1}})};
 XLSX.utils.book_append_sheet(book,sheet,name);}
 XLSX.writeFile(book,'EMIA-P66-'+(live?'consolide':'local')+'.xlsx');msg(label);render();
 }catch(e){msg(e.message)}finally{el('export').disabled=false}};
render();sync();
if('serviceWorker' in navigator)navigator.serviceWorker.register('./sw.js').then(()=>navigator.serviceWorker.ready).then(()=>el('offline').textContent='Application disponible hors connexion.').catch(()=>el('offline').textContent='Installation hors connexion incomplète.');
