/* Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository). */
(function(){'use strict';
<<<<<<< Updated upstream
var VERSIONE='0.1.7',K='rapportino-v1',M=document.querySelector('main');
var SEZ={personale:['Personale presente',['Cognome e nome','Impresa','Mansione','Ore']],
=======
var VERSIONE='0.2.0',K='rapportino-v1',M=document.querySelector('main');
var SEZ={personale:['Personale presente',['Cognome e nome','Impresa','Mansione','Ore','Qualifica']],
>>>>>>> Stashed changes
categorie:['Categorie di lavoro',['Tipologia di lavoro','N. addetti','Ore totali']],
materiali:['Materiali impiegati',['Materiale','Unità di misura','Quantità','Fornitore','N. DDT']],
mezzi:['Mezzi impiegati',['Mezzo o utensile','Nolo da / proprietà','Ore']]};
var METEO=['','Sereno.','Poco nuvoloso.','Nuvoloso.','Pioggia leggera.','Pioggia','Pioggia intensa.','Temporale.','Grandine.','Nevicata leggera.','Nevicata.','Nevicata intensa.','Nebbia.'];
function leggi(){try{return JSON.parse(localStorage.getItem(K))}catch(e){return null}}
var S=leggi()||{rev:0,attivo:'',cantieri:{}};
function id(){return Date.now().toString(36)+Math.random().toString(36).slice(2,6)}
function salva(){var o=leggi();if(o&&o.rev>S.rev){for(var c in o.cantieri){var m=S.cantieri[c]||(S.cantieri[c]=o.cantieri[c]);for(var k in o.cantieri[c].r){var x=o.cantieri[c].r[k];if(!m.r[k]||m.r[k].mod<x.mod)m.r[k]=x}}S.rev=o.rev}
S.rev++;try{localStorage.setItem(K,JSON.stringify(S))}catch(e){alert('Salvataggio non riuscito: memoria piena o bloccata.')}}
function el(t,a,p){var e=document.createElement(t);Object.assign(e,a||{});(p||M).appendChild(e);return e}
function btn(t,f,c,p){return el('button',{textContent:t,onclick:f,className:c||''},p)}
function campo(lab,v,f,p,tipo){var l=el('label',{textContent:lab+':'},p),i=el(tipo==='textarea'?'textarea':'input',{},l);if(tipo&&tipo!=='textarea')i.type=tipo;i.value=v||'';i.oninput=()=>f(i.value);return i}
function ordinati(c){return Object.values(c.r).sort((a,b)=>b.data.localeCompare(a.data)||b.foglio-a.foglio)}
var vista='',aperta=null,aggiorna=()=>{},protetta;
function mostraMemoria(){var p=document.getElementById('stato-memoria');if(!p)return;p.className=protetta===false||protetta===null?'nota alert':'nota';
 p.textContent='Memoria del browser: '+(protetta===undefined?'verifica in corso.':protetta===true?'protetta.':protetta===false?'non protetta, il browser può cancellare questi dati. Salva copia spesso.':'protezione non verificabile. Salva copia spesso.')}
function num(v){return parseFloat(String(v||'').replace(',','.'))||0}
var decimale=c=>c.startsWith('Ore')||c==='Quantità',f2=v=>num(v).toFixed(2).replace('.',',');
<<<<<<< Updated upstream
function controlli(r){var e=[],w=[],pieni=k=>r[k].filter(x=>x.some(Boolean)),P=pieni('personale'),L=pieni('categorie'),somma=(a,j)=>a.reduce((t,x)=>t+num(x[j]),0),visti={},op=somma(P,3),ol=somma(L,2),max=P.map(x=>num(x[3])).sort((a,b)=>b-a);
 P.forEach(x=>{var n=(x[0]||'').trim(),h=num(x[3]),chi=n||'Operaio senza nome';if(!n)e.push('Personale: manca un nome.');else if(visti[n.toLowerCase()])e.push(n+' compare più volte.');visti[n.toLowerCase()]=1;if(h<=0||h>24)e.push(chi+': ore mancanti o non valide.')});
 L.forEach(x=>{var t=x[0]||'Lavorazione senza descrizione',a=num(x[1]),h=num(x[2]);if(!x[0])e.push('Manca la descrizione di una lavorazione.');if(a<1||a%1)e.push(t+': numero addetti mancante o non valido.');else if(a>P.length)e.push(t+': '+a+' addetti, ma il personale registrato è di '+P.length+'.');else if(h>max.slice(0,a).reduce((s,v)=>s+v,0)+.001)w.push(t+': '+f2(h)+' ore sono troppe per '+a+' addetti.');if(h<=0)e.push(t+': mancano le ore.')});
=======
var QUAL=['Specializzato','Qualificato','Comune'];
function qualifica(r,n){var p=r.personale.find(x=>(x[0]||'').trim()===n);return p&&p[4]||''}
function somme(riga){var d=riga[3]||[];riga[1]=d.length?String(d.length):'';riga[2]=d.length?String(Math.round(d.reduce((t,x)=>t+num(x[1]),0)*100)/100):''}
function operai(r,riga,p,fatto){p.textContent='';var d=riga[3]||[],nomi=new Set(r.personale.map(x=>(x[0]||'').trim()).concat(d.map(x=>x[0])).filter(Boolean));
 if(nomi.size)el('p',{textContent:'Ore per operaio in questa lavorazione:'},p);
 nomi.forEach(n=>{var v=(riga[3]||[]).find(x=>x[0]===n),q=qualifica(r,n),i=campo(n+(q?' ('+q+')':''),v?v[1]:'',v=>{var a=(riga[3]||[]).filter(x=>x[0]!==n);if(num(v)>0)a.push([n,v]);riga[3]=a;somme(riga);fatto()},p,'number');i.step=.01;i.min=0})}
function controlli(r){var e=[],w=[],pieni=k=>r[k].filter(x=>x.some(Boolean)),P=pieni('personale'),L=pieni('categorie'),somma=(a,j)=>a.reduce((t,x)=>t+num(x[j]),0),visti={},op=somma(P,3),ol=somma(L,2),max=P.map(x=>num(x[3])).sort((a,b)=>b-a);
 P.forEach(x=>{var n=(x[0]||'').trim(),h=num(x[3]),chi=n||'Operaio senza nome';if(!n)e.push('Personale: manca un nome.');else if(visti[n.toLowerCase()])e.push(n+' compare più volte.');visti[n.toLowerCase()]=1;if(h<=0||h>24)e.push(chi+': ore mancanti o non valide.')});
 L.forEach(x=>{var t=x[0]||'Lavorazione senza descrizione',a=num(x[1]),h=num(x[2]);if(!x[0])e.push('Manca la descrizione di una lavorazione.');if(a<1||a%1)e.push(t+': numero addetti mancante o non valido.');else if(a>P.length)e.push(t+': '+a+' addetti, ma il personale registrato è di '+P.length+'.');else if(h>max.slice(0,a).reduce((s,v)=>s+v,0)+.001)w.push(t+': '+f2(h)+' ore sono troppe per '+a+' addetti.');if(h<=0)e.push(t+': mancano le ore.')});
 var det=L.flatMap(x=>x[3]||[]);
 if(det.length){var nomi=P.map(x=>(x[0]||'').trim());P.forEach(x=>{var n=(x[0]||'').trim(),h=det.filter(d=>d[0]===n).reduce((t,d)=>t+num(d[1]),0);if(n&&Math.abs(h-num(x[3]))>.001)w.push(n+': '+f2(x[3])+' ore di presenza, '+f2(h)+' nelle lavorazioni.')});
  new Set(det.map(d=>d[0])).forEach(n=>{if(!nomi.includes(n))e.push(n+': ore in una lavorazione ma assente dal personale.')})}
>>>>>>> Stashed changes
 if(Math.abs(op-ol)>.001)w.push('Ore del personale ('+f2(op)+') diverse dalle ore delle lavorazioni ('+f2(ol)+').');
 pieni('materiali').forEach(x=>{if(!x[0]||num(x[2])<=0)e.push((x[0]||'Materiale senza nome')+': indicare materiale e quantità.')});
 pieni('mezzi').forEach(x=>{if(!x[0]||num(x[2])<=0||num(x[2])>24)e.push((x[0]||'Mezzo senza nome')+': indicare mezzo e ore valide.')});
 return{errori:e,avvisi:w,op:op,ol:ol}}
function fila(p){return el('div',{className:'f'},p)}
function home(){vista='';M.textContent='';var C=S.cantieri[S.attivo];
 var f1=fila(),s=el('select',{ariaLabel:'Cantiere'},f1);for(var k in S.cantieri)el('option',{value:k,textContent:S.cantieri[k].nome},s);s.value=S.attivo;s.onchange=()=>{S.attivo=s.value;salva();home()};
 btn('Nuovo cantiere',()=>{var n=(prompt('Lavori di:')||'').trim();if(n){S.attivo=id();S.cantieri[S.attivo]={nome:n,r:{}};salva();home()}},'',f1);
 if(C){var f2b=fila();btn('+ Rapporto di oggi',()=>nuovo(C),'c',f2b);btn('Salva copia',()=>esporta(C),'p',f2b);
  ordinati(C).forEach(r=>btn(r.data.split('-').reverse().join('/')+' · n. '+r.foglio+(r.impresa?' · '+r.impresa:''),()=>scheda(C,r)));}
 var f=el('input',{type:'file',accept:'.json,.zip,.txt'},el('label',{textContent:'Ripristina da file:'}));f.onchange=()=>ripristina(f.files[0]).catch(e=>alert('Ripristino non riuscito: '+e.message));
 el('p',{id:'stato-memoria'});mostraMemoria()}
function nuovo(C){var t=ordinati(C),u=t[0],d=new Date(),oggi=new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);
 var r={id:id(),data:oggi,foglio:Math.max(0,...t.map(x=>+x.foglio||0))+1,impresa:u?u.impresa:'',meteo:'',note:'',mod:''};
 for(var k in SEZ)r[k]=[];C.r[r.id]=r;tocca(r);scheda(C,r)}
function tocca(r){r.mod=new Date().toISOString();salva();aggiorna()}
function scheda(C,r){var y=vista===r.id?scrollY:0;vista=r.id;M.textContent='';btn('Indietro',home);var barra=el('div',{id:'barra'});
 var set=k=>v=>{r=C.r[r.id]||r;r[k]=v;tocca(r)};
 var f3=fila();campo('Data',r.data,v=>v&&set('data')(v),f3,'date');campo('Foglio n.',r.foglio,set('foglio'),f3,'number');var f4=fila();campo('Impresa',r.impresa,set('impresa'),f4);
 var m=el('select',{},el('label',{textContent:'Meteo:'},f4));METEO.forEach(x=>el('option',{value:x,textContent:x},m));m.value=r.meteo;m.onchange=()=>set('meteo')(m.value);
 var prima=ordinati(C).find(x=>x.id!==r.id&&x.data<=r.data&&x.impresa===r.impresa);
 if(prima)btn('Copia personale e mezzi dal precedente',()=>{if((r.personale.length||r.mezzi.length)&&!confirm('Sostituire personale e mezzi già inseriti?'))return;['personale','mezzi'].forEach(k=>r[k]=JSON.parse(JSON.stringify(prima[k])));tocca(r);scheda(C,r)});
 for(let k in SEZ){let[titolo,col]=SEZ[k];el('h2',{textContent:titolo});
<<<<<<< Updated upstream
  r[k].forEach((riga,n)=>{var box=el('details',{className:'r',open:riga===aperta}),sm=el('summary',{},box),titola=()=>{sm.textContent=(n+1)+'. '+(riga.filter(Boolean).join(' · ')||'da compilare')};titola();
   box.ontoggle=()=>{if(box.open){aperta=riga;M.querySelectorAll('details.r').forEach(x=>{if(x!==box)x.open=false})}};col.forEach((c,j)=>{var i=campo(c,riga[j],v=>{riga[j]=v;titola();tocca(r)},box,c.startsWith('Ore')?'number':'');if(decimale(c)){if(c.startsWith('Ore')){i.step=.01;i.min=0}else i.inputMode='decimal';
    i.onchange=()=>{if(!i.value||isNaN(parseFloat(i.value.replace(',','.'))))return;riga[j]=String(Math.round(num(i.value)*100)/100);i.value=riga[j];titola();tocca(r)}}
    var l=el('datalist',{id:'d'+k+n+j},box);new Set(Object.values(C.r).flatMap(x=>x[k].map(y=>y[j])).filter(Boolean)).forEach(v=>el('option',{value:v},l));if(!c.startsWith('Ore'))i.setAttribute('list',l.id)});
=======
  r[k].forEach((riga,n)=>{var box=el('details',{className:'r',open:riga===aperta}),sm=el('summary',{},box),titola=()=>{sm.textContent=(n+1)+'. '+(riga.slice(0,col.length).filter(Boolean).join(' · ')||'da compilare')};titola();
   var op,ins=[],dett=()=>{if(k!=='categorie')return;var blocca=()=>ins.slice(1).forEach(i=>i.readOnly=!!(riga[3]||[]).length);operai(C.r[r.id]||r,riga,op,()=>{ins[1].value=riga[1];ins[2].value=riga[2];blocca();titola();tocca(r)});blocca()};
   box.ontoggle=()=>{if(box.open){dett();aperta=riga;M.querySelectorAll('details.r').forEach(x=>{if(x!==box)x.open=false})}};col.forEach((c,j)=>{var i=campo(c,riga[j],v=>{riga[j]=v;titola();tocca(r)},box,c.startsWith('Ore')?'number':'');ins[j]=i;if(k==='personale'&&!j){var prec;i.onfocus=()=>prec=i.value.trim();i.onchange=()=>{var nu=i.value.trim();if(prec&&nu)r.categorie.forEach(x=>(x[3]||[]).forEach(d=>{if(d[0]===prec)d[0]=nu}));prec=nu;tocca(r)}}if(decimale(c)){if(c.startsWith('Ore')){i.step=.01;i.min=0}else i.inputMode='decimal';
    i.onchange=()=>{if(!i.value||isNaN(parseFloat(i.value.replace(',','.'))))return;riga[j]=String(Math.round(num(i.value)*100)/100);i.value=riga[j];titola();tocca(r)}}
    var l=el('datalist',{id:'d'+k+n+j},box);new Set((c==='Qualifica'?QUAL:[]).concat(Object.values(C.r).flatMap(x=>x[k].map(y=>y[j]))).filter(Boolean)).forEach(v=>el('option',{value:v},l));if(!c.startsWith('Ore'))i.setAttribute('list',l.id)});
   op=el('div',{},box);if(box.open)dett();
>>>>>>> Stashed changes
   btn('Togli riga',()=>{if(confirm('Togliere la riga?')){r[k].splice(n,1);tocca(r);scheda(C,r)}},'',box)});
  btn('Aggiungi riga',()=>{aperta=[];r[k].push(aperta);tocca(r);scheda(C,r);var d=M.querySelector('details.r[open]');d.scrollIntoView();d.querySelector('input').focus({preventScroll:true})},'p')}
 campo('Note',r.note,set('note'),M,'textarea');
 var f=el('input',{type:'file',accept:'image/*'},el('label',{textContent:'Aggiungi foto:'})),g=el('div');f.setAttribute('capture','environment');
 f.onchange=()=>FotoStore.preparaImmagine(f.files[0]).then(b=>FotoStore.aggiungi(S.attivo,r.id,b)).then(()=>scheda(C,r)).catch(e=>alert(e.message));
 FotoStore.elencaPerGiorno(S.attivo,r.id).then(a=>a.forEach(x=>el('img',{src:URL.createObjectURL(x.blob),alt:'Foto, tocca per eliminare',onclick:()=>{if(confirm('Eliminare la foto?'))FotoStore.elimina(x.id).then(()=>scheda(C,r))}},g))).catch(()=>{});
 var box=el('div',{id:'errori'});
 aggiorna=()=>{var c=controlli(C.r[r.id]||r);barra.textContent='Ore: personale '+f2(c.op)+' · lavorazioni '+f2(c.ol)+' · '+(c.errori.length||c.avvisi.length?(c.errori.length+c.avvisi.length)+' da verificare':'controlli superati');barra.className=c.errori.length||c.avvisi.length?'ko':'ok';box.textContent='';c.errori.concat(c.avvisi).forEach(t=>el('p',{textContent:t},box))};aggiorna();
 var fine=fila();btn('Indietro',home,'',fine);btn('Stampa o PDF',()=>stampa(C,r),'p',fine);
 btn('Elimina',()=>{if(confirm('Eliminare il rapporto e le sue foto?')){delete C.r[r.id];FotoStore.eliminaPerGiorno(S.attivo,r.id).catch(()=>{});salva();home()}},'e',fine);scrollTo(0,y)}
var privacy=()=>confirm('Il file contiene dati personali (nomi e ore). Condividerlo solo con chi ha titolo a riceverlo. Continuare?');
function stampa(C,r){var c=controlli(r);c.avvisi=c.errori.concat(c.avvisi);if(!privacy())return;var P=document.getElementById('stampa');P.textContent='';
 el('h1',{textContent:'Rapporto giornaliero del cantiere'},P);
 el('p',{textContent:'Lavori di: '+C.nome},P);el('p',{textContent:'Data: '+r.data.split('-').reverse().join('/')+'   Foglio n. '+r.foglio+'   Impresa: '+(r.impresa||'')+'   Meteo: '+r.meteo},P);
 if(c.avvisi.length){var av=el('div',{className:'avviso'},P);el('strong',{textContent:'ATTENZIONE: dati da verificare'},av);c.avvisi.forEach(t=>el('div',{textContent:t},av))}
<<<<<<< Updated upstream
 for(var k in SEZ){if(!r[k].length)continue;var[t,col]=SEZ[k];el('h3',{textContent:t},P);var tb=el('table',{},P);[col,...r[k]].forEach((riga,n)=>{var tr=el('tr',{},tb);col.forEach((c,j)=>el(n?'td':'th',{textContent:n&&decimale(c)&&!isNaN(parseFloat(riga[j]))?f2(riga[j]):riga[j]||''},tr))})}
=======
 for(var k in SEZ){if(!r[k].length)continue;var[t,col]=SEZ[k];el('h3',{textContent:t},P);var tb=el('table',{},P);[col,...r[k]].forEach((riga,n)=>{var tr=el('tr',{},tb);col.forEach((c,j)=>el(n?'td':'th',{textContent:n&&decimale(c)&&!isNaN(parseFloat(riga[j]))?f2(riga[j]):riga[j]||''},tr));if(k==='categorie'&&n&&riga[3]&&riga[3].length)el('td',{colSpan:3,textContent:riga[3].map(d=>d[0]+(qualifica(r,d[0])?' ('+qualifica(r,d[0])+')':'')+': '+f2(d[1])+' ore').join('; ')},el('tr',{},tb))})}
>>>>>>> Stashed changes
 if(r.note){el('h3',{textContent:'Note'},P);el('p',{textContent:r.note},P).style.whiteSpace='pre-wrap'}
 el('p',{textContent:'Per l’esecutore: ______________________     Per il committente: ______________________'},P).style.marginTop='3em';
 FotoStore.elencaPerGiorno(S.attivo,r.id).catch(()=>[]).then(a=>Promise.all(a.map(x=>{var i=el('img',{src:URL.createObjectURL(x.blob)},P);return i.decode().catch(()=>{})}))).then(()=>print())}
async function esporta(C){if(!privacy())return;var voci=[],foto=[];
 try{foto=await FotoStore.elencaPerCantiere(S.attivo)}catch(e){alert('Foto non leggibili: la copia contiene solo i testi.')}
 var j=JSON.stringify({schema_version:'1',origine:'rapportino',cantiere:C.nome,rapporti:Object.values(C.r)});
 var blob=new Blob([j],{type:'application/json'}),ext='json';
 if(foto.length){voci.push({percorso:'rapportino.json',dati:new TextEncoder().encode(j)});for(var x of foto)if(C.r[x.giorno])voci.push({percorso:'foto/'+x.giorno+'/'+x.id+'.jpg',dati:new Uint8Array(await x.blob.arrayBuffer())});
  blob=ZipStore.creaZip(voci);ext='zip'}
 var a=el('a',{href:URL.createObjectURL(blob),download:'rapportino-'+C.nome.replace(/\W+/g,'-')+'.'+ext});a.click();a.remove()}
async function ripristina(file){var b=await file.arrayBuffer(),voci=[],testo;
 if(new Uint8Array(b)[0]===80){voci=await ZipStore.leggiZip(b);var v=voci.find(x=>x.percorso==='rapportino.json');if(!v)throw Error('archivio non valido');testo=new TextDecoder().decode(v.dati)}else testo=new TextDecoder().decode(b);
 var d=JSON.parse(testo);if(d.origine!=='rapportino')throw Error('non è un file di Rapportino');
 if(!confirm('Ripristinare '+d.rapporti.length+' rapporti di "'+d.cantiere+'"? Quelli già presenti saranno sostituiti.'))return;
 var k=Object.keys(S.cantieri).find(c=>S.cantieri[c].nome===d.cantiere)||id();S.cantieri[k]=S.cantieri[k]||{nome:d.cantiere,r:{}};d.rapporti.forEach(r=>S.cantieri[k].r[r.id]=r);S.attivo=k;salva();
 var gia=voci.length>1?(await FotoStore.elencaPerCantiere(k)):[];
 for(var x of voci){var p=x.percorso.split('/');if(p[0]!=='foto')continue;var blob=new Blob([x.dati],{type:'image/jpeg'});if(!gia.some(g=>g.giorno===p[1]&&g.blob.size===blob.size))await FotoStore.aggiungi(k,p[1],blob)}
 home()}
var TEMI=['auto','chiaro','scuro'],TK='rapportino-tema',bt=document.getElementById('tema'),tema='auto';
try{tema=localStorage.getItem(TK)||'auto'}catch(e){}
function applicaTema(){if(TEMI.indexOf(tema)<0)tema='auto';if(tema==='auto')document.documentElement.removeAttribute('data-tema');else document.documentElement.setAttribute('data-tema',tema);bt.textContent='Tema: '+(tema==='auto'?'automatico':tema)}
bt.onclick=()=>{tema=TEMI[(TEMI.indexOf(tema)+1)%3];try{localStorage.setItem(TK,tema)}catch(e){}applicaTema()};applicaTema();
document.getElementById('ver').textContent=VERSIONE;
var st=navigator.storage;
(st&&st.persisted?st.persisted().then(p=>p?true:(st.persist?st.persist():false)).catch(()=>null):Promise.resolve(null)).then(p=>{protetta=p;mostraMemoria()});
if('serviceWorker' in navigator)navigator.serviceWorker.register('sw.js');
home();})();
