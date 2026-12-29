/* Copyright (C) Giuseppe Vizziello - supporto@leeno.org. Licenza LGPL 2.1 (vedi LICENSE nella radice del repository). */
(function(){'use strict';
var VERSIONE='0.8.0',K='rapportino-v1',M=document.querySelector('main');
var SEZ={personale:['Personale presente',['Cognome e nome','Impresa','Mansione','Ore','Qualifica / Mansione']],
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
var QUAL=['Specializzato','Qualificato','Comune'],UM=['m','m²','m³','kg','t','cad','a corpo'];
/* categorie: [tipologia, addetti, ore, ore per operaio, quantità prodotta, unità di misura] */
var prodotta=x=>[x[4]?f2(x[4]):'',x[5]||''].filter(Boolean).join(' ');
function qualifica(r,n){var p=r.personale.find(x=>(x[0]||'').trim()===n);return p&&(p[4]||p[2])||''}
function somme(riga){var d=riga[3]||[];riga[1]=d.length?String(d.length):'';riga[2]=d.length?String(Math.round(d.reduce((t,x)=>t+num(x[1]),0)*100)/100):''}
function operai(r,riga,p,fatto){p.textContent='';var d=riga[3]||[],nomi=new Set(r.personale.map(x=>(x[0]||'').trim()).concat(d.map(x=>x[0])).filter(Boolean));
 if(nomi.size)el('p',{textContent:'Ore per operaio in questa lavorazione:'},p);
 nomi.forEach(n=>{var v=(riga[3]||[]).find(x=>x[0]===n),q=qualifica(r,n),i=campo(n+(q?' ('+q+')':''),v?v[1]:'',v=>{var a=(riga[3]||[]).filter(x=>x[0]!==n);if(num(v)>0)a.push([n,v]);riga[3]=a;somme(riga);fatto()},p,'number');i.step=.01;i.min=0})}
function controlli(r){var e=[],w=[],pieni=k=>r[k].filter(x=>x.some(Boolean)),P=pieni('personale'),L=pieni('categorie'),somma=(a,j)=>a.reduce((t,x)=>t+num(x[j]),0),visti={},op=somma(P,3),ol=somma(L,2),max=P.map(x=>num(x[3])).sort((a,b)=>b-a);
 P.forEach(x=>{var n=(x[0]||'').trim(),h=num(x[3]),chi=n||'Operaio senza nome';if(!n)e.push('Personale: manca un nome.');else if(visti[n.toLowerCase()])e.push(n+' compare più volte.');visti[n.toLowerCase()]=1;if(h<=0||h>24)e.push(chi+': ore mancanti o non valide.')});
 L.forEach(x=>{var t=x[0]||'Lavorazione senza descrizione',a=num(x[1]),h=num(x[2]);if(!x[0])e.push('Manca la descrizione di una lavorazione.');if(a<1||a%1)e.push(t+': numero addetti mancante o non valido.');else if(a>P.length)e.push(t+': '+a+' addetti, ma il personale registrato è di '+P.length+'.');else if(h>max.slice(0,a).reduce((s,v)=>s+v,0)+.001)w.push(t+': '+f2(h)+' ore sono troppe per '+a+' addetti.');if(h<=0)e.push(t+': mancano le ore.');if((x[4]||x[5])&&(num(x[4])<=0||!x[5]))e.push(t+': indicare quantità prodotta e unità di misura.')});
 var det=L.flatMap(x=>x[3]||[]);
 if(det.length){var nomi=P.map(x=>(x[0]||'').trim());P.forEach(x=>{var n=(x[0]||'').trim(),h=det.filter(d=>d[0]===n).reduce((t,d)=>t+num(d[1]),0);if(n&&Math.abs(h-num(x[3]))>.001)w.push(n+': '+f2(x[3])+' ore di presenza, '+f2(h)+' nelle lavorazioni.')});
  new Set(det.map(d=>d[0])).forEach(n=>{if(!nomi.includes(n))e.push(n+': ore in una lavorazione ma assente dal personale.')})}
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
 if(C)btn('Elimina cantiere',()=>eliminaCantiere(C),'elimina');
 el('p',{id:'stato-memoria'});mostraMemoria()}
function eliminaCantiere(C){var k=S.attivo;
 if(!confirm('Eliminare il cantiere "'+C.nome+'" con '+(Object.keys(C.r).length===1?'1 rapporto':Object.keys(C.r).length+' rapporti')+' e le foto? L\'operazione non si può annullare: se servono, prima usa "Salva copia".'))return;
 salva();/* prima unisce le modifiche di altre schede, che altrimenti ripristinerebbero il cantiere */
 delete S.cantieri[k];S.attivo=Object.keys(S.cantieri)[0]||'';salva();FotoStore.eliminaPerCantiere(k).catch(()=>alert('Le foto del cantiere non sono state eliminate.'));home()}
function nuovo(C){var t=ordinati(C),u=t[0],d=new Date(),oggi=new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);
 var r={id:id(),data:oggi,foglio:Math.max(0,...t.map(x=>+x.foglio||0))+1,impresa:u?u.impresa:'',meteo:'',note:'',mod:''};
 for(var k in SEZ)r[k]=[];C.r[r.id]=r;tocca(r);scheda(C,r)}
function tocca(r){r.mod=new Date().toISOString();salva();aggiorna()}
function scheda(C,r){var y=vista===r.id?scrollY:0;vista=r.id;M.textContent='';var barra=el('div',{id:'barra',tabIndex:0});
 var set=k=>v=>{r=C.r[r.id]||r;r[k]=v;tocca(r)};
 var T=el('details',{className:'card testa',open:!r.impresa}),ts=el('summary',{},T),titT=()=>{var x=C.r[r.id]||r;ts.textContent=[x.data.split('-').reverse().join('/'),'n. '+x.foglio,x.impresa,x.meteo.replace(/\.$/,'')].filter(Boolean).join(' · ')};titT();T.addEventListener('input',titT);T.addEventListener('change',titT);
 var f3=fila(T);campo('Data',r.data,v=>v&&set('data')(v),f3,'date');campo('Foglio n.',r.foglio,set('foglio'),f3,'number');var f4=fila(T);campo('Impresa',r.impresa,set('impresa'),f4);
 var m=el('select',{},el('label',{textContent:'Meteo:'},f4));METEO.forEach(x=>el('option',{value:x,textContent:x},m));m.value=r.meteo;m.onchange=()=>set('meteo')(m.value);
 var prima=ordinati(C).find(x=>x.id!==r.id&&x.data<=r.data&&x.impresa===r.impresa);
 if(prima)btn('Copia personale e mezzi dal precedente',()=>{if((r.personale.length||r.mezzi.length)&&!confirm('Sostituire personale e mezzi già inseriti?'))return;['personale','mezzi'].forEach(k=>r[k]=JSON.parse(JSON.stringify(prima[k])));tocca(r);scheda(C,r)},'',T);
 for(let k in SEZ){let[titolo,col]=SEZ[k];var h=el('div',{className:'sez'}),tt=el('h2',{textContent:titolo},h),tot=el('span',{},h),sec=el('div',{className:'card'});var ore=()=>{var j=col.findIndex(c=>c.startsWith('Ore'));tot.textContent=r[k].length&&j>=0?f2(r[k].reduce((t,x)=>t+num(x[j]),0))+' h':''};ore();sec.addEventListener('input',ore);
  let aggiungi=()=>{aperta=[];r[k].push(aperta);tocca(r);scheda(C,r);var d=M.querySelector('details.r[open]');d.scrollIntoView();d.querySelector('input').focus({preventScroll:true})};
  r[k].forEach((riga,n)=>{var box=el('details',{className:'r',open:riga===aperta},sec),sm=el('summary',{},box),titola=()=>{sm.textContent='';var j=col.findIndex(c=>c.startsWith('Ore')),sx=riga.slice(0,col.length).filter((v,i)=>v&&i!==j);if(k==='personale')sx=[riga[0],riga[4]||riga[2]].filter(Boolean);if(k==='categorie')sx=[riga[0],riga[1]?riga[1]+' addetti':'',prodotta(riga)].filter(Boolean);el('span',{textContent:sx.join(' · ')||'da compilare'},sm);if(j>=0&&riga[j])el('b',{textContent:f2(riga[j])+' h'},sm)};titola();
   var op,ins=[],dett=()=>{if(k!=='categorie')return;var blocca=()=>ins.slice(1).forEach(i=>i.readOnly=!!(riga[3]||[]).length);operai(C.r[r.id]||r,riga,op,()=>{ins[1].value=riga[1];ins[2].value=riga[2];blocca();titola();tocca(r)});blocca()};
   box.ontoggle=()=>{if(box.open){dett();aperta=riga;M.querySelectorAll('details.r').forEach(x=>{if(x!==box)x.open=false})}};/* personale: Mansione e Qualifica sono un campo solo, in posizione 4; la 2 resta per i dati già salvati */
   /* coppia: campi sulla stessa riga; l'impresa della persona (posizione 1) non si compila più */
   var gruppi={personale:[[4,3]],categorie:[[1,2]],materiali:[[0,2,1],[3,4]],mezzi:[[0,2]]}[k],file=[];
   ({personale:[0,4,3],materiali:[0,2,1,3,4],mezzi:[0,2,1]}[k]||col.map((c,j)=>j)).forEach(j=>{var c=col[j],unito=k==='personale'&&j===4;var g=gruppi.findIndex(x=>x.includes(j));var i=campo(c,unito?riga[4]||riga[2]:riga[j],v=>{riga[j]=v;if(unito)riga[2]='';titola();tocca(r)},g<0?box:file[g]||(file[g]=fila(box)),c.startsWith('Ore')?'number':'');ins[j]=i;if(c==='Ore'&&g>=0)i.parentNode.className='ore';if(c==='Materiale')i.parentNode.className='largo';if(k==='personale'&&!j){var prec;i.onfocus=()=>prec=i.value.trim();i.onchange=()=>{var nu=i.value.trim();if(prec&&nu)r.categorie.forEach(x=>(x[3]||[]).forEach(d=>{if(d[0]===prec)d[0]=nu}));prec=nu;tocca(r)}}if(decimale(c)){if(c.startsWith('Ore')){i.step=.01;i.min=0}else i.inputMode='decimal';
    i.onchange=()=>{if(!i.value||isNaN(parseFloat(i.value.replace(',','.'))))return;riga[j]=String(Math.round(num(i.value)*100)/100);i.value=riga[j];titola();tocca(r)}}
    var l=el('datalist',{id:'d'+k+n+j},box);new Set((unito?QUAL:[]).concat(Object.values(C.r).flatMap(x=>x[k].map(y=>unito?y[4]||y[2]:y[j]))).filter(Boolean)).forEach(v=>el('option',{value:v},l));if(!c.startsWith('Ore'))i.setAttribute('list',l.id)});
   if(k==='categorie'){var fq=fila(box),q=campo('Quantità prodotta',riga[4],v=>{riga[4]=v;titola();tocca(r)},fq);q.inputMode='decimal';
    q.onchange=()=>{if(!q.value||isNaN(parseFloat(q.value.replace(',','.'))))return;riga[4]=String(Math.round(num(q.value)*100)/100);q.value=riga[4];titola();tocca(r)};
    var u=campo('Unità di misura',riga[5],v=>{riga[5]=v;titola();tocca(r)},fq),lu=el('datalist',{id:'um'+n},box);
    new Set(UM.concat(Object.values(C.r).flatMap(x=>x.categorie.map(y=>y[5]))).filter(Boolean)).forEach(v=>el('option',{value:v},lu));u.setAttribute('list',lu.id)}
   op=el('div',{},box);if(box.open)dett();
   var pulsanti=fila(box);btn('+ Aggiungi',aggiungi,'p',pulsanti);btn('Togli riga',()=>{if(confirm('Togliere la riga?')){r[k].splice(n,1);tocca(r);scheda(C,r)}},'togli',pulsanti)});
  btn('+ Aggiungi',aggiungi,'p piu',h);if(!r[k].length)sec.remove()}
 campo('Note',r.note,set('note'),M,'textarea');
 var f=el('input',{type:'file',accept:'image/*'},el('label',{textContent:'Aggiungi foto:'})),g=el('div');f.setAttribute('capture','environment');
 f.onchange=()=>FotoStore.preparaImmagine(f.files[0]).then(b=>FotoStore.aggiungi(S.attivo,r.id,b)).then(()=>scheda(C,r)).catch(e=>alert(e.message));
 FotoStore.elencaPerGiorno(S.attivo,r.id).then(a=>a.forEach(x=>el('img',{src:URL.createObjectURL(x.blob),alt:'Foto, tocca per eliminare',onclick:()=>{if(confirm('Eliminare la foto?'))FotoStore.elimina(x.id).then(()=>scheda(C,r))}},g))).catch(()=>{});
 var box=el('div',{id:'errori',hidden:true});barra.after(box);barra.onclick=()=>box.hidden=!box.hidden;
 aggiorna=()=>{var c=controlli(C.r[r.id]||r);barra.textContent='Ore: personale '+f2(c.op)+' · lavorazioni '+f2(c.ol)+' · '+(c.errori.length||c.avvisi.length?(c.errori.length+c.avvisi.length)+' da verificare (tocca)':'controlli superati');barra.className=c.errori.length||c.avvisi.length?'ko':'ok';box.textContent='';c.errori.concat(c.avvisi).forEach(t=>el('p',{textContent:t},box))};aggiorna();
 var fine=fila();fine.id='azioni';btn('Indietro',home,'',fine);btn('Stampa o PDF',()=>stampa(C,r),'p',fine);
 btn('Elimina rapporto',()=>{if(confirm('Eliminare il rapporto e le sue foto?')){delete C.r[r.id];FotoStore.eliminaPerGiorno(S.attivo,r.id).catch(()=>{});salva();home()}},'elimina',M);scrollTo(0,y)}
var privacy=()=>confirm('Il file contiene dati personali (nomi e ore). Condividerlo solo con chi ha titolo a riceverlo. Continuare?');
/* Stampa: stesse sezioni, colonne e larghezze (mm) del foglio RAPPORTI GIORNALIERI (LeenoRapportinoImport.impagina) */
function stampa(C,r){var c=controlli(r),err=c.errori.concat(c.avvisi);if(!privacy())return;var P=document.getElementById('stampa');P.textContent='';
 var val=v=>String(v==null?'':v),ore=v=>val(v)&&!isNaN(parseFloat(val(v).replace(',','.')))?f2(v):val(v),somma=(a,j)=>f2(a.reduce((t,x)=>t+num(x[j]),0)),pieni=(k,n)=>r[k].filter(x=>x.slice(0,n).some(Boolean));
 function riga(lab,v,p){el('b',{textContent:lab+': '},p);el('span',{textContent:v},p)}
 function tabella(titolo,col,mm,righe,destra,totale){if(!righe.length)return;var tot=mm.reduce((a,b)=>a+b,0),tb=el('table',{},P);var g=el('colgroup',{},tb);mm.forEach(w=>el('col',{},g).style.width=(w*100/tot)+'%');
  var th=el('thead',{},tb);el('th',{colSpan:col.length,textContent:titolo,className:'t'},el('tr',{},th));if(col.join('')){var h=el('tr',{},th);col.forEach((x,j)=>el('th',{textContent:x,className:destra.includes(j)?'n':''},h))}
  var body=el('tbody',{},tb);righe.forEach(x=>{var tr=el('tr',{},body);x.forEach((v,j)=>el('td',{textContent:v,className:destra.includes(j)?'n':''},tr))});
  if(totale!==undefined){var tr=el('tr',{className:'tot'},body);el('td',{colSpan:col.length-1,textContent:totale[0]},tr);el('td',{textContent:totale[1],className:'n'},tr)}}
 el('h1',{textContent:'RAPPORTO GIORNALIERO DI CANTIERE'},P);
 riga('Lavori di',C.nome,el('p',{},P));var p=el('p',{},P);riga('Data',r.data.split('-').reverse().join('/'),p);el('span',{textContent:'\u2003\u2003'},p);riga('Foglio n.',val(r.foglio),p);
 riga('Impresa',val(r.impresa),el('p',{},P));riga('Meteo',val(r.meteo).replace(/\.$/,''),el('p',{},P));
 var persone=pieni('personale',5),lavori=r.categorie.filter(x=>[0,1,2,4,5].some(j=>x[j]));
 tabella('PERSONALE PRESENTE',['Cognome e nome','Qualifica / Mansione','Ore'],[100,64,18],persone.map(x=>[val(x[0]),x[4]||x[2]||'',ore(x[3])]),[2],['Totale ore personale',somma(persone,3)]);
 var quote={},ripartito=false,L=lavori.map(x=>{var d=x[3]||[];d.forEach(y=>{ripartito=true;var n=val(y[0]).trim();quote[n]=(quote[n]||0)+num(y[1])});return[[val(x[0]),prodotta(x)&&'Quantità prodotta: '+prodotta(x)].filter(Boolean).join('\n'),d.map(y=>y[0]+': '+f2(y[1])+' ore').join('\n'),val(x[1]),ore(x[2])]});
 if(ripartito){var resto=persone.map(x=>[val(x[0]).trim(),Math.round((num(x[3])-(quote[val(x[0]).trim()]||0))*100)/100]).filter(x=>x[1]>0);
  if(resto.length)L.push(['Ore non assegnate a una lavorazione',resto.map(x=>x[0]+': '+f2(x[1])+' ore').join('\n'),'',f2(resto.reduce((t,x)=>t+x[1],0))])}
 tabella('LAVORAZIONI ESEGUITE',['Lavorazione','Chi ha lavorato','Addetti','Ore'],[75,52,37,18],L,[2,3],['Totale ore lavorazioni',f2(L.reduce((t,x)=>t+num(x[3]),0))]);
 tabella('MATERIALI IMPIEGATI',['Materiale','Quantit\u00e0','U.M.','Fornitore','N. DDT'],[55,20,25,64,18],pieni('materiali',5).map(x=>[val(x[0]),ore(x[2]),val(x[1]),val(x[3]),val(x[4])]),[1]);
 var mezzi=pieni('mezzi',3);
 tabella('MEZZI E ATTREZZATURE',['Mezzo o utensile','Nolo da / propriet\u00e0','Ore'],[75,89,18],mezzi.map(x=>[val(x[0]),val(x[1]),ore(x[2])]),[2],['Totale ore mezzi',somma(mezzi,2)]);
 if(r.note)tabella('NOTE',[''],[182],[[r.note]],[]);
 FotoStore.elencaPerGiorno(S.attivo,r.id).catch(()=>[]).then(a=>{if(!a.length)return;el('h2',{textContent:'FOTO'},P);var g=el('div',{className:'foto'},P);return Promise.all(a.map(x=>{var i=el('img',{src:URL.createObjectURL(x.blob),alt:''},g);return i.decode().catch(()=>{})}))}).then(()=>{
  if(err.length){var av=el('div',{className:'avviso'},P);el('h2',{textContent:'DA VERIFICARE PRIMA DELLA FIRMA'},av);err.forEach(t=>el('p',{textContent:t},av))}
  var f=el('div',{className:'firme'},P);["Per l'esecutore",'Per il committente'].forEach(t=>{var d=el('div',{},f);el('p',{textContent:t},d);el('p',{textContent:'______________________'},d)});print()})}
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
