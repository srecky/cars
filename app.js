import {initializeApp} from 'https://www.gstatic.com/firebasejs/12.0.0/firebase-app.js';
import {getAuth,onAuthStateChanged,signInWithEmailAndPassword,signOut,createUserWithEmailAndPassword,sendPasswordResetEmail,reauthenticateWithCredential,EmailAuthProvider,updatePassword} from 'https://www.gstatic.com/firebasejs/12.0.0/firebase-auth.js';
import {getFirestore,collection,doc,getDoc,getDocs,addDoc,setDoc,updateDoc,deleteDoc,query,where} from 'https://www.gstatic.com/firebasejs/12.0.0/firebase-firestore.js';
import {firebaseConfig} from './firebase-config.js';

const fapp=initializeApp(firebaseConfig),auth=getAuth(fapp),db=getFirestore(fapp);
const $=(s,r=document)=>r.querySelector(s);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const normPlate=s=>s.toUpperCase().replace(/[^A-Z0-9]/g,'');
const fmtPlate=p=>/^[A-Z]{2}\d{3}[A-Z]{2}$/.test(p)?p.slice(0,2)+' '+p.slice(2):p;
const pad=n=>String(n).padStart(2,'0');
const fdt=t=>{const d=new Date(t);return `${d.getDate()}.${d.getMonth()+1}.${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`};
const fkm=n=>Number(n).toLocaleString('sk-SK');
const mapl=g=>g&&g.lat!=null?`<a target="_blank" rel="noopener" href="https://www.google.com/maps?q=${g.lat},${g.lon}">📍 mapa</a>`:'<span class="msg">bez GPS</span>';
const errTxt=e=>({'auth/invalid-credential':'Nesprávny email alebo heslo.','auth/wrong-password':'Nesprávne heslo.','auth/too-many-requests':'Príliš veľa pokusov, skúste neskôr.','auth/weak-password':'Heslo musí mať aspoň 6 znakov.','auth/email-already-in-use':'Tento email už existuje.','auth/invalid-email':'Neplatný email.','permission-denied':'Nemáte oprávnenie.'}[e.code?.replace('firestore/','')]||e.message);
async function shrink(file,max=900){const u=URL.createObjectURL(file);try{const i=await new Promise((ok,ko)=>{const im=new Image();im.onload=()=>ok(im);im.onerror=ko;im.src=u});
 const k=Math.min(1,max/Math.max(i.width,i.height)),c=document.createElement('canvas');c.width=i.width*k;c.height=i.height*k;c.getContext('2d').drawImage(i,0,0,c.width,c.height);
 return c.toDataURL('image/jpeg',.65)}finally{URL.revokeObjectURL(u)}}
const gps=()=>new Promise(ok=>{if(!navigator.geolocation)return ok(null);
 navigator.geolocation.getCurrentPosition(p=>ok({lat:p.coords.latitude,lon:p.coords.longitude,acc:p.coords.accuracy}),()=>ok(null),{enableHighAccuracy:true,timeout:20000,maximumAge:0})});
/* ---------- OCR stavu km (Tesseract.js, v prehliadači) ---------- */
let tess;const loadTess=()=>tess??=new Promise((ok,ko)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';s.onload=()=>ok(window.Tesseract);s.onerror=()=>{tess=null;ko(new Error('OCR sa nepodarilo načítať'))};document.head.appendChild(s)});
async function prepCanvases(dataUrl){const im=await new Promise((ok,ko)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=ko;i.src=dataUrl});
 const k=Math.min(1.5,1200/Math.max(im.width,im.height)),c=document.createElement('canvas');c.width=Math.round(im.width*k);c.height=Math.round(im.height*k);
 const x=c.getContext('2d');x.drawImage(im,0,0,c.width,c.height);const d=x.getImageData(0,0,c.width,c.height),p=d.data,g=new Uint8Array(c.width*c.height),h=new Array(256).fill(0);
 for(let i=0,j=0;i<p.length;i+=4,j++){const v=(p[i]*.3+p[i+1]*.59+p[i+2]*.11)|0;g[j]=v;h[v]++}
 const n=g.length;let lo=0,hi=255,s=0;while(lo<255&&(s+=h[lo])<n*.02)lo++;s=0;while(hi>0&&(s+=h[hi])<n*.02)hi--;const sc=255/Math.max(1,hi-lo);
 const mk=inv=>{const o=document.createElement('canvas');o.width=c.width;o.height=c.height;const ox=o.getContext('2d'),od=ox.createImageData(c.width,c.height);
  for(let i=0,j=0;i<od.data.length;i+=4,j++){let v=Math.max(0,Math.min(255,(g[j]-lo)*sc));if(inv)v=255-v;od.data[i]=od.data[i+1]=od.data[i+2]=v;od.data[i+3]=255}ox.putImageData(od,0,0);return o};
 return [mk(false),mk(true)]}
export const pickKm=txt=>{const m=(txt.match(/\d+(?:[.,]\d+)*/g)||[]).filter(t=>/^\d{4,7}$/.test(t));return m.length?m.reduce((b,x)=>x.length>b.length?x:b):null};
async function ocrKm(dataUrl){const T=await loadTess(),cs=await prepCanvases(dataUrl),w=await Promise.race([T.createWorker('eng'),new Promise((_,ko)=>setTimeout(()=>ko(new Error('časový limit pri sťahovaní OCR')),90000))]);
 try{await w.setParameters({tessedit_char_whitelist:'0123456789.,',tessedit_pageseg_mode:'11'});let best=null;
  for(const c of cs){const {data}=await w.recognize(c),v=pickKm(data.text||'');if(v&&(!best||v.length>best.length))best=v}return best}finally{await w.terminate()}}
function modal(h){$('#mb').innerHTML=h+'<button class="s" id="mc">Zavrieť</button>';$('#modal').classList.add('on');$('#mc').onclick=()=>$('#modal').classList.remove('on')}
$('#modal').onclick=e=>{if(e.target.id==='modal')e.target.classList.remove('on')};

let me=null,view='trip',sumPer='day',listCar='',listUser='',cache={v:[],t:[],u:[],f:[]},flCar='',flUser='',flPer='month',flPeriod='',cap={};
const isAdmin=()=>me?.role==='admin';
const send=f=>(...a)=>f(...a).catch(e=>alert(errTxt(e)));

/* ---------- povinné polia (červená hviezdička) ---------- */
const markReq=()=>{document.querySelectorAll('input[required],select[required]').forEach(e=>{const l=e.previousElementSibling;if(l?.tagName==='LABEL')l.classList.add('req')});
 document.querySelectorAll('form').forEach(f=>{if(!f.querySelector('.lg')&&f.querySelector('[required]'))f.insertAdjacentHTML('afterbegin','<div class="msg lg"><span class="er">*</span> povinné pole</div>')})};
new MutationObserver(markReq).observe(document.body,{childList:true,subtree:true});

/* ---------- auth ---------- */
onAuthStateChanged(auth,async u=>{
 if(!u){me=null;$('#nav').classList.add('hid');$('#who').innerHTML='';return loginView()}
 try{const s=await getDoc(doc(db,'users',u.uid));
  if(!s.exists()||!s.data().active){$('#nav').classList.add('hid');$('#app').innerHTML=`<div class="card login"><h2>Prístup zamietnutý</h2><p>Účet nie je aktívny alebo nemá priradený profil. Kontaktujte administrátora.</p><button class="s" id="lo">Odhlásiť</button></div>`;$('#lo').onclick=()=>signOut(auth);return}
  me={uid:u.uid,...s.data()};
 }catch(e){$('#app').innerHTML=`<div class="card login er">Chyba: ${esc(errTxt(e))}</div>`;return}
 $('#who').innerHTML=`<small>${esc(me.name||me.email)} · ${isAdmin()?'admin':'vodič'}</small> <button id="out">Odhlásiť</button>`;$('#out').onclick=()=>signOut(auth);
 const tabs=[['trip','Jazda'],['fuel','Tankovanie'],['list','Prehľad'],['fl','Prehľad tankovania'],['sum','Súhrn'],...(isAdmin()?[['cars','Autá'],['users','Používatelia']]:[]),['set','Nastavenia']];
 $('#nav').innerHTML=tabs.map(([k,v])=>`<button data-v="${k}">${v}</button>`).join('');$('#nav').classList.remove('hid');
 document.querySelectorAll('#nav button').forEach(b=>b.onclick=()=>{view=b.dataset.v;cap={};render()});
 view='trip';render();
});
function loginView(){
 $('#app').innerHTML=`<div class="card login"><h2>Prihlásenie</h2><form id="lf"><label>Email</label><input name="e" type="email" autocomplete="username" required>
 <label>Heslo</label><input name="p" type="password" autocomplete="current-password" required><div class="msg er" id="le"></div>
 <button class="p" style="width:100%">Prihlásiť</button><button type="button" class="s" style="width:100%" id="fp">Zabudnuté heslo</button></form>
 <p class="msg">Účty zakladá administrátor.</p></div>`;
 const f=$('#lf');f.onsubmit=async e=>{e.preventDefault();$('#le').textContent='';try{await signInWithEmailAndPassword(auth,f.e.value.trim(),f.p.value)}catch(x){$('#le').textContent=errTxt(x)}};
 $('#fp').onclick=async()=>{if(!f.e.value)return $('#le').textContent='Zadajte email.';try{await sendPasswordResetEmail(auth,f.e.value.trim());$('#le').className='msg ok';$('#le').textContent='Ak účet existuje, poslali sme odkaz na obnovu hesla.'}catch(x){$('#le').textContent=errTxt(x)}}}

/* ---------- data ---------- */
async function load(){
 cache.v=(await getDocs(collection(db,'vehicles'))).docs.map(d=>({id:d.id,...d.data()})).sort((a,b)=>a.plate.localeCompare(b.plate));
 cache.t=(await getDocs(collection(db,'trips'))).docs.map(d=>({id:d.id,...d.data()})).sort((a,b)=>b.start.ts-a.start.ts);
 cache.f=(await getDocs(collection(db,'fuel'))).docs.map(d=>({id:d.id,...d.data()})).sort((a,b)=>b.ts-a.ts);
 cache.u=isAdmin()?(await getDocs(collection(db,'users'))).docs.map(d=>({id:d.id,...d.data()})).sort((a,b)=>(a.name||a.email).localeCompare(b.name||b.email)):[];
}
async function render(){
 document.querySelectorAll('#nav button').forEach(b=>b.classList.toggle('on',b.dataset.v===view));
 $('#app').innerHTML='<p class="msg">Načítavam…</p>';
 try{await load()}catch(e){$('#app').innerHTML=`<div class="card er">Chyba načítania: ${esc(errTxt(e))}</div>`;return}
 ({trip:vTrip,fuel:vFuel,fl:vFl,list:vList,sum:vSum,cars:vCars,users:vUsers,set:vSet})[view]()}
const opts=sel=>cache.v.map(v=>`<option value="${v.id}" ${sel==v.id?'selected':''}>${esc(fmtPlate(v.plate))}${v.name?' – '+esc(v.name):''}</option>`).join('');
const plateOf=t=>cache.v.find(v=>v.id===t.vehicleId)?.plate??t.plate;
const mine=()=>cache.t.filter(t=>t.userId===me.uid);
const lastKm=id=>{const t=cache.t.find(x=>x.vehicleId==id);return t?(t.end?t.end.km:t.start.km):null};

/* ---------- jazda ---------- */
function vTrip(){
 const openT=mine().filter(t=>!t.end);let h='';
 for(const t of openT)h+=`<div class="card"><h2>Prebiehajúca jazda <span class="badge">${esc(fmtPlate(plateOf(t)))}</span></h2>
  <div class="msg">Začiatok: ${fdt(t.start.ts)} · ${fkm(t.start.km)} km</div>
  <form data-end="${t.id}"><label>Foto tachometra (koniec) – nepovinné</label><input type="file" accept="image/*" capture="environment" name="f">
  <img class="thumb hid"><label>Stav tachometra – koniec (km)</label><input name="km" type="number" inputmode="numeric" min="${t.start.km}" required>
  <div class="msg g">GPS sa zachytí po výbere fotky, alebo pri uložení.</div><button class="p">Ukončiť jazdu</button>
  <button type="button" class="d" data-cancel="${t.id}">Zrušiť jazdu</button></form></div>`;
 const free=cache.v.filter(v=>!openT.some(t=>t.vehicleId===v.id));
 if(!cache.v.length)h+=`<div class="card"><h2>Zatiaľ nie sú evidované žiadne autá</h2><p>${isAdmin()?'Pridajte ich v záložke Autá.':'Požiadajte administrátora o pridanie auta.'}</p></div>`;
 else if(free.length)h+=`<div class="card"><h2>Nová jazda</h2><form data-start>
  <label>Auto (SPZ)</label><select name="v" required>${free.map(v=>`<option value="${v.id}">${esc(fmtPlate(v.plate))}${v.name?' – '+esc(v.name):''}</option>`).join('')}</select>
  <label>Foto tachometra (začiatok) – nepovinné</label><input type="file" accept="image/*" capture="environment" name="f"><img class="thumb hid">
  <label>Stav tachometra – začiatok (km)</label><input name="km" type="number" inputmode="numeric" min="0" required>
  <div class="msg g">GPS sa zachytí po výbere fotky, alebo pri uložení.</div><button class="p">Začať jazdu</button></form></div>`;
 $('#app').innerHTML=h;
 const sf=$('form[data-start]');
 if(sf){const hint=()=>{const k=lastKm(sf.v.value);sf.km.placeholder=k!=null?`posledný známy stav: ${k}`:''};const lk='lastCar_'+me.uid;try{const sv=localStorage.getItem(lk);if(sv&&[...sf.v.options].some(o=>o.value===sv))sf.v.value=sv}catch{}
  sf.v.onchange=()=>{try{localStorage.setItem(lk,sf.v.value)}catch{}hint()};hint();bind(sf,'s');sf.onsubmit=send(async e=>{e.preventDefault();await saveStart(sf)})}
 document.querySelectorAll('form[data-end]').forEach(f=>{bind(f,'e'+f.dataset.end);f.onsubmit=send(async e=>{e.preventDefault();await saveEnd(f)});
  $('[data-cancel]',f).onclick=send(async()=>{if(confirm('Zrušiť prebiehajúcu jazdu?')){await deleteDoc(doc(db,'trips',f.dataset.end));render()}})})}
function bind(f,k){f.f.onchange=async()=>{const file=f.f.files[0];if(!file)return;const g=$('.g',f);g.className='msg g';g.textContent='Zachytávam GPS…';
 const [photo,pos]=await Promise.all([shrink(file),gps()]);cap[k]={photo,pos,ts:Date.now()};
 const im=$('.thumb',f);im.src=photo;im.classList.remove('hid');im.onclick=()=>modal(`<img src="${photo}">`);
 const ocr=f.ocr??=f.km.insertAdjacentHTML('afterend','<div class="msg o"></div>')??$('.o',f);
 g.innerHTML=pos?`<span class="ok">✔ GPS: ${pos.lat.toFixed(5)}, ${pos.lon.toFixed(5)} (±${Math.round(pos.acc)} m)</span>`:'<span class="er">✖ GPS nedostupné (povoľte polohu v prehliadači). Záznam sa uloží bez GPS.</span>';
 if(f.km.value){ocr.textContent='';return}ocr.className='msg o';ocr.textContent='Rozpoznávam stav km z fotky… (prvýkrát sa sťahujú OCR dáta, môže to trvať aj minútu)';
 try{const v=await ocrKm(photo);if(v&&!f.km.value){f.km.value=v;ocr.className='msg o ok';ocr.textContent=`Rozpoznané: ${v} km – skontrolujte a podľa potreby opravte.`}else ocr.textContent=v?'':'Stav km sa nepodarilo rozpoznať, zadajte ho ručne.'}catch(x){ocr.className='msg o er';ocr.textContent='Rozpoznanie nie je dostupné ('+(x?.message||x)+'). Zadajte stav km ručne.'}}}
async function snap(f){const b=$('button.p',f);b.disabled=true;const g=$('.g',f);g.className='msg g';g.textContent='Zachytávam GPS…';const pos=await gps();b.disabled=false;return{photo:null,pos,ts:Date.now()}}
const pt=c=>({ts:c.ts,lat:c.pos?.lat??null,lon:c.pos?.lon??null,acc:c.pos?.acc??null,photo:c.photo||null});
async function saveStart(f){const c=cap.s||await snap(f);const km=+f.km.value,id=f.v.value,lk=lastKm(id);
 if(lk!=null&&km<lk&&!confirm(`Stav ${km} je nižší ako posledný známy (${lk}). Uložiť aj tak?`))return;
 try{localStorage.setItem('lastCar_'+me.uid,id)}catch{}
 const v=cache.v.find(x=>x.id===id),oth=cache.t.find(t=>!t.end&&t.vehicleId===id&&t.userId!==me.uid);
 if(oth&&!confirm(`Auto má neukončenú jazdu vodiča ${oth.userName}. Začať aj tak?`))return;
 await addDoc(collection(db,'trips'),{vehicleId:id,plate:v.plate,userId:me.uid,userName:me.name||me.email,start:{km,...pt(c)},end:null});cap={};render()}
async function saveEnd(f){const c=cap['e'+f.dataset.end]||await snap(f);const t=cache.t.find(x=>x.id===f.dataset.end),km=+f.km.value;
 if(km<t.start.km)return alert('Koncový stav nemôže byť nižší ako začiatočný.');
 await updateDoc(doc(db,'trips',t.id),{end:{km,...pt(c)},distance:km-t.start.km});cap={};render()}

/* ---------- prehľad ---------- */
function vList(){
 const ts=cache.t.filter(t=>t.end&&(!listCar||t.vehicleId===listCar)&&(!listUser||t.userId===listUser));
 const tot=ts.reduce((a,t)=>a+t.distance,0),ad=isAdmin(),us=[...new Map(cache.t.map(t=>[t.userId,t.userName])).entries()].sort((x,y)=>x[1].localeCompare(y[1]));
 $('#app').innerHTML=`<div class="card"><div class="row"><div><label style="margin-top:0">Auto (SPZ)</label><select id="lc"><option value="">Všetky</option>${opts(listCar)}</select></div>
 <div><label style="margin-top:0">Vodič</label><select id="lu"><option value="">Všetci</option>${us.map(([id,n])=>`<option value="${id}" ${listUser===id?'selected':''}>${esc(n)}</option>`).join('')}</select></div></div>
 <div class="msg">Jazd: <b>${ts.length}</b> · Spolu: <b>${fkm(tot)} km</b></div></div>
 <div class="card tw">${ts.length?`<table><tr><th>SPZ</th><th>Vodič</th><th class="n">Prejdené</th><th>Začiatok</th><th class="n">Km od</th><th>GPS začiatok</th><th>Koniec</th><th class="n">Km do</th><th>GPS koniec</th><th>Foto</th>${ad?'<th></th>':''}</tr>
 ${ts.map(t=>`<tr><td><b>${esc(fmtPlate(plateOf(t)))}</b></td><td>${esc(t.userName)}</td><td class="n"><b>${fkm(t.distance)} km</b></td><td>${fdt(t.start.ts)}</td><td class="n">${fkm(t.start.km)}</td><td>${mapl(t.start)}</td>
 <td>${fdt(t.end.ts)}</td><td class="n">${fkm(t.end.km)}</td><td>${mapl(t.end)}</td>
 <td>${[['start','začiatok'],['end','koniec']].filter(([w])=>t[w].photo).map(([w,n])=>`<a href="#" data-img="${t.id}|${w}">${n}</a>`).join(' · ')||'<span class="msg">–</span>'}</td>
 ${ad?`<td><a href="#" class="er" data-del="${t.id}">zmazať</a></td>`:''}</tr>`).join('')}</table>`:'<p class="msg">Žiadne ukončené jazdy.</p>'}</div>`;
 $('#lc').onchange=e=>{listCar=e.target.value;vList()};$('#lu').onchange=e=>{listUser=e.target.value;vList()};
 document.querySelectorAll('[data-img]').forEach(a=>a.onclick=e=>{e.preventDefault();const [id,w]=a.dataset.img.split('|'),t=cache.t.find(x=>x.id===id),s=t[w];
  modal(`<h3>${esc(fmtPlate(plateOf(t)))} – ${w==='start'?'začiatok':'koniec'} jazdy</h3><p>${fdt(s.ts)} · ${fkm(s.km)} km</p><img src="${s.photo}">`)});
 document.querySelectorAll('[data-del]').forEach(a=>a.onclick=send(async e=>{e.preventDefault();if(confirm('Naozaj zmazať jazdu?')){await deleteDoc(doc(db,'trips',a.dataset.del));render()}}))}

/* ---------- súhrn ---------- */
function wk(d){const t=new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate())),n=t.getUTCDay()||7;t.setUTCDate(t.getUTCDate()+4-n);
 const y=t.getUTCFullYear(),w=Math.ceil(((t-Date.UTC(y,0,1))/864e5+1)/7);return `${y}-T${pad(w)}`}
const keyf={day:d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`,week:wk,month:d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}`,year:d=>String(d.getFullYear())};
const lbl=(p,k)=>p==='day'?k.split('-').reverse().map(Number).join('.'):p==='week'?'Týždeň '+k.replace('-T',' / '):p==='month'?k.split('-').reverse().map(Number).join('/'):k;
function vSum(){
 const P={day:'Deň',week:'Týždeň',month:'Mesiac',year:'Rok'};
 let h=`<div class="seg">${Object.entries(P).map(([k,v])=>`<button data-p="${k}" class="${k===sumPer?'on':''}">${v}</button>`).join('')}</div>`;
  if(!cache.v.length)h+='<div class="card">Zatiaľ žiadne autá.</div>';
 for(const v of cache.v){const ts=cache.t.filter(t=>t.end&&t.vehicleId===v.id),g={};
  const fs=cache.f.filter(x=>x.vehicleId===v.id),z=()=>({n:0,km:0,fn:0,l:0,e:0,fl:[]}),cm=consumption(fs);
  ts.forEach(t=>{const k=keyf[sumPer](new Date(t.start.ts));(g[k]??=z());g[k].n++;g[k].km+=t.distance});
  fs.forEach(x=>{const k=keyf[sumPer](new Date(x.ts));(g[k]??=z());g[k].fn++;g[k].fl.push(x);g[k].l+=x.liters||0;g[k].e+=x.total||0});
  const tot=ts.reduce((a,t)=>a+t.distance,0),fl=fs.reduce((a,x)=>a+(x.liters||0),0),fe=fs.reduce((a,x)=>a+(x.total||0),0),ks=Object.keys(g).sort().reverse();
  h+=`<div class="card tw"><h2>${esc(fmtPlate(v.plate))}${v.name?' – '+esc(v.name):''}</h2><div class="msg">Spolu: <span class="big">${fkm(tot)} km</span> · ${ts.length} jazd</div>
  <div class="msg">Tankovanie: <b>${fs.length}×</b> · <b>${fn(fl,1)} l</b> · <b>${fn(fe)} €</b> · priem. spotreba: <b>${agg(fs,cm).c!=null?fn(agg(fs,cm).c)+' l/100 km':'–'}</b></div>
  ${ks.length?`<table><tr><th>${P[sumPer]}</th><th class="n">Jazd</th><th class="n">Prejdené km</th><th class="n">Tankovaní</th><th class="n">Litre</th><th class="n">Cena €</th><th class="n">Priem. spotreba l/100 km</th></tr>${ks.map(k=>`<tr><td>${lbl(sumPer,k)}</td><td class="n">${g[k].n}</td><td class="n"><b>${fkm(g[k].km)}</b></td><td class="n">${g[k].fn}</td><td class="n">${fn(g[k].l,1)}</td><td class="n">${fn(g[k].e)}</td><td class="n">${(c=>c!=null?`<b>${fn(c)}</b>`:'–')(agg(g[k].fl,cm).c)}</td></tr>`).join('')}</table>`:'<p class="msg">Bez jazd.</p>'}</div>`}
 $('#app').innerHTML=h;document.querySelectorAll('.seg button').forEach(b=>b.onclick=()=>{sumPer=b.dataset.p;vSum()})}

/* ---------- autá (admin) ---------- */
function vCars(){
 $('#app').innerHTML=`<div class="card"><h2>Pridať auto</h2><form id="cf"><label>SPZ</label><input name="p" required placeholder="napr. BA123AB" autocapitalize="characters">
 <label>Názov (nepovinné)</label><input name="n" placeholder="napr. Škoda Octavia"><button class="p">Uložiť auto</button></form></div>
 <div class="card"><h2>Evidované autá</h2>${cache.v.map(v=>`<div class="row" style="margin-bottom:10px"><div><b>${esc(fmtPlate(v.plate))}</b><div class="msg">${esc(v.name||'')}</div></div>
 <button class="s sm" style="flex:none" data-edit="${v.id}">Upraviť</button><button class="d sm" style="flex:none" data-del="${v.id}">Zmazať</button></div>`).join('')||'<p class="msg">Zatiaľ žiadne.</p>'}</div>`;
 const f=$('#cf');f.onsubmit=send(async e=>{e.preventDefault();const p=normPlate(f.p.value);if(p.length<3)return alert('Neplatná SPZ.');
  if(cache.v.some(v=>v.plate===p))return alert('Toto auto už existuje.');await addDoc(collection(db,'vehicles'),{plate:p,name:f.n.value.trim()});render()});
 document.querySelectorAll('[data-edit]').forEach(b=>b.onclick=()=>{const v=cache.v.find(x=>x.id===b.dataset.edit);
  modal(`<h3>Upraviť auto</h3><form id="ef"><label>SPZ</label><input name="p" required autocapitalize="characters" value="${esc(v.plate)}"><label>Názov (nepovinné)</label><input name="n" value="${esc(v.name||'')}"><div class="msg">Jazdy ostanú zachované a zostanú prepojené s týmto autom.</div><button class="p">Uložiť</button></form>`);
  $('#ef').onsubmit=send(async e=>{e.preventDefault();const f=e.target,p=normPlate(f.p.value);if(p.length<3)return alert('Neplatná SPZ.');if(cache.v.some(x=>x.id!==v.id&&x.plate===p))return alert('Auto s touto SPZ už existuje.');
   await updateDoc(doc(db,'vehicles',v.id),{plate:p,name:f.n.value.trim()});$('#modal').classList.remove('on');render()})});
 document.querySelectorAll('[data-del]').forEach(b=>b.onclick=send(async()=>{if(confirm('Zmazať auto? Existujúce jazdy zostanú zachované.')){await deleteDoc(doc(db,'vehicles',b.dataset.del));render()}}))}

/* ---------- používatelia (admin) ---------- */
function vUsers(){
 $('#app').innerHTML=`<div class="card"><h2>Pridať používateľa</h2><form id="uf"><label>Meno</label><input name="n" required>
 <label>Email</label><input name="e" type="email" required><label>Dočasné heslo (min. 6 znakov)</label><input name="p" type="text" minlength="6" required autocomplete="off">
 <label>Rola</label><select name="r"><option value="driver">Vodič</option><option value="admin">Admin</option></select><button class="p">Vytvoriť účet</button><div class="msg" id="um"></div></form></div>
 <div class="card tw"><h2>Používatelia</h2><table><tr><th>Meno</th><th>Email</th><th>Rola</th><th>Stav</th><th></th><th></th></tr>${cache.u.map(u=>`<tr><td>${esc(u.name)}</td><td>${esc(u.email)}</td>
 <td>${u.id===me.uid?(u.role==='admin'?'admin':'vodič'):`<select data-role="${u.id}"><option value="driver" ${u.role==='driver'?'selected':''}>vodič</option><option value="admin" ${u.role==='admin'?'selected':''}>admin</option></select>`}</td>
 <td>${u.active?'<span class="ok">aktívny</span>':'<span class="er">deaktivovaný</span>'}</td>
 <td>${u.id===me.uid?'':`<button class="s sm" data-act="${u.id}">${u.active?'Deaktivovať':'Aktivovať'}</button>`}</td>
 <td>${u.id===me.uid?'':`<button class="s sm" data-pw="${u.id}">Obnoviť heslo</button>`}</td></tr>`).join('')}</table></div>`;
 const f=$('#uf');f.onsubmit=async e=>{e.preventDefault();const m=$('#um');m.className='msg';m.textContent='Vytváram…';
  // sekundárna inštancia, aby sa admin neodhlásil
  const sec=initializeApp(firebaseConfig,'sec'+Date.now()),sa=getAuth(sec);
  try{const c=await createUserWithEmailAndPassword(sa,f.e.value.trim(),f.p.value);
   await setDoc(doc(db,'users',c.user.uid),{email:f.e.value.trim(),name:f.n.value.trim(),role:f.r.value,active:true,createdAt:Date.now()});
   await signOut(sa);m.className='msg ok';m.textContent='Účet vytvorený. Odovzdajte používateľovi email a dočasné heslo.';f.reset();await load();setTimeout(vUsers,1500)
  }catch(x){m.className='msg er';m.textContent=errTxt(x)}};
 document.querySelectorAll('[data-role]').forEach(s=>s.onchange=send(async()=>{await updateDoc(doc(db,'users',s.dataset.role),{role:s.value});render()}));
 document.querySelectorAll('[data-pw]').forEach(b=>b.onclick=send(async()=>{const u=cache.u.find(x=>x.id===b.dataset.pw);
  if(confirm(`Poslať používateľovi ${u.name||u.email} na ${u.email} email s odkazom na nastavenie nového hesla?`)){await sendPasswordResetEmail(auth,u.email);alert('Email na obnovu hesla bol odoslaný.')}}));
 document.querySelectorAll('[data-act]').forEach(b=>b.onclick=send(async()=>{const u=cache.u.find(x=>x.id===b.dataset.act);await updateDoc(doc(db,'users',u.id),{active:!u.active});render()}))}

/* ---------- nastavenia ---------- */
function vSet(){
 $('#app').innerHTML=`<div class="card"><h2>Môj profil</h2><form id="pf"><label>Email (nemení sa)</label><input value="${esc(me.email)}" disabled>
 <label>Rola</label><input value="${isAdmin()?'admin':'vodič'}" disabled><label>Meno</label><input name="n" value="${esc(me.name||'')}" required><button class="p">Uložiť meno</button><div class="msg" id="pm"></div></form></div>
 <div class="card"><h2>Zmena hesla</h2><form id="wf"><label>Súčasné heslo</label><input name="o" type="password" autocomplete="current-password" required>
 <label>Nové heslo (min. 6 znakov)</label><input name="n" type="password" autocomplete="new-password" minlength="6" required><button class="p">Zmeniť heslo</button><div class="msg" id="wm"></div></form></div>`;
 $('#pf').onsubmit=async e=>{e.preventDefault();const m=$('#pm');try{const n=e.target.n.value.trim();await updateDoc(doc(db,'users',me.uid),{name:n});me.name=n;m.className='msg ok';m.textContent='Uložené.'}catch(x){m.className='msg er';m.textContent=errTxt(x)}};
 $('#wf').onsubmit=async e=>{e.preventDefault();const f=e.target,m=$('#wm');try{await reauthenticateWithCredential(auth.currentUser,EmailAuthProvider.credential(me.email,f.o.value));await updatePassword(auth.currentUser,f.n.value);f.reset();m.className='msg ok';m.textContent='Heslo zmenené.'}catch(x){m.className='msg er';m.textContent=errTxt(x)}}}

/* ---------- tankovanie ---------- */
const num=v=>{const x=parseFloat(String(v).replace(',','.'));return isFinite(x)?x:null};
const r2=(x,d=2)=>Math.round(x*10**d)/10**d;
const fn=(x,d=2)=>x==null?'–':Number(x).toLocaleString('sk-SK',{minimumFractionDigits:d,maximumFractionDigits:d});
const loc=t=>{const d=new Date(t-new Date(t).getTimezoneOffset()*6e4);return d.toISOString().slice(0,16)};
function vFuel(){
 if(!cache.v.length){$('#app').innerHTML=`<div class="card"><h2>Zatiaľ nie sú evidované žiadne autá</h2><p>${isAdmin()?'Pridajte ich v záložke Autá.':'Požiadajte administrátora o pridanie auta.'}</p></div>`;return}
 $('#app').innerHTML=`<div class="card"><h2>Nové tankovanie</h2><form id="ff">
  <label>Auto (SPZ)</label><select name="v" required>${opts('')}</select>
  <label>Dátum a čas tankovania</label><input name="d" type="datetime-local" required value="${loc(Date.now())}">
  <label>Foto tachometra – nepovinné</label><input type="file" accept="image/*" capture="environment" name="f"><img class="thumb hid">
  <label>Stav tachometra (km)</label><input name="km" type="number" inputmode="numeric" min="0" required>
  <div class="msg g">GPS sa zachytí po výbere fotky, alebo pri uložení.</div>
  <button type="button" class="s" id="qr" style="width:100%">📷 Načítať z fiškálneho bloku (QR kód)</button><div class="msg" id="qm"></div>
  <div class="row"><div><label>Litre – nepovinné</label><input name="l" inputmode="decimal" placeholder="napr. 42,5"></div>
  <div><label>Cena za liter (€) – nepovinné</label><input name="pl" inputmode="decimal" placeholder="napr. 1,659"></div>
  <div><label>Celkom (€) – nepovinné</label><input name="tt" inputmode="decimal"></div></div>
  <div class="msg cp"></div><button class="p" style="width:100%">Uložiť tankovanie</button></form></div>`;
 const f=$('#ff'),lk='lastCar_'+me.uid;let rid=null;
 try{const sv=localStorage.getItem(lk);if(sv&&[...f.v.options].some(o=>o.value===sv))f.v.value=sv}catch{}
 const hint=()=>{const k=lastKm(f.v.value);f.km.placeholder=k!=null?`posledný známy stav z jázd: ${k}`:''};f.v.onchange=()=>{try{localStorage.setItem(lk,f.v.value)}catch{}hint()};hint();
 const calc=src=>{const l=num(f.l.value),p=num(f.pl.value),t=num(f.tt.value);
  if(src!=='tt'&&l&&p)f.tt.value=r2(l*p);else if(src==='tt'&&l&&t)f.pl.value=r2(t/l,3)};
 f.l.oninput=()=>calc('l');f.pl.oninput=()=>calc('pl');f.tt.oninput=()=>calc('tt');
 bind(f,'fu');for(const n of ['v','d','km','l'])f[n].addEventListener('input',()=>consPreview(f));f.v.addEventListener('change',()=>consPreview(f));
 $('#qr').onclick=()=>scanReceipt(r=>{rid=r.id;const m=$('#qm');
  if(r.date)f.d.value=loc(r.date);if(r.liters!=null)f.l.value=String(r.liters).replace('.',',');if(r.ppl!=null)f.pl.value=String(r.ppl).replace('.',',');if(r.total!=null)f.tt.value=String(r.total).replace('.',',');
  m.className='msg '+(r.warn?'er':'ok');m.textContent=r.warn||'Údaje z bloku načítané – skontrolujte ich.'});
 f.onsubmit=send(async e=>{e.preventDefault();
  const id=f.v.value,km=+f.km.value,ts=new Date(f.d.value).getTime();let l=num(f.l.value),p=num(f.pl.value),t=num(f.tt.value);
  if(!ts)return alert('Neplatný dátum.');
  if(rid&&cache.f.some(x=>x.receiptId===rid))return alert('Tento bloček je už zaevidovaný.');
  const lk2=lastKm(id);if(lk2!=null&&km<lk2&&!confirm(`Stav ${km} je nižší ako posledný známy z jázd (${lk2}). Uložiť aj tak?`))return;
  if(l&&p&&t==null)t=r2(l*p);if(l&&t&&p==null)p=r2(t/l,3);
  const c=cap.fu||await snap(f),v=cache.v.find(x=>x.id===id);
  try{localStorage.setItem(lk,id)}catch{}
  await addDoc(collection(db,'fuel'),{vehicleId:id,plate:v.plate,userId:me.uid,userName:me.name||me.email,ts,km,liters:l,ppl:p,total:t,receiptId:rid,...(({lat,lon,acc,photo})=>({lat,lon,acc,photo}))(pt(c))});
  cap={};alert('Tankovanie uložené.');view='fl';flCar=id;render()})}

/* QR z fiškálneho bloku (eKasa): QR obsahuje len identifikátor dokladu "O-…", údaje sa dohľadávajú vo Finančnej správe */
let jsq;const loadJsQR=()=>jsq??=new Promise((ok,ko)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js';s.onload=()=>ok(window.jsQR);s.onerror=()=>{jsq=null;ko(new Error('QR knižnicu sa nepodarilo načítať'))};document.head.appendChild(s)});
async function makeDecoder(){if('BarcodeDetector' in window){try{const d=new BarcodeDetector({formats:['qr_code']});return async el=>(await d.detect(el))[0]?.rawValue||null}catch{}}
 const q=await loadJsQR(),c=document.createElement('canvas'),x=c.getContext('2d',{willReadFrequently:true});
 return async el=>{const w=el.videoWidth||el.naturalWidth||el.width,h=el.videoHeight||el.naturalHeight||el.height;if(!w)return null;const k=Math.min(1,1000/Math.max(w,h));c.width=w*k;c.height=h*k;x.drawImage(el,0,0,c.width,c.height);const d=x.getImageData(0,0,c.width,c.height);return q(d.data,d.width,d.height)?.data||null}}
const rcId=txt=>(String(txt).match(/O-[0-9A-F]{32}/i)||[])[0]?.toUpperCase()||null;
function parseRcDate(s){const m=String(s||'').match(/(\d+)\.(\d+)\.(\d{4})\s+(\d+):(\d+)/);return m?new Date(+m[3],m[2]-1,+m[1],+m[4],+m[5]).getTime():(isNaN(Date.parse(s))?null:Date.parse(s))}
async function lookupReceipt(id){
 const r=await fetch('https://ekasa.financnasprava.sk/mdu/api/v1/opd/receipt/find',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({receiptId:id})});
 if(!r.ok)throw new Error('HTTP '+r.status);const j=await r.json(),rc=j.receipt;if(!rc)throw new Error('doklad sa nenašiel');
 const items=(rc.items||[]).filter(i=>i.quantity>0),fuel=items.filter(i=>/nafta|diesel|benz|natural|natur|oktan|e10|lpg|autoplyn|motorin|\b9[58]\b/i.test(i.name||''));
 const it=(fuel.length?fuel:items).reduce((b,i)=>!b||i.price>b.price?i:b,null);
 return{date:parseRcDate(rc.issueDate),total:it?r2(it.price):rc.totalPrice??null,liters:it?r2(it.quantity,2):null,ppl:it?r2(it.price/it.quantity,3):null}}
function scanReceipt(done){
 let stream=null;modal(`<h3>Naskenujte QR kód z fiškálneho bloku</h3><video id="qv" playsinline muted style="width:100%;border-radius:8px;background:#000"></video><div class="msg" id="qs">Spúšťam fotoaparát…</div>
  <label>…alebo odfoťte / vyberte fotku bloku</label><input type="file" accept="image/*" capture="environment" id="qf">`);
 const st=t=>{const e=$('#qs');if(e)e.textContent=t},on=()=>$('#modal').classList.contains('on'),stop=()=>stream?.getTracks().forEach(t=>t.stop());
 const mc=$('#mc'),oc=mc.onclick;mc.onclick=()=>{stop();oc()};
 const finish=async raw=>{stop();const id=rcId(raw);
  if(!id){st('QR kód nie je z pokladničného dokladu (nenašiel sa identifikátor „O-…“). Skúste znova.');return false}
  st('Načítavam údaje o doklade…');let r={id};
  try{Object.assign(r,await lookupReceipt(id))}catch(x){r.warn='Doklad '+id+' je rozpoznaný, ale údaje (dátum, litre, cena) sa nepodarilo automaticky načítať ('+(x?.message||x)+'). Vyplňte ich ručne.'}
  $('#modal').classList.remove('on');done(r);return true};
 (async()=>{try{const dec=await makeDecoder();
  $('#qf').onchange=async e=>{const file=e.target.files[0];if(!file)return;st('Hľadám QR kód vo fotke…');const u=URL.createObjectURL(file);
   try{const im=await new Promise((ok,ko)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=ko;i.src=u});const raw=await dec(im);if(raw)await finish(raw);else st('QR kód sa vo fotke nenašiel, skúste ostrejšiu fotku alebo naskenujte kamerou.')}catch(x){st('Chyba: '+(x?.message||x))}finally{URL.revokeObjectURL(u)}};
  try{stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}},audio:false})}catch{return st('Fotoaparát nie je dostupný (povoľte ho v prehliadači), použite fotku bloku nižšie.')}
  const v=$('#qv');v.srcObject=stream;await v.play();st('Namierte kameru na QR kód.');
  while(on()&&stream.active){let raw=null;try{raw=await dec(v)}catch{}if(raw&&await finish(raw))return;await new Promise(r=>setTimeout(r,300))}
  stop()}catch(x){st('Chyba: '+(x?.message||x))}})()}

/* spotreba L/100 km = litre z tohto tankovania ÷ km prejdené od predchádzajúceho tankovania */
function consumption(fills){
 const out={};let prev=null;
 for(const x of [...fills].sort((a,b)=>a.ts-b.ts||a.km-b.km)){
  if(prev&&x.liters&&x.km>prev.km)out[x.id]={c:x.liters/(x.km-prev.km)*100,d:x.km-prev.km,l:x.liters};
  prev=x}
 return out}
function consPreview(f,excl){
 const el=$('.cp',f),id=f.v.value,ts=new Date(f.d.value).getTime(),km=+f.km.value,l=num(f.l.value);
 if(!id||!ts||!f.km.value){el.textContent='';return}
 const list=cache.f.filter(x=>x.vehicleId===id&&x.id!==excl).concat({id:'__n',vehicleId:id,ts,km,liters:l}),o=consumption(list),
  srt=list.sort((a,b)=>a.ts-b.ts||a.km-b.km),i=srt.findIndex(x=>x.id==='__n'),prev=srt[i-1],nx=srt[i+1];let h='';
 if(!prev)h='Spotreba: ide o prvé tankovanie auta, nie je s čím porovnať.';
 else if(km<=prev.km)h=`<span class="er">Stav ${fkm(km)} km nie je vyšší ako pri predchádzajúcom tankovaní (${fdt(prev.ts)}, ${fkm(prev.km)} km).</span>`;
 else if(!l)h='Spotreba: zadajte litre.';
 else h=`Spotreba: <b class="ok">${fn(o.__n.c)} l/100 km</b> (${fn(l)} l ÷ ${fkm(km-prev.km)} km od ${fdt(prev.ts)})`;
 if(nx&&o[nx.id])h+=`<br>Nasledujúce tankovanie (${fdt(nx.ts)}) sa prepočíta na <b>${fn(o[nx.id].c)} l/100 km</b>.`;
 el.innerHTML=h}
function chart(pts,unit,dec){
 if(pts.length<2)return '<p class="msg">Na graf treba aspoň 2 údaje.</p>';
 const W=640,H=230,L=48,R=12,T=14,B=28,xs=pts.map(p=>p.x),ys=pts.map(p=>p.y);let x0=Math.min(...xs),x1=Math.max(...xs),y0=Math.min(...ys),y1=Math.max(...ys);
 if(y0===y1){y0-=1;y1+=1}const pd=(y1-y0)*.12;y0=Math.max(0,y0-pd);y1+=pd;if(x0===x1)x1=x0+1;
 const X=x=>L+(x-x0)/(x1-x0)*(W-L-R),Y=y=>T+(1-(y-y0)/(y1-y0))*(H-T-B),d=t=>{const q=new Date(t);return `${q.getDate()}.${q.getMonth()+1}.${String(q.getFullYear()).slice(2)}`};
 const ticks=[0,1,2,3].map(i=>y0+(y1-y0)*i/3);
 return `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto" role="img">${ticks.map(v=>`<line x1="${L}" x2="${W-R}" y1="${Y(v)}" y2="${Y(v)}" stroke="#e4e7ec"/><text x="${L-6}" y="${Y(v)+4}" text-anchor="end" font-size="11" fill="#667085">${fn(v,dec)}</text>`).join('')}
 <text x="${L}" y="${H-8}" font-size="11" fill="#667085">${d(x0)}</text><text x="${W-R}" y="${H-8}" text-anchor="end" font-size="11" fill="#667085">${d(x1)}</text><text x="${W/2}" y="${H-8}" text-anchor="middle" font-size="11" fill="#667085">${unit}</text>
 <polyline fill="none" stroke="#1f6feb" stroke-width="2" points="${pts.map(p=>X(p.x)+','+Y(p.y)).join(' ')}"/>
 ${pts.map(p=>`<circle cx="${X(p.x)}" cy="${Y(p.y)}" r="4" fill="#1f6feb"><title>${d(p.x)}: ${fn(p.y,dec)} ${unit}</title></circle>`).join('')}</svg>`}
function agg(l,cm){const pp=l.filter(x=>x.ppl!=null),cv=l.map(x=>cm[x.id]).filter(Boolean),dd=cv.reduce((a,x)=>a+x.d,0);
 return{n:l.length,l:l.reduce((a,x)=>a+(x.liters||0),0),e:l.reduce((a,x)=>a+(x.total||0),0),p:pp.length?pp.reduce((a,x)=>a+x.ppl,0)/pp.length:null,
  c:dd?cv.reduce((a,x)=>a+x.l,0)/dd*100:null,cn:cv.length,d:dd}}
function vFl(){
 const cm=Object.assign({},...cache.v.map(v=>consumption(cache.f.filter(x=>x.vehicleId===v.id)))),
  us=[...new Map(cache.f.map(x=>[x.userId,x.userName])).entries()].sort((x,y)=>x[1].localeCompare(y[1])),
  base=cache.f.filter(x=>(!flCar||x.vehicleId===flCar)&&(!flUser||x.userId===flUser)),
  fs=flPeriod?base.filter(x=>keyf[flPer](new Date(x.ts))===flPeriod):base,asc=[...fs].sort((a,b)=>a.ts-b.ts),T=agg(fs,cm),
  g={},gu={};base.forEach(x=>(g[keyf[flPer](new Date(x.ts))]??=[]).push(x));fs.forEach(x=>(gu[x.userId]??={n:x.userName,l:[]}).l.push(x));
 const P={month:'Mesiac',year:'Rok'},can=x=>isAdmin()||x.userId===me.uid,row=(a,c)=>`<td class="n">${a.n}</td><td class="n">${fn(a.l,1)}</td><td class="n">${fn(a.e)}</td><td class="n">${fn(a.p,3)}</td><td class="n">${a.c!=null?`<b>${fn(a.c)}</b>`:'–'}</td>`;
 const head='<th class="n">Tankovaní</th><th class="n">Litre</th><th class="n">Cena €</th><th class="n">Priem. €/l</th><th class="n">Spotreba l/100 km</th>';
 $('#app').innerHTML=`<div class="card"><div class="row"><div><label style="margin-top:0">Auto (SPZ)</label><select id="fc"><option value="">Všetky</option>${opts(flCar)}</select></div>
 <div><label style="margin-top:0">Vodič</label><select id="fu"><option value="">Všetci</option>${us.map(([id,n])=>`<option value="${id}" ${flUser===id?'selected':''}>${esc(n)}</option>`).join('')}</select></div></div>
 <div class="seg">${Object.entries(P).map(([k,v])=>`<button data-fp="${k}" class="${k===flPer?'on':''}">${v}</button>`).join('')}</div>
 <div class="msg">${flPeriod?`Vybrané obdobie: <b>${lbl(flPer,flPeriod)}</b> · <a href="#" id="fx">zrušiť výber</a>`:'Kliknutím na obdobie v súhrne zobrazíte jeho detailný výpis.'}</div>
 <div class="msg">Tankovaní: <b>${T.n}</b> · Litre: <b>${fn(T.l,1)} l</b> · Spolu: <b>${fn(T.e)} €</b> · Priem. cena: <b>${fn(T.p,3)} €/l</b></div>
 <div class="msg">Priemerná spotreba: <span class="big">${T.c!=null?fn(T.c):'–'}</span> l/100 km${T.cn?` <span class="msg">(z ${T.cn} úsekov, ${fkm(T.d)} km)</span>`:''}</div></div>
 <div class="card tw"><h2>Súhrn podľa obdobia – ${P[flPer].toLowerCase()}</h2>${Object.keys(g).length?`<table><tr><th>${P[flPer]}</th>${head}<th></th></tr>
 ${Object.keys(g).sort().reverse().map(k=>`<tr${k===flPeriod?' style="background:#eef4ff"':''}><td><b>${lbl(flPer,k)}</b></td>${row(agg(g[k],cm))}<td><a href="#" data-pk="${k}">detail</a></td></tr>`).join('')}</table>`:'<p class="msg">Žiadne tankovania.</p>'}</div>
 <div class="card tw"><h2>Súhrn podľa vodičov${flPeriod?' – '+lbl(flPer,flPeriod):''}</h2>${Object.keys(gu).length?`<table><tr><th>Vodič</th>${head}</tr>
 ${Object.values(gu).sort((x,y)=>x.n.localeCompare(y.n)).map(u=>`<tr><td><b>${esc(u.n)}</b></td>${row(agg(u.l,cm))}</tr>`).join('')}</table>`:'<p class="msg">Žiadne tankovania.</p>'}</div>
 <div class="card"><h2>Vývoj ceny za liter</h2>${chart(asc.filter(x=>x.ppl!=null).map(x=>({x:x.ts,y:x.ppl})),'€/l',3)}</div>
 <div class="card"><h2>Spotreba (l/100 km)</h2>${chart(asc.filter(x=>cm[x.id]).map(x=>({x:x.ts,y:cm[x.id].c})),'l/100 km',2)}
 <div class="msg">Spotreba = natankované litre ÷ km prejdené od predchádzajúceho tankovania toho istého auta (prvé tankovanie auta spotrebu nemá). Vyžaduje litre a stav tachometra pri každom tankovaní.</div></div>
 <div class="card tw"><h2>Detailný výpis${flPeriod?' – '+lbl(flPer,flPeriod):''}</h2>${fs.length?`<table><tr><th>Dátum</th><th>SPZ</th><th>Vodič</th><th class="n">Km</th><th class="n">Litre</th><th class="n">€/l</th><th class="n">Celkom €</th><th class="n">Spotreba</th><th>GPS</th><th>Foto</th><th></th></tr>
 ${fs.map(x=>`<tr><td>${fdt(x.ts)}</td><td><b>${esc(fmtPlate(plateOf(x)))}</b></td><td>${esc(x.userName)}</td><td class="n">${fkm(x.km)}</td><td class="n">${fn(x.liters)}</td><td class="n">${fn(x.ppl,3)}</td><td class="n">${fn(x.total)}</td>
 <td class="n">${cm[x.id]?`<b>${fn(cm[x.id].c)}</b> <span class="msg">/${fkm(cm[x.id].d)} km</span>`:'–'}</td><td>${mapl(x)}</td><td>${x.photo?`<a href="#" data-fi="${x.id}">foto</a>`:'<span class="msg">–</span>'}</td>
 <td>${can(x)?`<a href="#" data-fe="${x.id}">upraviť</a> · <a href="#" class="er" data-fd="${x.id}">zmazať</a>`:''}</td></tr>`).join('')}</table>`:'<p class="msg">Žiadne tankovania.</p>'}</div>`;
 $('#fc').onchange=e=>{flCar=e.target.value;vFl()};$('#fu').onchange=e=>{flUser=e.target.value;vFl()};
 document.querySelectorAll('[data-fp]').forEach(b=>b.onclick=()=>{flPer=b.dataset.fp;flPeriod='';vFl()});
 document.querySelectorAll('[data-pk]').forEach(a=>a.onclick=e=>{e.preventDefault();flPeriod=a.dataset.pk;vFl()});
 $('#fx')?.addEventListener('click',e=>{e.preventDefault();flPeriod='';vFl()});
 document.querySelectorAll('[data-fi]').forEach(a=>a.onclick=e=>{e.preventDefault();const x=cache.f.find(y=>y.id===a.dataset.fi);modal(`<h3>${esc(fmtPlate(plateOf(x)))} – tankovanie</h3><p>${fdt(x.ts)} · ${fkm(x.km)} km</p><img src="${x.photo}">`)});
 document.querySelectorAll('[data-fe]').forEach(a=>a.onclick=e=>{e.preventDefault();editFuel(cache.f.find(y=>y.id===a.dataset.fe))});
 document.querySelectorAll('[data-fd]').forEach(a=>a.onclick=send(async e=>{e.preventDefault();if(confirm('Naozaj zmazať tankovanie?')){await deleteDoc(doc(db,'fuel',a.dataset.fd));render()}}))}

function editFuel(x){
 modal(`<h3>Upraviť tankovanie</h3><form id="fe"><label>Auto (SPZ)</label><select name="v" required>${opts(x.vehicleId)}</select>
  <label>Dátum a čas tankovania</label><input name="d" type="datetime-local" required value="${loc(x.ts)}">
  <label>Stav tachometra (km)</label><input name="km" type="number" inputmode="numeric" min="0" required value="${x.km}">
  <div class="row"><div><label>Litre</label><input name="l" inputmode="decimal" value="${x.liters??''}"></div><div><label>Cena za liter (€)</label><input name="pl" inputmode="decimal" value="${x.ppl??''}"></div>
  <div><label>Celkom (€)</label><input name="tt" inputmode="decimal" value="${x.total??''}"></div></div>
  <div class="msg cp"></div><button class="p">Uložiť zmeny</button></form>`);
 const f=$('#fe');
 const calc=src=>{const l=num(f.l.value),p=num(f.pl.value),t=num(f.tt.value);if(src!=='tt'&&l&&p)f.tt.value=r2(l*p);else if(src==='tt'&&l&&t)f.pl.value=r2(t/l,3)};
 f.l.addEventListener('input',()=>calc('l'));f.pl.addEventListener('input',()=>calc('pl'));f.tt.addEventListener('input',()=>calc('tt'));
 for(const n of ['v','d','km','l'])f[n].addEventListener('input',()=>consPreview(f,x.id));f.v.addEventListener('change',()=>consPreview(f,x.id));consPreview(f,x.id);
 f.onsubmit=send(async e=>{e.preventDefault();const ts=new Date(f.d.value).getTime();if(!ts)return alert('Neplatný dátum.');
  let l=num(f.l.value),p=num(f.pl.value),t=num(f.tt.value);if(l&&p&&t==null)t=r2(l*p);if(l&&t&&p==null)p=r2(t/l,3);
  await updateDoc(doc(db,'fuel',x.id),{vehicleId:f.v.value,plate:cache.v.find(v=>v.id===f.v.value).plate,ts,km:+f.km.value,liters:l,ppl:p,total:t});
  $('#modal').classList.remove('on');render()})}
