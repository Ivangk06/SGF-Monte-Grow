(function(){
"use strict";
/* ================= constantes ================= */
const CATS=[
 {id:'ILU',n:'Iluminación'},{id:'FER',n:'Fertilizantes y aditivos'},{id:'SUS',n:'Sustratos'},{id:'MAC',n:'Macetas'},
 {id:'CAR',n:'Carpas indoor'},{id:'CLI',n:'Ventilación y clima'},{id:'RIE',n:'Riego y medición'},{id:'ACC',n:'Accesorios'}];
const MEDIOS=[{id:'efectivo',n:'Efectivo'},{id:'transferencia',n:'Transferencia'},{id:'qr',n:'Código QR'}];
const GCATS={fijo:['Alquiler','Servicios (luz, agua, gas, internet)','Sueldos y cargas sociales','Impuestos y tasas','Seguros','Honorarios contables','Otros fijos'],
 comercial:['Fletes y envíos','Publicidad','Comisiones bancarias / QR','Embalaje y bolsas','Mantenimiento','Otros comerciales']};
const COLS=['productos','ventas','compras','proveedores','cuentas','fondos','gastos','movimientos','actividad','respaldos','chequeos','solicitudes','imagenes','cierres','precios','dispositivos'];
const APP_VERSION='1.3.0';
const XLSXMIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const STKCOLS=[{k:'desc',n:'Descripción'},{k:'prov',n:'Proveedor'},{k:'precio',n:'Precio venta'},{k:'costo',n:'Costo ref.',ger:1},{k:'disp',n:'Disponible'},{k:'estado',n:'Estado'}];
const VIEWS={
 panel:{n:'Panel principal',roles:['ger'],i:'M3 13h8V3H3zm0 8h8v-6H3zm10 0h8V11h-8zm0-18v6h8V3z'},
 ventas:{n:'Ventas',roles:['ger','com'],i:'M7 18a2 2 0 1 0 0 4 2 2 0 0 0 0-4zm10 0a2 2 0 1 0 0 4 2 2 0 0 0 0-4zM5.2 4H2V2h4.4l1 2H21l-3.4 8H8.1l-.9 2H19v2H4l2.3-4.6z'},
 caja:{n:'Caja',roles:['ger','com'],i:'M4 4h16v6H4zm2 2v2h12V6zM3 12h18v8H3zm4 2v2h2v-2zm4 0v2h2v-2zm4 0v2h2v-2z'},
 compras:{n:'Compras',roles:['ger','com'],i:'M20 7h-4V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v2H4a1 1 0 0 0-1 1v11a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V8a1 1 0 0 0-1-1zM10 5h4v2h-4z'},
 productos:{n:'Productos',roles:['ger'],i:'M12 2 3 7v10l9 5 9-5V7zm0 2.3L18.6 8 12 11.7 5.4 8zM5 9.7l6 3.4v6.6l-6-3.3zm8 10v-6.6l6-3.4v6.7z'},
 stock:{n:'Stock',roles:['com'],i:'M12 2 3 7v10l9 5 9-5V7zm0 2.3L18.6 8 12 11.7 5.4 8zM5 9.7l6 3.4v6.6l-6-3.3zm8 10v-6.6l6-3.4v6.7z'},
 escaner:{n:'Escáner',roles:['ger','com'],i:'M2 4h2v16H2zm3 0h1v16H5zm2 0h3v16H7zm4 0h1v16h-1zm3 0h3v16h-3zm4 0h1v16h-1zm2 0h2v16h-2z'},
 bancos:{n:'Bancos',roles:['ger'],i:'M12 2 2 7v2h20V7zM4 11v7h3v-7zm6.5 0v7h3v-7zM17 11v7h3v-7zM2 20v2h20v-2z'},
 gastos:{n:'Gastos',roles:['ger'],i:'M3 5h18v14H3zm2 2v10h14V7zm7 1.5a3.5 3.5 0 1 1 0 7 3.5 3.5 0 0 1 0-7z'},
 reportes:{n:'Reportes',roles:['ger'],i:'M4 20V10h3v10zm6.5 0V4h3v16zM17 20v-7h3v7z'},
 config:{n:'Configuración y copias',roles:['ger'],i:'M19.4 13a7.6 7.6 0 0 0 0-2l2.1-1.6-2-3.5-2.5 1a7.4 7.4 0 0 0-1.7-1L15 3h-4l-.4 2.7a7.4 7.4 0 0 0-1.7 1l-2.5-1-2 3.5L6.6 11a7.6 7.6 0 0 0 0 2l-2.1 1.6 2 3.5 2.5-1a7.4 7.4 0 0 0 1.7 1L11 21h4l.4-2.7a7.4 7.4 0 0 0 1.7-1l2.5 1 2-3.5zM13 15.5a3.5 3.5 0 1 1 0-7 3.5 3.5 0 0 1 0 7z'}
};
const LEAF='<svg width="34" height="34" viewBox="0 0 40 40" aria-hidden="true"><circle cx="20" cy="20" r="19" fill="#0a3525" stroke="#d8b049" stroke-width="1.5"/><path d="M20 31c-1-6 0-12 6-18-8 2-12 8-12 13 0 2 1 4 3 5h3zm0 0c0-4-1-8-4-11" fill="#4fbf88" stroke="#d8b049" stroke-width="1.2" stroke-linecap="round"/><circle cx="29" cy="11" r="3" fill="#b47fda" opacity=".85"/></svg>';

/* ================= estado ================= */
const S={role:null,view:'ventas',d:{},cfg:{},loaded:false,live:false,
 pers:{},
 cart:[],cItems:[],tab:{productos:'catalogo',compras:'ordenes',bancos:'movimientos',md:'cats'},
 grpV:'categoria',grpC:'proveedor',open:{},busy:false,pending:false,famSel:'nueva',vProv:'',colOpen:false,hide:loadHide()};
Object.defineProperty(S,'per',{get(){return S.pers[S.view]||(S.pers[S.view]={tipo:'mes',ref:new Date(),desde:null,hasta:null})}});
function loadHide(){try{const v=JSON.parse(localStorage.getItem('mg-hide-cols')||'null');if(Array.isArray(v))return v}catch(e){}return matchMedia('(max-width:760px)').matches?['desc']:[]}
function saveHide(){try{localStorage.setItem('mg-hide-cols',JSON.stringify(S.hide))}catch(e){}}
COLS.forEach(c=>S.d[c]=[]);
let DB=null,DL=null,charts={};const shown=new Set();
function chartAnim(id){const k=S.view+':'+id,first=!shown.has(k);shown.add(k);return first&&!matchMedia('(prefers-reduced-motion: reduce)').matches?{duration:450}:false}
const narrow=el=>(el.parentElement||el).clientWidth<520;
const emptyChart=t=>`<div class="chart-empty"><div class="ring" aria-hidden="true"></div><p>${t}</p>${S.per.tipo!=='mes'?'<button class="btn sm" data-a="perTipo" data-v="mes">Ver el mes completo</button>':''}</div>`;

/* ================= utilidades ================= */
const $=s=>document.querySelector(s);
const h=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const ARS=new Intl.NumberFormat('es-AR',{style:'currency',currency:'ARS',minimumFractionDigits:2});
const money=n=>ARS.format(Math.round((+n||0)*100)/100);
const toNum=v=>{if(typeof v==='number')return v;let s=String(v??'').trim().replace(/[$\s]/g,'');if(!s)return 0;if(s.includes(','))s=s.replace(/\./g,'').replace(',','.');const n=Number(s);return isFinite(n)?n:0};
const now=()=>new Date().toISOString();
const pad=(n,l)=>String(n).padStart(l,'0');
const fdate=iso=>iso?new Date(iso).toLocaleDateString('es-AR'):'';
const fdt=iso=>iso?new Date(iso).toLocaleString('es-AR',{day:'2-digit',month:'2-digit',year:'2-digit',hour:'2-digit',minute:'2-digit'}):'';
const sod=d=>{const x=new Date(d);x.setHours(0,0,0,0);return x};
const addDays=(d,n)=>{const x=new Date(d);x.setDate(x.getDate()+n);return x};
const parseD=s=>{if(!s)return null;const[y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)};
const inD=d=>`${d.getFullYear()}-${pad(d.getMonth()+1,2)}-${pad(d.getDate(),2)}`;
const allCats=()=>CATS.concat((S.cfg.catsExtra||[]).filter(x=>x&&x.id&&!CATS.some(c=>c.id===x.id)));
const catName=id=>((S.cfg.catNames||{})[id])||(allCats().find(c=>c.id===id)||{n:id||'Sin categoría'}).n;
const catDefault=id=>(allCats().find(c=>c.id===id)||{n:id}).n;
const css=n=>getComputedStyle(document.documentElement).getPropertyValue(n).trim();
const byFechaDesc=(a,b)=>(b.fecha||'').localeCompare(a.fecha||'');
const prodName=p=>p.nombre+(p.variante?' · '+p.variante:'');
function provDe(p){if(p.proveedor)return p.proveedor;const c=[...S.d.compras].sort(byFechaDesc).find(c=>(c.items||[]).some(i=>i.id===p.id));return c?c.proveedor:''}
const provName=id=>(S.d.proveedores.find(x=>x.id===id)||{}).nombre||'';
const optProv=(sel,empty)=>`<option value="">${empty||'Sin proveedor'}</option>`+[...S.d.proveedores].sort((a,b)=>a.nombre.localeCompare(b.nombre)).map(p=>`<option value="${h(p.id)}" ${p.id===sel?'selected':''}>${h(p.nombre)}</option>`).join('');
const sinPrecio=p=>p.pendientePrecio||!(+p.precio>0);
const userName=()=>S.role==='ger'?(S.cfg.usuarioGer||'Gerencia'):(S.cfg.usuarioCom||'Mostrador');
const isGer=()=>S.role==='ger';
function toast(msg,kind){const t=document.createElement('div');t.className='toast'+(kind==='err'?' err':'');t.textContent=msg;$('#toast').appendChild(t);setTimeout(()=>t.remove(),kind==='err'?6000:3200)}
async function sha(s){try{const b=await crypto.subtle.digest('SHA-256',new TextEncoder().encode('mg:'+s));return[...new Uint8Array(b)].map(x=>x.toString(16).padStart(2,'0')).join('')}catch{let x=0;for(const c of 'mg:'+s)x=(x*31+c.charCodeAt(0))|0;return 'w'+x}}

/* ================= base de datos: local + Google Drive ================= */
const ST=window.MGStore,SY=window.MGSync,DEV=ST.DEV;
const isMobile=/Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent);
// El stock sale de la suma de movimientos: dos dispositivos pueden vender a la vez sin pisarse.
function calcStock(){const m={};for(const x of S.d.movimientos)m[x.producto]=(m[x.producto]||0)+(+x.cantidad||0);for(const p of S.d.productos)p.stock=m[p.id]||0}
function myPV(){const me=S.d.dispositivos.find(d=>d.id===DEV);return me?(+me.pv||1):1}
let devT=null;
// Cada dispositivo vinculado recibe su propio punto de venta (0001, 0002…) para que los comprobantes no se repitan.
function ensureDevice(){clearTimeout(devT);devT=setTimeout(()=>{
  if(!SY.info().linked||!ST.LS.get('everSynced')||!S.loaded)return;
  const ds=S.d.dispositivos,me=ds.find(d=>d.id===DEV);
  const older=d=>(d.alta||'')<(me.alta||'')||((d.alta||'')===(me.alta||'')&&d.id<DEV);
  const clash=me&&ds.some(d=>d.id!==DEV&&+d.pv===+me.pv&&older(d));
  if(me&&!clash){if(Date.now()-new Date(me.visto||0)>6*36e5)upd('dispositivos',DEV,{visto:now()}).catch(()=>{});return}
  const pv=Math.max(0,...ds.filter(d=>d.id!==DEV).map(d=>+d.pv||0))+1;
  (me?upd('dispositivos',DEV,{pv}):DB.collection('dispositivos').doc(DEV).set({nombre:isMobile?'Celular':'Computadora',pv,alta:now(),visto:now()})).then(()=>SY.syncNow()).catch(()=>{});
},500)}
async function boot(){
  renderLogin();
  await ST.ready;S.live=true;DB=ST.api;
  if(!ST.storageOk())S.loadErr='Este navegador no permite guardar datos (¿ventana privada?). Abrí la app en una ventana normal.';
  // cuentas base con identificadores fijos: no se duplican entre dispositivos
  ST.seed('cuentas','caja',{nombre:'Caja efectivo',tipo:'Efectivo',medio:'efectivo',saldoInicial:0,orden:1});
  ST.seed('cuentas','banco',{nombre:'Banco',tipo:'Banco',medio:'transferencia',saldoInicial:0,orden:2});
  ST.seed('cuentas','mp',{nombre:'Mercado Pago',tipo:'Billetera virtual',medio:'qr',saldoInicial:0,orden:3});
  let pending=COLS.length+1;
  const done=()=>{if(--pending<=0&&!S.loaded){S.loaded=true;ensureDevice()}schedule()};
  COLS.forEach(c=>{let first=true;DB.collection(c).onSnapshot(s=>{S.d[c]=s.docs.map(x=>({id:x.id,...x.data()}));if(c==='productos'||c==='movimientos')calcStock();if(c==='dispositivos')ensureDevice();if(first){first=false;done()}else schedule()})});
  let firstCfg=true;DB.doc('config/negocio').onSnapshot(s=>{S.cfg=s.exists?(s.data()||{}):{};if(firstCfg){firstCfg=false;done()}else schedule();const a=document.activeElement;if(!S.role&&!(a&&a.closest&&a.closest('#login')&&a.tagName==='INPUT'))renderLogin()});
  try{if(navigator.storage&&navigator.storage.persist)navigator.storage.persist()}catch(e){}
}
const add=(c,d)=>DB.collection(c).add(d);
const upd=(c,id,d)=>DB.collection(c).doc(id).update(d);
const del=(c,id)=>DB.collection(c).doc(id).delete();
async function saveCfg(patch){S.cfg={...S.cfg,...patch};await DB.doc('config/negocio').set(S.cfg)}
async function act(tipo,texto){try{await add('actividad',{fecha:now(),tipo,texto,usuario:userName()})}catch(e){}}

/* ---------- sincronización: textos e interfaz ---------- */
function ago(ms){if(!ms)return'';const s=Math.round((Date.now()-ms)/1000);if(s<60)return'recién';const m=Math.round(s/60);if(m<60)return'hace '+m+' min';const hh=Math.round(m/60);if(hh<24)return'hace '+hh+' h';return fdt(new Date(ms).toISOString())}
function syncText(i){
  if(!i.linked)return'Drive sin vincular';
  if(i.status==='sync')return'Sincronizando…';
  if(i.status==='auth')return'Reconectar Drive';
  if(i.status==='error')return'Error de sincronización';
  if(i.status==='offline'||!i.online)return'Sin conexión'+(i.pending?' · '+i.pending+' por subir':'');
  if(i.pending)return i.pending+' cambio(s) por subir';
  return'Sincronizado '+ago(i.lastSync)}
function syncCls(i){if(!i.linked)return'off';if(i.status==='auth'||i.status==='error')return'bad';if(i.status==='sync')return'busy';if(i.status==='offline'||!i.online)return'off';if(i.pending)return'busy';return'ok'}
const chipInner=i=>`<span class="sdot ${syncCls(i)}" aria-hidden="true"></span><span>${h(syncText(i))}</span>`;
const sinDatos=()=>!S.d.productos.length&&!S.d.ventas.length;
function syncCardInner(i){
  if(i.linked)return`<span class="eyebrow" style="color:#d8b049">Google Drive</span><div class="sync-line"><span class="sdot ${syncCls(i)}"></span> ${h(syncText(i))}</div><p>${h(i.email||'Cuenta vinculada')}</p>
    <div class="actions">${i.status==='auth'?'<button class="btn gold sm" data-a="syncReconnect">Reconectar</button>':''}${installBtn()}</div>`;
  return`<span class="eyebrow" style="color:#d8b049">Sincronización</span><h2>Vincular Google Drive</h2>
    <p>Usá la misma cuenta de Google en la computadora y en el celular. Los datos se sincronizan entre los dos y se guarda un respaldo diario.</p>
    ${i.clientId?'':`<form class="form" data-form="cidForm"><label class="f" for="cidIn" style="color:#a9c7b2">ID de cliente de Google (se carga una sola vez)<input id="cidIn" name="cid" type="text" placeholder="123…apps.googleusercontent.com" autocomplete="off" required></label><button class="btn sm" type="submit" style="justify-self:start">Guardar ID</button></form>`}
    <div class="actions">${i.clientId?'<button class="btn gold" data-a="syncLink">Vincular Google Drive</button>':''}${installBtn()}</div>
    ${sinDatos()?'<label class="link small" style="cursor:pointer;color:#f0d98e">Importar datos desde un archivo<input type="file" id="impLogin" data-ch="impData" accept=".json,.gz,application/json,application/gzip" hidden></label>':''}`}
function driveInner(i){
  const ds=[...S.d.dispositivos].sort((a,b)=>(+a.pv||0)-(+b.pv||0)),me=ds.find(d=>d.id===DEV);
  if(!i.linked)return`<p class="small">Vinculá la cuenta de Google del local para sincronizar la computadora y el celular, y guardar un respaldo diario en Drive (carpeta «Monte Growshop»).</p>
    <form class="form" data-form="cidForm"><label class="f" for="cidCfg">ID de cliente de Google (OAuth)<input id="cidCfg" name="cid" type="text" value="${h(i.clientId)}" placeholder="123…apps.googleusercontent.com" autocomplete="off"></label>
    <div class="actions"><button class="btn" type="submit">Guardar ID</button>${i.clientId?'<button class="btn gold" type="button" data-a="syncLink">Vincular Google Drive</button>':''}</div></form>
    <p class="small muted">El ID se obtiene una sola vez en Google Cloud. Los pasos están en la guía de instalación (LEEME).</p>`;
  return`<div class="totals">
    <div><span>Cuenta</span><b>${h(i.email||'—')}</b></div>
    <div><span>Estado</span><span><span class="sdot ${syncCls(i)}"></span> ${h(syncText(i))}</span></div>
    <div><span>Última sincronización</span><span>${i.lastSync?fdt(new Date(i.lastSync).toISOString()):'—'}</span></div>
    <div><span>Último respaldo diario</span><span>${i.lastBackup?i.lastBackup.split('-').reverse().join('/'):'—'}</span></div>
    <div><span>Este dispositivo</span><span>${h(me?me.nombre:(isMobile?'Celular':'Computadora'))} · punto de venta ${pad(myPV(),4)}</span></div></div>
   ${i.msg&&(i.status==='error'||i.status==='auth')?`<p class="small" style="color:var(--danger)">${h(i.msg)}</p>`:''}
   <div class="actions"><button class="btn pri" data-a="syncNow">Sincronizar ahora</button>${i.status==='auth'?'<button class="btn gold" data-a="syncReconnect">Reconectar</button>':''}<button class="btn" data-a="backupNow">Respaldar ahora</button><button class="btn" data-a="driveList">Ver respaldos</button><button class="btn danger" data-a="syncUnlinkAsk">Desvincular</button></div>
   ${ds.length?table([{n:'Dispositivo'},{n:'Punto de venta'},{n:'Último uso'}],ds.map(d=>`<tr><td>${h(d.nombre)}${d.id===DEV?' <span class="pill p-gold">este</span>':''}</td><td class="mono">${pad(d.pv||1,4)}</td><td class="small">${fdt(d.visto)}</td></tr>`),''):''}
   ${me?`<form class="row" data-form="devName" style="align-items:end"><label class="f">Nombre de este dispositivo<input type="text" name="nombre" value="${h(me.nombre)}" maxlength="30"></label><div><button class="btn sm" type="submit">Guardar nombre</button></div></form>`:''}`}
let bip=null;
const standalone=()=>matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
const isIOS=/iPhone|iPad|iPod/.test(navigator.userAgent)||(navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
function installBtn(){if(standalone())return'';if(bip)return'<button class="btn sm" data-a="installApp">Instalar app</button>';return'<button class="btn sm" data-a="installHelp">Instalar app</button>'}
function installInner(){
  if(standalone())return'<p class="small">La app ya está instalada en este dispositivo. Se abre desde su ícono y funciona sin conexión.</p>';
  return`<p class="small muted">Instalala en la computadora y en el celular: queda con su ícono, abre en ventana propia y funciona sin internet. Los datos se sincronizan al recuperar la conexión.</p><div class="actions">${installBtn()}</div>`}
function refreshSyncUI(){const i=SY.info(),a=document.activeElement;
  const c=$('#syncChip');if(c)c.innerHTML=chipInner(i);
  const l=$('#loginSync');if(l&&!(a&&l.contains(a)&&a.tagName==='INPUT'))l.innerHTML=syncCardInner(i);
  const d=$('#driveBox');if(d&&!(a&&d.contains(a)&&a.tagName==='INPUT'))d.innerHTML=driveInner(i);
  const ib=$('#installBox');if(ib)ib.innerHTML=installInner()}
async function run(fn){if(S.busy)return;S.busy=true;try{await fn()}catch(e){console.error(e);toast('No se pudo guardar: '+(e&&(e.message||e.code)||'error desconocido'),'err')}finally{S.busy=false}}

/* ================= período ================= */
function range(){const p=S.per,r=sod(p.ref);
  if(p.tipo==='dia')return[r,addDays(r,1)];
  if(p.tipo==='semana'){const s=addDays(r,-((r.getDay()+6)%7));return[s,addDays(s,7)]}
  if(p.tipo==='mes')return[new Date(r.getFullYear(),r.getMonth(),1),new Date(r.getFullYear(),r.getMonth()+1,1)];
  if(p.tipo==='anio')return[new Date(r.getFullYear(),0,1),new Date(r.getFullYear()+1,0,1)];
  const s=sod(p.desde||r),e=addDays(sod(p.hasta||r),1);return[s,e]}
const inPer=iso=>{if(!iso)return false;const t=new Date(iso),R=range();return t>=R[0]&&t<R[1]};
function perLabel(){const[s,e]=range(),p=S.per;
  if(p.tipo==='dia')return s.toLocaleDateString('es-AR',{weekday:'short',day:'numeric',month:'short',year:'numeric'});
  if(p.tipo==='semana')return s.toLocaleDateString('es-AR',{day:'numeric',month:'short'})+' – '+addDays(e,-1).toLocaleDateString('es-AR',{day:'numeric',month:'short'});
  if(p.tipo==='mes'){const t=s.toLocaleDateString('es-AR',{month:'long',year:'numeric'});return t[0].toUpperCase()+t.slice(1)}
  if(p.tipo==='anio')return'Año '+s.getFullYear();
  return fdate(s)+' – '+fdate(addDays(e,-1))}
function perCtrl(){const p=S.per,b=(t,n)=>`<button data-a="perTipo" data-v="${t}" aria-pressed="${p.tipo===t}">${n}</button>`;
  return`<div class="per"><div class="seg" role="group" aria-label="Período">${b('dia','Día')}${b('semana','Semana')}${b('mes','Mes')}${b('anio','Año')}${b('rango','Rango')}</div>`+
  (p.tipo==='rango'?`<div class="pnav"><input type="date" id="perDesde" data-in="perDesde" value="${inD(range()[0])}" aria-label="Desde"><span class="muted">a</span><input type="date" id="perHasta" data-in="perHasta" value="${inD(addDays(range()[1],-1))}" aria-label="Hasta"></div>`
  :`<div class="pnav"><span class="lbl">${h(perLabel())}</span><button data-a="perMove" data-v="-1" aria-label="Período anterior">‹</button><button data-a="perMove" data-v="1" aria-label="Período siguiente">›</button></div>`)+`</div>`}

/* ================= cálculos ================= */
const ventasOk=()=>S.d.ventas.filter(v=>v.estado!=='anulada');
function saldoCuenta(c,hasta){return(+c.saldoInicial||0)+S.d.fondos.filter(f=>f.cuenta===c.id&&(!hasta||new Date(f.fecha)<hasta)).reduce((a,f)=>a+(f.tipo==='ingreso'?1:-1)*(+f.monto||0),0)}
const cuentasOrd=()=>[...S.d.cuentas].sort((a,b)=>(a.orden||9)-(b.orden||9)||String(a.nombre).localeCompare(b.nombre));
function cuentaDeMedio(m){const c=S.d.cuentas.find(c=>c.medio===m);return c?c.id:(S.d.cuentas[0]||{}).id||''}
function resumen(){const V=ventasOk().filter(v=>inPer(v.fecha)),C=S.d.compras.filter(c=>inPer(c.fecha)),G=S.d.gastos.filter(g=>inPer(g.fecha));
  const ingresos=V.reduce((a,v)=>a+(+v.total||0),0),compras=C.reduce((a,c)=>a+(+c.total||0),0);
  const gCom=G.filter(g=>g.tipo==='comercial').reduce((a,g)=>a+(+g.monto||0),0),gFijo=G.filter(g=>g.tipo==='fijo').reduce((a,g)=>a+(+g.monto||0),0);
  const cmv=V.reduce((a,v)=>a+(v.items||[]).reduce((b,i)=>b+(+i.costo||0)*(+i.cant||0),0),0);
  return{V,C,G,ingresos,compras,gCom,gFijo,gastosCom:compras+gCom,beneficio:ingresos-compras-gCom-gFijo,cmv}}
function nextNro(){const pv=myPV();return S.d.ventas.filter(v=>(+v.pv||1)===pv).reduce((m,v)=>Math.max(m,+v.nro||0),0)+1}
const nroComp=v=>pad(v.pv||1,4)+'-'+pad(v.nro,8);
function nextOC(){const pv=myPV();let n=0;for(const c of S.d.compras){const s=String(c.nroOC||'');let m=/^OC-(\d{4})-(\d+)$/.exec(s),p,k;if(m){p=+m[1];k=+m[2]}else if((m=/^OC-(\d+)$/.exec(s))){p=1;k=+m[1]}else continue;if(p===pv&&k>n)n=k}return'OC-'+pad(pv,4)+'-'+pad(n+1,5)}
function alertas(){const A=[];const nowD=new Date();
  {const lc=[...S.d.cierres].sort(byFechaDesc)[0],desde=new Date(Math.max(lc?+new Date(lc.fecha):0,+nowD-7*864e5)),hoy=sod(nowD),pend=ventasOk().filter(v=>{const t=new Date(v.fecha);return t>desde&&t<hoy});
   if(pend.length){const d=new Date(Math.max(...pend.map(v=>+new Date(v.fecha))));A.push({p:'media',t:'Falta cerrar la caja',d:pend.length+' venta(s) sin cierre · la última del '+fdate(d.toISOString()),go:'caja'})}
   S.d.cierres.filter(c=>Math.abs(c.diferencia||0)>=.01&&(nowD-new Date(c.fecha))<7*864e5).forEach(c=>A.push({p:Math.abs(c.diferencia)>=1000?'alta':'media',t:'Diferencia de caja: '+money(c.diferencia),d:fdt(c.fecha)+' · '+(c.usuario||''),go:'caja'}))}
  S.d.solicitudes.filter(x=>x.estado==='pendiente').forEach(x=>A.push({p:'alta',t:'Pedido de '+(x.usuario||'mostrador')+': '+(SOL_T[x.tipo]||x.tipo),d:solDesc(x),go:'productos',tab:'pedidos'}));
  if(!S.cfg.pinHash)A.push({p:'alta',t:'Clave gerencial por defecto (1234)',d:'Cambiala en Configuración y copias.',go:'config'});
  S.d.productos.filter(p=>p.activo!==false&&sinPrecio(p)).forEach(p=>A.push({p:'alta',t:'Sin precio de venta: '+prodName(p),d:p.codigo+' · cargado desde Compras',go:'productos',tab:'catalogo'}));
  S.d.chequeos.filter(c=>c.estado==='pendiente').forEach(c=>A.push({p:'media',t:'Diferencia en chequeo: '+c.nombre,d:c.codigo+' · sistema '+c.esperado+', contado '+c.contado+' · '+(c.usuario||''),go:'productos',tab:'chequeos'}));
  S.d.productos.filter(p=>p.activo!==false).forEach(p=>{
    if((+p.stock||0)<=0)A.push({p:'alta',t:'Sin stock: '+prodName(p),d:p.codigo+' · mínimo '+(p.stockMin||0),go:'productos'});
    else if((+p.stock||0)<=(+p.stockMin||0))A.push({p:'media',t:'Bajo mínimo: '+prodName(p),d:p.codigo+' · quedan '+p.stock+' (mín. '+p.stockMin+')',go:'productos'})});
  S.d.compras.filter(c=>c.estado!=='recibida').forEach(c=>{const dias=Math.floor((nowD-new Date(c.fecha))/864e5);
    A.push({p:dias>7?'alta':'media',t:(c.estado==='parcial'?'Recepción parcial ':'Recepción pendiente ')+c.nroOC,d:(c.proveedorNombre||'')+' · hace '+dias+' día(s)',go:'compras'})});
  const umbral=+S.cfg.umbralFondos||0;
  S.d.cuentas.forEach(c=>{const s=saldoCuenta(c);if(s<0)A.push({p:'alta',t:'Saldo negativo en '+c.nombre,d:money(s),go:'bancos'});else if(umbral&&s<umbral)A.push({p:'media',t:'Fondos bajos en '+c.nombre,d:money(s)+' (umbral '+money(umbral)+')',go:'bancos'});
    const nc=S.d.fondos.filter(f=>f.cuenta===c.id&&!f.conciliado&&(nowD-new Date(f.fecha))>30*864e5).length;
    if(nc)A.push({p:'baja',t:nc+' movimiento(s) sin conciliar en '+c.nombre,d:'Con más de 30 días',go:'bancos'})});
  const si=SY.info();
  if(!si.linked)A.push({p:'media',t:'Google Drive sin vincular',d:'No hay sincronización entre dispositivos ni respaldo diario.',go:'config'});
  else{if(si.status==='auth')A.push({p:'alta',t:'Reconectá Google Drive',d:'La sesión venció. Los cambios quedan en este dispositivo.',go:'config'});
    else if(si.status==='error')A.push({p:'alta',t:'Error de sincronización',d:si.msg,go:'config'});
    const lb=si.lastBackup;if(!lb||(Date.parse(SY.today())-Date.parse(lb))>2*864e5)A.push({p:'media',t:'Respaldo diario atrasado',d:lb?'Último: '+lb.split('-').reverse().join('/'):'Todavía no se generó ninguno',go:'config'})}
  if(COLS.some(c=>S.d[c].some(x=>x.ejemplo)))A.push({p:'baja',t:'Hay datos de ejemplo cargados',d:'Borralos desde Configuración antes de operar.',go:'config'});
  const o={alta:0,media:1,baja:2};return A.sort((a,b)=>o[a.p]-o[b.p])}

/* ================= login ================= */
function renderLogin(){if(S.role)return;const L=$('#login');L.hidden=false;$('#shell').hidden=true;
  L.innerHTML=`<div class="login-box">
   <div class="brand">${brandMark()}<div><b>${h(S.cfg.nombre||'Monte Growshop')}</b><small>Sistema de gestión</small></div></div>
   <div class="roles">
    <form class="role" data-form="loginGer">
      <span class="eyebrow" style="color:#d8b049">Acceso completo</span><h2>Usuario gerencial</h2>
      <p>Panel, productos, bancos, gastos, reportes y configuración.</p>
      <label class="f" for="pinIn" style="color:#a9c7b2">Clave de 4 dígitos</label>
      <div class="pin"><input id="pinIn" type="password" inputmode="numeric" maxlength="4" pattern="\\d{4}" autocomplete="off" required><button class="btn gold" type="submit">Ingresar</button></div>
      <div class="err-text" id="pinErr"></div>
    </form>
    <div class="role">
      <span class="eyebrow" style="color:#d8b049">Mostrador</span><h2>Usuario comercial</h2>
      <p>Cargar ventas y compras, consultar stock y confirmar recepciones.</p>
      <button class="btn gold" data-a="loginCom" style="justify-self:start">Ingresar</button>
    </div>
   </div>
   <div class="role sync-card" id="loginSync">${syncCardInner(SY.info())}</div></div>`}

/* ================= shell ================= */
function render(){
  if(!S.role){renderLogin();return}
  $('#login').hidden=true;$('#shell').hidden=false;
  const vs=Object.entries(VIEWS).filter(([,v])=>v.roles.includes(S.role));
  if(!vs.some(([k])=>k===S.view))S.view=vs[0][0];
  $('#side').innerHTML=`<div class="brand">${brandMark()}<div><b>${h(S.cfg.nombre||'Monte Growshop')}</b><small>Gestión</small></div></div>
   <nav aria-label="Módulos">${vs.map(([k,v])=>`<button data-a="nav" data-v="${k}" ${S.view===k?'aria-current="page"':''} title="${h(v.n)}"><svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="${v.i}"/></svg><span>${h(v.n)}</span></button>`).join('')}</nav>
   <div class="side-foot"><button class="sync-chip" id="syncChip" data-a="syncModal" title="Estado de sincronización">${chipInner(SY.info())}</button><div class="who"><span class="role-lbl">${isGer()?'Gerencial':'Comercial'} ·</span><span>${h(userName())}</span></div><button data-a="logout">Cambiar usuario</button></div>`;
  const M=$('#main');const vals=captureVals(M);
  Object.values(charts).forEach(c=>{try{c.destroy()}catch{}});charts={};
  let html='';
  if(S.loadErr)html+=`<div class="banner">${h(S.loadErr)}</div>`;
  if(!S.loaded)html+=`<div class="card"><p class="muted">Cargando datos…</p></div>`;
  else html+=V[S.view]();
  M.innerHTML=html;restoreVals(M,vals);
  if(S.loaded&&P[S.view])P[S.view]();
}
function captureVals(M){const o={};M.querySelectorAll('input[id],select[id],textarea[id]').forEach(e=>{if(e.dataset.keep==='no')return;o[e.id]=e.type==='checkbox'?e.checked:e.value});return o}
function restoreVals(M,o){Object.entries(o).forEach(([id,v])=>{const e=M.querySelector('#'+CSS.escape(id));if(!e||e.dataset.keep==='no')return;if(e.type==='checkbox')e.checked=v;else if(e.type!=='file')e.value=v})}
let schT=null;
function schedule(){clearTimeout(schT);schT=setTimeout(()=>{if(typing()||!$('#modal').hidden){S.pending=true;return}S.pending=false;render()},60)}
function typing(){const a=document.activeElement;return a&&$('#main').contains(a)&&/^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName)&&a.type!=='checkbox'}
document.addEventListener('focusout',()=>setTimeout(()=>{if(S.pending&&!typing()&&$('#modal').hidden){S.pending=false;render()}},200));
function modal(html){const m=$('#modal');m.innerHTML=`<div class="modal" role="dialog" aria-modal="true">${html}</div>`;m.hidden=false;const f=m.querySelector('input,select,button');if(f)f.focus()}
function closeModal(){if(S.camOn)S.lastT=Date.now();$('#modal').hidden=true;$('#modal').innerHTML='';if(S.pending){S.pending=false;render()}}
$('#modal').addEventListener('click',e=>{if(e.target.id==='modal')closeModal()});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!$('#modal').hidden)closeModal()});

const tabs=(key,list)=>`<div class="tabs" role="tablist">${list.map(([k,n])=>`<button role="tab" data-a="tab" data-k="${key}" data-v="${k}" aria-selected="${S.tab[key]===k}">${n}</button>`).join('')}</div>`;
const head=(eyebrow,title,sub,right)=>`<div class="head"><div><div class="eyebrow">${eyebrow}</div><h1>${title}</h1>${sub?`<p>${sub}</p>`:''}</div>${right||''}</div>`;
const table=(cols,rows,emptyMsg)=>`<div class="tw"><table><thead><tr>${cols.map(c=>`<th${c.r?' class="num"':''}>${c.n}</th>`).join('')}</tr></thead><tbody>${rows.length?rows.join(''):`<tr><td colspan="${cols.length}" class="empty">${emptyMsg}</td></tr>`}</tbody></table></div>`;
const optCuentas=sel=>cuentasOrd().map(c=>`<option value="${h(c.id)}" ${c.id===sel?'selected':''}>${h(c.nombre)}</option>`).join('');

/* ================= vistas ================= */
const V={},P={};

/* ---------- Panel ---------- */
V.panel=()=>{const R=resumen(),A=alertas(),tot=S.d.cuentas.reduce((a,c)=>a+saldoCuenta(c),0);
  const feed=[...S.d.actividad].sort(byFechaDesc).slice(0,12);
  return head(h(saludo()),'Panel principal','',perCtrl())+
  `${hoyVsAyer()}<div class="kpis">${(()=>{const PV=totalesEn(...prevRange());return`<div class="kpi"><span>Ventas</span><b>${money(R.ingresos)}</b><small class="muted">${R.V.length} comprobante(s) ${varPct(R.ingresos,PV.v)}</small>${spark('v',css('--c1'))}</div>
   <div class="kpi"><span>Compras</span><b>${money(R.compras)}</b><small class="muted">${R.C.length} orden(es) ${varPct(R.compras,PV.c,1)}</small>${spark('c',css('--c3'))}</div>
   <div class="kpi"><span>Gastos</span><b>${money(R.gCom+R.gFijo)}</b><small class="muted">fijos ${money(R.gFijo)} ${varPct(R.gCom+R.gFijo,PV.g,1)}</small>${spark('g',css('--danger'))}</div>`})()}
   <div class="kpi gold"><span>Fondos disponibles</span><b>${money(tot)}</b><small class="muted">${S.d.cuentas.length} cuenta(s)</small></div></div>
  <div class="grid2">
   <section class="card"><div class="card-h"><h2>Ventas</h2><select id="grpV" data-in="grpV" style="width:auto" aria-label="Agrupar ventas"><option value="categoria" ${S.grpV==='categoria'?'selected':''}>Por categoría</option><option value="medio" ${S.grpV==='medio'?'selected':''}>Por medio de pago</option><option value="usuario" ${S.grpV==='usuario'?'selected':''}>Por usuario</option></select></div>
     ${R.V.length?`<div class="chart-box"><canvas id="chV" aria-label="Gráfico circular de ventas"></canvas></div>`:emptyChart('Sin ventas en el período.')}
     <button class="link" data-a="toggle" data-v="dV">${S.open.dV?'Ocultar detalle ▴':'Ver detalle ▾'}</button>${S.open.dV?`<div class="detail">${grpTable(grpVentas(R.V))}</div>`:''}</section>
   <section class="card"><div class="card-h"><h2>Compras</h2><select id="grpC" data-in="grpC" style="width:auto" aria-label="Agrupar compras"><option value="proveedor" ${S.grpC==='proveedor'?'selected':''}>Por proveedor</option><option value="estado" ${S.grpC==='estado'?'selected':''}>Por estado</option><option value="categoria" ${S.grpC==='categoria'?'selected':''}>Por categoría</option></select></div>
     ${R.C.length?`<div class="chart-box"><canvas id="chC" aria-label="Gráfico circular de compras"></canvas></div>`:emptyChart('Sin compras en el período.')}
     <button class="link" data-a="toggle" data-v="dC">${S.open.dC?'Ocultar detalle ▴':'Ver detalle ▾'}</button>${S.open.dC?`<div class="detail">${grpTable(grpCompras(R.C))}</div>`:''}</section>
  </div>
  <div class="grid2">
   <section class="card"><div class="card-h"><h2>Alertas</h2><span class="small muted">${A.filter(a=>a.p==='alta').length} alta · ${A.filter(a=>a.p==='media').length} media · ${A.filter(a=>a.p==='baja').length} baja</span></div>
    <div class="alerts">${A.length?A.slice(0,14).map(a=>`<div class="alert ${a.p}"><span class="pill p-${a.p}">${a.p[0].toUpperCase()+a.p.slice(1)}</span><div style="min-width:0"><div>${h(a.t)}</div><small>${h(a.d)}</small></div><button class="btn sm" data-a="nav" data-v="${a.go}" ${a.tab?`data-t="${a.tab}"`:''}>Ver</button></div>`).join(''):'<p class="empty">Sin alertas. Todo en orden.</p>'}
    ${A.length>14?`<p class="small muted">y ${A.length-14} más.</p>`:''}</div></section>
   <section class="card"><h2>Actividad reciente</h2><div class="feed">${feed.length?feed.map(f=>`<div><span class="dot ${h(f.tipo)}"></span><span>${h(f.texto)} <span class="muted small">· ${h(f.usuario||'')}</span></span><span class="small muted">${fdt(f.fecha)}</span></div>`).join(''):'<p class="empty">Todavía no hay movimientos.</p>'}</div></section>
  </div>`};
function grpVentas(Vs){const g={};Vs.forEach(v=>{if(S.grpV==='medio'){const k=(MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n;g[k]=(g[k]||0)+(+v.total||0)}
  else if(S.grpV==='usuario'){const k=v.usuario||'—';g[k]=(g[k]||0)+(+v.total||0)}
  else(v.items||[]).forEach(i=>{const k=catName(i.cat);g[k]=(g[k]||0)+(+i.precio||0)*(+i.cant||0)})});return g}
function grpCompras(Cs){const g={},E={pendiente:'Pendiente',parcial:'Parcial',recibida:'Recibida'};Cs.forEach(c=>{if(S.grpC==='categoria')(c.items||[]).forEach(i=>{const k=catName(i.cat);g[k]=(g[k]||0)+(+i.costo||0)*(+i.cant||0)});else{const k=S.grpC==='estado'?E[c.estado]||c.estado:(c.proveedorNombre||'—');g[k]=(g[k]||0)+(+c.total||0)}});return g}
function grpTable(g){const e=Object.entries(g).sort((a,b)=>b[1]-a[1]),t=e.reduce((a,x)=>a+x[1],0);
  return table([{n:'Grupo'},{n:'Monto',r:1},{n:'%',r:1}],e.map(([k,v])=>`<tr><td>${h(k)}</td><td class="num">${money(v)}</td><td class="num">${t?(v/t*100).toFixed(1):0}%</td></tr>`).concat(e.length?[`<tr><td><b>Total</b></td><td class="num"><b>${money(t)}</b></td><td class="num">100%</td></tr>`]:[]),'Sin datos.')}
const PAL=()=>['--c1','--c2','--c3','--c4','--c5','--c6','--c7','--c8'].map(css);
function donut(id,g){const el=document.getElementById(id);if(!el||!window.Chart)return;const e=Object.entries(g).sort((a,b)=>b[1]-a[1]);
  charts[id]=new Chart(el,{type:'doughnut',data:{labels:e.map(x=>x[0]),datasets:[{data:e.map(x=>Math.round(x[1]*100)/100),backgroundColor:PAL(),borderColor:css('--surface'),borderWidth:2}]},
   options:{maintainAspectRatio:false,animation:chartAnim(id),cutout:'58%',plugins:{legend:{position:narrow(el)?'bottom':'right',labels:{color:css('--ink'),boxWidth:12,font:{family:'Inter'}}},tooltip:{callbacks:{label:c=>' '+c.label+': '+money(c.raw)}}}}})}
P.panel=()=>{const R=resumen();donut('chV',grpVentas(R.V));donut('chC',grpCompras(R.C))};

/* ---------- Ventas ---------- */
V.ventas=()=>{const lst=S.d.ventas.filter(v=>inPer(v.fecha)).sort(byFechaDesc);
  return head('Mostrador','Ventas','Cada venta descuenta stock y emite un comprobante interno.')+
  `${quickHTML()}<div class="grid-sale"><section class="card"><h2>Nueva venta</h2>
    <div class="row"><label class="f" for="vBuscar">Buscar producto<input type="search" id="vBuscar" data-in="vBuscar" data-keep="no" placeholder="Código o nombre" autocomplete="off"></label>
    <label class="f" for="vProv">Proveedor (opcional)<select id="vProv" data-in="vProv">${optProv(S.vProv,'Todos los proveedores')}</select></label></div>
    <div class="results" id="vRes"></div>
    <div id="vCart"></div></section>
   <section class="card"><h2>Cobro</h2>
    <label class="f" for="vMedio">Medio de pago<select id="vMedio" data-in="vMedio">${MEDIOS.map(m=>`<option value="${m.id}">${m.n}${m.id==='qr'&&+S.cfg.recargoQR?' (+'+S.cfg.recargoQR+'%)':''}</option>`).join('')}</select></label>
    <div id="vTot"></div>
    <button class="btn pri" data-a="vConfirmar">Confirmar venta y emitir comprobante</button>
    <p class="small muted">Atiende: ${h(userName())}. Comprobante interno, no válido como factura.</p></section></div>
  <section class="card"><div class="card-h"><h2>Ventas del período</h2>${perCtrl()}</div>
   ${table([{n:'Comprobante'},{n:'Fecha'},{n:'Ítems',r:1},{n:'Medio'},{n:'Usuario'},{n:'Total',r:1},{n:'Estado'},{n:''}],
    lst.map(v=>`<tr class="${v.estado==='anulada'?'off':''}"><td class="mono">${nroComp(v)}</td><td>${fdt(v.fecha)}</td><td class="num">${(v.items||[]).reduce((a,i)=>a+(+i.cant||0),0)}</td><td>${h((MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n)}</td><td>${h(v.usuario)}</td><td class="num">${money(v.total)}</td><td>${v.estado==='anulada'?'<span class="pill p-alta">Anulada</span>':'<span class="pill p-ok">Emitida</span>'}${v.ejemplo?' <span class="pill p-baja">Ejemplo</span>':''}</td><td><div class="actions"><button class="btn sm" data-a="vVer" data-id="${v.id}">Ver</button>${isGer()&&v.estado!=='anulada'?`<button class="btn sm danger" data-a="vAnular" data-id="${v.id}">Anular</button>`:''}</div></td></tr>`),'Sin ventas en el período.')}
   <p class="small muted">Total del período: <b>${money(lst.filter(v=>v.estado!=='anulada').reduce((a,v)=>a+(+v.total||0),0))}</b></p></section>`};
P.ventas=()=>{drawCart();searchSale('')};
function searchProducts(q,prov){q=q.trim().toLowerCase();let ps=S.d.productos.filter(p=>p.activo!==false);
  if(prov)ps=ps.filter(p=>provDe(p)===prov);
  const r=q?ps.filter(p=>(p.codigo+' '+(p.barras||'')+' '+p.nombre+' '+(p.variante||'')+' '+(p.descripcion||'')+' '+provName(provDe(p))).toLowerCase().includes(q)):ps;
  return r.sort((a,b)=>String(a.codigo).localeCompare(b.codigo)).slice(0,prov?40:8)}
function searchSale(q){const el=$('#vRes');if(!el)return;const r=searchProducts(q,S.vProv);
  el.innerHTML=r.length?r.map(p=>{const sp=sinPrecio(p),pv=provName(provDe(p));return`<button data-a="cartAdd" data-id="${p.id}" ${(+p.stock||0)<=0||sp?'disabled':''}><span class="code">${h(p.codigo)}</span><span style="min-width:0">${h(prodName(p))}<br><small class="muted">Stock: ${+p.stock||0}${pv?' · ':''}</small>${pv?`<small class="prov">${h(pv)}</small>`:''}</span><b class="num">${sp?'<small class="muted">Sin precio</small>':money(p.precio)}</b></button>`}).join(''):`<p class="empty">${S.d.productos.length?'No hay coincidencias.':'Todavía no hay productos cargados.'}</p>`}
function drawCart(){const el=$('#vCart');if(!el)return;
  el.innerHTML=S.cart.length?table([{n:'Producto'},{n:'Cant.',r:1},{n:'Precio',r:1},{n:'Subtotal',r:1},{n:''}],S.cart.map((c,i)=>{const p=S.d.productos.find(x=>x.id===c.id)||{};
    return`<tr><td><span class="code">${h(c.codigo)}</span> ${h(c.nombre)}<br><small class="muted">Disponible: ${+p.stock||0}</small></td><td class="num"><div class="stepper"><button type="button" data-a="cartMinus" data-i="${i}" aria-label="Restar uno">−</button><input class="q" type="number" min="1" step="1" inputmode="numeric" value="${c.cant}" data-in="cartQty" data-i="${i}" aria-label="Cantidad"><button type="button" data-a="cartPlus" data-i="${i}" aria-label="Sumar uno">+</button></div></td><td class="num">${money(c.precio)}</td><td class="num">${money(c.precio*c.cant)}</td><td><button class="btn sm" data-a="cartDel" data-i="${i}" aria-label="Quitar">✕</button></td></tr>`}),''):'<p class="empty">Agregá productos desde la búsqueda.</p>';
  drawTot()}
function saleCalc(){const sub=S.cart.reduce((a,c)=>a+c.precio*c.cant,0),medio=($('#vMedio')||{}).value||'efectivo',pct=medio==='qr'?(+S.cfg.recargoQR||0):0,rec=Math.round(sub*pct)/100;return{sub,pct,rec,total:sub+rec,medio}}
function drawTot(){const el=$('#vTot');if(!el)return;const c=saleCalc();el.innerHTML=`<div class="totals"><div><span>Subtotal</span><span class="num">${money(c.sub)}</span></div>${c.pct?`<div><span>Recargo QR (${c.pct}%)</span><span class="num">${money(c.rec)}</span></div>`:''}<div class="grand"><span>Total</span><span class="num">${money(c.total)}</span></div></div>`}
async function confirmarVenta(){if(!S.cart.length){toast('Agregá al menos un producto.','err');return}
  for(const c of S.cart){const p=S.d.productos.find(x=>x.id===c.id);if(!p){toast('Un producto ya no existe: '+c.nombre,'err');return}if(c.cant>(+p.stock||0)){toast('Stock insuficiente de '+c.nombre+' (disponible '+(+p.stock||0)+').','err');return}}
  if(!S.d.cuentas.length){toast('Falta configurar las cuentas en Bancos.','err');return}
  await run(async()=>{const k=saleCalc(),nro=nextNro(),fecha=now(),cuenta=cuentaDeMedio(k.medio);
    const items=S.cart.map(c=>({id:c.id,codigo:c.codigo,nombre:c.nombre,cat:c.cat,cant:c.cant,precio:c.precio,costo:c.costo}));
    const venta={fecha,nro,pv:myPV(),tipoComp:'Comprobante interno X',cae:null,items,subtotal:k.sub,recargoPct:k.pct,recargo:k.rec,total:k.total,medio:k.medio,cuenta,usuario:userName(),estado:'emitida'};
    const ref=await add('ventas',venta);
    for(const c of items){const p=S.d.productos.find(x=>x.id===c.id),ns=(+p.stock||0)-c.cant;p.stock=ns;
      await upd('productos',p.id,{stock:ns});await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'venta',cantidad:-c.cant,saldo:ns,ref:nroComp(venta),usuario:userName()})}
    await add('fondos',{fecha,cuenta,tipo:'ingreso',monto:k.total,concepto:'Venta '+nroComp(venta),origen:'venta',ref:ref.id,conciliado:false,usuario:userName()});
    await act('venta','Venta '+nroComp(venta)+' por '+money(k.total));
    S.cart=[];render();S.justSold=true;verComprobante({...venta,id:ref.id});toast('Venta registrada.')})}
function verComprobante(v){const c=S.cfg;
  modal(`<div class="card-h"><h2>Comprobante ${nroComp(v)}</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
  <div class="ticket" id="ticket"><div class="t-h">${c.logo&&String(c.logo).startsWith('data:image/')?`<img class="t-logo" src="${c.logo}" alt="">`:''}<b>${h(c.nombre||'Monte Growshop')}</b>${c.razonSocial?`<span>${h(c.razonSocial)}</span>`:''}${c.cuit?`<span>CUIT ${h(c.cuit)}</span>`:''}${c.direccion?`<span>${h(c.direccion)}</span>`:''}
   <b style="margin-top:6px">COMPROBANTE INTERNO X</b><span>No válido como factura</span><span>N.º ${nroComp(v)} · ${fdt(v.fecha)}</span><span>Consumidor final</span></div>
   <table><thead><tr><th>Cant.</th><th>Detalle</th><th class="num">P. unit.</th><th class="num">Importe</th></tr></thead><tbody>${(v.items||[]).map(i=>`<tr><td>${i.cant}</td><td>${h(i.codigo)} ${h(i.nombre)}</td><td class="num">${money(i.precio)}</td><td class="num">${money(i.precio*i.cant)}</td></tr>`).join('')}</tbody></table>
   <div class="totals"><div><span>Subtotal</span><span class="num">${money(v.subtotal)}</span></div>${v.recargo?`<div><span>Recargo ${v.recargoPct}%</span><span class="num">${money(v.recargo)}</span></div>`:''}<div class="grand"><span>TOTAL</span><span class="num">${money(v.total)}</span></div></div>
   <span>Pago: ${h((MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n)} · Atendió: ${h(v.usuario)}</span>${v.estado==='anulada'?'<b style="color:var(--danger)">ANULADO</b>':''}</div>
  <div class="actions"><button class="btn" data-a="copyTicket">Copiar texto</button></div>`)}
async function anularVenta(id){const v=S.d.ventas.find(x=>x.id===id);if(!v)return;
  await run(async()=>{const fecha=now();await upd('ventas',id,{estado:'anulada',anulada:{fecha,usuario:userName()}});
   for(const i of v.items||[]){const p=S.d.productos.find(x=>x.id===i.id);if(!p)continue;const ns=(+p.stock||0)+(+i.cant||0);p.stock=ns;await upd('productos',p.id,{stock:ns});
     await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'anulación',cantidad:+i.cant,saldo:ns,ref:nroComp(v),usuario:userName()})}
   await add('fondos',{fecha,cuenta:v.cuenta,tipo:'egreso',monto:v.total,concepto:'Anulación '+nroComp(v),origen:'anulacion',ref:id,conciliado:false,usuario:userName()});
   await act('venta','Anulación del comprobante '+nroComp(v));closeModal();toast('Venta anulada. Stock y fondos revertidos.')})}

/* ---------- Compras ---------- */
V.compras=()=>{const t=S.tab.compras;return head('Abastecimiento','Compras','Las compras suman stock recién al confirmar la recepción.')+tabs('compras',[['ordenes','Órdenes de compra'],['proveedores','Proveedores ('+S.d.proveedores.length+')']])+(t==='proveedores'?vProveedores():vOrdenes())};
function vOrdenes(){const pend=S.d.compras.filter(c=>c.estado!=='recibida').sort(byFechaDesc),lst=S.d.compras.filter(c=>inPer(c.fecha)).sort(byFechaDesc);
  const E={pendiente:'<span class="pill p-media">Pendiente</span>',parcial:'<span class="pill p-baja">Parcial</span>',recibida:'<span class="pill p-ok">Recibida</span>'};
  const row=c=>`<tr><td class="mono">${h(c.nroOC)}</td><td>${fdate(c.fecha)}</td><td>${h(c.proveedorNombre)}</td><td class="num">${(c.items||[]).length}</td><td class="num">${money(c.total)}</td><td>${E[c.estado]||''}${c.ejemplo?' <span class="pill p-baja">Ejemplo</span>':''}</td><td>${h(c.usuario)}</td><td><div class="actions">${c.estado!=='recibida'?`<button class="btn sm pri" data-a="cRecibir" data-id="${c.id}">Confirmar recepción</button>`:''}<button class="btn sm" data-a="cVer" data-id="${c.id}">Ver</button></div></td></tr>`;
  const cols=[{n:'Orden'},{n:'Fecha'},{n:'Proveedor'},{n:'Ítems',r:1},{n:'Total',r:1},{n:'Estado'},{n:'Cargó'},{n:''}];
  return`<div class="grid-sale"><section class="card"><h2>Nueva compra</h2>
   ${S.d.proveedores.length?`<label class="f" for="cProv">Proveedor<select id="cProv"><option value="">Elegí un proveedor…</option>${[...S.d.proveedores].sort((a,b)=>a.nombre.localeCompare(b.nombre)).map(p=>`<option value="${p.id}">${h(p.nombre)}</option>`).join('')}</select></label>`
     :`<div class="banner">Primero registrá un proveedor. <button class="link" data-a="tab" data-k="compras" data-v="proveedores">Ir a Proveedores</button></div>`}
   <div class="colbar"><label class="f" for="cBuscar" style="margin:0">Agregar producto del catálogo</label><button class="btn sm gold" data-a="npOpen">+ Producto nuevo</button></div>
   <input type="search" id="cBuscar" data-in="cBuscar" data-keep="no" placeholder="Código, nombre o proveedor" autocomplete="off"><div class="results" id="cRes"></div>
   <div id="cItemsBox"></div></section>
   <section class="card"><h2>Pago</h2>
    <label class="f" for="cCuenta">Se paga desde<select id="cCuenta">${optCuentas(cuentaDeMedio('transferencia'))}</select></label>
    <label class="f" for="cFecha">Fecha<input type="date" id="cFecha" value="${inD(new Date())}"></label>
    <label class="f" for="cObs">Observaciones<textarea id="cObs" placeholder="N.º de remito, condiciones, etc."></textarea></label>
    <div id="cTot"></div><button class="btn pri" data-a="cConfirmar">Registrar orden de compra</button></section></div>
  <section class="card"><h2>Pendientes de recepción</h2>${table(cols,pend.map(row),'No hay compras pendientes.')}</section>
  <section class="card"><div class="card-h"><h2>Compras del período</h2>${perCtrl()}</div>${table(cols,lst.map(row),'Sin compras en el período.')}</section>`}
function vProveedores(){const ps=[...S.d.proveedores].sort((a,b)=>a.nombre.localeCompare(b.nombre));
  return`<section class="card"><h2>Registrar proveedor</h2><form class="form" data-form="provNuevo">
   <div class="row"><label class="f">Nombre o razón social *<input type="text" id="prNom" required></label><label class="f">CUIT<input type="text" id="prCuit" placeholder="30-12345678-9"></label><label class="f">Persona de contacto *<input type="text" id="prCont" required></label></div>
   <div class="row"><label class="f">Teléfono *<input type="tel" id="prTel" required></label><label class="f">Email<input type="email" id="prMail"></label><label class="f">Dirección<input type="text" id="prDir"></label></div>
   <div><button class="btn pri" type="submit">Guardar proveedor</button></div></form></section>
  <section class="card"><h2>Proveedores</h2>${table([{n:'Proveedor'},{n:'CUIT'},{n:'Contacto'},{n:'Teléfono'},{n:'Email'},{n:'Compras',r:1},{n:''}],
   ps.map(p=>`<tr><td><b>${h(p.nombre)}</b>${p.ejemplo?' <span class="pill p-baja">Ejemplo</span>':''}<br><small class="muted">${h(p.direccion||'')}</small></td><td class="mono">${h(p.cuit||'')}</td><td>${h(p.contacto)}</td><td>${h(p.telefono)}</td><td>${h(p.email||'')}</td><td class="num">${money(S.d.compras.filter(c=>c.proveedor===p.id).reduce((a,c)=>a+(+c.total||0),0))}</td><td>${isGer()?`<button class="btn sm" data-a="provEdit" data-id="${p.id}">Editar</button>`:''}</td></tr>`),'Todavía no hay proveedores registrados.')}</section>`}
P.compras=()=>{if(S.tab.compras==='ordenes'){drawCItems();searchCompra('')}};
function npCode(){const c=$('#npCode');if(c)c.textContent=genCode($('#npCat').value,$('#npFam').value)}
function npModal(){const cat=S.altaCat||'MAC',fs=familias(cat),prov=($('#cProv')||{}).value||'';
  modal(`<div class="card-h"><h2>Producto nuevo para el pedido</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
  <p class="small muted">Se agrega al catálogo con stock 0 y se suma a esta orden. El stock aumenta al confirmar la recepción.${isGer()?'':' El precio de venta lo define gerencia; hasta entonces no se puede vender.'}</p>
  <form class="form" data-form="npNuevo">
   <div class="row"><label class="f" for="npCat">Categoría<select id="npCat" data-in="npCat">${allCats().map(c=>`<option value="${c.id}" ${c.id===cat?'selected':''}>${c.id} · ${h(catName(c.id))}</option>`).join('')}</select></label>
   <label class="f" for="npFam">Familia<select id="npFam" data-in="npFam"><option value="nueva">Producto nuevo (familia nueva)</option>${fs.map(([n,nm])=>`<option value="${n}">${pad(n,3)} · ${h(nm)} (nueva variante)</option>`).join('')}</select></label></div>
   <div class="row"><label class="f" for="npNom">Nombre *<input type="text" id="npNom" required placeholder="Ej.: Maceta soplada negra"></label><label class="f" for="npVar">Variante<input type="text" id="npVar" placeholder="Ej.: 20 L"></label></div>
   <label class="f" for="npProv">Proveedor *<select id="npProv" required>${optProv(prov,'Elegí un proveedor…')}</select></label>
   <label class="f" for="npDesc">Descripción<input type="text" id="npDesc" placeholder="Marca, medidas, uso"></label>
   <div class="row"><label class="f" for="npCant">Cantidad a pedir *<input type="number" id="npCant" min="1" step="1" value="1" required></label><label class="f" for="npCosto">Costo unitario *<input type="number" id="npCosto" min="0" step="0.01" required></label></div>
   ${isGer()?`<div class="row"><label class="f" for="npPrecio">Precio de venta<input type="number" id="npPrecio" min="0" step="0.01" placeholder="Opcional"></label><label class="f" for="npMin">Stock mínimo<input type="number" id="npMin" min="0" step="1" value="1"></label></div>`:''}
   <div class="totals"><div><span>Código asignado</span><span class="code" id="npCode">${genCode(cat,'nueva')}</span></div></div>
   <div class="actions"><button class="btn pri" type="submit">Crear y agregar al pedido</button><button class="btn" type="button" data-a="closeModal">Cancelar</button></div></form>`)}
async function npGuardar(){const nombre=$('#npNom').value.trim(),prov=$('#npProv').value,cant=Math.floor(toNum($('#npCant').value)),costo=toNum($('#npCosto').value);
  if(!nombre||!prov||cant<1||!(costo>0)){toast('Completá nombre, proveedor, cantidad y costo.','err');return}
  await run(async()=>{const cat=$('#npCat').value,codigo=genCode(cat,$('#npFam').value),fecha=now(),precio=isGer()?toNum(($('#npPrecio')||{}).value):0;
    const p={codigo,cat,nombre,variante:$('#npVar').value.trim(),descripcion:$('#npDesc').value.trim(),proveedor:prov,precio,costo,stock:0,stockMin:isGer()?Math.max(0,Math.floor(toNum(($('#npMin')||{}).value))):1,activo:true,pendientePrecio:!(precio>0),creado:fecha};
    const ref=await add('productos',p);if(!S.d.productos.some(x=>x.id===ref.id))S.d.productos.push({id:ref.id,...p});
    await add('movimientos',{fecha,producto:ref.id,codigo,nombre:prodName(p),tipo:'alta',cantidad:0,saldo:0,ref:'Alta desde Compras',usuario:userName()});
    await act('stock','Alta de '+codigo+' '+prodName(p)+' desde Compras');
    S.altaCat=cat;S.cItems.push({id:ref.id,codigo,nombre:prodName(p),cat,cant,costo});
    closeModal();const sel=$('#cProv');if(sel&&!sel.value)sel.value=prov;drawCItems();toast('Producto '+codigo+' creado y agregado al pedido.')})}
function searchCompra(q){const el=$('#cRes');if(!el)return;const r=searchProducts(q);el.innerHTML=r.length?r.map(p=>`<button data-a="cAdd" data-id="${p.id}"><span class="code">${h(p.codigo)}</span><span style="min-width:0">${h(prodName(p))}<br><small class="muted">Stock: ${+p.stock||0} · mín. ${+p.stockMin||0}</small></span><b class="num">${money(p.costo)}</b></button>`).join(''):`<p class="empty">${S.d.productos.length?'No hay coincidencias.':'Todavía no hay productos cargados.'}</p>`}
function drawCItems(){const el=$('#cItemsBox');if(!el)return;
  el.innerHTML=S.cItems.length?table([{n:'Producto'},{n:'Cant.',r:1},{n:'Costo unit.',r:1},{n:'Subtotal',r:1},{n:''}],S.cItems.map((c,i)=>`<tr><td><span class="code">${h(c.codigo)}</span> ${h(c.nombre)}</td><td class="num"><input class="q" type="number" min="1" step="1" value="${c.cant}" data-in="cQty" data-i="${i}" aria-label="Cantidad"></td><td class="num"><input class="money" type="number" min="0" step="0.01" value="${c.costo}" data-in="cCosto" data-i="${i}" aria-label="Costo unitario"></td><td class="num">${money(c.cant*c.costo)}</td><td><button class="btn sm" data-a="cDel" data-i="${i}" aria-label="Quitar">✕</button></td></tr>`),''):'<p class="empty">Agregá los productos pedidos.</p>';
  const t=$('#cTot');if(t)t.innerHTML=`<div class="totals"><div class="grand"><span>Total</span><span class="num">${money(S.cItems.reduce((a,c)=>a+c.cant*c.costo,0))}</span></div></div>`}
async function confirmarCompra(){const prov=S.d.proveedores.find(p=>p.id===($('#cProv')||{}).value);
  if(!prov){toast('Elegí un proveedor.','err');return}if(!S.cItems.length){toast('Agregá al menos un producto.','err');return}
  const cuenta=$('#cCuenta').value;if(!cuenta){toast('Elegí la cuenta de pago.','err');return}
  await run(async()=>{const fd=parseD($('#cFecha').value)||new Date(),f=new Date();fd.setHours(f.getHours(),f.getMinutes());const fecha=fd.toISOString();
    const nroOC=nextOC();
    const items=S.cItems.map(c=>({id:c.id,codigo:c.codigo,nombre:c.nombre,cat:c.cat,cant:c.cant,costo:c.costo,recibido:0})),total=items.reduce((a,i)=>a+i.cant*i.costo,0);
    const ref=await add('compras',{fecha,nroOC,proveedor:prov.id,proveedorNombre:prov.nombre,items,total,cuenta,obs:$('#cObs').value.trim(),estado:'pendiente',usuario:userName()});
    await add('fondos',{fecha,cuenta,tipo:'egreso',monto:total,concepto:'Compra '+nroOC+' · '+prov.nombre,origen:'compra',ref:ref.id,conciliado:false,usuario:userName()});
    await act('compra','Orden '+nroOC+' a '+prov.nombre+' por '+money(total));
    S.cItems=[];$('#cObs').value='';render();toast('Compra registrada. Queda pendiente de recepción.')})}
function recibirModal(id){const c=S.d.compras.find(x=>x.id===id);if(!c)return;
  modal(`<div class="card-h"><h2>Recepción ${h(c.nroOC)}</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="muted">${h(c.proveedorNombre)}. Indicá cuánto llegó de cada producto. Solo se suma al stock lo recibido.</p>
  <form class="form" data-form="recibir" data-id="${c.id}">${table([{n:'Producto'},{n:'Pedido',r:1},{n:'Ya recibido',r:1},{n:'Llegó ahora',r:1}],c.items.map((i,k)=>{const falta=(+i.cant||0)-(+i.recibido||0);return`<tr><td><span class="code">${h(i.codigo)}</span> ${h(i.nombre)}</td><td class="num">${i.cant}</td><td class="num">${+i.recibido||0}</td><td class="num"><input class="q" type="number" min="0" max="${falta}" step="1" value="${falta}" name="r${k}" aria-label="Cantidad recibida"></td></tr>`}),'')}
  <div class="actions"><button class="btn pri" type="submit">Confirmar recepción</button><button class="btn" type="button" data-a="closeModal">Cancelar</button></div></form>`)}
async function recibir(form){const c=S.d.compras.find(x=>x.id===form.dataset.id);if(!c)return;
  await run(async()=>{const fecha=now();const items=c.items.map((i,k)=>{const falta=(+i.cant||0)-(+i.recibido||0);const r=Math.max(0,Math.min(falta,Math.floor(+form.elements['r'+k].value||0)));return{...i,_r:r,recibido:(+i.recibido||0)+r}});
    if(!items.some(i=>i._r>0)){toast('No se indicó ninguna cantidad recibida.','err');return}
    for(const i of items){if(!i._r)continue;const p=S.d.productos.find(x=>x.id===i.id);if(!p)continue;const ns=(+p.stock||0)+i._r;p.stock=ns;
      await upd('productos',p.id,p.proveedor?{stock:ns,costo:i.costo}:{stock:ns,costo:i.costo,proveedor:c.proveedor});await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'compra',cantidad:i._r,saldo:ns,ref:c.nroOC,usuario:userName()})}
    const completa=items.every(i=>i.recibido>=i.cant);
    await upd('compras',c.id,{items:items.map(({_r,...i})=>i),estado:completa?'recibida':'parcial',recepciones:[...(c.recepciones||[]),{fecha,usuario:userName()}]});
    await act('stock','Recepción '+(completa?'completa':'parcial')+' de '+c.nroOC);closeModal();toast(completa?'Recepción completa. Stock actualizado.':'Recepción parcial registrada.')})}
function verCompra(id){const c=S.d.compras.find(x=>x.id===id);if(!c)return;
  modal(`<div class="card-h"><h2>Orden ${h(c.nroOC)}</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="muted">${h(c.proveedorNombre)} · ${fdate(c.fecha)} · cargó ${h(c.usuario)}${c.obs?' · '+h(c.obs):''}</p>
  ${table([{n:'Producto'},{n:'Pedido',r:1},{n:'Recibido',r:1},{n:'Costo',r:1},{n:'Subtotal',r:1}],c.items.map(i=>`<tr><td><span class="code">${h(i.codigo)}</span> ${h(i.nombre)}</td><td class="num">${i.cant}</td><td class="num">${+i.recibido||0}</td><td class="num">${money(i.costo)}</td><td class="num">${money(i.cant*i.costo)}</td></tr>`),'')}
  <p><b>Total ${money(c.total)}</b></p>${(c.recepciones||[]).length?`<p class="small muted">Recepciones: ${c.recepciones.map(r=>fdt(r.fecha)+' ('+h(r.usuario)+')').join(', ')}</p>`:''}`)}
function provModal(id){const p=S.d.proveedores.find(x=>x.id===id);if(!p)return;
  modal(`<div class="card-h"><h2>Editar proveedor</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><form class="form" data-form="provEdit" data-id="${p.id}">
   <label class="f">Nombre o razón social *<input type="text" name="nombre" value="${h(p.nombre)}" required></label><div class="row"><label class="f">CUIT<input type="text" name="cuit" value="${h(p.cuit||'')}"></label><label class="f">Contacto *<input type="text" name="contacto" value="${h(p.contacto)}" required></label></div>
   <div class="row"><label class="f">Teléfono *<input type="tel" name="telefono" value="${h(p.telefono)}" required></label><label class="f">Email<input type="email" name="email" value="${h(p.email||'')}"></label></div><label class="f">Dirección<input type="text" name="direccion" value="${h(p.direccion||'')}"></label>
   <div class="actions"><button class="btn pri" type="submit">Guardar cambios</button></div></form>`)}

/* ---------- Productos ---------- */
function parseCode(c){const m=/^([A-Z]{3})-(\d{3})-(\d{2})$/.exec(String(c||''));return m?{cat:m[1],fam:+m[2],var:+m[3]}:null}
function genCode(cat,fam,extra){const all=S.d.productos.map(p=>parseCode(p.codigo)).concat((extra||[]).map(parseCode)).filter(x=>x&&x.cat===cat);
  if(fam==='nueva'||fam==null){const f=Math.max(all.reduce((m,x)=>Math.max(m,x.fam),0),...Object.keys(famReg(cat)).map(Number),0)+1;return`${cat}-${pad(f,3)}-01`}
  const v=all.filter(x=>x.fam===+fam).reduce((m,x)=>Math.max(m,x.var),0)+1;return`${cat}-${pad(+fam,3)}-${pad(v,2)}`}
const famReg=cat=>((S.cfg.famExtra||{})[cat])||{};
function familias(cat){const f={};S.d.productos.forEach(p=>{const c=parseCode(p.codigo);if(c&&c.cat===cat&&!f[c.fam])f[c.fam]=p.nombre});const r=famReg(cat);for(const k in r)if(!f[k])f[k]=r[k];return Object.entries(f).sort((a,b)=>a[0]-b[0])}
const famProds=(cat,fam)=>S.d.productos.filter(p=>{const c=parseCode(p.codigo);return c&&c.cat===cat&&c.fam===+fam});
const nextFam=cat=>Math.max(0,...familias(cat).map(f=>+f[0]))+1;
const CODE_RE=/^[A-Z0-9][A-Z0-9._\-\/]{1,24}$/;
function codeProblem(code,cat,exceptId){if(!code)return'Falta el código.';if(!CODE_RE.test(code))return'Usá solo letras, números, guiones, puntos o barras (2 a 25 caracteres).';
  if(S.d.productos.some(p=>p.id!==exceptId&&String(p.codigo).toUpperCase()===code))return'Ya existe un producto con el código '+code+'.';
  const pc=parseCode(code);if(pc&&cat&&pc.cat!==cat)return'El prefijo '+pc.cat+' no coincide con la categoría elegida ('+cat+').';return''}
V.productos=()=>{const t=S.tab.productos,np=S.d.chequeos.filter(c=>c.estado==='pendiente').length;return head('Mercadería','Productos','Catálogo, alta de productos y variantes, e historial de stock.')+tabs('productos',[['catalogo','Catálogo ('+S.d.productos.length+')'],['alta','Alta de productos'],['movimientos','Movimientos de stock'],['chequeos','Chequeos'+(np?' ('+np+' pend.)':'')],['precios','Precios'],['pedidos','Pedidos'+((n=>n?' ('+n+')':'')(S.d.solicitudes.filter(x=>x.estado==='pendiente').length))]])+
  (t==='alta'?vAlta():t==='movimientos'?vMovs():t==='chequeos'?vChequeos():t==='pedidos'?vSolicitudes():t==='precios'?vPrecios():vCatalogo(true))};
function vChequeos(){const L=[...S.d.chequeos].sort(byFechaDesc).slice(0,300);
  const E={pendiente:'<span class="pill p-media">Diferencia</span>',ok:'<span class="pill p-ok">Coincide</span>',ajustado:'<span class="pill p-gold">Ajustado</span>',descartado:'<span class="pill p-baja">Descartado</span>'};
  return`<section class="card"><h2>Chequeos de mercadería</h2><p class="small muted">Recuentos hechos desde Stock. Las diferencias no cambian el stock hasta que gerencia las aplica.</p>
  ${table([{n:'Fecha'},{n:'Producto'},{n:'Sistema',r:1},{n:'Contado',r:1},{n:'Dif.',r:1},{n:'Obs.'},{n:'Usuario'},{n:'Estado'},{n:''}],L.map(c=>`<tr><td>${fdt(c.fecha)}</td><td><span class="code">${h(c.codigo)}</span> ${h(c.nombre)}</td><td class="num">${c.esperado}</td><td class="num">${c.contado}</td><td class="num" style="color:${c.diferencia<0?'var(--danger)':c.diferencia>0?'var(--ok)':'inherit'}">${c.diferencia>0?'+':''}${c.diferencia}</td><td class="small">${h(c.obs||'')}</td><td class="small">${h(c.usuario||'')}</td><td>${E[c.estado]||''}</td><td>${c.estado==='pendiente'?`<div class="actions"><button class="btn sm pri" data-a="chqAplicar" data-id="${c.id}">Aplicar ajuste</button><button class="btn sm" data-a="chqDescartar" data-id="${c.id}">Descartar</button></div>`:''}</td></tr>`),'Todavía no hay chequeos.')}</section>`}
function chqModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;const ult=[...S.d.chequeos].filter(c=>c.producto===id).sort(byFechaDesc)[0];
  modal(`<div class="card-h"><h2>Chequeo de mercadería</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
  <p><span class="code">${h(p.codigo)}</span> ${h(prodName(p))}</p>
  <div class="totals"><div><span>Stock según sistema</span><b class="num">${+p.stock||0}</b></div>${ult?`<div class="small muted"><span>Último chequeo</span><span>${fdt(ult.fecha)} · contado ${ult.contado}</span></div>`:''}</div>
  <form class="form" data-form="chqNuevo" data-id="${p.id}"><label class="f" for="chqCont">Cantidad contada en el local *<input type="number" id="chqCont" name="contado" min="0" step="1" inputmode="numeric" required></label>
  <label class="f" for="chqObs">Observación<input type="text" id="chqObs" name="obs" placeholder="Ej.: 1 unidad dañada en depósito"></label>
  <p class="small muted">Si hay diferencia, se avisa a gerencia. El stock no se modifica desde acá.</p>
  <div class="actions"><button class="btn pri" type="submit">Registrar chequeo</button><button class="btn" type="button" data-a="closeModal">Cancelar</button></div></form>`)}
V.stock=()=>head('Consulta','Stock disponible','Podés pedir cambios de cantidad o bajas: gerencia los confirma con su clave o los aprueba después.')+vCatalogo(false)+misPedidos();
function vCatalogo(ger){const q=(S.fq||'').toLowerCase(),cat=S.fcat||'',fp=S.fprov||'';
  const ps=S.d.productos.filter(p=>(!cat||p.cat===cat)&&(!fp||provDe(p)===fp)&&(!q||(p.codigo+' '+p.nombre+' '+(p.variante||'')+' '+(p.descripcion||'')+' '+provName(provDe(p))).toLowerCase().includes(q))).sort((a,b)=>String(a.codigo).localeCompare(b.codigo));
  const st=p=>{const s=+p.stock||0;return s<=0?'<span class="pill p-alta">Sin stock</span>':s<=(+p.stockMin||0)?'<span class="pill p-media">Bajo mínimo</span>':'<span class="pill p-ok">OK</span>'};
  const avail=STKCOLS.filter(c=>ger||!c.ger),on=k=>!S.hide.includes(k)&&avail.some(c=>c.k===k);
  const pend=new Set(S.d.chequeos.filter(c=>c.estado==='pendiente').map(c=>c.producto));
  const cols=[{n:'Código'},{n:'Nombre'}];if(on('desc'))cols.push({n:'Descripción'});if(on('prov'))cols.push({n:'Proveedor'});if(on('precio'))cols.push({n:'Precio',r:1});if(on('costo'))cols.push({n:'Costo ref.',r:1});if(on('disp'))cols.push({n:'Disp.',r:1});if(on('estado'))cols.push({n:'Estado'});cols.push({n:''});
  const row=p=>{let r=`<tr class="${p.activo===false?'off':''}"><td><span class="code">${h(p.codigo)}</span>${p.barras?`<br><small class="muted mono">${h(p.barras)}</small>`:''}</td><td>${thumb(p)}<b>${h(p.nombre)}</b>${p.marca?` <small class="muted">· ${h(p.marca)}</small>`:''}${p.variante?`<br><small class="muted">${h(p.variante)}</small>`:''}${p.ejemplo?' <span class="pill p-baja">Ejemplo</span>':''}</td>`;
    if(on('desc'))r+=`<td class="small" style="max-width:240px">${h(p.descripcion||'')}</td>`;
    if(on('prov'))r+=`<td class="prov">${h(provName(provDe(p))||'—')}</td>`;
    if(on('precio'))r+=`<td class="num">${sinPrecio(p)?'<span class="pill p-alta">Sin precio</span>':money(p.precio)}</td>`;
    if(on('costo'))r+=`<td class="num">${money(p.costo)}</td>`;
    if(on('disp'))r+=`<td class="num"><b>${+p.stock||0}</b> <small class="muted">/ ${+p.stockMin||0}</small></td>`;
    if(on('estado'))r+=`<td>${p.activo===false?'<span class="pill p-baja">De baja</span>':st(p)}${pend.has(p.id)?' <span class="pill p-media">A revisar</span>':''}</td>`;
    r+=`<td><div class="actions">${ger?`<button class="btn sm" data-a="pEdit" data-id="${p.id}">Editar</button><button class="btn sm" data-a="pAjuste" data-id="${p.id}">Ajustar stock</button><button class="btn sm" data-a="pHist" data-id="${p.id}">Historial</button>`:''}${ger?`<button class="btn sm danger" data-a="stkDel" data-id="${p.id}">Eliminar</button>`:`<button class="btn sm" data-a="stkQty" data-id="${p.id}" title="Modificar cantidad">✎ Cantidad</button><button class="btn sm danger" data-a="stkDel" data-id="${p.id}" title="Eliminar producto" aria-label="Eliminar producto">✕</button>`}<button class="chk" data-a="chqOpen" data-id="${p.id}" title="Chequear mercadería">✓ Chequear</button></div></td></tr>`;return r};
  return`<section class="card"><div class="row"><label class="f" for="fq">Buscar<input type="search" id="fq" data-in="fq" placeholder="Código, nombre o proveedor" value="${h(S.fq||'')}"></label>
   <label class="f" for="fcat">Categoría<select id="fcat" data-in="fcat"><option value="">Todas</option>${allCats().map(c=>`<option value="${c.id}" ${cat===c.id?'selected':''}>${h(catName(c.id))}</option>`).join('')}</select></label>
   <label class="f" for="fprov">Proveedor<select id="fprov" data-in="fprov">${optProv(S.fprov||'','Todos')}</select></label></div>
   <div class="colbar"><span class="small muted">${ps.length} producto(s)</span><button class="btn sm" data-a="colMenu" aria-expanded="${S.colOpen}">Columnas ${S.colOpen?'▴':'▾'}</button></div>
   ${S.colOpen?`<div class="colmenu" role="group" aria-label="Columnas visibles">${avail.map(c=>`<label><input type="checkbox" data-a="colToggle" data-k="${c.k}" ${on(c.k)?'checked':''}> ${c.n}</label>`).join('')}</div>`:''}
   <div id="catTable">${table(cols,ps.map(row),S.d.productos.length?'Sin resultados.':(ger?'Todavía no hay productos. Usá la pestaña «Alta de productos».':'Todavía no hay productos cargados.'))}</div>
   ${ger?`<p class="small muted">Valor del inventario a costo: <b>${money(S.d.productos.filter(p=>p.activo!==false).reduce((a,p)=>a+(+p.costo||0)*Math.max(0,+p.stock||0),0))}</b> · a precio de venta: <b>${money(S.d.productos.filter(p=>p.activo!==false).reduce((a,p)=>a+(+p.precio||0)*Math.max(0,+p.stock||0),0))}</b></p>`:''}</section>`}
function vAlta(){const cat=S.altaCat||'ILU',fams=familias(cat);if(S.famSel!=='nueva'&&!fams.some(f=>f[0]==S.famSel))S.famSel='nueva';
  const famName=S.famSel==='nueva'?'':fams.find(f=>f[0]==S.famSel)[1];
  return`<div class="grid2" style="align-items:start"><section class="card"><h2>Nuevo producto o variante</h2><form class="form" data-form="pAlta">
   <div class="row"><label class="f" for="aCat">Categoría<select id="aCat" data-in="aCat" data-keep="no">${allCats().map(c=>`<option value="${c.id}" ${cat===c.id?'selected':''}>${c.id} · ${h(catName(c.id))}</option>`).join('')}</select></label>
   <label class="f" for="aFam">Familia<select id="aFam" data-in="aFam" data-keep="no"><option value="nueva">Producto nuevo (familia nueva)</option>${fams.map(([n,nm])=>`<option value="${n}" ${S.famSel==n?'selected':''}>${pad(n,3)} · ${h(nm)} (nueva variante)</option>`).join('')}</select></label></div>
   <div class="actions"><button class="btn sm" type="button" data-a="catNew">+ Categoría</button><button class="btn sm" type="button" data-a="famNew" data-cat="${cat}">+ Familia</button><button class="btn sm" type="button" data-a="catRen" data-id="${cat}">✎ Renombrar categoría</button><button class="btn sm" type="button" data-a="famRen" data-cat="${cat}" data-fam="${S.famSel}" ${S.famSel==='nueva'?'disabled title="Elegí una familia existente"':''}>✎ Renombrar familia</button></div>
   <div class="row"><label class="f" for="aNom">Nombre *<input type="text" id="aNom" data-keep="no" value="${h(famName)}" required placeholder="Ej.: Maceta soplada negra"></label><label class="f" for="aVar">Variante<input type="text" id="aVar" data-keep="no" placeholder="Ej.: 10 L, 1 L, 600 W"></label></div>
   <div class="row" style="align-items:end"><label class="f" for="aProv">Proveedor<select id="aProv" data-in="aProv" data-keep="no">${optProv(S.altaProv||'')}</select></label><div><button class="btn sm" type="button" data-a="provNew">+ Nuevo proveedor</button></div></div>
   <div class="row"><label class="f" for="aMarca">Marca<input type="text" id="aMarca" data-keep="no" list="marcasList" placeholder="Ej.: Top Crop" autocomplete="off"></label><label class="f" for="aImg">Imagen (opcional)<input type="file" id="aImg" data-ch="aImg" accept="image/*"></label></div>${marcasDL()}
   <label class="f" for="aDesc">Descripción<textarea id="aDesc" data-keep="no" placeholder="Marca, medidas, uso"></textarea></label>
   <div class="row"><label class="f" for="aPrecio">Precio de venta *<input type="number" id="aPrecio" data-keep="no" min="0" step="0.01" required></label><label class="f" for="aCosto">Costo de referencia *<input type="number" id="aCosto" data-keep="no" min="0" step="0.01" required></label></div>
   <div class="row"><label class="f" for="aStock">Stock inicial<input type="number" id="aStock" data-keep="no" min="0" step="1" value="0"></label><label class="f" for="aMin">Stock mínimo *<input type="number" id="aMin" data-keep="no" min="0" step="1" value="1" required></label></div>
   <div class="totals"><label class="f" for="aCodeIn" style="margin:0">Código asignado <span class="muted" style="font-weight:400">(automático, podés editarlo)</span>
     <div style="display:flex;gap:8px"><input type="text" id="aCodeIn" data-in="aCodeIn" data-keep="no" value="${h(S.codeManual&&S.codeVal?S.codeVal:genCode(cat,S.famSel))}" maxlength="25" autocomplete="off" style="font-family:var(--mono);text-transform:uppercase"><button class="btn sm" type="button" data-a="codeAuto" title="Volver al código automático">↺ Automático</button></div></label>
     <div class="small" id="aCodeHint" style="color:var(--muted)"></div><div class="small muted"><span>Margen sobre costo</span><span id="aMarg">—</span></div></div>
   <div class="actions"><button class="btn pri" type="submit" name="fin">Guardar producto</button><button class="btn" type="submit" name="otra">Guardar y cargar otra variante</button></div></form></section>
  <section class="card">${vMaestros(cat)}</section></div>`}
function vMaestros(cat){const t=S.tab.md||'cats',mc=S.mdCat||cat;
  const tb=tabs('md',[['cats','Categorías ('+allCats().length+')'],['fams','Familias'],['provs','Proveedores ('+S.d.proveedores.length+')'],['cods','Códigos']]);
  let body='';
  if(t==='cats')body=`<div class="colbar"><span class="small muted">El prefijo de 3 letras forma el código de los productos.</span><button class="btn sm gold" data-a="catNew">+ Nueva categoría</button></div>
   ${table([{n:'Prefijo'},{n:'Categoría'},{n:'Fam.',r:1},{n:'Prod.',r:1},{n:''}],allCats().map(c=>{const np=S.d.productos.filter(p=>p.cat===c.id).length,ext=!CATS.some(x=>x.id===c.id);return`<tr><td><span class="code">${c.id}</span></td><td>${h(catName(c.id))}${catName(c.id)!==catDefault(c.id)?`<br><small class="muted">Original: ${h(catDefault(c.id))}</small>`:''}${ext?' <span class="pill p-gold">nueva</span>':''}</td><td class="num">${familias(c.id).length}</td><td class="num">${np}</td><td><div class="actions"><button class="btn sm" data-a="catRen" data-id="${c.id}" title="Renombrar" aria-label="Renombrar ${h(catName(c.id))}">✎</button>${ext&&!np?`<button class="btn sm danger" data-a="catDel" data-id="${c.id}">Eliminar</button>`:''}</div></td></tr>`}),'')}`;
  if(t==='fams'){const fams=familias(mc);body=`<div class="colbar"><label class="f" for="mdCat" style="margin:0">Categoría<select id="mdCat" data-in="mdCat" data-keep="no" style="width:auto">${allCats().map(c=>`<option value="${c.id}" ${mc===c.id?'selected':''}>${c.id} · ${h(catName(c.id))}</option>`).join('')}</select></label><button class="btn sm gold" data-a="famNew" data-cat="${mc}">+ Nueva familia</button></div>
   ${table([{n:'Familia'},{n:'Nombre'},{n:'Variantes'},{n:''}],fams.map(([n,nm])=>{const vs=famProds(mc,n);return`<tr><td><span class="code">${mc}-${pad(n,3)}</span></td><td><b>${h(nm)}</b></td><td class="small">${vs.length?vs.map(p=>h(p.variante||p.codigo)).join(' · '):'<span class="muted">Sin productos todavía</span>'}</td><td><div class="actions"><button class="btn sm" data-a="famUse" data-cat="${mc}" data-fam="${n}">+ Variante</button><button class="btn sm" data-a="famRen" data-cat="${mc}" data-fam="${n}" title="Renombrar" aria-label="Renombrar familia">✎</button>${!vs.length?`<button class="btn sm danger" data-a="famDel" data-cat="${mc}" data-fam="${n}">Eliminar</button>`:''}</div></td></tr>`}),'Esta categoría todavía no tiene familias.')}`}
  if(t==='provs')body=`<div class="colbar"><span class="small muted">Contacto obligatorio para registrar compras.</span><button class="btn sm gold" data-a="provNew">+ Nuevo proveedor</button></div>
   ${table([{n:'Proveedor'},{n:'Contacto'},{n:'Teléfono'},{n:'Productos',r:1},{n:''}],[...S.d.proveedores].sort((a,b)=>a.nombre.localeCompare(b.nombre)).map(p=>`<tr><td><b>${h(p.nombre)}</b>${p.cuit?`<br><small class="muted mono">${h(p.cuit)}</small>`:''}</td><td class="small">${h(p.contacto||'')}${p.email?`<br>${h(p.email)}`:''}</td><td class="small">${h(p.telefono||'')}</td><td class="num">${S.d.productos.filter(x=>provDe(x)===p.id).length}</td><td><button class="btn sm" data-a="provEdit" data-id="${p.id}" title="Editar" aria-label="Editar proveedor">✎</button></td></tr>`),'Todavía no hay proveedores.')}`;
  if(t==='cods')body=`<p>Formato automático <span class="code">CAT-FFF-VV</span></p>
   <div class="small" style="display:grid;gap:6px"><div><b>CAT</b> · prefijo de 3 letras de la categoría.</div><div><b>FFF</b> · número de familia dentro de la categoría. Agrupa las variantes del mismo producto: 001, 002…</div><div><b>VV</b> · número de variante dentro de la familia. La primera es 01.</div></div>
   <p class="small">Ejemplo: <span class="code">MAC-001-01</span> Maceta soplada 5 L y <span class="code">MAC-001-02</span> la misma maceta en 10 L.</p>
   <p class="small muted">Podés escribir otro código al cargar o editar un producto (por ejemplo, el del proveedor o el de barras). Debe ser único. Si no sigue el formato <span class="code">CAT-FFF-VV</span>, el producto no se agrupa en una familia.</p>`;
  return`<h2>Datos del catálogo</h2>${tb}${body}`}
function vMovs(){const T=S.fmt||'',q=(S.fmq||'').toLowerCase();const ms=S.d.movimientos.filter(m=>inPer(m.fecha)&&(!T||m.tipo===T)&&(!q||(m.codigo+' '+m.nombre).toLowerCase().includes(q))).sort(byFechaDesc);
  const tipos=['alta','venta','compra','ajuste','anulación','importación'];
  return`<section class="card"><div class="card-h"><h2>Movimientos de stock</h2>${perCtrl()}</div>
   <div class="row"><label class="f" for="fmq">Producto<input type="search" id="fmq" data-in="fmq" value="${h(S.fmq||'')}" placeholder="Código o nombre"></label><label class="f" for="fmt">Tipo<select id="fmt" data-in="fmt"><option value="">Todos</option>${tipos.map(t=>`<option ${T===t?'selected':''}>${t}</option>`).join('')}</select></label></div>
   ${movTable(ms)}</section>`}
const movTable=ms=>table([{n:'Fecha'},{n:'Código'},{n:'Producto'},{n:'Tipo'},{n:'Cantidad',r:1},{n:'Saldo',r:1},{n:'Referencia'},{n:'Usuario'}],ms.slice(0,400).map(m=>`<tr><td>${fdt(m.fecha)}</td><td><span class="code">${h(m.codigo)}</span></td><td>${h(m.nombre)}</td><td>${h(m.tipo)}</td><td class="num" style="color:${m.cantidad<0?'var(--danger)':'var(--ok)'}">${m.cantidad>0?'+':''}${m.cantidad}</td><td class="num">${m.saldo}</td><td class="small">${h(m.ref||m.motivo||'')}</td><td class="small">${h(m.usuario)}</td></tr>`),'Sin movimientos para este filtro.');
P.productos=()=>{if(S.tab.productos==='alta')updAlta()};
function updAlta(){const c=$('#aCodeIn');if(c&&!S.codeManual)c.value=genCode($('#aCat').value,S.famSel);codeHint();const pr=toNum(($('#aPrecio')||{}).value),co=toNum(($('#aCosto')||{}).value),m=$('#aMarg');if(m)m.textContent=co>0&&pr>0?((pr/co-1)*100).toFixed(1)+'%':'—'}
function codeHint(){const el=$('#aCodeHint'),c=$('#aCodeIn');if(!el||!c)return;const v=c.value.trim().toUpperCase(),pr=codeProblem(v,$('#aCat').value);
  el.style.color=pr?'var(--danger)':'var(--muted)';el.textContent=pr||(parseCode(v)?(S.codeManual?'Código manual con formato de familia.':''):'Código propio: no se agrupa en una familia.')}
async function altaProducto(form,otra){const cat=$('#aCat').value,nombre=$('#aNom').value.trim();if(!nombre){toast('Falta el nombre.','err');return}
  const codigo=($('#aCodeIn').value||'').trim().toUpperCase(),prob=codeProblem(codigo,cat);if(prob){toast(prob,'err');$('#aCodeIn').focus();return}
  await run(async()=>{const stock=Math.max(0,Math.floor(toNum($('#aStock').value))),fecha=now();
    const p={codigo,cat,nombre,variante:$('#aVar').value.trim(),descripcion:$('#aDesc').value.trim(),proveedor:$('#aProv').value,marca:String(($('#aMarca')||{}).value||'').trim(),precio:toNum($('#aPrecio').value),costo:toNum($('#aCosto').value),stock,stockMin:Math.max(0,Math.floor(toNum($('#aMin').value))),activo:true,creado:fecha};
    const ref=await add('productos',p);if(!S.d.productos.some(x=>x.id===ref.id))S.d.productos.push({id:ref.id,...p});
    await add('movimientos',{fecha,producto:ref.id,codigo,nombre:prodName(p),tipo:'alta',cantidad:stock,saldo:stock,ref:'Alta de producto',usuario:userName()});
    if(S.altaImg){await setImg(ref.id,S.altaImg);S.altaImg=null}await act('stock','Alta de '+codigo+' '+prodName(p));toast('Producto '+codigo+' guardado.');
    S.codeManual=false;S.codeVal='';if(otra&&parseCode(codigo)){S.famSel=String(parseCode(codigo).fam)}else S.famSel='nueva';
    if(famReg(cat)[parseCode(codigo)&&parseCode(codigo).fam]){const fe={...(S.cfg.famExtra||{})};fe[cat]={...fe[cat]};delete fe[cat][parseCode(codigo).fam];saveCfg({famExtra:fe}).catch(()=>{})}
    render();if(otra){const v=$('#aVar');if(v)v.focus()}})}
function editModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;
  modal(`<div class="card-h"><h2>Editar <span class="code">${h(p.codigo)}</span></h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><form class="form" data-form="pEdit" data-id="${p.id}">
   <div class="row"><label class="f">Nombre *<input type="text" name="nombre" value="${h(p.nombre)}" required></label><label class="f">Variante<input type="text" name="variante" value="${h(p.variante||'')}"></label></div>
   <div class="imgedit">${thumb(p,'pimg')}<div class="actions"><label class="btn sm" for="pImgIn">📷 ${imgOf(p.id)?'Cambiar':'Agregar'} imagen</label><input type="file" id="pImgIn" accept="image/*" data-ch="pImg" data-id="${p.id}" hidden>${imgOf(p.id)?`<button type="button" class="btn sm" data-a="pImgDel" data-id="${p.id}">Quitar</button>`:''}</div></div>
   <label class="f">Marca<input type="text" name="marca" value="${h(p.marca||'')}" list="marcasList" autocomplete="off"></label>${marcasDL()}
   <label class="f">Código de barras<input type="text" name="barras" value="${h(p.barras||'')}" inputmode="numeric" autocomplete="off"></label>
   <label class="f">Código<input type="text" name="codigo" value="${h(p.codigo)}" maxlength="25" required style="font-family:var(--mono);text-transform:uppercase"></label>
   <label class="f">Descripción<textarea name="descripcion">${h(p.descripcion||'')}</textarea></label>
   <label class="f">Proveedor<select name="proveedor">${optProv(provDe(p))}</select></label>
   <div class="row"><label class="f">Precio de venta<input type="number" name="precio" min="0" step="0.01" value="${+p.precio||0}"></label><label class="f">Costo de referencia<input type="number" name="costo" min="0" step="0.01" value="${+p.costo||0}"></label><label class="f">Stock mínimo<input type="number" name="stockMin" min="0" step="1" value="${+p.stockMin||0}"></label></div>
   <label class="f">Estado<select name="activo"><option value="1" ${p.activo!==false?'selected':''}>Activo (se puede vender)</option><option value="0" ${p.activo===false?'selected':''}>De baja (no aparece en ventas)</option></select></label>
   <p class="small muted">El stock se modifica con ventas, recepciones o «Ajustar stock», así queda el historial.</p>
   <div class="actions"><button class="btn pri" type="submit">Guardar cambios</button></div></form>`)}
function ajusteModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;
  modal(`<div class="card-h"><h2>Ajustar stock</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p><span class="code">${h(p.codigo)}</span> ${h(prodName(p))} · stock actual <b>${+p.stock||0}</b></p>
  <form class="form" data-form="pAjuste" data-id="${p.id}"><div class="row"><label class="f">Stock real contado<input type="number" name="nuevo" min="0" step="1" value="${+p.stock||0}" required></label>
  <label class="f">Motivo<select name="motivo"><option>Recuento de inventario</option><option>Rotura o vencimiento</option><option>Pérdida o robo</option><option>Uso interno</option><option>Corrección de carga</option></select></label></div>
  <div class="actions"><button class="btn pri" type="submit">Registrar ajuste</button></div></form>`)}
function histModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;const ms=S.d.movimientos.filter(m=>m.producto===id).sort(byFechaDesc);
  modal(`<div class="card-h"><h2>Historial <span class="code">${h(p.codigo)}</span></h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="muted">${h(prodName(p))} · stock actual ${+p.stock||0}</p>${movTable(ms)}`)}

/* ---------- Bancos ---------- */
V.bancos=()=>{const[s,e]=range(),t=S.tab.bancos;
  return head('Fondos','Bancos','Saldos por cuenta y conciliación con el extracto.',perCtrl())+
  `<div class="acc">${cuentasOrd().map(c=>{const F=S.d.fondos.filter(f=>f.cuenta===c.id&&inPer(f.fecha)),i=F.filter(f=>f.tipo==='ingreso').reduce((a,f)=>a+(+f.monto||0),0),g=F.filter(f=>f.tipo==='egreso').reduce((a,f)=>a+(+f.monto||0),0),sal=saldoCuenta(c);
    return`<div class="kpi ${sal<0?'neg':''}"><span>${h(c.nombre)}</span><b>${money(sal)}</b><small>+${money(i)} · −${money(g)} en el período</small></div>`}).join('')||'<p class="empty">No hay cuentas. Creálas en la pestaña Cuentas.</p>'}</div>`+
  tabs('bancos',[['movimientos','Movimientos'],['conciliacion','Conciliación'],['cuentas','Cuentas']])+(t==='conciliacion'?vConc():t==='cuentas'?vCuentas():vFondos())};
function vFondos(){const cf=S.fcta||'';const F=S.d.fondos.filter(f=>inPer(f.fecha)&&(!cf||f.cuenta===cf)).sort(byFechaDesc);const cn=id=>(S.d.cuentas.find(c=>c.id===id)||{nombre:'—'}).nombre;
  return`<div class="grid-sale"><section class="card"><div class="card-h"><h2>Movimientos de fondos</h2><select id="fcta" data-in="fcta" style="width:auto" aria-label="Cuenta"><option value="">Todas las cuentas</option>${optCuentas(cf)}</select></div>
   ${table([{n:'Fecha'},{n:'Cuenta'},{n:'Concepto'},{n:'Ingreso',r:1},{n:'Egreso',r:1},{n:'Conc.'}],F.slice(0,400).map(f=>`<tr><td>${fdt(f.fecha)}</td><td>${h(cn(f.cuenta))}</td><td>${h(f.concepto)}<br><small class="muted">${h(f.usuario||'')}</small></td><td class="num" style="color:var(--ok)">${f.tipo==='ingreso'?money(f.monto):''}</td><td class="num" style="color:var(--danger)">${f.tipo==='egreso'?money(f.monto):''}</td><td>${f.conciliado?'<span class="pill p-ok">Sí</span>':'<span class="pill p-gold">No</span>'}</td></tr>`),'Sin movimientos en el período.')}</section>
   <section class="card"><h2>Movimiento manual</h2><p class="small muted">Para aportes, retiros, intereses o diferencias de caja.</p><form class="form" data-form="fManual">
    <label class="f">Cuenta<select name="cuenta" required>${optCuentas()}</select></label><div class="row"><label class="f">Tipo<select name="tipo"><option value="ingreso">Ingreso</option><option value="egreso">Egreso</option></select></label><label class="f">Monto<input type="number" name="monto" min="0.01" step="0.01" required></label></div>
    <label class="f">Concepto<input type="text" name="concepto" required placeholder="Ej.: Aporte de socio"></label><label class="f">Fecha<input type="date" name="fecha" value="${inD(new Date())}"></label>
    <button class="btn pri" type="submit">Registrar</button></form></section></div>`}
function vConc(){const cs=cuentasOrd();if(!cs.length)return'<p class="empty">No hay cuentas.</p>';const cid=S.ccta&&cs.some(c=>c.id===S.ccta)?S.ccta:cs[0].id,c=cs.find(x=>x.id===cid);const[,e]=range();
  const F=S.d.fondos.filter(f=>f.cuenta===cid&&inPer(f.fecha)).sort((a,b)=>a.fecha.localeCompare(b.fecha));
  const salSis=saldoCuenta(c,e),salConc=(+c.saldoInicial||0)+S.d.fondos.filter(f=>f.cuenta===cid&&f.conciliado&&new Date(f.fecha)<e).reduce((a,f)=>a+(f.tipo==='ingreso'?1:-1)*(+f.monto||0),0);
  const ext=S.cext!=null&&S.cext!==''?toNum(S.cext):null;
  return`<div class="grid-sale"><section class="card"><div class="card-h"><h2>Conciliación bancaria</h2><select id="ccta" data-in="ccta" style="width:auto" aria-label="Cuenta a conciliar">${cs.map(x=>`<option value="${x.id}" ${x.id===cid?'selected':''}>${h(x.nombre)}</option>`).join('')}</select></div>
   <p class="small muted">Marcá los movimientos que figuran en el extracto de ${h(c.nombre)}.</p>
   ${table([{n:''},{n:'Fecha'},{n:'Concepto'},{n:'Importe',r:1}],F.map(f=>`<tr><td><input type="checkbox" data-a="concToggle" data-id="${f.id}" ${f.conciliado?'checked':''} aria-label="Conciliado"></td><td>${fdt(f.fecha)}</td><td>${h(f.concepto)}</td><td class="num" style="color:${f.tipo==='ingreso'?'var(--ok)':'var(--danger)'}">${f.tipo==='ingreso'?'':'−'}${money(f.monto)}</td></tr>`),'Sin movimientos en el período.')}
   ${F.some(f=>!f.conciliado)?`<div><button class="btn sm" data-a="concAll" data-id="${cid}">Marcar todos los del período</button></div>`:''}</section>
   <section class="card"><h2>Resultado al ${fdate(addDays(e,-1))}</h2>
    <div class="totals"><div><span>Saldo según sistema</span><span class="num">${money(salSis)}</span></div><div><span>Saldo conciliado</span><span class="num">${money(salConc)}</span></div><div><span>Pendiente de conciliar</span><span class="num">${money(salSis-salConc)}</span></div></div>
    <label class="f" for="cext">Saldo según extracto<input type="number" id="cext" data-in="cext" step="0.01" value="${h(S.cext??'')}" placeholder="Saldo final del extracto"></label>
    <div id="concDif">${ext==null?'<p class="small muted">Ingresá el saldo del extracto para ver la diferencia.</p>':concDif(ext,salConc)}</div></section></div>`}
const concDif=(ext,sc)=>{const d=Math.round((ext-sc)*100)/100;return`<div class="totals"><div class="grand"><span>Diferencia</span><span class="num" style="color:${d===0?'var(--ok)':'var(--danger)'}">${money(d)}</span></div><div class="small">${d===0?'Conciliado sin diferencias.':'Revisá movimientos no marcados, comisiones o débitos no registrados.'}</div></div>`};
function vCuentas(){return`<div class="grid-sale"><section class="card"><h2>Cuentas</h2>${table([{n:'Cuenta'},{n:'Tipo'},{n:'Medio asociado'},{n:'Saldo inicial',r:1},{n:'Saldo actual',r:1}],cuentasOrd().map(c=>`<tr><td><b>${h(c.nombre)}</b></td><td>${h(c.tipo||'')}</td><td>${h((MEDIOS.find(m=>m.id===c.medio)||{n:'—'}).n)}</td><td class="num"><input class="money" type="number" step="0.01" value="${+c.saldoInicial||0}" data-ch="ctaSaldo" data-id="${c.id}" aria-label="Saldo inicial"></td><td class="num">${money(saldoCuenta(c))}</td></tr>`),'Sin cuentas.')}
  <p class="small muted">Cada medio de pago acredita en su cuenta asociada. El saldo inicial se guarda al salir del campo.</p></section>
  <section class="card"><h2>Nueva cuenta</h2><form class="form" data-form="ctaNueva"><label class="f">Nombre<input type="text" name="nombre" required placeholder="Ej.: Banco Galicia CC"></label>
  <div class="row"><label class="f">Tipo<select name="tipo"><option>Efectivo</option><option>Banco</option><option>Billetera virtual</option></select></label><label class="f">Medio asociado<select name="medio"><option value="">Ninguno</option>${MEDIOS.map(m=>`<option value="${m.id}">${m.n}</option>`).join('')}</select></label></div>
  <label class="f">Saldo inicial<input type="number" name="saldo" step="0.01" value="0"></label><button class="btn pri" type="submit">Crear cuenta</button></form></section></div>`}

/* ---------- Gastos ---------- */
V.gastos=()=>{const G=S.d.gastos.filter(g=>inPer(g.fecha)).sort(byFechaDesc),R=resumen(),tipo=S.gTipo||'fijo';const cn=id=>(S.d.cuentas.find(c=>c.id===id)||{nombre:'—'}).nombre;
  return head('Egresos','Gastos','Fijos (estructura) y comerciales (operación). Las compras de mercadería se suman como gasto comercial en Reportes.',perCtrl())+
  `<div class="kpis"><div class="kpi"><span>Gastos fijos</span><b>${money(R.gFijo)}</b></div><div class="kpi"><span>Gastos comerciales</span><b>${money(R.gCom)}</b></div><div class="kpi"><span>Compras de mercadería</span><b>${money(R.compras)}</b></div><div class="kpi gold"><span>Total egresos</span><b>${money(R.gFijo+R.gCom+R.compras)}</b></div></div>
  <div class="grid-sale"><section class="card"><h2>Gastos del período</h2>${table([{n:'Fecha'},{n:'Tipo'},{n:'Categoría'},{n:'Detalle'},{n:'Cuenta'},{n:'Monto',r:1},{n:''}],G.map(g=>`<tr><td>${fdate(g.fecha)}</td><td>${g.tipo==='fijo'?'<span class="pill p-baja">Fijo</span>':'<span class="pill p-gold">Comercial</span>'}${g.ejemplo?' <span class="pill p-baja">Ejemplo</span>':''}</td><td>${h(g.categoria)}</td><td class="small">${h(g.descripcion||'')}</td><td class="small">${h(cn(g.cuenta))}</td><td class="num">${money(g.monto)}</td><td><button class="btn sm danger" data-a="gDel" data-id="${g.id}" aria-label="Eliminar gasto">✕</button></td></tr>`),'Sin gastos en el período.')}</section>
  <section class="card"><h2>Registrar gasto</h2><form class="form" data-form="gNuevo">
   <label class="f" for="gTipo">Tipo<select id="gTipo" data-in="gTipo"><option value="fijo" ${tipo==='fijo'?'selected':''}>Fijo</option><option value="comercial" ${tipo==='comercial'?'selected':''}>Comercial</option></select></label>
   <label class="f" for="gCat">Categoría<select id="gCat" data-keep="no">${GCATS[tipo].map(c=>`<option>${c}</option>`).join('')}</select></label>
   <label class="f" for="gDesc">Detalle<input type="text" id="gDesc" placeholder="Ej.: Alquiler noviembre"></label>
   <div class="row"><label class="f" for="gMonto">Monto *<input type="number" id="gMonto" min="0.01" step="0.01" required></label><label class="f" for="gFecha">Fecha<input type="date" id="gFecha" value="${inD(new Date())}"></label></div>
   <label class="f" for="gCuenta">Pagado desde<select id="gCuenta">${optCuentas(cuentaDeMedio('transferencia'))}</select></label>
   <button class="btn pri" type="submit">Registrar gasto</button></form></section></div>`};

/* ---------- Reportes ---------- */
function resumenRep(){const R=resumen(),ej=x=>!S.verEj&&x.ejemplo;
  const V=R.V.filter(x=>!ej(x)),C=R.C.filter(x=>!ej(x)),G=R.G.filter(x=>!ej(x));
  const sum=(a,f)=>a.reduce((t,x)=>t+(+f(x)||0),0);
  const ingresos=sum(V,v=>v.total),recargos=sum(V,v=>v.recargo);
  const cmv=sum(V,v=>sum(v.items||[],i=>(+i.costo||0)*(+i.cant||0)));
  const sinCosto=V.reduce((t,v)=>t+(v.items||[]).filter(i=>!(+i.costo>0)).length,0);
  const compras=sum(C,c=>c.total),gCom=sum(G.filter(g=>g.tipo==='comercial'),g=>g.monto),gFijo=sum(G.filter(g=>g.tipo==='fijo'),g=>g.monto);
  const bruto=ingresos-cmv,neto=bruto-gCom-gFijo,caja=ingresos-compras-gCom-gFijo;
  const excl=(R.V.length-V.length)+(R.C.length-C.length)+(R.G.length-G.length);
  return{V,C,G,ingresos,recargos,cmv,sinCosto,compras,gCom,gFijo,bruto,neto,caja,excl}}
const pct=(a,b)=>b?(a/b*100).toFixed(1).replace('.',',')+'%':'—';
V.reportes=()=>{const R=resumenRep(),base=S.repBase||'res',ex=COLS.some(c=>S.d[c].some(x=>x.ejemplo));
  const top={};R.V.forEach(v=>(v.items||[]).forEach(i=>{const k=i.codigo+' '+i.nombre;top[k]=top[k]||{m:0,c:0,co:0};top[k].m+=i.precio*i.cant;top[k].c+=i.cant;top[k].co+=(+i.costo||0)*i.cant}));
  const tops=Object.entries(top).sort((a,b)=>b[1].m-a[1].m).slice(0,10);
  const seg=`<div class="seg" role="group" aria-label="Base del reporte"><button data-a="repBase" data-v="res" aria-pressed="${base==='res'}">Resultado</button><button data-a="repBase" data-v="caja" aria-pressed="${base==='caja'}">Caja</button></div>`;
  const kpis=base==='res'?`<div class="kpi"><span>Ventas</span><b>${money(R.ingresos)}</b><small class="muted">${R.V.length} venta(s)</small></div>
   <div class="kpi"><span>Costo de lo vendido</span><b>${money(R.cmv)}</b><small class="muted">margen bruto ${money(R.bruto)} · ${pct(R.bruto,R.ingresos)}</small></div>
   <div class="kpi"><span>Gastos</span><b>${money(R.gCom+R.gFijo)}</b><small class="muted">comerciales ${money(R.gCom)} · fijos ${money(R.gFijo)}</small></div>
   <div class="kpi gold ${R.neto<0?'neg':'pos'}"><span>Beneficio neto</span><b>${money(R.neto)}</b><small class="muted">${pct(R.neto,R.ingresos)} de las ventas</small></div>`
  :`<div class="kpi"><span>Cobros por ventas</span><b>${money(R.ingresos)}</b><small class="muted">${R.V.length} venta(s)</small></div>
   <div class="kpi"><span>Pagos de mercadería</span><b>${money(R.compras)}</b><small class="muted">${R.C.length} orden(es) de compra</small></div>
   <div class="kpi"><span>Gastos pagados</span><b>${money(R.gCom+R.gFijo)}</b><small class="muted">comerciales ${money(R.gCom)} · fijos ${money(R.gFijo)}</small></div>
   <div class="kpi gold ${R.caja<0?'neg':'pos'}"><span>Saldo de caja</span><b>${money(R.caja)}</b><small class="muted">entradas − salidas del período</small></div>`;
  const line=(l,v,cls,p)=>`<tr class="${cls||''}"><td>${l}</td><td class="num">${money(v)}</td><td class="num small muted">${p==null?'':p}</td></tr>`;
  const er=table([{n:'Estado de resultados'},{n:'Monto',r:1},{n:'% ventas',r:1}],[
    line('Ventas',R.ingresos,'',R.ingresos?'100%':''),line('− Costo de la mercadería vendida',-R.cmv,'',pct(R.cmv,R.ingresos)),
    line('<b>= Margen bruto</b>',R.bruto,'tot',pct(R.bruto,R.ingresos)),line('− Gastos comerciales',-R.gCom,'',pct(R.gCom,R.ingresos)),line('− Gastos fijos',-R.gFijo,'',pct(R.gFijo,R.ingresos)),
    line('<b>= Beneficio neto</b>',R.neto,'tot '+(R.neto<0?'neg':'pos'),pct(R.neto,R.ingresos))],'');
  const fc=table([{n:'Flujo de caja'},{n:'Monto',r:1}],[
    `<tr><td>Cobros por ventas</td><td class="num">${money(R.ingresos)}</td></tr>`,`<tr><td>− Pagos de mercadería</td><td class="num">${money(-R.compras)}</td></tr>`,
    `<tr><td>− Gastos pagados</td><td class="num">${money(-(R.gCom+R.gFijo))}</td></tr>`,`<tr class="tot ${R.caja<0?'neg':'pos'}"><td><b>= Saldo del período</b></td><td class="num">${money(R.caja)}</td></tr>`],'');
  return head('Resultados','Reportes',base==='res'?'Beneficio real: ventas menos el costo de la mercadería vendida y los gastos del período.':'Caja: lo cobrado menos lo pagado a proveedores y en gastos durante el período.',`<div class="per">${seg}</div>`)+
  `<div class="card-h">${perCtrl()}${ex?`<label class="small" style="display:inline-flex;gap:6px;align-items:center"><input type="checkbox" data-a="verEj" ${S.verEj?'checked':''}> Incluir datos de ejemplo</label>`:''}</div>
  ${R.excl?`<div class="banner">Se excluyen ${R.excl} registro(s) de ejemplo de este período.</div>`:''}
  ${R.sinCosto?`<div class="banner">${R.sinCosto} producto(s) vendido(s) sin costo cargado: el costo de lo vendido puede estar subestimado.</div>`:''}
  <div class="kpis">${kpis}</div>
  <section class="card"><div class="card-h"><h2>${base==='res'?'Ventas y costos':'Entradas y salidas'}</h2><span class="small muted">${R.V.length?'Por '+(buckets().length>31||S.per.tipo==='anio'?'mes':'día'):''}</span></div>${R.V.length||R.C.length||R.G.length?'<div class="chart-box tall"><canvas id="chEvo" aria-label="Barras por período"></canvas></div>':emptyChart('Sin movimientos en el período.')}</section>
  <div class="grid2"><section class="card"><h2>${base==='res'?'Estado de resultados':'Flujo de caja'}</h2>${base==='res'?er:fc}<details class="detail"><summary class="small">${base==='res'?'Ver flujo de caja':'Ver estado de resultados'}</summary>${base==='res'?fc:er}</details></section>
   <section class="card"><h2>${base==='res'?'Beneficio acumulado':'Saldo de caja acumulado'}</h2>${R.V.length||R.C.length||R.G.length?'<div class="chart-box"><canvas id="chAcu" aria-label="Línea acumulada"></canvas></div>':emptyChart('Sin movimientos en el período.')}</section></div>
  <div class="grid2"><section class="card"><h2>${base==='res'?'¿En qué se va cada peso vendido?':'Composición de los pagos'}</h2>${(base==='res'?R.cmv+R.gCom+R.gFijo:R.compras+R.gCom+R.gFijo)?`<div class="chart-box"><canvas id="chGas"></canvas></div>`:emptyChart(base==='res'?'Sin costos ni gastos en el período.':'Sin pagos en el período.')}
    ${grpTable(gastosGrp(R,base))}</section>
   <section class="card"><h2>Productos más vendidos</h2>${table([{n:'Producto'},{n:'Unid.',r:1},{n:'Ventas',r:1},{n:'Margen',r:1}],tops.map(([k,v])=>`<tr><td class="small">${h(k)}</td><td class="num">${v.c}</td><td class="num">${money(v.m)}</td><td class="num">${v.m?((v.m-v.co)/v.m*100).toFixed(0)+'%':'—'}</td></tr>`),'Sin ventas en el período.')}
    <h3>Ventas por medio de pago</h3>${table([{n:'Medio'},{n:'Ventas',r:1},{n:'Monto',r:1},{n:'Recargos',r:1}],MEDIOS.map(m=>{const vs=R.V.filter(v=>v.medio===m.id);return`<tr><td>${m.n}</td><td class="num">${vs.length}</td><td class="num">${money(vs.reduce((a,v)=>a+(+v.total||0),0))}</td><td class="num">${money(vs.reduce((a,v)=>a+(+v.recargo||0),0))}</td></tr>`}),'')}</section></div>`};
function gastosGrp(R,base){const g={};if(base==='caja'){if(R.compras)g['Compras de mercadería']=R.compras}else if(R.cmv)g['Costo de la mercadería vendida']=R.cmv;
  R.G.forEach(x=>{const k=x.categoria+(x.tipo==='fijo'?' (fijo)':'');g[k]=(g[k]||0)+(+x.monto||0)});
  if(base!=='caja'&&R.neto>0)g['Beneficio neto']=R.neto;return g}
function buckets(){const[s,e]=range(),days=Math.round((e-s)/864e5),out=[];
  if(days<=31){for(let d=new Date(s);d<e;d=addDays(d,1))out.push({s:new Date(d),e:addDays(d,1),l:d.getDate()+'/'+(d.getMonth()+1)})}
  else{for(let d=new Date(s.getFullYear(),s.getMonth(),1);d<e;d=new Date(d.getFullYear(),d.getMonth()+1,1)){const x=new Date(Math.max(d,s)),y=new Date(Math.min(new Date(d.getFullYear(),d.getMonth()+1,1),e));out.push({s:x,e:y,l:d.toLocaleDateString('es-AR',{month:'short',year:'2-digit'})})}}
  return out}
P.reportes=()=>{if(!window.Chart)return;const R=resumenRep(),base=S.repBase||'res',B=buckets(),inB=(iso,b)=>{const t=new Date(iso);return t>=b.s&&t<b.e};
  const sumB=(arr,f,b)=>arr.filter(x=>inB(x.fecha,b)).reduce((a,x)=>a+(+f(x)||0),0);
  const ing=B.map(b=>sumB(R.V,v=>v.total,b));
  const cost=B.map(b=>base==='res'?sumB(R.V,v=>(v.items||[]).reduce((a,i)=>a+(+i.costo||0)*(+i.cant||0),0),b):sumB(R.C,c=>c.total,b));
  const gas=B.map(b=>sumB(R.G,g=>g.monto,b));
  const ink=css('--ink'),mut=css('--muted'),grid=css('--line');
  const axes={x:{ticks:{color:mut},grid:{display:false}},y:{ticks:{color:mut,callback:v=>'$'+Number(v).toLocaleString('es-AR')},grid:{color:grid}}};
  const tip={callbacks:{label:c=>' '+c.dataset.label+': '+money(c.raw)}};
  const el=document.getElementById('chEvo');if(el)charts.evo=new Chart(el,{type:'bar',data:{labels:B.map(b=>b.l),datasets:[{label:base==='res'?'Ventas':'Cobros',data:ing,backgroundColor:css('--c1'),borderRadius:4,stack:'i'},{label:base==='res'?'Costo de lo vendido':'Pagos de mercadería',data:cost,backgroundColor:css('--c2'),borderRadius:4,stack:'g'},{label:'Gastos',data:gas,backgroundColor:css('--c3'),borderRadius:4,stack:'g'}]},
    options:{maintainAspectRatio:false,animation:chartAnim('evo'),scales:{x:{...axes.x,stacked:true},y:{...axes.y,stacked:true}},plugins:{legend:{labels:{color:ink,boxWidth:12}},tooltip:tip}}});
  donut('chGas',gastosGrp(R,base));
  let acc=0;const acu=B.map((b,i)=>acc+=ing[i]-cost[i]-gas[i]);const ea=document.getElementById('chAcu');
  if(ea)charts.acu=new Chart(ea,{type:'line',data:{labels:B.map(b=>b.l),datasets:[{label:base==='res'?'Beneficio acumulado':'Saldo acumulado',data:acu,borderColor:css('--gold'),backgroundColor:css('--gold-soft'),fill:true,tension:.25,pointRadius:B.length>20?0:3,pointBackgroundColor:css('--gold')}]},options:{maintainAspectRatio:false,animation:chartAnim('acu'),scales:axes,plugins:{legend:{display:false},tooltip:tip}}})};

/* ---------- Configuración ---------- */
V.config=()=>{const c=S.cfg,R=[...S.d.respaldos].sort(byFechaDesc),ej=COLS.reduce((a,k)=>a+S.d[k].filter(x=>x.ejemplo).length,0);
  return head('Sistema','Configuración y copias','')+
  `<div class="grid2"><section class="card"><h2>Datos del negocio</h2><form class="form" data-form="cfgNeg">
   <div class="row"><label class="f">Nombre comercial<input type="text" name="nombre" value="${h(c.nombre||'Monte Growshop')}"></label><label class="f">Razón social<input type="text" name="razonSocial" value="${h(c.razonSocial||'')}"></label></div>
   <div class="row"><label class="f">CUIT<input type="text" name="cuit" value="${h(c.cuit||'')}" placeholder="20-12345678-9"></label><label class="f">Condición frente al IVA<select name="iva">${['Monotributo','Responsable Inscripto','Exento'].map(x=>`<option ${c.iva===x?'selected':''}>${x}</option>`).join('')}</select></label></div>
   <div class="row"><label class="f">Dirección<input type="text" name="direccion" value="${h(c.direccion||'')}"></label><label class="f">Teléfono<input type="tel" name="telefono" value="${h(c.telefono||'')}"></label></div>
   <div class="row"><label class="f">Moneda<input type="text" value="Peso argentino (ARS)" disabled></label><label class="f">Punto de venta de este dispositivo<input type="text" value="${pad(myPV(),4)}" disabled></label></div>
   <div class="logo-row"><div class="logo-prev">${S.cfg.logo&&String(S.cfg.logo).startsWith('data:image/')?`<img src="${S.cfg.logo}" alt="Logo del local">`:'<span class="muted small">Sin logo</span>'}</div><div class="actions"><label class="btn sm" for="logoIn">${S.cfg.logo?'Cambiar logo':'Subir logo'}</label><input type="file" id="logoIn" accept="image/*" data-ch="logo" hidden>${S.cfg.logo?'<button type="button" class="btn sm" data-a="logoDel">Quitar logo</button>':''}</div><span class="small muted">Se muestra en el ingreso, el menú y los comprobantes.</span></div>
   <button class="btn pri" type="submit" style="justify-self:start">Guardar datos</button></form></section>
  <section class="card"><h2>Parámetros</h2><form class="form" data-form="cfgPar">
   <div class="row"><label class="f">Recargo por pago con QR (%)<input type="number" name="recargoQR" min="0" step="0.01" value="${+c.recargoQR||0}"></label><label class="f">Alerta de fondos bajos (por cuenta)<input type="number" name="umbralFondos" min="0" step="1" value="${+c.umbralFondos||0}"></label></div>
   <div class="row"><label class="f">Nombre del usuario gerencial<input type="text" name="usuarioGer" value="${h(c.usuarioGer||'Gerencia')}"></label><label class="f">Nombre del usuario comercial<input type="text" name="usuarioCom" value="${h(c.usuarioCom||'Mostrador')}"></label></div>
   <button class="btn pri" type="submit" style="justify-self:start">Guardar parámetros</button></form>
   <form class="form detail" data-form="cfgPin"><h3>Clave gerencial</h3><div class="row"><label class="f">Clave actual<input type="password" name="act" inputmode="numeric" maxlength="4" pattern="\\d{4}" required></label><label class="f">Nueva clave (4 dígitos)<input type="password" name="nue" inputmode="numeric" maxlength="4" pattern="\\d{4}" required></label></div>
   <button class="btn" type="submit" style="justify-self:start">Cambiar clave</button></form></section></div>
  <section class="card"><div class="card-h"><h2>Apariencia</h2><label class="f" for="themeSel" style="margin:0">Tema de este dispositivo<select id="themeSel" data-in="theme" data-keep="no" style="width:auto">${[['auto','Automático (como el sistema)'],['light','Claro'],['dark','Oscuro']].map(([v,n])=>`<option value="${v}" ${themePref()===v?'selected':''}>${n}</option>`).join('')}</select></label></div></section>
  <div class="grid2"><section class="card"><h2>Excel (.xlsx)</h2><p class="small muted">Exportá todo para controlar o corregir. Para importar, usá la hoja «Productos»: si el código existe se actualiza; si la celda de código está vacía se crea el producto con código automático.</p>
   <div class="actions"><button class="btn pri" data-a="xExport">Exportar todo</button><button class="btn" data-a="xPlantilla">Descargar plantilla de productos</button></div>
   <label class="f" for="xFile">Importar productos desde Excel<input type="file" id="xFile" data-ch="xImport" accept=".xlsx,.xls"></label></section>
  <section class="card"><div class="card-h"><h2>Google Drive y respaldos</h2><span class="small muted">App v${APP_VERSION}</span></div><div id="driveBox">${driveInner(SY.info())}</div>
   ${R.length?`<details class="detail"><summary class="small">Historial de respaldos (${R.length})</summary>${table([{n:'Fecha'},{n:'Archivo'},{n:'Destino'}],R.slice(0,15).map(r=>`<tr><td>${fdt(r.fecha)}</td><td class="small mono">${h(r.archivo)}</td><td class="small">${h(r.destino||'')}</td></tr>`),'')}</details>`:''}</section></div>
  <div class="grid2"><section class="card"><h2>Copias en este dispositivo</h2><p class="small muted">Descargá una copia completa para guardarla donde quieras, o importá un archivo de datos (respaldo de Drive o migración).</p>
   <div class="actions"><button class="btn pri" data-a="dlJson">Descargar copia completa (.json)</button><button class="btn" data-a="backup">Descargar Excel completo</button></div>
   <label class="f" for="impCfg">Importar datos (.json o .json.gz)<input type="file" id="impCfg" data-ch="impData" accept=".json,.gz,application/json,application/gzip"></label></section>
  <section class="card"><h2>Instalar la app</h2><div id="installBox">${installInner()}</div></section></div>
  ${ej?`<section class="card"><h2>Datos de ejemplo</h2><p class="small">Hay ${ej} registro(s) de ejemplo para probar el sistema. Borralos antes de cargar datos reales.</p><div><button class="btn danger" data-a="delEjemplo">Borrar datos de ejemplo</button></div></section>`:''}`};

/* ---------- Excel ---------- */
function buildWB(){const wb=XLSX.utils.book_new(),cn=id=>(S.d.cuentas.find(c=>c.id===id)||{nombre:''}).nombre;
  const addS=(n,rows,hdr)=>XLSX.utils.book_append_sheet(wb,rows.length?XLSX.utils.json_to_sheet(rows):XLSX.utils.aoa_to_sheet([hdr]),n);
  const PH=['Código','Nombre','Variante','Categoría','Proveedor','Descripción','Precio venta','Costo referencia','Stock','Stock mínimo','Activo'];
  addS('Productos',[...S.d.productos].sort((a,b)=>String(a.codigo).localeCompare(b.codigo)).map(p=>({'Código':p.codigo,'Nombre':p.nombre,'Variante':p.variante||'','Categoría':catName(p.cat),'Proveedor':provName(provDe(p)),'Descripción':p.descripcion||'','Código de barras':p.barras||'','Marca':p.marca||'','Precio venta':+p.precio||0,'Costo referencia':+p.costo||0,'Stock':+p.stock||0,'Stock mínimo':+p.stockMin||0,'Activo':p.activo===false?'No':'Sí'})),PH);
  const vs=[...S.d.ventas].sort((a,b)=>a.fecha.localeCompare(b.fecha));
  addS('Ventas',vs.map(v=>({'Comprobante':nroComp(v),'Fecha':fdt(v.fecha),'Medio':(MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n,'Cuenta':cn(v.cuenta),'Subtotal':v.subtotal,'Recargo':v.recargo||0,'Total':v.total,'Usuario':v.usuario,'Estado':v.estado})),['Comprobante']);
  addS('Ventas detalle',vs.flatMap(v=>(v.items||[]).map(i=>({'Comprobante':nroComp(v),'Fecha':fdt(v.fecha),'Código':i.codigo,'Producto':i.nombre,'Cantidad':i.cant,'Precio':i.precio,'Costo':i.costo,'Importe':i.cant*i.precio,'Estado':v.estado}))),['Comprobante']);
  const cs=[...S.d.compras].sort((a,b)=>a.fecha.localeCompare(b.fecha));
  addS('Compras',cs.map(c=>({'Orden':c.nroOC,'Fecha':fdt(c.fecha),'Proveedor':c.proveedorNombre,'Cuenta':cn(c.cuenta),'Total':c.total,'Estado':c.estado,'Usuario':c.usuario,'Observaciones':c.obs||''})),['Orden']);
  addS('Compras detalle',cs.flatMap(c=>(c.items||[]).map(i=>({'Orden':c.nroOC,'Código':i.codigo,'Producto':i.nombre,'Pedido':i.cant,'Recibido':i.recibido||0,'Costo':i.costo}))),['Orden']);
  addS('Proveedores',S.d.proveedores.map(p=>({'Proveedor':p.nombre,'CUIT':p.cuit||'','Contacto':p.contacto,'Teléfono':p.telefono,'Email':p.email||'','Dirección':p.direccion||''})),['Proveedor']);
  addS('Cuentas',cuentasOrd().map(c=>({'Cuenta':c.nombre,'Tipo':c.tipo||'','Saldo inicial':+c.saldoInicial||0,'Saldo actual':saldoCuenta(c)})),['Cuenta']);
  addS('Fondos',[...S.d.fondos].sort((a,b)=>a.fecha.localeCompare(b.fecha)).map(f=>({'Fecha':fdt(f.fecha),'Cuenta':cn(f.cuenta),'Tipo':f.tipo,'Monto':f.monto,'Concepto':f.concepto,'Conciliado':f.conciliado?'Sí':'No','Usuario':f.usuario||''})),['Fecha']);
  addS('Gastos',[...S.d.gastos].sort((a,b)=>a.fecha.localeCompare(b.fecha)).map(g=>({'Fecha':fdate(g.fecha),'Tipo':g.tipo==='fijo'?'Fijo':'Comercial','Categoría':g.categoria,'Detalle':g.descripcion||'','Cuenta':cn(g.cuenta),'Monto':g.monto,'Usuario':g.usuario||''})),['Fecha']);
  addS('Movimientos stock',[...S.d.movimientos].sort((a,b)=>a.fecha.localeCompare(b.fecha)).map(m=>({'Fecha':fdt(m.fecha),'Código':m.codigo,'Producto':m.nombre,'Tipo':m.tipo,'Cantidad':m.cantidad,'Saldo':m.saldo,'Referencia':m.ref||m.motivo||'','Usuario':m.usuario||''})),['Fecha']);
  addS('Chequeos',[...S.d.chequeos].sort((a,b)=>a.fecha.localeCompare(b.fecha)).map(c=>({'Fecha':fdt(c.fecha),'Código':c.codigo,'Producto':c.nombre,'Sistema':c.esperado,'Contado':c.contado,'Diferencia':c.diferencia,'Observación':c.obs||'','Usuario':c.usuario||'','Estado':c.estado})),['Fecha']);
  return wb}
function downloadBlob(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;a.rel='noopener';document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},8000)}
async function saveXlsx(wb,filename){if(!window.XLSX){toast('No se pudo cargar el módulo de Excel. Recargá la app.','err');return false}
  try{downloadBlob(new Blob([XLSX.write(wb,{bookType:'xlsx',type:'array'})],{type:XLSXMIME}),filename);return true}catch(e){toast('No se pudo generar el archivo: '+e.message,'err');return false}}
window.MGApp={buildXlsxBlob:()=>{if(!window.XLSX||!S.loaded)return null;return new Blob([XLSX.write(buildWB(),{bookType:'xlsx',type:'array'})],{type:XLSXMIME})}};
function importXlsx(file){if(!file||!window.XLSX)return;const r=new FileReader();r.onload=()=>{try{const wb=XLSX.read(r.result,{type:'array'}),ws=wb.Sheets['Productos']||wb.Sheets[wb.SheetNames[0]],rows=XLSX.utils.sheet_to_json(ws,{defval:''});planImport(rows)}catch(e){toast('No se pudo leer el archivo: '+e.message,'err')}};r.readAsArrayBuffer(file)}
function planImport(rows){const plan={nuevos:[],act:[],err:[]},extra=[],fams={};
  const findCat=v=>{v=String(v||'').trim().toLowerCase();return(allCats().find(c=>c.id.toLowerCase()===v||c.n.toLowerCase()===v||catName(c.id).toLowerCase()===v)||{}).id};
  rows.forEach((r,i)=>{const fila=i+2,cod=String(r['Código']||'').trim().toUpperCase(),nombre=String(r['Nombre']||'').trim();if(!cod&&!nombre)return;
    const pv=String(r['Proveedor']||'').trim().toLowerCase(),pvId=pv?(S.d.proveedores.find(x=>x.nombre.toLowerCase()===pv)||{}).id:'';
    if(pv&&!pvId)plan.err.push('Fila '+fila+': proveedor «'+r['Proveedor']+'» no registrado; se carga sin proveedor.');
    const data={nombre,...(('Marca' in r)?{marca:String(r['Marca']||'').trim()}:{}),variante:String(r['Variante']||'').trim(),proveedor:pvId||'',descripcion:String(r['Descripción']||'').trim(),precio:toNum(r['Precio venta']),costo:toNum(r['Costo referencia']),stockMin:Math.max(0,Math.floor(toNum(r['Stock mínimo']))),stock:Math.max(0,Math.floor(toNum(r['Stock']))),activo:String(r['Activo']||'Sí').trim().toLowerCase()!=='no'};
    const ex=cod&&S.d.productos.find(p=>p.codigo===cod);
    if(ex){if(!nombre)data.nombre=ex.nombre;if(!data.proveedor)delete data.proveedor;plan.act.push({p:ex,data});return}
    if(!nombre){plan.err.push('Fila '+fila+': falta el nombre.');return}
    let cat=findCat(r['Categoría'])||(parseCode(cod)||{}).cat;if(!cat){plan.err.push('Fila '+fila+': categoría no reconocida ('+(r['Categoría']||'vacía')+').');return}
    let codigo=cod;if(codigo&&!parseCode(codigo)){plan.err.push('Fila '+fila+': el código '+codigo+' no respeta el formato CAT-FFF-VV.');return}
    if(!codigo){const key=cat+'|'+nombre.toLowerCase();let fam=fams[key];if(fam==null){const same=S.d.productos.find(p=>p.cat===cat&&p.nombre.toLowerCase()===nombre.toLowerCase());fam=same?parseCode(same.codigo).fam:'nueva'}
      codigo=genCode(cat,fam,extra);fams[key]=parseCode(codigo).fam}
    extra.push(codigo);plan.nuevos.push({codigo,cat,...data})});
  S.plan=plan;
  modal(`<div class="card-h"><h2>Importar productos</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <div class="totals"><div><span>Productos nuevos</span><b>${plan.nuevos.length}</b></div><div><span>Productos a actualizar</span><b>${plan.act.length}</b></div><div><span>Avisos y filas omitidas</span><b>${plan.err.length}</b></div></div>
   ${plan.err.length?`<div class="small" style="color:var(--danger)">${plan.err.slice(0,10).map(h).join('<br>')}</div>`:''}
   ${plan.nuevos.length?`<p class="small muted">Códigos asignados: ${plan.nuevos.slice(0,12).map(n=>`<span class="code">${h(n.codigo)}</span>`).join(' ')}${plan.nuevos.length>12?' …':''}</p>`:''}
   <p class="small muted">Si cambia el stock de un producto existente, se registra un ajuste por importación en el historial.</p>
   <div class="actions"><button class="btn pri" data-a="xApply" ${plan.nuevos.length+plan.act.length?'':'disabled'}>Aplicar importación</button><button class="btn" data-a="closeModal">Cancelar</button></div>`)}
async function applyImport(){const plan=S.plan;if(!plan)return;
  await run(async()=>{const fecha=now();
    for(const n of plan.nuevos){const{stock,...rest}=n;const ref=await add('productos',{...rest,stock,creado:fecha});await add('movimientos',{fecha,producto:ref.id,codigo:n.codigo,nombre:prodName(n),tipo:'importación',cantidad:stock,saldo:stock,ref:'Alta por Excel',usuario:userName()})}
    for(const{p,data}of plan.act){const{stock,...rest}=data;const patch={...rest};if(stock!==(+p.stock||0)){patch.stock=stock;await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName({...p,...rest}),tipo:'importación',cantidad:stock-(+p.stock||0),saldo:stock,ref:'Corrección por Excel',usuario:userName()})}await upd('productos',p.id,patch)}
    await act('stock','Importación de Excel: '+plan.nuevos.length+' nuevos, '+plan.act.length+' actualizados');S.plan=null;closeModal();toast('Importación aplicada.')})}

/* ================= pedidos de stock (gerencia confirma) ================= */
const SOL_T={ajuste:'Modificar cantidad',baja:'Eliminar producto',lote:'Carga por escáner'};
async function checkPin(v){v=String(v||'').trim();if(!/^\d{4}$/.test(v))return false;return S.cfg.pinHash?(await sha(v))===S.cfg.pinHash:v==='1234'}
function solDesc(s){
  if(s.tipo==='ajuste'){const d=(+s.a)-(+s.de);return`${s.codigo} · ${s.nombre}: de ${s.de} a ${s.a} (${d>0?'+':''}${d})`}
  if(s.tipo==='baja')return`${s.codigo} · ${s.nombre}`;
  if(s.tipo==='lote'){const u=(s.items||[]).reduce((a,i)=>a+(+i.cant||0),0),n=(s.items||[]).filter(i=>i.nuevo).length;return`${(s.items||[]).length} producto(s) · ${u} unidad(es)${n?` · ${n} nuevo(s)`:''}`}
  return''}
async function applySol(s){
  const fecha=now(),quien=s.usuario||userName(),por=quien!==userName()?' · pedido por '+quien:'';
  if(s.tipo==='ajuste'){const p=S.d.productos.find(x=>x.id===s.producto);if(!p)throw new Error('El producto ya no existe.');
    const dif=(+s.a)-(+s.de);if(dif){const ns=Math.max(0,(+p.stock||0)+dif),real=ns-(+p.stock||0);p.stock=ns;await upd('productos',p.id,{stock:ns});
      await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'ajuste',cantidad:real,saldo:ns,ref:(s.motivo||'Modificación de cantidad')+por,usuario:userName()})}
    await act('stock','Cantidad de '+p.codigo+': '+s.de+' → '+s.a+por);return}
  if(s.tipo==='baja'){const p=S.d.productos.find(x=>x.id===s.producto);if(!p)throw new Error('El producto ya no existe.');
    await del('productos',p.id);if(imgOf(p.id))await del('imagenes',p.id);await act('stock','Producto eliminado: '+p.codigo+' '+prodName(p)+(s.motivo?' ('+s.motivo+')':'')+por);return}
  if(s.tipo==='lote'){const r=await applyLote(s.items||[],quien);return r}}
async function applyLote(items,quien){
  const fecha=now(),extra=[],famMap={},por=quien&&quien!==userName()?' · pedido por '+quien:'';let nNew=0,units=0;
  for(const it of items){const cant=Math.max(0,Math.floor(+it.cant||0));if(!cant)continue;
    let p=!it.nuevo?S.d.productos.find(x=>x.id===it.id):S.d.productos.find(x=>x.barras&&x.barras===it.barras);
    if(p){const ns=(+p.stock||0)+cant;p.stock=ns;units+=cant;await upd('productos',p.id,{stock:ns});
      await add('movimientos',{fecha,producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'ingreso',cantidad:cant,saldo:ns,ref:'Escáner · '+it.barras+por,usuario:userName()});continue}
    if(!it.nuevo)continue;
    const d=it.data;let cat=d.cat;
    if(d.catNueva){cat=d.catNueva.id;if(!allCats().some(c=>c.id===cat))await saveCfg({catsExtra:[...(S.cfg.catsExtra||[]),{id:cat,n:d.catNueva.n}]})}
    let fam=d.fam;const key=cat+'|'+String(d.nombre).toLowerCase();if(fam==='nueva'&&famMap[key])fam=famMap[key];
    const codigo=genCode(cat,fam,extra);extra.push(codigo);if(d.fam==='nueva')famMap[key]=String(parseCode(codigo).fam);
    const np={codigo,barras:it.barras,cat,nombre:d.nombre,marca:d.marca||'',variante:d.variante||'',descripcion:'',proveedor:d.proveedor||'',precio:+d.precio||0,costo:+d.costo||0,stock:cant,stockMin:Math.max(0,+d.stockMin||0),activo:true,pendientePrecio:!(+d.precio>0),creado:fecha};
    const ref=await add('productos',np);if(!S.d.productos.some(x=>x.id===ref.id))S.d.productos.push({id:ref.id,...np});
    await add('movimientos',{fecha,producto:ref.id,codigo,nombre:prodName(np),tipo:'alta',cantidad:cant,saldo:cant,ref:'Escáner · '+it.barras+por,usuario:userName()});nNew++;units+=cant}
  await act('stock','Carga por escáner: '+units+' unidad(es)'+(nNew?', '+nNew+' producto(s) nuevo(s)':'')+por);return{nNew,units}}
// Pantalla de confirmación para el usuario comercial: clave de gerencia ahora, o pedido pendiente.
function confirmModal(titulo,payload){S.solPend=payload;
  modal(`<div class="card-h"><h2>${h(titulo)}</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <p>${h(solDesc(payload))}</p>${payload.motivo?`<p class="small muted">Motivo: ${h(payload.motivo)}</p>`:''}
   <div class="confirm-split"><form class="form totals" data-form="solPin"><b>Gerencia está acá</b><label class="f" for="solPinIn">Clave de gerencia<input type="password" id="solPinIn" name="pin" inputmode="numeric" maxlength="4" autocomplete="off" required></label><button class="btn pri" type="submit">Confirmar ahora</button></form>
   <div class="totals"><b>Gerencia no está</b><p class="small muted" style="margin:0">El pedido queda pendiente y se aplica cuando gerencia lo aprueba en Productos → Pedidos.</p><button class="btn gold" data-a="solSend">Enviar para aprobar</button></div></div>`)}
function solDone(payload){if(payload&&payload.tipo==='lote'){S.lote=[];saveLote()}}
function stkQtyModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;
  modal(`<div class="card-h"><h2>Modificar cantidad</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p><span class="code">${h(p.codigo)}</span> ${h(prodName(p))}</p>
   <form class="form" data-form="stkQty" data-id="${p.id}"><div class="row"><label class="f">Stock en el sistema<input type="text" value="${+p.stock||0}" disabled></label><label class="f" for="sqN">Cantidad real *<input type="number" id="sqN" name="nuevo" min="0" step="1" inputmode="numeric" value="${+p.stock||0}" required></label></div>
   <label class="f">Motivo<select name="motivo"><option>Recuento de mercadería</option><option>Rotura o vencimiento</option><option>Error de carga</option><option>Devolución de cliente</option><option>Pérdida o robo</option><option>Otro</option></select></label>
   <div class="actions"><button class="btn pri" type="submit">Continuar</button></div></form>`)}
function stkDelModal(id){const p=S.d.productos.find(x=>x.id===id);if(!p)return;
  modal(`<div class="card-h"><h2>Eliminar producto</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p><span class="code">${h(p.codigo)}</span> ${h(prodName(p))} · stock ${+p.stock||0}</p>
   <form class="form" data-form="stkDel" data-id="${p.id}"><label class="f">Motivo *<input type="text" name="motivo" maxlength="80" required placeholder="Ej.: discontinuado por el proveedor"></label>
   <p class="small muted">Se quita del catálogo. Las ventas y movimientos anteriores quedan en el historial.</p>
   <div class="actions"><button class="btn danger" type="submit">${isGer()?'Eliminar':'Continuar'}</button></div></form>`)}
function vSolicitudes(){const L=[...S.d.solicitudes].sort((a,b)=>(a.estado==='pendiente'?0:1)-(b.estado==='pendiente'?0:1)||(b.fecha||'').localeCompare(a.fecha||'')).slice(0,200);
  const E={pendiente:'<span class="pill p-media">Pendiente</span>',aprobada:'<span class="pill p-ok">Aprobada</span>',rechazada:'<span class="pill p-baja">Rechazada</span>'};
  return`<section class="card"><h2>Pedidos de cambios de stock</h2><p class="small muted">Cambios de cantidad, bajas y cargas por escáner hechos por el usuario comercial. Los confirmados con clave quedan como aprobados.</p>
  ${table([{n:'Fecha'},{n:'Tipo'},{n:'Detalle'},{n:'Pidió'},{n:'Estado'},{n:''}],L.map(s=>`<tr><td class="small">${fdt(s.fecha)}</td><td>${h(SOL_T[s.tipo]||s.tipo)}</td><td class="small">${h(solDesc(s))}${s.motivo?`<br><span class="muted">${h(s.motivo)}</span>`:''}${s.tipo==='lote'?`<br><button class="link small" data-a="solVer" data-id="${s.id}">Ver productos</button>`:''}</td><td class="small">${h(s.usuario||'')}</td><td>${E[s.estado]||''}${s.resuelto?`<br><small class="muted">${s.resuelto.modo==='clave'?'con clave':'por '+h(s.resuelto.usuario||'')} · ${fdt(s.resuelto.fecha)}</small>`:''}</td><td>${s.estado==='pendiente'?`<div class="actions"><button class="btn sm pri" data-a="solOk" data-id="${s.id}">Aprobar</button><button class="btn sm" data-a="solNo" data-id="${s.id}">Rechazar</button></div>`:''}</td></tr>`),'No hay pedidos.')}</section>`}
function misPedidos(){const L=S.d.solicitudes.filter(s=>s.usuario===userName()).sort(byFechaDesc).slice(0,6);if(!L.length)return'';
  return`<section class="card"><h2>Mis pedidos a gerencia</h2>${table([{n:'Fecha'},{n:'Pedido'},{n:'Estado'}],L.map(s=>`<tr><td class="small">${fdt(s.fecha)}</td><td class="small"><b>${h(SOL_T[s.tipo]||s.tipo)}</b> · ${h(solDesc(s))}</td><td>${s.estado==='pendiente'?'<span class="pill p-media">Pendiente</span>':s.estado==='aprobada'?'<span class="pill p-ok">Aprobado</span>':'<span class="pill p-baja">Rechazado</span>'}</td></tr>`),'')}</section>`}

/* ================= escáner de códigos de barra ================= */
const ZX_SRC='vendor/zxing.min.js';
function loadLote(){try{const v=JSON.parse(localStorage.getItem('mg-lote')||'[]');return Array.isArray(v)?v:[]}catch(e){return[]}}
function saveLote(){try{localStorage.setItem('mg-lote',JSON.stringify(S.lote))}catch(e){}}
S.lote=loadLote();S.scanAsk=false;S.camOn=false;
let camStream=null,camVideo=null,camTimer=null,zxP=null,bd=null,audioCtx=null;
function loadZX(){if(window.ZXing)return Promise.resolve();return zxP||(zxP=new Promise((res,rej)=>{const s=document.createElement('script');s.src=ZX_SRC;s.onload=()=>res();s.onerror=()=>{zxP=null;rej(new Error('No se pudo cargar el lector de códigos. Revisá la conexión.'))};document.head.appendChild(s)}))}
function detector(){if(bd!==null)return bd;try{bd=('BarcodeDetector' in window)?new BarcodeDetector({formats:['ean_13','ean_8','upc_a','upc_e','code_128','code_39','itf','codabar','qr_code']}):false}catch(e){bd=false}return bd}
async function decodeCanvas(cv){const d=detector();if(d){try{const r=await d.detect(cv);if(r&&r.length)return String(r[0].rawValue)}catch(e){}}
  if(!window.ZXing)await loadZX();const Z=window.ZXing,hints=new Map();hints.set(Z.DecodeHintType.TRY_HARDER,true);const rd=new Z.MultiFormatReader();rd.setHints(hints);
  try{return rd.decode(new Z.BinaryBitmap(new Z.HybridBinarizer(new Z.HTMLCanvasElementLuminanceSource(cv)))).getText()}catch(e){return null}}
async function decodeFile(file){const bmp=await createImageBitmap(file),sc=Math.min(1,1600/Math.max(bmp.width,bmp.height)),cv=document.createElement('canvas');
  cv.width=Math.round(bmp.width*sc);cv.height=Math.round(bmp.height*sc);cv.getContext('2d').drawImage(bmp,0,0,cv.width,cv.height);let r=await decodeCanvas(cv);
  if(!r){const c2=document.createElement('canvas');c2.width=cv.height;c2.height=cv.width;const x=c2.getContext('2d');x.translate(c2.width/2,c2.height/2);x.rotate(Math.PI/2);x.drawImage(cv,-cv.width/2,-cv.height/2);r=await decodeCanvas(c2)}return r}
function beep(){try{audioCtx=audioCtx||new (window.AudioContext||window.webkitAudioContext)();const o=audioCtx.createOscillator(),g=audioCtx.createGain();o.frequency.value=1250;g.gain.value=.08;o.connect(g);g.connect(audioCtx.destination);o.start();o.stop(audioCtx.currentTime+.07)}catch(e){}try{navigator.vibrate&&navigator.vibrate(40)}catch(e){}}
function camMsg(){return S.camOn?'Apuntá al código de barras. Se agrega solo al leerlo.':(S.camErr||'Abrí la cámara, tomá una foto del código o usá un lector USB.')}
function setCamMsg(m,err){S.camErr=err?m:'';const el=$('#scanMsg');if(el){el.textContent=m;el.style.color=err?'var(--danger)':''}}
async function camStart(){
  if(!(navigator.mediaDevices&&navigator.mediaDevices.getUserMedia)){setCamMsg('Este navegador no permite la cámara en vivo. Usá «Tomar foto del código» o un lector USB.',true);return}
  try{if(!detector())loadZX().catch(()=>{});camStream=await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'},width:{ideal:1280},height:{ideal:720}},audio:false})}
  catch(e){setCamMsg(e&&e.name==='NotAllowedError'?'Sin permiso para usar la cámara en vivo en esta vista. Usá «Tomar foto del código», un lector USB o la app instalable.':'No se pudo abrir la cámara ('+(e&&(e.message||e.name))+').',true);return}
  if(!camVideo){camVideo=document.createElement('video');camVideo.muted=true;camVideo.playsInline=true;camVideo.setAttribute('playsinline','');camVideo.className='scan-video'}
  camVideo.srcObject=camStream;S.camOn=true;S.camErr='';S.camPerm='granted';render();
  const cv=document.createElement('canvas'),ctx=cv.getContext('2d',{willReadFrequently:true});
  const loop=async()=>{if(!S.camOn)return;
    if(camVideo.readyState>=2&&$('#modal').hidden&&document.visibilityState==='visible'&&camVideo.videoWidth){const w=camVideo.videoWidth,hh=camVideo.videoHeight,sc=Math.min(1,960/w);cv.width=w*sc|0;cv.height=hh*sc|0;ctx.drawImage(camVideo,0,0,cv.width,cv.height);
      try{const r=await decodeCanvas(cv);if(r)onCode(r,true)}catch(e){}}
    camTimer=setTimeout(loop,200)};loop()}
function camStop(silent){S.camOn=false;clearTimeout(camTimer);if(camStream)camStream.getTracks().forEach(t=>t.stop());camStream=null;if(camVideo){camVideo.srcObject=null;camVideo.remove()}if(!silent)render()}
function prodPorCodigo(code){const c=String(code).trim(),u=c.toUpperCase();return S.d.productos.find(x=>(x.barras&&String(x.barras)===c)||String(x.codigo).toUpperCase()===u)}
function onCode(raw,cam){const code=String(raw||'').trim().replace(/\s+/g,'');if(!code)return;const t=Date.now();
  // con la cámara, un código que sigue a la vista se cuenta una sola vez: vuelve a sumar cuando sale del cuadro
  if(cam&&code===S.lastCode&&t-S.lastT<1500){S.lastT=t;return}S.lastCode=code;S.lastT=t;beep();
  const ex=S.lote.find(i=>i.barras===code);
  if(ex){if(S.scanAsk)return qtyModal(S.lote.indexOf(ex));ex.cant=(+ex.cant||0)+1;saveLote();toast((ex.nuevo?ex.data.nombre:ex.nombre)+': '+ex.cant+' u.');render();return}
  const p=prodPorCodigo(code);
  if(p){S.lote.push({barras:code,id:p.id,codigo:p.codigo,nombre:prodName(p),stock:+p.stock||0,cant:1});saveLote();if(S.scanAsk)return qtyModal(S.lote.length-1);toast(prodName(p)+' agregado.');render();return}
  newScanModal(code)}
function qtyModal(k){const it=S.lote[k];if(!it)return;modal(`<div class="card-h"><h2>Cantidad</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p>${h(it.nuevo?it.data.nombre:it.nombre)} · <span class="mono small">${h(it.barras)}</span></p>
  <form class="form" data-form="loteQtyF" data-k="${k}"><label class="f" for="lqN">Unidades en el lote<input type="number" id="lqN" name="cant" min="1" step="1" inputmode="numeric" value="${+it.cant||1}" required></label><div class="actions"><button class="btn pri" type="submit">Guardar</button></div></form>`);const i=$('#lqN');if(i)i.select()}
const famOptsScan=(cat,sel)=>`<option value="nueva" ${sel==='nueva'||!sel?'selected':''}>+ Familia nueva (usa el nombre del producto)</option>`+familias(cat).map(([n,nm])=>`<option value="${n}" ${String(sel)===String(n)?'selected':''}>${pad(n,3)} · ${h(nm)} (variante)</option>`).join('');
function newScanModal(code,k){const it=k!=null?S.lote[k]:null,d=it?it.data:{cat:S.altaCat||'ILU',fam:'nueva',cant:1,stockMin:1};const cat=d.catNueva?'__nueva':d.cat;
  modal(`<div class="card-h"><h2>Producto nuevo</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
  <p class="small">Código <span class="code">${h(code)}</span> · no está en el catálogo. Completá los datos para sumarlo al lote.</p>
  <form class="form" data-form="npScan" data-code="${h(code)}" data-k="${k!=null?k:''}">
   <div class="row"><label class="f" for="nsCat">Categoría<select id="nsCat" name="cat" data-in="nsCat">${allCats().map(c=>`<option value="${c.id}" ${cat===c.id?'selected':''}>${c.id} · ${h(catName(c.id))}</option>`).join('')}<option value="__nueva" ${cat==='__nueva'?'selected':''}>+ Categoría nueva…</option></select></label>
   <label class="f" for="nsFam">Familia<select id="nsFam" name="fam" data-in="nsFam">${cat==='__nueva'?famOptsScan('', 'nueva'):famOptsScan(cat,d.fam)}</select></label></div>
   <div class="row" id="nsCatNew" ${cat==='__nueva'?'':'hidden'}><label class="f">Prefijo (3 letras)<input type="text" name="catId" maxlength="3" value="${h(d.catNueva?d.catNueva.id:'')}" style="font-family:var(--mono);text-transform:uppercase" placeholder="Ej.: TAB"></label><label class="f">Nombre de la categoría<input type="text" name="catNom" maxlength="40" value="${h(d.catNueva?d.catNueva.n:'')}" placeholder="Ej.: Tabaquería"></label></div>
   <div class="row"><label class="f" for="nsNom">Nombre *<input type="text" id="nsNom" name="nombre" required value="${h(d.nombre||'')}" placeholder="Ej.: Papel de armar"></label><label class="f">Variante<input type="text" name="variante" value="${h(d.variante||'')}" placeholder="Ej.: 1¼, 50 hojas"></label></div>
   <label class="f">Marca<input type="text" name="marca" value="${h(d.marca||'')}" list="marcasList" autocomplete="off"></label>${marcasDL()}
   <div class="row"><label class="f">Cantidad *<input type="number" name="cant" min="1" step="1" inputmode="numeric" value="${it?it.cant:1}" required></label><label class="f">Proveedor<select name="proveedor">${optProv(d.proveedor||'')}</select></label></div>
   <div class="row"><label class="f">Precio de venta<input type="number" name="precio" min="0" step="0.01" value="${d.precio||''}"></label><label class="f">Costo<input type="number" name="costo" min="0" step="0.01" value="${d.costo||''}"></label><label class="f">Stock mínimo<input type="number" name="stockMin" min="0" step="1" value="${d.stockMin!=null?d.stockMin:1}"></label></div>
   <div class="actions"><button class="btn pri" type="submit">${it?'Guardar cambios':'Agregar al lote'}</button></div></form>`);const n=$('#nsNom');if(n&&!it)n.focus()}
const catLabel=it=>it.data.catNueva?it.data.catNueva.n+' (nueva)':catName(it.data.cat);
const famLabel=it=>{if(it.data.fam==='nueva')return'Familia nueva';const f=familias(it.data.cat).find(x=>x[0]==it.data.fam);return f?pad(f[0],3)+' · '+f[1]:'Familia '+it.data.fam};
V.escaner=()=>{const L=S.lote,u=L.reduce((a,i)=>a+(+i.cant||0),0);
  return head('Carga de mercadería','Escáner de códigos','Escaneá cada producto: si ya existe suma cantidad; si es nuevo, le asignás nombre, categoría y familia.')+
  `<div class="grid2" style="align-items:start"><section class="card"><h2>Escanear</h2><div id="camPerm">${camPermHTML()}</div>
   <div class="scan-box ${S.camOn?'on':''}" id="scanBox"><div class="scan-frame" aria-hidden="true"><span></span></div><p class="small" id="scanMsg" ${S.camErr?'style="color:var(--danger)"':''}>${h(camMsg())}</p></div>
   <div class="actions"><button class="btn pri" data-a="camStart">${S.camOn?'■ Detener cámara':'▶ Abrir cámara'}</button><label class="btn" for="scanFile">📷 Tomar foto del código</label><input type="file" id="scanFile" data-ch="scanFile" accept="image/*" capture="environment" hidden></div>
   <form class="row" data-form="scanManual" style="align-items:end"><label class="f" for="scanIn">Código (lector USB o a mano)<input type="text" id="scanIn" data-keep="no" inputmode="numeric" autocomplete="off" placeholder="Escaneá o escribí y Enter"></label><div><button class="btn" type="submit">Agregar</button></div></form>
   <label class="small" style="display:flex;gap:8px;align-items:center"><input type="checkbox" data-a="scanAsk" ${S.scanAsk?'checked':''}> Preguntar la cantidad en cada escaneo (si no, suma 1 por lectura)</label></section>
  <section class="card"><div class="card-h"><h2>Lote a cargar</h2><span class="small muted" id="loteSum">${L.length} producto(s) · ${u} unidad(es)</span></div>
   ${table([{n:'Código'},{n:'Producto'},{n:'Cant.',r:1},{n:''}],L.map((it,k)=>`<tr><td class="mono small">${h(it.barras)}</td><td>${it.nuevo?`<span class="pill p-gold">Nuevo</span> <b>${h(it.data.nombre)}</b>${it.data.variante?' · '+h(it.data.variante):''}<br><small class="muted">${h(catLabel(it))} · ${h(famLabel(it))}</small>`:`<b>${h(it.nombre)}</b><br><small class="muted"><span class="code">${h(it.codigo)}</span> · stock actual ${it.stock}</small>`}</td><td class="num"><input class="q" type="number" min="1" step="1" value="${it.cant}" data-in="loteQty" data-i="${k}" aria-label="Cantidad"></td><td><div class="actions">${it.nuevo?`<button class="btn sm" data-a="loteEdit" data-i="${k}" title="Editar datos" aria-label="Editar datos">✎</button>`:''}<button class="btn sm" data-a="loteDel" data-i="${k}" aria-label="Quitar del lote">✕</button></div></td></tr>`),'Todavía no escaneaste productos.')}
   <div class="actions"><button class="btn pri" data-a="loteOk" ${L.length?'':'disabled'}>${isGer()?'Cargar al stock':'Confirmar carga'}</button>${L.length?'<button class="btn" data-a="loteClearAsk">Vaciar lote</button>':''}</div>
   ${isGer()?'':'<p class="small muted">La carga se aplica cuando gerencia la confirma con su clave o aprueba el pedido.</p>'}</section></div>`};
P.escaner=()=>{const box=$('#scanBox');if(box&&S.camOn&&camVideo){box.prepend(camVideo);camVideo.play().catch(()=>{})}
  const si=$('#scanIn');if(si&&!S.camOn&&matchMedia('(pointer:fine)').matches&&$('#modal').hidden)si.focus()};

{const _pe=P.escaner;P.escaner=()=>{_pe();camPermQuery()}}
/* ================= siluetas de vegetación ================= */
function leafPath(ctx,L,W,serr){ctx.beginPath();ctx.moveTo(0,0);
  if(serr){const n=16,pt=(i,s)=>{const t=i/n,w=W*Math.sin(Math.PI*Math.pow(t,.8))*(i%2?1.15:.86);return[s*w,-L*t]};for(let i=1;i<=n;i++)ctx.lineTo(...pt(i,1));for(let i=n;i>=0;i--)ctx.lineTo(...pt(i,-1))}
  else{ctx.quadraticCurveTo(W*1.6,-L*.45,0,-L);ctx.quadraticCurveTo(-W*1.6,-L*.45,0,0)}ctx.closePath();ctx.fill()}
function palmate(ctx,x,y,size,rot,n){n=n||7;ctx.save();ctx.translate(x,y);ctx.rotate(rot);
  for(let i=0;i<n;i++){const t=(i-(n-1)/2)/((n-1)/2),L=size*(1-.58*Math.pow(Math.abs(t),1.35));ctx.save();ctx.rotate(t*1.3);leafPath(ctx,L,L*.12,true);ctx.restore()}
  ctx.lineWidth=Math.max(1,size*.025);ctx.beginPath();ctx.moveTo(0,0);ctx.quadraticCurveTo(size*.08,size*.4,-size*.03,size*.85);ctx.stroke();ctx.restore()}
function fern(ctx,x,y,len,rot,curl){ctx.save();ctx.translate(x,y);ctx.rotate(rot);const N=24,pts=[];
  for(let i=0;i<=N;i++){const t=i/N,a=curl*t*t;pts.push([Math.sin(a)*len*t*.5,-len*t,a])}
  ctx.lineWidth=Math.max(1,len*.012);ctx.beginPath();ctx.moveTo(0,0);pts.forEach(p=>ctx.lineTo(p[0],p[1]));ctx.stroke();
  for(let i=2;i<N;i++){const[X,Y,a]=pts[i],t=i/N,l=len*.24*Math.sin(Math.PI*(.12+.88*t))*(1-t*.55);for(const s of[-1,1]){ctx.save();ctx.translate(X,Y);ctx.rotate(a+s*1.05);leafPath(ctx,l,l*.2,false);ctx.restore()}}
  ctx.restore()}
function grass(ctx,x,y,hh,n,r){for(let i=0;i<n;i++){const bx=x+(r()-.5)*hh*.6,bh=hh*(.45+r()*.65),lean=(r()-.5)*hh*.7,w=hh*.02*(.6+r());
  ctx.beginPath();ctx.moveTo(bx-w,y);ctx.quadraticCurveTo(bx+lean*.3,y-bh*.6,bx+lean,y-bh);ctx.quadraticCurveTo(bx+lean*.3+w,y-bh*.55,bx+w,y);ctx.fill()}}
function rnd(seed){let s=seed;return()=>(s=(s*16807)%2147483647)/2147483647}
function drawFlora(ctx,W,H,color,alpha,mode){ctx.clearRect(0,0,W,H);ctx.fillStyle=color;ctx.strokeStyle=color;ctx.globalAlpha=alpha;const r=rnd(11),m=Math.min(W,H);
  if(mode==='side'){fern(ctx,W*.18,H,H*.42,.18,.7);palmate(ctx,W*.78,H*1.02,H*.26,-.35);grass(ctx,W*.45,H,H*.16,16,r);return}
  const x0=mode==='main'&&W>760?232:0;
  grass(ctx,x0+m*.06,H,m*.2,22,r);palmate(ctx,x0+m*.12,H*1.01,m*.3,-.3);fern(ctx,x0+m*.3,H,m*.48,.42,.9);
  palmate(ctx,W*.985,H*1.04,m*.42,.55,9);grass(ctx,W*.86,H,m*.16,18,r);fern(ctx,W*.74,H,m*.32,-.35,-.6);
  fern(ctx,W*.93,-m*.02,m*.4,Math.PI-.35,-.8);fern(ctx,W*.99,-m*.02,m*.3,Math.PI+.25,.7)}
let floraT=null;
function paintFlora(){const c=$('#flora');if(!c)return;const dpr=Math.min(1.5,window.devicePixelRatio||1),W=innerWidth,H=innerHeight;c.width=W*dpr;c.height=H*dpr;
  const x=c.getContext('2d');x.setTransform(dpr,0,0,dpr,0,0);drawFlora(x,W,H,css('--flora'),+css('--flora-a')||.07,'main');
  try{const s=document.createElement('canvas');s.width=240;s.height=420;drawFlora(s.getContext('2d'),240,420,'#d8b049',.13,'side');document.documentElement.style.setProperty('--side-flora','url('+s.toDataURL()+')');
    const l=document.createElement('canvas');l.width=1400;l.height=900;drawFlora(l.getContext('2d'),1400,900,'#8fd6ae',.1,'login');document.documentElement.style.setProperty('--login-flora','url('+l.toDataURL()+')')}catch(e){}}
function floraSoon(){clearTimeout(floraT);floraT=setTimeout(paintFlora,150)}
addEventListener('resize',floraSoon);
try{matchMedia('(prefers-color-scheme: dark)').addEventListener('change',floraSoon)}catch(e){}
try{new MutationObserver(floraSoon).observe(document.documentElement,{attributes:true,attributeFilter:['data-theme']})}catch(e){}
function saludo(){const hr=new Date().getHours(),d=new Date().toLocaleDateString('es-AR',{weekday:'long',day:'numeric',month:'long'});return(hr<12?'Buenos días':hr<20?'Buenas tardes':'Buenas noches')+' · '+d}

/* ================= v7: imágenes, precios, caja, mostrador y apariencia ================= */
const IS_WEB=!!(window.claude&&window.claude.use);
async function saveFile(blob,name){
  if(typeof downloadBlob==='function'){downloadBlob(blob,name);return true}
  const dl=typeof getDL==='function'?await getDL():null;if(!dl){toast('La descarga no está disponible en esta vista.','err');return false}
  try{await dl.save({filename:name,data:blob});return true}catch(e){toast(e&&e.code==='declined'?'Descarga cancelada.':'No se pudo descargar.','err');return false}}

/* --- imágenes de producto --- */
let _imgSrc=null,_imgMap={};
function imgMap(){if(_imgSrc!==S.d.imagenes){_imgSrc=S.d.imagenes;_imgMap={};for(const i of S.d.imagenes)if(i&&typeof i.data==='string'&&i.data.startsWith('data:image/'))_imgMap[i.id]=i.data}return _imgMap}
const imgOf=id=>imgMap()[id]||'';
const thumb=(p,cls)=>{const u=imgOf(p.id);return u?`<img class="${cls||'pthumb'}" src="${u}" alt="" loading="lazy">`:`<span class="${cls||'pthumb'} ph" aria-hidden="true">${h(((p.nombre||'?').trim()[0]||'?').toUpperCase())}</span>`};
async function compressImg(file,max,png){const bmp=await createImageBitmap(file),sc=Math.min(1,(max||360)/Math.max(bmp.width,bmp.height)),c=document.createElement('canvas');
  c.width=Math.max(1,Math.round(bmp.width*sc));c.height=Math.max(1,Math.round(bmp.height*sc));const x=c.getContext('2d');
  if(!png){x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height)}x.drawImage(bmp,0,0,c.width,c.height);
  let u=png?c.toDataURL('image/png'):c.toDataURL('image/jpeg',.8),q=.8;
  if(png&&u.length>150000){x.globalCompositeOperation='destination-over';x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);u=c.toDataURL('image/jpeg',.85)}
  while(u.length>170000&&q>.4){q-=.12;u=c.toDataURL('image/jpeg',q)}
  if(u.length>230000)throw new Error('La imagen es demasiado grande.');return u}
async function setImg(pid,dataUrl){if(dataUrl)await DB.collection('imagenes').doc(pid).set({data:dataUrl,fecha:now()});else if(imgOf(pid))await del('imagenes',pid)}
const marcas=()=>[...new Set(S.d.productos.map(p=>String(p.marca||'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b));
const marcasDL=()=>`<datalist id="marcasList">${marcas().map(m=>`<option value="${h(m)}"></option>`).join('')}</datalist>`;

/* --- precios en bloque --- */
function pfState(){return S.pf||(S.pf={prov:'',marca:'',cat:'',tipo:'pct',valor:'',campo:'precio',redondeo:'0',excl:{}})}
function pfProds(){const f=pfState();return S.d.productos.filter(p=>(!f.prov||provDe(p)===f.prov)&&(!f.marca||String(p.marca||'').trim()===f.marca)&&(!f.cat||p.cat===f.cat)).sort((a,b)=>String(a.codigo).localeCompare(b.codigo))}
function pfCalc(v){const f=pfState(),val=toNum(f.valor),red=+f.redondeo||0;let x=f.tipo==='pct'?(+v||0)*(1+val/100):(+v||0)+val;if(red)x=Math.round(x/red)*red;return Math.max(0,Math.round(x*100)/100)}
const pfCampo=k=>{const c=pfState().campo;return c==='ambos'||c===k};
function pfPrev(){const f=pfState(),ps=pfProds(),val=toNum(f.valor),inc=ps.filter(p=>!f.excl[p.id]);
  const rows=ps.map(p=>{const np=pfCampo('precio')?pfCalc(p.precio):+p.precio||0,nc=pfCampo('costo')?pfCalc(p.costo):+p.costo||0,mg=nc>0&&np>0?((np/nc-1)*100).toFixed(0)+'%':'—';
    return`<tr class="${f.excl[p.id]?'off':''}"><td><input type="checkbox" data-a="pfEx" data-id="${p.id}" ${f.excl[p.id]?'':'checked'} aria-label="Incluir ${h(p.codigo)}"></td><td><span class="code">${h(p.codigo)}</span></td><td>${h(prodName(p))}${p.marca?`<br><small class="muted">${h(p.marca)}</small>`:''}</td><td class="num">${money(p.precio)}${pfCampo('precio')&&val?` → <b>${money(np)}</b>`:''}</td><td class="num">${money(p.costo)}${pfCampo('costo')&&val?` → <b>${money(nc)}</b>`:''}</td><td class="num">${mg}</td></tr>`});
  return`<div class="card-h"><h2>Vista previa</h2><span class="small muted">${inc.length} de ${ps.length} producto(s) incluidos</span></div>${table([{n:''},{n:'Código'},{n:'Producto'},{n:'Precio de venta',r:1},{n:'Costo',r:1},{n:'Margen',r:1}],rows,'Ningún producto coincide con el filtro.')}`}
function vPrecios(){const f=pfState(),H=[...S.d.precios].sort(byFechaDesc).slice(0,12),sel=(k,v)=>f[k]===v?'selected':'';
  return`<div class="grid2" style="align-items:start"><section class="card"><h2>Actualizar precios en bloque</h2><p class="small muted">Filtrá por proveedor, marca o categoría, mirá la vista previa y aplicá. Cada cambio queda en el historial y se puede deshacer.</p>
   <form class="form" data-form="pfApply">${marcasDL()}
    <div class="row"><label class="f" for="pfProv">Proveedor<select id="pfProv" data-in="pf" data-k="prov" data-keep="no">${optProv(f.prov,'Todos')}</select></label>
    <label class="f" for="pfMarca">Marca<select id="pfMarca" data-in="pf" data-k="marca" data-keep="no"><option value="">Todas</option>${marcas().map(m=>`<option ${f.marca===m?'selected':''}>${h(m)}</option>`).join('')}</select></label>
    <label class="f" for="pfCat">Categoría<select id="pfCat" data-in="pf" data-k="cat" data-keep="no"><option value="">Todas</option>${allCats().map(c=>`<option value="${c.id}" ${f.cat===c.id?'selected':''}>${h(catName(c.id))}</option>`).join('')}</select></label></div>
    <div class="row"><label class="f" for="pfTipo">Tipo de cambio<select id="pfTipo" data-in="pf" data-k="tipo" data-keep="no"><option value="pct" ${sel('tipo','pct')}>Porcentaje</option><option value="monto" ${sel('tipo','monto')}>Monto fijo</option></select></label>
    <label class="f" for="pfVal">${f.tipo==='pct'?'Porcentaje (negativo baja)':'Monto en $ (negativo baja)'}<input type="number" id="pfVal" data-in="pfv" data-keep="no" step="0.01" value="${h(f.valor)}" placeholder="${f.tipo==='pct'?'Ej.: 12':'Ej.: 500'}" inputmode="decimal"></label></div>
    <div class="row"><label class="f" for="pfCampo">Aplicar a<select id="pfCampo" data-in="pf" data-k="campo" data-keep="no"><option value="precio" ${sel('campo','precio')}>Precio de venta</option><option value="costo" ${sel('campo','costo')}>Costo</option><option value="ambos" ${sel('campo','ambos')}>Precio y costo</option></select></label>
    <label class="f" for="pfRed">Redondeo<select id="pfRed" data-in="pf" data-k="redondeo" data-keep="no"><option value="0" ${sel('redondeo','0')}>Sin redondeo</option><option value="10" ${sel('redondeo','10')}>A $10</option><option value="50" ${sel('redondeo','50')}>A $50</option><option value="100" ${sel('redondeo','100')}>A $100</option></select></label></div>
    <div class="actions"><button class="btn pri" type="submit">Aplicar a los productos incluidos</button></div></form></section>
   <section class="card"><h2>Historial de cambios</h2>${table([{n:'Fecha'},{n:'Cambio'},{n:'Prod.',r:1},{n:''}],H.map((x,k)=>`<tr class="${x.deshecho?'off':''}"><td class="small">${fdt(x.fecha)}<br><span class="muted">${h(x.usuario||'')}</span></td><td class="small">${h(x.criterio)}${x.deshecho?'<br><span class="pill p-baja">Deshecho</span>':''}</td><td class="num">${(x.items||[]).length}</td><td>${!x.deshecho&&k===H.findIndex(y=>!y.deshecho)?`<button class="btn sm" data-a="pfUndo" data-id="${x.id}">Deshacer</button>`:''}</td></tr>`),'Todavía no hay cambios de precios.')}</section></div>
  <section class="card" id="pfPrev">${pfPrev()}</section>`}
function pfCriterio(){const f=pfState(),v=toNum(f.valor),parts=[];if(f.prov)parts.push('proveedor '+provName(f.prov));if(f.marca)parts.push('marca '+f.marca);if(f.cat)parts.push('categoría '+catName(f.cat));
  return(f.tipo==='pct'?(v>0?'+':'')+v+'%':(v>0?'+':'')+money(v))+' en '+({precio:'precio de venta',costo:'costo',ambos:'precio y costo'})[f.campo]+(+f.redondeo?' · redondeo $'+f.redondeo:'')+' · '+(parts.join(', ')||'todos los productos')}

/* --- mostrador: más vendidos --- */
function topVendidos(n){const desde=Date.now()-30*864e5,rec={},all={};
  ventasOk().forEach(v=>(v.items||[]).forEach(i=>{all[i.id]=(all[i.id]||0)+(+i.cant||0);if(new Date(v.fecha)>=desde)rec[i.id]=(rec[i.id]||0)+(+i.cant||0)}));
  return Object.keys(all).sort((a,b)=>(rec[b]||0)-(rec[a]||0)||all[b]-all[a]).map(id=>S.d.productos.find(p=>p.id===id)).filter(p=>p&&p.activo!==false).slice(0,n)}
function quickHTML(){const ps=topVendidos(8);
  return`<section class="card"><div class="card-h"><h2>Más vendidos</h2><span class="small muted">Tocá para sumar al carrito · últimos 30 días</span></div>
   ${ps.length?`<div class="quick">${ps.map(p=>{const dis=(+p.stock||0)<=0||sinPrecio(p);return`<button class="qbtn" data-a="cartAdd" data-id="${p.id}" ${dis?'disabled':''}>${thumb(p,'qimg')}<span class="qn">${h(prodName(p))}</span><b>${sinPrecio(p)?'Sin precio':money(p.precio)}</b><small>${(+p.stock||0)>0?'Stock '+p.stock:'Sin stock'}</small></button>`}).join('')}</div>`:'<p class="empty">Los productos más vendidos aparecen acá a medida que se registran ventas.</p>'}</section>`}

/* --- cierre de caja --- */
const DENOM=[20000,10000,2000,1000,500,200,100];
function cajaCuenta(){return S.d.cuentas.find(c=>c.medio==='efectivo')||S.d.cuentas.find(c=>c.id==='caja')||S.d.cuentas[0]}
function cajaDesde(){const hoy=sod(new Date()),u=[...S.d.cierres].filter(c=>new Date(c.fecha)>=hoy).sort(byFechaDesc)[0];return u?new Date(u.fecha):hoy}
function cajaResumen(){const desde=cajaDesde(),Vt=S.d.ventas.filter(v=>new Date(v.fecha)>=desde),V=Vt.filter(v=>v.estado!=='anulada'),por={};
  MEDIOS.forEach(m=>{const vs=V.filter(v=>v.medio===m.id);por[m.id]={n:vs.length,t:vs.reduce((a,v)=>a+(+v.total||0),0)}});
  const cc=cajaCuenta(),F=cc?S.d.fondos.filter(f=>f.cuenta===cc.id&&new Date(f.fecha)>desde&&f.origen!=='arqueo'):[];
  return{desde,V,anuladas:Vt.length-V.length,por,total:V.reduce((a,v)=>a+(+v.total||0),0),cc,esperado:cc?saldoCuenta(cc):0,
    egresos:F.filter(f=>f.tipo==='egreso'&&f.origen!=='anulacion').reduce((a,f)=>a+(+f.monto||0),0),turno:S.d.cierres.filter(c=>new Date(c.fecha)>=sod(new Date())).length+1}}
const arqTotal=()=>{const c=S.arq||{};return DENOM.reduce((a,d)=>a+d*(+c[d]||0),0)+(+c.mon||0)};
function arqBox(R){const t=arqTotal(),dif=Math.round((t-R.esperado)*100)/100,okd=Math.abs(dif)<.01;
  return`<div><span>Efectivo según sistema</span><b class="num">${money(R.esperado)}</b></div><div><span>Contado</span><b class="num">${money(t)}</b></div>
   <div class="grand"><span>Diferencia</span><span class="num" style="color:${okd?'var(--ok)':'var(--danger)'}">${dif>0?'+':''}${money(dif)}</span></div>
   <div class="small muted">${okd?'La caja cierra sin diferencias.':dif>0?'Sobrante: hay más efectivo que lo registrado.':'Faltante: hay menos efectivo que lo registrado.'}</div>`}
V.caja=()=>{const R=cajaResumen(),cs=[...S.d.cierres].sort(byFechaDesc).slice(0,30),c=S.arq||(S.arq={});
  return head('Arqueo','Cierre de caja',`Turno ${R.turno} · movimientos desde ${fdt(R.desde.toISOString())}.`)+
  `<div class="kpis"><div class="kpi gold"><span>Ventas del turno</span><b>${money(R.total)}</b><small class="muted">${R.V.length} venta(s)${R.anuladas?' · '+R.anuladas+' anulada(s)':''}</small></div>
   ${MEDIOS.map(m=>`<div class="kpi"><span>${h(m.n)}</span><b>${money(R.por[m.id].t)}</b><small class="muted">${R.por[m.id].n} venta(s)</small></div>`).join('')}</div>
  <div class="grid2" style="align-items:start"><section class="card"><h2>Contar el efectivo</h2><p class="small muted">${R.cc?'Cuenta '+h(R.cc.nombre)+'. ':''}Cargá cuántos billetes hay de cada valor.${R.egresos?' Salidas de efectivo del turno: '+money(R.egresos)+'.':''}</p>
   <form class="form" data-form="cierre"><div class="denoms">${DENOM.map(d=>`<label class="den"><span>$ ${d.toLocaleString('es-AR')}</span><input type="number" min="0" step="1" inputmode="numeric" id="den${d}" data-in="arq" data-d="${d}" value="${c[d]||''}" placeholder="0" aria-label="Billetes de ${d}"><small id="denT${d}">${c[d]?money(d*c[d]):''}</small></label>`).join('')}
    <label class="den"><span>Monedas y otros</span><input type="number" min="0" step="0.01" inputmode="decimal" id="denmon" data-in="arq" data-d="mon" value="${c.mon||''}" placeholder="$ 0"><small></small></label></div>
    <div class="totals" id="arqBox">${arqBox(R)}</div>
    <div class="row"><label class="f" for="cjRet">Retirar de la caja (opcional)<input type="number" min="0" step="0.01" inputmode="decimal" name="retiro" id="cjRet" placeholder="$ 0"></label>
    <label class="f" for="cjDest">Destino del retiro<select name="destino" id="cjDest">${cuentasOrd().filter(x=>!R.cc||x.id!==R.cc.id).map(x=>`<option value="${h(x.id)}">${h(x.nombre)}</option>`).join('')}<option value="">Retiro (sale del negocio)</option></select></label></div>
    <label class="f" for="cjObs">Observaciones<input type="text" name="obs" id="cjObs" maxlength="120"></label>
    <button class="btn pri" type="submit">Cerrar caja del turno ${R.turno}</button></form></section>
   <section class="card"><h2>Cierres anteriores</h2>${table([{n:'Fecha'},{n:'Ventas',r:1},{n:'Contado',r:1},{n:'Diferencia',r:1},{n:''}],cs.map(x=>`<tr><td class="small">${fdt(x.fecha)}<br><span class="muted">${h(x.usuario||'')}</span></td><td class="num">${money(x.totalVentas)}</td><td class="num">${money(x.contado)}</td><td class="num">${Math.abs(x.diferencia||0)<.01?'<span class="pill p-ok">OK</span>':`<span class="pill ${x.diferencia<0?'p-alta':'p-media'}">${x.diferencia>0?'+':''}${money(x.diferencia)}</span>`}</td><td><button class="btn sm" data-a="cierreVer" data-id="${x.id}">Ver</button></td></tr>`),'Todavía no hay cierres.')}</section></div>`};
function cierreModal(x){const L=(k,v)=>`<div><span>${k}</span><b class="num">${v}</b></div>`;
  modal(`<div class="card-h"><h2>Cierre de caja</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="small muted">${fdt(x.fecha)} · ${h(x.usuario||'')} · desde ${fdt(x.desde)}</p>
   <div class="totals">${MEDIOS.map(m=>L(m.n+' ('+((x.ventas||{})[m.id]||{n:0}).n+')',money(((x.ventas||{})[m.id]||{t:0}).t))).join('')}${L('Total ventas',money(x.totalVentas))}</div>
   <div class="totals">${L('Efectivo según sistema',money(x.esperado))}${L('Contado',money(x.contado))}${L('Diferencia',money(x.diferencia))}${x.retiro?L('Retiro',money(x.retiro)+(x.destinoNombre?' → '+h(x.destinoNombre):'')):''}</div>${x.obs?`<p class="small">${h(x.obs)}</p>`:''}`)}

/* --- cámara: permiso del dispositivo --- */
S.camPerm=S.camPerm||'';
async function camPermQuery(){let st='prompt';if(!(navigator.mediaDevices&&navigator.mediaDevices.getUserMedia))st='unsupported';else{try{const r=await navigator.permissions.query({name:'camera'});st=r.state;r.onchange=()=>{S.camPerm=r.state;camPermPaint()}}catch(e){st=S.camPerm||'prompt'}}S.camPerm=st;camPermPaint();return st}
function camPermHTML(){const st=S.camPerm;
  if(IS_WEB)return`<div class="perm warn"><b>Cámara en vivo: solo en la app instalable.</b><span class="small">En esta versión web el navegador no deja usar la cámara en vivo. «Tomar foto del código» abre la cámara del teléfono y funciona igual.</span></div>`;
  if(st==='granted')return`<div class="perm ok"><b>✓ Cámara habilitada</b><span class="small">Tocá «Abrir cámara» para escanear.</span></div>`;
  if(st==='denied')return`<div class="perm bad"><b>La cámara está bloqueada para esta app.</b><span class="small">Android (Chrome): tocá el candado junto a la dirección → Permisos → Cámara → Permitir. iPhone: Ajustes → Safari → Cámara → Permitir. Computadora: candado de la barra de direcciones → Cámara → Permitir. Después recargá la app.</span></div>`;
  if(st==='unsupported')return`<div class="perm bad"><b>Este navegador no permite usar la cámara.</b><span class="small">Abrí la app en Chrome (Android) o Safari (iPhone), desde su dirección https://.</span></div>`;
  return`<div class="perm"><b>Habilitá la cámara para escanear en vivo.</b><span class="small">El teléfono te va a pedir permiso una sola vez.</span><button class="btn sm gold" data-a="camPermReq">Habilitar cámara</button></div>`}
function camPermPaint(){const el=$('#camPerm');if(el)el.innerHTML=camPermHTML()}
async function camPermRequest(){if(!(navigator.mediaDevices&&navigator.mediaDevices.getUserMedia)){S.camPerm='unsupported';camPermPaint();return}
  try{const s=await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}},audio:false});s.getTracks().forEach(t=>t.stop());S.camPerm='granted';toast('Cámara habilitada.')}
  catch(e){S.camPerm=e&&e.name==='NotAllowedError'?'denied':'unsupported';toast(e&&e.name==='NotAllowedError'?'Permiso de cámara denegado.':'No se pudo acceder a la cámara.','err')}camPermPaint()}

/* --- comprobante: imagen y WhatsApp --- */
function ticketText(v){const c=S.cfg;return[(c.nombre||'Monte Growshop'),'Comprobante interno X N.º '+nroComp(v),fdt(v.fecha),'',...(v.items||[]).map(i=>i.cant+' x '+i.nombre+' — '+money(i.precio*i.cant)),'',(v.recargo?'Recargo: '+money(v.recargo)+'\n':'')+'TOTAL: '+money(v.total),'Pago: '+((MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n),'¡Gracias por tu compra!'].join('\n')}
function loadImg(src){return new Promise(r=>{if(!src)return r(null);const i=new Image();i.onload=()=>r(i);i.onerror=()=>r(null);i.src=src})}
async function ticketBlob(v){const c=S.cfg,W=600,P=36,logo=await loadImg(c.logo),items=v.items||[],lh=30;
  const H=P*2+(logo?110:0)+200+items.length*lh*1.6+190;const cv=document.createElement('canvas');cv.width=W;cv.height=H;const x=cv.getContext('2d');
  x.fillStyle='#ffffff';x.fillRect(0,0,W,H);x.fillStyle='#0f4b34';x.fillRect(0,0,W,10);x.fillStyle='#b0841a';x.fillRect(0,10,W,3);let y=P+14;
  if(logo){const s=Math.min(96/logo.height,220/logo.width);x.drawImage(logo,(W-logo.width*s)/2,y,logo.width*s,logo.height*s);y+=logo.height*s+14}
  x.textAlign='center';x.fillStyle='#12241a';x.font='700 28px Inter, Arial, sans-serif';x.fillText(c.nombre||'Monte Growshop',W/2,y+24);y+=40;
  x.font='15px Inter, Arial, sans-serif';x.fillStyle='#56695d';[c.cuit?'CUIT '+c.cuit:'',c.direccion||''].filter(Boolean).forEach(t=>{x.fillText(t,W/2,y+8);y+=22});
  x.font='600 15px Inter, Arial, sans-serif';x.fillStyle='#7a5a0c';x.fillText('COMPROBANTE INTERNO X · N.º '+nroComp(v),W/2,y+14);y+=24;x.fillStyle='#56695d';x.font='14px Inter, Arial, sans-serif';x.fillText(fdt(v.fecha)+' · No válido como factura',W/2,y+10);y+=30;
  x.strokeStyle='#d3e0d3';x.setLineDash([6,5]);x.beginPath();x.moveTo(P,y);x.lineTo(W-P,y);x.stroke();x.setLineDash([]);y+=26;
  x.font='16px Inter, Arial, sans-serif';items.forEach(i=>{x.textAlign='left';x.fillStyle='#12241a';let n=i.cant+' × '+i.nombre;while(x.measureText(n).width>W-2*P-140&&n.length>8)n=n.slice(0,-2);if(n!==i.cant+' × '+i.nombre)n+='…';x.fillText(n,P,y);x.textAlign='right';x.fillText(money(i.precio*i.cant),W-P,y);y+=lh*1.6});
  x.strokeStyle='#d3e0d3';x.setLineDash([6,5]);x.beginPath();x.moveTo(P,y-12);x.lineTo(W-P,y-12);x.stroke();x.setLineDash([]);y+=14;
  if(v.recargo){x.textAlign='left';x.fillStyle='#56695d';x.fillText('Recargo '+v.recargoPct+'%',P,y);x.textAlign='right';x.fillText(money(v.recargo),W-P,y);y+=30}
  x.font='700 30px Inter, Arial, sans-serif';x.fillStyle='#0f4b34';x.textAlign='left';x.fillText('TOTAL',P,y+10);x.textAlign='right';x.fillText(money(v.total),W-P,y+10);y+=48;
  x.font='15px Inter, Arial, sans-serif';x.fillStyle='#56695d';x.textAlign='center';x.fillText('Pago: '+((MEDIOS.find(m=>m.id===v.medio)||{n:v.medio}).n)+' · ¡Gracias por tu compra!',W/2,y);
  return new Promise(r=>cv.toBlob(r,'image/png'))}
const _verComp=verComprobante;
verComprobante=function(v){S.lastTicket=v;_verComp(v);const m=$('#modal .modal');if(!m)return;
  const ex=document.createElement('div');ex.className='actions';ex.innerHTML=`<button class="btn" data-a="shareTicket">Compartir imagen</button><a class="btn" href="https://wa.me/?text=${encodeURIComponent(ticketText(v))}" target="_blank" rel="noopener">Enviar por WhatsApp</a>`;m.appendChild(ex);
  if(S.justSold){S.justSold=false;const ok=document.createElement('div');ok.className='okmark';ok.innerHTML='<span aria-hidden="true">✓</span> Venta registrada';m.prepend(ok)}};

/* --- panel: comparación con el período anterior --- */
function prevRange(){const[s,e]=range(),p=S.per;if(p.tipo==='mes')return[new Date(s.getFullYear(),s.getMonth()-1,1),s];if(p.tipo==='anio')return[new Date(s.getFullYear()-1,0,1),s];return[new Date(s-(e-s)),s]}
function totalesEn(a,b){const inR=x=>{const t=new Date(x.fecha);return t>=a&&t<b};return{v:ventasOk().filter(inR).reduce((t,x)=>t+(+x.total||0),0),n:ventasOk().filter(inR).length,c:S.d.compras.filter(inR).reduce((t,x)=>t+(+x.total||0),0),g:S.d.gastos.filter(inR).reduce((t,x)=>t+(+x.monto||0),0)}}
const PREVL={dia:'día anterior',semana:'semana anterior',mes:'mes anterior',anio:'año anterior',rango:'período anterior'};
function varPct(cur,prev,inv){if(!prev&&!cur)return'';if(!prev)return'';const p=(cur-prev)/prev*100,good=inv?p<=0:p>=0;return`<span class="var ${good?'up':'down'}" title="vs. ${PREVL[S.per.tipo]}">${p>=0?'▲':'▼'} ${Math.abs(p).toFixed(0)}%</span>`}
function spark(kind,color){const B=buckets();if(B.length<2)return'';const vals=B.map(b=>{const t=totalesEn(b.s,b.e);return kind==='v'?t.v:kind==='c'?t.c:t.g});const mx=Math.max(...vals);if(!mx)return'';
  const W=110,Hh=28,pts=vals.map((v,i)=>[(i/(vals.length-1))*W,Hh-2-(v/mx)*(Hh-6)]);const l=pts[pts.length-1];
  return`<svg class="spark" viewBox="0 0 ${W} ${Hh}" width="${W}" height="${Hh}" aria-hidden="true"><polyline points="${pts.map(p=>p[0].toFixed(1)+','+p[1].toFixed(1)).join(' ')}" fill="none" stroke="${color}" stroke-width="1.6" stroke-linejoin="round"/><circle cx="${l[0].toFixed(1)}" cy="${l[1].toFixed(1)}" r="2.4" fill="${color}"/></svg>`}
function hoyVsAyer(){const hoy=sod(new Date()),a=totalesEn(hoy,addDays(hoy,1)),b=totalesEn(addDays(hoy,-1),hoy);
  return`<div class="today"><span><b>Hoy:</b> ${money(a.v)} en ${a.n} venta(s)</span><span class="muted">Ayer: ${money(b.v)}</span>${varPct(a.v,b.v)}</div>`}

/* --- apariencia: tema, logo, tablas como tarjetas --- */
function applyTheme(){let t='auto';try{t=localStorage.getItem('mg-theme')||'auto'}catch(e){}const r=document.documentElement;
  if(t==='light'||t==='dark'){r.setAttribute('data-theme',t);S._themeSet=true}else if(S._themeSet){r.removeAttribute('data-theme');S._themeSet=false}}
const themePref=()=>{try{return localStorage.getItem('mg-theme')||'auto'}catch(e){return'auto'}};
const brandMark=()=>S.cfg.logo&&String(S.cfg.logo).startsWith('data:image/')?`<img class="brand-logo" src="${S.cfg.logo}" alt="">`:LEAF;
function cardify(){if(!matchMedia('(max-width:600px)').matches)return;document.querySelectorAll('#main .tw table').forEach(t=>{const hs=[...t.querySelectorAll('thead th')].map(th=>th.textContent.trim());t.querySelectorAll('tbody tr').forEach(tr=>{[...tr.children].forEach((td,i)=>{if(!td.hasAttribute('data-label'))td.setAttribute('data-label',td.classList.contains('empty')?'':hs[i]||'')})})})}
try{let cT=null;new MutationObserver(()=>{clearTimeout(cT);cT=setTimeout(cardify,30)}).observe($('#main'),{childList:true,subtree:true})}catch(e){}
addEventListener('resize',()=>{clearTimeout(S._cfT);S._cfT=setTimeout(cardify,200)});
applyTheme();

/* ================= eventos ================= */
const A={
 pfEx:b=>{const f=pfState();if(b.checked)delete f.excl[b.dataset.id];else f.excl[b.dataset.id]=1;const el=$('#pfPrev');if(el)el.innerHTML=pfPrev()},
 pfDo:()=>run(async()=>{const f=pfState(),ps=pfProds().filter(p=>!f.excl[p.id]),items=[];
   for(const p of ps){const patch={},it={id:p.id,codigo:p.codigo,nombre:prodName(p)};if(pfCampo('precio')){const n=pfCalc(p.precio);if(n!==(+p.precio||0)){patch.precio=n;patch.pendientePrecio=!(n>0);it.precio=[+p.precio||0,n]}}if(pfCampo('costo')){const n=pfCalc(p.costo);if(n!==(+p.costo||0)){patch.costo=n;it.costo=[+p.costo||0,n]}}
     if(Object.keys(patch).length){await upd('productos',p.id,patch);items.push(it)}}
   if(items.length)await add('precios',{fecha:now(),usuario:userName(),criterio:pfCriterio(),tipo:f.tipo,valor:toNum(f.valor),campo:f.campo,redondeo:+f.redondeo||0,items:items.slice(0,1500)});
   await act('stock','Precios actualizados ('+items.length+' producto/s): '+pfCriterio());f.valor='';f.excl={};closeModal();render();toast(items.length?'Precios actualizados en '+items.length+' producto(s).':'Ningún precio cambió.')}),
 pfUndo:b=>run(async()=>{const x=S.d.precios.find(y=>y.id===b.dataset.id);if(!x)return;let n=0;
   for(const it of x.items||[]){const p=S.d.productos.find(q=>q.id===it.id);if(!p)continue;const patch={};if(it.precio&&+p.precio===it.precio[1]){patch.precio=it.precio[0];patch.pendientePrecio=!(it.precio[0]>0)}if(it.costo&&+p.costo===it.costo[1])patch.costo=it.costo[0];if(Object.keys(patch).length){await upd('productos',p.id,patch);n++}}
   await upd('precios',x.id,{deshecho:true,deshechoFecha:now()});await act('stock','Cambio de precios deshecho ('+n+' producto/s): '+x.criterio);toast('Se restauraron '+n+' producto(s).')}),
 cartMinus:b=>{const c=S.cart[+b.dataset.i];if(!c)return;if(c.cant>1)c.cant--;else S.cart.splice(+b.dataset.i,1);drawCart()},
 cartPlus:b=>{const c=S.cart[+b.dataset.i];if(c)A.cartAdd({dataset:{id:c.id}})},
 cierreVer:b=>{const x=S.d.cierres.find(y=>y.id===b.dataset.id);if(x)cierreModal(x)},
 camPermReq:()=>camPermRequest(),
 shareTicket:async()=>{const v=S.lastTicket;if(!v)return;try{const blob=await ticketBlob(v),name='comprobante-'+nroComp(v)+'.png';let file=null;try{file=new File([blob],name,{type:'image/png'})}catch(e){}
   if(file&&navigator.canShare&&navigator.canShare({files:[file]})){try{await navigator.share({files:[file],title:'Comprobante '+nroComp(v)});return}catch(e){if(e&&e.name==='AbortError')return}}
   if(await saveFile(blob,name))toast('Imagen del comprobante descargada.')}catch(e){toast('No se pudo generar la imagen.','err')}},
 pImgDel:b=>run(async()=>{const id=b.dataset.id;await setImg(id,null);toast('Imagen quitada.');setTimeout(()=>editModal(id),200)}),
 logoDel:()=>run(async()=>{const c={...S.cfg};delete c.logo;S.cfg=c;await DB.doc('config/negocio').set(c);toast('Logo quitado.');render()}),
 stkQty:b=>stkQtyModal(b.dataset.id),
 stkDel:b=>stkDelModal(b.dataset.id),
 solSend:()=>run(async()=>{const p=S.solPend;if(!p)return;await add('solicitudes',{...p,estado:'pendiente',fecha:now(),usuario:userName()});await act('stock','Pedido a gerencia: '+(SOL_T[p.tipo]||p.tipo)+' · '+solDesc(p));solDone(p);S.solPend=null;closeModal();toast('Pedido enviado. Gerencia lo ve en sus alertas.');render()}),
 solOk:b=>run(async()=>{const x=S.d.solicitudes.find(y=>y.id===b.dataset.id);if(!x||x.estado!=='pendiente')return;await applySol(x);await upd('solicitudes',x.id,{estado:'aprobada',resuelto:{fecha:now(),usuario:userName(),modo:'aprobación'}});toast('Pedido aprobado y aplicado.')}),
 solNo:b=>run(async()=>{const x=S.d.solicitudes.find(y=>y.id===b.dataset.id);if(!x||x.estado!=='pendiente')return;await upd('solicitudes',x.id,{estado:'rechazada',resuelto:{fecha:now(),usuario:userName(),modo:'aprobación'}});await act('stock','Pedido rechazado: '+(SOL_T[x.tipo]||x.tipo)+' · '+solDesc(x));toast('Pedido rechazado.')}),
 solVer:b=>{const x=S.d.solicitudes.find(y=>y.id===b.dataset.id);if(!x)return;modal(`<div class="card-h"><h2>${h(SOL_T[x.tipo]||x.tipo)}</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="small muted">Pidió ${h(x.usuario||'')} · ${fdt(x.fecha)}</p>${table([{n:'Código'},{n:'Producto'},{n:'Cant.',r:1}],(x.items||[]).map(i=>`<tr><td class="mono small">${h(i.barras)}</td><td>${i.nuevo?`<span class="pill p-gold">Nuevo</span> ${h(i.data.nombre)}${i.data.variante?' · '+h(i.data.variante):''}<br><small class="muted">${h(i.data.catNueva?i.data.catNueva.n+' (nueva)':catName(i.data.cat))} · precio ${i.data.precio?money(i.data.precio):'sin cargar'}</small>`:h(i.nombre)}</td><td class="num">${i.cant}</td></tr>`),'')}`)},
 camStart:()=>S.camOn?camStop():camStart(),
 scanAsk:b=>{S.scanAsk=b.checked},
 loteEdit:b=>{const it=S.lote[+b.dataset.i];if(it)newScanModal(it.barras,+b.dataset.i)},
 loteDel:b=>{S.lote.splice(+b.dataset.i,1);saveLote();render()},
 loteClearAsk:()=>modal(`<h2>Vaciar lote</h2><p>Se quitan los ${S.lote.length} producto(s) escaneados. No se carga nada al stock.</p><div class="actions"><button class="btn danger" data-a="loteClear">Vaciar</button><button class="btn" data-a="closeModal">Volver</button></div>`),
 loteClear:()=>{S.lote=[];saveLote();closeModal();render()},
 loteOk:()=>{if(!S.lote.length)return;if(isGer())return run(async()=>{const r=await applyLote(S.lote,userName());S.lote=[];saveLote();render();toast('Stock cargado: '+r.units+' unidad(es)'+(r.nNew?', '+r.nNew+' producto(s) nuevo(s)':'')+'.')});confirmModal('Confirmar carga del lote',{tipo:'lote',items:JSON.parse(JSON.stringify(S.lote))})},
 nav:b=>{if(S.camOn&&b.dataset.v!=='escaner')camStop(true);S.view=b.dataset.v;if(b.dataset.t)S.tab[b.dataset.v]=b.dataset.t;closeModal();render();window.scrollTo(0,0)},
 logout:()=>{if(S.camOn)camStop(true);S.role=null;S.cart=[];S.cItems=[];S.colOpen=false;S.tab={productos:'catalogo',compras:'ordenes',bancos:'movimientos',md:'cats'};render()},
 loginCom:()=>{S.role='com';S.view='ventas';render()},
 tab:b=>{S.tab[b.dataset.k]=b.dataset.v;render()},
 toggle:b=>{S.open[b.dataset.v]=!S.open[b.dataset.v];render()},
 perTipo:b=>{const[s0,e0]=range(),v=b.dataset.v;if(v==='rango'&&S.per.tipo!=='rango'){S.per.desde=s0;S.per.hasta=addDays(e0,-1)}if(v!=='rango'&&S.per.tipo==='rango')S.per.ref=s0;S.per.tipo=v;render()},
 perMove:b=>{const d=+b.dataset.v,p=S.per,r=new Date(p.ref);if(p.tipo==='dia')p.ref=addDays(r,d);else if(p.tipo==='semana')p.ref=addDays(r,7*d);else if(p.tipo==='anio')p.ref=new Date(r.getFullYear()+d,r.getMonth(),Math.min(r.getDate(),28));else p.ref=new Date(r.getFullYear(),r.getMonth()+d,1);render()},
 closeModal:()=>closeModal(),
 syncModal:()=>{const i=SY.info();modal(`<div class="card-h"><h2>Sincronización</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <div class="totals"><div><span>Estado</span><span><span class="sdot ${syncCls(i)}"></span> ${h(syncText(i))}</span></div>${i.linked?`<div><span>Cuenta</span><span>${h(i.email)}</span></div><div><span>Último respaldo diario</span><span>${i.lastBackup?i.lastBackup.split('-').reverse().join('/'):'—'}</span></div>`:''}<div><span>Punto de venta de este dispositivo</span><span class="mono">${pad(myPV(),4)}</span></div></div>
   ${i.msg?`<p class="small muted">${h(i.msg)}</p>`:''}
   <p class="small muted">Los datos se guardan primero en este dispositivo. Con conexión, se sincronizan con Google Drive cada 20 segundos y después de cada cambio.</p>
   <div class="actions">${i.linked?`<button class="btn pri" data-a="syncNow">Sincronizar ahora</button>${i.status==='auth'?'<button class="btn gold" data-a="syncReconnect">Reconectar</button>':''}`:(i.clientId?'<button class="btn gold" data-a="syncLink">Vincular Google Drive</button>':'')}${isGer()?'<button class="btn" data-a="nav" data-v="config">Configuración</button>':''}</div>`)},
 syncNow:async()=>{await SY.syncNow();const i=SY.info();toast(i.status==='ok'?'Sincronizado.':i.msg||syncText(i),i.status==='ok'?'':'err');refreshSyncUI()},
 syncLink:async b=>{if(b)b.disabled=true;try{await SY.link();closeModal();toast('Google Drive vinculado: '+SY.info().email);schedule()}catch(e){toast(e.message||'No se pudo vincular.','err')}finally{if(b)b.disabled=false;refreshSyncUI()}},
 syncReconnect:async()=>{try{await SY.reconnect();toast('Google Drive reconectado.')}catch(e){toast(e.message||'No se pudo reconectar.','err')}refreshSyncUI()},
 syncUnlinkAsk:()=>modal(`<h2>Desvincular Google Drive</h2><p>Este dispositivo deja de sincronizar y de hacer respaldos. Los datos quedan guardados acá y en Drive. Podés volver a vincularlo cuando quieras.</p><div class="actions"><button class="btn danger" data-a="syncUnlink">Desvincular</button><button class="btn" data-a="closeModal">Volver</button></div>`),
 syncUnlink:()=>{SY.unlink();closeModal();toast('Google Drive desvinculado en este dispositivo.');schedule()},
 backupNow:async()=>{await SY.backupNow();const i=SY.info();toast(i.status==='ok'?'Respaldo guardado en Drive.':i.msg||'No se pudo respaldar.',i.status==='ok'?'':'err');refreshSyncUI()},
 driveList:async()=>{modal('<h2>Respaldos en Google Drive</h2><p class="muted">Cargando…</p>');
   try{const fs=await SY.listBackups();S.bk=fs;
    modal(`<div class="card-h"><h2>Respaldos en Google Drive</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div><p class="small muted">Carpeta «Monte Growshop/Respaldos». Los diarios se guardan 90 días; los Excel mensuales no se borran.</p>
     ${table([{n:'Archivo'},{n:'Creado'},{n:'Tamaño',r:1},{n:''}],fs.map((f,k)=>`<tr><td class="small mono">${h(f.name)}</td><td class="small">${fdt(f.createdTime)}</td><td class="num small">${f.size?(f.size/1024).toFixed(0)+' KB':''}</td><td><div class="actions">${/\.json(\.gz)?$/.test(f.name)?`<button class="btn sm" data-a="driveRestoreAsk" data-i="${k}">Restaurar</button>`:''}<a class="btn sm" href="https://drive.google.com/file/d/${h(f.id)}/view" target="_blank" rel="noopener">Abrir</a></div></td></tr>`),'Todavía no hay respaldos.')}`)}
   catch(e){modal(`<h2>Respaldos en Google Drive</h2><p style="color:var(--danger)">${h(e.code==='auth'?'La sesión de Google venció. Reconectá Drive y probá de nuevo.':e.message)}</p><div class="actions"><button class="btn" data-a="closeModal">Cerrar</button></div>`)}},
 driveRestoreAsk:b=>{const f=S.bk[+b.dataset.i];modal(`<h2>Restaurar respaldo</h2><p>Se reemplazan <b>todos</b> los datos por los de <span class="mono">${h(f.name)}</span>. El cambio llega a todos los dispositivos vinculados. Lo cargado después de ese respaldo se pierde.</p><p class="small muted">Antes de restaurar se descarga una copia de los datos actuales.</p><div class="actions"><button class="btn danger" data-a="driveRestore" data-i="${b.dataset.i}">Restaurar</button><button class="btn" data-a="closeModal">Volver</button></div>`)},
 driveRestore:b=>run(async()=>{const f=S.bk[+b.dataset.i];downloadBlob(new Blob([ST.exportJSON()],{type:'application/json'}),'monte-growshop-antes-de-restaurar-'+inD(new Date())+'.json');
   const data=await SY.readBackup(f.id);await SY.restore(data);closeModal();toast('Respaldo restaurado.');S.role&&render()}),
 dlJson:()=>{downloadBlob(new Blob([ST.exportJSON()],{type:'application/json'}),'monte-growshop-datos-'+inD(new Date())+'.json');toast('Copia descargada.')},
 impMerge:()=>{const d=S.imp;if(!d)return;ST.merge(d);const keys=[];for(const c in d.colls)for(const id in d.colls[c])keys.push(c+'/'+id);SY.markAllDirty(keys);S.imp=null;closeModal();toast('Datos importados.')},
 impReplace:()=>run(async()=>{const d=S.imp;if(!d)return;downloadBlob(new Blob([ST.exportJSON()],{type:'application/json'}),'monte-growshop-antes-de-importar-'+inD(new Date())+'.json');await SY.restore(d);S.imp=null;closeModal();toast('Datos reemplazados.')}),
 installApp:async()=>{if(!bip)return A.installHelp();bip.prompt();try{await bip.userChoice}catch(e){}bip=null;refreshSyncUI()},
 installHelp:()=>modal(`<div class="card-h"><h2>Instalar la app</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   ${isIOS?`<ol class="steps"><li>Abrí esta página en <b>Safari</b>.</li><li>Tocá el botón <b>Compartir</b> (cuadrado con flecha).</li><li>Elegí <b>Agregar a pantalla de inicio</b> y confirmá.</li></ol>`
   :`<ol class="steps"><li><b>Android (Chrome):</b> menú ⋮ → <b>Instalar app</b> o <b>Agregar a pantalla principal</b>.</li><li><b>Computadora (Chrome o Edge):</b> ícono de instalar en la barra de direcciones, o menú → <b>Instalar Monte Growshop</b>.</li></ol>`}
   <p class="small muted">Una vez instalada, abrila desde el ícono. Vinculá Google Drive en cada dispositivo con la misma cuenta.</p>`),

 cartAdd:b=>{const p=S.d.productos.find(x=>x.id===b.dataset.id);if(!p)return;const c=S.cart.find(x=>x.id===p.id);if(c){if(c.cant+1>(+p.stock||0)){toast('No hay más stock de '+prodName(p)+'.','err');return}c.cant++}else S.cart.push({id:p.id,codigo:p.codigo,nombre:prodName(p),cat:p.cat,cant:1,precio:+p.precio||0,costo:+p.costo||0});drawCart()},
 cartDel:b=>{S.cart.splice(+b.dataset.i,1);drawCart()},
 vConfirmar:()=>confirmarVenta(),
 vVer:b=>{const v=S.d.ventas.find(x=>x.id===b.dataset.id);if(v)verComprobante(v)},
 vAnular:b=>{const v=S.d.ventas.find(x=>x.id===b.dataset.id);if(!v)return;modal(`<h2>Anular comprobante ${nroComp(v)}</h2><p>Se devuelve el stock de ${(v.items||[]).length} producto(s) y se registra un egreso de ${money(v.total)} en la cuenta. La venta queda visible como anulada.</p><div class="actions"><button class="btn danger" data-a="vAnularOk" data-id="${v.id}">Anular venta</button><button class="btn" data-a="closeModal">Volver</button></div>`)},
 vAnularOk:b=>anularVenta(b.dataset.id),
 copyTicket:()=>{const t=$('#ticket').innerText;try{navigator.clipboard.writeText(t).then(()=>toast('Texto copiado.'),()=>sel())}catch{sel()}function sel(){const r=document.createRange();r.selectNodeContents($('#ticket'));const s=getSelection();s.removeAllRanges();s.addRange(r);toast('Texto seleccionado. Copialo con Ctrl+C.')}},
 cAdd:b=>{const p=S.d.productos.find(x=>x.id===b.dataset.id);if(!p)return;const c=S.cItems.find(x=>x.id===p.id);if(c)c.cant++;else S.cItems.push({id:p.id,codigo:p.codigo,nombre:prodName(p),cat:p.cat,cant:1,costo:+p.costo||0});drawCItems()},
 cDel:b=>{S.cItems.splice(+b.dataset.i,1);drawCItems()},
 cConfirmar:()=>confirmarCompra(),
 cRecibir:b=>recibirModal(b.dataset.id),
 cVer:b=>verCompra(b.dataset.id),
 provEdit:b=>provModal(b.dataset.id),
 pEdit:b=>editModal(b.dataset.id),
 pAjuste:b=>ajusteModal(b.dataset.id),
 pHist:b=>histModal(b.dataset.id),
 repBase:b=>{S.repBase=b.dataset.v;render()},
 verEj:b=>{S.verEj=b.checked;render()},
 codeAuto:()=>{S.codeManual=false;S.codeVal='';updAlta()},
 catNew:()=>modal(`<div class="card-h"><h2>Nueva categoría</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <form class="form" data-form="catNew"><div class="row"><label class="f" for="ncId">Prefijo (3 letras) *<input type="text" id="ncId" name="id" maxlength="3" required pattern="[A-Za-z]{3}" style="font-family:var(--mono);text-transform:uppercase" placeholder="Ej.: SEM"></label>
   <label class="f" for="ncNom">Nombre *<input type="text" id="ncNom" name="nombre" maxlength="40" required placeholder="Ej.: Semillas"></label></div>
   <p class="small muted">El prefijo no se puede cambiar después: forma el código de cada producto (<span class="code">SEM-001-01</span>).</p>
   <div class="actions"><button class="btn pri" type="submit">Crear categoría</button></div></form>`),
 catDel:b=>run(async()=>{const id=b.dataset.id;if(S.d.productos.some(p=>p.cat===id)){toast('La categoría tiene productos.','err');return}
   await saveCfg({catsExtra:(S.cfg.catsExtra||[]).filter(c=>c.id!==id)});if(S.altaCat===id)S.altaCat='ILU';await act('stock','Categoría '+id+' eliminada');toast('Categoría eliminada.')}),
 famNew:b=>{const cat=b.dataset.cat||S.altaCat||'ILU';modal(`<div class="card-h"><h2>Nueva familia</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <form class="form" data-form="famNew"><label class="f" for="nfCat">Categoría<select id="nfCat" name="cat">${allCats().map(c=>`<option value="${c.id}" ${c.id===cat?'selected':''}>${c.id} · ${h(catName(c.id))}</option>`).join('')}</select></label>
   <label class="f" for="nfNom">Nombre de la familia *<input type="text" id="nfNom" name="nombre" maxlength="60" required placeholder="Ej.: Maceta de tela"></label>
   <p class="small muted">La familia agrupa las variantes de un mismo producto (por ejemplo, 10 L, 20 L y 40 L). Después de crearla, cargás sus variantes en el formulario.</p>
   <div class="actions"><button class="btn pri" type="submit">Crear familia</button></div></form>`)},
 famUse:b=>{S.altaCat=b.dataset.cat;S.famSel=String(b.dataset.fam);S.codeManual=false;render();const v=$('#aVar');if(v)v.focus();toast('Familia seleccionada: cargá la variante.')},
 famDel:b=>run(async()=>{const cat=b.dataset.cat,fam=b.dataset.fam;if(famProds(cat,fam).length){toast('La familia tiene productos.','err');return}
   const fe={...(S.cfg.famExtra||{})};fe[cat]={...fe[cat]};delete fe[cat][fam];await saveCfg({famExtra:fe});if(S.famSel==fam)S.famSel='nueva';toast('Familia eliminada.')}),
 provNew:()=>modal(`<div class="card-h"><h2>Nuevo proveedor</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <form class="form" data-form="provModal"><label class="f">Nombre o razón social *<input type="text" name="nombre" required></label>
   <div class="row"><label class="f">Persona de contacto *<input type="text" name="contacto" required></label><label class="f">Teléfono *<input type="tel" name="telefono" required></label></div>
   <div class="row"><label class="f">CUIT<input type="text" name="cuit" placeholder="30-12345678-9"></label><label class="f">Email<input type="email" name="email"></label></div>
   <label class="f">Dirección<input type="text" name="direccion"></label>
   <div class="actions"><button class="btn pri" type="submit">Guardar proveedor</button></div></form>`),
 catRen:b=>{const id=b.dataset.id;modal(`<div class="card-h"><h2>Renombrar categoría <span class="code">${id}</span></h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <form class="form" data-form="catRen" data-id="${id}"><label class="f" for="catNom">Nombre<input type="text" id="catNom" name="nombre" maxlength="40" value="${h(catName(id))}" required></label>
   <p class="small muted">El prefijo <span class="code">${id}</span> y los códigos de los productos no cambian. Nombre original: ${h(catDefault(id))}.</p>
   <div class="actions"><button class="btn pri" type="submit">Guardar nombre</button>${catName(id)!==catDefault(id)?'<button class="btn" type="button" data-a="catReset" data-id="'+id+'">Volver al original</button>':''}</div></form>`)},
 catReset:b=>run(async()=>{const m={...(S.cfg.catNames||{})};delete m[b.dataset.id];await saveCfg({catNames:m});closeModal();toast('Categoría con su nombre original.')}),
 famRen:b=>{const cat=b.dataset.cat,fam=+b.dataset.fam;if(!fam)return;const f=familias(cat).find(x=>x[0]==fam);if(!f)return;const vs=S.d.productos.filter(p=>{const c=parseCode(p.codigo);return c&&c.cat===cat&&c.fam===fam});
   modal(`<div class="card-h"><h2>Renombrar familia <span class="code">${cat}-${pad(fam,3)}</span></h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
   <form class="form" data-form="famRen" data-cat="${cat}" data-fam="${fam}"><label class="f" for="famNom">Nombre de la familia<input type="text" id="famNom" name="nombre" maxlength="60" value="${h(f[1])}" required></label>
   <p class="small muted">Se actualiza el nombre de ${vs.length} producto(s): ${vs.map(p=>h(p.codigo+(p.variante?' ('+p.variante+')':''))).join(', ')}. Las variantes y los códigos no cambian.</p>
   <div class="actions"><button class="btn pri" type="submit">Guardar nombre</button></div></form>`)},
 colMenu:()=>{S.colOpen=!S.colOpen;render()},
 colToggle:b=>{const k=b.dataset.k;S.hide=b.checked?S.hide.filter(x=>x!==k):[...S.hide,k];saveHide();render()},
 chqOpen:b=>chqModal(b.dataset.id),
 chqAplicar:b=>run(async()=>{const c=S.d.chequeos.find(x=>x.id===b.dataset.id),p=c&&S.d.productos.find(x=>x.id===c.producto);if(!c||!p){toast('El producto ya no existe.','err');return}
   const ns=Math.max(0,(+p.stock||0)+(+c.diferencia||0)),dif=ns-(+p.stock||0);
   if(dif){await upd('productos',p.id,{stock:ns});await add('movimientos',{fecha:now(),producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'ajuste',cantidad:dif,saldo:ns,ref:'Chequeo de '+(c.usuario||'')+' · '+fdate(c.fecha),usuario:userName()})}
   await upd('chequeos',c.id,{estado:'ajustado',resuelto:{fecha:now(),usuario:userName()}});await act('stock','Ajuste por chequeo de '+p.codigo+' ('+(dif>0?'+':'')+dif+')');toast('Ajuste aplicado. Stock: '+ns+'.')}),
 chqDescartar:b=>run(async()=>{await upd('chequeos',b.dataset.id,{estado:'descartado',resuelto:{fecha:now(),usuario:userName()}});toast('Chequeo descartado.')}),
 npOpen:()=>npModal(),
 concToggle:b=>run(async()=>{await upd('fondos',b.dataset.id,{conciliado:b.checked,conciliadoFecha:b.checked?now():null})}),
 concAll:b=>run(async()=>{for(const f of S.d.fondos.filter(f=>f.cuenta===b.dataset.id&&inPer(f.fecha)&&!f.conciliado))await upd('fondos',f.id,{conciliado:true,conciliadoFecha:now()});await act('gasto','Conciliación de '+((S.d.cuentas.find(c=>c.id===b.dataset.id)||{}).nombre||'cuenta')+' · '+perLabel());toast('Movimientos conciliados.')}),
 gDel:b=>{const g=S.d.gastos.find(x=>x.id===b.dataset.id);if(!g)return;modal(`<h2>Eliminar gasto</h2><p>${h(g.categoria)} · ${money(g.monto)} del ${fdate(g.fecha)}. También se elimina el egreso de la cuenta.</p><div class="actions"><button class="btn danger" data-a="gDelOk" data-id="${g.id}">Eliminar</button><button class="btn" data-a="closeModal">Volver</button></div>`)},
 gDelOk:b=>run(async()=>{const id=b.dataset.id;for(const f of S.d.fondos.filter(f=>f.origen==='gasto'&&f.ref===id))await del('fondos',f.id);await del('gastos',id);closeModal();toast('Gasto eliminado.')}),
 xExport:async()=>{if(await saveXlsx(buildWB(),'monte-growshop-'+inD(new Date())+'.xlsx'))toast('Archivo exportado.')},
 xPlantilla:async()=>{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Código','Nombre','Variante','Categoría','Descripción','Precio venta','Costo referencia','Stock','Stock mínimo','Activo'],['','Maceta soplada negra','10 L','Macetas','Polietileno, con drenaje',4500,2600,20,5,'Sí']]),'Productos');
   XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Categoría','Prefijo']].concat(allCats().map(c=>[catName(c.id),c.id]))),'Categorías');await saveXlsx(wb,'plantilla-productos.xlsx')},
 xApply:()=>applyImport(),
 backup:()=>run(async()=>{const ym=inD(new Date()).slice(0,7),archivo='respaldo-monte-growshop-'+ym+'.xlsx';if(await saveXlsx(buildWB(),archivo)){await add('respaldos',{fecha:now(),periodo:ym,archivo,usuario:userName(),destino:'Descarga .xlsx'});await act('stock','Excel completo descargado');toast('Excel descargado.')}}),
 delEjemplo:()=>modal(`<h2>Borrar datos de ejemplo</h2><p>Se eliminan productos, ventas, compras, proveedores, gastos y movimientos marcados como ejemplo. Las cuentas y la configuración se conservan.</p><div class="actions"><button class="btn danger" data-a="delEjemploOk">Borrar</button><button class="btn" data-a="closeModal">Volver</button></div>`),
 delEjemploOk:()=>run(async()=>{for(const c of COLS)for(const x of S.d[c].filter(x=>x.ejemplo))await del(c,x.id);closeModal();toast('Datos de ejemplo borrados.')})
};
document.addEventListener('click',e=>{const b=e.target.closest('[data-a]');if(!b)return;const f=A[b.dataset.a];if(!f)return;if(b.type!=='checkbox')e.preventDefault();f(b,e)});
const I={
 pf:e=>{pfState()[e.dataset.k]=e.value;render()},
 pfv:e=>{pfState().valor=e.value;const el=$('#pfPrev');if(el)el.innerHTML=pfPrev()},
 arq:e=>{const k=e.dataset.d;(S.arq=S.arq||{})[k]=e.value===''?'':Math.max(0,toNum(e.value));if(k!=='mon'){const t=$('#denT'+k);if(t)t.textContent=S.arq[k]?money(+k*S.arq[k]):''}const b=$('#arqBox');if(b)b.innerHTML=arqBox(cajaResumen())},
 theme:e=>{try{localStorage.setItem('mg-theme',e.value)}catch(x){}applyTheme();floraSoon();setTimeout(render,60)},
 nsCat:e=>{const nw=e.value==='__nueva',box=$('#nsCatNew');if(box)box.hidden=!nw;const fs=$('#nsFam');if(fs)fs.innerHTML=nw?famOptsScan('','nueva'):famOptsScan(e.value,'nueva')},
 nsFam:e=>{const f=familias($('#nsCat').value).find(x=>x[0]==e.value),n=$('#nsNom');if(f&&n)n.value=f[1]},
 loteQty:e=>{const it=S.lote[+e.dataset.i];if(!it)return;it.cant=Math.max(1,Math.floor(toNum(e.value))||1);saveLote();const s=$('#loteSum');if(s)s.textContent=S.lote.length+' producto(s) · '+S.lote.reduce((a,i)=>a+(+i.cant||0),0)+' unidad(es)'},
 vBuscar:e=>searchSale(e.value),cBuscar:e=>searchCompra(e.value),
 vProv:e=>{S.vProv=e.value;searchSale(($('#vBuscar')||{}).value||'')},
 npCat:e=>{const fs=familias(e.value);$('#npFam').innerHTML=`<option value="nueva">Producto nuevo (familia nueva)</option>`+fs.map(([n,nm])=>`<option value="${n}">${pad(n,3)} · ${h(nm)} (nueva variante)</option>`).join('');npCode()},
 npFam:e=>{const f=familias($('#npCat').value).find(x=>x[0]==e.value);$('#npNom').value=f?f[1]:'';npCode()},
 cartQty:e=>{const c=S.cart[+e.dataset.i];if(!c)return;const p=S.d.productos.find(x=>x.id===c.id)||{};let n=Math.max(1,Math.floor(+e.value||1));if(n>(+p.stock||0)){n=+p.stock||1;toast('Stock disponible: '+(+p.stock||0),'err');e.value=n}c.cant=n;clearTimeout(I._t);I._t=setTimeout(()=>{const pos=e.dataset.i;drawCart();const x=document.querySelector(`[data-in="cartQty"][data-i="${pos}"]`);if(x){x.focus();x.select()}},500);drawTot()},
 vMedio:()=>drawTot(),
 cQty:e=>{const c=S.cItems[+e.dataset.i];if(c){c.cant=Math.max(1,Math.floor(+e.value||1));updCTot()}},
 cCosto:e=>{const c=S.cItems[+e.dataset.i];if(c){c.costo=Math.max(0,toNum(e.value));updCTot()}},
 grpV:e=>{S.grpV=e.value;render()},grpC:e=>{S.grpC=e.value;render()},
 perDesde:e=>{const d=parseD(e.value);if(d){S.per.desde=d;if(S.per.hasta<d)S.per.hasta=d;rerenderSoon()}},perHasta:e=>{const d=parseD(e.value);if(d){S.per.hasta=d;if(S.per.desde>d)S.per.desde=d;rerenderSoon()}},
 fq:e=>{S.fq=e.value;refreshCat()},fcat:e=>{S.fcat=e.value;render()},fprov:e=>{S.fprov=e.value;render()},fmq:e=>{S.fmq=e.value;rerenderSoon()},fmt:e=>{S.fmt=e.value;render()},fcta:e=>{S.fcta=e.value;render()},ccta:e=>{S.ccta=e.value;S.cext='';render()},
 cext:e=>{S.cext=e.value;const c=S.d.cuentas.find(x=>x.id===(S.ccta||cuentasOrd()[0].id))||cuentasOrd()[0];const[,en]=range();const sc=(+c.saldoInicial||0)+S.d.fondos.filter(f=>f.cuenta===c.id&&f.conciliado&&new Date(f.fecha)<en).reduce((a,f)=>a+(f.tipo==='ingreso'?1:-1)*(+f.monto||0),0);$('#concDif').innerHTML=e.value===''?'':concDif(toNum(e.value),sc)},
 aCat:e=>{S.altaCat=e.value;S.famSel='nueva';S.codeManual=false;render()},
 aProv:e=>{S.altaProv=e.value},
 mdCat:e=>{S.mdCat=e.value;render()},
 aCodeIn:e=>{S.codeManual=true;S.codeVal=e.value.toUpperCase();codeHint()},
 aFam:e=>{S.famSel=e.value;{const fb=document.querySelector('[data-a="famRen"][data-cat]');if(fb){fb.dataset.fam=e.value;fb.disabled=e.value==='nueva'}}const fams=familias($('#aCat').value),f=fams.find(x=>x[0]==e.value);$('#aNom').value=f?f[1]:'';updAlta()},
 gTipo:e=>{S.gTipo=e.value;const s=$('#gCat');s.innerHTML=GCATS[e.value].map(c=>`<option>${c}</option>`).join('')}
};
function updCTot(){const t=$('#cTot');if(t)t.innerHTML=`<div class="totals"><div class="grand"><span>Total</span><span class="num">${money(S.cItems.reduce((a,c)=>a+c.cant*c.costo,0))}</span></div></div>`}
let rrT;function rerenderSoon(){clearTimeout(rrT);rrT=setTimeout(()=>{const id=document.activeElement&&document.activeElement.id;S.pending=false;render();if(id){const x=document.getElementById(id);if(x){x.focus();if(x.setSelectionRange&&x.type==='search')x.setSelectionRange(x.value.length,x.value.length)}}},350)}
function refreshCat(){rerenderSoon()}
document.addEventListener('input',e=>{const t=e.target;if(t.dataset.in&&I[t.dataset.in])I[t.dataset.in](t);if(t.closest&&t.closest('[data-form="pAlta"]'))updAlta()});
document.addEventListener('keydown',e=>{if(e.key!=='Enter')return;const t=e.target;if(t&&t.id==='vBuscar'&&t.value.trim()){const p=prodPorCodigo(t.value);if(p){e.preventDefault();A.cartAdd({dataset:{id:p.id}});t.value='';searchSale('')}}});
document.addEventListener('change',e=>{const t=e.target;
  if(t.dataset.ch==='impData'){readDataFile(t.files[0]);t.value='';return}
  if(t.dataset.ch==='pImg'||t.dataset.ch==='aImg'||t.dataset.ch==='logo'){const fl=t.files&&t.files[0],kind=t.dataset.ch,id=t.dataset.id;if(kind!=='aImg')t.value='';if(!fl){if(kind==='aImg')S.altaImg=null;return}
    compressImg(fl,kind==='logo'?256:360,kind==='logo').then(async u=>{if(kind==='aImg'){S.altaImg=u;toast('Imagen lista: se guarda junto con el producto.')}else if(kind==='logo'){await saveCfg({logo:u});toast('Logo guardado.');render()}else{await setImg(id,u);toast('Imagen guardada.');setTimeout(()=>editModal(id),200)}}).catch(err=>toast('No se pudo usar la imagen: '+err.message,'err'));return}
  if(t.dataset.ch==='scanFile'){const fl=t.files&&t.files[0];t.value='';if(fl){setCamMsg('Leyendo la foto…');decodeFile(fl).then(r=>{if(r){setCamMsg('Código leído: '+r);onCode(r)}else setCamMsg('No se encontró un código en la foto. Acercate, con buena luz y el código derecho.',true)}).catch(err=>setCamMsg('No se pudo leer la foto: '+err.message,true))}return}
  if(t.dataset.ch==='ctaSaldo')run(async()=>{await upd('cuentas',t.dataset.id,{saldoInicial:toNum(t.value)});toast('Saldo inicial actualizado.')});
  if(t.dataset.ch==='xImport'){importXlsx(t.files[0]);t.value=''}});
const F={
 cidForm:f=>{const v=new FormData(f).get('cid');SY.setClientId(v);toast(v?'ID de cliente guardado.':'ID de cliente borrado.');refreshSyncUI()},
 devName:f=>run(async()=>{const n=String(new FormData(f).get('nombre')||'').trim();if(!n)return;await upd('dispositivos',DEV,{nombre:n});toast('Nombre guardado.')}),
 pfApply:f=>{const ff=pfState(),val=toNum(ff.valor);if(!val){toast('Ingresá el porcentaje o el monto.','err');return}if(ff.tipo==='pct'&&val<=-100){toast('No se puede bajar 100% o más.','err');return}
   const n=pfProds().filter(p=>!ff.excl[p.id]).length;if(!n){toast('No hay productos incluidos.','err');return}
   modal(`<h2>Confirmar cambio de precios</h2><p>${h(pfCriterio())}</p><p>Se actualizan <b>${n}</b> producto(s). Podés deshacerlo desde el historial.</p><div class="actions"><button class="btn pri" data-a="pfDo">Aplicar</button><button class="btn" data-a="closeModal">Volver</button></div>`)},
 cierre:f=>run(async()=>{const R=cajaResumen();if(!R.cc){toast('Falta la cuenta de efectivo en Bancos.','err');return}const d=Object.fromEntries(new FormData(f)),contado=Math.round(arqTotal()*100)/100,dif=Math.round((contado-R.esperado)*100)/100,ret=Math.max(0,toNum(d.retiro));
   if(ret>contado+.001){toast('El retiro no puede ser mayor que el efectivo contado.','err');return}
   const fecha=now(),dest=d.destino?S.d.cuentas.find(c=>c.id===d.destino):null;
   if(Math.abs(dif)>=.01)await add('fondos',{fecha,cuenta:R.cc.id,tipo:dif>0?'ingreso':'egreso',monto:Math.abs(dif),concepto:'Diferencia de arqueo ('+(dif>0?'sobrante':'faltante')+')',origen:'arqueo',conciliado:false,usuario:userName()});
   if(ret>0){await add('fondos',{fecha,cuenta:R.cc.id,tipo:'egreso',monto:ret,concepto:'Retiro de caja'+(dest?' → '+dest.nombre:''),origen:'retiro',conciliado:false,usuario:userName()});if(dest)await add('fondos',{fecha,cuenta:dest.id,tipo:'ingreso',monto:ret,concepto:'Depósito desde caja',origen:'retiro',conciliado:false,usuario:userName()})}
   const x={fecha,desde:R.desde.toISOString(),usuario:userName(),esperado:R.esperado,contado,diferencia:dif,ventas:R.por,totalVentas:R.total,nVentas:R.V.length,anuladas:R.anuladas,retiro:ret,destino:dest?dest.id:'',destinoNombre:dest?dest.nombre:(ret?'Retiro':''),obs:String(d.obs||'').trim(),conteo:{...(S.arq||{})}};
   const ref=await add('cierres',x);await act('venta','Cierre de caja: ventas '+money(R.total)+(Math.abs(dif)>=.01?' · diferencia '+money(dif):' · sin diferencias'));S.arq={};render();cierreModal({...x,id:ref.id});toast('Caja cerrada.')}),
 stkQty:f=>{const p=S.d.productos.find(x=>x.id===f.dataset.id);if(!p)return;const d=Object.fromEntries(new FormData(f)),n=Math.max(0,Math.floor(toNum(d.nuevo)));if(n===(+p.stock||0)){closeModal();toast('Sin cambios.');return}
   confirmModal('Modificar cantidad',{tipo:'ajuste',producto:p.id,codigo:p.codigo,nombre:prodName(p),de:+p.stock||0,a:n,motivo:d.motivo})},
 stkDel:f=>{const p=S.d.productos.find(x=>x.id===f.dataset.id);if(!p)return;const motivo=String(new FormData(f).get('motivo')||'').trim();if(!motivo){toast('Escribí el motivo.','err');return}const payload={tipo:'baja',producto:p.id,codigo:p.codigo,nombre:prodName(p),motivo};
   if(isGer())return run(async()=>{await applySol(payload);await add('solicitudes',{...payload,estado:'aprobada',fecha:now(),usuario:userName(),resuelto:{fecha:now(),usuario:userName(),modo:'gerencia'}});closeModal();toast('Producto eliminado.')});confirmModal('Eliminar producto',payload)},
 solPin:f=>run(async()=>{const p=S.solPend;if(!p)return;if(!(await checkPin(new FormData(f).get('pin')))){toast('Clave de gerencia incorrecta.','err');const i=$('#solPinIn');if(i){i.value='';i.focus()}return}
   const x={...p,fecha:now(),usuario:userName()};await applySol(x);await add('solicitudes',{...x,estado:'aprobada',resuelto:{fecha:now(),usuario:S.cfg.usuarioGer||'Gerencia',modo:'clave'}});solDone(p);S.solPend=null;closeModal();toast('Confirmado con la clave de gerencia y aplicado.');render()}),
 scanManual:f=>{const i=$('#scanIn');const v=i?i.value:'';if(i)i.value='';onCode(v)},
 loteQtyF:f=>{const it=S.lote[+f.dataset.k];if(it){it.cant=Math.max(1,Math.floor(toNum(new FormData(f).get('cant'))||1));saveLote()}closeModal();render()},
 npScan:f=>{const d=Object.fromEntries(new FormData(f)),code=f.dataset.code,k=f.dataset.k,nombre=String(d.nombre||'').trim();if(!nombre){toast('Falta el nombre.','err');return}
   const data={cat:d.cat,fam:d.fam||'nueva',nombre,marca:String(d.marca||'').trim(),variante:String(d.variante||'').trim(),proveedor:d.proveedor||'',precio:toNum(d.precio),costo:toNum(d.costo),stockMin:Math.max(0,Math.floor(toNum(d.stockMin)))};
   if(d.cat==='__nueva'){const id=String(d.catId||'').trim().toUpperCase(),n=String(d.catNom||'').trim();if(!/^[A-Z]{3}$/.test(id)){toast('El prefijo de la categoría nueva tiene que ser de 3 letras.','err');return}if(allCats().some(c=>c.id===id)){toast('Ya existe la categoría '+id+'. Elegila en la lista.','err');return}if(!n){toast('Escribí el nombre de la categoría nueva.','err');return}data.cat=id;data.catNueva={id,n};data.fam='nueva'}
   const it={barras:code,nuevo:true,data,cant:Math.max(1,Math.floor(toNum(d.cant))||1)};if(k!=='')S.lote[+k]=it;else S.lote.push(it);saveLote();closeModal();render();toast(nombre+' agregado al lote.')},
 catNew:f=>run(async()=>{const d=Object.fromEntries(new FormData(f)),id=String(d.id||'').trim().toUpperCase(),n=String(d.nombre||'').trim();
   if(!/^[A-Z]{3}$/.test(id)){toast('El prefijo tiene que ser de 3 letras.','err');return}if(allCats().some(c=>c.id===id)){toast('Ya existe la categoría '+id+'.','err');return}if(!n){toast('Escribí un nombre.','err');return}
   await saveCfg({catsExtra:[...(S.cfg.catsExtra||[]),{id,n}]});await act('stock','Nueva categoría '+id+' · '+n);S.altaCat=id;S.famSel='nueva';S.mdCat=id;closeModal();toast('Categoría '+id+' creada.')}),
 famNew:f=>run(async()=>{const d=Object.fromEntries(new FormData(f)),cat=d.cat,n=String(d.nombre||'').trim();if(!n){toast('Escribí un nombre.','err');return}
   if(familias(cat).some(x=>x[1].toLowerCase()===n.toLowerCase())){toast('Ya existe una familia con ese nombre en la categoría.','err');return}
   const num=nextFam(cat),fe={...(S.cfg.famExtra||{})};fe[cat]={...(fe[cat]||{}),[num]:n};await saveCfg({famExtra:fe});await act('stock','Nueva familia '+cat+'-'+pad(num,3)+' · '+n);
   S.altaCat=cat;S.famSel=String(num);S.mdCat=cat;S.codeManual=false;closeModal();toast('Familia '+cat+'-'+pad(num,3)+' creada. Cargá su primera variante.')}),
 provModal:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));const t=k=>String(d[k]||'').trim();if(!t('nombre')||!t('contacto')||!t('telefono')){toast('Completá nombre, contacto y teléfono.','err');return}
   if(S.d.proveedores.some(p=>p.nombre.toLowerCase()===t('nombre').toLowerCase())){toast('Ya existe ese proveedor.','err');return}
   const ref=await add('proveedores',{nombre:t('nombre'),cuit:t('cuit'),contacto:t('contacto'),telefono:t('telefono'),email:t('email'),direccion:t('direccion'),creado:now()});await act('compra','Nuevo proveedor: '+t('nombre'));
   S.altaProv=ref.id;closeModal();toast('Proveedor registrado.')}),
 catRen:f=>run(async()=>{const id=f.dataset.id,n=String(new FormData(f).get('nombre')||'').trim();if(!n){toast('Escribí un nombre.','err');return}
   const m={...(S.cfg.catNames||{})};if(n===catDefault(id))delete m[id];else m[id]=n;await saveCfg({catNames:m});await act('stock','Categoría '+id+' renombrada: '+n);closeModal();toast('Categoría renombrada.')}),
 famRen:f=>run(async()=>{const cat=f.dataset.cat,fam=+f.dataset.fam,n=String(new FormData(f).get('nombre')||'').trim();if(!n){toast('Escribí un nombre.','err');return}
   const vs=S.d.productos.filter(p=>{const c=parseCode(p.codigo);return c&&c.cat===cat&&c.fam===fam&&p.nombre!==n});
   for(const p of vs)await upd('productos',p.id,{nombre:n});if(famReg(cat)[fam]!==undefined){const fe={...(S.cfg.famExtra||{})};fe[cat]={...fe[cat],[fam]:n};await saveCfg({famExtra:fe})}await act('stock','Familia '+cat+'-'+pad(fam,3)+' renombrada: '+n);closeModal();toast('Familia renombrada'+(vs.length?' ('+vs.length+' producto/s).':'.'))}),
 loginGer:async f=>{const v=$('#pinIn').value.trim();if(!/^\d{4}$/.test(v)){$('#pinErr').textContent='La clave tiene 4 dígitos.';return}
   const ok=S.cfg.pinHash?(await sha(v))===S.cfg.pinHash:v==='1234';if(!ok){$('#pinErr').textContent='Clave incorrecta.';$('#pinIn').value='';$('#pinIn').focus();return}
   S.role='ger';S.view='panel';render()},
 provNuevo:f=>{const g=id=>$('#'+id).value.trim();if(!g('prNom')||!g('prCont')||!g('prTel')){toast('Completá nombre, contacto y teléfono.','err');return}
   run(async()=>{await add('proveedores',{nombre:g('prNom'),cuit:g('prCuit'),contacto:g('prCont'),telefono:g('prTel'),email:g('prMail'),direccion:g('prDir'),creado:now()});await act('compra','Nuevo proveedor: '+g('prNom'));['prNom','prCuit','prCont','prTel','prMail','prDir'].forEach(id=>$('#'+id).value='');toast('Proveedor registrado.')})},
 provEdit:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));await upd('proveedores',f.dataset.id,{nombre:d.nombre.trim(),cuit:d.cuit.trim(),contacto:d.contacto.trim(),telefono:d.telefono.trim(),email:d.email.trim(),direccion:d.direccion.trim()});closeModal();toast('Proveedor actualizado.')}),
 recibir:f=>recibir(f),
 npNuevo:()=>npGuardar(),
 chqNuevo:f=>{const raw=f.elements.contado.value;if(raw===''){toast('Ingresá la cantidad contada.','err');return}
   run(async()=>{const p=S.d.productos.find(x=>x.id===f.dataset.id);if(!p)return;const contado=Math.max(0,Math.floor(toNum(raw))),esperado=+p.stock||0,diferencia=contado-esperado,obs=f.elements.obs.value.trim();
    await add('chequeos',{fecha:now(),producto:p.id,codigo:p.codigo,nombre:prodName(p),esperado,contado,diferencia,obs,usuario:userName(),estado:diferencia?'pendiente':'ok'});
    await act('stock','Chequeo de '+p.codigo+': contado '+contado+(diferencia?' (dif. '+(diferencia>0?'+':'')+diferencia+')':' · coincide'));
    closeModal();toast(diferencia?'Chequeo registrado. Se avisó a gerencia de la diferencia.':'Chequeo registrado. Coincide con el sistema.')})},
 pAlta:(f,sub)=>altaProducto(f,sub&&sub.name==='otra'),
 pEdit:f=>run(async()=>{const d=Object.fromEntries(new FormData(f)),p=S.d.productos.find(x=>x.id===f.dataset.id);const patch={nombre:d.nombre.trim(),variante:d.variante.trim(),descripcion:d.descripcion.trim(),precio:toNum(d.precio),costo:toNum(d.costo),stockMin:Math.max(0,Math.floor(toNum(d.stockMin))),activo:d.activo==='1',proveedor:d.proveedor||''};patch.barras=String(d.barras||'').trim();patch.marca=String(d.marca||'').trim();if(patch.barras&&S.d.productos.some(x=>x.id!==p.id&&x.barras===patch.barras)){toast('Ese código de barras ya es de otro producto.','err');return}patch.pendientePrecio=!(patch.precio>0);
   const nc=String(d.codigo||'').trim().toUpperCase();if(nc!==p.codigo){const pr=codeProblem(nc,p.cat,p.id);if(pr){toast(pr,'err');return}patch.codigo=nc;await act('stock','Código '+p.codigo+' → '+nc)}
   await upd('productos',p.id,patch);if(p.precio!==patch.precio)await act('stock','Precio de '+p.codigo+': '+money(p.precio)+' → '+money(patch.precio));closeModal();toast('Producto actualizado.')}),
 pAjuste:f=>run(async()=>{const d=Object.fromEntries(new FormData(f)),p=S.d.productos.find(x=>x.id===f.dataset.id),n=Math.max(0,Math.floor(toNum(d.nuevo))),dif=n-(+p.stock||0);if(!dif){closeModal();return}
   await upd('productos',p.id,{stock:n});await add('movimientos',{fecha:now(),producto:p.id,codigo:p.codigo,nombre:prodName(p),tipo:'ajuste',cantidad:dif,saldo:n,ref:d.motivo,usuario:userName()});await act('stock','Ajuste de '+p.codigo+' ('+(dif>0?'+':'')+dif+'): '+d.motivo);closeModal();toast('Ajuste registrado.')}),
 fManual:f=>run(async()=>{const d=Object.fromEntries(new FormData(f)),fd=parseD(d.fecha)||new Date();fd.setHours(12);await add('fondos',{fecha:fd.toISOString(),cuenta:d.cuenta,tipo:d.tipo,monto:toNum(d.monto),concepto:d.concepto.trim(),origen:'manual',conciliado:false,usuario:userName()});await act('gasto',(d.tipo==='ingreso'?'Ingreso':'Egreso')+' manual: '+d.concepto+' '+money(toNum(d.monto)));f.reset();toast('Movimiento registrado.')}),
 ctaNueva:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));if(d.medio)for(const c of S.d.cuentas.filter(c=>c.medio===d.medio))await upd('cuentas',c.id,{medio:''});await add('cuentas',{nombre:d.nombre.trim(),tipo:d.tipo,medio:d.medio,saldoInicial:toNum(d.saldo),orden:S.d.cuentas.length+1});f.reset();toast('Cuenta creada.')}),
 gNuevo:f=>{const monto=toNum($('#gMonto').value);if(monto<=0){toast('Ingresá un monto.','err');return}const cuenta=$('#gCuenta').value;if(!cuenta){toast('Elegí la cuenta.','err');return}
   run(async()=>{const fd=parseD($('#gFecha').value)||new Date();fd.setHours(12);const tipo=$('#gTipo').value,categoria=$('#gCat').value,descripcion=$('#gDesc').value.trim();
    const ref=await add('gastos',{fecha:fd.toISOString(),tipo,categoria,descripcion,monto,cuenta,usuario:userName()});
    await add('fondos',{fecha:fd.toISOString(),cuenta,tipo:'egreso',monto,concepto:'Gasto '+(tipo==='fijo'?'fijo':'comercial')+': '+categoria+(descripcion?' · '+descripcion:''),origen:'gasto',ref:ref.id,conciliado:false,usuario:userName()});
    await act('gasto','Gasto '+categoria+' '+money(monto));$('#gMonto').value='';$('#gDesc').value='';toast('Gasto registrado.')})},
 cfgNeg:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));await saveCfg({nombre:d.nombre.trim()||'Monte Growshop',razonSocial:d.razonSocial.trim(),cuit:d.cuit.trim(),iva:d.iva,direccion:d.direccion.trim(),telefono:d.telefono.trim(),puntoVenta:Math.max(1,Math.floor(toNum(d.puntoVenta))),moneda:'ARS'});toast('Datos guardados.')}),
 cfgPar:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));await saveCfg({recargoQR:Math.max(0,toNum(d.recargoQR)),umbralFondos:Math.max(0,toNum(d.umbralFondos)),usuarioGer:d.usuarioGer.trim()||'Gerencia',usuarioCom:d.usuarioCom.trim()||'Mostrador'});toast('Parámetros guardados.')}),
 cfgPin:f=>run(async()=>{const d=Object.fromEntries(new FormData(f));const ok=S.cfg.pinHash?(await sha(d.act))===S.cfg.pinHash:d.act==='1234';if(!ok){toast('La clave actual no coincide.','err');return}if(!/^\d{4}$/.test(d.nue)){toast('La nueva clave debe tener 4 dígitos.','err');return}await saveCfg({pinHash:await sha(d.nue)});f.reset();await act('stock','Cambio de clave gerencial');toast('Clave actualizada.')})
};
document.addEventListener('submit',e=>{const f=e.target;if(!f.dataset.form||!F[f.dataset.form])return;e.preventDefault();F[f.dataset.form](f,e.submitter)});

paintFlora();
if(window.Chart){Chart.defaults.font.family='Inter, system-ui, sans-serif';Chart.defaults.animation=false}
boot();
/* ---------- sincronización, importación e instalación ---------- */
SY.on(i=>{refreshSyncUI();if(i.notice)toast(i.notice);if(i.status==='ok')ensureDevice()});
SY.onBackup(b=>{add('respaldos',{fecha:now(),periodo:SY.today(),archivo:b.archivo,usuario:'Automático',destino:'Google Drive · '+(b.tipo==='mensual'?'Excel mensual':'diario')}).catch(()=>{})});
setInterval(()=>{const c=$('#syncChip');if(c)c.innerHTML=chipInner(SY.info())},30000);
async function readDataFile(file){if(!file)return;
  try{const buf=await file.arrayBuffer(),u=new Uint8Array(buf);let txt;
    if(u[0]===0x1f&&u[1]===0x8b){if(!window.DecompressionStream)throw new Error('Este navegador no puede abrir archivos .gz. Actualizalo.');txt=await new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream('gzip'))).text()}
    else txt=new TextDecoder().decode(u);
    const d=JSON.parse(txt);if(!d||d.app!=='monte-growshop'||!d.colls)throw new Error('El archivo no es un respaldo de Monte Growshop.');
    S.imp=d;let n=0;const per={};for(const c in d.colls){const k=Object.values(d.colls[c]).filter(r=>!(r.d&&r.d>=Math.max(0,...Object.values(r.t||{})))).length;n+=k;if(k)per[c]=k}
    const det=['productos','ventas','compras','proveedores','gastos','movimientos'].filter(c=>per[c]).map(c=>per[c]+' '+c).join(' · ');
    const canReplace=isGer()||sinDatos();
    modal(`<div class="card-h"><h2>Importar datos</h2><button class="btn sm" data-a="closeModal">Cerrar</button></div>
     <p><b>${h(file.name)}</b><br><span class="small muted">${n} registros${d.exported?' · exportado el '+fdt(d.exported):''}${det?'<br>'+h(det):''}</span></p>
     <div class="totals"><div><span><b>Combinar</b></span><span class="small">Suma los registros del archivo a los actuales. Si un registro existe en los dos, queda la versión más reciente.</span></div>
     ${canReplace?`<div><span><b>Reemplazar todo</b></span><span class="small">Borra los datos actuales y deja solo los del archivo, en todos los dispositivos vinculados. Antes se descarga una copia.</span></div>`:''}</div>
     <div class="actions"><button class="btn pri" data-a="impMerge">Combinar</button>${canReplace?'<button class="btn danger" data-a="impReplace">Reemplazar todo</button>':''}<button class="btn" data-a="closeModal">Cancelar</button></div>`)}
  catch(e){toast('No se pudo leer el archivo: '+e.message,'err')}}
addEventListener('beforeinstallprompt',e=>{e.preventDefault();bip=e;refreshSyncUI()});
addEventListener('appinstalled',()=>{bip=null;toast('App instalada.');refreshSyncUI()});
if('serviceWorker' in navigator&&location.protocol!=='file:'){
  const had=!!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js').then(r=>{setInterval(()=>r.update().catch(()=>{}),36e5)}).catch(e=>console.warn('SW',e));
  navigator.serviceWorker.addEventListener('controllerchange',()=>{if(had)toast('Hay una versión nueva de la app. Cerrala y volvé a abrirla para usarla.')});
}

})();
