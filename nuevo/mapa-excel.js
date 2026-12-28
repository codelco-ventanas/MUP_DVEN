/* Lector de mapas de procesos en Excel (formato GCEO-MP-001) para «Carga MUP EE.CC.»
   Lee el archivo en el navegador, sin enviarlo a ningún otro servicio. Requiere JSZip. */
(function(){
'use strict';
const colN=s=>{let n=0;for(const c of s)n=n*26+c.charCodeAt(0)-64;return n};
const sp1=t=>String(t==null?'':t).replace(/\u00a0/g,' ').replace(/[\u200b\u200e\u200f\ufeff]/g,'');
const uno=t=>sp1(t).replace(/\s+/g,' ').trim();
const dea=t=>uno(t).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'');
class Aviso extends Error{}

/* ---------- Lectura del .xlsx ---------- */
const kids=(n,t)=>n?Array.from(n.getElementsByTagNameNS('*',t)):[];
const texto=n=>kids(n,'t').filter(t=>!(t.parentNode&&t.parentNode.localName==='rPh')).map(t=>t.textContent).join('');
async function abrir(buf){
 const u8=new Uint8Array(buf.slice(0,8));
 if(u8[0]===0xD0&&u8[1]===0xCF)throw new Aviso('El archivo está protegido con contraseña o en el formato antiguo .xls. Guárdalo como «Libro de Excel (.xlsx)», sin contraseña, y vuelve a cargarlo.');
 let zip;try{zip=await window.JSZip.loadAsync(buf)}catch(e){throw new Aviso('El archivo no se pudo abrir. Debe ser un Excel .xlsx.')}
 const xml=async p=>{const f=zip.file(p)||zip.file(p.replace(/^\//,''));if(!f)return null;return new DOMParser().parseFromString(await f.async('string'),'application/xml')};
 const wb=await xml('xl/workbook.xml'),rel=await xml('xl/_rels/workbook.xml.rels');
 if(!wb||!rel)throw new Aviso('El archivo no se pudo abrir. Debe ser un Excel .xlsx.');
 const R={};kids(rel,'Relationship').forEach(r=>{const t=r.getAttribute('Target')||'';R[r.getAttribute('Id')]=t.startsWith('/')?t.slice(1):'xl/'+t.replace(/^\.\//,'')});
 const ss=await xml('xl/sharedStrings.xml'),SS=kids(ss,'si').map(texto);
 const hojas=[];
 for(const s of kids(wb,'sheet')){
  const id=s.getAttribute('r:id')||s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
  if(!/worksheets?\//.test(R[id]||''))continue;
  const d=await xml(R[id]);if(!d)continue;
  const H={nombre:s.getAttribute('name')||'',c:new Map(),f:new Map(),m:new Map(),maxR:0};
  kids(d,'c').forEach(c=>{const r=c.getAttribute('r');if(!r)return;const t=c.getAttribute('t'),v=kids(c,'v')[0],f=kids(c,'f')[0];let x='';
   if(t==='s')x=v?SS[+v.textContent]||'':'';else if(t==='inlineStr')x=texto(c);else if(t==='e')x='';
   else if(v){x=v.textContent;if(t!=='str'&&t!=='b'&&x!==''&&!isNaN(x))x=String(+x)}
   if(f&&(x===''||x==null)&&f.textContent)H.f.set(r,f.textContent);
   if(x!=null&&sp1(x).trim()!==''){H.c.set(r,sp1(x).trim());const n=+r.replace(/\D/g,'');if(n>H.maxR)H.maxR=n}});
  kids(d,'mergeCell').forEach(m=>{const q=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(m.getAttribute('ref')||'');if(!q)return;const[c1,r1,c2,r2]=[colN(q[1]),+q[2],colN(q[3]),+q[4]];if((c2-c1+1)*(r2-r1+1)>4000)return;for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)H.m.set(c+','+r,[c1,r1])});
  hojas.push(H)}
 /* índice por columna,fila + fórmulas sin resultado guardado (archivos hechos con IA): se resuelven las referencias directas a otra celda */
 const por={};hojas.forEach(H=>{por[dea(H.nombre)]=H;H.i=new Map();H.c.forEach((v,k)=>{const q=/^([A-Z]+)(\d+)$/.exec(k);H.i.set(colN(q[1])+','+q[2],v)})});
 const ref=(H,k,n)=>{if(n>6)return'';if(H.c.has(k))return H.c.get(k);const f=H.f.get(k);if(!f)return'';const q=[...f.matchAll(/(?:(?:'((?:[^']|'')+)'|([A-Za-zÁÉÍÓÚÑáéíóúñ_][\wÁÉÍÓÚÑáéíóúñ.]*))!)?\$?([A-Z]{1,3})\$?(\d+)/g)];if(!q.length||!/^\s*(=)?\s*(IF\(|'|[A-Z]|\$)/i.test(f)||/SUM|COUNT|TEXTJOIN|CONCAT/i.test(f))return'';const u=q[q.length-1],h=u[1]||u[2]?por[dea((u[1]||u[2]).replace(/''/g,"'"))]:H;return h?ref(h,u[3]+u[4],n+1):''};
 hojas.forEach(H=>H.f.forEach((_,k)=>{const v=ref(H,k,0);if(v){const q=/^([A-Z]+)(\d+)$/.exec(k);H.i.set(colN(q[1])+','+q[2],v);if(+q[2]>H.maxR)H.maxR=+q[2]}}));
 return hojas}
const cel=(H,c,r)=>H.i.get(c+','+r)||'';
/* valor considerando celdas combinadas */
const comb=(H,c,r)=>{const v=cel(H,c,r);if(v)return v;const m=H.m.get(c+','+r);return m?cel(H,m[0],m[1]):''};
const buscar=(H,rx,r0,r1,c0,c1)=>{for(let r=r0||1;r<=Math.min(r1||60,H.maxR);r++)for(let c=c0||1;c<=(c1||60);c++){const v=cel(H,c,r);if(v&&rx.test(dea(v)))return{c,r,v}}return null};

/* ---------- Limpieza de textos (reglas del MUP) ---------- */
function lim(t){t=sp1(t).replace(/\r/g,'').split('\n').map(x=>x.replace(/[ \t]+/g,' ').trim()).filter(Boolean).join('\n');
 t=t.replace(/\[\s*(?:por\s+)?(?:validar|consulta|consultar|confirmar)[^\]]*\]\s*\/?\s*/gi,'').replace(/\s*\((?:por\s+)?validar\)/gi,'').trim();
 /* nombres homologados en el MUP */
 t=t.replace(/(Superintendente)\/a\b/gi,'$1').replace(/(Superintenden(?:cia|te)) de (?:Proyectos y Mantenimiento|Mantenimiento(?! y Proyectos)|Mantenci[oó]n(?: y Proyectos)?)\b/gi,'$1 de Mantenimiento y Proyectos');
 /* texto de ayuda de la plantilla sin completar */
 if(/^\[[^\]]*\]\.?$/.test(t)||/^\[(nombre|actividad|tarea|cargo|lugar|entrada|salida|[aá]rea|proceso|subproceso|n[°º]?|r ?\/ ?nr|sp\.|indicador|dd|objetivo|escriba|indique|complet|insert)[^\]]*\]/i.test(t))return'';
 return t}
const lin=t=>lim(t).replace(/\n+/g,' ');
const barra=t=>lim(t).split('\n').map(x=>x.replace(/^\s*[-•▪·*]\s*/,'').replace(/\s*[;,/]$/,'')).filter(Boolean).join(' / ');
const sinNum=t=>lin(t).replace(/^[\s►▶▼→➔➜⇒•▪·*\-–—.]+/,'').replace(/^\[[^\]]{2,20}\]\s+(?=\S)/,'').replace(/^SP[\s.\-]*\d+(?:\.\d+)*\s*[.:)\-–—·]*\s*/i,'').replace(/^(?:[A-Z]{1,3}\.\d+(?:\.[\dX]+)*|[A-Z0-9]{2,}(?:-[A-Z0-9]+){2,})\s*[-–—:·]?\s+(?:\(propuesto\)\s*)?/i,'').replace(/^\d+(?:\.\d+)+\.?\s*[-–—:·]?\s*/,'').replace(/^\d{1,2}\s*[.)]\s*(?=[^\d\s])/,'').replace(/^[.\-–—\s]+/,'').trim();
const nSP=t=>{const m=/^\s*SP[\s.\-]*(\d+)/i.exec(lin(t));return m?+m[1]:null};
const sinHerr=t=>t.replace(/\s*\(\s*Herramientas?\s*:[^()]*(?:\([^()]*\)[^()]*)*\)\s*\.?\s*$/i,'').trim();
/* Cargos en masculino/femenino; Superintendente no cambia */
const FEM={director:'Director/a',gerente:'Gerente/a',jefe:'Jefe/a',jefa:'Jefe/a',ingeniero:'Ingeniero/a',ingeniera:'Ingeniero/a',coordinador:'Coordinador/a',disenador:'Diseñador/a',experto:'Experto/a',operador:'Operador/a',supervisor:'Supervisor/a',administrador:'Administrador/a',encargado:'Encargado/a',tecnico:'Técnico/a',asesor:'Asesor/a',inspector:'Inspector/a',planificador:'Planificador/a',programador:'Programador/a',conductor:'Conductor/a',soldador:'Soldador/a',maestro:'Maestro/a',operario:'Operario/a',bodeguero:'Bodeguero/a',mecanico:'Mecánico/a',electrico:'Eléctrico/a',instrumentista:'Instrumentista',controlador:'Controlador/a',auditor:'Auditor/a',gestor:'Gestor/a',trabajador:'Trabajador/a',enfermero:'Enfermero/a',medico:'Médico/a',consejero:'Consejero/a',dueno:'Dueño/a',subgerente:'Subgerente/a',capataz:'Capataz',ayudante:'Ayudante',prevencionista:'Prevencionista',secretario:'Secretario/a',abogado:'Abogado/a',contador:'Contador/a',rigger:'Rigger',senalero:'Señalero/a',lider:'Líder'};
const FV={directora:'director',coordinadora:'coordinador',disenadora:'disenador',experta:'experto',operadora:'operador',supervisora:'supervisor',administradora:'administrador',encargada:'encargado',tecnica:'tecnico',asesora:'asesor',inspectora:'inspector',planificadora:'planificador',programadora:'programador',conductora:'conductor',gestora:'gestor',trabajadora:'trabajador',enfermera:'enfermero',abogada:'abogado',contadora:'contador',gerenta:'gerente',secretaria:'secretario',operaria:'operario',duena:'dueno'};
function cargo(t){return barra(t).split(/(\s\/\s|\s+[yo]\s+|;\s*|,\s+)/).map(p=>{const m=/^([A-Za-zÁÉÍÓÚÑáéíóúñ]+)(?!\/)(\b.*)$/s.exec(p);if(!m||m[2].startsWith('/'))return p;const k=dea(m[1]),f=FEM[k]||FEM[FV[k]];if(!f)return p;let r=m[2].replace(/^(\s+)(jefe|jefa)(?![\w/])/i,'$1Jefe/a');return(m[1]===m[1].toLowerCase()&&p!==barra(t)&&0?f.toLowerCase():f)+r}).join('')}
/* Varias tareas en una celda: una por fila */
function tareas(t){t=sinHerr(lim(t));if(!t)return[];
 const mk=/^\s*(?:\(?\d{1,2}(?:\.\d{1,2})*\s*[.)\-–]\)?|[a-z]\)|[-–•▪●◦·*✓➢►])\s+/i,L=t.split('\n');
 let P=[];
 if(L.length>1){const n=L.filter(x=>mk.test(x)).length;
  if(n>=2||(n===1&&mk.test(L[0])))L.forEach(x=>{if(mk.test(x)||!P.length)P.push(x.replace(mk,''));else P[P.length-1]+=' '+x});
  else if(L.every((x,i)=>/^["«¿(]?[A-ZÁÉÍÓÚÑ]/.test(x)&&x.split(' ').length>1&&(i===0||!/[,:(]$|\b(y|o|de|del|la|el|los|las|a|en|con|para|por)$/i.test(L[i-1]))))P=L;
  else P=[L.join(' ')]}
 else P=[t.replace(mk,'')===t||!/^\s*\(?1\s*[.)\-]/.test(t)?t:t];
 /* «1. … 2. … 3. …» en una misma línea */
 P=P.flatMap(x=>{const q=[...x.matchAll(/(?:^|\s)\(?(\d{1,2})\s*[.)]\s+(?=[A-ZÁÉÍÓÚÑ])/g)];if(q.length<2||+q[0][1]!==1||q[0].index>0||!q.every((m,i)=>+m[1]===i+1))return[x];return q.map((m,i)=>x.slice(m.index+m[0].length,i+1<q.length?q[i+1].index:undefined))});
 return P.map(x=>sinHerr(x.replace(mk,'')).replace(/\s+/g,' ').trim()).filter(Boolean)}
const fecha=v=>{v=uno(v);if(!v)return'';let m;if(/^\d{5}(\.\d+)?$/.test(v)){const d=new Date(Date.UTC(1899,11,30)+Math.floor(+v)*864e5);return d.toISOString().slice(0,10)}
 if(m=/^(\d{4})-(\d{2})-(\d{2})/.exec(v))return m[0];if(m=/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(v)){const a=m[3].length===2?'20'+m[3]:m[3];if(+m[2]<=12&&+m[1]<=31)return`${a}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`}return''};
const num=v=>{v=uno(v).replace(',','.');return/^\d+(\.\d+)?$/.test(v)&&+v>0?String(Math.round(+v)):''};

/* ---------- Interpretación del mapa ---------- */
function interpretar(hojas,archivo){
 const av=[];
 const RP=/^(subprocesos|actividades genericas del subproceso)/,esMapa=H=>buscar(H,/^entradas/,15,40)&&buscar(H,RP,15,40)&&buscar(H,/^salidas/,15,40),esAct=H=>buscar(H,/^actividad generica/,1,30)&&buscar(H,/^tarea$/,1,30);
 const pref=(l,rx)=>l.find(H=>rx.test(dea(H.nombre))&&!/plantilla|kpi/.test(dea(H.nombre)))||l[0];
 const M=pref(hojas.filter(esMapa),/^mapa proceso/),A=pref(hojas.filter(esAct),/^actividades$/),K=hojas.find(H=>/kpi/.test(dea(H.nombre))&&buscar(H,/indicador/,1,20));
 if(!M||!A)throw new Aviso('El archivo no tiene el formato de mapa de procesos GCEO-MP-001: falta la hoja «'+(!M?'Mapa Proceso':'Actividades')+'». Usa la plantilla y no cambies sus hojas ni sus títulos.');
 /* antecedentes */
 const LAB=/^(area \/ sigla|codigo de documento|version|centro de trabajo|gerencia|superintendencia \/ area|fecha de levantamiento.*|nombre del proceso|dueno del proceso)$/;
 const ant=rx=>{const q=buscar(M,rx,1,22);if(!q)return'';for(let c=q.c+1;c<q.c+13;c++){const v=cel(M,c,q.r);if(v)return LAB.test(dea(v))?'':v}return''};
 const ob=buscar(M,/^c\.\s*objetivo/,10,30);let objetivo='';if(ob)for(let r=ob.r+1;r<=ob.r+3&&!objetivo;r++)for(let c=1;c<=12&&!objetivo;c++)objetivo=lim(cel(M,c,r)).replace(/\n/g,' ');
 const header={area:lin(ant(/^area \/ sigla/)),version:'0',gerencia:lin(ant(/^gerencia$/)),superintendencia:lin(ant(/^superintendencia/)),fecha:fecha(ant(/^fecha de levantamiento/)),objetivo,centro:'División Ventanas',nombre:sinNum(ant(/^nombre del proceso/)).replace(/^.{2,120}? · Contrato \S+(?: · |$)/,''),dueno:cargo(ant(/^dueno del proceso/)),codigo:''};
 /* entradas y salidas */
 const hE=buscar(M,/^entradas\s*¿|^entradas ¿/,15,40)||buscar(M,/^entradas$/,15,40),hO=buscar(M,/^proceso de origen/,15,40),hS=buscar(M,/^salidas/,15,40),hD=buscar(M,/^proceso de destino/,15,40),hP=buscar(M,RP,15,40);
 const r0=Math.max(...[hE,hO,hS,hD,hP].filter(Boolean).map(x=>x.r))+1,cE=hE.c,cS=hS.c,cD=hD?hD.c:cS+8,cO=hO?hO.c:2,cP=hP.c;
 let r1=M.maxR;for(let r=r0;r<=M.maxR;r++){const v=dea(cel(M,2,r));if(/^[a-g]\.\s+\S/.test(v)&&/trazab|equipo|indicador|objetivo|anteced/.test(v)){r1=r-1;break}}
 const cod=/^[ES]\s*\.?\s*\d*$/i,izq=(c0,c1,r)=>{let o='';for(let c=c0;c<c1;c++){const v=cel(M,c,r);if(v&&!cod.test(v.trim())&&!/^[►▶▼→➔➜⇒]+$/.test(v.trim()))o+=(o?' ':'')+v}return o};
 const entradas=[],salidas=[];
 for(let r=r0;r<=r1;r++){
  const e=lim(izq(cE,cP,r)).replace(/^\(\s*[←→][^)]*\)\s*/,''),o0=lim(cel(M,cO,r)),o=o0||(e?lim(comb(M,cO,r)):'');if(e||o0)entradas.push({origen:o.replace(/\n/g,' / '),entrada:e});
  const s=lim(izq(cS,cD,r)).replace(/^\(\s*[←→][^)]*\)\s*/,''),d0=lim(cel(M,cD,r)),d=d0||(s?lim(comb(M,cD,r)):'');if(s||d0)salidas.push({salida:s,destino:d.replace(/\n/g,' / ')})}
 /* cajas de subprocesos */
 const cajas=[];if(/^subprocesos/.test(dea(hP.v)))for(let r=r0;r<=r1;r++)for(let c=cP;c<cS;c++){const v=lin(cel(M,c,r));if(!v||/^[►▶▼→➔➜⇒\s]+$/.test(v)||!sinNum(v)&&nSP(v)==null)continue;if(sinNum(v))cajas.push({n:nSP(v),nombre:sinNum(v)})}
 cajas.forEach((x,i)=>{if(x.n==null)x.n=i+1});
 /* actividades */
 const hT=buscar(A,/^tarea$/,1,30),hr=hT.r,col=(rx,def)=>{const q=buscar(A,rx,Math.max(1,hr-2),hr,1,30);return q?q.c:def};
 const cSub=col(/^subproceso/,3),cNA=col(/^n° ?a\b|^nº ?a\b/,4),cAG=col(/^actividad generica/,5),cES=col(/^actividad especifica$/,6),cT=hT.c,cR=col(/^r ?\/ ?nr/,8),cC=col(/^cargo ejecutor/,9),cL=col(/^lugar/,10),cDo=col(/^dotacion/,11),cM=col(/^m$/,12),cF=col(/^f$/,13),cN=col(/^nb$/,14),cB=col(/^n° ?sp|^nº ?sp/,2);
 const subs=cajas.map(x=>({...x,k:dea(x.nombre)})),usa=new Map();
 const parecido=(a,b)=>{if(a===b)return 1;if(a.length>12&&b.length>12&&(a.startsWith(b)||b.startsWith(a)))return.95;const A2=new Set(a.split(/[^a-z0-9]+/).filter(w=>w.length>3)),B2=new Set(b.split(/[^a-z0-9]+/).filter(w=>w.length>3));if(!A2.size||!B2.size)return 0;let n=0;A2.forEach(w=>B2.has(w)&&n++);return n/Math.max(A2.size,B2.size)};
 /* 1.º por nombre; 2.º por número de SP, si esa caja no quedó asociada por nombre; si no, es un subproceso nuevo */
 const nS0=(raw,b,d)=>{const n=nSP(raw)||nSP(b)||nSP(d)||(/^(\d+)(\.\d+)*$/.exec(uno(raw))||[])[1];return n==null?null:+n},porNom=k=>{let i=subs.findIndex(x=>x.k===k);if(i<0){let bst=.74;subs.forEach((x,j)=>{const p=parecido(x.k,k);if(p>bst){bst=p;i=j}})}return i};
 const cual=(txt,b,d)=>{const raw=lin(txt),nm=sinNum(raw),k=dea(nm),key=raw+'|'+(nm?'':b+'|'+d);if(usa.has(key))return usa.get(key);
  const n=nS0(raw,b,d);let i=-1;
  if(k){i=porNom(k);if(i<0&&n!=null){const j=subs.findIndex(x=>x.n===n);if(j>=0&&!NOM.has(j)){i=j;av.push(`El subproceso ${n} se llama «${subs[j].nombre}» en «Mapa Proceso» y «${nm}» en «Actividades»: se usa el primero.`)}}if(i<0){subs.push({n:null,nombre:nm,k});i=subs.length-1}}
  else if(n!=null)i=subs.findIndex(x=>x.n===n);
  if(i<0&&!k&&subs.length===1)i=0;
  usa.set(key,i);return i};
 const NOM=new Set();for(let r=hr+1;r<=A.maxR;r++){const k=dea(sinNum(cel(A,cSub,r)));if(k){const i=porNom(k);if(i>=0)NOM.add(i)}}
 const F=[];let cu={s:'',b:'',ag:'',es:'',na:''},sep=0,sinSub=0;
 for(let r=hr+1;r<=A.maxR;r++){
  const b0=dea(cel(A,2,r));if(/^total\b|trazabilidad/.test(b0)||/^total dotacion/.test(dea(cel(A,cL,r)))||/^total dotacion/.test(dea(cel(A,cC,r))))break;
  const v=c=>cel(A,c,r),S=v(cSub),B=cB!==cSub?v(cB):'',N=v(cNA),G=lin(v(cAG)),E=lin(v(cES)),T=v(cT);
  if(![S,G,E,T,lim(v(cC)),lim(v(cL))].some(x=>lim(x)))continue;
  if((S&&lin(S)!==cu.s)||(B&&uno(B)!==cu.b)){cu={s:lim(S)?lin(S):(B&&uno(B)!==cu.b?'':cu.s),b:B?uno(B):cu.b,ag:'',es:'',na:''}}
  if(N&&uno(N)!==cu.na){if(cu.na&&!G)cu.es='';cu.na=uno(N)}
  if(G){const g=sinNum(G)||G;if(g!==cu.ag){cu.ag=g;cu.es=''}}
  if(E)cu.es=E.replace(/^\d+(?:\.\d+)+\.?\s+/,'');
  const L=tareas(T);if(L.length>1)sep+=L.length-1;
  if(!L.length&&!G&&!E)continue;
  const si=cual(cu.s,cu.b,cu.na);if(si<0){sinSub++;continue}
  const rn=dea(comb(A,cR,r)).replace(/[^a-z]/g,''),base={sp:si,ag:cu.ag,esp:cu.es,rnr:/^(nr|norutinari[ao])$/.test(rn)?'NR':/^(r|rutinari[ao])$/.test(rn)?'R':'',cargo:cargo(comb(A,cC,r)),lugar:barra(comb(A,cL,r)),m:num(v(cM)),f:num(v(cF)),nb:num(v(cN)),sp_orig:''};
  base.dt=num(v(cDo));(L.length?L:['']).forEach(t=>F.push({...base,tarea:t}))}
 /* filas sin tarea: se conservan solo si la actividad no tiene ninguna tarea */
 const con=new Set();F.forEach(a=>{if(a.tarea){con.add(a.sp+'|'+a.ag);con.add(a.sp+'|'+a.ag+'|'+a.esp)}});
 const act=F.filter(a=>a.tarea||(a.esp?!con.has(a.sp+'|'+a.ag+'|'+a.esp):!con.has(a.sp+'|'+a.ag)));
 const nt=act.filter(a=>a.tarea).length,dtS=act.filter(a=>a.dt&&!a.m&&!a.f&&!a.nb).length;act.forEach((a,i)=>{delete a.dt;a.id='a'+(i+1)});
 if(!nt)throw new Aviso('El mapa no trae tareas: revisa la columna «TAREA» de la hoja «Actividades».');
 if(sinSub)av.push(`${sinSub} fila${sinSub===1?'':'s'} de «Actividades» no indica${sinSub===1?'':'n'} su subproceso y no se cargará${sinSub===1?'':'n'}.`);
 /* indicadores */
 const kpis=[];if(K){const hI=buscar(K,/^indicador \(|^nombre del indicador|^indicador$/,1,20);if(hI){
  const hF=buscar(K,/formula de calculo/,hI.r,hI.r,hI.c+1,40),ex=[];for(let c=(hF?hF.c:hI.c)+1;c<40;c++){const h=lin(cel(K,c,hI.r));if(h&&h.length<45)ex.push([c,h])}
  for(let r=hI.r+1;r<=Math.min(K.maxR,hI.r+80);r++){const nm=lim(cel(K,hI.c,r)),fo=hF?lim(cel(K,hF.c,r)):'';if(!nm&&!fo)continue;if(/^(por definir|n\/?a|-+)\.?$/i.test(nm)&&!fo)continue;
   if(hF){const m=ex.map(([c,h])=>{const v=lin(cel(K,c,r));return v?h+': '+v:''}).filter(Boolean).join(' · ');kpis.push({nombre:nm.replace(/\n/g,' '),indicador:[fo,m].filter(Boolean).join('\n')});continue}
   let q,L=nm.split('\n');if((q=/^([\s\S]{3,180}?)\s=\s([\s\S]+)$/.exec(nm)))kpis.push({nombre:q[1].replace(/\n/g,' ').trim(),indicador:q[2].trim().replace(/\s+·\s+(?=Meta:)/,'\n')});
   else if(L.length>1)kpis.push({nombre:L[0].replace(/[:.]$/,''),indicador:L.slice(1).join('\n')});
   else if((q=/^(.{3,140}?)(?:\s·\s|:\s)([\s\S]+)$/.exec(nm)))kpis.push({nombre:q[1].trim(),indicador:q[2].trim()});
   else kpis.push({nombre:nm,indicador:''})}}}
 /* trazabilidad */
 const traz=['Realizado por','Revisado por','Aprobado por'].map(rol=>({rol,nombre:'',cargo:'',fecha:''}));
 {let hz=null;for(let r=hr+1;r<=A.maxR&&!hz;r++)if(/^realizado por/.test(dea(cel(A,2,r))))hz=r;
  if(hz){const h=rx=>{for(let c=3;c<20;c++)if(rx.test(dea(cel(A,c,hz-1))))return c;return 0},cn=h(/^nombre/)||4,cc=h(/^cargo/)||7,cf=h(/^fecha/)||8,cx=h(/^firma/)||cf+2;
   traz.forEach((t,i)=>{for(let r=hz;r<hz+8;r++)if(dea(cel(A,2,r)).startsWith(dea(t.rol))){const pv=(a,b)=>{for(let c=a;c<b;c++){const v=lin(cel(A,c,r));if(v)return v}return''};t.nombre=pv(cn,cc);t.cargo=cargo(pv(cc,cf));t.fecha=fecha(pv(cf,cx));break}})}}
 /* avisos de lo que falta completar */
 const T=act.filter(a=>a.tarea),fal=(k,s)=>{const n=T.filter(a=>!a[k]).length;if(n)av.push(n===T.length?`Ninguna tarea indica ${s}.`:`${n} de ${nt} tareas sin ${s}.`)};
 if(!objetivo)av.push('Falta el objetivo del proceso.');
 if(!entradas.length)av.push('No trae entradas.');else{const n=entradas.filter(e=>!e.origen).length;if(n)av.push(`${n} entrada${n===1?'':'s'} sin proceso de origen.`)}
 if(!salidas.length)av.push('No trae salidas.');else{const n=salidas.filter(e=>!e.destino).length;if(n)av.push(`${n} salida${n===1?'':'s'} sin proceso de destino.`)}
 fal('cargo','cargo ejecutor');fal('lugar','lugar');fal('rnr','R / NR');
 {const n=T.filter(a=>!a.m&&!a.f&&!a.nb).length;if(n===T.length)av.push('Ninguna tarea indica dotación (M, F, NB).');else if(dtS)av.push(`${dtS} tareas indican dotación total, sin separar M, F y NB.`)}
 if(!kpis.length)av.push('No trae indicadores (KPI).');
 if(!traz.some(t=>t.nombre||t.cargo))av.push('Falta la trazabilidad (realizado, revisado y aprobado).');
 const nS=subs.map((_,i)=>act.filter(a=>a.sp===i&&a.tarea).length);
 subs.forEach((x,i)=>{if(!nS[i])av.push(`El subproceso «${x.nombre}» no trae tareas.`)});
 return{archivo,subs:subs.map((x,i)=>({nombre:x.nombre,nt:nS[i]})),nt,sep,avisos:av,data:{v:4,header,macro:{todos:false},entradas,salidas,actividades:act,kpis,traz,subprocesos:[]}}}

/* Varios Excel del mismo contrato se unen en un solo mapa */
function unir(L){L=L.map(m=>({sep:0,avisos:[],...m}));if(L.length===1)return L[0];
 const subs=[],data={...L[0].data,header:{...L[0].data.header},entradas:[],salidas:[],kpis:[],actividades:[]},avisos=[],obj=[];let sep=0;
 L.forEach(m=>{const map=m.subs.map(s=>{let i=subs.findIndex(x=>dea(x.nombre)===dea(s.nombre));if(i<0){subs.push({nombre:s.nombre,nt:0,de:0});i=subs.length-1}subs[i].nt+=s.nt;if(s.nt)subs[i].de++;return i});
  m.data.actividades.forEach(a=>data.actividades.push({...a,sp:map[a.sp],id:'a'+(data.actividades.length+1)}));
  const add=(k,q)=>m.data[k].forEach(x=>{const j=q(x);if(!data[k].some(y=>q(y)===j))data[k].push(x)});add('entradas',x=>dea(x.origen+'|'+x.entrada));add('salidas',x=>dea(x.salida+'|'+x.destino));add('kpis',x=>dea(x.nombre+'|'+x.indicador));
  const o=m.data.header.objetivo;if(o&&!obj.some(x=>dea(x)===dea(o)))obj.push(o);sep+=m.sep;m.avisos.forEach(a=>avisos.push(m.archivo+': '+a))});
 subs.forEach(s=>{if(s.de>1)avisos.unshift(`El subproceso «${s.nombre}» viene en ${s.de} archivos: sus tareas quedarán juntas.`);delete s.de});
 ['area','gerencia','superintendencia','fecha','nombre','dueno'].forEach(k=>{if(!data.header[k])data.header[k]=(L.find(m=>m.data.header[k])||{data:{header:{}}}).data.header[k]||''});
 if(!(data.traz||[]).some(x=>x.nombre||x.cargo))data.traz=(L.find(m=>(m.data.traz||[]).some(x=>x.nombre||x.cargo))||L[0]).data.traz;
 data.header.objetivo=obj.join(' ');data.actividades=data.actividades.map((a,i)=>[a,i]).sort((x,y)=>x[0].sp-y[0].sp||x[1]-y[1]).map(x=>x[0]);
 return{archivo:L.map(m=>m.archivo).join(' + '),subs,nt:L.reduce((n,m)=>n+m.nt,0),sep,avisos,data}}

window.MapaExcel={Aviso,
 async leer(files){const L=[];for(const f of files){
   if(!/\.xls[xm]$/i.test(f.name))throw new Aviso(`«${f.name}» no es un Excel .xlsx.`);
   if(f.size>15*1024*1024)throw new Aviso(`«${f.name}» pesa más de 15 MB. Quita imágenes u hojas que no sean del mapa.`);
   try{L.push(interpretar(await abrir(await f.arrayBuffer()),f.name))}catch(e){if(e instanceof Aviso){if(files.length>1)throw new Aviso(`«${f.name}»: ${e.message}`);throw e}console.error(e);throw new Aviso(`No se pudo leer «${f.name}». Revisa que use la plantilla GCEO-MP-001.`)}}
  return this.juntar(L.map(m=>({...m,id:'x'+Math.random().toString(36).slice(2,10),fecha:new Date().toISOString()})))},
 /* L: Excel ya leídos. Devuelve el mapa unido y, en fuentes, cada Excel por separado para poder reemplazarlo o quitarlo después */
 juntar(L){const u=unir(L);return{...u,archivo:L.length===1?L[0].archivo:L.length+' Excel: '+L.map(m=>m.archivo).join(' + '),fuentes:L.map(({id,archivo,fecha,nt,subs,data})=>({id,archivo,fecha,nt,subs,data}))}}};
})();
