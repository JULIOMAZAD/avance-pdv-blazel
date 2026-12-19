/* =====================================================================
 * COMISIONES ESTIMADAS — Equipo Recarga-Multimarca (RMM) · Blazel
 * Según las circulares de dic 2026:
 *   - Esquema de Comisiones Asesores RMM
 *   - Esquema de Comisiones Supervisores RMM        (Gracie)
 *   - Esquema de Comisiones Coordinador Canal Tradicional (Amparo)
 * Datos:
 *   - Ventas en mercados (Componente 1): hoja PLANES de CONTROL_MULTIMARCA_BLAZEL.xlsx
 *   - Ventas de multimarcas (Componente 2): hoja BASE (solo POSTPAGO) + MAESTRO_MM (cliente → vendedor)
 *   - Recargas (cuota ±10%): hoja VENTAS de "VENTAS CRL 2026.xlsx"
 * Es un ESTIMADO al cierre del mes: lo avanzado se proyecta con los días que faltan.
 * Supuestos (los datos no traen ese detalle):
 *   - Portabilidades de mercados sin antigüedad → se toman como ≥90 días.
 *   - Ventas postpago de multimarca → se toman como CHIP (sin equipo); no se distingue línea adicional.
 *   - Postpago sin plan → S/ 29.90.
 * Para cambiar montos o cuotas: edita RMM_CFG y RMM_T aquí abajo.
 * ===================================================================== */
(function(){
const RMM_CFG={
  // Reglas de la circular que en la práctica (pago de nov 2026) NO se aplicaron. El usuario eligió calcular "como noviembre".
  // Para volver a la circular: poner true / coordTasaFija:null.
  aplicarMinimo:false,            // asesor: mínimo de S/ 700 de CF
  aplicarRecarga:false,           // ±10% por cuota de recarga (asesor, supervisor y coordinador)
  aplicarMinimosSup:false,        // supervisor: mínimo 40 postpago y 5 HFC
  coordTasaFija:0.05,             // coordinador: % fijo sobre CF de mercados (desde 90% de la cuota); null = tramos 3/5/8%
  // La movilidad (asesor 300 / supervisora 350) es fija y NO se suma a la comisión estimada.
  minFacturacion:700,             // asesor: mínimo de CF (mercados + postpago multimarca) para comisionar
  cuotaRecargaAsesor:13000,       // por asesor; supervisor y coordinador = 13,000 × N° asesores
  supMinPostpago:40, supMinHfc:5, // supervisor: objetivos mínimos del equipo
  coordCuotaCF:4000,              // coordinador: cuota mensual de CF del equipo (Gestión MM)
  tpcCuotaCF:4000,                // coordinador: objetivo de facturación de la Gestión TPC (San Felipe)
  tpcTramos:[[1.3,500],[1,250],[0.9,120]] // coordinador: bono TPC (San Felipe) por cumplimiento de CF
};
// Montos por banda de cargo fijo: <39.80 | 39.90-49.80 | 49.90-55.80 | 55.90-69.80 | 69.90-95.80 | ≥95.90
const RMM_T={
  ase:{ altaPre:0.5, portPre:5, postAlta:[4,8,10,12,20,25], postPort90:[8,10,15,20,30,40],
        mmAlta:[2,3,4,8,10,12], mmPort90:[3,4.5,6,12,15,18] },
  sup:{ altaPre50:10, portPre:1, postAlta:[1.2,2.4,3,3.6,6,7.5], postPort90:[2.4,3,4.5,6,9,12],
        mmAlta:[1.5,2.5,3.5,5,6,7], mmPort90:[2.25,3.75,5.25,7.5,9,10.5] },
  coo:{ mmAlta:[1,1.8,2,3,4,5], mmPort90:[1.5,2.7,3,4.5,6,7.5] }
};
function banda(cf){ cf=+cf||29.9; return cf<39.85?0:cf<49.85?1:cf<55.85?2:cf<69.85?3:cf<95.85?4:5; }
// HFC/FTTH en mercados (asesor). Columnas: CF ≤100 | >100 | >199 | >300. El supervisor cobra el 30%.
function hfcAsesor(play,cf){ const c=cf>300?3:cf>199?2:cf>100?1:0;
  const t={1:[10,15,20,20],2:[25,60,70,100],3:[100,100,150,200]}; return (t[play]||t[1])[c]; }
function nTok(s){ return String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z ]/g,' ').split(/\s+/).filter(t=>t.length>2); }
function nDoc(x){ const s=String(x==null?'':x).replace(/\D/g,''); return s?String(parseInt(s,10)):''; }
function num(v){ if(typeof v==='number'&&isFinite(v)) return v; const m=String(v==null?'':v).replace(',','.').match(/\d+(\.\d+)?/); return m?parseFloat(m[0]):0; }

// ---------- Lectura del Excel de Multimarca (BASE, MAESTRO_MM, PLANES) ----------
function desdeLibro(wb){
  const J=n=>wb.Sheets[n]?XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null}):[];
  const base=J('BASE'), mae=J('MAESTRO_MM'), pl=J('PLANES');
  const D={mkt:[], mm:[], maxdMM:{}, maxdMkt:{}, vendDe:{}};
  // MAESTRO_MM: cliente (DNI) → vendedor (y sus DNI de reemplazo)
  const hM=(mae[0]||[]).map(x=>String(x||'').toUpperCase()), iRp=hM.findIndex(x=>x.indexOf('REEMPLAZ')>=0);
  for(let i=1;i<mae.length;i++){ const r=mae[i]; if(!r||!r[0]) continue; const v=String(r[4]||'').trim(), dn=nDoc(r[0]); if(!dn) continue;
    D.vendDe[dn]=v; if(iRp>=0&&r[iRp]!=null) String(r[iRp]).split(/[,;\/\s]+/).map(nDoc).filter(Boolean).forEach(x=>{ if(!D.vendDe[x]) D.vendDe[x]=v; }); }
  // BASE: ventas de los multimarcas (biometría aislada). Para comisión solo cuentan las POSTPAGO.
  const H=(base[0]||[]).map(x=>String(x||'').toUpperCase()), ix=n=>H.indexOf(n);
  const iF=ix('FECHA_VENTA'), iM=ix('MODALIDAD_VENTA'), iO=ix('OPERACION_VENTA'), iMC=ix('MODALIDAD_CEDENTE'), iA=ix('ANTIGUEDAD_CEDENTE'), iP=ix('PLAN_COMERCIAL'), iD=ix('DNI_MULTIMARCA');
  for(let i=1;i<base.length;i++){ const r=base[i], fv=r[iF]; if(typeof fv!=='string') continue;
    const m=fv.match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/); if(!m) continue; const k=(+m[1])*100+(+m[2]), d=+m[3];
    if(d>(D.maxdMM[k]||0)) D.maxdMM[k]=d;
    if(String(r[iM]||'').toUpperCase().indexOf('POST')<0) continue;
    const port=String(r[iO]||'').toUpperCase().indexOf('PORT')>=0, dePost=String(r[iMC]||'').toUpperCase().indexOf('POST')>=0, menor=String(r[iA]||'').toUpperCase().indexOf('MENOR')>=0;
    const pm=String(iP>=0&&r[iP]!=null?r[iP]:'').match(/(\d+(?:[.,]\d+)?)\s*$/);
    D.mm.push({k,d,dn:nDoc(r[iD]),p90:port&&dePost&&!menor,cf:pm?parseFloat(pm[1].replace(',','.')):29.9}); }
  // PLANES: ventas de los asesores en mercados
  if(pl.length){ const h=(pl[0]||[]).map(x=>String(x||'').toUpperCase().trim()), c=n=>h.findIndex(x=>x.indexOf(n)>=0);
    const cF=c('FECHA'), cA=c('ASESOR'), cPr=c('PRODUCTO'), cMo=c('MODALIDAD'), cCa=c('CAMPA'), cCF=c('CARGO FIJO');
    for(let i=1;i<pl.length;i++){ const r=pl[i]; if(!r||!(r[cF] instanceof Date)||!r[cA]) continue;
      const k=r[cF].getFullYear()*100+r[cF].getMonth()+1, d=r[cF].getDate(); if(d>(D.maxdMkt[k]||0)) D.maxdMkt[k]=d;
      const prod=String(r[cPr]||'').toUpperCase(), mod=String(r[cMo]||'').toUpperCase(), camp=String(r[cCa]||'').toUpperCase(), cf=num(r[cCF]);
      let tipo='';
      if(prod.indexOf('FIJA')>=0||mod.indexOf('PLAY')>=0) tipo='hfc';
      else if(camp.indexOf('PORT')>=0) tipo=mod.indexOf('POST')>=0?'postPort':'portPre';
      else if(camp.indexOf('POST')>=0||mod.indexOf('POST')>=0) tipo='postAlta';
      else if(mod.indexOf('PRE')>=0||camp.indexOf('PRE')>=0) tipo='altaPre';
      if(!tipo) continue;
      D.mkt.push({k,d,as:String(r[cA]).trim(),tipo,cf:tipo==='hfc'?cf:(tipo.indexOf('post')===0?(cf||29.9):0),play:(mod.match(/(\d)\s*PLAY/)||[])[1]|0||1}); } }
  return D;
}
// Recargas: misma lectura que la vista de vendedores (tabla "Etiquetas de fila" con VENTA y CUOTA)
const MESES={enero:1,febrero:2,marzo:3,abril:4,mayo:5,junio:6,julio:7,agosto:8,septiembre:9,setiembre:9,octubre:10,noviembre:11,diciembre:12};
function leerRecarga(rows){
  const nr=v=>(typeof v==='number'&&isFinite(v))?v:((typeof v==='string'&&v.trim()!==''&&!isNaN(parseFloat(v)))?parseFloat(v):null);
  let mes=0,dia=null,dm=null;
  for(let r=0;r<Math.min(rows.length,8)&&!mes;r++){ const row=rows[r]||[]; if(row.findIndex(c=>String(c||'').trim().toUpperCase()==='AVANCE')<0) continue;
    const nx=rows[r+1]||[]; row.forEach((c,j)=>{ const k=String(c||'').trim().toUpperCase(); if(k==='AVANCE')dia=nr(nx[j]); if(k==='MES')mes=MESES[String(nx[j]||'').trim().toLowerCase()]||0; if(k==='DIAS')dm=nr(nx[j]); }); }
  for(let r=0;r<rows.length;r++){ const row=rows[r]||[];
    for(let c=0;c<row.length;c++){ if(row[c]!=='Etiquetas de fila') continue;
      const cols={}; for(let cc=c+1;cc<row.length&&row[cc]!=null&&row[cc]!=='';cc++) cols[String(row[cc]).trim().toUpperCase()]=cc;
      if(cols.CUOTA==null||cols.VENTA==null) continue;
      const filas=[]; for(let rr=r+1;rr<rows.length;rr++){ const et=rows[rr]&&rows[rr][c]; if(et==null||et===''||String(et).trim().toUpperCase()==='TOTAL GENERAL') break;
        filas.push({et:String(et).trim(),venta:nr(rows[rr][cols.VENTA])||0,cuota:nr(rows[rr][cols.CUOTA])}); }
      return {mes,dia,dm,filas}; } }
  return null;
}
let _carga=null;
function xlsxListo(){ return window.XLSX?Promise.resolve():new Promise((ok,ko)=>{ const s=document.createElement('script'); s.src='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js'; s.onload=ok; s.onerror=ko; document.head.appendChild(s); }); }
// Carga ambos Excel (una sola vez). La vista de vendedores le pasa los suyos con usar() para no bajarlos dos veces.
function cargar(){
  if(_carga) return _carga;
  _carga=xlsxListo().then(()=>Promise.all([
    RMM.datos?Promise.resolve(RMM.datos):fetch(encodeURI('CONTROL_MULTIMARCA_BLAZEL.xlsx')+'?t='+Date.now(),{cache:'no-store'}).then(r=>r.arrayBuffer())
      .then(b=>desdeLibro(XLSX.read(new Uint8Array(b),{type:'array',sheets:['BASE','MAESTRO_MM','PLANES'],cellDates:true}))),
    RMM.recarga?Promise.resolve(RMM.recarga):fetch(encodeURI('VENTAS CRL 2026.xlsx')+'?t='+Date.now(),{cache:'no-store'}).then(r=>r.arrayBuffer())
      .then(b=>{ const w=XLSX.read(new Uint8Array(b),{type:'array',sheets:['VENTAS']}); return w.Sheets.VENTAS?leerRecarga(XLSX.utils.sheet_to_json(w.Sheets.VENTAS,{header:1,raw:true,defval:null})):null; }).catch(()=>null)
  ])).then(([d,rc])=>{ RMM.datos=d; RMM.recarga=rc; return RMM; }).catch(e=>{ _carga=null; throw e; });
  return _carga;
}

// ---------- Proyección al cierre ----------
function diasMes(k){ return new Date(Math.floor(k/100),k%100,0).getDate(); }
function factores(k,o){ o=o||{}; const D=RMM.datos||{maxdMM:{},maxdMkt:{}}, rc=RMM.recarga;
  const dm=diasMes(k), hoyK=new Date().getFullYear()*100+new Date().getMonth()+1, cerrado=k<hoyK;
  const fMkt=o.fMkt||(cerrado||!D.maxdMkt[k]?1:dm/D.maxdMkt[k]);
  const fMM=cerrado||!D.maxdMM[k]?1:dm/D.maxdMM[k];
  const fRec=(rc&&rc.mes===k%100&&rc.dia>0&&rc.dm>rc.dia&&!cerrado)?rc.dm/rc.dia:1;
  return {fMkt:Math.max(1,fMkt),fMM:Math.max(1,fMM),fRec};
}
// Recarga de un vendedor (su fila en VENTAS: "VEND <zona> NOMBRE")
function recargaDe(vend,k){ const rc=RMM.recarga; if(!rc||rc.mes!==k%100) return null;
  const vt=nTok(vend); let best=null,bs=0,emp=false;
  rc.filas.forEach(f=>{ const sc=vt.filter(t=>nTok(f.et).includes(t)).length; if(sc>bs){bs=sc;best=f;emp=false;} else if(sc===bs&&sc>0) emp=true; });
  return bs>=1&&!emp?best:null; } // con 1 sola palabra en común vale si nadie más la comparte (ej. ROSADO)
// ¿Las ventas de mercado de "nombreCorto" (PLANES, ej. "ALBERTO ROJAS") son de "vend"? Gana quien más palabras comparte.
function esDe(nombreCorto,vend,equipo){ const a=nTok(nombreCorto);
  const sc=v=>nTok(v).filter(t=>a.includes(t)).length; const mi=sc(vend); if(!mi) return false;
  return !(equipo||[]).some(v=>v!==vend&&sc(v)>=mi); }
const s2=v=>Math.round(v*100)/100, fm=v=>'S/ '+Math.round(v).toLocaleString('es-PE');

// ---------- ASESOR ----------
// Columnas iguales al cuadro de comisiones de Blazel: HFC · Postpago · Prepago (mercados) · Multimarcas · Bono recarga · Total
// opts: {equipo:[nombres], esMio:(dn)=>bool, fMkt}
function asesor(vend,k,opts){ opts=opts||{}; const D=RMM.datos; if(!D) return null; const T=RMM_T.ase, F=factores(k,opts);
  const mk=D.mkt.filter(r=>r.k===k&&esDe(r.as,vend,opts.equipo));
  const esMio=opts.esMio||(dn=>{ const v=D.vendDe[dn]; return !!v&&nTok(vend).filter(t=>nTok(v).includes(t)).length>=2; });
  const mm=D.mm.filter(r=>r.k===k&&esMio(r.dn));
  let hfc=0,post=0,pre=0,cfMkt=0; const n={altaPre:0,portPre:0,postAlta:0,postPort:0,hfc:0};
  mk.forEach(r=>{ n[r.tipo]++;
    // Como en el cálculo de Blazel (nov 2026): la porta prepago ≥90 días va en la columna "Post" (hoja Móvil_ASESOR); "Pre" son solo altas
    if(r.tipo==='altaPre') pre+=T.altaPre; else if(r.tipo==='portPre') post+=T.portPre;
    else if(r.tipo==='postAlta'){ post+=T.postAlta[banda(r.cf)]; cfMkt+=r.cf; }
    else if(r.tipo==='postPort'){ post+=T.postPort90[banda(r.cf)]; cfMkt+=r.cf; }
    else if(r.tipo==='hfc'){ hfc+=hfcAsesor(r.play,r.cf); cfMkt+=r.cf; } });
  let c2=0,cfMM=0; mm.forEach(r=>{ c2+=(r.p90?T.mmPort90:T.mmAlta)[banda(r.cf)]; cfMM+=r.cf; });
  const rc=recargaDe(vend,k), cuotaRec=rc&&rc.cuota?rc.cuota:RMM_CFG.cuotaRecargaAsesor;
  const calc=(fa,fb,fr)=>{ const fact=cfMkt*fa+cfMM*fb, activa=!RMM_CFG.aplicarMinimo||fact>=RMM_CFG.minFacturacion;
    const col={hfc:hfc*fa,post:post*fa,pre:pre*fa,mm:c2*fb}, base=activa?col.hfc+col.post+col.pre+col.mm:0;
    const recProy=rc?rc.venta*fr:0, cumple=rc?recProy>=cuotaRec:false, total=RMM_CFG.aplicarRecarga?base*(cumple?1.1:0.9):base;
    return {fact,activa,col,base,recProy,cumple,rec:total-base,total}; };
  const hoy=calc(1,1,1), cierre=calc(F.fMkt,F.fMM,F.fRec);
  return {tipo:'ase',quien:vend,k,F,n,nMM:mm.length,cuotaRec,tieneRec:!!rc,hoy,cierre};
}
// ---------- SUPERVISORA (todo el equipo) ----------
function supervisor(k,opts){ opts=opts||{}; const D=RMM.datos; if(!D) return null; const T=RMM_T.sup, F=factores(k,opts);
  const mk=D.mkt.filter(r=>r.k===k), mm=D.mm.filter(r=>r.k===k);
  const n={altaPre:0,portPre:0,post:0,hfc:0}; let cPost=0,cHfc=0,cPort=0;
  mk.forEach(r=>{ if(r.tipo==='altaPre') n.altaPre++; else if(r.tipo==='portPre'){ n.portPre++; cPort+=T.portPre; }
    else if(r.tipo==='postAlta'){ n.post++; cPost+=T.postAlta[banda(r.cf)]; } else if(r.tipo==='postPort'){ n.post++; cPost+=T.postPort90[banda(r.cf)]; }
    else if(r.tipo==='hfc'){ n.hfc++; cHfc+=hfcAsesor(r.play,r.cf)*0.3; } });
  let c2=0; mm.forEach(r=>{ c2+=(r.p90?T.mmPort90:T.mmAlta)[banda(r.cf)]; });
  const rc=RMM.recarga&&RMM.recarga.mes===k%100?RMM.recarga:null;
  const recV=rc?rc.filas.reduce((s,f)=>s+f.venta,0):0, recC=rc?rc.filas.reduce((s,f)=>s+(f.cuota||0),0):0;
  // En el cálculo de Blazel las portas prepago ≥90 están en la hoja Móvil y cuentan para el mínimo de postpago
  const calc=(fa,fb,fr)=>{ const sinMin=!RMM_CFG.aplicarMinimosSup, okPost=sinMin||(n.post+n.portPre)*fa>=RMM_CFG.supMinPostpago, okHfc=sinMin||n.hfc*fa>=RMM_CFG.supMinHfc;
    const col={hfc:okHfc?cHfc*fa:0, post:(okPost?cPost*fa:0)+cPort*fa, pre:Math.floor(n.altaPre*fa/50)*T.altaPre50, mmHfc:0, mmPost:c2*fb};
    const base=col.hfc+col.post+col.pre+col.mmHfc+col.mmPost, recProy=recV*fr, cumple=recC>0&&recProy>=recC, total=RMM_CFG.aplicarRecarga?base*(cumple?1.1:0.9):base;
    return {okPost,okHfc,col,base,recProy,cumple,rec:total-base,total,nPost:(n.post+n.portPre)*fa,nHfc:n.hfc*fa,nPre:n.altaPre*fa,nMM:mm.length*fb}; };
  const hoy=calc(1,1,1), cierre=calc(F.fMkt,F.fMM,F.fRec);
  return {tipo:'sup',k,F,n,nMM:mm.length,recC,hoy,cierre};
}
// ---------- COORDINADORA (Gestión MM + Gestión TPC) ----------
// opts.tpc = {fact: facturación CF proyectada de la tienda (San Felipe)}
function coordinador(k,opts){ opts=opts||{}; const D=RMM.datos; if(!D) return null; const T=RMM_T.coo, F=factores(k,opts);
  const mk=D.mkt.filter(r=>r.k===k), mm=D.mm.filter(r=>r.k===k);
  const cfPost=mk.reduce((s,r)=>s+(r.tipo==='postAlta'||r.tipo==='postPort'?r.cf:0),0), cfHfc=mk.reduce((s,r)=>s+(r.tipo==='hfc'?r.cf:0),0), cfMM=mm.reduce((s,r)=>s+r.cf,0);
  let c2=0; mm.forEach(r=>{ c2+=(r.p90?T.mmPort90:T.mmAlta)[banda(r.cf)]; });
  const rc=RMM.recarga&&RMM.recarga.mes===k%100?RMM.recarga:null;
  const recV=rc?rc.filas.reduce((s,f)=>s+f.venta,0):0, recC=rc?rc.filas.reduce((s,f)=>s+(f.cuota||0),0):0;
  const tpcFact=opts.tpc&&isFinite(opts.tpc.fact)?opts.tpc.fact:null;
  const calc=(fa,fb,fr,conTpc)=>{ const fact=(cfPost+cfHfc)*fa+cfMM*fb, pct=fact/RMM_CFG.coordCuotaCF;
    const tasa=RMM_CFG.coordTasaFija!=null?(pct>=0.9?RMM_CFG.coordTasaFija:0):pct>=1.3?0.08:pct>=1?0.05:pct>=0.9?0.03:0, fMMp=pct>=1?1:pct>=0.9?0.9:0;
    const col={hfc:tasa*cfHfc*fa, post:tasa*cfPost*fa, pre:0, mmHfc:0, mmPost:c2*fb*fMMp};
    const tpcPct=conTpc&&tpcFact!=null?tpcFact/RMM_CFG.tpcCuotaCF:null;
    const bono=tpcPct==null?0:((RMM_CFG.tpcTramos.find(([p])=>tpcPct>=p)||[0,0])[1]);
    const base=col.hfc+col.post+col.mmPost+bono, recProy=recV*fr, cumple=recC>0&&recProy>=recC, total=RMM_CFG.aplicarRecarga?base*(cumple?1.1:0.9):base;
    return {fact,pct,tasa,col,tpcFact:conTpc?tpcFact:null,tpcPct,bono,base,recProy,cumple,rec:total-base,total}; };
  const hoy=calc(1,1,1,false), cierre=calc(F.fMkt,F.fMM,F.fRec,true);
  return {tipo:'coo',k,F,recC,hoy,cierre};
}
// ---------- Equipo completo (para los cuadros de Gracie / Amparo) ----------
function tituloNombre(s){ return String(s).toLowerCase().replace(/\b\p{L}/gu,c=>c.toUpperCase()); }
function equipo(k,opts){ const D=RMM.datos; if(!D) return [];
  const sup=nTok('GRACIE MANRIQUE'), nombres=[];
  const add=nm=>{ const t=nTok(nm); if(!t.length||t.filter(x=>sup.includes(x)).length>=1&&t.includes('GRACIE')) return;
    if(nombres.some(o=>nTok(o).filter(x=>t.includes(x)).length>=2)) return; nombres.push(nm); };
  D.mkt.filter(r=>r.k===k).forEach(r=>add(String(r.as).trim().toUpperCase()));
  const rc=RMM.recarga; if(rc&&rc.mes===k%100) rc.filas.filter(f=>f.cuota).forEach(f=>add(nTok(f.et).filter(t=>!['VEND','SUP'].includes(t)).join(' ')));
  return nombres.map(nm=>{ const r=asesor(nm,k,Object.assign({},opts,{equipo:nombres})); r.nombre=tituloNombre(nm); return r; })
    .sort((a,b)=>a.nombre.localeCompare(b.nombre,'es'));
}

// ---------- Presentación ----------
const CSS_T='width:100%;border-collapse:collapse;font-size:12px;margin:6px 0 14px';
const th=(t,x)=>`<th style="background:#dce9f5;border:1px solid #b8c9da;padding:5px 6px;font-weight:700;text-align:center${x||''}">${t}</th>`;
const td=(t,x)=>`<td style="border:1px solid #d5dde6;padding:5px 6px;text-align:right;white-space:nowrap${x||''}">${t}</td>`;
const sol=v=>Math.abs(v)<0.5?'S/ -':'S/ '+v.toLocaleString('es-PE',{minimumFractionDigits:2,maximumFractionDigits:2});
const signo=v=>Math.abs(v)<0.5?'S/ -':(v<0?'− ':'+ ')+sol(Math.abs(v)).replace('S/ ','S/ ');
function txtRec(quien,proy,cuota,cumple,hay){ const x=hay===false?'sin dato':fm(proy);
  return RMM_CFG.aplicarRecarga?(cumple?'✅':'❌')+' Recarga '+quien+': ≈ '+x+' de '+fm(cuota)+' ('+(cumple?'+10%':'−10%')+')'
    :'Recarga '+quien+': ≈ '+x+' de '+fm(cuota)+' (solo referencia: no suma ni resta, como en noviembre)'; }
function filaAsesor(r,nombre,bold){ const C=r.cierre, c=C.col, b=bold?';font-weight:700;background:#eef4fa':'';
  return `<tr>${td(nombre+(C.activa||!RMM_CFG.aplicarMinimo?'':' <span title="No llega al mínimo de S/ '+RMM_CFG.minFacturacion+' de cargo fijo" style="color:#b42318">❌</span>'),';text-align:left'+b)}${td(sol(c.hfc),b)}${td(sol(c.post),b)}${td(sol(c.pre),b)}${td(sol(c.mm),b)}${td(signo(C.rec),b+';color:'+(C.rec<0?'#b42318':'#1a7f3c'))}${td(sol(C.total),';font-weight:700'+b)}</tr>`; }
const cabAsesor=`<tr>${th('Asesor',';text-align:left')}${th('RRMM - HFC')}${th('RRMM - Post')}${th('RRMM - Pre')}${th('Multimarcas')}${th('Bono recarga')}${th('TOTAL')}</tr>`;
function cuadroAsesores(eq){ if(!eq.length) return '';
  const s=k=>eq.reduce((a,r)=>a+(k==='rec'?r.cierre.rec:k==='total'?r.cierre.total:(r.cierre.activa?r.cierre.col[k]:0)),0);
  const tot={cierre:{activa:true,col:{hfc:s('hfc'),post:s('post'),pre:s('pre'),mm:s('mm')},rec:s('rec'),total:s('total')}};
  return `<h4 style="margin:4px 0">Asesores RRMM</h4><div style="overflow-x:auto"><table style="${CSS_T}">${cabAsesor}${eq.map(r=>filaAsesor(r,r.nombre)).join('')}${filaAsesor(tot,'Total general',1)}</table></div>
   ${RMM_CFG.aplicarMinimo?`<div style="font-size:11px;color:#777;margin:-8px 0 14px">❌ = a fin de mes no llegaría al mínimo de S/ ${RMM_CFG.minFacturacion} de cargo fijo (mercados + multimarca): sin ese mínimo no cobra.</div>`:''}`; }
function cuadroSupervisor(r){ const C=r.cierre,c=C.col, b=';font-weight:700;background:#fff7c2';
  return `<h4 style="margin:4px 0">1) Cálculo Supervisor</h4><div style="overflow-x:auto"><table style="${CSS_T}">
   <tr>${th('',';background:none;border:none')}${th('Gestión Asesores RRMM','" colspan="3')}${th('Gestión Multimarcas','" colspan="2')}${th('Recargas')}${th('',';background:none;border:none')}</tr>
   <tr>${th('Supervisor',';text-align:left')}${th('Comisión HFC')}${th('Comisión Postpago')}${th('Comisión Prepago')}${th('Comisión HFC')}${th('Comisión Postpago')}${th('Bono recarga')}${th('TOTAL')}</tr>
   <tr>${td('Gracie Manrique',';text-align:left')}${td(sol(c.hfc))}${td(sol(c.post))}${td(sol(c.pre))}${td(sol(c.mmHfc))}${td(sol(c.mmPost))}${td(signo(C.rec),';color:'+(C.rec<0?'#b42318':'#1a7f3c'))}${td(sol(C.total),b)}</tr></table></div>
   <div style="font-size:11px;color:#555;margin:-8px 0 14px;line-height:1.5">
   Postpago del equipo: ≈ ${Math.round(C.nPost)} líneas · HFC: ≈ ${Math.round(C.nHfc)} instalados (se paga el 30% de lo del asesor) ·
   Prepago: ≈ ${Math.round(C.nPre)} altas (S/ 10 por cada 50) · ${txtRec('del equipo',C.recProy,r.recC,C.cumple)}</div>`; }
function cuadroCoordinador(r){ const C=r.cierre,c=C.col, b=';font-weight:700;background:#fff7c2', pc=v=>v==null?'-':(v*100).toFixed(2)+'%';
  const totMM=c.hfc+c.post+c.mmPost;
  return `<h4 style="margin:4px 0">2) Cálculo Coordinador</h4><div style="overflow-x:auto"><table style="${CSS_T}">
   <tr>${th('',';background:none;border:none" colspan="4')}${th('Gestión Asesores RRMM','" colspan="3')}${th('Gestión Multimarcas','" colspan="2')}${th('Bono TPC')}${th('Recargas')}${th('',';background:none;border:none')}</tr>
   <tr>${th('Gestión',';text-align:left')}${th('Objetivo Facturación')}${th('Facturación Vendida')}${th('% Cumple')}${th('Comisión HFC')}${th('Comisión Postpago')}${th('Comisión Prepago')}${th('Comisión HFC')}${th('Comisión Postpago')}${th('Bono')}${th('Bono recarga')}${th('TOTAL')}</tr>
   <tr>${td('Gestión MM',';text-align:left')}${td(sol(RMM_CFG.coordCuotaCF))}${td(sol(C.fact))}${td(pc(C.pct))}${td(sol(c.hfc))}${td(sol(c.post))}${td(sol(0))}${td(sol(0))}${td(sol(c.mmPost))}${td(sol(0))}${td('','" rowspan="2')}${td(sol(totMM))}</tr>
   <tr>${td('Gestión TPC',';text-align:left')}${td(sol(RMM_CFG.tpcCuotaCF))}${td(C.tpcFact==null?'sin dato':sol(C.tpcFact))}${td(pc(C.tpcPct))}${td(sol(0))}${td(sol(0))}${td(sol(0))}${td(sol(0))}${td(sol(0))}${td(sol(C.bono))}${td(sol(C.bono))}</tr>
   <tr>${td('Total general',';text-align:left;font-weight:700')}${td('','" colspan="3')}${td(sol(c.hfc),';font-weight:700')}${td(sol(c.post),';font-weight:700')}${td(sol(0),';font-weight:700')}${td(sol(0),';font-weight:700')}${td(sol(c.mmPost),';font-weight:700')}${td(sol(C.bono),';font-weight:700')}${td(signo(C.rec),';font-weight:700;color:'+(C.rec<0?'#b42318':'#1a7f3c'))}${td(sol(C.total),b)}</tr></table></div>
   <div style="font-size:11px;color:#555;margin:-8px 0 14px;line-height:1.5">Gestión MM: ${C.tasa?Math.round(C.tasa*100)+'% del cargo fijo de mercados':'menos del 90%: no paga mercados'}; multimarcas ${C.pct>=1?'al 100%':C.pct>=0.9?'al 90%':'no paga (menos del 90%)'}.
   Bono TPC: 120 / 250 / 500 desde 90% / 100% / 130%. ${txtRec('del equipo',C.recProy,r.recC,C.cumple)}.</div>`; }
const NOTA=`<div style="font-size:11px;color:#888;border-top:1px solid #eee;padding-top:8px;line-height:1.5">Estimado a fin de mes si el equipo sigue al ritmo de hoy, con las mismas reglas con que se pagó noviembre.
  Lo que se paga depende de las ventas validadas. Ojo: el Excel de multimarca casi no trae el plan de cada línea, así que la columna Multimarcas se calcula con el plan más bajo y puede salir por debajo de lo real.</div>`;

// Ventana con los cuadros (mismo formato que el cálculo de comisiones de Blazel)
function abrirCuadros(titulo,html){
  let m=document.getElementById('rmmModal'); if(m) m.remove();
  document.body.insertAdjacentHTML('beforeend',`<div id="rmmModal" style="position:fixed;inset:0;z-index:9999;background:rgba(0,0,0,.45);display:flex;align-items:flex-start;justify-content:center;padding:4vh 10px;overflow:auto" onclick="if(event.target===this)this.remove()">
   <div style="background:#fff;border-radius:14px;max-width:1000px;width:100%;padding:16px 18px;box-shadow:0 20px 50px rgba(0,0,0,.3);color:#222;font-family:inherit">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px"><b style="font-size:16px">💰 ${titulo}</b>
     <button onclick="document.getElementById('rmmModal').remove()" style="border:none;background:#eee;border-radius:8px;padding:6px 12px;cursor:pointer;font-weight:700">✕ Cerrar</button></div>${html}${NOTA}</div></div>`);
}
// Tarjeta KPI (mismo estilo de las demás). alClic = código JS que se ejecuta al tocarla.
let _id=0;
function tarjeta(titulo,r,alClic){
  if(!r) return '';
  const id='rmmd'+(++_id), c=r.cierre.total>0?'green':'amber';
  RMM._clic[id]=alClic||(()=>abrirCuadros(titulo+' — estimado a fin de mes', r.tipo==='ase'
     ? `<div style="overflow-x:auto"><table style="${CSS_T}">${cabAsesor}${filaAsesor(r,tituloNombre(r.quien),1)}</table></div>
        <div style="font-size:11.5px;color:#555;line-height:1.6">${RMM_CFG.aplicarMinimo?(r.cierre.activa?'✅':'❌')+' Cargo fijo a fin de mes ≈ '+fm(r.cierre.fact)+' (mínimo '+fm(RMM_CFG.minFacturacion)+(r.cierre.activa?'':': sin ese mínimo no cobra')+').':'Cargo fijo a fin de mes ≈ '+fm(r.cierre.fact)+'.'}<br>
        ${txtRec('a fin de mes',r.cierre.recProy,r.cuotaRec,r.cierre.cumple,r.tieneRec)}.<br>
        Lleva hoy: ${r.n.altaPre} altas prepago, ${r.n.postAlta+r.n.postPort} postpago, ${r.n.hfc} HFC en mercados y ${r.nMM} líneas postpago de su cartera multimarca.</div>`
     : r.tipo==='sup'?cuadroSupervisor(r):cuadroCoordinador(r)));
  return `<div class="kpi ${c}" style="cursor:pointer" onclick="RMM._clic['${id}']()" title="Toca para ver el detalle">
    <div class="lbl">💰 ${titulo}</div><div class="val">${fm(r.cierre.total)}</div>
    <div class="sub">estimado a fin de mes · <u>ver detalle</u></div></div>`;
}
const RMM={CFG:RMM_CFG,T:RMM_T,desdeLibro,leerRecarga,cargar,asesor,supervisor,coordinador,equipo,tarjeta,abrirCuadros,cuadroAsesores,cuadroSupervisor,cuadroCoordinador,factores,datos:null,recarga:null,_clic:{},
  usar(datos,recarga){ if(datos) RMM.datos=datos; if(recarga) RMM.recarga=recarga; }};
window.RMM=RMM;
})();
