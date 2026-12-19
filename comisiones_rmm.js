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
  movAsesor:300, movSup:350,      // bono de movilidad (fijo, aparte de la comisión)
  minFacturacion:700,             // asesor: mínimo de CF (mercados + postpago multimarca) para comisionar
  cuotaRecargaAsesor:13000,       // por asesor; supervisor y coordinador = 13,000 × N° asesores
  supMinPostpago:40, supMinHfc:5, // supervisor: objetivos mínimos del equipo
  coordCuotaCF:4000,              // coordinador: cuota mensual de CF del equipo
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
const s2=v=>Math.round(v*100)/100;

// ---------- ASESOR ----------
// opts: {equipo:[nombres de vendedores], esMio:(dn)=>bool, fMkt}
function asesor(vend,k,opts){ opts=opts||{}; const D=RMM.datos; if(!D) return null; const T=RMM_T.ase, F=factores(k,opts);
  const mk=D.mkt.filter(r=>r.k===k&&esDe(r.as,vend,opts.equipo));
  const esMio=opts.esMio||(dn=>{ const v=D.vendDe[dn]; return !!v&&nTok(vend).filter(t=>nTok(v).includes(t)).length>=2; });
  const mm=D.mm.filter(r=>r.k===k&&esMio(r.dn));
  let c1=0,cfMkt=0; const n={altaPre:0,portPre:0,postAlta:0,postPort:0,hfc:0};
  mk.forEach(r=>{ n[r.tipo]++;
    if(r.tipo==='altaPre') c1+=T.altaPre; else if(r.tipo==='portPre') c1+=T.portPre;
    else if(r.tipo==='postAlta'){ c1+=T.postAlta[banda(r.cf)]; cfMkt+=r.cf; }
    else if(r.tipo==='postPort'){ c1+=T.postPort90[banda(r.cf)]; cfMkt+=r.cf; }
    else if(r.tipo==='hfc'){ c1+=hfcAsesor(r.play,r.cf); cfMkt+=r.cf; } });
  let c2=0,cfMM=0; mm.forEach(r=>{ c2+=(r.p90?T.mmPort90:T.mmAlta)[banda(r.cf)]; cfMM+=r.cf; });
  const rc=recargaDe(vend,k), recProy=rc?rc.venta*F.fRec:0, cuotaRec=rc&&rc.cuota?rc.cuota:RMM_CFG.cuotaRecargaAsesor;
  const calc=(fa,fb,fr)=>{ const fact=cfMkt*fa+cfMM*fb, activa=fact>=RMM_CFG.minFacturacion, base=activa?c1*fa+c2*fb:0;
    const cumple=rc?rc.venta*fr>=cuotaRec:false; return {fact,activa,base,cumple,total:base*(cumple?1.1:0.9)}; };
  const hoy=calc(1,1,1), cierre=calc(F.fMkt,F.fMM,F.fRec);
  return {quien:vend,k,F,n,nMM:mm.length,c1:s2(c1),c2:s2(c2),cfMkt:s2(cfMkt),cfMM:s2(cfMM),rec:rc,recProy,cuotaRec,hoy,cierre,mov:RMM_CFG.movAsesor,
    desglose:[
      ['Mercados (Comp. 1)',`${n.altaPre} altas prepago · ${n.portPre} port. prepago · ${n.postAlta+n.postPort} postpago · ${n.hfc} HFC`,c1*F.fMkt],
      ['Multimarcas (Comp. 2)',`${mm.length} líneas postpago de su cartera`,c2*F.fMM],
      ['Condición S/ '+RMM_CFG.minFacturacion,`CF al cierre ≈ S/ ${Math.round(cierre.fact)} ${cierre.activa?'✅ cumple':'❌ no llega: sin comisión'}`,null],
      ['Recargas (Comp. 3)',rc?`al cierre ≈ S/ ${Math.round(recProy)} de ${cuotaRec} → ${cierre.cumple?'+10%':'−10%'}`:'sin dato de recarga → −10%',null]]};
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
  const calc=(fa,fb,fr)=>{ const pre=Math.floor(n.altaPre*fa/50)*T.altaPre50, okPost=n.post*fa>=RMM_CFG.supMinPostpago, okHfc=n.hfc*fa>=RMM_CFG.supMinHfc;
    const c1=pre+cPort*fa+(okPost?cPost*fa:0)+(okHfc?cHfc*fa:0), cumple=recC>0&&recV*fr>=recC, base=c1+c2*fb;
    return {c1,okPost,okHfc,cumple,base,total:base*(cumple?1.1:0.9)}; };
  const hoy=calc(1,1,1), cierre=calc(F.fMkt,F.fMM,F.fRec);
  return {k,F,n,nMM:mm.length,recV,recC,hoy,cierre,mov:RMM_CFG.movSup,
    desglose:[
      ['Mercados (Comp. 1)',`${Math.round(n.altaPre*F.fMkt)} altas prepago (S/ ${T.altaPre50} c/50) · ${Math.round(n.post*F.fMkt)} postpago ${cierre.okPost?'✅':'❌ mín. '+RMM_CFG.supMinPostpago} · ${Math.round(n.hfc*F.fMkt)} HFC ${cierre.okHfc?'✅':'❌ mín. '+RMM_CFG.supMinHfc}`,cierre.c1],
      ['Multimarcas (Comp. 2)',`${Math.round(mm.length*F.fMM)} líneas postpago del equipo`,c2*F.fMM],
      ['Recargas del equipo',rc?`al cierre ≈ S/ ${Math.round(recV*F.fRec).toLocaleString('es-PE')} de ${recC.toLocaleString('es-PE')} → ${cierre.cumple?'+10%':'−10%'}`:'sin dato → −10%',null]]};
}
// ---------- COORDINADORA (todo el equipo + TPC) ----------
// opts.tpc = {pct: cumplimiento proyectado de CF de San Felipe (0..n)}
function coordinador(k,opts){ opts=opts||{}; const D=RMM.datos; if(!D) return null; const T=RMM_T.coo, F=factores(k,opts);
  const mk=D.mkt.filter(r=>r.k===k), mm=D.mm.filter(r=>r.k===k);
  const cfMkt=mk.reduce((s,r)=>s+(r.tipo==='postAlta'||r.tipo==='postPort'||r.tipo==='hfc'?r.cf:0),0), cfMM=mm.reduce((s,r)=>s+r.cf,0);
  let c2=0; mm.forEach(r=>{ c2+=(r.p90?T.mmPort90:T.mmAlta)[banda(r.cf)]; });
  const rc=RMM.recarga&&RMM.recarga.mes===k%100?RMM.recarga:null;
  const recV=rc?rc.filas.reduce((s,f)=>s+f.venta,0):0, recC=rc?rc.filas.reduce((s,f)=>s+(f.cuota||0),0):0;
  const tpcPct=opts.tpc&&isFinite(opts.tpc.pct)?opts.tpc.pct:null;
  const bonoTpc=tpcPct==null?0:((RMM_CFG.tpcTramos.find(([p])=>tpcPct>=p)||[0,0])[1]);
  const calc=(fa,fb,fr,tpc)=>{ const cf=cfMkt*fa+cfMM*fb, pct=cf/RMM_CFG.coordCuotaCF;
    const tasa=pct>=1.3?0.08:pct>=1?0.05:pct>=0.9?0.03:0, c1=tasa*cfMkt*fa, c2x=pct>=1?c2*fb:pct>=0.9?c2*fb*0.9:0;
    const cumple=recC>0&&recV*fr>=recC, base=c1+c2x+tpc; return {cf,pct,tasa,c1,c2:c2x,tpc,cumple,base,total:base*(cumple?1.1:0.9)}; };
  const hoy=calc(1,1,1,0), cierre=calc(F.fMkt,F.fMM,F.fRec,bonoTpc);
  return {k,F,recV,recC,tpcPct,hoy,cierre,
    desglose:[
      ['Cuota CF del equipo',`al cierre ≈ S/ ${Math.round(cierre.cf).toLocaleString('es-PE')} de ${RMM_CFG.coordCuotaCF.toLocaleString('es-PE')} (${Math.round(cierre.pct*100)}%)`,null],
      ['Ventas RMM (Comp. 1)',cierre.tasa?`${cierre.tasa*100}% del CF de mercados`:'menos del 90%: no comisiona',cierre.c1],
      ['Multimarcas (Comp. 2)',cierre.pct>=1?'tabla completa':cierre.pct>=0.9?'al 90% de la tabla':'menos del 90%: no comisiona',cierre.c2],
      ['TPC San Felipe (Comp. 3)',tpcPct==null?'sin dato':`${Math.round(tpcPct*100)}% de su cuota CF`,bonoTpc],
      ['Recargas del equipo',rc?`al cierre ≈ S/ ${Math.round(recV*F.fRec).toLocaleString('es-PE')} de ${recC.toLocaleString('es-PE')} → ${cierre.cumple?'+10%':'−10%'}`:'sin dato → −10%',null]]};
}
// ---------- Tarjeta (mismo estilo de las demás) ----------
let _id=0;
function tarjeta(titulo,r,nota){
  if(!r) return '';
  const f=v=>'S/ '+Math.round(v).toLocaleString('es-PE'), id='rmmd'+(++_id), c=r.cierre.total>0?'green':'amber';
  const filas=r.desglose.map(([a,b,v])=>`<div style="display:flex;justify-content:space-between;gap:8px;padding:3px 0;border-top:1px dashed #eee"><span><b>${a}</b><br><span style="color:#777">${b}</span></span>${v==null?'':`<b style="white-space:nowrap">${f(v)}</b>`}</div>`).join('');
  return `<div class="kpi ${c}" style="cursor:pointer;position:relative" onclick="var d=document.getElementById('${id}');d.style.display=d.style.display==='none'?'block':'none'" title="Toca para ver el desglose">
    <div class="lbl">💰 ${titulo}</div><div class="val">${f(r.cierre.total)}</div>
    <div class="sub">estimado al cierre · hoy ${f(r.hoy.total)}${r.mov?` · + ${f(r.mov)} movilidad`:''} · <u>ver desglose</u></div>
    <div id="${id}" style="display:none;position:absolute;top:calc(100% + 6px);right:0;width:300px;max-width:85vw;z-index:30;background:#fff;border:1px solid #e3e6ea;border-radius:12px;box-shadow:0 10px 28px rgba(0,0,0,.18);padding:10px 12px;font-size:11.5px;line-height:1.35;text-align:left;color:#333;font-weight:400;text-transform:none;letter-spacing:0">${filas}
      <div style="margin-top:6px;color:#999">${nota||'Estimado según la circular; lo pagado depende de la validación (carpeta conforme, activación).'}</div></div></div>`;
}
const RMM={CFG:RMM_CFG,T:RMM_T,desdeLibro,leerRecarga,cargar,asesor,supervisor,coordinador,tarjeta,factores,datos:null,recarga:null,
  usar(datos,recarga){ if(datos) RMM.datos=datos; if(recarga) RMM.recarga=recarga; }};
window.RMM=RMM;
})();
