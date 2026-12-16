// ===================================================================
//  MOTOR DE DATOS — convierte el Excel de POSCOMM en los datos del dashboard
//  1) buildDataset(hoja1Rows, profRows)  -> DATA compacto (se guarda embebido)
//  2) deriveAll(DATA)                     -> RAW, SL, DIST, CAMP, ... (lo que usan las pestañas)
// ===================================================================
const ASICS_ENGINE = (function(){

const MES_ABR = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
const STORE_ALIAS = { 'FP_RP_PRIMAVERA':'FP_PRIMAVERA', 'FP_RP_SALAVERRY':'FP_SALAVERRY' };
const EXCLUDED_STORES = new Set(['TIENDA_INTERNA']);
const YOBEL = 'ALMACEN_YOBEL';

function stripAcc(s){ return String(s==null?'':s).normalize('NFD').replace(/[̀-ͯ]/g,''); }
function normHdr(s){ return stripAcc(s).trim().toLowerCase().replace(/\s+/g,' '); }
function canonStore(s){
  let t = stripAcc(s).trim().toUpperCase().replace(/\s+/g,'_').replace(/_+/g,'_');
  return STORE_ALIAS[t] || t;
}
function canalOf(code){
  if (code.startsWith('AS_')) return 'ASICS';
  if (code.startsWith('FP_')) return 'Fitpoint';
  if (code.startsWith('IB_')) return 'Inbox';
  if (code.startsWith('PR_')) return 'Outlet';
  if (code.startsWith('WEB')) return 'Web Online';
  if (code.startsWith('ALMACEN')) return 'Almacén Yobel';
  return 'Otros';
}
const LABELS = {
  AS_SAN_MIGUEL:'AS San Miguel', AS_MALL_DEL_SUR:'AS Mall del Sur', AS_JOCKEY:'AS Jockey Plaza', AS_PLAZA_NORTE:'AS Plaza Norte', AS_AREQUIPA:'AS Arequipa',
  FP_ASIA:'FP Asia', FP_JOCKEY:'FP Jockey Plaza', FP_MP_TRUJILLO:'FP MP Trujillo', FP_PRIMAVERA:'FP Primavera', FP_SALAVERRY:'FP Salaverry',
  FP_MP_AREQUIPA:'FP MP Arequipa', FP_LA_MOLINA:'FP La Molina', FP_PLAZA_NORTE:'FP Plaza Norte', FP_RP_PIURA:'FP RP Piura',
  IB_ASIA:'IB Asia', IB_MA_CHICLAYO:'IB MA Chiclayo', IB_JOCKEY:'IB Jockey Plaza', IB_MP_TRUJILLO:'IB MP Trujillo', IB_MOLINA:'IB La Molina',
  IB_MP_AREQUIPA:'IB MP Arequipa', IB_PLAZA_NORTE:'IB Plaza Norte', PR_LURIN:'Outlet Lurín', PR_JOCKEY:'Outlet Jockey',
  WEB_ONLINE:'Web Online', ALMACEN_YOBEL:'Almacén Yobel'
};
function storeLabel(code){
  if (LABELS[code]) return LABELS[code];
  return code.split('_').map((w,i)=> i===0 ? w : w.charAt(0)+w.slice(1).toLowerCase()).join(' ');
}
function tipoOf(sub){
  const s = normHdr(sub);
  if (s.startsWith('calzado')) return 'Calzado';
  if (s.startsWith('ropa')) return 'Ropa';
  if (s.startsWith('accesorio')) return 'Accesorios';
  return String(sub||'Otros').trim() || 'Otros';
}
function pad(n){ return (n<10?'0':'')+n; }
// Fecha: acepta texto dd/mm/aaaa, número de serie de Excel o Date
function parseFecha(v){
  if (v == null || v === '') return null;
  if (v instanceof Date && !isNaN(v)) return v.getFullYear()+'-'+pad(v.getMonth()+1)+'-'+pad(v.getDate());
  if (typeof v === 'number' && isFinite(v)) {
    const ms = Math.round((v - 25569) * 86400000);
    const d = new Date(ms);
    return d.getUTCFullYear()+'-'+pad(d.getUTCMonth()+1)+'-'+pad(d.getUTCDate());
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
  if (m) return m[3]+'-'+pad(+m[2])+'-'+pad(+m[1]);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1]+'-'+m[2]+'-'+m[3];
  return null;
}
function num(v){ if (typeof v === 'number') return v; const n = parseFloat(String(v||'').replace(/,/g,'')); return isFinite(n)?n:0; }
function r2(x){ return Math.round(x*100)/100; }
function r1(x){ return Math.round(x*10)/10; }

function findHeader(rows, mustHave){
  for (let i=0;i<Math.min(rows.length,30);i++){
    const r = rows[i]||[];
    const h = Array.from(r, normHdr);
    if (mustHave.every(k => h.includes(k))) {
      const idx = {}; h.forEach((k,j)=>{ if (k && !(k in idx)) idx[k]=j; });
      return {row:i, idx, raw:Array.from(r, x=>x==null?'':String(x).trim())};
    }
  }
  return null;
}

// ---------------------------------------------------------------
// 1) EXCEL -> DATA compacto
// ---------------------------------------------------------------
function buildDataset(hoja, prof, sourceName){
  const H = findHeader(hoja, ['tienda','fecha','ncm','unidades','neto','margen']);
  if (!H) throw new Error('No encontré la hoja de ventas (columnas Tienda, Fecha, NCM, Unidades, Neto, Margen).');
  const c = k => H.idx[k];
  const iT=c('tienda'), iF=c('fecha'), iG=c('genero'), iA=c('agrupacion10'), iN=c('ncm'), iCat=c('categoria'),
        iSub=c('subfamilia'), iCol=c('color'), iDes=c('descripcion'), iU=c('unidades'), iNe=c('neto'), iM=c('margen'), iPr=c('idpromo'), iVar=c('variante');

  const stores=[], storeIdx={}, cats=[], catIdx={}, ncms=[], ncmIdx={};
  const S = code => { if(!(code in storeIdx)){ storeIdx[code]=stores.length; stores.push(code);} return storeIdx[code]; };
  const C = cat => { if(!(cat in catIdx)){ catIdx[cat]=cats.length; cats.push(cat);} return catIdx[cat]; };
  const N = (ncm, attrs) => {
    if(!(ncm in ncmIdx)){ ncmIdx[ncm]=ncms.length; ncms.push([ncm, attrs.modelo, attrs.tipo, attrs.genero, attrs.color, attrs.desc, attrs.cat]); }
    return ncmIdx[ncm];
  };
  const agg = new Map(), tvTmp = [];
  let minD='9999', maxD='0000', skipped=0;
  for (let i=H.row+1;i<hoja.length;i++){
    const r = hoja[i]; if(!r) continue;
    const ncm = String(r[iN]==null?'':r[iN]).trim(); if(!ncm){ continue; }
    const fecha = parseFecha(r[iF]); if(!fecha){ skipped++; continue; }
    const store = canonStore(r[iT]); if(!store || EXCLUDED_STORES.has(store)) continue;
    const cat = String(r[iA]==null?'':r[iA]).trim() || 'Sin categoría';
    const modelo = String(r[iCat]==null?'':r[iCat]).trim() || 'Sin Definir';
    const ni = N(ncm, {modelo, tipo:tipoOf(r[iSub]), genero:String(r[iG]||'').trim(), color:String(r[iCol]||'').trim(),
                       desc:String(r[iDes]||'').trim(), cat});
    const grat = (iPr!=null && /titulo gratuito/i.test(stripAcc(r[iPr]))) ? 1 : 0;   // 'Transferencia a Título Gratuito'
    const key = fecha+'|'+S(store)+'|'+ni+'|'+C(cat)+'|'+grat;
    let a = agg.get(key); if(!a){ a=[0,0,0]; agg.set(key,a); }
    a[0]+=num(r[iNe]); a[1]+=num(r[iU]); a[2]+=num(r[iM]);
    if (!grat && iVar!=null) {                       // venta por talla (para curvas y tallas comerciales)
      const v = String(r[iVar]==null?'':r[iVar]).trim();
      const talla = v.startsWith(ncm+'-') ? v.slice(ncm.length+1).trim() : 'UNI';
      tvTmp.push([fecha, ni, talla||'UNI', S(store), num(r[iU])]);
    }
    if (fecha<minD) minD=fecha; if (fecha>maxD) maxD=fecha;
  }
  if (!agg.size) throw new Error('La hoja de ventas no tiene filas válidas.');
  const dates = [...new Set([...agg.keys()].map(k=>k.slice(0,10)))].sort();
  const dIdx = {}; dates.forEach((d,i)=>dIdx[d]=i);
  const facts = [];
  for (const [k,a] of agg){
    const p = k.split('|');
    facts.push([dIdx[p[0]], +p[1], +p[2], +p[3], r2(a[0]), Math.round(a[1]), r2(a[2]), +p[4]]);
  }
  facts.sort((x,y)=>x[0]-y[0]||x[1]-y[1]||x[2]-y[2]);
  // ventas por NCM·talla·tienda de los últimos 365 días (sin títulos gratuitos)
  const tvDesde = addDays(maxD, -364), tvAgg = new Map();
  tvTmp.forEach(([f,ni,t,si,u]) => { if (f < tvDesde) return; const k = ni+'|'+t+'|'+si; tvAgg.set(k, (tvAgg.get(k)||0)+u); });
  const tv = [];
  for (const [k,u] of tvAgg){ if (!u) continue; const p = k.split('|'); tv.push([+p[0], p[1], +p[2], Math.round(u)]); }

  // ---- Stock (hoja profundidad)
  const stock = {stores:[], rows:[]};
  if (prof && prof.length){
    const P = findHeader(prof, ['modelocolor','talle']);
    if (P){
      const pi = k => P.idx[k];
      const jN=pi('modelocolor'), jD=pi('modelocolordesc'), jSub=pi('subfamilia'), jT=pi('talle'), jCat=pi('categoria'),
            jG=pi('genero'), jA=pi('agrupacion10'), jCol=pi('color');
      const storeCols = [];
      P.raw.forEach((h,j)=>{ if (/^(AS|FP|IB|PR|FA)_/i.test(h) || /^almac/i.test(stripAcc(h)) || /^web/i.test(h)) storeCols.push([j, canonStore(h)]); });
      const sIdx = {};
      storeCols.forEach(([j,code])=>{ if(!(code in sIdx)){ sIdx[code]=stock.stores.length; stock.stores.push(code);} });
      for (let i=P.row+1;i<prof.length;i++){
        const r = prof[i]; if(!r) continue;
        const ncm = String(r[jN]==null?'':r[jN]).trim(); if(!ncm) continue;
        const q = [];
        storeCols.forEach(([j,code])=>{ const v=Math.round(num(r[j])); if(v) q.push([sIdx[code], v]); });
        if (!q.length) continue;
        const cat = String(r[jA]||'').trim() || 'Sin categoría';
        const desc = String(r[jD]||'').trim();
        let ni = ncmIdx[ncm];
        if (ni == null) ni = N(ncm, {modelo:String(r[jCat]||'').trim()||'Sin Definir', tipo:tipoOf(r[jSub]), genero:String(r[jG]||'').trim(),
                                     color:String(r[jCol]||'').trim(), desc, cat});
        else if (desc) ncms[ni][5] = desc;            // la descripción de stock es la más limpia
        stock.rows.push([ni, String(r[jT]==null?'':r[jT]).trim(), C(cat), q]);
      }
    }
  }
  // descripción por defecto para NCM sin stock
  ncms.forEach(n => { if (!/ C: /.test(n[5]) && n[4]) n[5] = (n[5]||n[1]) + ' C: ' + n[4]; });

  return { v:2, generado:new Date().toISOString(), fuente:sourceName||'', min_date:minD, max_date:maxD, filas_omitidas:skipped,
           dates, stores, cats, ncms, facts, stock, tv, tv_desde: tvDesde };
}

// ---------------------------------------------------------------
// helpers de fechas
// ---------------------------------------------------------------
function isoWeek(ds){ // 'YYYY-MM-DD' -> [isoYear, week]
  const d = new Date(Date.UTC(+ds.slice(0,4), +ds.slice(5,7)-1, +ds.slice(8,10)));
  const day = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - day);
  const y = d.getUTCFullYear();
  const w = Math.ceil(((d - Date.UTC(y,0,1)) / 86400000 + 1) / 7);
  return [y, w];
}
function addDays(ds, n){ const d=new Date(Date.UTC(+ds.slice(0,4), +ds.slice(5,7)-1, +ds.slice(8,10))); d.setUTCDate(d.getUTCDate()+n); return d.toISOString().slice(0,10); }
function shiftYear(ds, n){ // misma fecha n años atrás (29-feb -> 28-feb)
  const y=+ds.slice(0,4)+n, m=+ds.slice(5,7), dd=+ds.slice(8,10);
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return y+'-'+pad(m)+'-'+pad(Math.min(dd,last));
}
function mesLabel(m){ return MES_ABR[+m.slice(5,7)-1]+' '+m.slice(2,4); }
function fechaLarga(ds){ return pad(+ds.slice(8,10))+' '+MES_ABR[+ds.slice(5,7)-1]+' '+ds.slice(0,4); }

// ---------------------------------------------------------------
// 2) DATA -> estructuras de cada pestaña
// ---------------------------------------------------------------
function deriveAll(DATA, CFG){
  const out = {};
  const NC = DATA.ncms.map(n => ({ncm:n[0], modelo:n[1], tipo:n[2], genero:n[3], color:n[4], desc:n[5], cat:n[6]}));
  const STORES = DATA.stores, CATS = DATA.cats;
  // ---- Filas de venta (una por día·tienda·NCM)
  const rows = DATA.facts.map(f => {
    const d = DATA.dates[f[0]], st = STORES[f[1]], n = NC[f[2]];
    return { Fecha:d, Mes:d.slice(0,7), Canal:canalOf(st), Tienda:st, Categoria:CATS[f[3]], Tipo:n.tipo, Producto:n.modelo, Modelo:n.modelo,
             NCM:n.ncm, Genero:n.genero, Neto:f[4], Unidades:f[5], Margen:f[6], Gratuito:f[7]===1 };
  });
  const maxD = DATA.max_date, minD = DATA.min_date;
  const RAW = { ventas: rows, daily: rows, min_date:minD, max_date:maxD };
  RAW.meses = [...new Set(rows.map(r=>r.Mes))].sort();
  RAW.mes_labels = {}; RAW.meses.forEach(m=>RAW.mes_labels[m]=mesLabel(m));
  RAW.date_range = mesLabel(RAW.meses[0]) + ' – ' + fechaLarga(maxD);
  const CANAL_ORDER = ['ASICS','Fitpoint','Inbox','Outlet','Web Online','Otros'];
  RAW.canales = CANAL_ORDER.filter(c => rows.some(r=>r.Canal===c));
  RAW.categorias = [...new Set(rows.map(r=>r.Categoria))].sort();
  RAW.tipos = [...new Set(rows.map(r=>r.Tipo))].sort();
  const saleStores = [...new Set(rows.map(r=>r.Tienda))].sort();
  RAW.tiendas_all = saleStores;
  RAW.tiendas_grouped = {}; RAW.canales.forEach(c => RAW.tiendas_grouped[c] = saleStores.filter(s=>canalOf(s)===c));
  RAW.store_label = {}; [...new Set([...saleStores, ...(DATA.stock.stores||[])])].forEach(s=>RAW.store_label[s]=storeLabel(s));
  RAW.modelos_list = [...new Set(rows.map(r=>r.Modelo))].sort((a,b)=>a.localeCompare(b));
  const soldNcm = new Set(rows.map(r=>r.NCM));
  RAW.ncm_index = NC.filter(n=>soldNcm.has(n.ncm)).map(n=>({ncm:n.ncm, modelo:n.modelo, desc:n.desc})).sort((a,b)=>a.ncm.localeCompare(b.ncm));

  // ---- Stock por SKU
  const SROWS = (DATA.stock.rows||[]).map(s => {
    const n = NC[s[0]], t = {}; let total = 0;
    s[3].forEach(([si,q]) => { const code = DATA.stock.stores[si]; t[code]=(t[code]||0)+q; total+=q; });
    return { ncm:n.ncm, modelo:n.modelo, tipo:n.tipo, genero:n.genero, desc:n.desc, cat:CATS[s[2]], talla:s[1], tiendas:t, total };
  });
  // stock de tiendas (sin almacén) para Resumen
  RAW.stock = [];
  SROWS.forEach(s => Object.entries(s.tiendas).forEach(([code,q]) => {
    if (code===YOBEL || q<=0) return;
    RAW.stock.push({Tienda:code, Canal:canalOf(code), Categoria:s.cat, Tipo:s.tipo, Modelo:s.modelo, NCM:s.ncm, Stock:q});
  }));

  // ---- Velocidad: promedio de unidades de los últimos 3 meses cerrados
  const curMes = maxD.slice(0,7);
  const lastDayOfMonth = new Date(Date.UTC(+maxD.slice(0,4), +maxD.slice(5,7), 0)).toISOString().slice(0,10);
  const closed = RAW.meses.filter(m => m < curMes || (m===curMes && maxD===lastDayOfMonth));
  const velMeses = closed.slice(-3);
  const velByNcm = {};
  rows.forEach(r => { if (velMeses.includes(r.Mes)) velByNcm[r.NCM]=(velByNcm[r.NCM]||0)+r.Unidades; });
  Object.keys(velByNcm).forEach(k => velByNcm[k] = r1(velByNcm[k]/Math.max(velMeses.length,1)));
  RAW.vel_meses = velMeses;

  // ---- Buscador (SL)
  const posT = t => { const o={}; let tot=0; Object.entries(t).forEach(([k,v])=>{ if(v>0){o[k]=v; tot+=v;} }); return [o,tot]; };
  const byN = {};
  SROWS.forEach(s => {
    if (!byN[s.ncm]) byN[s.ncm] = {desc:s.desc, ncm:s.ncm, modelo:s.modelo, cat:s.cat, genero:s.genero, tipo:s.tipo, tiendas:{}};
    Object.entries(s.tiendas).forEach(([k,v]) => byN[s.ncm].tiendas[k]=(byN[s.ncm].tiendas[k]||0)+v);
  });
  const SL = {records:[], sku_records:[]};
  Object.values(byN).forEach(r => { const [o,tot]=posT(r.tiendas); if(tot>0) SL.records.push({...r, tiendas:o, total:tot}); });
  SROWS.forEach(s => { const [o,tot]=posT(s.tiendas); if(tot>0) SL.sku_records.push({sku:s.ncm+'-'+s.talla, ncm:s.ncm, desc:s.desc+(s.talla?' · T: '+s.talla:''), talla:s.talla, modelo:s.modelo, genero:s.genero, cat:s.cat, total:tot, tiendas:o}); });
  SL.records.sort((a,b)=>a.desc.localeCompare(b.desc));
  SL.modelos = [...new Set(SL.records.map(r=>r.modelo))].sort((a,b)=>a.localeCompare(b));
  SL.ncms = [...new Set(SL.records.map(r=>r.ncm))].sort();
  out.SL = SL;

  // ---- Distribución
  out.DIST = { records: SL.records.map(r => {
    const g = {yobel:0, asics:0, fp:0, inbox:0, outlet:0, web:0, otros:0};
    Object.entries(r.tiendas).forEach(([k,v]) => {
      const c = canalOf(k);
      if (k===YOBEL) g.yobel+=v; else if (c==='ASICS') g.asics+=v; else if (c==='Fitpoint') g.fp+=v; else if (c==='Inbox') g.inbox+=v;
      else if (c==='Outlet') g.outlet+=v; else if (c==='Web Online') g.web+=v; else g.otros+=v;
    });
    const tiendas = g.asics+g.fp+g.inbox+g.outlet+g.web+g.otros;
    return { modelo:r.modelo, ncm:r.ncm, colorway:r.desc, cat:r.cat, genero:r.genero, tipo:r.tipo, yobel:g.yobel, tiendas,
             asics:g.asics, fp:g.fp, inbox:g.inbox, outlet:g.outlet, web:g.web, total:g.yobel+tiendas, vel:velByNcm[r.ncm]||0,
             dist_status: g.yobel>0 ? (tiendas>0 ? 'yobel_y_tiendas' : 'solo_yobel') : 'solo_tiendas' };
  }).sort((a,b)=>a.modelo.localeCompare(b.modelo)) };

  // ---- Semanal: últimas semanas ISO
  const sumBy = (arr, keyFn) => { const o={}; arr.forEach(r => { const k=keyFn(r); if(k==null) return; if(!o[k]) o[k]={neto:0,uds:0,margen:0}; o[k].neto+=r.Neto; o[k].uds+=r.Unidades; o[k].margen+=r.Margen; }); return o; };
  const wkKey = {}; DATA.dates.forEach(d => { const [y,w]=isoWeek(d); wkKey[d]=y+'-'+pad(w); });
  const allWeeks = [...new Set(DATA.dates.map(d=>wkKey[d]))].sort();
  const lastWeek = wkKey[maxD];
  const lastWeekComplete = new Date(maxD+'T00:00:00Z').getUTCDay()===0;
  const recent = allWeeks.slice(-4);
  const W = sumBy(rows.filter(r=>recent.includes(wkKey[r.Fecha])), r=>wkKey[r.Fecha]);
  const growth = (a,b) => (b ? r1((a-b)/b*100) : null);
  RAW.weekly_recent = recent.map((k,i) => {
    const w = W[k]||{neto:0,uds:0,margen:0}, p = i>0 ? (W[recent[i-1]]||{neto:0,uds:0,margen:0}) : null;
    const costo = w.neto-w.margen, mg = w.neto? w.margen/w.neto*100 : 0;
    const o = { anio:+k.slice(0,4), semana:+k.slice(5), neto:r2(w.neto), unidades:w.uds, costo:r2(costo), margen:r2(w.margen), mg_pct:r1(mg),
                parcial: (k===lastWeek && !lastWeekComplete) };
    if (p){ const pc=p.neto-p.margen, pmg=p.neto?p.margen/p.neto*100:0;
      Object.assign(o,{crecimiento_neto:growth(w.neto,p.neto), crecimiento_unidades:growth(w.uds,p.uds), crecimiento_costo:growth(costo,pc), crecimiento_margen:growth(w.margen,p.margen), mg_diff:r1(mg-pmg)}); }
    else Object.assign(o,{crecimiento_neto:null, crecimiento_unidades:null, crecimiento_costo:null, crecimiento_margen:null, mg_diff:null});
    return o;
  });
  RAW.last_week_complete = lastWeekComplete;

  // ---- Mes acumulado (MTD) vs mismos días del año anterior
  const mtdFrom = curMes+'-01', lyFrom = shiftYear(mtdFrom,-1), lyTo = shiftYear(maxD,-1);
  const mtdRows = rows.filter(r => r.Fecha>=mtdFrom && r.Fecha<=maxD);
  const lyRows  = rows.filter(r => r.Fecha>=lyFrom && r.Fecha<=lyTo);
  const tot = arr => arr.reduce((a,r)=>{a.neto+=r.Neto;a.uds+=r.Unidades;a.margen+=r.Margen;return a;},{neto:0,uds:0,margen:0});
  const T = tot(mtdRows);
  const periodo = pad(1)+' '+MES_ABR[+maxD.slice(5,7)-1]+'–'+fechaLarga(maxD);
  const periodoLy = pad(1)+' '+MES_ABR[+lyTo.slice(5,7)-1]+'–'+fechaLarga(lyTo);
  RAW.mtd_totals = {neto:r2(T.neto), unidades:T.uds, margen:r2(T.margen), mg_pct:T.neto?r1(T.margen/T.neto*100):0, label:periodo, mes:curMes};
  const ms = sumBy(mtdRows, r=>r.Tienda), ls = sumBy(lyRows, r=>r.Tienda);
  RAW.mtd_by_store = Object.entries(ms).map(([t,v]) => ({tienda:t, neto:r2(v.neto), margen:r2(v.margen), unidades:v.uds, mg_pct:v.neto?r1(v.margen/v.neto*100):0,
      crecimiento_yoy: ls[t]&&ls[t].neto>0 ? r1((v.neto-ls[t].neto)/ls[t].neto*100) : null})).sort((a,b)=>b.neto-a.neto);
  const bs = sumBy(mtdRows, r=>r.NCM);
  const ncmInfo = {}; NC.forEach(n=>ncmInfo[n.ncm]=n);
  RAW.best_sellers_mtd = Object.entries(bs).sort((a,b)=>b[1].neto-a[1].neto).slice(0,15).map(([k,v]) => ({ncm:k, descripcion:ncmInfo[k]?ncmInfo[k].modelo:k,
      color:ncmInfo[k]?ncmInfo[k].color:'', neto:r2(v.neto), unidades:v.uds, mg_pct:v.neto?r1(v.margen/v.neto*100):0}));

  // ---- Reporte para compartir (MTD por tienda)
  const RT = {periodo, periodo_ly:periodoLy, tiendas:{}, grupos:{}, orden_tiendas:[]};
  const lyStore = {}; lyRows.forEach(r => { const o = lyStore[r.Tienda] || (lyStore[r.Tienda]={v:0,u:0,c:0}); o.v+=r.Neto; o.u+=r.Unidades; o.c+=r.Margen; });
  mtdRows.forEach(r => {
    const o = RT.tiendas[r.Tienda] || (RT.tiendas[r.Tienda] = {canal:r.Canal, ventas:0, unid:0, contri:0, tipo:{}, categoria:{}, productos:{}});
    o.ventas+=r.Neto; o.unid+=r.Unidades; o.contri+=r.Margen;
    o.tipo[r.Tipo]=(o.tipo[r.Tipo]||0)+r.Neto; o.categoria[r.Categoria]=(o.categoria[r.Categoria]||0)+r.Neto; o.productos[r.Producto]=(o.productos[r.Producto]||0)+r.Neto;
  });
  Object.entries(RT.tiendas).forEach(([t,o]) => {
    const l = lyStore[t];
    o.ventas_ly = l && l.v>0 ? r2(l.v) : null; o.unid_ly = l && l.v>0 ? l.u : null; o.contri_ly = l && l.v>0 ? r2(l.c) : null;
  });
  RT.orden_tiendas = Object.keys(RT.tiendas).sort((a,b)=>RT.tiendas[b].ventas-RT.tiendas[a].ventas);
  RAW.canales.forEach(c => { const g = RT.orden_tiendas.filter(t=>canalOf(t)===c); if (g.length) RT.grupos[c]=g.sort(); });
  out.REPORTE_TIENDAS = RT;

  // ---- Share por categoría en calzado (últimas 8 semanas)
  const w8 = allWeeks.slice(-8);
  const cz = rows.filter(r => r.Tipo==='Calzado' && w8.includes(wkKey[r.Fecha]));
  const czCats = [...new Set(cz.map(r=>r.Categoria))].sort();
  out.CATEGORIA_SEMANAL_CALZADO = { semanas: w8.map(k=>({anio:+k.slice(0,4), semana:+k.slice(5)})), categorias: czCats,
    data: w8.map(k => {
      const wr = cz.filter(r=>wkKey[r.Fecha]===k), neto={}, uds={}; let tn=0, tu=0;
      wr.forEach(r => { neto[r.Categoria]=(neto[r.Categoria]||0)+r.Neto; uds[r.Categoria]=(uds[r.Categoria]||0)+r.Unidades; tn+=r.Neto; tu+=r.Unidades; });
      const pct={}, pct_u={}; czCats.forEach(c => { pct[c]=tn?r1((neto[c]||0)/tn*100):0; pct_u[c]=tu?r1((uds[c]||0)/tu*100):0; neto[c]=r2(neto[c]||0); uds[c]=uds[c]||0; });
      return {anio:+k.slice(0,4), semana:+k.slice(5), parcial:(k===lastWeek && !lastWeekComplete), pct, pct_uds:pct_u, neto, uds, total_neto:r2(tn), total_uds:tu};
    }) };

  // ---- Campañas
  if (CFG && CFG.campanas){
    const camps = CFG.campanas.map(cc => {
      const pref = (cc.prefijo || cc.nombre).toLowerCase();
      const match = m => String(m||'').toLowerCase().startsWith(pref);
      const cr = rows.filter(r => match(r.Modelo) && !r.Gratuito);   // campañas: sin transferencias a título gratuito
      const t = tot(cr);
      const weekly={}, monthly={}, by_tienda={}, colors={}, neto_tienda={}, ingreso_tienda={}, u4_tienda={}, stock_tienda={}, stock_color={};
      const d28c = addDays(maxD,-27);
      cr.forEach(r => { const k=wkKey[r.Fecha]; weekly[k]=(weekly[k]||0)+r.Unidades; monthly[r.Mes]=(monthly[r.Mes]||0)+r.Unidades;
        by_tienda[r.Tienda]=(by_tienda[r.Tienda]||0)+r.Unidades; neto_tienda[r.Tienda]=(neto_tienda[r.Tienda]||0)+r.Neto;
        if (r.Unidades>0 && (!ingreso_tienda[r.Tienda] || r.Fecha<ingreso_tienda[r.Tienda])) ingreso_tienda[r.Tienda]=r.Fecha;
        if (r.Fecha>=d28c) u4_tienda[r.Tienda]=(u4_tienda[r.Tienda]||0)+r.Unidades;
        const col=(ncmInfo[r.NCM]||{}).color||'—'; colors[col]=(colors[col]||0)+r.Unidades; });
      let stT=0, stAll=0;
      SROWS.forEach(s => { if (!match(s.modelo)) return; const col=(ncmInfo[s.ncm]||{}).color||'—';
        Object.entries(s.tiendas).forEach(([k,v]) => { if (v<=0) return; stAll+=v; if (k!==YOBEL) stT+=v; stock_tienda[k]=(stock_tienda[k]||0)+v; stock_color[col]=(stock_color[col]||0)+v; }); });
      const colorsSorted = {}; Object.entries(colors).filter(([,v])=>v>0).sort((a,b)=>b[1]-a[1]).forEach(([k,v])=>colorsSorted[k]=v);
      return { id:cc.id, nombre:cc.nombre, color:cc.color, ingreso:cc.ingreso, uds:t.uds, neto:r2(t.neto), margen:r2(t.margen),
               precio_prom: t.uds?Math.round(t.neto/t.uds):0, mrg_pct: t.neto?r1(t.margen/t.neto*100):0,
               stock_tiendas:stT, stock_total:stAll, st_pct: (t.uds+stAll)?r1(t.uds/(t.uds+stAll)*100):0,
               weekly, monthly, by_tienda, colors:colorsSorted, neto_tienda, ingreso_tienda, u4_tienda, stock_tienda, stock_color, primera: cr.length ? cr.reduce((m,r)=>r.Fecha<m?r.Fecha:m, '9999') : null };
    });
    const firstDate = camps.map(c=>c.primera).filter(Boolean).sort()[0] || maxD;
    const weeks = allWeeks.filter(k => k >= wkKey[firstDate]);
    const months = RAW.meses.filter(m => m >= firstDate.slice(0,7));
    const tu = camps.reduce((s,c)=>s+c.uds,0), tst = camps.reduce((s,c)=>s+c.stock_total,0);
    out.CAMP = { campanas:camps, weeks, week_labels: Object.fromEntries(weeks.map(k=>[k,'S'+k.slice(5)+" '"+k.slice(2,4)])),
      months, month_labels: Object.fromEntries(months.map(m=>[m,mesLabel(m)])),
      totals:{uds:tu, neto:r2(camps.reduce((s,c)=>s+c.neto,0)), margen:r2(camps.reduce((s,c)=>s+c.margen,0)), stock_total:tst, st_pct:(tu+tst)?r1(tu/(tu+tst)*100):0},
      semana_actual: lastWeek, semana_parcial: !lastWeekComplete };
  }

  // ---- Compra FW26 (sell-through)
  if (CFG && CFG.fw26){
    const F = CFG.fw26, desde = F.desde || '2026-06-01';
    const sold = {}; rows.forEach(r => { if (r.Fecha>=desde){ const o=sold[r.NCM]||(sold[r.NCM]={u:0,n:0}); o.u+=r.Unidades; o.n+=r.Neto; } });
    const stk = {}; SROWS.forEach(s => Object.values(s.tiendas).forEach(v => { if (v>0) stk[s.ncm]=(stk[s.ncm]||0)+v; }));
    const recs = F.r.map(a => { const o={}; F.f.forEach((k,i)=>o[k]=a[i]); return o; }).map(o => {
      const vu = (sold[o.ncm]||{}).u||0, vn = r2((sold[o.ncm]||{}).n||0), sa = stk[o.ncm]||0, si = vu+sa;
      return {...o, vendido_uds:vu, vendido_neto:vn, stock_actual:sa, stock_inicial:si, sell_through: si? r1(vu/si*100) : 0};
    });
    const S = k => recs.reduce((s,r)=>s+r[k],0);
    const tvu=S('vendido_uds'), tsi=S('stock_inicial');
    out.COMPRA_FW26 = { records:recs, categorias:[...new Set(recs.map(r=>r.categoria))].sort(), generos:[...new Set(recs.map(r=>r.genero))].sort(),
      totals:{compra_retail:S('compra_retail'), vendido_uds:tvu, vendido_neto:r2(S('vendido_neto')), stock_actual:S('stock_actual'), stock_inicial:tsi, sell_through: tsi?r1(tvu/tsi*100):0},
      periodo_venta:'desde '+fechaLarga(desde) };
  }

  out.RAW = RAW;
  return out;
}

return { buildDataset, deriveAll, canonStore, canalOf, storeLabel, isoWeek, shiftYear, addDays, mesLabel, fechaLarga, parseFecha };
})();
if (typeof module !== 'undefined') module.exports = ASICS_ENGINE;
