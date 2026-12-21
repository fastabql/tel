'use strict';
/* =====================================================================
   Dashboard Susut UP3 Nabire
   Acuan tampilan & rumus : spreadsheet "SUSUT UP3 NABIRE 2026"
   Sumber data            : file upload bulanan (Nusa Daya, TUL 309, EMIN, P2TL)
   ===================================================================== */

const BULAN = ['JANUARI','FEBRUARI','MARET','APRIL','MEI','JUNI','JULI','AGUSTUS','SEPTEMBER','OKTOBER','NOVEMBER','DESEMBER'];
const BLN = ['JAN','FEB','MAR','APR','MEI','JUN','JUL','AGST','SEPT','OKT','NOV','DES'];
const UNIT = {UP3:'UP3 NABIRE', KOTA:'ULP NABIRE KOTA', ENARO:'ULP ENAROTALI'};
const ulps = u => u === 'UP3' ? ['KOTA','ENARO'] : [u];
const pad = n => String(n).padStart(2,'0');
const per = (y,m) => `${y}-${pad(m+1)}`;          // m: 0..11
const daysIn = p => new Date(+p.slice(0,4), +p.slice(5,7), 0).getDate();

/* ---------- MASTER MESIN (urutan = sheet PRODUKSI / PS / ST) ----------
   grp : kelompok total di sheet PRODUKSI
   ner : baris di NERACA ENERGI   k12 : kolom 12RB (PLTD sendiri / BELI / PLTS)
   rP, rPS, rST : nomor baris di sheet PRODUKSI, PS, ST (untuk impor data lama) */
const MESIN = [
 ['K01','KOTA','PLTD NABIRE',1,'MAN SSANGYONG','6L 28/32 H','SB 6L 28 - 1593','PLTD KOTA','PLTD NABIRE KOTA','PLTD',10,10,10],
 ['K02','KOTA','PLTD NABIRE',2,'MAN SSANGYONG','6L 28/32 H','SB 6L 28 - 1594','PLTD KOTA','PLTD NABIRE KOTA','PLTD',11,11,11],
 ['K03','KOTA','PLTD NABIRE',1,'MTU (MOBILE)','12V2000G65','535301219','PLTD KOTA','PLTD NABIRE KOTA','PLTD',12,12,12],
 ['K04','KOTA','PLTD NABIRE',2,'MTU (MOBILE)','12V2000G65','535301244','PLTD KOTA','PLTD NABIRE KOTA','PLTD',13,13,13],
 ['K05','KOTA','KALIBOBO',1,'CATERPILLAR','D 3608','6M C 00733','PLTD KOTA','PLTD KALIBOBO','PLTD',14,14,14],
 ['K06','KOTA','KALIBOBO',2,'KOMATSU','SA 6D 110 - 1','6 7 4 9 2','PLTD KOTA','PLTD KALIBOBO','PLTD',15,15,15],
 ['K07','KOTA','PLTMG NABIRE 1',1,'WARTSILA','W16V34DF','PAAE319704','PLTMG','PLTMG NABIRE I','PLTD',16,16,16],
 ['K08','KOTA','PLTMG NABIRE 1',2,'WARTSILA','W16V34DF','PAAE320682','PLTMG','PLTMG NABIRE I','PLTD',17,17,17],
 ['K09','KOTA','PLTMG NABIRE 1',3,'WARTSILA','W16V34DF','PAAE320683','PLTMG','PLTMG NABIRE I','PLTD',18,18,18],
 ['K10','KOTA','PLTMG IPP MPP NABIRE 2',1,'WARTSILA','W20V34DF','XAAB044435','PLTMG IPP','PLTMG IPP MPP NABIRE II','BELI',19,19,19],
 ['K11','KOTA','NAPAN',1,'DEUTZ','F 5L 413 FR','8048106','PLTD LISDES','PLTD LISDES NAPAN','PLTD',20,20,20],
 ['K12','KOTA','NAPAN',2,'DEUTZ','BF 6M 1013 EC','812060330H03','PLTD LISDES','PLTD LISDES NAPAN','PLTD',21,21,21],
 ['K13','KOTA','NAPAN',3,'PERKINS','T4 236','46356','PLTD LISDES','PLTD LISDES NAPAN','PLTD',22,22,22],
 ['K14','KOTA','TOPO',1,'MAN','D 2842 LE 201','49445838244582','PLTD LISDES','PLTD LISDES TOPO','PLTD',23,23,23],
 ['K15','KOTA','TOPO',2,'CUMMINS','KTA19 - G4','41217059','PLTD LISDES','PLTD LISDES TOPO','PLTD',24,24,24],
 ['K16','KOTA','TOPO',3,'CATERPILLAR','3306 B','7 KF 00797','PLTD LISDES','PLTD LISDES TOPO','PLTD',25,25,25],
 ['K17','KOTA','TOPO',4,'KOMATSU','SA 6D 108','20865','PLTD LISDES','PLTD LISDES TOPO','PLTD',26,26,26],
 ['K18','KOTA','TOPO',5,'KOMATSU','SA 6D 110 - 1','64177','PLTD LISDES','PLTD LISDES TOPO','PLTD',27,27,27],
 ['K19','KOTA','SIRIWO',1,'DEUTZ','F 6L 912','8923325','PLTD LISDES','PLTD LISDES SIRIWO','PLTD',28,28,28],
 ['K20','KOTA','SIRIWO',2,'PERKINS','2506/1500','DK ,51280,U315234V','PLTD LISDES','PLTD LISDES SIRIWO','PLTD',29,29,29],
 ['K21','KOTA','SIRIWO',3,'DEUTZ','F 3L 912','813370683','PLTD LISDES','PLTD LISDES SIRIWO','PLTD',30,30,30],
 ['K22','KOTA','MASIPAWA',1,'SMA','20 Kwp','-','PLTS LISDES','PLTS MASIPAWA','PLTS',31,31,31],
 ['K23','KOTA','AKUDIOMI',1,'SMA','20 Kwp','-','PLTS LISDES','PLTS AKUDIOMI','PLTS',32,32,32],
 ['K24','KOTA','MOORAKAMA',1,'SMA','50 Kwp','-','PLTS LISDES','PLTS MORAKAMA','PLTS',33,33,33],
 ['E01','ENARO','DEIYAI',1,'CATERPILLAR','3512 B','LY800113','PLTD','PLTD DEIYAI','PLTD',43,41,42],
 ['E02','ENARO','DEIYAI',2,'CATERPILLAR','3512 B','LY800116','PLTD','PLTD DEIYAI','PLTD',44,42,43],
 ['E03','ENARO','DEIYAI',3,'CATERPILLAR','C 18','ELM00848','PLTD','PLTD DEIYAI','PLTD',45,43,44],
 ['E04','ENARO','DEIYAI',4,'CATERPILLAR','C 18','ELM00828','PLTD','PLTD DEIYAI','PLTD',46,44,45],
 ['E05','ENARO','DEIYAI',5,'KOMATSU','SAA 12 V 140 - P1150','13074','PLTD','PLTD DEIYAI','PLTD',47,45,46],
 ['E06','ENARO','DEIYAI',6,'KOMATSU','SAA 12 V 140 - P1150','13333','PLTD','PLTD DEIYAI','PLTD',48,46,47],
 ['E07','ENARO','DEIYAI',7,'MTU','12V2000G65','535301258','PLTD','PLTD DEIYAI','PLTD',49,47,48],
 ['E08','ENARO','DEIYAI',8,'VOLVO','TAD1342GE-B','2013945521','PLTD','PLTD DEIYAI','PLTD',50,null,null],
 ['E09','ENARO','ENAROTALI',1,'CATERPILLAR','C 32','PRH00467','PLTD','PLTD LISDES ENAROTALI','PLTD',51,48,49],
 ['E10','ENARO','ENAROTALI',2,'CATERPILLAR','C 18','STH04367','PLTD','PLTD LISDES ENAROTALI','PLTD',52,49,50],
 ['E11','ENARO','ENAROTALI',3,'DEUTZ','F 10L 912','7113096','PLTD','PLTD LISDES ENAROTALI','PLTD',53,50,51],
 ['E12','ENARO','DOGIYAI',1,'SMA','6X50 kWp','-','LISDES','PLTS DOGIYAI','PLTS',54,51,52],
 ['E13','ENARO','SUGAPA',1,'CATERPILLAR','C 18','ELL00497','LISDES','PLTD LISDES SUGAPA','PLTD',55,52,53],
].map(([id,ulp,pusat,unit,merk,tipe,seri,grp,ner,k12,rP,rPS,rST])=>({id,ulp,pusat,unit,merk,tipe,seri,grp,ner,k12,rP,rPS,rST}));
const GRP = {KOTA:[['PLTMG','TOTAL PRODUKSI PLTMG'],['PLTMG IPP','TOTAL PRODUKSI PLTMG IPP'],['PLTD KOTA','TOTAL PRODUKSI PLTD KOTA'],['PLTD LISDES','TOTAL PRODUKSI PLTD LISDES'],['PLTS LISDES','TOTAL PRODUKSI PLTS LISDES']],
             ENARO:[['PLTD','TOTAL PRODUKSI PLTD'],['LISDES','TOTAL PRODUKSI LISDES']]};
const NER = {KOTA:{BBM:['PLTMG NABIRE I','PLTMG IPP MPP NABIRE II','PLTD NABIRE KOTA','PLTD KALIBOBO','PLTD LISDES NAPAN','PLTD LISDES TOPO','PLTD LISDES SIRIWO'],BBNM:['PLTS MASIPAWA','PLTS AKUDIOMI','PLTS MORAKAMA']},
             ENARO:{BBM:['PLTD DEIYAI','PLTD LISDES ENAROTALI','PLTD LISDES SUGAPA'],BBNM:['PLTS DOGIYAI']}};
const byPusat = p => MESIN.filter(m=>m.pusat===p);
const PSSD_ITEMS = ['LAMPU PENERANGAN','INDIKATOR GARDU & SPLU','AVR (DAYA DISESUAIKAN)','KAPASITOR BANK (DAYA DISESUAIKAN)','EXHAUST FAN','EXHAUST FAN DENGAN TIMER','TIMER EXHAUST FAN','CCTV','RTU KEY POINT','RTU GH','RECTIFIER','AIR CONDITIONER (AC)','KWH PENYULANG','LBS MOTORIZED','METERING','CBOM','CBOG (OUTGOING PLGN TYPE 2)','PGDB (OUTGOING PLGN TYPE 3)','PT','HEATER','INDIKATOR PHB TR','KWH PANTAU / MDT','ACO TM','ACO TR','MODEM','REPEATER RADIO KOMUNIKASI','PRABAYAR 1 PHASA','PRABAYAR 3 PHASA','PASCABAYAR 1 PHASA E DRUM','PASCABAYAR 3 PHASA ME','PASCABAYAR 3 PHASE AMR'];
const TULCOL = ['PELANGGAN','DAYA (VA)','JUMLAH','LWBP','WBP','KELEBIHAN KVARH','BIAYA BEBAN','KWH','KEL. KVARH','TTLB','JUMLAH'];
const JENIS = {LPB:'LPB (PRABAYAR)', NORMAL:'NORMAL (PASCABAYAR)', TOTAL:'TOTAL'};

/* ---------- PENYIMPANAN ---------- */
// Tidak ada data bawaan: semua angka berasal dari file Excel yang diimport di menu Upload Data.
const LS = 'susut-up3-nabire-v3';
const blank = () => ({v:3, data:{}, target:{}, tarif:[]});
try{ localStorage.removeItem('susut-up3-nabire-v2'); }catch(e){}   // buang data contoh versi lama
let DB = load();
function load(){
  try{ const s=localStorage.getItem(LS); if(s) return JSON.parse(s); }catch(e){}
  return blank();
}
function save(){ MEMO.clear(); try{ localStorage.setItem(LS, JSON.stringify(DB)); }catch(e){ alert('Penyimpanan browser penuh: '+e.message); } }
const periods = () => [...new Set([...Object.keys(DB.data),
  ...(typeof kbPer==='function' ? Object.keys(DB.kb||{}).map(kbPer) : [])])].sort();   // + bulan data Kelainan Baca (js/kelainan.js)
const ensure = p => (DB.data[p] = DB.data[p] || {prod:{},ps:{},st:{},emin:{},tul:{},p2tl:{}});

/* ---------- ANGKA ---------- */
// menerima 2,300.65 | 2.300,65 | 405,850 | 1.234.567 | number  -> Number
function num(v){
  if(typeof v === 'number') return isFinite(v) ? v : 0;
  if(v == null) return 0;
  let s = String(v).trim().replace(/\s/g,''); if(!s || /^-+$/.test(s)) return 0;
  const neg = /^\(.*\)$/.test(s); s = s.replace(/[()]/g,'');
  const lc = s.lastIndexOf(','), ld = s.lastIndexOf('.');
  if(lc>-1 && ld>-1) s = ld>lc ? s.replace(/,/g,'') : s.replace(/\./g,'').replace(',','.');
  else if(lc>-1) s = /^-?\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g,'') : s.replace(',','.');
  else if(ld>-1 && /^-?\d{1,3}(\.\d{3}){2,}$/.test(s)) s = s.replace(/\./g,'');
  const n = parseFloat(s); return isNaN(n) ? 0 : (neg ? -n : n);
}
const sum = a => a.reduce((x,y)=>x+(+y||0),0);
const fmt = (v,d=0) => v==null || v==='' || !isFinite(v) ? '' : Number(v).toLocaleString('id-ID',{minimumFractionDigits:d,maximumFractionDigits:d});
const pct = (v,d=2) => v==null || !isFinite(v) ? '' : fmt(v,d)+' %';
const esc = s => String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));

/* ---------- INDEKS TARIF TUL 309 ---------- */
function tidx(){
  const L = DB.tarif || [];
  const isBlok = l => /^\s*(I|II|III)\s*$/.test(l);
  const isMain = l => !isBlok(l) && !/^\s*JUMLAH/i.test(l);
  const f = re => L.findIndex(l=>re.test(l.trim()));
  return {
    jml: f(/^JUMLAH$/i),
    // tarif TM/TT = baris "> 200 kVA" atau "30.000 kVA keatas" (sama dengan rumus sheet KWH JUAL)
    tm: L.map((l,i)=>isMain(l) && />\s*200\s*kVA|30\.000\s*kVA\s*keatas/i.test(l) ? i : -1).filter(i=>i>=0),
    gol: [['SOSIAL',[f(/^JUMLAH S$/i)]],['RUMAH TANGGA',[f(/^JUMLAH R$/i)]],['BISNIS',[f(/^JUMLAH B$/i)]],['INDUSTRI',[f(/^JUMLAH I$/i)]],
          ['PEMERINTAH',[f(/^JUMLAH P$/i)]],['LAYANAN KHUSUS',L.map((l,i)=>/^L\s*\//.test(l.trim())?i:-1).filter(i=>i>=0)]],
  };
}

/* ---------- PSSD ---------- */
function pssdKwh(d, ulp){
  const s = d?.pssd; if(!s) return 0;
  const q = ulp==='KOTA' ? s.qK : s.qE;
  return sum(s.watt.map((w,i)=>(+w||0)*(+s.jam[i]||0)*(+q[i]||0)/1000));
}
function ensurePssd(p){
  const d = ensure(p); if(d.pssd) return;
  const prev = periods().filter(x=>x<p && DB.data[x] && DB.data[x].pssd).pop();
  const days = daysIn(p);
  if(prev){
    const s = structuredClone(DB.data[prev].pssd), pd = daysIn(prev);
    s.jam = s.jam.map(j => Math.round((+j||0)/pd*days*100)/100);     // jam nyala ikut jumlah hari
    d.pssd = s; d.pssdCopy = prev;
  }else{
    d.pssd = {nama:[...PSSD_ITEMS], watt:PSSD_ITEMS.map(()=>0), jam:PSSD_ITEMS.map((_,i)=>i===0?days*12:days*24), qK:PSSD_ITEMS.map(()=>0), qE:PSSD_ITEMS.map(()=>0)};
    d.pssdCopy = 'kosong';
  }
}

/* ---------- MESIN HITUNG (rumus mengikuti sheet 12RB & NERACA ENERGI) ---------- */
const MEMO = new Map();
function base(p,u){
  const key = p+'|'+u; if(MEMO.has(key)) return MEMO.get(key);
  const d = DB.data[p];
  // bulan dihitung hanya bila sudah ada data produksi atau TUL 309 yang diimport (bulan berisi PSSD saja tidak ikut kumulatif)
  if(!d || !(Object.keys(d.prod||{}).length || Object.keys(d.tul||{}).length)){ MEMO.set(key,null); return null; }
  const U = ulps(u), pm = MESIN.filter(m=>U.includes(m.ulp)), T = tidx();
  const pv = k => sum(pm.filter(m=>m.k12===k).map(m=>d.prod?.[m.id]));
  const tv = (k,j,i,c) => +(d.tul?.[k]?.[j]?.[i]?.[c] || 0);
  const tsum = (j,c) => sum(U.map(k=>tv(k,j,T.jml,c)));
  const c = {p,u,days:daysIn(p)};
  c.pltd = pv('PLTD'); c.beli = pv('BELI'); c.plts = pv('PLTS');
  c.bruto = c.pltd + c.beli + c.plts;                                // 12RB kol 9 = 3+4+5+6+7+8
  c.ps = sum(pm.map(m=>d.ps?.[m.id])); c.st = sum(pm.map(m=>d.st?.[m.id]));
  c.psKit = c.ps + c.st;                                             // NERACA 2 = 2.1 + 2.2
  c.netto = c.bruto - c.psKit; c.siap = c.netto;                     // NERACA 3 & 6 (4 dan 5 = 0)
  c.pssd = sum(U.map(k=>pssdKwh(d,k)));                              // NERACA 7
  c.jual = tsum('TOTAL',2); c.lpb = tsum('LPB',2); c.pasca = tsum('NORMAL',2);
  c.jualTM = sum(U.flatMap(k=>T.tm.map(i=>tv(k,'TOTAL',i,2)))); c.jualTT = 0; c.jualTR = c.jual - c.jualTM;
  c.plg = tsum('TOTAL',0); c.rp = tsum('TOTAL',10);
  c.eminTT = sum(U.map(k=>d.emin?.[k]?.tt)); c.eminTM = sum(U.map(k=>d.emin?.[k]?.tm)); c.eminTR = sum(U.map(k=>d.emin?.[k]?.tr));
  c.emin = c.eminTT + c.eminTM + c.eminTR;                           // NERACA 9 / 12RB kol 16
  c.p2tl = sum(U.map(k=>d.p2tl?.[k]?.kwh));
  c.p2tlRp = U.every(k=>d.p2tl?.[k]?.rp!=null) ? sum(U.map(k=>d.p2tl[k].rp)) : null;
  c.p2tlN  = U.every(k=>d.p2tl?.[k]?.n!=null) ? sum(U.map(k=>d.p2tl[k].n)) : null;
  c.R = c.jual - c.emin;                                             // 12RB kol 18 kWh jual tanpa E-min
  c.T = c.R - c.p2tl;                                                // 12RB kol 20 tanpa P2TL
  c.susE = c.siap - c.pssd - c.jual;                                 // NERACA 10.1 (dengan E-min)
  c.U = c.siap - c.pssd - c.R;                                       // 12RB kol 21 = NERACA 11.1
  c.V = c.siap ? c.U/c.siap*100 : null;                              // 12RB kol 22
  c.X = c.siap - c.pssd - c.T;                                       // 12RB kol 24
  c.Y = c.siap ? c.X/c.siap*100 : null;                              // 12RB kol 25
  MEMO.set(key,c); return c;
}
function calc(p,u){
  const c = base(p,u); if(!c) return null;
  const y = p.slice(0,4), m = +p.slice(5,7)-1;
  let sU=0,sX=0,sN=0,sE=0;
  for(let i=0;i<=m;i++){ const b = base(per(y,i),u); if(!b) continue; sU+=b.U; sX+=b.X; sN+=b.siap; sE+=b.susE; }
  const t = DB.target?.[y]?.[u]?.[m];
  return Object.assign({}, c, {
    kumU:sU, kumN:sN, kumE:sE,
    W: sN ? sU/sN*100 : null,                                       // 12RB kol 23 kumulatif
    Z: sN ? sX/sN*100 : null,                                       // 12RB kol 26
    kumEp: sN ? sE/sN*100 : null,                                   // NERACA 10.4
    AA: t==null || t==='' ? null : +t,                              // target KPI
    AB: t ? 2 - (sU/sN*100)/t : null,                               // pencapaian = 2 - (realisasi/target)
  });
}
const yearCalc = (y,u) => BULAN.map((_,i)=>calc(per(y,i),u));

/* =====================================================================
   PARSER FILE
   ===================================================================== */
const txt = v => String(v??'').replace(/\s+/g,' ').trim().toUpperCase();
function grid(ws){ // baris x kolom dengan kolom absolut (A = 0)
  if(!ws || !ws['!ref']) return [];
  const r = XLSX.utils.decode_range(ws['!ref']);
  return XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:null,blankrows:true,range:{s:{r:0,c:0},e:r.e}});
}
const sheetBy = (wb,re) => wb.Sheets[wb.SheetNames.find(n=>re.test(n.trim()))];
function findCell(g,re,from=0){ for(let r=from;r<g.length;r++) for(let c=0;c<(g[r]||[]).length;c++) if(re.test(txt(g[r][c]))) return [r,c]; return null; }
function periodFrom(s){
  const m = txt(s).match(new RegExp(`(${BULAN.join('|')})\\s+(?:TAHUN\\s+)?(\\d{4})`));
  return m ? per(m[2], BULAN.indexOf(m[1])) : null;
}
const headText = g => g.slice(0,10).flat().map(txt).join(' ');
// ULP dibaca dari judul di dalam file dulu (mis. "ULP NABIRE KOTA"), nama file hanya cadangan
function ulpOf(name,g){ const f = s => /ENARO/.test(s) ? 'ENARO' : /KOTA/.test(s) ? 'KOTA' : null; return f(headText(g)) || f(txt(name)); }
function pusatOf(s){
  s = txt(s);
  const L = [[/IPP|MPP/,'PLTMG IPP MPP NABIRE 2'],[/PLTMG/,'PLTMG NABIRE 1'],[/KALIBOBO/,'KALIBOBO'],[/NAPAN/,'NAPAN'],[/TOPO/,'TOPO'],[/SIRIWO/,'SIRIWO'],
             [/MASIPAWA/,'MASIPAWA'],[/AKUDIOMI/,'AKUDIOMI'],[/MO+RAKAMA/,'MOORAKAMA'],[/DEIYAI/,'DEIYAI'],[/DOGIYAI/,'DOGIYAI'],[/SUGAPA/,'SUGAPA'],
             [/ENAROTALI/,'ENAROTALI'],[/PLTD (I )?NABIRE/,'PLTD NABIRE']];
  for(const [re,p] of L) if(re.test(s)) return p; return null;
}

/* ---- 1. Laporan Bulanan Nusa Daya (.xlsx) : STAND KWH PRODUKSI, PS, SUSUT TRAFO ---- */
function parseNusaDaya(wb){
  const sp = grid(sheetBy(wb,/^STAND KWH PRODUKSI$/i));
  const hP = findCell(sp,/^PERIODE/); const p = hP && periodFrom(sp[hP[0]].map(txt).join(' '));
  const hPL = findCell(sp,/^PUSAT LISTRIK$/), hK = findCell(sp,/^HASIL AKHIR/);
  if(!p || !hPL || !hK) throw 'sheet STAND KWH PRODUKSI tidak dikenali';
  const prod = {}, cnt = {}, warn = [];
  for(let r=hPL[0]+1;r<sp.length;r++){
    const row = sp[r]||[]; if(/^JUMLAH/.test(txt(row.slice(0,hPL[1]+1).join(' ')))) break;
    const name = txt(row[hPL[1]]); if(!name) continue;
    const pu = pusatOf(name); if(!pu){ warn.push('pusat tidak dikenal: '+name); continue; }
    cnt[pu] = (cnt[pu]||0)+1; const m = byPusat(pu)[cnt[pu]-1];
    if(!m){ warn.push(`${name} baris ke-${cnt[pu]} tidak ada di master`); continue; }
    prod[m.id] = num(row[hK[1]]);
  }
  // PS : kolom PS MURNI, dipetakan ke mesin seperti di sheet PS
  const pr = grid(sheetBy(wb,/^PS$/i)), hM = findCell(pr,/^PS MURNI$/), hL = findCell(pr,/TRAFO PEMAKAIAN SENDIRI/);
  const ps = {}; let sec = '';
  if(hM && hL){
    const lc = hL[1], nc = lc-1;
    for(let r=hM[0]+1;r<pr.length;r++){
      const row = pr[r]||[], lab = txt(row[lc]);
      if(/^TOTAL PEMAKAIAN/.test(txt(row[nc])+lab)) break;
      if(typeof row[nc]==='number' && lab) sec = lab;
      const v = row[hM[1]];
      if(typeof v!=='number' || !lab || /^JUMLAH/.test(lab)) continue;
      const id = mapPS(sec,lab); if(!id){ warn.push('PS tidak terpetakan: '+sec+' / '+lab); continue; }
      ps[id] = (ps[id]||0) + v;
    }
  } else warn.push('sheet PS: kolom PS MURNI tidak ditemukan');
  // ST : kolom bulan laporan, per unit trafo
  const st = parseST(grid(sheetBy(wb,/^SUSUT TRAFO$/i)), +p.slice(5,7)-1, warn);
  const d = ensure(p); d.prod = prod; d.ps = ps; d.st = st; d.src = Object.assign(d.src||{}, {nd:new Date().toISOString()});
  ensurePssd(p);
  const s = k => fmt(sum(MESIN.filter(m=>m.ulp===k).map(m=>prod[m.id])),2);
  return {p, msg:`Nusa Daya ${p}: produksi ${Object.keys(prod).length} mesin (Kota ${s('KOTA')} · Enaro ${s('ENARO')} kWh), PS ${fmt(sum(Object.values(ps)),2)}, ST ${fmt(sum(Object.values(st)),2)} kWh`, warn};
}
function mapPS(sec,lab){
  const s = sec+' '+lab, nab = byPusat('PLTD NABIRE');
  if(/AUX\s*1/.test(lab)) return byPusat('PLTMG NABIRE 1')[0].id;
  if(/AUX\s*2/.test(lab)) return byPusat('PLTMG NABIRE 1')[1].id;
  if(/AUX\s*3/.test(lab)) return byPusat('PLTMG NABIRE 1')[2].id;
  if(/SANG\s*YONG\s*1/.test(lab)) return nab[0].id;
  if(/SANG\s*YONG\s*2/.test(lab)) return nab[1].id;
  if(/MTU\s*#?\s*1/.test(lab) && /NABIRE/.test(sec)) return nab[2].id;
  if(/MTU\s*#?\s*2/.test(lab) && /NABIRE/.test(sec)) return nab[3].id;
  if(/KALIBOBO/.test(s)) return byPusat('KALIBOBO')[/KOMATSU|DEUTZ/.test(lab)?1:0].id;
  const pu = pusatOf(lab) || pusatOf(sec); return pu ? byPusat(pu)[0].id : null;
}
function parseST(g, m, warn){
  const st = {}; if(!g.length){ warn.push('sheet SUSUT TRAFO tidak ada'); return st; }
  const hJ = findCell(g,/^JAN(UARI)?$/); if(!hJ){ warn.push('sheet SUSUT TRAFO: kolom bulan tidak ditemukan'); return st; }
  const col = hJ[1]+m, start = (findCell(g,/^RINCIAN$/)||[0])[0];
  let sec = '', pu = null;
  for(let r=start;r<g.length;r++){
    const row = g[r]||[], b = txt(row[1]), cName = txt(row[2]), all = txt(row.slice(0,4).join(' '));
    if(/^TOTAL SUSUT TRAFO UP3/.test(all)) break;
    if(/SUSUT TRAFO PLTMG 1/.test(all)){ sec='MG1'; continue; }
    if(/SUSUT TRAFO PLTMG 2/.test(all)){ sec='MG2'; continue; }
    if(/ULP ENAROTALI|ULP NABIRE KOTA/.test(cName) && !/^\d+$/.test(b)){ sec='ULP'; pu=null; continue; }
    const v = row[col];
    if((sec==='MG1'||sec==='MG2') && cName==='TOTAL'){
      if(typeof v==='number') st[(sec==='MG1'?byPusat('PLTMG NABIRE 1')[0]:byPusat('PLTMG IPP MPP NABIRE 2')[0]).id] = v; continue;
    }
    if(sec!=='ULP') continue;
    if(/^\d+$/.test(b) && cName){ pu = pusatOf(cName.replace(/^KP /,'')); if(pu && typeof v==='number') st[byPusat(pu)[0].id] = v; continue; }
    const u = cName.match(/^UNIT\s*#\s*(\d+)/);
    if(u && pu){ const mm = byPusat(pu)[+u[1]-1]; if(mm){ if(typeof v==='number') st[mm.id] = v; } else warn.push(`ST ${pu} unit #${u[1]} tidak ada di master`); }
  }
  return st;
}

/* ---- 2. TUL 309 (.xls AP2T) : kolom kWh berformat 2,300.65 diseragamkan otomatis ---- */
function parseTUL(name,g){
  const ulp = ulpOf(name,g);
  // jenis dari judul AP2T "LAPORAN PENJUALAN TENAGA LISTRIK VERSI PUSAT LPB|NORMAL|TOTAL", cadangan: nama file
  const jh = headText(g).match(/VERSI PUSAT\s+(LPB|NORMAL|TOTAL)\b/), nm = txt(name);
  const j = jh ? jh[1] : /NORMAL/.test(nm) ? 'NORMAL' : /LPB/.test(nm) ? 'LPB' : /TOTAL/.test(nm) ? 'TOTAL' : null;
  if(!j) throw 'jenis TUL (LPB/NORMAL/TOTAL) tidak ditemukan di judul maupun nama file';
  const p = periodFrom(headText(g)), h = findCell(g,/^TARIF$/);
  if(!ulp || !p || !h) throw 'judul TUL 309 tidak dikenali (ULP/bulan/kolom TARIF)';
  const tc = h[1], OFF = [4,5,6,7,8,9,10,12,13,14,15];   // posisi kolom relatif thd kolom TARIF
  const labels = [], vals = []; let textCols = 0;
  for(let r=h[0]+1;r<g.length;r++){
    const row = g[r]||[], lab = String(row[tc]??'').replace(/\s+/g,' ').trim();
    if(!lab || /^\d+$/.test(lab)) continue;
    if(/^KETERANGAN/i.test(lab)) break;
    labels.push(lab);
    vals.push(OFF.map(o=>{ const x=row[tc+o]; if(typeof x==='string' && /\d/.test(x)) textCols++; return num(x); }));
    if(/^JUMLAH$/i.test(lab)) break;
  }
  if(!DB.tarif?.length) DB.tarif = labels;
  if(labels.length !== DB.tarif.length) throw `jumlah baris tarif ${labels.length}, seharusnya ${DB.tarif.length}`;
  const d = ensure(p); d.tul[ulp] = d.tul[ulp] || {}; d.tul[ulp][j] = vals;
  const J = vals[vals.length-1];
  return {p, msg:`TUL 309 ${UNIT[ulp]} ${j} ${p}: ${labels.length} baris tarif, ${fmt(J[0])} pelanggan, ${fmt(J[2],2)} kWh` + (textCols?` · ${textCols} sel angka-teks diseragamkan`:'')};
}

/* ---- 3. EMIN (.xls AP2T) : kWh E-min − kWh riil ; TM = I.3 + P.2 ---- */
function parseEMIN(name,g){
  const ulp = ulpOf(name,g), p = periodFrom(headText(g)), h = findCell(g,/^TARIF$/);
  if(!ulp || !p || !h) throw 'judul EMIN tidak dikenali';
  let plg=null, em=0, ri=0, tmE=0, tmR=0, ttE=0, ttR=0;
  for(let r=h[0]+1;r<g.length;r++){
    const row = g[r]||[], lab = txt(row[h[1]]); if(!lab) continue;
    const ns = row.slice(h[1]+1).filter(x=>typeof x==='number'); if(ns.length<4) continue;
    const [,,e,rr] = ns;
    if(/^TOTAL/.test(lab)){ em=e; ri=rr; plg=ns[1]; break; }
    if(/^(I\.3|P\.2)\b/.test(lab) || /^[STBCL]\s*\/\s*TM|^[SRB]\.[23]\s*\/\s*>\s*200/.test(lab)){ tmE+=e; tmR+=rr; }
    if(/30\.000 KVA KEATAS|\/\s*TT/.test(lab)){ ttE+=e; ttR+=rr; }
  }
  const tm = tmE-tmR, tt = ttE-ttR, tr = (em-ri)-tm-tt;
  ensure(p).emin[ulp] = {tt, tm, tr, plg};          // plg = jumlah pelanggan E-min (baris TOTAL)
  return {p, msg:`EMIN ${UNIT[ulp]} ${p}: TT ${fmt(tt)} · TM ${fmt(tm)} · TR ${fmt(tr)} kWh (E-min − riil)`};
}

/* ---- 4. P2TL (.xls) ---- */
function parseP2TL(name,g){
  const ulp = ulpOf(name,g), p = periodFrom(headText(g));
  let t = null; for(let r=g.length-1;r>=0 && !t;r--) (g[r]||[]).forEach((v,c)=>{ if(!t && txt(v)==='TOTAL') t=[r,c]; });
  if(!ulp || !p || !t) throw 'baris TOTAL P2TL tidak ditemukan';
  const vals = g[t[0]].slice(t[1]+1).filter(x=>typeof x==='number');
  const hdr = findCell(g,/^NOAGENDA$/);
  const n = g.slice(hdr?hdr[0]+1:0, t[0]).filter(r=>(r||[]).some(x=>/^P2TL\/|^\d{15,}$/.test(String(x??'')))).length;
  ensure(p).p2tl[ulp] = {kwh:vals[0], rp:Math.max(...vals), n};
  return {p, msg:`P2TL ${UNIT[ulp]} ${p}: ${n} kasus, ${fmt(vals[0])} kWh, Rp ${fmt(Math.max(...vals))}`};
}

/* ---- PSSD & target (format sheet PSSD dan 12RB pada workbook SUSUT) ---- */
const atx = (g,r,c) => (g[r-1]||[])[c];                 // r: nomor baris Excel, c: indeks kolom (A=0)
// Tabel PSSD dicari dari isinya, bukan dari nama sheet / posisi kolom:
//   baris judul berisi "NO" & "PERALATAN", lalu satu blok per bulan berjudul "NOVEMBER 2026" (teks atau tanggal),
//   tiap blok: WATT | JAM NYALA | JUMLAH KOTA | JUMLAH ENARO; baris data dikenali dari nomor urut 1..31 di kolom NO.
const hdrPer = v => { if(typeof v==='number' && v>36000 && v<73000){ const d = XLSX.SSF.parse_date_code(v); return per(d.y, d.m-1); }
                      return v==null ? null : periodFrom(v); };
function findPssdTable(g){
  const pr = findCell(g,/^PERALATAN$/); if(!pr) return null;
  const hr = pr[0], row = g[hr]||[];
  let noCol = row.findIndex(v=>/^NO\.?$/.test(txt(v))); if(noCol<0) noCol = pr[1]-1;
  const blocks = [];
  for(let r=Math.max(0,hr-1); r<=hr+1; r++) (g[r]||[]).forEach((v,c)=>{ const p = c>pr[1] ? hdrPer(v) : null; if(p && !blocks.some(b=>b.p===p)) blocks.push({p,c}); });
  if(!blocks.length) return null;
  const rows = {};                                         // nomor item -> indeks baris
  for(let r=hr+1; r<g.length; r++){ const v = (g[r]||[])[noCol];
    if(/TOTAL/.test(txt(v)) || /TOTAL PSSD/.test(txt((g[r]||[])[pr[1]]))) break;
    const n = typeof v==='number' ? v : /^\d+$/.test(String(v??'').trim()) ? +v : null;
    if(n>=1 && n<=PSSD_ITEMS.length && rows[n]==null) rows[n] = r; }
  if(Object.keys(rows).length < 10) return null;
  return {blocks, rows};
}
function readPssdGrid(g){
  const t = findPssdTable(g); if(!t) return [];
  const done = [];
  t.blocks.forEach(({p,c})=>{
    const v = (i,k) => { const r = t.rows[i+1]; return r==null ? 0 : num((g[r]||[])[c+k]); };
    const s = {nama:[...PSSD_ITEMS], watt:[], jam:[], qK:[], qE:[]};
    PSSD_ITEMS.forEach((_,i)=>{ s.watt.push(v(i,0)); s.jam.push(v(i,1)); s.qK.push(v(i,2)); s.qE.push(v(i,3)); });
    if(!s.qK.some(x=>x) && !s.qE.some(x=>x)) return;      // blok bulan yang belum diisi dilewati
    const d = ensure(p); d.pssd = s; delete d.pssdCopy; done.push(p);
  });
  return done;
}
function readTarget(RB, y){
  // target KPI dari 12RB kolom AA (baris 6 UP3, 25 Kota, 44 Enaro)
  DB.target[y] = DB.target[y] || {}; let n = 0;
  [['UP3',6],['KOTA',25],['ENARO',44]].forEach(([u,r0])=>{ DB.target[y][u] = BULAN.map((_,m)=>{ const v=atx(RB,r0+m,26); if(typeof v==='number'){ n++; return v; } return DB.target[y][u]?.[m]??null; }); });
  return n;
}
const isPssdBook = wb => wb.SheetNames.some(n=>/^(PSSD|12\s*RB)$/i.test(n.trim()) || findPssdTable(grid(wb.Sheets[n])));
function parsePssdFile(wb, fname){
  const done = [];
  wb.SheetNames.forEach(n=>{ if(!/^12\s*RB$/i.test(n.trim())) readPssdGrid(grid(wb.Sheets[n])).forEach(p=>{ if(!done.includes(p)) done.push(p); }); });
  done.sort();
  const RB = grid(sheetBy(wb,/^12\s*RB$/i));
  const y = done.length ? done[done.length-1].slice(0,4) : (String(fname).match(/\b(20\d\d)\b/)||[,new Date().getFullYear()])[1];
  const nt = RB.length ? readTarget(RB,y) : 0;
  if(!done.length && !nt) throw 'tabel PSSD tidak ditemukan (perlu judul NO, PERALATAN, bulan, WATT, JAM NYALA, jumlah Kota & Enaro)';
  const tot = p => fmt(pssdKwh(DB.data[p],'KOTA')+pssdKwh(DB.data[p],'ENARO'),0);
  return {p:done[done.length-1]||null, msg:[done.length?`PSSD ${done.map(p=>`${BLN[+p.slice(5,7)-1]} ${p.slice(0,4)} (${tot(p)} kWh)`).join(', ')}`:'', nt?`target susut ${y}: ${nt} isian`:''].filter(Boolean).join(' · ')};
}

/* ---- 5. Spreadsheet SUSUT UP3 NABIRE (impor data bulan-bulan sebelumnya) ---- */
function parseSusut(wb, fname){
  const P = grid(wb.Sheets['PRODUKSI']), PS = grid(wb.Sheets['PS']), ST = grid(wb.Sheets['ST']), E = grid(wb.Sheets['EMIN']),
        T = grid(wb.Sheets['TUL 309']), N = grid(wb.Sheets['NERACA ENERGI']), PD = grid(wb.Sheets['PSSD']), RB = grid(wb.Sheets['12RB']);
  const y = (headText(PD).match(/\b(20\d\d)\b/)||String(fname).match(/\b(20\d\d)\b/)||[,new Date().getFullYear()])[1];
  const at = (g,r,c) => (g[r-1]||[])[c];               // r: nomor baris Excel, c: indeks kolom (A=0)
  // label tarif dari blok TUL 309 (baris 9..76), koma -> titik
  DB.tarif = []; for(let r=9;r<=76;r++) DB.tarif.push(String(at(T,r,2)??'').replace(/,/g,'.').replace(/\s+/g,' ').trim());
  const BLOK = {KOTA:{LPB:9,NORMAL:87,TOTAL:165}, ENARO:{LPB:244,NORMAL:322,TOTAL:400}};
  const done = [];
  for(let m=0;m<12;m++){
    if(!(num(at(P,7,6+m)) > 0)) continue;              // PRODUKSI!G7.. = total UP3
    const p = per(y,m), d = ensure(p);
    d.prod = {}; d.ps = {}; d.st = {};
    MESIN.forEach(x=>{ d.prod[x.id] = num(at(P,x.rP,6+m));
      if(x.rPS) d.ps[x.id] = num(at(PS,x.rPS,7+m)); if(x.rST) d.st[x.id] = num(at(ST,x.rST,7+m)); });
    d.emin = {KOTA:{tt:num(at(E,8,3+m)),tm:num(at(E,9,3+m)),tr:num(at(E,10,3+m))}, ENARO:{tt:num(at(E,13,3+m)),tm:num(at(E,14,3+m)),tr:num(at(E,15,3+m))}};
    d.tul = {};
    for(const k of ['KOTA','ENARO']){ d.tul[k] = {};
      for(const j of ['LPB','NORMAL','TOTAL']){ const r0 = BLOK[k][j], c0 = 3+12*m;
        d.tul[k][j] = Array.from({length:68},(_,i)=>Array.from({length:11},(_,c)=>num(at(T,r0+i,c0+c)))); } }
    const pk = at(N,114,3+m), pe = at(N,171,3+m);
    d.p2tl = {KOTA:{kwh:num(pk)}, ENARO:{kwh:num(pe)}};
    d.src = {susut:fname};
    done.push(p);
  }
  readPssdGrid(PD);
  readTarget(RB, y);
  save();
  // rekonsiliasi: susut % hasil hitung dashboard vs nilai di 12RB
  const cek = [];
  done.forEach(p=>{ const m=+p.slice(5,7)-1;
    [['UP3',6],['KOTA',25],['ENARO',44]].forEach(([u,r0])=>{ const ref = at(RB,r0+m,21), c = calc(p,u);
      if(typeof ref==='number' && Math.abs(ref-c.V)>0.005) cek.push(`${BLN[m]} ${u}: 12RB ${fmt(ref,3)}% vs hitung ${fmt(c.V,3)}%`); }); });
  return {p:done[done.length-1], msg:`Spreadsheet SUSUT: ${done.length} bulan diimpor (${done.map(p=>BLN[+p.slice(5,7)-1]).join(', ')}).`,
          warn: cek.length ? ['Selisih susut % vs sheet 12RB: '+cek.join('; ')] : [], ok: cek.length ? null : 'Rekonsiliasi: susut % semua bulan & unit sama dengan sheet 12RB.'};
}

async function handleFiles(files, log){
  let last = null;
  for(const f of files){
    try{
      const wb = XLSX.read(await f.arrayBuffer());
      const nm = txt(f.name); let r;
      if(wb.SheetNames.includes('12RB') && wb.SheetNames.includes('NERACA ENERGI')) r = parseSusut(wb, f.name);
      else if(wb.SheetNames.includes('DATA SUSUT') && typeof parsePrognosaFile==='function') r = parsePrognosaFile(wb, f.name);   // file PROGNOSA SUSUT → target
      else if(wb.SheetNames.some(s=>/STAND KWH/i.test(s))) r = parseNusaDaya(wb);
      else if(typeof isKbFile==='function' && isKbFile(wb)) r = parseKbFile(wb, f.name);   // GB / GM (Kelainan Baca)
      else if(/PSSD/.test(nm) || isPssdBook(wb)) r = parsePssdFile(wb, f.name);
      else {
        const g = grid(wb.Sheets[wb.SheetNames[0]]), h = headText(g);
        if(/TUL/.test(nm) || /PENJUALAN TENAGA LISTRIK/.test(h)) r = parseTUL(f.name,g);
        else if(/EMIN|E-MIN/.test(nm) || /E-MIN/.test(h)) r = parseEMIN(f.name,g);
        else if(/P2TL/.test(nm) || /TAGIHAN SUSULAN/.test(h)) r = parseP2TL(f.name,g);
        else throw 'jenis file tidak dikenali';
      }
      log(`<span class="ok">✔</span> <b>${esc(f.name)}</b> — ${esc(r.msg)}`);
      (r.warn||[]).forEach(w=>log(`<span class="err">⚠ ${esc(w)}</span>`));
      if(r.ok) log(`<span class="ok">✔ ${esc(r.ok)}</span>`);
      last = r.p || last;
    }catch(e){ log(`<span class="err">✖ <b>${esc(f.name)}</b> — ${esc(e.message||e)}</span>`); }
  }
  save(); return last;
}

/* =====================================================================
   TAMPILAN
   ===================================================================== */
const $ = s => document.querySelector(s);
const S = {v:'dash', tab:{prod:'PRODUKSI', tul:'TOTAL'}};
const curP = () => $('#period').value, curU = () => $('#unit').value;
const curY = () => curP().slice(0,4), curM = () => +curP().slice(5,7)-1;
const card = (title, body, sub='') => `<div class="card"><h2>${title}</h2>${sub?`<div class="sub">${sub}</div>`:''}${body}</div>`;
const ICON = {
  prod:'<path d="M13 2 4 14h7l-1 8 9-12h-7z"/>',
  jual:'<path d="M3 12h4l3-8 4 16 3-8h4"/>',
  sus:'<path d="M3 7l6 6 4-4 8 8"/><path d="M21 11v6h-6"/>',
  kum:'<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1"/>',
  p2tl:'<path d="M12 3 4 6v6c0 5 3.5 8 8 9 4.5-1 8-4 8-9V6z"/><path d="m9 12 2 2 4-4"/>',
  up:'<path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/>'};
const svgI = k => `<svg viewBox="0 0 24 24">${ICON[k]||''}</svg>`;
const kpi = (l,v,unit,s='',k='') => `<div class="kpi ${k?'k-'+k:''}">${k?`<div class="ic">${svgI(k)}</div>`:''}<div class="l">${l}</div><div class="v">${v}${unit?` <small>${unit}</small>`:''}</div><div class="s">${s}</div></div>`;
const tabs = (key, list) => `<div class="tabs">${list.map(([k,l])=>`<button data-tab="${key}" data-k="${k}" class="${S.tab[key]===k?'on':''}">${l}</button>`).join('')}</div>`;
const td = (v,d=0,cls='') => `<td class="n ${cls}">${fmt(v,d)}</td>`;
const monthHead = (sel) => BLN.map((b,i)=>`<th class="${i===sel?'sel':''}">${b}</th>`).join('');
const noData = () => `<div class="note">Belum ada data untuk periode ini. Buka menu <b>Upload Data</b>.</div>`;

/* ---- DASHBOARD ---- */
function vDash(){
  const p = curP(), u = curU(), c = calc(p,u); if(!c) return noData();
  const st = c.AB==null ? '' : c.AB>=1 ? '<span class="badge b-ok">Tercapai</span>' : '<span class="badge b-bad">Belum tercapai</span>';
  const p2 = c.p2tlRp!=null ? `Rp ${fmt(c.p2tlRp)}${c.p2tlN!=null?` · ${c.p2tlN} kasus`:''}` : 'Rp: upload file P2TL';
  const miss = missing(p);
  const b = calc(prevP(p),u), dv = b && c.V!=null && b.V!=null ? c.V-b.V : null;
  let h = `<div class="hero"><h3>Susut Distribusi ${Unit(u)} · ${Bln(curM())} ${curY()}</h3>
    <p>Rekap otomatis dari Laporan Nusa Daya, TUL 309, EMIN, P2TL, dan PSSD yang diimport. Susut dihitung tanpa E-min sesuai rumus 12RB.</p>
    <div class="chips"><span class="chip">Susut bulan ini <b>${fmt(c.V,2)} %</b></span><span class="chip">Kumulatif <b>${fmt(c.W,2)} %</b> / target ${c.AA!=null?fmt(c.AA,2)+' %':'–'}</span>
    ${dv!=null?`<span class="chip">${dv<=0?'▼':'▲'} ${fmt(Math.abs(dv),2)} poin dari ${Bln(+prevP(p).slice(5,7)-1)}</span>`:''}
    <span class="chip">${miss.length?`Data belum lengkap (${miss.length})`:'Data lengkap ✔'}</span></div></div>` +
  (miss.length ? `<div class="note">Data ${BULAN[curM()]} belum lengkap: ${miss.join(', ')}.</div>` : '') +
  `<div class="kpis">
    ${kpi('Produksi Netto (Siap Salur)',fmt(c.siap),'kWh',`Bruto ${fmt(c.bruto)} − PS ${fmt(c.ps)} − ST ${fmt(c.st)}`,'prod')}
    ${kpi('Energi Jual (TUL 309)',fmt(c.jual),'kWh',`Tanpa E-min ${fmt(c.R)} kWh`,'jual')}
    ${kpi('Susut Bulan Ini',fmt(c.V,2),'%',`${fmt(c.U)} kWh · tanpa E-min`,'sus')}
    ${kpi('Susut Kumulatif',fmt(c.W,2),'%',`Target ${c.AA!=null?fmt(c.AA,2)+' %':'–'} · Pencapaian ${c.AB!=null?fmt(c.AB*100,1)+' %':'–'} ${st}`,'kum')}
    ${kpi('P2TL Bulan Ini',fmt(c.p2tl),'kWh',p2,'p2tl')}
  </div>
  <div class="grid2">
    ${card('Tren Susut Bulanan (%)', `<div class="legend"><span><i></i>Realisasi bulanan</span><span><i class="d"></i>Target kumulatif</span></div><div id="ch1"></div>`, `${UNIT[u]} · ${curY()} · susut distribusi tanpa E-min`)}
    ${card('Produksi per Kelompok Pembangkit', '<div id="ch2"></div>', `${UNIT[u]} · ${BULAN[curM()]} ${curY()} · kWh`)}
  </div>`;
  h += card('Rekap Bulanan', rekapTable(u), 'Susunan sesuai sheet REKAP');
  return h;
}
function afterDash(){
  const u = curU(), Y = yearCalc(curY(),u);
  lineChart($('#ch1'), Y.map(c=>c?.V??null), Y.map(c=>c?.AA??null), '%');
  const d = DB.data[curP()]; if(!d) return;
  const items = []; ulps(u).forEach(k=>GRP[k].forEach(([g,l])=>{ items.push([(u==='UP3'?(k==='KOTA'?'Kota · ':'Enaro · '):'')+g, sum(MESIN.filter(m=>m.ulp===k&&m.grp===g).map(m=>d.prod?.[m.id]))]); }));
  hbars($('#ch2'), items);
}
function rekapTable(u){
  const Y = yearCalc(curY(),u), sel = curM();
  const rows = [['KWH PRODUKSI BRUTO','bruto'],['PS SENTRAL KIT','ps'],['SUSUT TRAFO KIT','st'],['KWH PRODUKSI NETTO','netto',1],['PSSD','pssd'],
    ['KWH JUAL PRABAYAR','lpb'],['KWH JUAL PASKABAYAR','pasca'],['KWH EMIN','emin'],['TOTAL KWH JUAL (+ EMIN)','jual',1],['TOTAL KWH JUAL (- EMIN)','R',1],
    ['SUSUT DIST TANPA EMIN','U',1],['SUSUT DIST TANPA EMIN (%)','V',1,'%']];
  let h = `<div class="tw"><table class="x"><thead><tr><th class="fz">URAIAN</th><th>SATUAN</th><th>TOTAL</th>${monthHead(sel)}</tr></thead><tbody>`;
  rows.forEach(([l,k,b,unit])=>{
    const vals = Y.map(c=>c?c[k]:null);
    const tot = unit ? (()=>{ const n=sum(Y.map(c=>c?.siap)); return n? sum(Y.map(c=>c?.U))/n*100 : null; })() : sum(vals);
    h += `<tr class="${b?'h':''}"><td class="fz">${l}</td><td class="c">${unit||'KWH'}</td>${td(tot,unit?2:0)}${vals.map((v,i)=>td(v,unit?2:0,i===sel?'sel':'')).join('')}</tr>`;
  });
  return h+'</tbody></table></div>';
}

/* ---- PRODUKSI / PS / ST ---- */
function vProd(){
  const t = S.tab.prod, key = {PRODUKSI:'prod',PS:'ps',ST:'st'}[t], u = curU(), y = curY(), sel = curM();
  const val = (m,i) => DB.data[per(y,i)]?.[key]?.[m.id];
  const tot = (list,i) => { const d = DB.data[per(y,i)]; return d ? sum(list.map(m=>d[key]?.[m.id])) : null; };
  const row = (cells,cls='') => `<tr class="${cls}">${cells}</tr>`;
  const months = (fn) => BULAN.map((_,i)=>td(fn(i),2,i===sel?'sel':'')).join('') + td(sum(BULAN.map((_,i)=>fn(i))),2);
  let h = `<div class="tw"><table class="x"><thead><tr><th class="fz">PUSAT LISTRIK</th><th>UNIT</th><th>MEREK</th><th>TIPE</th><th>SERI</th>${monthHead(sel)}<th>TOTAL</th></tr></thead><tbody>`;
  // ringkasan atas
  if(u==='UP3'){
    h += row(`<td class="fz" colspan="5"><b>UP3 NABIRE</b></td>${'<td></td>'.repeat(13)}`,'h');
    ['KOTA','ENARO'].forEach(k=>h += row(`<td class="fz" colspan="5">${UNIT[k]}</td>${months(i=>tot(MESIN.filter(m=>m.ulp===k),i))}`));
    h += row(`<td class="fz" colspan="5">TOTAL</td>${months(i=>tot(MESIN,i))}`,'t') + '<tr class="gap"><td colspan="18"></td></tr>';
  }
  ulps(u).forEach(k=>{
    const ms = MESIN.filter(m=>m.ulp===k);
    h += row(`<td class="fz" colspan="5"><b>${UNIT[k]}</b></td>${'<td></td>'.repeat(13)}`,'h');
    ms.forEach(m=>h += row(`<td class="fz">${m.pusat}</td><td class="c">${m.unit}</td><td>${m.merk}</td><td>${m.tipe}</td><td>${m.seri}</td>${months(i=>val(m,i))}`));
    h += '<tr class="gap"><td colspan="18"></td></tr>';
    GRP[k].forEach(([g,l])=>h += row(`<td class="fz" colspan="5">${l.replace('PRODUKSI', t==='PRODUKSI'?'PRODUKSI':t)}</td>${months(i=>tot(ms.filter(m=>m.grp===g),i))}`,'h'));
    h += row(`<td class="fz" colspan="5">GRAND TOTAL</td>${months(i=>tot(ms,i))}`,'t') + '<tr class="gap"><td colspan="18"></td></tr>';
  });
  const src = {PRODUKSI:'sheet STAND KWH PRODUKSI kolom HASIL AKHIR (KWH)',PS:'sheet PS kolom PS MURNI',ST:'sheet SUSUT TRAFO kolom bulan laporan'}[t];
  return tabs('prod',[['PRODUKSI','Produksi'],['PS','PS (Pemakaian Sendiri)'],['ST','ST (Susut Trafo)']]) +
    card(`${t==='PRODUKSI'?'Produksi':t==='PS'?'Pemakaian Sendiri':'Susut Trafo'} per Mesin · ${UNIT[u]} · ${y} (kWh)`, h+'</tbody></table></div>', `Sumber: Laporan Bulanan Nusa Daya, ${src}`);
}

/* ---- TUL 309 ---- */
function tulVals(p,u,j){ // gabungan per baris tarif
  const d = DB.data[p]; if(!d) return null;
  const blocks = ulps(u).map(k=>d.tul?.[k]?.[j]).filter(Boolean); if(!blocks.length) return null;
  return DB.tarif.map((_,i)=>Array.from({length:11},(_,c)=>sum(blocks.map(b=>b[i]?.[c]))));
}
function vTul(){
  const t = S.tab.tul, u = curU(), p = curP();
  const tb = tabs('tul',[['LPB','LPB (Prabayar)'],['NORMAL','Normal (Pascabayar)'],['TOTAL','Total'],['REKAP','Rekap kWh Jual']]);
  if(t==='REKAP') return tb + vKwhJual();
  const V = tulVals(p,u,t);
  if(!V) return tb + `<div class="note">File TUL 309 ${t} ${UNIT[u]} ${BULAN[curM()]} belum diupload.</div>`;
  let h = `<div class="tw"><table class="x"><thead>
   <tr><th class="fz" rowspan="3">TARIF</th><th rowspan="3">PELANGGAN</th><th rowspan="3">DAYA<br>(VA)</th><th colspan="4">PEMAKAIAN KWH</th><th colspan="5">RUPIAH PENJUALAN TENAGA LISTRIK</th></tr>
   <tr><th rowspan="2">JUMLAH</th><th rowspan="2">LWBP</th><th rowspan="2">WBP</th><th rowspan="2">KELEBIHAN<br>KVARH</th><th rowspan="2">BIAYA BEBAN</th><th colspan="3">BIAYA PEMAKAIAN</th><th rowspan="2">JUMLAH</th></tr>
   <tr><th>KWH</th><th>KEL. KVARH</th><th>TTLB</th></tr></thead><tbody>
   <tr class="s"><td class="fz c">1</td>${['2','3','4=5+6','5','6','7','8','9','10','11','12=8+9+10+11'].map(x=>`<td class="c">${x}</td>`).join('')}</tr>`;
  DB.tarif.forEach((l,i)=>{ const blok = /^\s*(I|II|III)\s*$/.test(l), jml = /^JUMLAH/i.test(l);
    h += `<tr class="${jml?(l.trim().toUpperCase()==='JUMLAH'?'t':'h'):''}"><td class="fz" style="${blok?'padding-left:38px':''}">${esc(l)}</td>${V[i].map((v,c)=>td(v,[2,3,4,5].includes(c)?2:0)).join('')}</tr>`; });
  return tb + card(`LAPORAN PENJUALAN TENAGA LISTRIK VERSI PUSAT ${t}`, h+'</tbody></table></div>', `${UNIT[u]} · BULAN : ${BULAN[curM()]} ${curY()} · semua angka sudah diseragamkan formatnya`);
}
function vKwhJual(){
  const u = curU(), y = curY(), sel = curM(), T = tidx();
  const g = (p,j,c,rows) => { const V = tulVals(p,u,j); return V ? sum(rows.map(i=>V[i]?.[c])) : null; };
  const sect = (title, j) => {
    let h = `<tr class="h"><td class="fz" colspan="10">${title}</td></tr>`;
    BULAN.forEach((b,i)=>{ const p = per(y,i);
      h += `<tr class="${i===sel?'sel':''}"><td class="fz">${b}</td>${[0,2,10].map(c=>td(g(p,j,c,[T.jml]),c===2?2:0)).join('')}</tr>`; });
    return h; };
  let h = `<div class="tw"><table class="x"><thead><tr><th class="fz">BULAN</th><th>JUMLAH PELANGGAN</th><th>KWH JUAL (KWH)</th><th>RUPIAH PENDAPATAN (RP)</th></tr></thead><tbody>`
    + sect('TOTAL','TOTAL') + sect('PRABAYAR (LPB)','LPB') + sect('PASCABAYAR (NORMAL)','NORMAL') + '</tbody></table></div>';
  // per tegangan
  let h2 = `<div class="tw"><table class="x"><thead><tr><th class="fz">BULAN</th><th>TEG.</th><th>JUMLAH PELANGGAN</th><th>KWH JUAL</th><th>RUPIAH</th></tr></thead><tbody>`;
  BULAN.forEach((b,i)=>{ const p = per(y,i), V = tulVals(p,u,'TOTAL'); if(!V) return;
    const tm = [0,2,10].map(c=>sum(T.tm.map(r=>V[r][c]))), tot = [0,2,10].map(c=>V[T.jml][c]);
    h2 += `<tr class="h"><td class="fz">${b}</td><td></td><td></td><td></td><td></td></tr>
      <tr><td class="fz"></td><td class="c">TR</td>${tot.map((v,k)=>td(v-tm[k],k===1?2:0)).join('')}</tr>
      <tr><td class="fz"></td><td class="c">TM</td>${tm.map((v,k)=>td(v,k===1?2:0)).join('')}</tr>`; });
  h2 += '</tbody></table></div>';
  // per golongan tarif (bulan terpilih)
  const V = tulVals(curP(),u,'TOTAL');
  let h3 = `<div class="tw"><table class="x"><thead><tr><th class="fz">GOLONGAN</th><th>JUMLAH PELANGGAN</th><th>KWH JUAL</th><th>RUPIAH</th></tr></thead><tbody>`;
  if(V) T.gol.forEach(([n,rows])=>h3 += `<tr><td class="fz">${n}</td>${[0,2,10].map(c=>td(sum(rows.map(r=>V[r]?.[c])),c===2?2:0)).join('')}</tr>`);
  h3 += '</tbody></table></div>';
  return `<div class="grid2">${card(`Data TUL 309 ${UNIT[u]} Tahun ${y}`, h, 'Susunan sesuai sheet KWH JUAL')}<div>${card(`Per Golongan Tarif · ${BULAN[sel]}`, h3)}${card('Per Tegangan (TR / TM)', h2, 'TM = tarif > 200 kVA & 30.000 kVA keatas')}</div></div>`;
}

/* ---- PSSD ---- */
function vPssd(){
  const p = curP(), u = curU(), d = DB.data[p]; if(!d) return noData();
  if(!d.pssd) ensurePssd(p), save();
  const s = d.pssd, K = u!=='ENARO', E = u!=='KOTA';
  const kw = (i,q) => (+s.watt[i]||0)*(+s.jam[i]||0)*(+q[i]||0)/1000;
  let h = `<div class="tw"><table class="x"><thead>
    <tr><th class="fz" rowspan="2">NO</th><th rowspan="2">PERALATAN</th><th rowspan="2">WATT</th><th rowspan="2">JAM NYALA</th><th colspan="${(K?1:0)+(E?1:0)+(u==='UP3'?1:0)}">JUMLAH (BUAH)</th><th colspan="${(K?1:0)+(E?1:0)+(u==='UP3'?1:0)}">KWH</th></tr>
    <tr>${K?'<th>ULP NABIRE KOTA</th>':''}${E?'<th>ULP ENAROTALI</th>':''}${u==='UP3'?'<th>TOTAL UP3</th>':''}${K?'<th>ULP NABIRE KOTA</th>':''}${E?'<th>ULP ENAROTALI</th>':''}${u==='UP3'?'<th>UP3 NABIRE</th>':''}</tr></thead><tbody>
    <tr class="s"><td class="fz c">a</td><td class="c">b</td><td class="c">c</td><td class="c">d</td>${K?'<td class="c">e</td>':''}${E?'<td class="c">f</td>':''}${u==='UP3'?'<td class="c">g = e + f</td>':''}${K?'<td class="c">c × d × e / 1000</td>':''}${E?'<td class="c">c × d × f / 1000</td>':''}${u==='UP3'?'<td class="c">c × d × g / 1000</td>':''}</tr>`;
  const inp = (k,i,w) => `<input class="${w?'w':''}" data-pssd="${k}" data-i="${i}" value="${s[k][i]??0}">`;
  s.watt.forEach((_,i)=>{
    h += `<tr><td class="fz c">${i+1}</td><td>${esc(s.nama?.[i]||PSSD_ITEMS[i])}</td><td class="n">${inp('watt',i,1)}</td><td class="n">${inp('jam',i,1)}</td>
      ${K?`<td class="n">${inp('qK',i)}</td>`:''}${E?`<td class="n">${inp('qE',i)}</td>`:''}${u==='UP3'?td((+s.qK[i]||0)+(+s.qE[i]||0)):''}
      ${K?td(kw(i,s.qK),3):''}${E?td(kw(i,s.qE),3):''}${u==='UP3'?td(kw(i,s.qK)+kw(i,s.qE),3):''}</tr>`; });
  const tk = pssdKwh(d,'KOTA'), te = pssdKwh(d,'ENARO');
  h += `<tr class="t"><td class="fz"></td><td>TOTAL PSSD</td><td></td><td></td>${K?'<td></td>':''}${E?'<td></td>':''}${u==='UP3'?'<td></td>':''}${K?td(tk,3):''}${E?td(te,3):''}${u==='UP3'?td(tk+te,3):''}</tr>`;
  const note = d.pssdCopy ? `<div class="note">Isian PSSD ${BULAN[curM()]} disalin dari ${d.pssdCopy==='kosong'?'template kosong':'periode '+d.pssdCopy} (jam nyala disesuaikan jumlah hari). Perbarui jumlah aset dari Bidang Jaringan dan jumlah meter dari DIL bila berubah.</div>` : '';
  return note + card(`Pemakaian Sendiri Sistem Distribusi · ${BULAN[curM()]} ${curY()}`, h+'</tbody></table></div>', 'Isi langsung di tabel; tersimpan otomatis. Jam nyala lampu = hari × 12, peralatan lain = hari × 24.');
}

/* ---- NERACA ENERGI ---- */
function vNeraca(){
  const u = curU(), y = curY(), sel = curM(), Y = yearCalc(y,u), U = ulps(u);
  const nerVal = (name,i) => { const d = DB.data[per(y,i)]; return d ? sum(MESIN.filter(m=>U.includes(m.ulp)&&m.ner===name).map(m=>d.prod?.[m.id])) : null; };
  const cells = f => Y.map((c,i)=>td(c?f(c,i):null, 0, i===sel?'sel':'')).join('');
  const cellsP = f => Y.map((c,i)=>`<td class="n ${i===sel?'sel':''}">${c?pct(f(c,i),2):''}</td>`).join('');
  const R = (no,l,f,cls='',isP=false,unit='kWh') => `<tr class="${cls}"><td class="fz c">${no}</td><td>${l}</td><td class="c">${isP?'%':unit}</td>${isP?cellsP(f):cells(f)}</tr>`;
  const bbm = U.flatMap(k=>NER[k].BBM), bbnm = U.flatMap(k=>NER[k].BBNM);
  let n = 0;
  let h = `<div class="tw"><table class="x"><thead><tr><th class="fz">NO</th><th>URAIAN</th><th>SATUAN</th>${BULAN.map((b,i)=>`<th class="${i===sel?'sel':''}">${b}</th>`).join('')}</th></tr></thead><tbody>
   <tr class="s"><td class="fz"></td><td class="c">1</td><td class="c">3</td>${BULAN.map((_,i)=>`<td class="c">${i+4}</td>`).join('')}</tr>`;
  h += R('1','PRODUKSI SENDIRI (1.1+1.2)',c=>c.bruto,'h');
  h += R('','1.1 BAHAN BAKAR MINYAK',c=>c.pltd+c.beli);
  bbm.forEach(x=>{ n++; h += R('',`&nbsp;&nbsp;&nbsp;1.1.1.${n} ${x}`,(c,i)=>nerVal(x,i)); });
  h += R('','1.2 BAHAN BAKAR NON MINYAK',c=>c.plts);
  bbnm.forEach((x,k)=>h += R('',`&nbsp;&nbsp;&nbsp;1.2.1.${k+1} ${x}`,(c,i)=>nerVal(x,i)));
  h += R('2','PEMAKAIAN SENDIRI SENTRAL',c=>c.psKit,'h') + R('','2.1 PS SENTRAL PEMBANGKIT',c=>c.ps) + R('','2.2 PS TRAFO PEMBANGKIT',c=>c.st);
  h += R('3','PRODUKSI SENDIRI NETTO (1.- 2.)',c=>c.netto,'h');
  h += R('4','DITERIMA (4.1+4.2)',()=>0,'h') + R('','4.2 TERIMA DI JARINGAN DISTRIBUSI',()=>0);
  h += R('5','DIKIRIM DARI DISTRIBUSI KE UNIT LAIN (5.1+5.2+5.3)',()=>0,'h') + R('','5.1 UNIT PLN LAIN',()=>0);
  h += R('6','KWH SIAP SALUR DISTRIBUSI (3.+ 4.)',c=>c.siap,'t');
  h += R('7','PEMAKAIAN SENDIRI SISTEM DISTRIBUSI (PSSD)',c=>c.pssd,'h');
  h += R('8','KWH JUAL DENGAN EMIN (TUL III-09) (8.1+8.2+8.3)',c=>c.jual,'h') + R('','8.1 KWH JUAL TT',c=>c.jualTT) + R('','8.2 KWH JUAL TM',c=>c.jualTM) + R('','8.3 KWH JUAL TR',c=>c.jualTR)
     + R('','8.4 KWH JUAL LPB PRABAYAR',c=>c.lpb) + R('','8.5 KWH REKENING (TUL III-307) PASCA',c=>c.pasca) + R('','8.6 KWH TAGIHAN SUSULAN (P2TL)',c=>c.p2tl);
  h += R('9','KWH JUAL E-MIN',c=>c.emin,'h') + R('','9.1 KWH E-MIN TT',c=>c.eminTT) + R('','9.2 KWH E-MIN TM',c=>c.eminTM) + R('','9.3 KWH E-MIN TR',c=>c.eminTR);
  h += `<tr class="h"><td class="fz c">10</td><td colspan="${2+12}">SUSUT DISTRIBUSI DENGAN E-MIN</td></tr>`;
  h += R('','10.1 KWH SUSUT BULANAN (6-5-7-8)',c=>c.susE) + R('','10.2 % SUSUT BULANAN (10.1 / 6 . 100)',c=>c.siap?c.susE/c.siap*100:null,'',true)
     + R('','10.3 KWH SUSUT KUMULATIF',c=>c.kumE) + R('','10.4 % SUSUT KUMULATIF',c=>c.kumEp,'',true);
  h += `<tr class="h"><td class="fz c">11</td><td colspan="${2+12}">SUSUT DISTRIBUSI TANPA E-MIN</td></tr>`;
  h += R('','11.1 KWH SUSUT BULANAN (6-5-7-(8-9))',c=>c.U) + R('','11.2 % SUSUT BULANAN (11.1 / 6 . 100)',c=>c.V,'t',true)
     + R('','11.3 KWH SUSUT KUMULATIF',c=>c.kumU) + R('','11.4 % SUSUT KUMULATIF',c=>c.W,'t',true) + R('','1% SUSUT',c=>c.siap/100);
  h += R('','TARGET SUSUT DISTRIBUSI TANPA E-MIN KUMULATIF',c=>c.AA,'',true) + R('','REALISASI SUSUT DISTRIBUSI TANPA E-MIN KUMULATIF',c=>c.W,'',true)
     + R('','PENCAPAIAN SUSUT DISTRIBUSI TANPA E-MIN KUMULATIF',c=>c.AB!=null?c.AB*100:null,'h',true);
  return card(`FORM NERACA ENERGI (kWh) SESUAI KEPDIR NO 217-1.K/DIR/2005 · ${UNIT[u]} · ${y}`, h+'</tbody></table></div>', 'Semua baris dihitung otomatis dari data upload. Kolom bulan terpilih diberi warna.');
}

/* ---- 12 RB ---- */
function vRB(){
  const u = curU(), y = curY(), sel = curM(), Y = yearCalc(y,u);
  const cols = [['pltd',2],['_',2],['_',2],['_',2],['beli',2],['plts',2],['bruto',2],['psKit',2],['netto',2],['_',2],['_',2],['siap',2],['pssd',2],['emin',2],['jual',2],['R',2],['p2tl',2],['T',2],['U',2],['V',2],['W',2],['X',2],['Y',2],['Z',2]];   // seragam 2 angka di belakang koma
  let h = `<div class="tw"><table class="x"><thead>
  <tr><th class="fz" rowspan="2">BULAN</th><th rowspan="2">JUMLAH<br>HARI</th><th colspan="6">KWH PRODUKSI</th><th>KWH</th><th>KWH</th><th>KWH</th><th>KWH</th><th>KWH</th><th>KWH</th><th>KWH</th><th rowspan="2">KWH<br>E-MIN</th><th>KWH JUAL</th><th>KWH JUAL</th><th rowspan="2">KWH<br>P2TL</th><th>KWH JUAL</th><th colspan="3">SUSUT JARINGAN</th><th colspan="3">SUSUT JARINGAN TANPA P2TL</th><th colspan="2">KPI</th></tr>
  <tr><th>PLTD SENDIRI</th><th>MESIN SEWA</th><th>PLTA</th><th>PLTU</th><th>BELI</th><th>PLTS</th><th>PRODUKSI BRUTO</th><th>PS SENTRAL / KIT</th><th>PRODUKSI NETTO</th><th>PS GI</th><th>SUSUT TRANSMISI</th><th>SIAP SALUR DISTRIBUSI</th><th>PS SIS. DISTRIBUSI</th><th>dengan EMIN</th><th>tanpa EMIN</th><th>tanpa P2TL</th><th>KWH</th><th>REAL (%)</th><th>KOM (%)</th><th>KWH</th><th>REAL (%)</th><th>KOM (%)</th><th>TARGET (%)</th><th>PENCAPAIAN (%)</th></tr></thead><tbody>
  <tr class="s"><td class="fz c">1</td><td class="c">2</td>${['3','4','5','6','7','8','9=3+..+8','10','11=9-10','12','13','14=11-12-13','15','16','17','18=17-16','19','20=18-19','21=11-12-15-18','22=21/11','23','24=11-12-15-20','25=24/11','26','27','28'].map(x=>`<td class="c">${x}</td>`).join('')}</tr>`;
  Y.forEach((c,i)=>{
    h += `<tr class="${i===sel?'sel':''}"><td class="fz">${BULAN[i]}</td><td class="c">${daysIn(per(y,i))}</td>`;
    h += c ? cols.map(([k,d])=>k==='_'?'<td></td>':td(c[k],d)).join('') : '<td></td>'.repeat(24);
    const t = DB.target?.[y]?.[u]?.[i];
    h += `<td class="n"><input class="w" data-target="${i}" value="${t==null||t===''?'':fmt(t,2)}" placeholder="–"></td><td class="n">${c&&c.AB!=null?fmt(c.AB*100,2)+' %':''}</td></tr>`;
  });
  const S_ = k => sum(Y.map(c=>c?.[k]));
  const N = S_('siap');
  h += `<tr class="t"><td class="fz">JUMLAH</td><td></td>${cols.map(([k,d])=>k==='_'?'<td></td>':['V','W'].includes(k)?td(N?S_('U')/N*100:null,2):['Y','Z'].includes(k)?td(N?S_('X')/N*100:null,2):td(S_(k),d)).join('')}<td></td><td></td></tr>`;
  return card(`12 RB · ${UNIT[u]} · ${y}`, h+'</tbody></table></div>', 'Kolom TARGET dapat diisi langsung. PENCAPAIAN = (2 − KOM ÷ TARGET) × 100 %, sesuai rumus sheet 12RB. Semua angka ditampilkan 2 angka di belakang koma.');
}

/* ---- E-MIN & P2TL ---- */
function vEmin(){
  const u = curU(), y = curY(), sel = curM(), U = ulps(u);
  const v = (i,k) => { const d = DB.data[per(y,i)]; return d ? sum(U.map(x=>d.emin?.[x]?.[k])) : null; };
  const pv = (i,k) => { const d = DB.data[per(y,i)]; if(!d) return null; const a = U.map(x=>d.p2tl?.[x]?.[k]); return a.some(z=>z==null) ? null : sum(a); };
  const R = (l,s,f,cls='',dd=0) => { const vals = BULAN.map((_,i)=>f(i)); return `<tr class="${cls}"><td class="fz">${l}</td><td class="c">${s}</td>${td(sum(vals),dd)}${vals.map((x,i)=>td(x,dd,i===sel?'sel':'')).join('')}</tr>`; };
  let h = `<div class="tw"><table class="x"><thead><tr><th class="fz">URAIAN</th><th>SATUAN</th><th>TOTAL</th>${monthHead(sel)}</tr></thead><tbody>
    <tr class="h"><td class="fz" colspan="15">KWH E-MIN · ${UNIT[u]}</td></tr>`;
  h += R('TT','KWH',i=>v(i,'tt')) + R('TM','KWH',i=>v(i,'tm')) + R('TR','KWH',i=>v(i,'tr')) + R('TOTAL','KWH',i=>{const a=v(i,'tt'),b=v(i,'tm'),c=v(i,'tr');return a==null?null:a+b+c;},'t');
  h += `<tr class="h"><td class="fz" colspan="15">P2TL (TAGIHAN SUSULAN) · ${UNIT[u]}</td></tr>`;
  h += R('KWH P2TL','KWH',i=>pv(i,'kwh')) + R('RUPIAH P2TL','RP',i=>pv(i,'rp')) + R('JUMLAH KASUS','PLG',i=>pv(i,'n'));
  return card(`E-Min & P2TL · ${y}`, h+'</tbody></table></div>', 'E-Min = kWh E-min − kWh riil (TM = I.3 + P.2, TR = sisanya). Rupiah & jumlah kasus P2TL terisi untuk bulan yang file P2TL-nya diupload.');
}

/* ---- EVALUASI (narasi otomatis bulan ini vs bulan lalu) ---- */
const prevP = p => { const y = +p.slice(0,4), m = +p.slice(5,7)-1; return m ? per(y,m-1) : per(y-1,11); };
const Bln = i => BULAN[i][0] + BULAN[i].slice(1).toLowerCase();
const Unit = u => ({UP3:'UP3 Nabire', KOTA:'ULP Nabire Kota', ENARO:'ULP Enarotali'})[u];
const dlt = (a,b) => ({d:b-a, p: a ? (b-a)/Math.abs(a)*100 : null});
const ab = (v,d=0) => fmt(Math.abs(v),d);
const arah = (d, up='kenaikan', down='penurunan') => d>=0 ? up : down;
const eminPlg = (p,u) => { const d = DB.data[p]; const a = ulps(u).map(k=>d?.emin?.[k]?.plg); return a.some(x=>x==null) ? null : sum(a); };
function evalData(p,u){ const c = calc(p,u), q = prevP(p), b = calc(q,u); return {c, b, q}; }
function evalText(p,u){
  const {c,b,q} = evalData(p,u), m = +p.slice(5,7)-1, mq = +q.slice(5,7)-1;
  const units = u==='UP3' ? ['UP3','KOTA','ENARO'] : [u];
  // ---- A. Ringkasan (format contoh pertama) ----
  const pr = dlt(b.bruto,c.bruto), jl = dlt(b.R,c.R), sv = c.V-b.V;
  const unitLine = k => { const x = calc(p,k), y = calc(prevP(p),k), dU = x.U-y.U;
    return `Susut ${Unit(k)} mengalami ${arah(x.V-y.V)} dengan realisasi bulanan dari ${fmt(y.V,2)} % menjadi ${fmt(x.V,2)} % dengan kumulatif dari ${fmt(y.W,2)} % menjadi ${fmt(x.W,2)} % dengan ${arah(dU,'penambahan','pengurangan')} susut sebesar ${ab(dU)} kWh (Pencapaian KPI ${x.AB!=null?fmt(x.AB*100,2)+' %':'– target belum diisi'})`; };
  const faktor = [];
  const hd = daysIn(p)-daysIn(q);
  if(hd) faktor.push(`Jumlah hari selisih ${Math.abs(hd)} hari kalender (${Bln(mq)} ${daysIn(q)} hari, ${Bln(m)} ${daysIn(p)} hari)`);
  const em = dlt(b.emin,c.emin);
  if(em.d){ const pa = eminPlg(q,u), pb = eminPlg(p,u);
    faktor.push(`${arah(em.d,'Bertambahnya','Berkurangnya')} kWh E-min sebesar ${ab(em.d)} kWh (dari ${fmt(b.emin)} kWh menjadi ${fmt(c.emin)} kWh)` +
      (pa!=null && pb!=null && pa!==pb ? `, pelanggan E-min ${arah(pb-pa,'bertambah','berkurang')} ${ab(pb-pa)} pelanggan (dari ${fmt(pa)} menjadi ${fmt(pb)} pelanggan)` : '')); }
  const cat = (DB.data[p]?.catatan?.[u] || '').split('\n').map(s=>s.replace(/^\s*[-•*\d.)]+\s*/,'').trim()).filter(Boolean);
  faktor.push(...cat);
  const A = [
    `Produksi kWh mengalami ${arah(pr.d)} ${fmt(Math.abs(pr.p),2)} % atau ${ab(pr.d)} kWh dengan perolehan ${fmt(c.bruto)} kWh terhadap bulan lalu`,
    `Penjualan kWh tanpa E-min mengalami ${arah(jl.d)} ${fmt(Math.abs(jl.p),2)} % atau ${ab(jl.d)} kWh dengan perolehan ${fmt(c.R)} kWh terhadap bulan lalu`,
    `Susut distribusi tanpa E-min mengalami ${arah(sv)} dengan data sebagai berikut:` + `<ul>${units.map(k=>`<li>${unitLine(k)}</li>`).join('')}</ul>`,
    `Faktor yang mempengaruhi ${arah(sv)} susut:` + `<ul>${faktor.map(f=>`<li>${esc(f)}</li>`).join('') || '<li><i>isi faktor lain pada kolom Catatan di bawah</i></li>'}</ul>`,
  ];
  // ---- B. Penyebab (format contoh kedua) ----
  const su = dlt(b.U,c.U), j2 = dlt(b.jual,c.jual), nt = dlt(b.netto,c.netto), gap = nt.d - j2.d,
        p2 = dlt(b.p2tl,c.p2tl), ps = dlt(b.pssd,c.pssd), kit = dlt(b.psKit,c.psKit), sw = c.W-b.W;
  const B = [
    `${arah(su.d,'Peningkatan','Penurunan')} susut energi sebesar ${ab(su.d,2)} kWh (${fmt(Math.abs(su.p),2)} %), dari ${fmt(b.U,2)} kWh menjadi ${fmt(c.U,2)} kWh.`,
    `Energi jual ${arah(j2.d,'meningkat','menurun')} dari ${fmt(b.jual,2)} kWh pada ${Bln(mq)} menjadi ${fmt(c.jual,2)} kWh pada ${Bln(m)} (${arah(j2.d,'naik','turun')} ${ab(j2.d,2)} kWh), sedangkan energi produksi netto ${arah(nt.d,'meningkat','menurun')} dari ${fmt(b.netto,2)} kWh menjadi ${fmt(c.netto,2)} kWh (${arah(nt.d,'naik','turun')} ${ab(nt.d,2)} kWh). Terdapat selisih pertumbuhan sebesar ${ab(gap,2)} kWh, yang berpotensi ${arah(gap,'meningkatkan','menurunkan')} susut jaringan.`,
    `${arah(p2.d,'Peningkatan','Penurunan')} realisasi energi P2TL sebesar ${ab(p2.d)} kWh (${p2.p!=null?fmt(Math.abs(p2.p),2):'–'} %)` + (p2.d<0 ? ', yang perlu menjadi perhatian dalam pengamanan pendapatan dan pencapaian KPI.' : ', yang mendukung pengamanan pendapatan dan pencapaian KPI.'),
    `PSSD mengalami ${arah(ps.d)} sebesar ${ab(ps.d,2)} kWh (${ps.p!=null?fmt(Math.abs(ps.p),2):'–'} %), dari ${fmt(b.pssd,2)} kWh menjadi ${fmt(c.pssd,2)} kWh.`,
  ];
  let after = `<p>Sumbangsih ${arah(kit.d,'penurunan','kenaikan')} susut sebesar ${ab(kit.d,2)} kWh (${kit.p!=null?fmt(Math.abs(kit.p),2):'–'} %) dari ${arah(kit.d,'peningkatan','penurunan')} PS Sentral Kit.</p>`;
  if(u==='UP3') after += '<p>Per ULP:</p><ul>' + ['KOTA','ENARO'].map(k=>{ const x = calc(p,k), y = calc(q,k), a1 = x.netto-y.netto, a2 = x.R-y.R, a3 = x.p2tl-y.p2tl;
    return `<li>${Unit(k)} mengalami ${arah(a1)} produksi sebesar ${ab(a1,2)} kWh dan ${arah(a2)} penjualan (tanpa E-min) sebesar ${ab(a2,2)} kWh serta ${arah(a3)} perolehan kWh P2TL sebesar ${ab(a3)} kWh</li>`; }).join('') + '</ul>';
  return `<h3>ANALISA DAN EVALUASI SUSUT ${UNIT[u]}<br><small>${BULAN[m]} ${p.slice(0,4)} terhadap ${BULAN[mq]} ${q.slice(0,4)}</small></h3>
    <h4>A. Ringkasan Kinerja</h4><ol>${A.map(x=>`<li>${x}</li>`).join('')}</ol>
    <h4>B. Penyebab yang perlu menjadi perhatian dalam ${arah(sw)} susut kumulatif ${Unit(u)} pada ${Bln(m)}</h4><ol>${B.map(x=>`<li>${x}</li>`).join('')}</ol>${after}
    <p class="src">Sumber: Dashboard Susut UP3 Nabire (Laporan Nusa Daya, TUL 309, EMIN, P2TL, PSSD), diolah Bidang Transaksi Energi Listrik.</p>`;
}
function vEval(){
  const p = curP(), u = curU(), {c,b,q} = evalData(p,u);
  if(!c) return noData();
  if(!b) return `<div class="note">Evaluasi membandingkan ${BULAN[curM()]} dengan bulan sebelumnya. Data ${BULAN[+q.slice(5,7)-1]} ${q.slice(0,4)} belum diimport — import file bulan tersebut (atau file SUSUT UP3 NABIRE) di menu <b>Upload Data</b>.</div>`;
  const miss = [...new Set([...missing(p),...missing(q).map(x=>x+' ('+BLN[+q.slice(5,7)-1]+')')])];
  const row = (l,k,d=0,isP=false) => { const x = c[k], y = b[k], dd = x-y, pp = !isP && y ? dd/Math.abs(y)*100 : null;
    return `<tr><td class="fz">${l} <small style="color:var(--ink2)">(${isP?'%':'kWh'})</small></td>${td(y,d)}${td(x,d)}${td(dd,d)}<td class="n">${pp!=null?fmt(pp,2)+' %':''}</td></tr>`; };
  const t = `<div class="tw"><table class="x"><thead><tr><th class="fz">URAIAN</th><th>${BULAN[+q.slice(5,7)-1]}</th><th>${BULAN[curM()]}</th><th>SELISIH</th><th>PERUBAHAN</th></tr></thead><tbody>
    ${row('Produksi bruto','bruto',2)}${row('PS sentral kit (PS + ST)','psKit',2)}${row('Produksi netto / siap salur','netto',2)}${row('PSSD','pssd',2)}
    ${row('kWh jual dengan E-min','jual',2)}${row('kWh E-min','emin',2)}${row('kWh jual tanpa E-min','R',2)}${row('kWh P2TL','p2tl',2)}
    ${row('Susut distribusi tanpa E-min','U',2)}${row('Susut bulanan','V',2,true)}${row('Susut kumulatif','W',2,true)}${row('Target susut','AA',2,true)}
    <tr><td class="fz">Pencapaian KPI <small style="color:var(--ink2)">(%)</small></td>${td(b.AB!=null?b.AB*100:null,2)}${td(c.AB!=null?c.AB*100:null,2)}${td(c.AB!=null&&b.AB!=null?(c.AB-b.AB)*100:null,2)}<td></td></tr>
    </tbody></table></div>`;
  const cat = DB.data[p]?.catatan?.[u] || '';
  return (miss.length ? `<div class="note">Data belum lengkap: ${miss.join(', ')}. Narasi dihitung dari data yang sudah diimport.</div>` : '') +
    `<div class="grid2 ev">` +
    card('Laporan Analisa &amp; Evaluasi', `<div class="rep" id="rep">${evalText(p,u)}</div>
      <div class="acts"><button id="cp">Salin teks</button> <button id="doc">Unduh Word (.doc)</button></div>`, 'Disusun otomatis dari data yang diimport; faktor non-data ditambahkan lewat kolom Catatan.') +
    `<div>` + card(`Perbandingan ${Unit(u)}`, t) +
    card('Catatan Faktor Lain', `<textarea id="cat" data-catatan="1" rows="7" placeholder="Satu faktor per baris, contoh:&#10;Defisit daya, kemungkinan dilakukan pemadaman pada penyulang dengan susut besar&#10;Jam opname kWh masih pukul 00.00 WIT sesuai arahan Bidang EPM UIW PPB">${esc(cat)}</textarea>`,
      'Faktor yang tidak ada di file (kondisi lapangan, kebijakan, dll.). Tersimpan per bulan dan unit, otomatis masuk ke poin 4 laporan.') + `</div></div>`;
}
function afterEval(){
  const r = $('#rep'); if(!r) return;
  $('#cp').onclick = async () => { const s = r.innerText;
    try{ await navigator.clipboard.writeText(s); }catch(e){ const a = document.createElement('textarea'); a.value = s; document.body.append(a); a.select(); document.execCommand('copy'); a.remove(); }
    $('#cp').textContent = 'Tersalin ✔'; setTimeout(()=>{ const b = $('#cp'); if(b) b.textContent = 'Salin teks'; },1500); };
  $('#doc').onclick = () => { const html = `<html><head><meta charset="utf-8"><style>body{font-family:Arial;font-size:11pt}h3{font-size:13pt}h4{font-size:11pt}li{margin-bottom:4pt}</style></head><body>${r.innerHTML}</body></html>`;
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿'+html],{type:'application/msword'})); a.download = `Evaluasi Susut ${UNIT[curU()]} ${BULAN[curM()]} ${curY()}.doc`; a.click(); };
}

/* ---- UPLOAD ---- */
function missing(p){
  const d = DB.data[p]; if(!d) return ['semua data'];
  const m = [];
  if(!Object.keys(d.prod||{}).length) m.push('Laporan Nusa Daya');
  ['KOTA','ENARO'].forEach(k=>['LPB','NORMAL','TOTAL'].forEach(j=>{ if(!d.tul?.[k]?.[j]) m.push(`TUL ${k==='KOTA'?'Kota':'Enaro'} ${j}`); }));
  ['KOTA','ENARO'].forEach(k=>{ if(!d.emin?.[k]) m.push(`EMIN ${k==='KOTA'?'Kota':'Enaro'}`); if(!d.p2tl?.[k]) m.push(`P2TL ${k==='KOTA'?'Kota':'Enaro'}`); });
  if(!d.pssd || d.pssdCopy) m.push('PSSD');
  return m;
}
function vUp(){
  const y = curY() || String(new Date().getFullYear());
  const ok = b => b ? '<td class="c ok">✔</td>' : '<td class="c err">–</td>';
  let st = `<div class="tw"><table class="x"><thead><tr><th class="fz">BULAN</th><th>Nusa Daya</th><th>TUL Kota<br>LPB</th><th>TUL Kota<br>NORMAL</th><th>TUL Kota<br>TOTAL</th><th>TUL Enaro<br>LPB</th><th>TUL Enaro<br>NORMAL</th><th>TUL Enaro<br>TOTAL</th><th>EMIN<br>Kota</th><th>EMIN<br>Enaro</th><th>P2TL<br>Kota</th><th>P2TL<br>Enaro</th><th>PSSD</th></tr></thead><tbody>`;
  BULAN.forEach((b,i)=>{ const d = DB.data[per(y,i)];
    st += `<tr><td class="fz">${b}</td>` + (d ? ok(Object.keys(d.prod||{}).length) + ['KOTA','ENARO'].flatMap(k=>['LPB','NORMAL','TOTAL'].map(j=>ok(d.tul?.[k]?.[j]))).join('')
      + ok(d.emin?.KOTA)+ok(d.emin?.ENARO)+ok(d.p2tl?.KOTA)+ok(d.p2tl?.ENARO)+ok(d.pssd) : '<td colspan="12" class="c" style="color:#9aa3b2">belum ada data</td>') + '</tr>'; });
  st += '</tbody></table></div>';
  return card('Upload File Bulanan', `
    <p class="sub" style="margin:0 0 10px">Pilih atau seret beberapa file sekaligus. Jenis file, ULP, dan bulan dikenali otomatis dari nama dan isi file.</p>
    <ul class="sub" style="margin:0 0 12px">
      <li><b>Laporan Bulanan Nusa Daya</b> (.xlsx) → Produksi per mesin, PS, ST</li>
      <li><b>TUL 309</b> Kota/Enaro × LPB/NORMAL/TOTAL (.xls AP2T) → TUL 309, kWh jual, TR/TM</li>
      <li><b>EMIN</b> Kota/Enaro (.xls) → E-Min TM/TR</li>
      <li><b>P2TL</b> Kota/Enaro (.xls) → kWh &amp; Rp P2TL</li>
      <li><b>PSSD</b> (.xlsx, mis. "PSSD NOVEMBER 2026": kolom NO, PERALATAN, judul bulan, WATT, JAM NYALA, jumlah Nabire Kota &amp; Enarotali; nama sheet bebas) → PSSD per bulan</li>
      <li><b>SUSUT UP3 NABIRE</b> (.xlsx) → impor data bulan-bulan sebelumnya beserta PSSD &amp; target (untuk tren &amp; kumulatif)</li>
    </ul>
    <div class="drop" id="drop"><input type="file" id="files" multiple accept=".xls,.xlsx"><div class="sub" style="margin-top:6px">atau seret file ke sini</div></div>
    <ul class="log" id="log"></ul>`) +
    card(`Status Kelengkapan Data ${y}`, st) +
    card('Cadangan Data', `<p class="sub" style="margin:0 0 10px">Data tersimpan di browser ini. Unduh cadangan secara berkala atau untuk dipindahkan ke komputer lain.</p>
      <button id="bk">Unduh cadangan (.json)</button> <label class="sub" style="display:inline"><input type="file" id="rs" accept=".json"> Pulihkan dari cadangan</label>
      <button id="clr" style="float:right">Hapus semua data</button>`);
}

/* ---- GRAFIK ---- */
const tip = $('#tip');
function hover(el,html){ el.addEventListener('mousemove',e=>{ tip.innerHTML=html; tip.style.display='block'; tip.style.left=e.clientX+12+'px'; tip.style.top=e.clientY+12+'px'; }); el.addEventListener('mouseleave',()=>tip.style.display='none'); }
function lineChart(host, vals, ref, unit){
  if(!host) return;
  const W = host.clientWidth||560, H = 230, P = {l:44,r:12,t:12,b:24};
  const all = [...vals,...ref].filter(v=>v!=null); if(!all.length){ host.innerHTML='<p class="sub">Belum ada data.</p>'; return; }
  const mx = Math.max(...all)*1.15, x = i => P.l + i*(W-P.l-P.r)/11, y = v => H-P.b - v/mx*(H-P.t-P.b);
  let s = `<svg width="100%" viewBox="0 0 ${W} ${H}" style="font-size:10px">`;
  for(let k=0;k<=4;k++){ const v = mx*k/4; s += `<line x1="${P.l}" x2="${W-P.r}" y1="${y(v)}" y2="${y(v)}" stroke="#edf0f4"/><text x="${P.l-6}" y="${y(v)+3}" text-anchor="end" fill="#5b6475">${fmt(v,1)}</text>`; }
  BLN.forEach((b,i)=>s += `<text x="${x(i)}" y="${H-7}" text-anchor="middle" fill="#5b6475">${b}</text>`);
  const path = (arr,attr) => { const pts = arr.map((v,i)=>v==null?null:`${x(i)},${y(v)}`).filter(Boolean); return pts.length>1 ? `<polyline fill="none" ${attr} points="${pts.join(' ')}"/>` : ''; };
  // area lembut di bawah garis realisasi
  const seg = vals.map((v,i)=>v==null?null:[x(i),y(v)]).filter(Boolean);
  if(seg.length>1) s += `<defs><linearGradient id="ga" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#00a2e9" stop-opacity=".28"/><stop offset="1" stop-color="#00a2e9" stop-opacity="0"/></linearGradient></defs>
    <polygon fill="url(#ga)" points="${seg[0][0]},${H-P.b} ${seg.map(p=>p.join(',')).join(' ')} ${seg[seg.length-1][0]},${H-P.b}"/>`;
  s += path(ref,'stroke="#e4262a" stroke-width="1.6" stroke-dasharray="5 4"') + path(vals,'stroke="#0a85c7" stroke-width="2.2"');
  vals.forEach((v,i)=>{ if(v!=null) s += `<circle cx="${x(i)}" cy="${y(v)}" r="4.5" fill="#0a85c7" stroke="#fff" stroke-width="2"/>`; });
  vals.forEach((v,i)=>s += `<rect data-i="${i}" x="${x(i)-16}" y="${P.t}" width="32" height="${H-P.t-P.b}" fill="transparent"/>`);
  host.innerHTML = s+'</svg>';
  host.querySelectorAll('rect').forEach(r=>{ const i=+r.dataset.i; hover(r,`<b>${BULAN[i]}</b><br>Realisasi: ${vals[i]!=null?fmt(vals[i],2)+' '+unit:'–'}<br>Target: ${ref[i]!=null?fmt(ref[i],2)+' '+unit:'–'}`); });
}
function hbars(host, items){
  if(!host) return;
  const W = host.clientWidth||420, rh = 24, L = 150, R = 92, H = items.length*rh+6, mx = Math.max(...items.map(i=>i[1]),1);
  let s = `<svg width="100%" viewBox="0 0 ${W} ${H}" style="font-size:11px">`;
  items.forEach(([l,v],i)=>{ const yy = i*rh+3, w = Math.max(v/mx*(W-L-R), v>0?2:0);
    s += `<text x="${L-8}" y="${yy+14}" text-anchor="end" fill="#5b6475">${l}</text><rect data-i="${i}" x="${L}" y="${yy+4}" width="${w}" height="14" rx="4" fill="${/^Enaro/.test(l)?'#0f9d8a':'#0a85c7'}"/><text x="${L+w+6}" y="${yy+15}" fill="#1d2433">${fmt(v)}</text>`; });
  host.innerHTML = s+'</svg>';
  host.querySelectorAll('rect').forEach(r=>{ const it = items[r.dataset.i]; hover(r,`<b>${it[0]}</b><br>${fmt(it[1],2)} kWh`); });
}

/* ---- ROUTER ---- */
const VIEWS = {dash:['Dashboard',vDash,afterDash], prod:['Produksi · PS · ST',vProd], tul:['TUL 309',vTul], pssd:['PSSD',vPssd],
               neraca:['Neraca Energi',vNeraca], rb:['12 RB',vRB], emin:['E-Min & P2TL',vEmin], eval:['Analisa & Evaluasi',vEval,afterEval], up:['Upload Data',vUp,afterUp]};
function fillPeriods(sel){
  const ps = periods(), now = new Date(), def = per(now.getFullYear(), now.getMonth());
  const list = ps.length ? ps : [def];
  $('#period').innerHTML = list.slice().reverse().map(p=>`<option value="${p}">${BULAN[+p.slice(5,7)-1]} ${p.slice(0,4)}</option>`).join('');
  $('#period').value = sel && list.includes(sel) ? sel : list[list.length-1];
}
function render(){
  const [t,fn,after] = VIEWS[S.v];
  $('#title').textContent = t;
  $('#crumb').textContent = periods().length ? `${Unit(curU())} · ${Bln(curM())} ${curY()}` : 'Belum ada data diimport';
  if(S.v!=='up' && !periods().length){        // belum ada file yang diimport
    $('#view').innerHTML = `<div class="card empty"><div class="big">${svgI('up')}</div><h2 style="justify-content:center">Belum ada data</h2>
      <p style="margin:0 auto 16px;max-width:560px;color:var(--ink2)">Semua angka di dashboard ini dihitung dari file Excel yang diimport. Import file bulanan terlebih dahulu:
      Laporan Bulanan Nusa Daya, TUL 309 (Kota/Enaro × LPB/NORMAL/TOTAL), EMIN, P2TL, dan PSSD.</p><a class="btn" href="#up">Buka menu Upload Data</a></div>`;
    return;
  }
  $('#view').innerHTML = fn();
  if(after) after();
}
function afterUp(){
  const log = m => $('#log').insertAdjacentHTML('beforeend',`<li>${m}</li>`);
  const go = async files => { const p = await handleFiles(files, log); fillPeriods(p||curP()); const keep = $('#log').innerHTML; render(); $('#log').innerHTML = keep; };
  $('#files').onchange = e => go([...e.target.files]);
  const dz = $('#drop'); dz.ondragover = e=>{e.preventDefault(); dz.classList.add('over');}; dz.ondragleave = ()=>dz.classList.remove('over');
  dz.ondrop = e=>{ e.preventDefault(); dz.classList.remove('over'); go([...e.dataTransfer.files]); };
  $('#bk').onclick = () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(DB)],{type:'application/json'})); a.download = `cadangan-susut-up3-nabire-${new Date().toISOString().slice(0,10)}.json`; a.click(); };
  $('#rs').onchange = async e => { try{ DB = JSON.parse(await e.target.files[0].text()); save(); fillPeriods(); render(); }catch(err){ alert('File cadangan tidak valid'); } };
  $('#clr').onclick = () => { if(confirm('Hapus semua data dashboard di browser ini?')){ DB = blank(); save(); fillPeriods(); render(); } };
}
function go(v){ if(!VIEWS[v]) v = 'dash'; S.v = v; document.querySelectorAll('#nav a').forEach(x=>x.classList.toggle('on', x.dataset.v===v)); render(); }
document.querySelectorAll('#nav a').forEach(a=>a.onclick=()=>{ history.replaceState(null,'','#'+a.dataset.v); go(a.dataset.v); });
addEventListener('hashchange', ()=>go(location.hash.slice(1)));
$('#period').onchange = render; $('#unit').onchange = render;
$('#view').addEventListener('click', e=>{ const b = e.target.closest('button[data-tab]'); if(b){ S.tab[b.dataset.tab] = b.dataset.k; render(); } });
$('#view').addEventListener('change', e=>{
  const t = e.target;
  if(t.dataset.catatan){ const d = ensure(curP()); d.catatan = d.catatan || {}; d.catatan[curU()] = t.value; save(); $('#rep').innerHTML = evalText(curP(), curU()); }
  if(t.dataset.pssd){ const d = DB.data[curP()]; d.pssd[t.dataset.pssd][+t.dataset.i] = num(t.value); delete d.pssdCopy; save(); render(); }
  if(t.dataset.target!=null){ const y = curY(), u = curU(); DB.target[y] = DB.target[y]||{}; DB.target[y][u] = DB.target[y][u] || Array(12).fill(null);
    DB.target[y][u][+t.dataset.target] = t.value==='' ? null : num(t.value); save(); render(); }
});
$('#xls').onclick = () => {
  const wb = XLSX.utils.book_new();
  document.querySelectorAll('#view table.x').forEach((t,i)=>{
    const c = t.cloneNode(true); c.querySelectorAll('input').forEach(inp=>inp.replaceWith(document.createTextNode(inp.value)));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.table_to_sheet(c,{raw:false}), `${VIEWS[S.v][0].replace(/[^\w ]/g,'').slice(0,24)} ${i+1}`);
  });
  XLSX.writeFile(wb, `${VIEWS[S.v][0]} ${UNIT[curU()]} ${curP()}.xlsx`);
};
addEventListener('resize', ()=>{ if(S.v==='dash') afterDash(); });
fillPeriods(); go(location.hash.slice(1));
