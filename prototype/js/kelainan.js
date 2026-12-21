'use strict';
/* =====================================================================
   KELAINAN BACA (KB) & LBKB
   Acuan output : file "KELAINAN BACA.xlsx"
     - sheet "KB <BLN>"          = gabungan file GB (Gangguan Baca) + GM (Gangguan Meter) satu BLTH,
                                   17 kolom AP2T + kolom R "JENIS GANGGUAN"
     - sheet "LBKB <BLN> <YYYY>" = IDPEL yang muncul berturut-turut di 3 BLTH terakhir
         N..R  : FILTER 2 BULAN BERTURUT (BLTH-2 & BLTH-1)  → BERTURUT = KDBACA sama
         T..X  : FILTER 2 BULAN BERTURUT (BLTH-1 & BLTH)
         Z..AF : FILTER 3 BULAN BERTURUT; LBKB bila KDBACA ketiga bulan sama dan termasuk
                 kode LBKB (U,I,W,A,C,E,H,1,3,7); BERTURUT = KDBACA ketiga bulan sama
         AU..AW: FILTER 2 BULAN BERTURUT (BLTH-1 & BLTH) dengan KDBACA LBKB yang sama
         AG..AK: tabel keterangan KD BACA
   Sumber data  : file "GB yyyymm.xlsx" & "GM yyyymm.xlsx" (BLTH dibaca dari kolom BLTH).
   Konvensi BLTH: BLTH 202612 = rekening Desember = pembacaan November
                  → ditampilkan pada Periode NOVEMBER 2026 (sheet LBKB NOV 2026).
   ===================================================================== */

// KD BACA : [jenis gangguan, uraian, masuk kode LBKB]  (tabel AG10:AK31 sheet LBKB)
const KB_KODE = {
  A:['GANGGUAN METER','KWH METER MACET',1],          B:['GANGGUAN METER','KWH METER MUNDUR',0],
  C:['GANGGUAN METER','KWH METER TIDAK ADA',1],      D:['GANGGUAN BACA','PELANGGAN TIDAK SESUAI',0],
  E:['GANGGUAN BACA','RUMAH TUTUP',1],               F:['GANGGUAN BACA','RUMAH KOSONG',0],
  H:['GANGGUAN METER','KWH METER BURAM',1],          I:['GANGGUAN BACA','KWH METER DI DALAM BANGUNAN',1],
  J:['GANGGUAN METER','SEGEL TIDAK ADA',0],          K:['GANGGUAN METER','MCB PERLU DIPERIKSA',0],
  L:['GANGGUAN METER','TARIF TIDAK SESUAI',0],       M:['GANGGUAN BACA','KWH KURANG TAGIH',0],
  N:['GANGGUAN BACA','KWH LEBIH TAGIH',0],           U:['GANGGUAN METER','PEMADAMAN',1],
  W:['GANGGUAN BACA','BENCANA',1],                   Z:['NORMAL','NORMAL',0],
  1:['GANGGUAN BACA','KWH METER TINGGI',1],          2:['GANGGUAN BACA','GANTI METER',0],
  3:['GANGGUAN BACA','ANJING GALAK',1],              4:['GANGGUAN BACA','PAGAR TERKUNCI',0],
  7:['GANGGUAN BACA','STAN DARI PELANGGAN',1]};
const KB_ORDER = ['A','B','C','D','E','F','H','I','J','K','L','M','N','U','W','Z','1','2','3','4','7'];
const KB_LB = new Set(KB_ORDER.filter(k=>KB_KODE[k][2]));            // U,I,W,A,C,E,H,1,3,7
const KB_HDR = ['NOMOR','IDPEL','BLTH','NAMA','ALAMAT','TARIF','DAYA','KDBACA','KODE_RBM','TGLBACA','STAN_METER','STAN_BACA','PEMKWH','JAMNYALA','LATITUDE','LONGITUDE','AKURASI','JENIS GANGGUAN'];
const KB_JN = {GB:'GANGGUAN BACA', GM:'GANGGUAN METER'};
// baris tersimpan: [0 idpel,1 nama,2 alamat,3 tarif,4 daya,5 kdbaca,6 rbm,7 tglbaca,8 stan_meter,9 stan_baca,10 pemkwh,11 jamnyala,12 lat,13 long,14 akurasi,15 GB|GM,16 ulp]

/* ---------- BLTH <-> periode dashboard ---------- */
function kbPer(b){ b = String(b); let y = +b.slice(0,4), m = +b.slice(4,6) - 2; if(m < 0){ m += 12; y--; } return per(y, m); }   // BLTH → bulan baca
function kbBlth(p){ let y = +p.slice(0,4), m = +p.slice(5,7) + 1; if(m > 12){ m = 1; y++; } return `${y}${pad(m)}`; }
const kbPrev = b => { let y = +b.slice(0,4), m = +b.slice(4,6) - 1; if(m < 1){ m = 12; y--; } return `${y}${pad(m)}`; };
const kbMon = b => BLN[+String(b).slice(4,6) - 1];                 // nama bulan BLTH (konvensi sheet "KB NOV")
const kbRek = b => BULAN[+String(b).slice(4,6) - 1];

/* ---------- IMPORT ---------- */
const kbId  = v => typeof v === 'number' ? String(Math.round(v)) : String(v ?? '').trim();
const kbKd  = v => String(v ?? '').trim().toUpperCase();
const kbTgl = v => typeof v === 'number' ? XLSX.SSF.format('dd/mm/yyyy hh:mm:ss', v) : String(v ?? '').replace(/\s+/g,' ').trim();
const kbS   = v => v == null ? '' : String(v).replace(/\s+/g,' ').trim();
const kbN   = v => v == null || v === '' ? null : num(v);
function kbHead(g){
  for(let r = 0; r < Math.min(g.length, 10); r++){
    const h = (g[r] || []).map(txt);
    if(h.includes('IDPEL') && h.includes('KDBACA')){ const ix = {}; h.forEach((v,i)=>{ if(v && ix[v] == null) ix[v] = i; }); return {r, ix}; }
  }
  return null;
}
function kbBookSheets(wb){
  return wb.SheetNames.filter(s => /^KB\b/i.test(s.trim())).filter(s => { const h = kbHead(grid(wb.Sheets[s])); return h && h.ix['JENIS GANGGUAN'] != null; });
}
function isKbFile(wb){
  if(kbBookSheets(wb).length) return true;
  const h = kbHead(grid(wb.Sheets[wb.SheetNames[0]]));
  return !!(h && h.ix['KODE_RBM'] != null && h.ix['BLTH'] != null);
}
function kbRows(g, h, jenisOf, ulpDef){
  const out = [], c = k => h.ix[k], at = (x,k) => c(k) == null ? null : x[c(k)];
  for(let r = h.r + 1; r < g.length; r++){
    const x = g[r] || [], id = kbId(at(x,'IDPEL'));
    if(!/^\d{6,}$/.test(id)) continue;
    const kd = kbKd(at(x,'KDBACA')), j = jenisOf(x, kd); if(!j) continue;
    out.push({blth: String(at(x,'BLTH') ?? '').replace(/\D/g,'').slice(0,6),
      row:[id, kbS(at(x,'NAMA')), kbS(at(x,'ALAMAT')), kbS(at(x,'TARIF')), kbN(at(x,'DAYA')), kd, kbS(at(x,'KODE_RBM')), kbTgl(at(x,'TGLBACA')),
           kbN(at(x,'STAN_METER')), kbN(at(x,'STAN_BACA')), kbN(at(x,'PEMKWH')), kbN(at(x,'JAMNYALA')),
           kbS(at(x,'LATITUDE')), kbS(at(x,'LONGITUDE')), kbS(at(x,'AKURASI')), j, id.startsWith('42720') ? 'ENARO' : ulpDef]});
  }
  return out;
}
// simpan per BLTH; file baru mengganti baris lama dengan jenis (GB/GM) & ULP yang sama
function kbStore(list, file){
  DB.kb = DB.kb || {};
  const by = {}; list.forEach(o => (by[o.blth] = by[o.blth] || []).push(o.row));
  for(const b of Object.keys(by)){
    const rows = by[b], ul = new Set(rows.map(r=>r[16])), js = new Set(rows.map(r=>r[15]));
    const d = DB.kb[b] = DB.kb[b] || {rows:[], src:{}};
    d.rows = d.rows.filter(r => !(js.has(r[15]) && ul.has(r[16]))).concat(rows)
                   .sort((a,b2) => (a[15] > b2[15]) - (a[15] < b2[15]));      // urutan sheet KB: GB dulu, lalu GM
    js.forEach(j => ul.forEach(u => d.src[j+'-'+u] = file));
  }
  return Object.keys(by).sort();
}
function parseKbFile(wb, fname){
  const nm = txt(fname), ulpDef = /ENARO/.test(nm) ? 'ENARO' : 'KOTA';
  const book = kbBookSheets(wb);
  if(book.length){                                       // workbook rekap (sheet KB MEI, KB JUNI, ...)
    let all = [];
    book.forEach(s => { const g = grid(wb.Sheets[s]), h = kbHead(g);
      all = all.concat(kbRows(g, h, x => { const v = txt(x[h.ix['JENIS GANGGUAN']]); return /METER/.test(v) ? 'GM' : /BACA/.test(v) ? 'GB' : null; }, ulpDef)); });
    all = all.filter(o => /^\d{6}$/.test(o.blth));
    if(!all.length) throw 'sheet KB tidak berisi data';
    const bs = kbStore(all, fname);
    return {p: kbPer(bs[bs.length-1]), msg:`Kelainan Baca: ${all.length} baris dari ${book.length} sheet KB · BLTH ${bs.join(', ')}`};
  }
  const g = grid(wb.Sheets[wb.SheetNames[0]]), h = kbHead(g);
  let J = /(^|[^A-Z])GM([^A-Z]|$)|GANGGUAN METER/.test(nm) ? 'GM' : /(^|[^A-Z])GB([^A-Z]|$)|GANGGUAN BACA/.test(nm) ? 'GB' : /NORMAL/.test(nm) ? 'N' : null;
  if(!J){                                                // nama file tidak jelas → tebak dari KDBACA
    const kds = g.slice(h.r+1).map(x => kbKd((x||[])[h.ix['KDBACA']])).filter(Boolean);
    if(kds.length && kds.every(k => k === 'Z')) J = 'N';
    else J = kds.filter(k => KB_KODE[k] && KB_KODE[k][0] === 'GANGGUAN METER').length > kds.length/2 ? 'GM' : 'GB';
  }
  if(J === 'N') return {p:null, msg:'file pembacaan NORMAL (KDBACA Z) — tidak dipakai di menu Kelainan Baca, dilewati'};
  const list = kbRows(g, h, () => J, ulpDef);
  if(!list.length) throw 'tidak ada baris pelanggan';
  const fb = (nm.match(/20\d{2}(0[1-9]|1[0-2])/) || [])[0];
  list.forEach(o => { if(!/^\d{6}$/.test(o.blth)) o.blth = fb; });
  if(list.some(o => !o.blth)) throw 'kolom BLTH kosong dan nama file tidak memuat BLTH (yyyymm)';
  const bs = kbStore(list, fname), pr = kbPer(bs[bs.length-1]);
  return {p: pr, msg:`${KB_JN[J]} · BLTH ${bs.join(', ')} (rekening ${kbRek(bs[bs.length-1])}, baca ${BULAN[+pr.slice(5,7)-1]}) · ${list.length} pelanggan`,
          warn: bs.length > 1 ? ['file berisi lebih dari satu BLTH: '+bs.join(', ')] : []};
}

/* ---------- HITUNG ---------- */
const kbAll = () => Object.keys(DB.kb || {}).sort();
const kbHas = b => !!(DB.kb || {})[b];
const kbOf = (b,u) => (((DB.kb || {})[b] || {}).rows || []).filter(r => u === 'UP3' || r[16] === u);
function kbLbkb(B, u){
  const b = [kbPrev(kbPrev(B)), kbPrev(B), B], L = b.map(x => kbOf(x,u));
  const M = L.map(l => { const m = new Map(); l.forEach(r => { if(!m.has(r[0])) m.set(r[0], r); }); return m; });
  const uq = l => { const s = new Set(); return l.filter(r => !s.has(r[0]) && s.add(r[0])); };
  const N = uq(L[0]).filter(r => M[1].has(r[0])).map(r => ({id:r[0], nama:r[1], rbm:r[6], k:[r[5], M[1].get(r[0])[5]]}));
  const T = uq(L[1]).filter(r => M[2].has(r[0])).map(r => ({id:r[0], nama:r[1], rbm:r[6], k:[r[5], M[2].get(r[0])[5]]}));
  N.forEach(x => x.same = x.k[0] === x.k[1]); T.forEach(x => x.same = x.k[0] === x.k[1]);
  const inN = new Set(N.map(x => x.id));
  const Z = uq(L[2]).filter(r => inN.has(r[0])).map(r => {
    const k = [M[0].get(r[0])[5], M[1].get(r[0])[5], r[5]], same = k[0] === k[1] && k[1] === k[2];
    return {id:r[0], nama:r[1], rbm:M[1].get(r[0])[6], k, same, lb: same && KB_LB.has(k[0])};
  });
  const AU = T.filter(x => x.same && KB_LB.has(x.k[0]));
  return {b, has:b.map(kbHas), n:L.map(l => l.length), N, T, Z, AU};
}
const kbCnt = (rows, f) => { const o = {}; rows.forEach(r => { const k = f(r); o[k] = (o[k] || 0) + 1; }); return o; };

/* ---------- TAMPILAN ---------- */
const kbChip = x => x.lb ? 'kb-r' : 'kb-b';
const kbKdCell = k => `<td class="c" title="${esc(KB_KODE[k] ? KB_KODE[k][1] : 'kode tidak dikenal')}"><b>${esc(k)}</b></td>`;
const kbBool = v => `<td class="c">${v ? 'TRUE' : 'FALSE'}</td>`;
const kbLegend = () => `<div class="kb-leg">
  <span><i class="kb-r"></i>Berturut 3 bulan dengan KDBACA LBKB (U,I,W,A,C,E,H,1,3,7)</span>
  <span><i class="kb-b"></i>Berturut 3 bulan dengan KDBACA non-LBKB / KDBACA tidak sama 3 bulan</span>
  <span><i class="kb-y"></i>Berturut 2 bulan dengan KDBACA yang sama</span>
  <span><i class="kb-g"></i>Berturut 2 bulan dengan KDBACA berbeda</span></div>`;

function kbTrend(u, B){
  const bs = kbAll().filter(b => b <= B).slice(-12);
  if(!bs.length) return '';
  const d = bs.map(b => { const r = kbOf(b,u); return [b, r.filter(x=>x[15]==='GB').length, r.filter(x=>x[15]==='GM').length]; });
  const W = 640, H = 220, pl = 40, pr = 10, pt = 22, pb = 34, mx = Math.max(1, ...d.map(x => x[1]+x[2])) * 1.12;
  const bw = (W-pl-pr) / d.length, y = v => pt + (H-pt-pb) * (1 - v/mx), hh = v => (H-pt-pb) * v/mx;
  let s = `<svg viewBox="0 0 ${W} ${H}" class="kb-ch" role="img" aria-label="Tren jumlah kelainan baca per BLTH">`;
  for(let i = 0; i <= 4; i++){ const v = mx/1.12 * i/4, yy = y(v); s += `<line x1="${pl}" x2="${W-pr}" y1="${yy}" y2="${yy}" stroke="#e8eef4"/><text x="${pl-6}" y="${yy+4}" text-anchor="end" fill="#5b6475" font-size="10">${fmt(v)}</text>`; }
  d.forEach(([b,gb,gm], i) => {
    const x = pl + i*bw + bw*0.2, w = bw*0.6, sel = b === B;
    const t = `<b>BLTH ${b}</b> (baca ${Bln(+kbPer(b).slice(5,7)-1)})<br>Gangguan Baca: ${fmt(gb)}<br>Gangguan Meter: ${fmt(gm)}<br>Total: ${fmt(gb+gm)}`;
    s += `<rect data-t="${esc(t)}" x="${x}" y="${y(gb)}" width="${w}" height="${Math.max(0,hh(gb))}" rx="3" fill="#0a85c7"/>`;
    if(gm) s += `<rect data-t="${esc(t)}" x="${x}" y="${y(gb+gm)}" width="${w}" height="${Math.max(0,hh(gm)-2)}" rx="3" fill="#e8590c"/>`;
    s += `<text x="${x+w/2}" y="${y(gb+gm)-5}" text-anchor="middle" font-size="11" font-weight="700" fill="#132235">${fmt(gb+gm)}</text>`;
    s += `<text x="${x+w/2}" y="${H-18}" text-anchor="middle" font-size="10" fill="${sel?'#0a2f4f':'#5b6475'}" font-weight="${sel?700:400}">${kbMon(b)}</text><text x="${x+w/2}" y="${H-6}" text-anchor="middle" font-size="9" fill="#8a96a8">${b}</text>`;
  });
  return s + '</svg>';
}

function kbRekap(u, B){
  const rows = kbOf(B,u), pv = kbOf(kbPrev(B),u), lb = kbLbkb(B,u);
  const c = (r,j) => r.filter(x => x[15] === j).length;
  const dl = (a,b) => !kbHas(kbPrev(B)) ? 'BLTH sebelumnya belum diimport' : `${a-b>=0?'naik':'turun'} ${fmt(Math.abs(a-b))} plg dari BLTH ${kbPrev(B)}`;
  let h = `<div class="kpis">
    ${kpi('Gangguan Baca', fmt(c(rows,'GB')), 'plg', dl(c(rows,'GB'), c(pv,'GB')), 'sus')}
    ${kpi('Gangguan Meter', fmt(c(rows,'GM')), 'plg', dl(c(rows,'GM'), c(pv,'GM')), 'p2tl')}
    ${kpi('Total Kelainan Baca', fmt(rows.length), 'plg', `BLTH ${B} · rekening ${kbRek(B)}`, 'kum')}
    ${kpi('LBKB (3 bulan berturut)', fmt(lb.Z.filter(x=>x.lb).length), 'plg', lb.has.every(Boolean) ? `${fmt(lb.Z.length)} plg muncul 3 bulan · ${fmt(lb.AU.length)} plg kode LBKB 2 bulan` : 'butuh data 3 BLTH berturut', 'jual')}
  </div>`;
  // tren
  const bs = kbAll().filter(b => b <= B).slice(-12);
  let t = `<div class="tw"><table class="x"><thead><tr><th>BLTH</th><th>REKENING</th><th>BULAN BACA</th><th title="Gangguan Baca">GB</th><th title="Gangguan Meter">GM</th><th>TOTAL</th></tr></thead><tbody>`;
  bs.forEach(b => { const r = kbOf(b,u); t += `<tr class="${b===B?'h':''}"><td class="c">${b}</td><td>${kbRek(b)}</td><td>${BULAN[+kbPer(b).slice(5,7)-1]}</td>${td(c(r,'GB'))}${td(c(r,'GM'))}${td(r.length)}</tr>`; });
  t += '</tbody></table></div>';
  h += `<div class="grid2">${card('Tren Kelainan Baca per BLTH', `<div class="legend"><span><i style="border-top:8px solid #0a85c7;width:12px"></i>Gangguan Baca</span><span><i style="border-top:8px solid #e8590c;width:12px"></i>Gangguan Meter</span></div><div id="kbch">${kbTrend(u,B)}</div>`)}
        ${card('Rekap Jumlah per BLTH', t)}</div>`;
  // pivot KDBACA 3 BLTH
  const b3 = lb.b, cnt = b3.map(b => kbCnt(kbOf(b,u), r => r[5]));
  const kds = KB_ORDER.filter(k => cnt.some(o => o[k])).concat([...new Set(cnt.flatMap(o => Object.keys(o)))].filter(k => !KB_KODE[k]));
  let k = `<div class="tw"><table class="x"><thead><tr><th>KD BACA</th><th>JENIS GANGGUAN</th><th>URAIAN</th><th>KODE LBKB</th>${b3.map(b=>`<th class="${b===B?'sel':''}">${kbMon(b)}<br><small>${b}</small></th>`).join('')}</tr></thead><tbody>`;
  kds.forEach(x => { const r = KB_KODE[x] || ['-','KODE TIDAK DIKENAL',0];
    k += `<tr><td class="c"><b>${esc(x)}</b></td><td>${r[0]}</td><td>${r[1]}</td><td class="c">${r[2]?'<span class="badge b-bad">LBKB</span>':'<span class="badge b-mute">NON LBKB</span>'}</td>${cnt.map((o,i)=>kbHas(b3[i])?td(o[x]||0):'<td class="c">–</td>').join('')}</tr>`; });
  k += `<tr class="t"><td colspan="4">GRAND TOTAL</td>${cnt.map((o,i)=>kbHas(b3[i])?td(sum(Object.values(o))):'<td class="c">–</td>').join('')}</tr></tbody></table></div>`;
  h += card('Rekap per KD BACA (3 BLTH terakhir)', k, 'Jumlah pelanggan per kode baca (pivot "KDBACA – COUNTA of NAMA" pada sheet KB)');
  // pivot DAYA & RBM untuk BLTH terpilih
  const pv2 = (f, lbl) => { const o = {}; rows.forEach(r => { const key = f(r); o[key] = o[key] || {GB:0,GM:0}; o[key][r[15]]++; });
    const ks = Object.keys(o).sort((a,b) => (+a||0) - (+b||0) || a.localeCompare(b));
    return `<div class="tw" style="max-height:420px"><table class="x"><thead><tr><th>${lbl}</th><th>GB</th><th>GM</th><th>TOTAL</th></tr></thead><tbody>${ks.map(x=>`<tr><td class="c">${esc(lbl==='DAYA'?fmt(+x):x)}</td>${td(o[x].GB)}${td(o[x].GM)}${td(o[x].GB+o[x].GM)}</tr>`).join('')}
      <tr class="t"><td>GRAND TOTAL</td>${td(c(rows,'GB'))}${td(c(rows,'GM'))}${td(rows.length)}</tr></tbody></table></div>`; };
  if(rows.length) h += `<div class="grid2 kb-g">${card(`Rekap per Daya · BLTH ${B}`, pv2(r => r[4] ?? '', 'DAYA'))}${card(`Rekap per RBM · BLTH ${B}`, pv2(r => r[6] || '-', 'RBM'))}</div>`;
  return h;
}

function kbData(u, B){
  const rows = kbOf(B,u);
  if(!rows.length) return `<div class="note">Belum ada data Gangguan Baca / Gangguan Meter BLTH <b>${B}</b>${u!=='UP3'?' untuk '+Unit(u):''}. Import file <b>GB ${B}</b> dan <b>GM ${B}</b> di menu Upload Data.</div>`;
  const src = Object.entries(DB.kb[B].src || {}).map(([k,f]) => `${k.replace('-',' ')}: ${esc(f)}`).join(' · ');
  let h = `<div class="kb-bar"><input id="kbq" type="search" placeholder="Cari IDPEL, nama, RBM, KDBACA…"><span id="kbn">${fmt(rows.length)} baris</span></div>
    <div class="tw"><table class="x" id="kbt"><thead><tr>${KB_HDR.map(x=>`<th>${x}</th>`).join('')}</tr></thead><tbody>`;
  let no = 0;
  rows.forEach((r,i) => {
    if(i && r[15] !== rows[i-1][15]){ no = 0; h += `<tr class="h"><td colspan="18">${KB_JN[r[15]]}</td></tr>`; }   // blok GM: header baru, nomor mulai 1 (seperti sheet KB)
    h += `<tr><td class="c">${++no}</td><td>${r[0]}</td><td class="c">${B}</td><td>${esc(r[1])}</td><td>${esc(r[2])}</td><td class="c">${esc(r[3])}</td>${td(r[4])}<td class="c"><b>${esc(r[5])}</b></td><td>${esc(r[6])}</td><td>${esc(r[7])}</td>${td(r[8])}${td(r[9])}${td(r[10])}${td(r[11])}<td>${esc(r[12])}</td><td>${esc(r[13])}</td><td>${esc(r[14])}</td><td class="${r[15]==='GM'?'kb-gm':''}">${KB_JN[r[15]]}</td></tr>`; });
  return card(`KB ${kbMon(B)} · BLTH ${B}`, h + '</tbody></table></div>', `Gabungan file Gangguan Baca + Gangguan Meter (format sheet "KB ${kbMon(B)}"). Sumber: ${src}`);
}

function kbLbkbView(u, B){
  const L = kbLbkb(B,u), [b0,b1,b2] = L.b, m = L.b.map(kbMon), p = curP();
  const miss = L.b.filter((b,i) => !L.has[i]);
  let h = miss.length ? `<div class="note">LBKB membutuhkan data 3 BLTH berturut: <b>${L.b.join(', ')}</b>. Belum diimport: <b>${miss.join(', ')}</b> — import file GB/GM BLTH tersebut (atau file rekap KELAINAN BACA yang berisi sheet KB) di menu Upload Data.</div>` : '';
  const nLb = L.Z.filter(x=>x.lb).length, nSame = L.Z.filter(x=>x.same).length;
  h += `<div class="kpis">
    ${kpi('LBKB', fmt(nLb), 'plg', `berturut 3 bulan (${m.join('–')}) dengan KDBACA LBKB yang sama`, 'sus')}
    ${kpi('Berturut 3 Bulan', fmt(L.Z.length), 'plg', `KDBACA sama: ${fmt(nSame)} (TRUE) · berbeda: ${fmt(L.Z.length-nSame)} (FALSE)`, 'kum')}
    ${kpi(`Berturut 2 Bulan (${m[1]}–${m[2]})`, fmt(L.T.length), 'plg', `KDBACA sama: ${fmt(L.T.filter(x=>x.same).length)} · berbeda: ${fmt(L.T.filter(x=>!x.same).length)}`, 'prod')}
    ${kpi('Potensi LBKB Bulan Depan', fmt(L.AU.length), 'plg', `KDBACA LBKB sama 2 bulan (${m[1]}–${m[2]})`, 'p2tl')}
  </div>${kbLegend()}`;
  // 3 bulan
  let z = `<div class="tw"><table class="x"><thead><tr><th>NO</th><th>IDPEL</th><th>NAMA</th><th>RBM</th><th>KDBACA ${m[0]}<br><small>${b0}</small></th><th>KDBACA ${m[1]}<br><small>${b1}</small></th><th>KDBACA ${m[2]}<br><small>${b2}</small></th><th>LBKB</th><th>BERTURUT</th></tr></thead><tbody>`;
  L.Z.forEach((x,i) => { z += `<tr class="${kbChip(x)}"><td class="c">${i+1}</td><td>${x.id}</td><td>${esc(x.nama)}</td><td>${esc(x.rbm)}</td>${x.k.map(kbKdCell).join('')}<td class="c">${x.lb?'<b>LBKB</b>':'NON LBKB'}</td>${kbBool(x.same)}</tr>`; });
  if(!L.Z.length) z += `<tr><td colspan="9" class="c">TIDAK ADA DATA</td></tr>`;
  z += `</tbody>${L.Z.length?`<tfoot><tr class="t"><td colspan="7">JUMLAH · TRUE ${nSame} · FALSE ${L.Z.length-nSame}</td><td class="c">${nLb}</td><td class="c">${L.Z.length}</td></tr></tfoot>`:''}</table></div>`;
  h += card(`LBKB ${BLN[curM()]} ${curY()} · Filter 3 Bulan Berturut (${m.join(' – ')})`, z, `IDPEL yang tercatat kelainan baca pada BLTH ${b0}, ${b1} dan ${b2}. LBKB = KDBACA ketiga bulan sama dan termasuk kode LBKB.`);
  // 2 bulan
  const two = (arr, a, b, ba, bb) => { let s = `<div class="tw" style="max-height:460px"><table class="x"><thead><tr><th>NO</th><th>IDPEL</th><th>RBM</th><th>KDBACA ${a}</th><th>KDBACA ${b}</th><th>BERTURUT</th></tr></thead><tbody>`;
    arr.forEach((x,i) => { s += `<tr class="${x.same?'kb-y':'kb-g'}"><td class="c">${i+1}</td><td title="${esc(x.nama)}">${x.id}</td><td>${esc(x.rbm)}</td>${x.k.map(kbKdCell).join('')}${kbBool(x.same)}</tr>`; });
    if(!arr.length) s += `<tr><td colspan="6" class="c">TIDAK ADA DATA</td></tr>`;
    return s + `</tbody></table></div><div class="sub" style="margin:8px 0 0">BLTH ${ba} & ${bb} · TRUE ${arr.filter(x=>x.same).length} · FALSE ${arr.filter(x=>!x.same).length}</div>`; };
  h += `<div class="grid2 kb-g">${card(`Filter 2 Bulan Berturut (${m[0]} – ${m[1]})`, two(L.N, m[0], m[1], b0, b1))}${card(`Filter 2 Bulan Berturut (${m[1]} – ${m[2]})`, two(L.T, m[1], m[2], b1, b2))}</div>`;
  // AU: 2 bulan kode LBKB
  let au = `<div class="tw"><table class="x"><thead><tr><th>NO</th><th>IDPEL</th><th>NAMA</th><th>RBM</th><th>KDBACA</th><th>URAIAN</th></tr></thead><tbody>`;
  L.AU.forEach((x,i) => { au += `<tr class="kb-r"><td class="c">${i+1}</td><td>${x.id}</td><td>${esc(x.nama)}</td><td>${esc(x.rbm)}</td>${kbKdCell(x.k[1])}<td>${KB_KODE[x.k[1]][1]}</td></tr>`; });
  if(!L.AU.length) au += `<tr><td colspan="6" class="c">TIDAK ADA DATA</td></tr>`;
  au += '</tbody></table></div>';
  // rekap RBM
  const rb = {}; const add = (rbm,k) => { rb[rbm] = rb[rbm] || {t2:0,f2:0,z:0,lb:0}; rb[rbm][k]++; };
  L.T.forEach(x => add(x.rbm || '-', x.same ? 't2' : 'f2')); L.Z.forEach(x => { add(x.rbm || '-', 'z'); if(x.lb) add(x.rbm || '-', 'lb'); });
  const rk = Object.keys(rb).sort();
  let rt = `<div class="tw" style="max-height:460px"><table class="x"><thead><tr><th rowspan="2">RBM</th><th colspan="3">2 BULAN (${m[1]}–${m[2]})</th><th colspan="2">3 BULAN</th></tr><tr><th>TRUE</th><th>FALSE</th><th>TOTAL</th><th>BERTURUT</th><th>LBKB</th></tr></thead><tbody>`;
  rk.forEach(k => { const o = rb[k]; rt += `<tr><td>${esc(k)}</td>${td(o.t2)}${td(o.f2)}${td(o.t2+o.f2)}${td(o.z)}${td(o.lb)}</tr>`; });
  rt += `<tr class="t"><td>GRAND TOTAL</td>${td(sum(rk.map(k=>rb[k].t2)))}${td(sum(rk.map(k=>rb[k].f2)))}${td(L.T.length)}${td(L.Z.length)}${td(nLb)}</tr></tbody></table></div>`;
  h += `<div class="grid2 kb-g">${card(`Filter 2 Bulan Berturut (${m[1]} – ${m[2]}) KDBACA LBKB`, au, `KDBACA U,I,W,A,C,E,H,1,3,7 yang sama di BLTH ${b1} & ${b2} — menjadi LBKB bila berulang di BLTH berikutnya`)}${card('Rekap per RBM', rt, 'Pivot BERTURUT per RBM (sheet PIVOT)')}</div>`;
  // tabel kode
  let kt = `<div class="tw"><table class="x"><thead><tr><th>KD BACA</th><th>JENIS GANGGUAN</th><th>URAIAN</th><th>MASUK KDBACA LBKB</th><th>KETERANGAN</th></tr></thead><tbody>`;
  KB_ORDER.forEach(k => { const r = KB_KODE[k]; kt += `<tr><td class="c"><b>${k}</b></td><td>${r[0]}</td><td>${r[1]}</td><td class="c">${r[2]?'<span class="badge b-bad">LBKB</span>':'<span class="badge b-mute">NON LBKB</span>'}</td><td>${r[2]||k==='4'?'JIKA BERTURUT 3 BULAN':'NORMAL'}</td></tr>`; });
  h += card('Keterangan KD BACA', kt + '</tbody></table></div>');
  return h;
}

/* ---------- PERBANDINGAN BERTURUT 2 BULAN vs 3 BULAN ---------- */
function kbBanding(u, B){
  const L = kbLbkb(B,u), [b0,b1,b2] = L.b, m = L.b.map(kbMon);
  if(!L.has[1] || !L.has[2]) return `<div class="note">Perbandingan membutuhkan minimal 2 BLTH berturut (<b>${b1}</b> &amp; <b>${b2}</b>). Belum diimport: <b>${L.b.slice(1).filter((b,i)=>!L.has[i+1]).join(', ')}</b>.</div>`;
  const pc = (a,b) => b ? fmt(a/b*100,1)+' %' : '–';
  const inZ = new Set(L.Z.map(x=>x.id)), lbS = a => a.filter(x=>x.same && KB_LB.has(x.k[0])).length;
  const n2 = L.n[2];
  // A. ringkasan
  const R = [[`2 Bulan Berturut (${m[0]} – ${m[1]})`, `${b0} – ${b1}`, L.N, L.has[0], 'kb-y'],
             [`2 Bulan Berturut (${m[1]} – ${m[2]})`, `${b1} – ${b2}`, L.T, true, 'kb-y'],
             [`3 Bulan Berturut (${m[0]} – ${m[1]} – ${m[2]})`, `${b0} – ${b2}`, L.Z, L.has[0], 'kb-b']];
  let a = `<div class="tw"><table class="x"><thead><tr><th>KATEGORI</th><th>BLTH</th><th>JUMLAH IDPEL</th><th>KDBACA SAMA<br><small>(TRUE)</small></th><th>KDBACA BERBEDA<br><small>(FALSE)</small></th><th>% SAMA</th><th>KDBACA LBKB SAMA</th><th>% THD KELAINAN<br><small>BULAN AKHIR</small></th></tr></thead><tbody>`;
  R.forEach(([k,bl,arr,ok],i) => { const s = arr.filter(x=>x.same).length, nb = i === 0 ? L.n[1] : n2;
    a += ok ? `<tr><td><b>${k}</b></td><td class="c">${bl}</td>${td(arr.length)}${td(s)}${td(arr.length-s)}<td class="n">${pc(s,arr.length)}</td>${td(lbS(arr))}<td class="n" title="dari ${fmt(nb)} plg kelainan">${pc(arr.length,nb)}</td></tr>`
            : `<tr><td><b>${k}</b></td><td class="c">${bl}</td><td colspan="6" class="c">BLTH ${b0} belum diimport</td></tr>`; });
  a += '</tbody></table></div>';
  // B. alur pelanggan
  const F = [['Kelainan baca BLTH '+b2, n2, '#5a6b80'],
             ['Baru (hanya muncul di '+m[2]+')', n2 - L.T.length, '#93a4b8'],
             [`Berulang 2 bulan (${m[1]}–${m[2]}), belum 3 bulan`, L.T.length - (L.has[0]?L.Z.length:0), '#e0a800'],
             [`Berulang 3 bulan (${m[0]}–${m[2]})`, L.has[0]?L.Z.length:null, '#0a85c7'],
             ['   ↳ KDBACA sama 3 bulan', L.has[0]?L.Z.filter(x=>x.same).length:null, '#4a86e8'],
             ['   ↳ LBKB (kode LBKB sama 3 bulan)', L.has[0]?L.Z.filter(x=>x.lb).length:null, '#c0262c'],
             [`Pulih: berturut ${m[0]}–${m[1]} tapi normal di ${m[2]}`, L.has[0]?L.N.length-L.Z.length:null, '#16794a']];
  const fx = Math.max(1, n2);
  let f = '<div class="kb-fun">';
  F.forEach(([l,v,c]) => { f += `<div class="r"><span class="l">${esc(l)}</span><span class="b"><i style="width:${v==null?0:Math.max(v?1.5:0, v/fx*100)}%;background:${c}"></i></span><span class="v">${v==null?'–':fmt(v)}</span><span class="p">${v==null?'':pc(v,n2)}</span></div>`; });
  f += '</div>';
  // C. tren per BLTH
  const bs = kbAll().filter(b => b <= B && kbHas(kbPrev(b))).slice(-12);
  const tr = bs.map(b => { const x = kbLbkb(b,u); return {b, n:x.n[2], t:x.T.length, ts:x.T.filter(y=>y.same).length, z:x.has[0]?x.Z.length:null, zs:x.has[0]?x.Z.filter(y=>y.same).length:null, lb:x.has[0]?x.Z.filter(y=>y.lb).length:null}; });
  let t = `<div class="tw"><table class="x"><thead><tr><th rowspan="2">BLTH</th><th rowspan="2">BULAN BACA</th><th rowspan="2">KELAINAN</th><th colspan="3">2 BULAN BERTURUT</th><th colspan="4">3 BULAN BERTURUT</th></tr>
    <tr><th>JUMLAH</th><th>KD SAMA</th><th>% KELAINAN</th><th>JUMLAH</th><th>KD SAMA</th><th>LBKB</th><th>% DARI 2 BULAN</th></tr></thead><tbody>`;
  tr.forEach(r => { t += `<tr class="${r.b===B?'h':''}"><td class="c">${r.b}</td><td>${BULAN[+kbPer(r.b).slice(5,7)-1]}</td>${td(r.n)}${td(r.t)}${td(r.ts)}<td class="n">${pc(r.t,r.n)}</td>${r.z==null?'<td colspan="4" class="c">–</td>':`${td(r.z)}${td(r.zs)}${td(r.lb)}<td class="n">${pc(r.z,r.t)}</td>`}</tr>`; });
  t += '</tbody></table></div>';
  // grafik batang berkelompok
  const W = 640, H = 230, pl = 40, pr = 10, pt = 22, pb = 34, mx = Math.max(1, ...tr.map(r=>Math.max(r.t, r.z||0))) * 1.15;
  const gw = (W-pl-pr) / Math.max(1,tr.length), y = v => pt + (H-pt-pb)*(1-v/mx), hh = v => (H-pt-pb)*v/mx;
  let s = `<svg viewBox="0 0 ${W} ${H}" class="kb-ch" role="img" aria-label="Perbandingan jumlah IDPEL berturut 2 bulan dan 3 bulan per BLTH">`;
  for(let i = 0; i <= 4; i++){ const v = mx/1.15*i/4, yy = y(v); s += `<line x1="${pl}" x2="${W-pr}" y1="${yy}" y2="${yy}" stroke="#e8eef4"/><text x="${pl-6}" y="${yy+4}" text-anchor="end" fill="#5b6475" font-size="10">${fmt(v)}</text>`; }
  tr.forEach((r,i) => { const bw = Math.min(26, gw*0.32), x0 = pl + i*gw + gw/2 - bw - 1;
    const tip = `<b>BLTH ${r.b}</b><br>2 bulan berturut: ${fmt(r.t)} (KD sama ${fmt(r.ts)})<br>3 bulan berturut: ${r.z==null?'–':fmt(r.z)+' (KD sama '+fmt(r.zs)+', LBKB '+fmt(r.lb)+')'}`;
    s += `<rect data-t="${esc(tip)}" x="${x0}" y="${y(r.t)}" width="${bw}" height="${hh(r.t)}" rx="3" fill="#e0a800"/><text x="${x0+bw/2}" y="${y(r.t)-4}" text-anchor="middle" font-size="10" font-weight="700" fill="#132235">${fmt(r.t)}</text>`;
    if(r.z!=null) s += `<rect data-t="${esc(tip)}" x="${x0+bw+2}" y="${y(r.z)}" width="${bw}" height="${hh(r.z)}" rx="3" fill="#0a85c7"/><text x="${x0+bw*1.5+2}" y="${y(r.z)-4}" text-anchor="middle" font-size="10" font-weight="700" fill="#132235">${fmt(r.z)}</text>`;
    s += `<text x="${pl+i*gw+gw/2}" y="${H-18}" text-anchor="middle" font-size="10" fill="${r.b===B?'#0a2f4f':'#5b6475'}" font-weight="${r.b===B?700:400}">${kbMon(r.b)}</text><text x="${pl+i*gw+gw/2}" y="${H-6}" text-anchor="middle" font-size="9" fill="#8a96a8">${r.b}</text>`; });
  s += '</svg>';
  const lg = `<div class="legend"><span><i style="border-top:8px solid #e0a800;width:12px"></i>2 bulan berturut (BLTH sebelumnya &amp; BLTH tsb)</span><span><i style="border-top:8px solid #0a85c7;width:12px"></i>3 bulan berturut</span></div>`;
  // D. per KDBACA (kode di bulan terakhir)
  const kc = {}; const ad = (k,f) => { kc[k] = kc[k] || {t:0,ts:0,z:0,zs:0,lb:0}; kc[k][f]++; };
  L.T.forEach(x => { ad(x.k[1],'t'); if(x.same) ad(x.k[1],'ts'); });
  if(L.has[0]) L.Z.forEach(x => { ad(x.k[2],'z'); if(x.same) ad(x.k[2],'zs'); if(x.lb) ad(x.k[2],'lb'); });
  const ks = KB_ORDER.filter(k=>kc[k]).concat(Object.keys(kc).filter(k=>!KB_KODE[k]));
  let k = `<div class="tw"><table class="x"><thead><tr><th rowspan="2">KDBACA ${m[2]}</th><th rowspan="2">URAIAN</th><th rowspan="2">KODE LBKB</th><th colspan="2">2 BULAN (${m[1]}–${m[2]})</th><th colspan="3">3 BULAN (${m[0]}–${m[2]})</th></tr><tr><th>JUMLAH</th><th>KD SAMA</th><th>JUMLAH</th><th>KD SAMA</th><th>LBKB</th></tr></thead><tbody>`;
  ks.forEach(c => { const o = kc[c], r = KB_KODE[c] || ['','KODE TIDAK DIKENAL',0];
    k += `<tr><td class="c"><b>${esc(c)}</b></td><td>${r[1]}</td><td class="c">${r[2]?'<span class="badge b-bad">LBKB</span>':'<span class="badge b-mute">NON LBKB</span>'}</td>${td(o.t)}${td(o.ts)}${td(o.z)}${td(o.zs)}${td(o.lb)}</tr>`; });
  k += `<tr class="t"><td colspan="3">GRAND TOTAL</td>${td(L.T.length)}${td(L.T.filter(x=>x.same).length)}${td(L.has[0]?L.Z.length:0)}${td(L.has[0]?L.Z.filter(x=>x.same).length:0)}${td(L.has[0]?L.Z.filter(x=>x.lb).length:0)}</tr></tbody></table></div>`;
  // E. per IDPEL (gabungan)
  const Mp = L.b.map(b => { const mm = new Map(); kbOf(b,u).forEach(r => { if(!mm.has(r[0])) mm.set(r[0], r); }); return mm; });
  const ids = [...new Set([...L.T.map(x=>x.id), ...(L.has[0]?L.N.map(x=>x.id):[])])];
  const st = id => { const z = L.Z.find(x=>x.id===id);
    if(z) return z.lb ? ['3 BULAN · LBKB','kb-r',0] : [z.same ? '3 BULAN · KD SAMA' : '3 BULAN · KD BERBEDA','kb-b',1];
    const tt = L.T.find(x=>x.id===id); if(tt) return [tt.same ? `2 BULAN ${m[1]}–${m[2]} · KD SAMA` : `2 BULAN ${m[1]}–${m[2]} · KD BERBEDA`, tt.same?'kb-y':'kb-g', 2];
    return [`2 BULAN ${m[0]}–${m[1]} · PULIH DI ${m[2]}`, 'kb-n', 3]; };
  const rows = ids.map(id => { const r = Mp[2].get(id) || Mp[1].get(id) || Mp[0].get(id); return {id, r, s:st(id), k:Mp.map(mm => mm.has(id) ? mm.get(id)[5] : '')}; })
                  .sort((x,y) => x.s[2]-y.s[2] || x.id.localeCompare(y.id));
  let e = `<div class="kb-bar"><input id="kbq" type="search" placeholder="Cari IDPEL, nama, RBM, status…"><span id="kbn">${fmt(rows.length)} baris</span></div>
    <div class="tw"><table class="x" id="kbt"><thead><tr><th>NO</th><th>IDPEL</th><th>NAMA</th><th>RBM</th><th>KDBACA ${m[0]}<br><small>${b0}</small></th><th>KDBACA ${m[1]}<br><small>${b1}</small></th><th>KDBACA ${m[2]}<br><small>${b2}</small></th><th>STATUS</th></tr></thead><tbody>`;
  rows.forEach((x,i) => { e += `<tr class="${x.s[1]}"><td class="c">${i+1}</td><td>${x.id}</td><td>${esc(x.r[1])}</td><td>${esc(x.r[6])}</td>${x.k.map(c => c ? kbKdCell(c) : '<td class="c">–</td>').join('')}<td><b>${x.s[0]}</b></td></tr>`; });
  e += '</tbody></table></div>';
  return card('Ringkasan Perbandingan Berturut 2 Bulan vs 3 Bulan', a, `BLTH ${b0}, ${b1}, ${b2} · ${Unit(u)}`)
    + `<div class="grid2 kb-g">${card('Alur Pelanggan Kelainan Baca', f, `Dari ${fmt(n2)} pelanggan kelainan BLTH ${b2}: berapa yang baru, berulang 2 bulan, dan berulang 3 bulan`)}
       ${card('Tren 2 Bulan vs 3 Bulan per BLTH', lg + `<div id="kbch">${s}</div>`)}</div>`
    + card('Tabel Tren Berturut per BLTH', t)
    + card(`Perbandingan per KDBACA (kode di ${m[2]})`, k)
    + card('Perbandingan per IDPEL', kbLegend().replace('</div>', `<span><i class="kb-n"></i>Berturut 2 bulan ${m[0]}–${m[1]}, sudah tidak kelainan di ${m[2]}</span></div>`) + e,
           'Gabungan semua IDPEL yang berturut 2 bulan dan 3 bulan, diurutkan: LBKB → 3 bulan → 2 bulan terakhir → pulih');
}

function vKb(){
  S.tab.kb = S.tab.kb || 'REKAP';
  const p = curP(), u = curU(), B = kbBlth(p), all = kbAll();
  const info = `<div class="note info">Periode <b>${Bln(curM())} ${curY()}</b> = pembacaan meter bulan ${Bln(curM())} → rekening ${kbRek(B)[0]+kbRek(B).slice(1).toLowerCase()} <b>BLTH ${B}</b>
    (acuan sheet <b>KB ${kbMon(B)}</b> &amp; <b>LBKB ${BLN[curM()]} ${curY()}</b>). Sumber: file Gangguan Baca (GB ${B}) dan Gangguan Meter (GM ${B}).</div>`;
  if(!all.length) return info + `<div class="card empty"><div class="big">${svgI('up')}</div><h2 style="justify-content:center">Belum ada data Kelainan Baca</h2>
    <p style="margin:0 auto 16px;max-width:600px;color:var(--ink2)">Import file <b>GB yyyymm</b> (Gangguan Baca) dan <b>GM yyyymm</b> (Gangguan Meter) dari AP2T. LBKB dihitung dari 3 BLTH berturut,
    jadi import juga 2 BLTH sebelumnya (atau file rekap KELAINAN BACA yang berisi sheet KB per bulan).</p><a class="btn" href="#up">Buka menu Upload Data</a></div>`;
  let h = info + `<div class="kb-top">${tabs('kb', [['REKAP','Rekap'],['DATA',`Data KB ${kbMon(B)}`],['LBKB',`LBKB ${BLN[curM()]} ${curY()}`],['BANDING','Perbandingan 2 & 3 Bulan']])}
    <button id="kbx" class="primary" title="Unduh sheet KB dan LBKB dengan susunan kolom seperti file KELAINAN BACA">Unduh format KELAINAN BACA</button></div>`;
  if(u === 'ENARO' && !all.some(b => kbOf(b,'ENARO').length))
    h += `<div class="note">Belum ada data kelainan baca ULP Enarotali. File GB/GM yang sudah diimport berisi pelanggan ULP Nabire Kota (RBM GA…). Untuk Enarotali, import file GB/GM Enarotali dengan kata <b>ENARO</b> pada nama file.</div>`;
  if(S.tab.kb === 'DATA') h += kbData(u, B);
  else if(S.tab.kb === 'LBKB') h += kbLbkbView(u, B);
  else if(S.tab.kb === 'BANDING') h += kbBanding(u, B);
  else h += kbHas(B) ? kbRekap(u, B) : `<div class="note">Belum ada file GB/GM BLTH <b>${B}</b> (rekening ${kbRek(B)}). Data tersedia: BLTH ${all.join(', ')}.</div>` + kbRekap(u, B);
  return h;
}

function afterKb(){
  document.querySelectorAll('#kbch rect[data-t]').forEach(r => hover(r, r.dataset.t));
  const q = $('#kbq');
  if(q) q.oninput = () => { const s = txt(q.value); let n = 0;
    document.querySelectorAll('#kbt tbody tr').forEach(tr => { const ok = !s || txt(tr.textContent).includes(s); tr.style.display = ok ? '' : 'none'; n += ok; });
    $('#kbn').textContent = `${fmt(n)} baris`; };
  const b = $('#kbx'); if(b) b.onclick = kbExport;
}

/* ---------- UNDUH: susunan sheet seperti file KELAINAN BACA ---------- */
function kbExport(){
  const u = curU(), B = kbBlth(curP()), L = kbLbkb(B,u), [b0,b1,b2] = L.b, m = L.b.map(kbMon), wb = XLSX.utils.book_new();
  const kbSheet = b => { const rows = kbOf(b,u), A = [KB_HDR]; let no = 0;
    rows.forEach((r,i) => { if(i && r[15] !== rows[i-1][15]){ no = 0; A.push(KB_HDR.slice(0,17)); }   // header ulang sebelum blok GM
      A.push([++no, r[0], +b, r[1], r[2], r[3], r[4], /^\d+$/.test(r[5]) ? +r[5] : r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13], r[14], KB_JN[r[15]]]); });
    return XLSX.utils.aoa_to_sheet(A); };
  L.b.forEach((b,i) => { if(L.has[i]) XLSX.utils.book_append_sheet(wb, kbSheet(b), `KB ${kbMon(b)}${b.slice(0,4)!==curY()?' '+b.slice(0,4):''}`); });
  // LBKB: kolom B,F,J daftar per bulan; N, T, Z filter; AG legenda & kode; AU kode LBKB 2 bulan
  const A = [], put = (r,c,v) => { (A[r] = A[r] || [])[c] = v; }, col = s => XLSX.utils.decode_col(s);
  put(1, col('AF'), L.Z.filter(x=>x.same).length); put(1, col('AG'), L.Z.filter(x=>!x.same).length);
  [[1,0],[5,1],[9,2]].forEach(([c,i]) => { put(2,c,m[i]); ['IDPEL','KDBACA','RBM'].forEach((x,j)=>put(3,c+j,x)); kbOf(L.b[i],u).forEach((r,k)=>{ put(4+k,c,r[0]); put(4+k,c+1,r[5]); put(4+k,c+2,r[6]); }); });
  put(2,col('N'),`FILTER 2 BULAN BERTURUT (${m[0]} - ${m[1]})`); ['IDPEL','RBM',`KDBACA ${m[0]}`,`KDBACA ${m[1]}`,'BERTURUT'].forEach((x,j)=>put(3,col('N')+j,x));
  L.N.forEach((x,k)=>[x.id,x.rbm,x.k[0],x.k[1],x.same].forEach((v,j)=>put(4+k,col('N')+j,v)));
  put(2,col('T'),`FILTER 2 BULAN BERTURUT (${m[1]} - ${m[2]})`); ['IDPEL','RBM',`KDBACA ${m[1]}`,`KDBACA ${m[2]}`,'BERTURUT'].forEach((x,j)=>put(3,col('T')+j,x));
  L.T.forEach((x,k)=>[x.id,x.rbm,x.k[0],x.k[1],x.same].forEach((v,j)=>put(4+k,col('T')+j,v)));
  put(2,col('Z'),'FILTER 3 BULAN BERTURUT'); ['IDPEL','RBM',`KDBACA ${b0.slice(4)}`,`KDBACA ${b1.slice(4)}`,`KDBACA ${b2.slice(4)}`,'LBKB','BERTURUT'].forEach((x,j)=>put(3,col('Z')+j,x));
  L.Z.forEach((x,k)=>[x.id,x.rbm,...x.k,x.lb?'LBKB':'NON LBKB',x.same].forEach((v,j)=>put(4+k,col('Z')+j,v)));
  ['BERTURUT 3 BULAN DENGAN KDBACA B,D,F,J,K,L,M,N,Z,2,4 / TIDAK BERTURUT 3 BULAN (KD BACA NON LBKB)','BERTURUT 3 BULAN DENGAN KDBACA U,I,W,A,C,E,H,1,3,7 (KDBACA LBKB)',
   'BERTURUT 2 BULAN DENGAN KDBACA YANG SAMA','BERTURUT 2 BULAN DENGAN KDBACA BERBEDA'].forEach((x,k)=>put(3+k,col('AG'),x));
  ['KD BACA','JENIS GANGGUAN','URAIAN','MASUK KDBACA LBKB','KETERANGAN'].forEach((x,j)=>put(9,col('AG')+j,x));
  KB_ORDER.forEach((k,i)=>{ const r = KB_KODE[k]; [/^\d$/.test(k)?+k:k, r[0], r[1], r[2]?'LBKB':'NON LBKB', r[2]||k==='4'?'JIKA BERTURUT 3 BULAN':'NORMAL'].forEach((v,j)=>put(10+i,col('AG')+j,v)); });
  put(7,col('AU'),`FILTER 2 BULAN BERTURUT (${m[1]} - ${m[2]}) KDBACA U,I,W,A,C,E,H,1,3,7 (KDBACA LBKB)`); ['IDPEL','RBM','KDBACA'].forEach((x,j)=>put(8,col('AU')+j,x));
  if(L.AU.length) L.AU.forEach((x,k)=>[x.id,x.rbm,x.k[1]].forEach((v,j)=>put(9+k,col('AU')+j,v))); else put(9,col('AU'),'TIDAK ADA DATA');
  for(let i = 0; i < A.length; i++) A[i] = A[i] || [];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(A), `LBKB ${BLN[curM()]} ${curY()}`);
  XLSX.writeFile(wb, `KELAINAN BACA ${UNIT[u]} ${BLN[curM()]} ${curY()} (BLTH ${B}).xlsx`);
}

/* ---------- pasang menu ---------- */
VIEWS.kb = ['Kelainan Baca', vKb, afterKb];
fillPeriods(curP());                 // tambahkan bulan yang hanya punya data kelainan baca
go(location.hash.slice(1));
