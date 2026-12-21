'use strict';
/* =====================================================================
   PROGNOSA SUSUT DISTRIBUSI (TANPA E-MIN)
   Mengikuti file "PROGNOSA SUSUT" sheet PROGNOSA SUSUT + DATA SUSUT:
   - bulan realisasi  = bulan yang sudah diimport s.d. periode terpilih
   - bulan prognosa   = sisa bulan s.d. Desember, per ULP:
       PLTD, BELI, PLTS, PS KIT, PSSD = rata-rata harian bulan realisasi × jumlah hari
       kWh E-min                      = rata-rata bulanan realisasi
       kWh jual tanpa E-min           = rata-rata (jual tanpa E-min − P2TL) realisasi + asumsi P2TL
       Susut                          = Netto − PSSD − kWh jual tanpa E-min
   - UP3 = ULP Nabire Kota + ULP Enarotali
   Ditambahkan di bawah menu Analisa & Evaluasi tanpa mengubah isi yang sudah ada.
   ===================================================================== */

const PG_ULP = ['KOTA','ENARO'];
const PG_COL = {KOTA:'#0a85c7', ENARO:'#0f9d8a', UP3:'#0a2f4f', TGT:'#e4262a'};
const pgAsumsi = () => (DB.prognosa = DB.prognosa || {p2tl:{KOTA:0, ENARO:0}});
const pgRange = (a,b) => a===b ? Bln(a) : `${Bln(a)}–${Bln(b)}`;
const f0 = v => fmt(v,0), f2 = v => fmt(v,2), fp1 = v => v==null||!isFinite(v) ? '–' : fmt(v*100,1)+'%';
const pp = v => v==null||!isFinite(v) ? '–' : (v>=0?'+':'−')+fmt(Math.abs(v),2)+' pp';
const kwhPar = v => v<0 ? `(${f0(-v)})` : f0(v);

/* ---------- target (impor dari file PROGNOSA: sheet DATA SUSUT kolom AG) ---------- */
function parsePrognosaFile(wb, fname){
  const g = grid(wb.Sheets['DATA SUSUT']), ps = grid(wb.Sheets['PROGNOSA SUSUT']||{});
  const y = ((headText(ps)+' '+fname).match(/\b(20\d\d)\b/) || [,curY()||new Date().getFullYear()])[1];
  DB.target[y] = DB.target[y] || {}; let n = 0;
  [['UP3',6],['KOTA',25],['ENARO',44]].forEach(([u,r0])=>{ const a = DB.target[y][u] || Array(12).fill(null);
    for(let m=0;m<12;m++){ const v = (g[r0-1+m]||[])[32]; if(typeof v==='number'){ a[m] = v; n++; } }
    DB.target[y][u] = a; });
  if(!n) throw 'kolom TARGET (AG) pada sheet DATA SUSUT kosong';
  return {p:null, msg:`File PROGNOSA: target susut ${y} diimport (${n} isian, UP3/Kota/Enarotali). Angka realisasi tetap dari file bulanan yang diupload.`};
}

/* ---------- mesin hitung ---------- */
function pgCalc(){
  const y = curY(), sel = curM();
  const real = []; for(let m=0;m<=sel;m++) if(base(per(y,m),'UP3')) real.push(m);
  if(!real.length) return null;
  const last = real[real.length-1], prog = []; for(let m=last+1;m<12;m++) prog.push(m);
  const A = pgAsumsi();
  const tgt = (u,m) => { const t = DB.target?.[y]?.[u]?.[m]; return t==null||t==='' ? null : +t; };
  const lastTgt = u => { for(let m=11;m>=0;m--){ const t = tgt(u,m); if(t!=null) return {t,m}; } return {t:null,m:null}; };
  const U = {};
  PG_ULP.forEach(k=>{
    const rs = real.map(m=>base(per(y,m),k)).filter(Boolean);
    const dAvg = key => rs.length ? sum(rs.map(c=>(c[key]||0)/c.days))/rs.length : 0;   // rata-rata harian
    const mAvg = key => rs.length ? sum(rs.map(c=>c[key]||0))/rs.length : 0;            // rata-rata bulanan
    const dv = {pltd:dAvg('pltd'), beli:dAvg('beli'), plts:dAvg('plts'), psKit:dAvg('psKit'), pssd:dAvg('pssd')};
    const eminAvg = mAvg('emin'), tAvg = mAvg('T'), s = +A.p2tl[k]||0;
    U[k] = BULAN.map((_,m)=>{
      const days = daysIn(per(y,m));
      if(real.includes(m)){ const c = base(per(y,m),k); return {m, days, ket:'REALISASI', netto:c.netto, pssd:c.pssd, emin:c.emin, R:c.R, p2tl:c.p2tl, U:c.U}; }
      if(m<last) return {m, days, ket:'BELUM ADA DATA', netto:0, pssd:0, emin:0, R:0, p2tl:0, U:0};
      const bruto = (dv.pltd+dv.beli+dv.plts)*days, netto = bruto - dv.psKit*days, pssd = dv.pssd*days, R = tAvg + s;
      return {m, days, ket:'PROGNOSA', netto, pssd, emin:eminAvg, R, p2tl:s, U:netto-pssd-R};
    });
  });
  // UP3 = jumlah ULP
  U.UP3 = BULAN.map((_,m)=>{ const a = U.KOTA[m], b = U.ENARO[m]; const o = {m, days:a.days, ket:a.ket};
    ['netto','pssd','emin','R','p2tl','U'].forEach(x=>o[x]=a[x]+b[x]); return o; });
  // persen, kumulatif, target, pencapaian
  ['UP3',...PG_ULP].forEach(u=>{ let sU=0, sK=0;
    U[u].forEach(r=>{ sU+=r.U; sK+=r.netto; r.V = r.netto ? r.U/r.netto*100 : null; r.W = sK ? sU/sK*100 : null;
      r.AA = tgt(u,r.m); r.AB = r.AA ? 2 - r.W/r.AA : null; }); });
  const tot = u => { const rows = U[u]; const K = sum(rows.map(r=>r.netto)), D = sum(rows.map(r=>r.U)); return {K, D, R:sum(rows.map(r=>r.R)), V: K ? D/K*100 : null}; };
  const T = {UP3:tot('UP3'), KOTA:tot('KOTA'), ENARO:tot('ENARO')};
  const tD = {UP3:lastTgt('UP3'), KOTA:lastTgt('KOTA'), ENARO:lastTgt('ENARO')};
  // kontribusi ULP
  const kon = PG_ULP.map(k=>{ const t = T[k], H = tD[k].t;
    return {k, C:t.K, D:t.D, E:t.K/T.UP3.K, F:t.D/T.UP3.D, G:t.V, H, I:H!=null?t.V-H:null, J:H!=null?t.D-H/100*t.K:null, L:t.D/T.UP3.K*100}; });
  const pos = sum(kon.map(r=>Math.max(r.J||0,0)));
  kon.forEach(r=>r.K = pos ? Math.max(r.J||0,0)/pos : null);
  const H3 = tD.UP3.t, up = {C:T.UP3.K, D:T.UP3.D, G:T.UP3.V, H:H3, I:H3!=null?T.UP3.V-H3:null, J:H3!=null?T.UP3.D-H3/100*T.UP3.K:null, L:T.UP3.D/T.UP3.K*100};
  // ringkasan eksekutif
  const R3 = U.UP3, uReal = sum(real.map(m=>R3[m].U)), uProg = sum(prog.map(m=>R3[m].U));
  const ex = {Wlast:R3[last].W, uProg, Wdes:R3[11].W, Tdes:H3, gap:H3!=null?R3[11].W-H3:null,
              maks:H3!=null?H3/100*T.UP3.K-uReal:null};
  ex.turun = ex.maks!=null ? uProg-ex.maks : null;
  return {y, real, last, prog, U, T, tD, kon, up, ex};
}

/* ---------- grafik SVG (dikembalikan sebagai string agar ikut terekam di PNG) ---------- */
function pgLine(o){   // o: {title, s:[{name,vals,color,dashFrom}], t:{name,vals}, last}
  const W = 560, H = 250, P = {l:16,r:16,t:30,b:44};
  const all = [...o.s.flatMap(s=>s.vals), ...(o.t?o.t.vals:[])].filter(v=>v!=null&&isFinite(v));
  if(!all.length) return '<p class="sub">Belum ada data.</p>';
  let lo = Math.min(...all), hi = Math.max(...all); const pad = (hi-lo)*0.25 || hi*0.1 || 1; lo = Math.max(0,lo-pad); hi += pad;   // skala disesuaikan
  const x = i => P.l + 18 + i*(W-P.l-P.r-36)/11, y = v => H-P.b - (v-lo)/(hi-lo)*(H-P.t-P.b);
  let s = `<svg class="pgc" viewBox="0 0 ${W} ${H}" width="100%" style="font-family:Segoe UI,Arial,sans-serif">`;
  s += `<text x="${W/2}" y="16" text-anchor="middle" font-size="13" font-weight="700" fill="#0a2f4f">${esc(o.title)}</text>`;
  s += `<line x1="${P.l}" x2="${W-P.r}" y1="${H-P.b}" y2="${H-P.b}" stroke="#cfd9e4"/>`;
  if(o.last!=null && o.last<11){ const xs = (x(o.last)+x(o.last+1))/2;
    s += `<rect x="${xs}" y="${P.t-6}" width="${W-P.r-xs}" height="${H-P.b-P.t+6}" fill="#fff7d6" opacity=".7"/><text x="${(xs+W-P.r)/2}" y="${P.t+6}" text-anchor="middle" font-size="10" fill="#a5670f">PROGNOSA</text>`; }
  BLN.forEach((b,i)=>s += `<text x="${x(i)}" y="${H-P.b+15}" text-anchor="middle" font-size="10" fill="#5a6b80">${b}</text>`);
  const poly = (vals, from, to, attr) => { const pts = []; for(let i=from;i<=to;i++) if(vals[i]!=null) pts.push(`${x(i)},${y(vals[i])}`); return pts.length>1 ? `<polyline fill="none" ${attr} points="${pts.join(' ')}"/>` : ''; };
  if(o.t) s += poly(o.t.vals,0,11,`stroke="${PG_COL.TGT}" stroke-width="1.8" stroke-dasharray="6 4"`);
  o.s.forEach(se=>{ const d = se.dashFrom ?? 12;
    s += poly(se.vals,0,Math.min(d,11),`stroke="${se.color}" stroke-width="2.4"`) + (d<11 ? poly(se.vals,d,11,`stroke="${se.color}" stroke-width="2.4" stroke-dasharray="4 3"`) : '');
    se.vals.forEach((v,i)=>{ if(v==null) return; const pr = i>d, tv = o.t?.vals[i], up = tv==null || v>=tv;   // label di sisi yang jauh dari garis target
      s += `<circle cx="${x(i)}" cy="${y(v)}" r="4" fill="${pr?'#fff':se.color}" stroke="${se.color}" stroke-width="2"/><text x="${x(i)}" y="${up?y(v)-8:y(v)+15}" text-anchor="middle" font-size="9.5" font-weight="600" fill="#132235">${f2(v)}</text>`; }); });
  if(o.t) o.t.vals.forEach((v,i)=>{ if(v==null) return; const sv = o.s[0]?.vals[i], below = sv==null || sv>=v;
    s += `<text x="${x(i)}" y="${below?y(v)+14:y(v)-7}" text-anchor="middle" font-size="9" fill="${PG_COL.TGT}">${f2(v)}</text>`; });
  // legenda
  let lx = W/2 - 120; const ly = H-10;
  [...o.s.map(se=>[se.name,se.color,'']), ...(o.t?[[o.t.name,PG_COL.TGT,'6 4']]:[])].forEach(([n,c,da])=>{
    s += `<line x1="${lx}" x2="${lx+22}" y1="${ly-4}" y2="${ly-4}" stroke="${c}" stroke-width="2.4" ${da?`stroke-dasharray="${da}"`:''}/><text x="${lx+27}" y="${ly}" font-size="10.5" fill="#132235">${esc(n)}</text>`; lx += 40 + n.length*6; });
  return s + '</svg>';
}
function pgStack(o){  // kolom bertumpuk volume susut per ULP
  const W = 560, H = 260, P = {l:16,r:16,t:30,b:44}, bw = 26;
  const totals = BULAN.map((_,i)=>sum(o.s.map(se=>Math.max(se.vals[i]||0,0))));
  const mx = Math.max(...totals,1)*1.18, x = i => P.l + 22 + i*(W-P.l-P.r-44)/11, h = v => v/mx*(H-P.t-P.b);
  let s = `<svg class="pgc" viewBox="0 0 ${W} ${H}" width="100%" style="font-family:Segoe UI,Arial,sans-serif">`;
  s += `<text x="${W/2}" y="16" text-anchor="middle" font-size="13" font-weight="700" fill="#0a2f4f">${esc(o.title)}</text>`;
  s += `<line x1="${P.l}" x2="${W-P.r}" y1="${H-P.b}" y2="${H-P.b}" stroke="#cfd9e4"/>`;
  BULAN.forEach((_,i)=>{ let yy = H-P.b; const pr = o.prog.includes(i);
    o.s.forEach(se=>{ const v = Math.max(se.vals[i]||0,0), hh = h(v); if(!hh) return; yy -= hh;
      s += `<rect x="${x(i)-bw/2}" y="${yy+1}" width="${bw}" height="${Math.max(hh-2,0)}" rx="3" fill="${se.color}" opacity="${pr?.5:1}"/>`;
      if(hh>14) s += `<text x="${x(i)}" y="${yy+hh/2+3}" text-anchor="middle" font-size="8" fill="#fff">${fmt(v/1000,0)}</text>`; });
    s += `<text x="${x(i)}" y="${yy-4}" text-anchor="middle" font-size="9" font-weight="600" fill="#132235">${fmt(totals[i]/1000,0)}</text>`;
    s += `<text x="${x(i)}" y="${H-P.b+15}" text-anchor="middle" font-size="10" fill="#5a6b80">${BLN[i]}${pr?'*':''}</text>`; });
  let lx = W/2 - 150; const ly = H-10;
  o.s.forEach(se=>{ s += `<rect x="${lx}" y="${ly-10}" width="12" height="12" rx="3" fill="${se.color}"/><text x="${lx+17}" y="${ly}" font-size="10.5" fill="#132235">${esc(se.name)}</text>`; lx += 120; });
  s += `<text x="${lx}" y="${ly}" font-size="10" fill="#5a6b80">ribu kWh · * prognosa</text>`;
  return s + '</svg>';
}
function pgDonut(o){
  const W = 560, H = 260, cx = 190, cy = 145, R = 88, r = 52;
  let s = `<svg class="pgc" viewBox="0 0 ${W} ${H}" width="100%" style="font-family:Segoe UI,Arial,sans-serif">`;
  s += `<text x="${W/2}" y="16" text-anchor="middle" font-size="13" font-weight="700" fill="#0a2f4f">${esc(o.title)}</text>`;
  const tot = sum(o.items.map(i=>i.v||0));
  if(!tot) return s + `<text x="${W/2}" y="${H/2}" text-anchor="middle" font-size="12" fill="#5a6b80">Tidak ada kelebihan susut terhadap target</text></svg>`;
  let a0 = -Math.PI/2;
  o.items.forEach(it=>{ const fr = (it.v||0)/tot; if(!fr) return; const a1 = a0 + fr*2*Math.PI - 0.0001, lg = a1-a0>Math.PI?1:0;
    const p = (rad,ang) => `${cx+rad*Math.cos(ang)},${cy+rad*Math.sin(ang)}`;
    s += `<path d="M${p(R,a0)} A${R},${R} 0 ${lg} 1 ${p(R,a1)} L${p(r,a1)} A${r},${r} 0 ${lg} 0 ${p(r,a0)}Z" fill="${it.c}" stroke="#fff" stroke-width="2"/>`;
    const am = (a0+a1)/2; s += `<text x="${cx+(R+r)/2*Math.cos(am)}" y="${cy+(R+r)/2*Math.sin(am)+4}" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">${fmt(fr*100,1)}%</text>`;
    a0 = a1; });
  o.items.forEach((it,i)=>{ const yy = 110 + i*40;
    s += `<rect x="330" y="${yy-11}" width="14" height="14" rx="3" fill="${it.c}"/><text x="352" y="${yy}" font-size="12" font-weight="600" fill="#132235">${esc(it.n)}</text><text x="352" y="${yy+16}" font-size="11" fill="#5a6b80">${fmt((it.v||0)/tot*100,1)}% · ${f0(it.kwh)} kWh</text>`; });
  return s + '</svg>';
}

/* ---------- tampilan laporan ---------- */
function vPrognosa(){
  const P = pgCalc();
  const head = `<div class="pg-bar"><h2>Prognosa Susut Distribusi</h2><span class="sub">Format mengikuti sheet PROGNOSA SUSUT · data dari file yang diimport</span>
    <span style="flex:1"></span>${P?`<button id="pgpng" class="primary">Unduh PNG</button>`:''}</div>`;
  if(!P) return `<div class="pg-wrap">${head}<div class="note">Belum ada data realisasi ${curY()} untuk dibuat prognosa.</div></div>`;
  const {y, real, last, prog, U, kon, up, ex} = P, A = pgAsumsi();
  const realTxt = pgRange(real[0], last), progTxt = prog.length ? pgRange(prog[0], prog[prog.length-1]) : '';
  const tDes = P.tD.UP3, tDesTxt = tDes.t==null ? 'belum diisi' : f2(tDes.t)+'%';
  const tNote = tDes.t!=null && tDes.m!==11 ? ` <small>(target ${Bln(tDes.m)})</small>` : '';
  const R3 = U.UP3;
  // 1) ringkasan eksekutif
  const ringkas = [
    [`Susut kumulatif s.d. ${Bln(last)} ${y}`, ex.Wlast!=null?f2(ex.Wlast)+'%':'–'],
    [prog.length?`Prognosa susut ${progTxt} ${y}`:`Susut ${Bln(last)} ${y}`, f0(prog.length?ex.uProg:R3[last].U)+' kWh'],
    [`Prognosa susut kumulatif akhir ${y}`, f2(ex.Wdes)+'%'],
    [`Target KPI Desember ${y}`, tDesTxt+tNote],
    ['Gap prognosa terhadap target', pp(ex.gap)],
    [prog.length?`Maks. susut ${progTxt} agar target tercapai`:'Batas susut agar target tercapai', ex.maks!=null?kwhPar(ex.maks)+' kWh':'–'],
    [prog.length?`Penurunan susut yang dibutuhkan (${progTxt})`:'Kelebihan susut terhadap target', ex.turun!=null?f0(ex.turun)+' kWh':'–'],
  ];
  const ringHtml = `<table class="pg-kv">${ringkas.map(([l,v],i)=>`<tr class="${i>=4&&ex.gap>0?'bad':''}"><td>${l}</td><td>${v}</td></tr>`).join('')}</table>`;
  const chUP3 = pgLine({title:'UP3 NABIRE — Susut Kumulatif vs Target (%)', last, s:[{name:'SUSUT KOM (%)', vals:R3.map(r=>r.ket==='BELUM ADA DATA'?null:r.W), color:PG_COL.UP3, dashFrom:last}], t:{name:'TARGET KPI (%)', vals:R3.map(r=>r.AA)}});
  // 2) rincian per bulan
  let rinc = `<table class="pg-t"><thead><tr><th>BULAN</th><th>KETERANGAN</th><th>JUMLAH HARI</th><th>PRODUKSI NETTO (kWh)</th><th>KWH JUAL</th><th>SUSUT (kWh)</th><th>SUSUT REAL(%)</th><th>SUSUT KOM (%)</th><th>TARGET KPI (%)</th><th>PENCAPAIAN TARGET (%)</th></tr></thead><tbody>`;
  R3.forEach(r=>{ const pr = r.ket==='PROGNOSA';
    rinc += `<tr class="${pr?'prog':''}"><td>${BULAN[r.m]}</td><td class="c"><span class="tag ${pr?'tp':'tr'}">${r.ket}</span></td><td class="c">${r.days}</td><td class="n">${f0(r.netto)}</td><td class="n">${f0(r.R)}</td><td class="n">${f0(r.U)}</td><td class="n">${f2(r.V)}</td><td class="n">${f2(r.W)}</td><td class="n">${r.AA!=null?f2(r.AA):'–'}</td><td class="n">${fp1(r.AB)}</td></tr>`; });
  const sumK = sum(R3.map(r=>r.netto)), sumR = sum(R3.map(r=>r.R)), sumU = sum(R3.map(r=>r.U));
  rinc += `<tr class="tot"><td colspan="2">JUMLAH / s.d. DESEMBER</td><td class="c">${sum(R3.map(r=>r.days))}</td><td class="n">${f0(sumK)}</td><td class="n">${f0(sumR)}</td><td class="n">${f0(sumU)}</td><td class="n">${f2(sumU/sumK*100)}</td><td class="n">${f2(R3[11].W)}</td><td class="n">${R3[11].AA!=null?f2(R3[11].AA):'–'}</td><td class="n">${fp1(R3[11].AB)}</td></tr></tbody></table>`;
  // 3) kontribusi ULP
  let kont = `<table class="pg-t"><thead><tr><th>UNIT</th><th>PRODUKSI NETTO (kWh)</th><th>SUSUT (kWh)</th><th>PORSI ENERGI DARI UP3 (%)</th><th>PORSI SUSUT DARI UP3 (%)</th><th>SUSUT REAL (%)</th><th>TARGET SUSUT AKHIR TAHUN (%)</th><th>SELISIH DARI TARGET (poin)</th><th>SUSUT MELEBIHI TARGET (kWh)</th><th>ANDIL ATAS KELEBIHAN SUSUT UP3 (%)</th><th>ANDIL ATAS SUSUT UP3 (poin)</th></tr></thead><tbody>`;
  kon.forEach(r=>{ kont += `<tr><td>${UNIT[r.k]}</td><td class="n">${f0(r.C)}</td><td class="n">${f0(r.D)}</td><td class="n">${fp1(r.E)}</td><td class="n">${fp1(r.F)}</td><td class="n">${f2(r.G)}</td><td class="n">${r.H!=null?f2(r.H):'–'}</td><td class="n ${r.I>0?'bad':'good'}">${pp(r.I)}</td><td class="n">${r.J!=null?f0(r.J):'–'}</td><td class="n">${fp1(r.K)}</td><td class="n">${f2(r.L)} pp</td></tr>`; });
  kont += `<tr class="tot"><td>TOTAL UP3 NABIRE</td><td class="n">${f0(up.C)}</td><td class="n">${f0(up.D)}</td><td class="n">${fp1(sum(kon.map(r=>r.E)))}</td><td class="n">${fp1(sum(kon.map(r=>r.F)))}</td><td class="n">${f2(up.G)}</td><td class="n">${up.H!=null?f2(up.H):'–'}</td><td class="n ${up.I>0?'bad':'good'}">${pp(up.I)}</td><td class="n">${up.J!=null?f0(up.J):'–'}</td><td class="n">${fp1(kon.some(r=>r.K!=null)?sum(kon.map(r=>r.K||0)):null)}</td><td class="n">${f2(up.L)} pp</td></tr></tbody></table>`;
  // 4) poin penting
  const kr = kon.slice().sort((a,b)=>(b.K??-1)-(a.K??-1)), c1 = kr[0], c2 = kr[1];
  const poin = [];
  if(c1.I!=null && c1.I>0) poin.push(`<li class="crit">▲ <b>PALING KRITIS — ${UNIT[c1.k]}</b>: tingkat susut ${f2(c1.G)}% (target ${f2(c1.H)}%, lebih ${f2(c1.I)} poin). Menyumbang ${fp1(c1.K)} kelebihan susut UP3 padahal porsi energinya hanya ${fp1(c1.E)}.</li>`);
  [c1.I!=null && c1.I>0 ? c2 : c1, ...(c1.I!=null && c1.I>0 ? [] : [c2])].forEach(r=>{
    poin.push(r.I==null ? `<li>● <b>${UNIT[r.k]}</b>: susut ${f2(r.G)}% — target belum diisi.</li>` : r.I>0
      ? `<li>● <b>${UNIT[r.k]}</b>: susut ${f2(r.G)}% vs target ${f2(r.H)}% (lebih ${f2(r.I)} poin) — relatif terkendali, namun kelebihan volumenya ${f0(r.J)} kWh.</li>`
      : `<li>● <b>${UNIT[r.k]}</b>: susut ${f2(r.G)}% vs target ${f2(r.H)}% (di bawah target ${f2(-r.I)} poin) — target tercapai.</li>`); });
  poin.push(up.I==null ? `<li>● <b>UP3 NABIRE</b>: prognosa susut akhir tahun ${f2(up.G)}% — target belum diisi.</li>` : up.I>0
    ? `<li>● <b>UP3 NABIRE</b>: prognosa susut akhir tahun ${f2(up.G)}% vs target ${f2(up.H)}% — perlu penurunan ${f0(up.J)} kWh${prog.length?` pada periode ${progTxt}`:''} agar target akhir tahun tercapai.</li>`
    : `<li>● <b>UP3 NABIRE</b>: prognosa susut akhir tahun ${f2(up.G)}% vs target ${f2(up.H)}% — diprediksi mencapai target (di bawah ${f2(-up.I)} poin).</li>`);
  if(c1.I!=null && c1.I>0) poin.push(`<li class="focus">► <b>FOKUS PERBAIKAN</b>: prioritaskan penekanan susut di ${UNIT[c1.k]} (P2TL, akurasi pengukuran, penertiban jaringan) — dampaknya paling besar terhadap pencapaian target UP3.</li>`);
  // 5) grafik ULP
  const chU = k => pgLine({title:`${UNIT[k]} — Susut Kumulatif vs Target (%)`, last, s:[{name:'KOM', vals:U[k].map(r=>r.ket==='BELUM ADA DATA'?null:r.W), color:PG_COL[k], dashFrom:last}], t:{name:'TARGET', vals:U[k].map(r=>r.AA)}});
  const chS = pgStack({title:'Komposisi Volume Susut Bulanan per ULP (kWh)', prog, s:PG_ULP.map(k=>({name:k==='KOTA'?'NABIRE KOTA':'ENAROTALI', vals:U[k].map(r=>r.U), color:PG_COL[k]}))});
  const chD = pgDonut({title:'Andil atas Kelebihan Susut UP3 (%)', items:kon.map(r=>({n:UNIT[r.k], v:r.K, kwh:Math.max(r.J||0,0), c:PG_COL[r.k]}))});
  // 6) catatan
  const ex1 = c1;
  const cat = [
    `Produksi listrik (PLTD, pembelian, dan PLTS) serta pemakaian sendiri (PS sentral kit dan PSSD)${prog.length?` untuk ${progTxt}`:''} dihitung dari rata-rata harian ${realTxt} dikalikan jumlah hari tiap bulan.`,
    `Penjualan kWh${prog.length?` ${progTxt}`:''} diperkirakan dari rata-rata penjualan tanpa E-min dan tanpa P2TL ${realTxt}; perolehan P2TL bulan prognosa memakai asumsi ${A.p2tl.KOTA||A.p2tl.ENARO ? `Kota ${f0(A.p2tl.KOTA)} kWh & Enarotali ${f0(A.p2tl.ENARO)} kWh per bulan` : 'nol (belum ada)'}.`,
    'Susut Kumulatif (%) = akumulasi susut sejak Januari dibagi akumulasi produksi netto; Pencapaian (%) = 2 − (susut kumulatif ÷ target) — makin tinggi makin baik.',
    ex.gap==null ? 'Target Desember belum diisi; isi target di menu 12 RB atau import file PROGNOSA SUSUT.' : ex.gap>0
      ? `Perkiraan susut akhir tahun ${f2(ex.Wdes)}% masih di atas target ${f2(ex.Tdes)}%, sehingga perlu penurunan susut sekitar ${fmt((ex.turun||0)/1e6,2)} juta kWh${prog.length?` pada ${progTxt}`:''} (lihat Ringkasan Eksekutif). Angka ini otomatis mengikuti data terbaru.`
      : `Perkiraan susut akhir tahun ${f2(ex.Wdes)}% sudah di bawah target ${f2(ex.Tdes)}%. Angka ini otomatis mengikuti data terbaru.`,
    'Porsi (%) = bagian masing-masing ULP terhadap total UP3 NABIRE. UP3 dihitung sebagai jumlah ULP Nabire Kota dan ULP Enarotali.',
    'Penilaian kontribusi yang fair: "PORSI SUSUT" cenderung besar untuk unit berukuran besar, sehingga pembanding utama yang adil adalah selisih terhadap target masing-masing unit dan "ANDIL ATAS KELEBIHAN SUSUT UP3" (bagian susut yang melebihi target).',
    ex1.J!=null ? `Cara hitung "SUSUT MELEBIHI TARGET (kWh)" = SUSUT (kWh) − (TARGET SUSUT (%) × PRODUKSI NETTO (kWh)). Contoh ${UNIT[ex1.k]}: ${f0(ex1.D)} − (${f2(ex1.H)}% × ${f0(ex1.C)} = ${f0(ex1.H/100*ex1.C)}) = ${f0(ex1.J)} kWh. Selanjutnya "ANDIL ATAS KELEBIHAN SUSUT UP3 (%)" = kelebihan susut satu ULP dibagi jumlah kelebihan susut kedua ULP.` : 'Cara hitung "SUSUT MELEBIHI TARGET (kWh)" = SUSUT (kWh) − (TARGET SUSUT (%) × PRODUKSI NETTO (kWh)).',
    'Grafik menampilkan susut kumulatif vs target KPI bulanan; titik berisi = realisasi, titik kosong & garis putus-putus = prognosa. Label angka ditampilkan di tiap titik dan skala tiap grafik disesuaikan agar jarak garis susut dan target terlihat jelas.',
  ];
  const rep = `<div class="pg" id="pgrep">
    <div class="pg-head"><img src="${window.LOGO?.pln||'img/logo-pln.svg'}" alt="PLN"><div class="t"><b>REPORT PROGNOSA SUSUT DISTRIBUSI (TANPA E-MIN)</b><span>UP3 NABIRE</span>
      <small>Realisasi ${realTxt}${prog.length?` &amp; Prognosa ${progTxt}`:''} ${y}${prog.length?' (basis proyeksi rata-rata harian)':''}</small></div><img class="dn" src="${window.LOGO?.dn||'img/logo-danantara.svg'}" alt="Danantara"></div>
    <div class="pg-g2"><div><h4>RINGKASAN EKSEKUTIF</h4>${ringHtml}</div><div class="pg-ch">${chUP3}</div></div>
    <h4>RINCIAN PER BULAN — UP3 NABIRE (KONSOLIDASI)</h4>${rinc}
    <h4>KONTRIBUSI MASING-MASING UNIT (ULP) — PANGSA &amp; KINERJA THD TARGET (TOTAL ${y})</h4>${kont}
    <h4>VISUALISASI PER ULP &amp; POIN PENTING</h4><ul class="pg-poin">${poin.join('')}</ul>
    <div class="pg-g2"><div class="pg-ch">${chU('KOTA')}</div><div class="pg-ch">${chU('ENARO')}</div><div class="pg-ch">${chS}</div><div class="pg-ch">${chD}</div></div>
    <h4>CATATAN</h4><ol class="pg-cat">${cat.map(c=>`<li>${c}</li>`).join('')}</ol>
    <div class="pg-src">Sumber: Dashboard Susut UP3 Nabire — Laporan Nusa Daya, TUL 309, EMIN, P2TL, PSSD yang diimport; diolah Bidang Transaksi Energi Listrik. Dicetak ${new Date().toLocaleDateString('id-ID',{day:'numeric',month:'long',year:'numeric'})}.</div>
  </div>`;
  const ctrl = `<div class="pg-ctl"><span>Asumsi P2TL per bulan prognosa (kWh):</span>
    <label>ULP Nabire Kota <input data-pg="KOTA" value="${f0(A.p2tl.KOTA)}"></label>
    <label>ULP Enarotali <input data-pg="ENARO" value="${f0(A.p2tl.ENARO)}"></label>
    <span class="sub">Bulan realisasi: ${realTxt} · prognosa: ${progTxt||'— (semua bulan sudah realisasi)'} · ubah periode di atas untuk menggeser batas realisasi.</span></div>`;
  return `<div class="pg-wrap">${head}${ctrl}${rep}</div>`;
}

/* ---------- unduh PNG (html2canvas dimuat saat dibutuhkan) ---------- */
function pgLoadH2C(){
  return window.html2canvas ? Promise.resolve() : new Promise((ok,no)=>{ const s = document.createElement('script');
    s.src = 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js'; s.onload = ok; s.onerror = () => no('Gagal memuat pustaka gambar (perlu koneksi internet).'); document.head.append(s); });
}
async function pgPng(){
  const b = $('#pgpng'), el = $('#pgrep'); if(!el) return;
  b.disabled = true; b.textContent = 'Membuat PNG…';
  try{
    await pgLoadH2C();
    // logo SVG diubah dulu menjadi PNG (html2canvas tidak selalu bisa menggambar SVG yang rumit)
    const imgs = [...el.querySelectorAll('img')], old = imgs.map(i=>i.src);
    await Promise.all(imgs.map(async im=>{ if(!/^data:image\/svg/.test(im.src)) return;
      const ok = await new Promise(r=>{ const t = new Image(); t.onload = ()=>r(t); t.onerror = ()=>r(null); t.src = im.src; }); if(!ok) return;
      const k = 4, c = document.createElement('canvas'); c.width = Math.round((im.clientWidth||ok.naturalWidth||300)*k); c.height = Math.round((im.clientHeight||ok.naturalHeight||100)*k);
      c.getContext('2d').drawImage(ok,0,0,c.width,c.height); try{ im.src = c.toDataURL('image/png'); }catch(e){} }));
    await Promise.all(imgs.map(im=>im.decode?.().catch(()=>{})));
    const w0 = el.style.width; el.style.width = '1200px';          // lebar tetap agar PNG rapi di layar mana pun
    let cv; try{ cv = await html2canvas(el, {scale:2, backgroundColor:'#ffffff', useCORS:true, logging:false, windowWidth:1500}); } finally { el.style.width = w0; imgs.forEach((im,i)=>im.src = old[i]); }
    const a = document.createElement('a'); a.href = cv.toDataURL('image/png');
    a.download = `Prognosa Susut UP3 Nabire ${BULAN[curM()]} ${curY()}.png`; a.click();
  }catch(e){ alert('PNG gagal dibuat: '+(e.message||e)); }
  b.disabled = false; b.textContent = 'Unduh PNG';
}
function afterPrognosa(){
  const b = $('#pgpng'); if(b) b.onclick = pgPng;
  document.querySelectorAll('input[data-pg]').forEach(i=>i.onchange = () => { pgAsumsi().p2tl[i.dataset.pg] = num(i.value); save(); render(); });
}

/* ---------- pasang di menu Analisa & Evaluasi (konten lama tetap di atas) ---------- */
(() => {
  const [t, fn, after] = VIEWS.eval;
  VIEWS.eval = [t, () => fn() + vPrognosa(), () => { if(after) after(); afterPrognosa(); }];
  if(S.v==='eval') render();
})();
