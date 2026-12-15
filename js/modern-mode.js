/**
 * modern-mode.js — Pengendali Mode Tampilan Modern (Executive Sidebar UI)
 * Terhubung langsung dengan data live Dashboard Anggaran ATR/BPN Sulsel
 * dan mendukung pergantian instan Mode Modern <-> Mode Klasik.
 */
(function (root) {
  'use strict';

  var MODE_KEY = 'dsb_ui_mode_v1';
  var curSection = 'overview';

  function fmtRpShort(n) {
    n = Number(n || 0);
    var abs = Math.abs(n);
    var sgn = n < 0 ? '-' : '';
    if (abs >= 1e12) return sgn + 'Rp ' + (abs / 1e12).toFixed(2).replace('.', ',') + ' T';
    if (abs >= 1e9) return sgn + 'Rp ' + (abs / 1e9).toFixed(2).replace('.', ',') + ' M';
    if (abs >= 1e6) return sgn + 'Rp ' + (abs / 1e6).toFixed(1).replace('.', ',') + ' Jt';
    return sgn + 'Rp ' + Math.round(abs).toLocaleString('id-ID');
  }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function getActiveRowsAndSat() {
    var satArr = (typeof SAT !== 'undefined' && Array.isArray(SAT)) ? SAT : (typeof SAT0 !== 'undefined' ? SAT0 : []);
    var rowArr = (typeof RW !== 'undefined' && Array.isArray(RW)) ? RW : ((typeof ROWS0 !== 'undefined' && Array.isArray(ROWS0)) ? ROWS0 : []);
    var metaObj = (typeof meta !== 'undefined' && meta) ? meta : { src: 'Data bawaan', ts: '' };
    return { sat: satArr, rows: rowArr, meta: metaObj };
  }

  function buildShellIfNeeded() {
    if (document.getElementById('mod-shell')) return;
    var mainEl = document.querySelector('main.main-w');
    if (!mainEl) return;

    var shell = document.createElement('div');
    shell.id = 'mod-shell';
    shell.innerHTML = [
      '<aside class="mod-side" id="mod-side" aria-label="Menu Mode Modern">',
      '  <div class="mod-brand">',
      '    <div class="mod-brand-ic"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M22 10v6M2 10l10-5 10 5-10 5z"/><path d="M6 12v5c3 3 9 3 12 0v-5"/></svg></div>',
      '    <div class="mod-brand-txt"><b>PANTAU BPN</b><span>SULSEL DASHBOARD</span></div>',
      '  </div>',
      '  <nav class="mod-nav">',
      '    <button class="mod-nav-btn on" data-modnav="overview" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg><span>Overview</span></button>',
      '    <button class="mod-nav-btn" data-modnav="satker" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg><span>Peta &amp; Satker</span></button>',
      '    <button class="mod-nav-btn" data-modnav="rincian" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/></svg><span>Rincian Tabel</span></button>',
      '    <button class="mod-nav-btn" data-modnav="adk" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg><span>Analisis ADK DIPA</span></button>',
      '    <button class="mod-nav-btn" data-modnav="audit" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/></svg><span>Audit Data</span><span class="mod-nav-badge" id="mod-bdg-audit" hidden>0</span></button>',
      '    <button class="mod-nav-btn" data-modnav="over" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/></svg><span>Melebihi Pagu</span><span class="mod-nav-badge" id="mod-bdg-over" hidden>0</span></button>',
      '    <button class="mod-nav-btn" data-modnav="hist" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15.5 14"/></svg><span>Riwayat SP2D</span></button>',
      '    <button class="mod-nav-btn" data-modnav="upload" type="button"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg><span>Perbarui Data</span></button>',
      '  </nav>',
      '  <div class="mod-quote"><span class="mod-quote-ic">🏆</span>“Akuntabilitas anggaran adalah kunci kinerja. Terus pantau, terus tingkatkan!”</div>',
      '  <button class="mod-classic-btn" id="mod-to-classic" type="button">⇄ Kembali ke Mode Klasik</button>',
      '</aside>',
      '<div class="mod-canvas" id="mod-canvas">',
      '  <div class="mod-topbar">',
      '    <div class="mod-title-grp">',
      '      <button class="mod-mob-menu" id="mod-mob-btn" type="button" aria-label="Menu">☰</button>',
      '      <h1 id="mod-page-title">OVERVIEW</h1>',
      '      <span id="mod-page-sub">Ringkasan Kinerja Realisasi Anggaran</span>',
      '    </div>',
      '    <div class="mod-controls">',
      '      <div class="mod-pill-sel"><label for="mod-f-sat">Satuan Kerja</label><select id="mod-f-sat"><option value="ALL">Seluruh 25 Satker</option></select></div>',
      '      <div class="mod-pill-sel"><label for="mod-f-sd">Sumber Dana</label><select id="mod-f-sd"><option value="ALL">Semua Sumber</option></select></div>',
      '      <button class="mod-act-sq" id="mod-btn-paparan" type="button" title="Buka Paparan / Ekspor"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg></button>',
      '    </div>',
      '  </div>',
      '  <div id="mod-overview-pane"></div>',
      '</div>'
    ].join('\n');

    mainEl.parentNode.insertBefore(shell, mainEl);
    // Pindahkan mainEl ke dalam mod-canvas agar subview tampil rapi di dalam canvas putih
    var canvas = document.getElementById('mod-canvas');
    canvas.appendChild(mainEl);

    // Bind events
    document.getElementById('mod-to-classic').onclick = function () { setUiMode('classic'); };
    document.getElementById('mod-mob-btn').onclick = function () {
      document.getElementById('mod-side').classList.toggle('open');
    };
    document.getElementById('mod-btn-paparan').onclick = function () {
      var pBtn = document.getElementById('paparan2') || document.getElementById('paparan');
      if (pBtn) pBtn.click();
    };

    shell.querySelectorAll('[data-modnav]').forEach(function (btn) {
      btn.onclick = function () {
        var target = btn.getAttribute('data-modnav');
        document.getElementById('mod-side').classList.remove('open');
        if (target === 'upload') {
          var up = document.getElementById('ub');
          if (up) up.click();
          return;
        }
        switchModSection(target);
      };
    });

    document.getElementById('mod-f-sat').onchange = function () {
      var v = this.value;
      if (typeof st !== 'undefined' && st.f && st.f.sat) {
        st.f.sat.clear();
        if (v !== 'ALL') st.f.sat.add(v);
        if (typeof render === 'function') render();
      }
      renderModernOverview();
    };
    document.getElementById('mod-f-sd').onchange = function () {
      var v = this.value;
      if (typeof st !== 'undefined' && st.f && st.f.sd) {
        st.f.sd.clear();
        if (v !== 'ALL') st.f.sd.add(v);
        if (typeof render === 'function') render();
      }
      renderModernOverview();
    };
  }

  function switchModSection(sec) {
    curSection = sec;
    document.querySelectorAll('#mod-shell [data-modnav]').forEach(function (b) {
      b.classList.toggle('on', b.getAttribute('data-modnav') === sec);
    });

    var titleMap = {
      overview: ['OVERVIEW', 'Ringkasan Kinerja Realisasi Anggaran'],
      satker: ['PETA & SATKER', 'Sebaran Realisasi 25 Satker Sulawesi Selatan'],
      rincian: ['RINCIAN ANGGARAN', 'Tabel RO, Satker, KRO, Akun & SHAT ASN'],
      adk: ['ANALISIS ADK DIPA', 'Struktur RPD, Pejabat & Komposisi Belanja'],
      audit: ['AUDIT KUALITAS DATA', 'Deteksi Anomali & Kelengkapan Data'],
      over: ['REALISASI MELEBIHI PAGU', 'Daftar Akun / RO Minus'],
      hist: ['RIWAYAT PEMBARUAN', 'Arsip Snapshot SP2D & Perbandingan']
    };
    var info = titleMap[sec] || titleMap.overview;
    var tEl = document.getElementById('mod-page-title');
    var sEl = document.getElementById('mod-page-sub');
    if (tEl) tEl.textContent = info[0];
    if (sEl) sEl.textContent = info[1];

    if (sec === 'overview') {
      document.body.classList.remove('mod-subview');
      renderModernOverview();
    } else {
      document.body.classList.add('mod-subview');
      var viewMap = { satker: 'dash', rincian: 'dash', adk: 'adk', audit: 'audit', over: 'over', hist: 'hist' };
      var v = viewMap[sec] || 'dash';
      if (typeof showView === 'function') showView(v);
      if (sec === 'satker') {
        var elPeta = document.getElementById('sec-peta');
        if (elPeta) elPeta.scrollIntoView({ behavior: 'smooth', block: 'start' });
      } else if (sec === 'rincian') {
        var elTab = document.getElementById('sec-tabel');
        if (elTab) elTab.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    }
  }

  function buildDonutSvg(items, centerTop, centerBot) {
    var total = items.reduce(function (a, b) { return a + b.val; }, 0) || 1;
    var r = 64, cx = 88, cy = 88, sw = 24;
    var circ = 2 * Math.PI * r;
    var offset = 0;
    var segs = items.map(function (it) {
      var frac = it.val / total;
      var len = frac * circ;
      var seg = '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="' + it.color + '" stroke-width="' + sw + '" stroke-dasharray="' + len.toFixed(2) + ' ' + circ.toFixed(2) + '" stroke-dashoffset="' + (-offset).toFixed(2) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"/>';
      offset += len;
      return seg;
    }).join('');

    return '<svg class="mod-donut-svg" viewBox="0 0 176 176">' +
      '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="#eef2f7" stroke-width="' + sw + '"/>' +
      segs +
      '<text x="88" y="84" text-anchor="middle" font-size="18" font-weight="800" fill="#0b1f44">' + esc(centerTop) + '</text>' +
      '<text x="88" y="102" text-anchor="middle" font-size="10.5" font-weight="700" fill="#64748b">' + esc(centerBot) + '</text>' +
      '</svg>';
  }

  function buildBarSvg(bars) {
    var maxV = Math.max(100, Math.max.apply(null, bars.map(function (b) { return b.pct; })));
    var w = 340, h = 195, padL = 34, padB = 34, padT = 20, chartH = h - padB - padT;
    var bw = Math.min(34, Math.floor((w - padL - 16) / Math.max(1, bars.length) * 0.56));
    var gap = (w - padL - 16) / Math.max(1, bars.length);

    var grid = [0, 25, 50, 75, 100].map(function (p) {
      var y = padT + chartH - (p / maxV) * chartH;
      return '<line x1="' + padL + '" y1="' + y.toFixed(1) + '" x2="' + (w - 6) + '" y2="' + y.toFixed(1) + '" stroke="#eef2f7" stroke-width="1"/>' +
        '<text x="' + (padL - 6) + '" y="' + (y + 3).toFixed(1) + '" text-anchor="end" font-size="10" fill="#64748b">' + p + '%</text>';
    }).join('');

    var cols = bars.map(function (b, i) {
      var x = padL + i * gap + (gap - bw) / 2;
      var bh = Math.max(2, (b.pct / maxV) * chartH);
      var y = padT + chartH - bh;
      return '<rect x="' + x.toFixed(1) + '" y="' + y.toFixed(1) + '" width="' + bw + '" height="' + bh.toFixed(1) + '" rx="5" fill="' + b.color + '"/>' +
        '<text x="' + (x + bw / 2).toFixed(1) + '" y="' + (y - 5).toFixed(1) + '" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0f172a">' + b.pct.toFixed(0) + '%</text>' +
        '<text x="' + (x + bw / 2).toFixed(1) + '" y="' + (h - 14) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#475569">' + esc(b.label) + '</text>';
    }).join('');

    return '<svg viewBox="0 0 ' + w + ' ' + h + '" style="width:100%;height:195px">' + grid + cols + '</svg>';
  }

  function buildSparkline(pct) {
    var color = pct >= 70 ? '#10b981' : '#ef4444';
    var pts = pct >= 70
      ? '2,16 14,12 26,14 38,8 50,10 62,4'
      : '2,6 14,9 26,7 38,13 50,11 62,16';
    return '<svg viewBox="0 0 64 20" width="64" height="20"><polyline fill="none" stroke="' + color + '" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" points="' + pts + '"/></svg>';
  }

  function renderModernOverview() {
    var pane = document.getElementById('mod-overview-pane');
    if (!pane) return;
    var ctx = getActiveRowsAndSat();
    var satArr = ctx.sat;
    var rowArr = ctx.rows;

    // Sinkronkan opsi dropdown
    var selSat = document.getElementById('mod-f-sat');
    var selSd = document.getElementById('mod-f-sd');
    if (selSat && selSat.options.length <= 1 && satArr.length) {
      satArr.forEach(function (s) {
        var o = document.createElement('option');
        o.value = s[0];
        o.textContent = s[1];
        selSat.appendChild(o);
      });
    }
    var sdSet = {};
    rowArr.forEach(function (r) { if (r[3]) sdSet[r[3]] = 1; });
    if (selSd && selSd.options.length <= 1) {
      Object.keys(sdSet).sort().forEach(function (sd) {
        var o = document.createElement('option');
        o.value = sd;
        o.textContent = sd === 'A' ? 'RM (A)' : sd === 'D' ? 'PNBP (D)' : sd;
        selSd.appendChild(o);
      });
    }

    var fSat = selSat ? selSat.value : 'ALL';
    var fSd = selSd ? selSd.value : 'ALL';

    // Hitung KPI & agregasi satker
    var paguTot = 0, blokir = 0, paguEf = 0, real = 0;
    var satMap = {};
    satArr.forEach(function (s, idx) {
      satMap[idx] = { code: s[0], name: s[1], pagu: 0, blokir: 0, ef: 0, real: 0 };
    });

    var jenisMap = {
      '51': { label: 'Pegawai', pagu: 0, real: 0, color: '#2563eb' },
      '52': { label: 'Barang', pagu: 0, real: 0, color: '#10b981' },
      '53': { label: 'Modal', pagu: 0, real: 0, color: '#7c3aed' },
      '57': { label: 'Bansos/Lain', pagu: 0, real: 0, color: '#f59e0b' }
    };
    var sdMap = {};

    rowArr.forEach(function (r) {
      var sObj = satMap[r[0]];
      var sCode = sObj ? sObj.code : '';
      var sd = String(r[3] || 'A');
      if (fSat !== 'ALL' && sCode !== fSat) return;
      if (fSd !== 'ALL' && sd !== fSd) return;

      var pt = Number(r[5] || 0);
      var bl = Number(r[8] || 0);
      var pe = pt - bl;
      var rl = Number(r[6] || 0);

      paguTot += pt;
      blokir += bl;
      paguEf += pe;
      real += rl;

      if (sObj) {
        sObj.pagu += pt;
        sObj.blokir += bl;
        sObj.ef += pe;
        sObj.real += rl;
      }

      var akun = String(r[4] || '');
      var pref = akun.slice(0, 2);
      var j = jenisMap[pref] || jenisMap['57'];
      j.pagu += pe;
      j.real += rl;

      if (!sdMap[sd]) sdMap[sd] = { pagu: 0, real: 0 };
      sdMap[sd].pagu += pe;
      sdMap[sd].real += rl;
    });

    var pctSerapan = paguEf > 0 ? (real / paguEf) * 100 : 0;
    var pctBlokir = paguTot > 0 ? (blokir / paguTot) * 100 : 0;
    var sisaPagu = paguEf - real;

    // Daftar Satker untuk peringkat & tabel (seluruh 25 satker agar tetap informatif)
    var satList = Object.keys(satMap).map(function (k) {
      var o = satMap[k];
      o.pct = o.ef > 0 ? (o.real / o.ef) * 100 : 0;
      o.sisa = o.ef - o.real;
      return o;
    }).filter(function (o) { return o.pagu > 0 || o.real > 0; });

    var top5 = satList.slice().sort(function (a, b) { return b.pct - a.pct; }).slice(0, 5);

    // Tier distribusi satker untuk Donut 1
    var tiers = [
      { label: 'Sangat Baik (≥90%)', val: 0, color: '#7c3aed' },
      { label: 'Baik (75–89%)', val: 0, color: '#10b981' },
      { label: 'Cukup (60–74%)', val: 0, color: '#2563eb' },
      { label: 'Perhatian (<60%)', val: 0, color: '#f59e0b' }
    ];
    satList.forEach(function (s) {
      if (s.pct >= 90) tiers[0].val++;
      else if (s.pct >= 75) tiers[1].val++;
      else if (s.pct >= 60) tiers[2].val++;
      else tiers[3].val++;
    });

    var donut1Svg = buildDonutSvg(tiers, satList.length + ' Satker', 'DISTRIBUSI');
    var legend1 = tiers.map(function (t) {
      var p = satList.length ? ((t.val / satList.length) * 100).toFixed(1) : '0.0';
      return '<div class="mod-leg-item"><span class="mod-leg-dot" style="background:' + t.color + '"></span><div><b>' + esc(t.label) + '</b><span>' + t.val + ' Satker (' + p + '%)</span></div></div>';
    }).join('');

    // Bar chart jenis belanja + overall
    var bars = [
      { label: 'Pegawai', pct: jenisMap['51'].pagu > 0 ? (jenisMap['51'].real / jenisMap['51'].pagu) * 100 : 0, color: '#2563eb' },
      { label: 'Barang', pct: jenisMap['52'].pagu > 0 ? (jenisMap['52'].real / jenisMap['52'].pagu) * 100 : 0, color: '#10b981' },
      { label: 'Modal', pct: jenisMap['53'].pagu > 0 ? (jenisMap['53'].real / jenisMap['53'].pagu) * 100 : 0, color: '#7c3aed' },
      { label: 'Total', pct: pctSerapan, color: '#f59e0b' }
    ];
    var barSvg = buildBarSvg(bars);

    // Donut 2: Sumber Dana
    var sdColors = { A: '#2563eb', D: '#10b981', B: '#7c3aed', C: '#f59e0b' };
    var sdItems = Object.keys(sdMap).map(function (k) {
      return {
        label: k === 'A' ? 'RM (A)' : k === 'D' ? 'PNBP (D)' : 'Sumber ' + k,
        val: sdMap[k].real,
        pct: sdMap[k].pagu > 0 ? (sdMap[k].real / sdMap[k].pagu) * 100 : 0,
        color: sdColors[k] || '#06b6d4'
      };
    });
    if (!sdItems.length) sdItems = [{ label: 'RM (A)', val: 1, pct: 0, color: '#2563eb' }];
    var donut2Svg = buildDonutSvg(sdItems, pctSerapan.toFixed(1) + '%', 'SERAPAN');
    var legend2 = sdItems.map(function (s) {
      return '<div class="mod-leg-item"><span class="mod-leg-dot" style="background:' + s.color + '"></span><div><b>' + esc(s.label) + '</b><span>' + s.pct.toFixed(1) + '%</span></div></div>';
    }).join('');

    // Tabel Satker
    var tableRows = satList.slice().sort(function (a, b) { return b.pct - a.pct; }).map(function (s) {
      var cls = s.pct >= 80 ? 'baik' : s.pct >= 60 ? 'cukup' : 'kurang';
      var lbl = s.pct >= 80 ? 'Baik' : s.pct >= 60 ? 'Cukup' : 'Perhatian';
      return '<tr data-satcode="' + esc(s.code) + '">' +
        '<td class="sat-col" title="' + esc(s.name) + '">' + esc(s.name) + '</td>' +
        '<td class="num">' + fmtRpShort(s.ef) + '</td>' +
        '<td class="num">' + fmtRpShort(s.real) + '</td>' +
        '<td class="num">' + fmtRpShort(s.sisa) + '</td>' +
        '<td class="num"><b>' + s.pct.toFixed(2) + '%</b></td>' +
        '<td><span class="mod-pill-k ' + cls + '">' + lbl + '</span></td>' +
        '<td>' + buildSparkline(s.pct) + '</td>' +
        '</tr>';
    }).join('');

    var top5Html = top5.map(function (s, idx) {
      return '<div class="mod-top-row" data-satcode="' + esc(s.code) + '">' +
        '<span class="mod-rank r' + (idx + 1) + '">' + (idx + 1) + '</span>' +
        '<span class="mod-top-name" title="' + esc(s.name) + '">' + esc(s.name) + '</span>' +
        '<span class="mod-top-pct">' + s.pct.toFixed(1) + '%</span>' +
        '</div>';
    }).join('');

    pane.innerHTML = [
      '<div class="mod-kpis">',
      '  <div class="mod-kpi c-blue"><div class="mod-kpi-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/></svg></div><div class="mod-kpi-body"><div class="mod-kpi-lbl">Pagu Total</div><div class="mod-kpi-val">' + fmtRpShort(paguTot) + '</div><div class="mod-kpi-sub">Sebelum blokir anggaran</div></div></div>',
      '  <div class="mod-kpi c-green"><div class="mod-kpi-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/></svg></div><div class="mod-kpi-body"><div class="mod-kpi-lbl">Pagu Efektif</div><div class="mod-kpi-val">' + fmtRpShort(paguEf) + '</div><div class="mod-kpi-sub">' + satList.length + ' Satker Aktif</div></div></div>',
      '  <div class="mod-kpi c-purple"><div class="mod-kpi-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg></div><div class="mod-kpi-body"><div class="mod-kpi-lbl">Blokir</div><div class="mod-kpi-val">' + fmtRpShort(blokir) + '</div><div class="mod-kpi-sub">' + pctBlokir.toFixed(1) + '% dari Pagu Total</div></div></div>',
      '  <div class="mod-kpi c-orange"><div class="mod-kpi-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/></svg></div><div class="mod-kpi-body"><div class="mod-kpi-lbl">Realisasi SP2D</div><div class="mod-kpi-val">' + fmtRpShort(real) + '</div><div class="mod-kpi-sub">Sisa: ' + fmtRpShort(sisaPagu) + '</div></div></div>',
      '  <div class="mod-kpi c-cyan"><div class="mod-kpi-ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><circle cx="12" cy="12" r="10"/><path d="M8 14s1.5 2 4 2 4-2 4-2"/><line x1="9" y1="9" x2="9.01" y2="9"/><line x1="15" y1="9" x2="15.01" y2="9"/></svg></div><div class="mod-kpi-body"><div class="mod-kpi-lbl">% Realisasi</div><div class="mod-kpi-val">' + pctSerapan.toFixed(1) + '%</div><div class="mod-kpi-sub">Terhadap Pagu Efektif</div></div></div>',
      '</div>',

      '<div class="mod-grid-mid" style="margin-top:16px">',
      '  <div class="mod-card">',
      '    <div class="mod-card-h"><h3>Ringkasan Kinerja Satker</h3></div>',
      '    <div class="mod-donut-wrap">' + donut1Svg + '<div class="mod-legend">' + legend1 + '</div></div>',
      '  </div>',
      '  <div class="mod-card">',
      '    <div class="mod-card-h"><h3>Serapan Per Jenis Belanja</h3></div>',
      '    ' + barSvg,
      '  </div>',
      '  <div class="mod-card">',
      '    <div class="mod-card-h"><h3>🏆 Top 5 Satker Terbaik</h3></div>',
      '    <div class="mod-top-list">' + top5Html + '</div>',
      '  </div>',
      '</div>',

      '<div class="mod-grid-bot" style="margin-top:16px">',
      '  <div class="mod-card">',
      '    <div class="mod-card-h"><h3>Kinerja Per Satuan Kerja</h3><small>Klik baris untuk menyaring</small></div>',
      '    <div class="mod-tbl-wrap"><table class="mod-tbl"><thead><tr><th>Satuan Kerja</th><th class="num">Pagu Efektif</th><th class="num">Realisasi</th><th class="num">Sisa Pagu</th><th class="num">% Serapan</th><th>Status</th><th>Tren</th></tr></thead><tbody>' + tableRows + '</tbody></table></div>',
      '  </div>',
      '  <div class="mod-right-stack">',
      '    <div class="mod-card">',
      '      <div class="mod-card-h"><h3>Serapan Sumber Dana</h3></div>',
      '      <div class="mod-donut-wrap">' + donut2Svg + '<div class="mod-legend">' + legend2 + '</div></div>',
      '    </div>',
      '    <div class="mod-card mod-promo">',
      '      <div><h4>Pertahankan Kinerja!</h4><p>Pantau serapan rutin untuk capaian optimal Kanwil Sulsel.</p><div class="mod-stars">★★★★★</div></div>',
      '      <div style="font-size:34px">📊</div>',
      '    </div>',
      '  </div>',
      '</div>',

      '<div class="mod-foot">Data diperbarui per ' + esc(ctx.meta.ts || '—') + ' | Sumber: ' + esc(ctx.meta.src || 'Data bawaan') + '</div>'
    ].join('\n');

    // Klik baris tabel / top 5 untuk menyaring satker
    pane.querySelectorAll('[data-satcode]').forEach(function (el) {
      el.onclick = function () {
        var c = el.getAttribute('data-satcode');
        if (selSat) {
          selSat.value = selSat.value === c ? 'ALL' : c;
          selSat.dispatchEvent(new Event('change'));
        }
      };
    });
  }

  function setUiMode(mode) {
    try { localStorage.setItem(MODE_KEY, mode); } catch (e) {}
    if (mode === 'modern') {
      buildShellIfNeeded();
      document.body.classList.add('ui-modern');
      switchModSection(curSection);
    } else {
      document.body.classList.remove('ui-modern');
      document.body.classList.remove('mod-subview');
      var mainEl = document.querySelector('main.main-w');
      var tabbar = document.getElementById('tabbar');
      if (mainEl && tabbar && mainEl.parentNode !== tabbar.parentNode) {
        tabbar.parentNode.insertBefore(mainEl, tabbar);
      }
    }
    var tog = document.getElementById('classic-mode-btn');
    if (tog) tog.textContent = mode === 'modern' ? '⇄ Mode Klasik' : '✨ Mode Modern';
  }

  root.setUiMode = setUiMode;
  root.renderModernOverview = renderModernOverview;

  function initModernMode() {
    var acts = document.querySelector('.acts');
    var b = document.getElementById('classic-mode-btn');
    if (!b && acts) {
      b = document.createElement('button');
      b.id = 'classic-mode-btn';
      b.type = 'button';
      b.className = 'mode-switch-btn';
      b.textContent = '✨ Mode Modern';
      b.title = 'Ganti ke tampilan Executive Sidebar UI';
      acts.insertBefore(b, acts.firstChild);
    }
    if (b) {
      b.onclick = function () {
        setUiMode(document.body.classList.contains('ui-modern') ? 'classic' : 'modern');
      };
    }

    // Hook apply() agar Mode Modern ikut terbarui otomatis ketika data server masuk
    if (typeof root.apply === 'function' && !root.apply.__modHooked) {
      var origApply = root.apply;
      root.apply = function (d) {
        var r = origApply.apply(this, arguments);
        if (document.body.classList.contains('ui-modern')) renderModernOverview();
        return r;
      };
      root.apply.__modHooked = true;
    }

    var savedMode = 'classic';
    try { savedMode = localStorage.getItem(MODE_KEY) || 'classic'; } catch (e) {}
    if (savedMode === 'modern') {
      setUiMode('modern');
    }
  }
  if (document.readyState === 'loading') {
    window.addEventListener('DOMContentLoaded', initModernMode);
  } else {
    initModernMode();
  }
})(window);
