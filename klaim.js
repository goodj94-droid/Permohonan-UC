/* Klaim v1 — tambahan untuk aplikasi Permohonan UC
 * Menambah jenis entry "Klaim" (reimburse): tanpa allowance, hanya rincian
 * biaya + foto nota. Tampil di tabel Excel/Word yang sama dengan perjalanan.
 * Dipasang sebagai file terpisah, jadi isi index.html tidak ikut tertimpa.
 */
(function () {
  'use strict';
  if (window.__klaimPatch) return;
  window.__klaimPatch = true;

  var $ = function (id) { return document.getElementById(id); };
  var isKlaim = function (e) { return !!e && e.tipe === 'klaim'; };
  // fungsi tanggal bawaan hanya mengenal harian/menginap; klaim diperlakukan seperti 1 hari
  var asSingle = function (e) { return isKlaim(e) ? Object.assign({}, e, { tipe: 'harian' }) : e; };
  var presetKlaim = false;

  /* ---------- gaya ---------- */
  var st = document.createElement('style');
  st.textContent =
    '.entry.klaim{border-left-color:#7c3aed}' +
    '.entry.klaim .entry-hdr .tot{color:#7c3aed}' +
    '.pill.klaim-pill{background:#ede9fe;color:#5b21b6}' +
    '.seg button{font-size:12px;padding:8px 4px}' +
    '#sKlaim{display:none;margin-top:8px;padding:8px 10px;background:#f5f3ff;border-radius:8px;font-size:12px;color:#5b21b6}';
  document.head.appendChild(st);

  /* ---------- fungsi dasar ---------- */
  /* rencana pengajuan (estimasi) disimpan di state.entries dengan rencana:true,
     tapi tidak ikut daftar, total, Excel penyelesaian, ataupun Word nota. */
  var baseGetEntries = window.getEntriesForMonth;
  window.getEntriesForMonth = function (mk) { return baseGetEntries.apply(this, arguments).filter(function (e) { return !e.rencana; }); };
  function rencanaFor(mk) {
    return state.entries.filter(function (e) { return e.rencana && monthKey(e.tanggalMulai) === mk; })
      .sort(function (a, b) { return a.tanggalMulai.localeCompare(b.tanggalMulai); });
  }
  window.getAvailableMonths = function () {
    var set = new Set();
    state.entries.forEach(function (e) { if (!e.rencana) set.add(monthKey(e.tanggalMulai)); });
    var planOnly = {};
    state.entries.forEach(function (e) { if (e.rencana) planOnly[monthKey(e.tanggalMulai)] = 1; });
    state.entries.forEach(function (e) { if (!e.rencana) delete planOnly[monthKey(e.tanggalMulai)]; });
    Object.keys(state.pengajuanPerBulan).forEach(function (k) { if (!planOnly[k] || k === currentMonth) set.add(k); });
    set.add(todayISO().substring(0, 7));
    return Array.from(set).sort().reverse();
  };
  var pengMk = null, lastCur = null;
  function nextMk(mk) { var p = mk.split('-').map(Number), y = p[0], m = p[1] + 1; if (m > 12) { m = 1; y++; } return y + '-' + String(m).padStart(2, '0'); }
  var presetRencana = false;

  var baseGetMalam = window.getMalam, baseGetAllowance = window.getAllowance;
  window.getMalam = function (e) { return isKlaim(e) ? 0 : baseGetMalam(e); };
  window.getAllowance = function (e) {
    if (isKlaim(e)) return 0;
    if (e && e.tipe === 'menginap' && +e.tarifMalam > 0) return window.getMalam(e) * (+e.tarifMalam);
    return baseGetAllowance(e);
  };
  ['formatDateID', 'formatDateExcel', 'formatDurasi', 'getDateLabelShort'].forEach(function (n) {
    var b = window[n];
    if (typeof b !== 'function') return;
    window[n] = function (e) { return b(asSingle(e)); };
  });

  /* ---------- elemen tambahan ---------- */
  function build() {
    if (!$('segKlaim')) {
      var seg = document.querySelector('#entryModal .seg');
      if (seg) {
        var sb = document.createElement('button');
        sb.id = 'segKlaim';
        sb.textContent = '\uD83E\uDDFE Klaim';
        sb.setAttribute('onclick', "setTipe('klaim')");
        seg.appendChild(sb);
      }
    }
    var first = document.querySelector('button[onclick="openEntryModal()"]');
    if (first && !first.__one) {
      first.__one = true;
      first.textContent = '+ Tambah';
      first.onclick = function () { showAddChooser(); };
    }
    if (!$('tarifWrap') && $('calcBox')) {
      var w = document.createElement('div');
      w.id = 'tarifWrap';
      w.innerHTML = '<label>Tarif allowance per malam</label>' +
        '<select id="tarifSel"></select>' +
        '<input type="number" id="tarifCustom" placeholder="Rp per malam" style="display:none;margin-top:6px">';
      $('calcBox').parentNode.insertBefore(w, $('calcBox'));
      $('tarifSel').addEventListener('change', applyTarif);
      $('tarifCustom').addEventListener('input', applyTarif);
    }
    if (!$('ttdWrap') && $('metaJabatan')) {
      var row = $('metaJabatan').closest('.row') || $('metaJabatan').parentNode;
      var tw = document.createElement('div');
      tw.id = 'ttdWrap';
      tw.style.marginTop = '10px';
      tw.innerHTML = '<label>Tanda tangan (otomatis di Excel, bagian "Dibuat oleh")</label>' +
        '<div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">' +
        '<img id="ttdPrev" alt="" style="height:60px;display:none;border:1px dashed #cbd5e1;border-radius:6px;padding:2px;background:#fff">' +
        '<button type="button" class="btn sec sm" id="ttdPick">Pilih foto tanda tangan</button>' +
        '<button type="button" class="btn err sec sm" id="ttdDel" style="display:none">Hapus</button>' +
        '<input type="file" id="ttdFile" accept="image/*" style="display:none"></div>' +
        '<div class="help">Foto tanda tangan di kertas putih. Latar putih dihapus otomatis. Tersimpan di HP ini saja.</div>';
      row.parentNode.insertBefore(tw, row.nextSibling);
      $('ttdPick').onclick = function () { $('ttdFile').click(); };
      $('ttdDel').onclick = function () { delete state.meta.ttd; delete state.meta.ttdW; delete state.meta.ttdH; scheduleSave(); showTtd(); toast('Tanda tangan dihapus', 'ok'); };
      $('ttdFile').onchange = function (ev) {
        var f = ev.target.files[0]; ev.target.value = '';
        if (f) processTtd(f);
      };
    }
    showTtd();
    guardSave();
    if (!$('sKlaim') && $('sSelisih') && $('sSelisih').parentNode) {
      var grid = $('sSelisih').parentNode;
      var d = document.createElement('div');
      d.id = 'sKlaim';
      grid.parentNode.insertBefore(d, grid.nextSibling);
    }
  }

  function applyLabels(klaim) {
    var secs = document.querySelectorAll('#entryModal .section-title');
    var pairs = [
      [document.querySelector('#entryModal .modal > label'), 'Jenis Entry'],
      [$('tMulai') && $('tMulai').previousElementSibling, 'Tanggal Nota *'],
      [$('tNama') && $('tNama').previousElementSibling, 'Keterangan klaim (opsional)'],
      [$('tNama') && $('tNama').nextElementSibling, 'Tampil di kartu. Di Excel dipakai kalau kolom Keterangan kosong.'],
      [secs[0], 'Rincian Klaim'],
      [secs[1], 'Keterangan (tempat / keperluan)'],
      [document.querySelector('button[onclick="addBiaya()"]'), '+ Tambah rincian (obat, parkir, konsumsi, dll.)'],
      [document.querySelector('button[onclick="addTujuan()"]'), '+ Tambah Tempat / Keperluan']
    ];
    pairs.forEach(function (p) {
      var el = p[0];
      if (!el) return;
      if (el.dataset.o === undefined) el.dataset.o = el.textContent;
      el.textContent = klaim ? p[1] : el.dataset.o;
    });
  }

  /* ---------- modal ---------- */
  var baseSetTipeUI = window.setTipeUI;
  window.setTipeUI = function (t) {
    baseSetTipeUI(t);
    build();
    var sk = $('segKlaim');
    if (sk) sk.classList.toggle('on', t === 'klaim');
    applyLabels(t === 'klaim');
  };

  var baseUpd = window.updateAllowance;
  window.updateAllowance = function () {
    baseUpd();
    if (!isKlaim(editingEntry)) return;
    var cb = $('calcBox');
    if (cb) cb.innerHTML = 'Total klaim: <b>Rp ' + rp(entryTotal(editingEntry)) + '</b> \u2022 tanpa allowance';
  };

  var baseOpen = window.openEntryModal;
  window.openEntryModal = function (id) {
    var preset = presetKlaim;
    presetKlaim = false;
    baseOpen.apply(this, arguments);
    if (!id && preset && editingEntry) {
      editingEntry.tipe = 'klaim';
      editingEntry.tanggalSelesai = editingEntry.tanggalMulai;
      editingEntry.biayaLain = [{ nama: '', jumlah: 0 }];
      $('tSelesai').value = editingEntry.tanggalSelesai;
      setTipeUI('klaim');
      renderModalLists();
      updateAllowance();
    }
    if (isKlaim(editingEntry)) $('modalTitle').textContent = id ? 'Edit Klaim' : 'Tambah Klaim';
  };

  $('tMulai').addEventListener('change', function (ev) {
    if (!isKlaim(editingEntry)) return;
    editingEntry.tanggalSelesai = ev.target.value;
    $('tSelesai').value = ev.target.value;
    updateAllowance();
  });

  // Validasi dipasang di tombol Simpan (fase capture), jadi tetap jalan
  // walau skrip lain (mis. periode-bebas.js) mengganti fungsi saveEntry.
  function guardSave() {
    var btn = document.querySelector('button[onclick="saveEntry()"]');
    if (!btn || btn.__klaimGuard) return;
    btn.__klaimGuard = true;
    btn.addEventListener('click', function (ev) {
      if (!isKlaim(editingEntry)) return;
      var items = (editingEntry.biayaLain || []).filter(function (b) { return b.nama || b.jumlah; });
      var jml = items.reduce(function (s, b) { return s + (+b.jumlah || 0); }, 0);
      if (!items.length || !(jml > 0)) {
        toast(!items.length ? 'Isi minimal satu rincian klaim' : 'Jumlah klaim belum diisi', 'err');
        ev.stopImmediatePropagation();
        ev.preventDefault();
        return;
      }
      $('tSelesai').value = $('tMulai').value;
    }, true);
  }

  /* ---------- daftar & ringkasan ---------- */
  var baseList = window.renderEntryList;
  window.renderEntryList = function (ents) {
    baseList(ents);
    (ents || []).forEach(function (e) {
      if (!isKlaim(e)) return;
      var el = $('entry-' + e.id);
      if (!el) return;
      el.classList.add('klaim');
      var pill = el.querySelector('.entry-hdr .date .pill');
      if (pill) { pill.className = 'pill klaim-pill'; pill.textContent = 'Klaim'; }
      var body = el.querySelector('.entry-body');
      var row = body && body.firstElementChild;
      if (row && /^\s*Allowance/.test(row.textContent)) row.remove();
    });
  };

  var baseRenderAll = window.renderAll;
  window.renderAll = function () {
    syncPengajuan();
    baseRenderAll.apply(this, arguments);
    build();
    oneDownloadButton();
    renderRencana();
    var ents = getEntriesForMonth(currentMonth);
    var kl = ents.filter(isKlaim);
    var real = ents.filter(function (e) { return !isKlaim(e); }).reduce(function (s, e) { return s + entryTotal(e); }, 0);
    var kt = kl.reduce(function (s, e) { return s + entryTotal(e); }, 0);
    var peng = +(state.pengajuanPerBulan[currentMonth] || 0), sel = peng - real;
    $('sRealisasi').textContent = rp(real);
    var s = $('sSelisih');
    s.querySelector('.v').textContent = rp(sel);
    s.querySelector('.k').textContent = sel >= 0 ? 'Kelebihan' : 'Kurang';
    s.className = 'stat ' + (sel >= 0 ? 'pos' : 'neg');
    var k = $('sKlaim');
    if (k) {
      if (kl.length) { k.style.display = 'block'; k.textContent = '\uD83E\uDDFE Klaim reimburse (' + kl.length + '): Rp ' + rp(kt) + ' \u2014 terpisah dari Realisasi & Selisih'; }
      else k.style.display = 'none';
    }
  };


  /* ---------- lingkaran huruf a/b/c & tanda tangan di Excel ---------- */
  var circleCache = {};
  // Gambar selebar sel (kolom A) setinggi baris, lingkarannya di tengah. Dipasang dengan
  // jangkar sel utuh (tanpa selisih pecahan), jadi posisinya sama di semua aplikasi Excel.
  function circleImage(colChars) {
    if (circleCache[colChars]) return circleCache[colChars];
    var S = 8, wpx = Math.round(colChars * 7 + 5), hpx = 20;
    var c = document.createElement('canvas');
    c.width = wpx * S; c.height = hpx * S;
    var g = c.getContext('2d');
    g.strokeStyle = '#000'; g.lineWidth = 1.4 * S;
    g.beginPath(); g.ellipse(c.width / 2, c.height / 2, 11 * S, 8.4 * S, 0, 0, Math.PI * 2); g.stroke();
    return (circleCache[colChars] = c.toDataURL('image/png'));
  }
  // huruf = ['a'] / ['b'] / ['b','c']; baris a/b/c berada di baris 2,3,4
  function addCircles(wb, ws, letters, colChars) {
    var id = wb.addImage({ base64: circleImage(colChars), extension: 'png' });
    [2, 3, 4].forEach(function (r) { ws.getRow(r).height = 15; });
    letters.forEach(function (l) {
      var row = 2 + 'abc'.indexOf(l);
      ws.addImage(id, { tl: { col: 0, row: row - 1 }, br: { col: 1, row: row }, editAs: 'twoCell' });
    });
  }
  function addSignature(wb, ws, dibuatRow) {
    var t = state.meta && state.meta.ttd;
    if (!t) {
      setTimeout(function () { toast('Tanda tangan belum diisi. Buka Pengaturan, lalu Pilih foto tanda tangan.', 'err'); }, 1800);
      return;
    }
    var id = wb.addImage({ base64: t, extension: 'png' });
    var h = 84, w = Math.round(h * (state.meta.ttdW || 166) / (state.meta.ttdH || 220));
    ws.addImage(id, { tl: { col: 0.12, row: dibuatRow + 0.15 }, ext: { width: w, height: h }, editAs: 'oneCell' });
  }

  /* ---------- Excel: format sama, klaim ikut tabel ---------- */
  async function buildExcel(mode) {
    if (mode === 'klaim') return buildKlaimExcel();
    
    try {
      const mk = mode === 'pengajuan' ? pengMk : currentMonth;
      const all = mode === 'pengajuan' ? rencanaFor(mk) : getEntriesForMonth(mk);
      const ents = mode === 'klaim' ? all.filter(isKlaim)
        : mode === 'pengajuan' ? all : mode === 'perjalanan' ? all.filter(function (e) { return !isKlaim(e); }) : all;
      if (ents.length === 0) { toast(mode === 'pengajuan' ? 'Belum ada rencana untuk ' + monthLabelID(mk) : 'Tidak ada entry untuk pilihan ini', 'err'); return; }
      toast('Membuat Excel...', 'ok');

      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Permohonan', { views: [{ showGridLines: false }] });

      ws.getColumn(1).width = 22;
      ws.getColumn(2).width = 36;
      ws.getColumn(3).width = 12;
      ws.getColumn(4).width = 50;

      const thin = { style: 'thin', color: { argb: 'FF000000' } };
      const allB = { top: thin, left: thin, bottom: thin, right: thin };

      function styleCell(addr, opts) {
        const c = ws.getCell(addr);
        if (opts.value !== undefined) c.value = opts.value;
        const font = { name: 'Calibri', size: opts.size || 11 };
        if (opts.bold) font.bold = true;
        if (opts.color) font.color = { argb: opts.color };
        c.font = font;
        const align = { vertical: 'middle' };
        if (opts.center) align.horizontal = 'center';
        else if (opts.right) align.horizontal = 'right';
        else if (opts.left) align.horizontal = 'left';
        if (opts.wrap) align.wrapText = true;
        c.alignment = align;
        if (opts.border) c.border = allB;
        if (opts.numFmt) c.numFmt = opts.numFmt;
        return c;
      }
      function bordEmpty(row, cols = [1, 2, 3, 4]) {
        cols.forEach(col => {
          const addr = ws.getRow(row).getCell(col).address;
          ws.getCell(addr).border = allB;
        });
      }

      let r = 1;

      ws.mergeCells(`A${r}:D${r}`);
      styleCell(`A${r}`, { value: 'PERMOHONAN PEMBAYARAN', bold: true, center: true, size: 11 });
      ws.getRow(r).height = 22;
      r++;

      const opts = [
        ['a', 'Pengajuan DANA ADVANCE'],
        ['b', 'Penyelesaian dana ADVANCE yang diterima'],
        ['c', 'REIMBURSE ( klaim ) Lampirkan BON Asli']
      ];
      opts.forEach(([letter, text]) => {
        styleCell(`A${r}`, { value: letter, center: true, border: true });
        styleCell(`B${r}`, { value: text, left: true, border: true });
        styleCell(`C${r}`, { border: true });
        styleCell(`D${r}`, { border: true });
        try { ws.mergeCells(`C${r}:D${r}`); } catch (e) { console.warn('merge failed:', e); }
        r++;
      });

      addCircles(wb, ws, mode === 'pengajuan' ? ['a'] : (ents.some(isKlaim) ? (ents.some(function (e) { return !isKlaim(e); }) ? ['b', 'c'] : ['c']) : ['b']), 22);
      styleCell(`A${r}`, { value: 'Tanggal', bold: true, center: true, border: true });
      styleCell(`B${r}`, { value: 'Untuk Pembiayaan', bold: true, center: true, border: true });
      styleCell(`C${r}`, { value: 'Jumlah', bold: true, center: true, border: true });
      styleCell(`D${r}`, { value: 'Keterangan', bold: true, center: true, border: true });
      ws.getRow(r).height = 18;
      r++;

      ents.forEach(e => {
        bordEmpty(r);
        r++;

        const itemRows = [];
        if (!isKlaim(e)) {
          const allowanceLabel = `Allowance ${e.namaTrip || (e.tujuan?.[0]?.tempat?.replace(/^RS[ID]?\s+/, '') || '')}`.trim();
          itemRows.push({ item: allowanceLabel, jumlah: getAllowance(e) });
        }
        (e.biayaLain || []).forEach(b => itemRows.push({ item: b.nama, jumlah: +b.jumlah || 0 }));

        const ketRows = [];
        (e.tujuan || []).forEach(t => {
          if (t.tempat) ketRows.push({ text: t.tempat, bold: true });
          (t.aktivitas || []).forEach(a => { if (a) ketRows.push({ text: a, bold: false }); });
        });
        if (isKlaim(e) && !ketRows.length && e.namaTrip) ketRows.push({ text: e.namaTrip, bold: true });

        const dateLabel = formatDateExcel(e);
        const durLabel = formatDurasi(e);
        const maxR = Math.max(itemRows.length, ketRows.length, 1);

        for (let i = 0; i < maxR; i++) {
          const tgl = i === 0 ? dateLabel : (i === 1 ? durLabel : '');
          const it = itemRows[i] || { item: '', jumlah: '' };
          const ket = ketRows[i] || { text: '', bold: false };

          styleCell(`A${r}`, { value: tgl, center: true, border: true });
          styleCell(`B${r}`, { value: it.item, left: true, border: true });
          if (it.jumlah === '') {
            styleCell(`C${r}`, { border: true });
          } else {
            styleCell(`C${r}`, { value: +it.jumlah || 0, right: true, border: true, numFmt: '#,##0' });
          }
          styleCell(`D${r}`, { value: ket.text, left: true, bold: ket.bold, border: true, wrap: true });
          r++;
        }
      });

      bordEmpty(r);
      r++;

      // Total tabel = perjalanan + klaim. Realisasi/Kelebihan hanya perjalanan (advance).
      const total = ents.reduce((s, e) => s + entryTotal(e), 0);
      const klaimTotal = ents.filter(isKlaim).reduce((s, e) => s + entryTotal(e), 0);
      const realisasi = total - klaimTotal;
      styleCell(`A${r}`, { border: true });
      styleCell(`B${r}`, { value: 'Total', bold: true, center: true, border: true });
      styleCell(`C${r}`, { value: total, bold: true, right: true, border: true, numFmt: '#,##0' });
      styleCell(`D${r}`, { border: true });
      r++;

      bordEmpty(r);
      r++;

      r++;

      if (mode === 'semua' || mode === 'perjalanan') {
        const peng = +(state.pengajuanPerBulan[currentMonth] || 0);
        styleCell(`A${r}`, { value: 'Pengajuan', left: true });
        styleCell(`C${r}`, { value: peng, right: true, numFmt: '#,##0' });
        r++;
        styleCell(`A${r}`, { value: 'Realisasi', left: true });
        styleCell(`C${r}`, { value: realisasi, right: true, numFmt: '#,##0' });
        r++;
        if (klaimTotal > 0) {
          styleCell(`A${r}`, { value: 'Klaim (reimburse)', left: true });
          styleCell(`C${r}`, { value: klaimTotal, right: true, numFmt: '#,##0' });
          r++;
        }
        const sel = peng - realisasi;
        styleCell(`A${r}`, { value: sel >= 0 ? 'Kelebihan' : 'Kurang', left: true });
        styleCell(`C${r}`, { value: sel, bold: true, color: 'FFFF0000', right: true, numFmt: '#,##0' });
        r++;

      }
      r += 2;

      styleCell(`A${r}`, { value: 'Dibuat oleh,', left: true });
      styleCell(`C${r}`, { value: 'Mengetahui,', left: true });
      styleCell(`D${r}`, { value: 'Menyetujui,', left: true });
      addSignature(wb, ws, r);
      r += 5;

      styleCell(`A${r}`, { value: `(${state.meta.nama || '.................'})`, left: true });
      styleCell(`B${r}`, { value: '(.......................)', left: true });
      styleCell(`C${r}`, { value: '(.................)', left: true });
      styleCell(`D${r}`, { value: '(.................)', left: true });
      r += 2;

      styleCell(`A${r}`, { value: 'Allowance untuk perjalanan up Country', left: true });
      r += 2;
      const footer = [
        ['Perjalanan tidak menginap', 'Rp. 125.000/hari'],
        ['Perjalanan menginap utk Sales & Teknisi', 'Rp. 300.000/hari'],
        ['Perjalanan menginap utk Supervisor', 'Rp. 350.000/hari'],
        ['Perjalanan menginap utk Asisten Manager', 'Rp. 400.000/hari'],
        ['Perjalanan menginap utk Manager', 'Rp. 500.000/hari']
      ];
      footer.forEach(([a, c]) => {
        styleCell(`A${r}`, { value: a, left: true });
        styleCell(`C${r}`, { value: c, left: true });
        r++;
      });
      r++;
      styleCell(`A${r}`, { value: 'Allowance perjalanan tidak termasuk biaya tiket pesawat dan kendaraan umum (dan taxi dalam kota)', left: true });
      r++;
      styleCell(`A${r}`, { value: 'Pengajuan untuk allowance ini harap dikirimkan ke Keuangan 2 (dua) hari sebelum keberangkatan', left: true });

      ws.pageSetup = {
        paperSize: 9,
        orientation: 'landscape',
        fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 }
      };

      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const awal = mode === 'pengajuan' ? 'Pengajuan' : mode === 'klaim' ? 'Klaim' : 'Penyelesaian';
      downloadBlob(blob, `${awal}_${monthLabelID(mk).replace(/\s+/g, '_')}.xlsx`);
      toast('Excel di-download', 'ok');
    } catch (err) {
      console.error('exportExcel error:', err);
      toast('Excel error: ' + err.message, 'err');
    }
  }


  /* ---------- Excel KLAIM: file terpisah, format form Permohonan Pembayaran ---------- */
  var BLN3 = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  async function buildKlaimExcel() { return buildFormExcel('klaim'); }
  async function buildPengajuanExcel() { return buildExcel('pengajuan'); }
  async function buildFormExcel(kind) {
    var peng = kind === 'pengajuan';
    try {
      var ents = getEntriesForMonth(currentMonth).filter(function (e) { return peng ? !isKlaim(e) : isKlaim(e); })
        .sort(function (a, b) { return String(a.tanggalMulai).localeCompare(String(b.tanggalMulai)); });
      if (!ents.length) { toast(peng ? 'Belum ada perjalanan bulan ini' : 'Belum ada klaim bulan ini', 'err'); return; }
      toast(peng ? 'Membuat Excel pengajuan...' : 'Membuat Excel klaim...', 'ok');

      var wb = new ExcelJS.Workbook();
      var ws = wb.addWorksheet('Permohonan', { views: [{ showGridLines: false }] });
      [18, 36, 14, 50].forEach(function (w, i) { ws.getColumn(i + 1).width = w; });

      var thin = { style: 'thin', color: { argb: 'FF000000' } };
      var box = { top: thin, left: thin, bottom: thin, right: thin };
      function put(addr, o) {
        var c = ws.getCell(addr);
        if (o.value !== undefined) c.value = o.value;
        c.font = { name: 'Calibri', size: 11, bold: !!o.bold };
        var al = { vertical: o.top ? 'top' : 'middle', horizontal: o.center ? 'center' : o.right ? 'right' : 'left' };
        if (o.wrap) al.wrapText = true;
        c.alignment = al;
        if (o.border) c.border = o.border === true ? box : o.border;
        if (o.numFmt) c.numFmt = o.numFmt;
        return c;
      }
      function emptyRow(r) { [1, 2, 3, 4].forEach(function (c) { ws.getCell(r, c).border = box; }); }

      var r = 1;
      // kotak judul + pilihan a/b/c (garis luar saja)
      ws.mergeCells('A1:D1');
      put('A1', { value: 'PERMOHONAN PEMBAYARAN', bold: true, center: true });
      ws.getRow(1).height = 22;
      [['a', 'Pengajuan DANA ADVANCE'], ['b', 'Penyelesaian dana ADVANCE yang diterima'], ['c', 'REIMBURSE ( klaim ) Lampirkan BON Asli']]
        .forEach(function (o, i) {
          var row = 2 + i;
          put('A' + row, { value: o[0], center: true });
          ws.mergeCells('B' + row + ':D' + row);
          put('B' + row, { value: o[1] });
        });
      ws.getRow(5).height = 14;
      for (var rr = 1; rr <= 5; rr++) {
        var top = rr === 1 ? thin : undefined, bot = rr === 5 ? thin : undefined;
        ws.getCell(rr, 1).border = { left: thin, top: top, bottom: bot };
        ws.getCell(rr, 2).border = { top: top, bottom: bot };
        ws.getCell(rr, 3).border = { top: top, bottom: bot };
        ws.getCell(rr, 4).border = { right: thin, top: top, bottom: bot };
      }
      addCircles(wb, ws, [peng ? 'a' : 'c'], 18);
      r = 6;

      ['Tanggal', 'Untuk Pembiayaan', 'Jumlah', 'Keterangan'].forEach(function (t, i) {
        put(ws.getRow(r).getCell(i + 1).address, { value: t, bold: false, center: true, border: true });
      });
      ws.getRow(r).height = 18;
      r++;
      emptyRow(r); r++;

      var total = 0;
      ents.forEach(function (e) {
        var items = (e.biayaLain || []).filter(function (b) { return b.nama || b.jumlah; })
          .map(function (b) { return { nama: b.nama || '', jml: +b.jumlah || 0 }; });
        if (peng) {
          var lbl = ('Allowance ' + (e.namaTrip || ((e.tujuan && e.tujuan[0] && e.tujuan[0].tempat) || '').replace(/^RS[ID]?\s+/, ''))).trim();
          items.unshift({ nama: lbl, jml: +getAllowance(e) || 0 });
        }
        if (!items.length) items = [{ nama: '', jml: 0 }];
        // keterangan: tempat + keperluan jadi satu kalimat; kalau kosong pakai keterangan klaim
        var ket = [];
        (e.tujuan || []).forEach(function (t) {
          var line = [t.tempat].concat((t.aktivitas || []).filter(Boolean)).filter(Boolean).join(' ');
          if (line) ket.push(line);
        });
        var ketText = ket.length ? ket.join('\n') : (e.namaTrip || '');

        var m = String(e.tanggalMulai || '').split('-').map(Number);
        var tgl = m.length === 3 && m[0] ? new Date(Date.UTC(m[0], m[1] - 1, m[2])) : '';
        if (peng) tgl = formatDateExcel(e) + (formatDurasi(e) ? '\n' + formatDurasi(e) : '');
        var r0 = r, n = items.length;
        items.forEach(function (it, i) {
          put('B' + r, { value: it.nama, border: true, top: n > 1 });
          put('C' + r, { value: it.jml, right: true, border: true, numFmt: '#,##0' });
          put('A' + r, { border: true });
          put('D' + r, { border: true });
          total += it.jml;
          r++;
        });
        var rEnd = r - 1;
        if (n > 1) { ws.mergeCells('A' + r0 + ':A' + rEnd); ws.mergeCells('D' + r0 + ':D' + rEnd); }
        put('A' + r0, { value: tgl, center: true, border: true, numFmt: 'd-mmm-yy', top: n > 1, wrap: peng });
        put('D' + r0, { value: ketText, border: true, wrap: true, top: true });
        // tinggi baris agar keterangan yang panjang tidak terpotong
        var lines = ketText.split('\n').reduce(function (s, l) { return s + Math.max(1, Math.ceil(l.length / 48)); }, 0);
        if (peng && tgl) lines = Math.max(lines, 2);
        var need = lines * 15, have = n * 15;
        if (need > have) ws.getRow(rEnd).height = need - (n - 1) * 15;
      });

      emptyRow(r); r++;
      put('A' + r, { border: true });
      put('B' + r, { value: 'Total', bold: true, center: true, border: true });
      put('C' + r, { value: total, bold: true, right: true, border: true, numFmt: '#,##0' });
      put('D' + r, { border: true });
      r++;
      emptyRow(r); r += 3;

      put('A' + r, { value: 'Dibuat oleh,' });
      put('C' + r, { value: 'Mengetahui,' });
      put('D' + r, { value: 'Menyetujui,' });
      addSignature(wb, ws, r);
      r += 5;
      var nm = (state.meta && state.meta.nama) || '............';
      put('A' + r, { value: '(' + nm + ')' });
      put('B' + r, { value: '(.......................)' });
      put('C' + r, { value: '(....................)' });
      put('D' + r, { value: '(......................)' });
      if (peng) {
        r += 2;
        put('A' + r, { value: 'Allowance untuk perjalanan up Country' }); r += 2;
        [['Perjalanan tidak menginap', 'Rp. 125.000/hari'], ['Perjalanan menginap utk Sales & Teknisi', 'Rp. 300.000/hari'],
          ['Perjalanan menginap utk Supervisor', 'Rp. 350.000/hari'], ['Perjalanan menginap utk Asisten Manager', 'Rp. 400.000/hari'],
          ['Perjalanan menginap utk Manager', 'Rp. 500.000/hari']].forEach(function (f) {
          put('A' + r, { value: f[0] }); put('C' + r, { value: f[1] }); r++;
        });
        r++;
        put('A' + r, { value: 'Allowance perjalanan tidak termasuk biaya tiket pesawat dan kendaraan umum (dan taxi dalam kota)' }); r++;
        put('A' + r, { value: 'Pengajuan untuk allowance ini harap dikirimkan ke Keuangan 2 (dua) hari sebelum keberangkatan' });
      }

      ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 } };

      var buf = await wb.xlsx.writeBuffer();
      var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      downloadBlob(blob, (peng ? 'Pengajuan_' : 'Klaim_') + monthLabelID(currentMonth).replace(/\s+/g, '_') + '.xlsx');
      toast(peng ? 'Excel pengajuan di-download' : 'Excel klaim di-download', 'ok');
    } catch (err) {
      console.error('klaim excel error:', err);
      toast('Excel error: ' + err.message, 'err');
    }
  }
  window.exportKlaimExcel = buildKlaimExcel;
  window.exportPengajuanExcel = buildPengajuanExcel;

  /* pilihan isi Excel: muncul hanya kalau bulan itu punya perjalanan DAN klaim */
  function showExcelPicker(np, nk) {
    var bg = $('excelPick');
    if (!bg) {
      bg = document.createElement('div');
      bg.id = 'excelPick';
      bg.className = 'modal-bg';
      bg.addEventListener('click', function (ev) { if (ev.target === bg) bg.classList.remove('show'); });
      document.body.appendChild(bg);
    }
    var ents = getEntriesForMonth(currentMonth);
    var tp = ents.filter(function (e) { return !isKlaim(e); }).reduce(function (a, e) { return a + entryTotal(e); }, 0);
    var tk = ents.filter(isKlaim).reduce(function (a, e) { return a + entryTotal(e); }, 0);
    bg.innerHTML =
      '<div class="modal"><div class="mh"><h3>Excel: isinya apa saja?</h3><button class="x" id="xlsX">\u00d7</button></div>' +
      '<div style="display:grid;gap:8px">' +
      (nk ? '<button class="btn sec" data-m="semua" style="justify-content:space-between"><span>Semua</span><span>' + (np + nk) + ' entry \u2022 Rp ' + rp(tp + tk) + '</span></button>' : '') +
      '<button class="btn sec" data-m="perjalanan" style="justify-content:space-between"><span>Perjalanan saja</span><span>' + np + ' entry \u2022 Rp ' + rp(tp) + '</span></button>' +
      (nk ? '<button class="btn" data-m="klaim" style="background:#7c3aed;justify-content:space-between"><span>Klaim saja</span><span>' + nk + ' entry \u2022 Rp ' + rp(tk) + '</span></button>' : '') +
      '</div></div>';
    bg.querySelector('#xlsX').onclick = function () { bg.classList.remove('show'); };
    bg.querySelectorAll('[data-m]').forEach(function (b) {
      b.onclick = function () { bg.classList.remove('show'); buildExcel(b.getAttribute('data-m')); };
    });
    bg.classList.add('show');
  }

  window.exportExcel = function () {
    var all = getEntriesForMonth(currentMonth);
    if (!all.length) { toast('Tidak ada entry bulan ini', 'err'); return; }
    var nk = all.filter(isKlaim).length, np = all.length - nk;
    if (nk && np) { showExcelPicker(np, nk); return; }
    return buildExcel(nk && !np ? 'klaim' : 'semua');
  };


  /* ---------- Word NOTA: nota klaim terpisah dari nota perjalanan (penyelesaian) ---------- */
  var baseDocx = window.exportDocx;
  async function docxFor(kind) {
    var baseGet = window.getEntriesForMonth, baseLbl = window.monthLabelID;
    window.getEntriesForMonth = function () {
      return baseGet.apply(this, arguments).filter(function (e) { return kind === 'klaim' ? isKlaim(e) : !isKlaim(e); });
    };
    if (kind === 'klaim') window.monthLabelID = function () { return 'Klaim ' + baseLbl.apply(this, arguments); };
    try { return await baseDocx(); }
    finally { window.getEntriesForMonth = baseGet; window.monthLabelID = baseLbl; }
  }
  function fotoCount(list) { return list.reduce(function (a, e) { return a + ((e.photos && e.photos.length) || 0); }, 0); }
  window.exportDocx = function () {
    var all = getEntriesForMonth(currentMonth);
    var nk = fotoCount(all.filter(isKlaim)), np = fotoCount(all.filter(function (e) { return !isKlaim(e); }));
    if (nk && np) { showNotaPicker(np, nk); return; }
    return docxFor(nk && !np ? 'klaim' : 'perjalanan');
  };
  function showNotaPicker(np, nk) {
    var bg = $('notaPick');
    if (!bg) {
      bg = document.createElement('div');
      bg.id = 'notaPick';
      bg.className = 'modal-bg';
      bg.addEventListener('click', function (ev) { if (ev.target === bg) bg.classList.remove('show'); });
      document.body.appendChild(bg);
    }
    bg.innerHTML =
      '<div class="modal"><div class="mh"><h3>Word nota: yang mana?</h3><button class="x" id="notaX">×</button></div>' +
      '<div class="help" style="margin-bottom:8px">Nota perjalanan dan nota klaim dibuat sebagai dua file terpisah.</div>' +
      '<div style="display:grid;gap:8px">' +
      '<button class="btn sec" data-k="perjalanan" style="justify-content:space-between"><span>Nota perjalanan (penyelesaian)</span><span>' + np + ' foto</span></button>' +
      '<button class="btn" data-k="klaim" style="background:#7c3aed;justify-content:space-between"><span>Nota klaim</span><span>' + nk + ' foto</span></button>' +
      '</div></div>';
    bg.querySelector('#notaX').onclick = function () { bg.classList.remove('show'); };
    bg.querySelectorAll('[data-k]').forEach(function (b) {
      b.onclick = function () { bg.classList.remove('show'); docxFor(b.getAttribute('data-k')); };
    });
    bg.classList.add('show');
  }


  /* ---------- tarif allowance per malam bisa diubah per perjalanan ---------- */
  function jabRate() { return +(state.meta && state.meta.jabatanAllowance) || 300000; }
  function fillTarif() {
    var sel = $('tarifSel'), cu = $('tarifCustom');
    if (!sel || !editingEntry) return;
    var jab = jabRate(), cur = +editingEntry.tarifMalam || 0;
    var opts = [['', 'Sesuai jabatan (Rp ' + rp(jab) + ')'], ['125000', 'Rp 125.000 (sama seperti pulang hari)']];
    if (jab !== 300000) opts.push(['300000', 'Rp 300.000']);
    opts.push(['custom', 'Nominal lain…']);
    sel.innerHTML = opts.map(function (o) { return '<option value="' + o[0] + '">' + o[1] + '</option>'; }).join('');
    var known = opts.some(function (o) { return o[0] === String(cur); });
    sel.value = !cur ? '' : known ? String(cur) : 'custom';
    cu.style.display = sel.value === 'custom' ? '' : 'none';
    cu.value = sel.value === 'custom' ? cur : '';
  }
  function applyTarif() {
    if (!editingEntry) return;
    var sel = $('tarifSel'), cu = $('tarifCustom');
    cu.style.display = sel.value === 'custom' ? '' : 'none';
    var v = sel.value === 'custom' ? (+cu.value || 0) : (+sel.value || 0);
    if (v > 0) editingEntry.tarifMalam = v; else delete editingEntry.tarifMalam;
    updateAllowance();
  }
  var baseSetTipeUI2 = window.setTipeUI;
  window.setTipeUI = function (t) {
    baseSetTipeUI2(t);
    var w = $('tarifWrap');
    if (w) w.style.display = t === 'menginap' ? '' : 'none';
    if (t === 'menginap') fillTarif();
  };
  var baseUpd2 = window.updateAllowance;
  window.updateAllowance = function () {
    baseUpd2();
    if (!editingEntry || editingEntry.tipe !== 'menginap' || !(+editingEntry.tarifMalam > 0)) return;
    var cb = $('calcBox');
    if (cb) cb.innerHTML = 'Allowance: <b>Rp ' + rp(getAllowance(editingEntry)) + '</b> (' + getMalam(editingEntry) +
      ' malam × Rp ' + rp(+editingEntry.tarifMalam) + ') • Total entry: <b>Rp ' + rp(entryTotal(editingEntry)) + '</b>';
  };
  var baseOpen2 = window.openEntryModal;
  window.openEntryModal = function () {
    baseOpen2.apply(this, arguments);
    if (editingEntry && editingEntry.tipe === 'menginap') fillTarif();
  };


  /* ---------- tanda tangan: foto -> PNG transparan ---------- */
  function showTtd() {
    var img = $('ttdPrev'), del = $('ttdDel');
    if (!img) return;
    var t = state.meta && state.meta.ttd;
    img.style.display = t ? '' : 'none';
    if (t) img.src = t;
    if (del) del.style.display = t ? '' : 'none';
  }
  function processTtd(file) {
    var url = URL.createObjectURL(file), im = new Image();
    im.onload = function () {
      try {
        var sc = Math.min(1, 700 / Math.max(im.width, im.height));
        var w = Math.max(1, Math.round(im.width * sc)), h = Math.max(1, Math.round(im.height * sc));
        var c = document.createElement('canvas'); c.width = w; c.height = h;
        var g = c.getContext('2d'); g.drawImage(im, 0, 0, w, h);
        var d = g.getImageData(0, 0, w, h), px = d.data, n = w * h, lum = new Float32Array(n), hasA = false;
        for (var i = 0; i < n; i++) { lum[i] = 0.299 * px[i * 4] + 0.587 * px[i * 4 + 1] + 0.114 * px[i * 4 + 2]; if (px[i * 4 + 3] < 250) hasA = true; }
        var sorted = Array.prototype.slice.call(lum).sort(function (a, b) { return a - b; });
        var bg = sorted[Math.floor(n * 0.9)] || 255;
        var minX = w, minY = h, maxX = -1, maxY = -1;
        for (var y = 0; y < h; y++) for (var x = 0; x < w; x++) {
          var k = y * w + x, a;
          if (hasA) a = px[k * 4 + 3];
          else a = Math.max(0, Math.min(255, Math.round((bg - lum[k]) / (bg * 0.55) * 255)));
          if (a < 40) a = 0;
          px[k * 4] = 0; px[k * 4 + 1] = 0; px[k * 4 + 2] = 40; px[k * 4 + 3] = a;
          if (a > 0) { if (x < minX) minX = x; if (x > maxX) maxX = x; if (y < minY) minY = y; if (y > maxY) maxY = y; }
        }
        if (maxX < 0) { toast('Tanda tangan tidak terdeteksi. Pakai foto di kertas putih.', 'err'); return; }
        g.putImageData(d, 0, 0);
        var cw = maxX - minX + 1, ch = maxY - minY + 1, r2 = Math.min(1, 220 / ch);
        var o = document.createElement('canvas'); o.width = Math.max(1, Math.round(cw * r2)); o.height = Math.max(1, Math.round(ch * r2));
        o.getContext('2d').drawImage(c, minX, minY, cw, ch, 0, 0, o.width, o.height);
        state.meta.ttd = o.toDataURL('image/png'); state.meta.ttdW = o.width; state.meta.ttdH = o.height;
        scheduleSave(); showTtd(); toast('Tanda tangan tersimpan', 'ok');
      } catch (e) { toast('Gagal memproses foto', 'err'); }
      URL.revokeObjectURL(url);
    };
    im.onerror = function () { URL.revokeObjectURL(url); toast('Foto tidak bisa dibuka', 'err'); };
    im.src = url;
  }


  /* ---------- Rencana Pengajuan (estimasi bulan depan, tanpa nota) ---------- */
  function buildRencana() {
    if ($('rencanaCard') || !$('entryList')) return;
    var card = document.createElement('div');
    card.className = 'card'; card.id = 'rencanaCard';
    card.innerHTML = '<details id="rencanaDet"><summary id="rencanaSum">Rencana Pengajuan</summary><div id="rencanaBody" style="margin-top:10px"></div></details>';
    $('entryList').parentNode.insertBefore(card, $('entryList'));
  }
  function monthOptions() {
    var set = {}; set[pengMk] = 1; set[nextMk(currentMonth)] = 1; set[nextMk(nextMk(currentMonth))] = 1;
    state.entries.forEach(function (e) { if (e.rencana) set[monthKey(e.tanggalMulai)] = 1; });
    return Object.keys(set).sort();
  }
  function renderRencana() {
    buildRencana();
    var body = $('rencanaBody'); if (!body) return;
    if (!pengMk || lastCur !== currentMonth) { pengMk = nextMk(currentMonth); lastCur = currentMonth; }
    var list = rencanaFor(pengMk);
    var tot = list.reduce(function (a, e) { return a + entryTotal(e); }, 0);
    $('rencanaSum').textContent = '📝 Rencana Pengajuan ' + monthLabelID(pengMk) + ' (' + list.length + ') • Rp ' + rp(tot);
    var h = '<div class="help" style="margin-bottom:8px">Estimasi kegiatan untuk diajukan ke kantor. Tanpa nota, dan tidak masuk Realisasi.</div>' +
      '<select id="pengMonth">' + monthOptions().map(function (m) { return '<option value="' + m + '"' + (m === pengMk ? ' selected' : '') + '>' + monthLabelID(m) + '</option>'; }).join('') + '</select>';
    if (!list.length) h += '<div class="help" style="margin:10px 0">Belum ada rencana. Tambah lewat tombol + Tambah.</div>';
    list.forEach(function (e) {
      var places = (e.tujuan || []).map(function (t) { return t.tempat; }).filter(Boolean).join(', ');
      var pill = e.tipe === 'harian' ? '<span class="pill">Pulang hari</span>' : '<span class="pill warn">' + getMalam(e) + ' malam</span>';
      var biaya = (e.biayaLain || []).map(function (b) { return '<div style="display:flex;justify-content:space-between;font-size:12px;padding:1px 0"><span>' + escape(b.nama) + '</span><span style="color:var(--muted)">Rp ' + rp(b.jumlah) + '</span></div>'; }).join('');
      h += '<div style="border:1px solid var(--line);border-radius:10px;padding:8px 10px;margin-top:8px">' +
        '<div style="display:flex;justify-content:space-between;gap:8px"><div><b>' + formatDateID(e) + '</b> ' + pill +
        '<div style="font-size:12px;color:var(--muted)">' + escape(e.namaTrip || places || '(tanpa nama)') + '</div></div>' +
        '<div style="font-weight:700;white-space:nowrap">Rp ' + rp(entryTotal(e)) + '</div></div>' +
        '<div style="display:flex;justify-content:space-between;font-size:12px;padding:3px 0 1px"><span>Allowance' + (e.tipe === 'menginap' ? ' (' + getMalam(e) + ' mlm)' : '') + '</span><span style="color:var(--muted)">Rp ' + rp(getAllowance(e)) + '</span></div>' +
        biaya +
        '<div style="margin-top:8px;display:flex;gap:6px;flex-wrap:wrap"><button class="btn sm" data-ed="' + e.id + '">✏️ Edit</button>' +
        '<button class="btn sec sm" data-real="' + e.id + '">Jadikan realisasi</button></div></div>';
    });
    body.innerHTML = h;
    $('pengMonth').onchange = function () { pengMk = this.value; lastCur = currentMonth; renderRencana(); };
    body.querySelectorAll('[data-ed]').forEach(function (b) { b.onclick = function () { openEntryModal(b.getAttribute('data-ed')); }; });
    body.querySelectorAll('[data-real]').forEach(function (b) {
      b.onclick = function () {
        var e = state.entries.find(function (x) { return x.id === b.getAttribute('data-real'); });
        if (!e || !confirm('Jadikan realisasi? Entry ini pindah ke daftar kegiatan (bisa ditambah foto nota).')) return;
        delete e.rencana; scheduleSave(); renderAll(); toast('Dipindah ke realisasi', 'ok');
      };
    });
  }
  function showFoto(on) {
    var g = $('photoGrid'); if (!g) return;
    var els = [g.previousElementSibling, g, $('photoInput'), g.nextElementSibling && g.nextElementSibling.nextElementSibling];
    els.forEach(function (el) { if (el) el.style.display = on ? '' : 'none'; });
    if ($('photoInput')) $('photoInput').style.display = 'none';
  }
  var baseOpen4 = window.openEntryModal;
  window.openEntryModal = function (id) {
    var pr = presetRencana; presetRencana = false;
    baseOpen4.apply(this, arguments);
    if (!id && pr && editingEntry) {
      var d = pengMk + '-01';
      editingEntry.rencana = true; editingEntry.tipe = 'harian';
      editingEntry.tanggalMulai = d; editingEntry.tanggalSelesai = d;
      $('tMulai').value = d; $('tSelesai').value = d;
      setTipeUI('harian'); updateAllowance();
    }
    var rc = !!(editingEntry && editingEntry.rencana);
    showFoto(!rc);
    if ($('segKlaim')) $('segKlaim').style.display = rc ? 'none' : '';
    if (rc) $('modalTitle').textContent = id ? 'Edit Rencana' : 'Tambah Rencana';
  };
  var baseSave2 = window.saveEntry;
  window.saveEntry = function () {
    if (!(editingEntry && editingEntry.rencana)) return baseSave2.apply(this, arguments);
    var prev = currentMonth, mk = monthKey($('tMulai').value || '');
    var had = mk in state.pengajuanPerBulan, t0 = window.toast;
    window.toast = function (m, k) { if (/^Pindah ke bulan/.test(m)) return; return t0(m, k); };
    try { baseSave2.apply(this, arguments); } finally { window.toast = t0; }
    if (mk && !had && !state.entries.some(function (e) { return !e.rencana && monthKey(e.tanggalMulai) === mk; })) delete state.pengajuanPerBulan[mk];
    currentMonth = prev;
    if (mk) { pengMk = mk; lastCur = prev; }
    renderAll(); scheduleSave();
  };



  /* ---------- PDF: isi sama dengan Excel, baris tidak pernah terpotong ---------- */
  var JSPDF_URL = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
  function loadJsPdf() {
    return new Promise(function (res, rej) {
      if (window.jspdf && window.jspdf.jsPDF) return res(window.jspdf.jsPDF);
      var sc = document.createElement('script');
      sc.src = JSPDF_URL;
      sc.onload = function () { (window.jspdf && window.jspdf.jsPDF) ? res(window.jspdf.jsPDF) : rej(new Error('Library PDF tidak valid')); };
      sc.onerror = function () { rej(new Error('Library PDF gagal dimuat. Cek internet lalu coba lagi.')); };
      document.head.appendChild(sc);
    });
  }

  async function buildPdf(mode) {   // mode: 'pengajuan' | 'perjalanan' | 'klaim'
    try {
      var kl = mode === 'klaim';
      var mk = mode === 'pengajuan' ? pengMk : currentMonth;
      var all = mode === 'pengajuan' ? rencanaFor(mk) : getEntriesForMonth(mk);
      var ents = all.filter(function (e) { return kl ? isKlaim(e) : !isKlaim(e); })
        .sort(function (a, b) { return String(a.tanggalMulai).localeCompare(String(b.tanggalMulai)); });
      if (!ents.length) { toast('Belum ada data untuk PDF ini', 'err'); return; }
      toast('Membuat PDF...', 'ok');
      var JsPDF = await loadJsPdf();
      var doc = new JsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });

      var PW = 210, PH = 297, M = 12, BOT = PH - 14, LH = 4.3, PAD = 0.9, FS = 9;
      var CW = [32, 62, 26, 66], X = [M, M + 32, M + 94, M + 120], TW = 186;
      var y = M;

      function setF(b, size) { doc.setFont('helvetica', b ? 'bold' : 'normal'); doc.setFontSize(size || FS); }
      function line(x1, y1, x2, y2) { doc.line(x1, y1, x2, y2); }
      // pecah teks per lebar; kata yang lebih panjang dari kolom dipotong per huruf (tidak meluber)
      function wrap(text, maxW, bold) {
        setF(bold);
        var out = [];
        String(text == null ? '' : text).split('\n').forEach(function (para) {
          var words = para.split(/\s+/).filter(Boolean), cur = '';
          if (!words.length) { out.push(''); return; }
          words.forEach(function (w) {
            while (doc.getTextWidth(w) > maxW) {
              var k = w.length;
              while (k > 1 && doc.getTextWidth(w.slice(0, k)) > maxW) k--;
              if (cur) { out.push(cur); cur = ''; }
              out.push(w.slice(0, k)); w = w.slice(k);
            }
            var t = cur ? cur + ' ' + w : w;
            if (doc.getTextWidth(t) <= maxW) cur = t; else { out.push(cur); cur = w; }
          });
          out.push(cur);
        });
        return out;
      }
      function fitSize(text, maxW, bold) {
        var sz = FS; setF(bold, sz);
        while (sz > 6 && doc.getTextWidth(text) > maxW) { sz -= 0.5; setF(bold, sz); }
        return sz;
      }

      doc.setLineWidth(0.25); doc.setDrawColor(0); doc.setTextColor(0);

      // ----- judul + pilihan a/b/c -----
      var letter = mode === 'pengajuan' ? 'a' : mode === 'perjalanan' ? 'b' : 'c';
      var tH = 7, oH = 5, gap = 3;
      doc.rect(M, y, TW, tH + oH * 3 + gap);
      setF(true, 11); doc.text('PERMOHONAN PEMBAYARAN', M + TW / 2, y + 5, { align: 'center' });
      [['a', 'Pengajuan DANA ADVANCE'], ['b', 'Penyelesaian dana ADVANCE yang diterima'], ['c', 'REIMBURSE ( klaim ) Lampirkan BON Asli']].forEach(function (o, i) {
        var ry = y + tH + oH * i;
        setF(false); doc.text(o[0], X[0] + CW[0] / 2, ry + 3.6, { align: 'center' });
        doc.text(o[1], X[1] + 1.2, ry + 3.6);
        if (o[0] === letter) { doc.setLineWidth(0.4); doc.ellipse(X[0] + CW[0] / 2, ry + 2.5, 3.4, 2.3, 'S'); doc.setLineWidth(0.25); }
      });
      y += tH + oH * 3 + gap;

      // ----- baris judul tabel (diulang di tiap halaman) -----
      function headerRow() {
        var h = 6.5;
        doc.rect(M, y, TW, h);
        for (var i = 1; i < 4; i++) line(X[i], y, X[i], y + h);
        setF(true);
        ['Tanggal', 'Untuk Pembiayaan', 'Jumlah', 'Keterangan'].forEach(function (t, i) { doc.text(t, X[i] + CW[i] / 2, y + 4.4, { align: 'center' }); });
        y += h;
      }
      function newPage() { doc.addPage(); y = M; }
      function ensure(h, withHeader) { if (y + h > BOT) { newPage(); if (withHeader) headerRow(); return true; } return false; }
      function spacer() { var h = LH + 1; ensure(h, true); doc.rect(M, y, TW, h); for (var i = 1; i < 4; i++) line(X[i], y, X[i], y + h); y += h; }
      headerRow();

      // ----- isi: tiap kegiatan = beberapa baris (satu baris = satu baris teks) -----
      var total = 0;
      function rowsFor(e) {
        var rows = [], items = [], ket = [];
        if (!kl) {
          var lbl = ('Allowance ' + (e.namaTrip || ((e.tujuan && e.tujuan[0] && e.tujuan[0].tempat) || '').replace(/^RS[ID]?\s+/, ''))).trim();
          items.push({ t: lbl, j: +getAllowance(e) || 0 });
        }
        (e.biayaLain || []).filter(function (b) { return b.nama || b.jumlah; }).forEach(function (b) { items.push({ t: b.nama || '', j: +b.jumlah || 0 }); });
        if (kl && !items.length) items.push({ t: '', j: 0 });
        var itemLines = [];
        items.forEach(function (it) {
          wrap(it.t, CW[1] - 2.4, false).forEach(function (l, i) { itemLines.push({ t: l, j: i === 0 ? it.j : null }); });
          total += it.j;
        });
        if (kl) {
          var k = []; (e.tujuan || []).forEach(function (t) { var ln = [t.tempat].concat((t.aktivitas || []).filter(Boolean)).filter(Boolean).join(' '); if (ln) k.push(ln); });
          var kt = k.length ? k.join('\n') : (e.namaTrip || '');
          wrap(kt, CW[3] - 2.4, false).forEach(function (l) { ket.push({ t: l, b: false }); });
        } else {
          (e.tujuan || []).forEach(function (t) {
            if (t.tempat) wrap(t.tempat, CW[3] - 2.4, true).forEach(function (l) { ket.push({ t: l, b: true }); });
            (t.aktivitas || []).forEach(function (a) { if (a) wrap(a, CW[3] - 2.4, false).forEach(function (l) { ket.push({ t: l, b: false }); }); });
          });
        }
        var tgl = [formatDateExcel(e)]; var du = kl ? '' : formatDurasi(e); if (du) tgl.push(du);
        var n = Math.max(itemLines.length, ket.length, tgl.length, 1);
        for (var i = 0; i < n; i++) rows.push({ d: tgl[i] || '', it: itemLines[i] || null, k: ket[i] || null });
        return rows;
      }
      function drawRows(rows) {
        var h = rows.length * LH + PAD * 2;
        doc.rect(M, y, TW, h);
        for (var i = 1; i < 4; i++) line(X[i], y, X[i], y + h);
        rows.forEach(function (r, i) {
          var by = y + PAD + LH * i + LH * 0.76;
          if (r.d) { fitSize(r.d, CW[0] - 2.4, false); doc.text(r.d, X[0] + CW[0] / 2, by, { align: 'center' }); }
          setF(false);
          if (r.it) {
            doc.text(r.it.t, X[1] + 1.2, by);
            if (r.it.j !== null) doc.text(rp(r.it.j), X[3] - 1.2, by, { align: 'right' });
          }
          if (r.k) { setF(r.k.b); doc.text(r.k.t, X[3] + 1.2, by); setF(false); }
        });
        y += h;
      }
      ents.forEach(function (e) {
        var rows = rowsFor(e);
        var need = LH + 1 + rows.length * LH + PAD * 2;
        var full = BOT - M - 16;
        if (need <= full) { ensure(need, true); spacer(); drawRows(rows); }
        else {   // kegiatan sangat panjang: pecah per baris teks
          spacer();
          while (rows.length) {
            var room = Math.floor((BOT - y - PAD * 2) / LH);
            if (room < 2) { newPage(); headerRow(); room = Math.floor((BOT - y - PAD * 2) / LH); }
            drawRows(rows.splice(0, room));
          }
        }
      });
      spacer();
      var th = LH + 2;
      ensure(th, true);
      doc.rect(M, y, TW, th); for (var q = 1; q < 4; q++) line(X[q], y, X[q], y + th);
      setF(true); doc.text('Total', X[1] + CW[1] / 2, y + 4.2, { align: 'center' });
      doc.text(rp(total), X[3] - 1.2, y + 4.2, { align: 'right' });
      y += th;
      spacer();
      y += 4;

      // ----- ringkasan penyelesaian -----
      if (mode === 'perjalanan') {
        var peng = +(state.pengajuanPerBulan[currentMonth] || 0), sel = peng - total;
        ensure(LH * 3 + 2);
        setF(false);
        doc.text('Pengajuan', X[0] + 1.2, y + 3.2); doc.text(rp(peng), X[3] - 1.2, y + 3.2, { align: 'right' }); y += LH;
        doc.text('Realisasi', X[0] + 1.2, y + 3.2); doc.text(rp(total), X[3] - 1.2, y + 3.2, { align: 'right' }); y += LH;
        doc.text(sel >= 0 ? 'Kelebihan' : 'Kurang', X[0] + 1.2, y + 3.2);
        setF(true); doc.setTextColor(200, 0, 0); doc.text(rp(sel), X[3] - 1.2, y + 3.2, { align: 'right' }); doc.setTextColor(0); setF(false);
        y += LH + 4;
      }

      // ----- tanda tangan (satu blok, tidak dipisah antar halaman) -----
      ensure(7 + 20 + 6 + 4);
      setF(false);
      doc.text('Dibuat oleh,', X[0] + 1.2, y + 3.4); doc.text('Mengetahui,', X[2] + 1.2, y + 3.4); doc.text('Menyetujui,', X[3] + 1.2, y + 3.4);
      var tt = state.meta && state.meta.ttd;
      if (tt) {
        var hh = 17, ww = hh * (state.meta.ttdW || 166) / (state.meta.ttdH || 220);
        try { doc.addImage(tt, 'PNG', X[0] + 2, y + 5, ww, hh); } catch (er) { console.warn('ttd gagal', er); }
      } else {
        setTimeout(function () { toast('Tanda tangan belum diisi. Buka Pengaturan, lalu Pilih foto tanda tangan.', 'err'); }, 1800);
      }
      var py = y + 7 + 20 + 3;
      doc.text('(' + ((state.meta && state.meta.nama) || '.................') + ')', X[0] + 1.2, py);
      doc.text('(.......................)', X[1] + 1.2, py);
      doc.text('(.................)', X[2] + 1.2, py);
      doc.text('(.................)', X[3] + 1.2, py);
      y = py + 8;

      // ----- catatan allowance (bukan untuk klaim) -----
      if (!kl) {
        var notes = [['Perjalanan tidak menginap', 'Rp. 125.000/hari'], ['Perjalanan menginap utk Sales & Teknisi', 'Rp. 300.000/hari'],
          ['Perjalanan menginap utk Supervisor', 'Rp. 350.000/hari'], ['Perjalanan menginap utk Asisten Manager', 'Rp. 400.000/hari'],
          ['Perjalanan menginap utk Manager', 'Rp. 500.000/hari']];
        var l1 = wrap('Allowance perjalanan tidak termasuk biaya tiket pesawat dan kendaraan umum (dan taxi dalam kota)', TW - 2.4, false);
        var l2 = wrap('Pengajuan untuk allowance ini harap dikirimkan ke Keuangan 2 (dua) hari sebelum keberangkatan', TW - 2.4, false);
        ensure(LH * (1 + notes.length + l1.length + l2.length) + 6);
        setF(false);
        doc.text('Allowance untuk perjalanan up Country', X[0] + 1.2, y + 3.2); y += LH + 2;
        notes.forEach(function (n) { doc.text(n[0], X[0] + 1.2, y + 3.2); doc.text(n[1], X[2] + 1.2, y + 3.2); y += LH; });
        y += 2;
        l1.concat(l2).forEach(function (t) { doc.text(t, X[0] + 1.2, y + 3.2); y += LH; });
      }

      // nomor halaman
      var pages = doc.getNumberOfPages();
      for (var pg = 1; pg <= pages && pages > 1; pg++) { doc.setPage(pg); setF(false, 7.5); doc.setTextColor(120); doc.text('Halaman ' + pg + ' / ' + pages, PW - M, PH - 6, { align: 'right' }); doc.setTextColor(0); }

      var awal = mode === 'pengajuan' ? 'Pengajuan' : mode === 'klaim' ? 'Klaim' : 'Penyelesaian';
      downloadBlob(doc.output('blob'), awal + '_' + monthLabelID(mk).replace(/\s+/g, '_') + '.pdf');
      toast('PDF di-download', 'ok');
    } catch (err) {
      console.error('pdf error:', err);
      toast('PDF error: ' + err.message, 'err');
    }
  }
  window.exportPdf = buildPdf;

  /* ---------- satu tombol Tambah dan satu tombol Download ---------- */
  function showSheet(id, title, items) {
    var bg = $(id);
    if (!bg) {
      bg = document.createElement('div');
      bg.id = id; bg.className = 'modal-bg';
      bg.addEventListener('click', function (ev) { if (ev.target === bg) bg.classList.remove('show'); });
      document.body.appendChild(bg);
    }
    bg.innerHTML = '<div class="modal"><div class="mh"><h3>' + title + '</h3><button class="x">×</button></div><div style="display:grid;gap:8px"></div></div>';
    bg.querySelector('.x').onclick = function () { bg.classList.remove('show'); };
    var box = bg.querySelector('div[style]');
    items.forEach(function (it) {
      if (it.actions) {
        var row = document.createElement('div');
        row.style.cssText = 'display:flex;align-items:center;gap:8px;border:1px solid var(--line);border-radius:12px;padding:8px 10px';
        var info = document.createElement('div');
        info.style.cssText = 'flex:1;min-width:0';
        info.innerHTML = '<div style="font-weight:600">' + it.label + '</div><div style="font-size:12px;color:var(--muted)">' + (it.sub || '') + '</div>';
        row.appendChild(info);
        it.actions.forEach(function (ac) {
          var ab = document.createElement('button');
          ab.className = 'btn sm'; ab.textContent = ac.t;
          ab.style.background = ac.t === 'PDF' ? '#dc2626' : (it.color || '#059669');
          ab.onclick = function () { bg.classList.remove('show'); ac.fn(); };
          row.appendChild(ab);
        });
        box.appendChild(row);
        return;
      }
      var b = document.createElement('button');
      b.className = 'btn' + (it.color ? '' : ' sec');
      if (it.color) b.style.background = it.color;
      b.style.cssText += ';justify-content:space-between;text-align:left;gap:10px';
      b.innerHTML = '<span>' + it.label + '</span><span style="font-size:12px;opacity:.85;white-space:nowrap">' + (it.sub || '') + '</span>';
      b.onclick = function () { bg.classList.remove('show'); it.fn(); };
      box.appendChild(b);
    });
    bg.classList.add('show');
  }
  function showAddChooser() {
    showSheet('addPick', 'Tambah apa?', [
      { label: '🚗 Perjalanan', sub: 'realisasi, dengan nota', color: '#2563eb', fn: function () { openEntryModal(); } },
      { label: '🧾 Klaim', sub: 'reimburse', color: '#7c3aed', fn: function () { presetKlaim = true; openEntryModal(); } },
      { label: '📝 Rencana pengajuan', sub: 'estimasi, tanpa nota', fn: function () { presetRencana = true; openEntryModal(); } }
    ]);
  }
  function showDownload() {
    var all = getEntriesForMonth(currentMonth), kl = all.filter(isKlaim), tr = all.filter(function (e) { return !isKlaim(e); });
    var rc = rencanaFor(pengMk || nextMk(currentMonth));
    var sum = function (l) { return l.reduce(function (a, e) { return a + entryTotal(e); }, 0); };
    var items = [];
    if (rc.length) items.push({ label: 'Pengajuan ' + monthLabelID(pengMk), sub: rc.length + ' rencana • Rp ' + rp(sum(rc)), actions: [{ t: 'Excel', fn: function () { buildExcel('pengajuan'); } }, { t: 'PDF', fn: function () { buildPdf('pengajuan'); } }] });
    if (tr.length) items.push({ label: 'Penyelesaian ' + monthLabelID(currentMonth), sub: tr.length + ' kegiatan • Rp ' + rp(sum(tr)), actions: [{ t: 'Excel', fn: function () { buildExcel('perjalanan'); } }, { t: 'PDF', fn: function () { buildPdf('perjalanan'); } }] });
    if (kl.length) items.push({ label: 'Klaim ' + monthLabelID(currentMonth), sub: kl.length + ' klaim • Rp ' + rp(sum(kl)), color: '#7c3aed', actions: [{ t: 'Excel', fn: function () { buildKlaimExcel(); } }, { t: 'PDF', fn: function () { buildPdf('klaim'); } }] });
    if (fotoCount(tr)) items.push({ label: '📷 Nota perjalanan', sub: 'Word • ' + fotoCount(tr) + ' foto', fn: function () { docxFor('perjalanan'); } });
    if (fotoCount(kl)) items.push({ label: '📷 Nota klaim', sub: 'Word • ' + fotoCount(kl) + ' foto', fn: function () { docxFor('klaim'); } });
    if (!items.length) { toast('Belum ada data untuk di-download', 'err'); return; }
    showSheet('dlPick', 'Download', items);
  }
  function oneDownloadButton() {
    var bx = document.querySelector('.actions-bar button[onclick="exportExcel()"]');
    var bw = document.querySelector('.actions-bar button[onclick="exportDocx()"]');
    if (bx && !bx.__one) { bx.__one = true; bx.textContent = '⬇ Download'; bx.onclick = showDownload; }
    if (bw) bw.style.display = 'none';
  }


  /* ---------- angka Pengajuan bulan = total Rencana Pengajuan bulan itu ---------- */
  function syncPengajuan() {
    var tot = {}, changed = false;
    state.entries.forEach(function (e) { if (e.rencana) { var m = monthKey(e.tanggalMulai); tot[m] = (tot[m] || 0) + entryTotal(e); } });
    Object.keys(tot).forEach(function (m) {
      if (state.pengajuanPerBulan[m] !== tot[m]) { state.pengajuanPerBulan[m] = tot[m]; changed = true; }
    });
    if (changed) scheduleSave();
    var inp = $('metaPengajuan');
    if (inp) {
      var auto = currentMonth in tot;
      inp.readOnly = auto;
      inp.style.opacity = auto ? '.7' : '';
      var note = $('pengAuto');
      if (!note && inp.parentNode) {
        note = document.createElement('div');
        note.id = 'pengAuto'; note.className = 'help';
        inp.parentNode.appendChild(note);
      }
      if (note) note.textContent = auto ? 'Otomatis dari Rencana Pengajuan bulan ini' : '';
    }
  }

  /* ---------- mulai ---------- */
  build();
  renderAll();
})();
