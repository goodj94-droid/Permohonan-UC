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
  var baseGetMalam = window.getMalam, baseGetAllowance = window.getAllowance;
  window.getMalam = function (e) { return isKlaim(e) ? 0 : baseGetMalam(e); };
  window.getAllowance = function (e) { return isKlaim(e) ? 0 : baseGetAllowance(e); };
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
    if (!$('btnTambahKlaim')) {
      var first = document.querySelector('button[onclick="openEntryModal()"]');
      if (first) {
        first.style.marginBottom = '8px';
        var kb = document.createElement('button');
        kb.id = 'btnTambahKlaim';
        kb.className = 'btn full';
        kb.style.cssText = 'background:#7c3aed;margin-bottom:12px';
        kb.textContent = '+ Tambah Klaim (Reimburse)';
        kb.onclick = function () { presetKlaim = true; openEntryModal(); };
        first.parentNode.insertBefore(kb, first.nextSibling);
      }
    }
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
    baseRenderAll.apply(this, arguments);
    build();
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

  /* ---------- Excel: format sama, klaim ikut tabel ---------- */
  window.exportExcel = async function () {
    try {
      const ents = getEntriesForMonth(currentMonth);
      if (ents.length === 0) { toast('Tidak ada entry bulan ini', 'err'); return; }
      toast('Membuat Excel...', 'ok');

      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Permohonan', { views: [{ showGridLines: false }] });

      ws.getColumn(1).width = 14;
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

      r += 2;

      styleCell(`A${r}`, { value: 'Dibuat oleh,', left: true });
      styleCell(`C${r}`, { value: 'Mengetahui,', left: true });
      styleCell(`D${r}`, { value: 'Menyetujui,', left: true });
      r += 5;

      styleCell(`A${r}`, { value: `(${state.meta.nama || '.................'})`, left: true });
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
      downloadBlob(blob, `Permohonan_${monthLabelID(currentMonth).replace(/\s+/g, '_')}.xlsx`);
      toast('Excel di-download', 'ok');
    } catch (err) {
      console.error('exportExcel error:', err);
      toast('Excel error: ' + err.message, 'err');
    }
  };

  /* ---------- mulai ---------- */
  build();
  renderAll();
})();
