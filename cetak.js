/* Cetak PDF kertas folio (21,5 x 33 cm), susunan mengikuti sheet di 2026.xlsm.
   Angka realisasi diambil dari database (transaksi + Isian laporan), sama dengan tab Laporan. */
(function () {
  const W = 215, H = 330;
  const NAMA = "KOPERASI GURU DAN KARYAWAN SMK ISLAM 1 BLITAR";
  const TTD = [["Pengawas 1", "Arwani Ma'ruf, S.Kom."], ["Pengawas 2", "Desinta Wulandari, S.Pd."], ["Ketua", "Erlianto Basuki, S.Pd.", "ttd.ketua"], ["Bendahara", "Fera Yesima", "ttd.bend"], ["Sekretaris", "Restu Kurniasari, S.Pd."]];

  /* ---- Angka rencana: bawaan dari sheet INPUT 2026, bisa diubah di tab Isian laporan ---- */
  const HR = [["pembina", "Pembina", 150000], ["ketua", "Ketua", 250000], ["sek", "Sekretaris", 200000], ["bend", "Bendahara", 200000], ["pbend", "Pembantu Bendahara", 100000], ["pumum", "Pembantu Umum", 300000], ["kar1", "Karyawan (I)", 500000], ["kar2", "Karyawan (II)", 500000], ["peng1", "Pengawas 1", 150000], ["peng2", "Pengawas 2", 150000]];
  const RENC = [
    ["rp.peserta", "Jumlah peserta (orang)", 170],
    ["rp.rk_trans", "RAPB: transport per peserta", 60000], ["rp.rk_kons", "RAPB: konsumsi per peserta", 40000], ["rp.rk_adm", "RAPB: administrasi/foto copy", 2000000],
    ["rp.rat_trans", "RAT: transport per peserta", 60000], ["rp.rat_kons", "RAT: konsumsi per peserta", 40000], ["rp.rat_adm", "RAT: administrasi/foto copy", 2000000], ["rp.rat_und", "RAT: transport undangan", 500000],
    ["rp.rapat", "Biaya rapat pengurus per bulan", 100000], ["rp.lembur", "Konsumsi lembur per bulan", 70000],
    ...HR.map(h => ["rp.hr_" + h[0], "HR " + h[1] + " per bulan", h[2]]),
    ["rp.thr", "THR per orang", 300000], ["rp.tat", "Tunjangan akhir tahun (total)", 25000000], ["rp.atk", "Beban ATK", 1000000],
    ["rp.dinas", "Pembinaan Dinas Koperasi dan Dekopin", 900000], ["rp.door_n", "Jumlah doorprize (buah)", 50], ["rp.door_h", "Harga satu doorprize", 60000],
    ["rl.pajak_renc", "Rencana Rugi-Laba: pajak tahun depan", 3500000],
    ["rl.jasa", "Rencana tahun berjalan: jasa simpan pinjam", 196141500], ["rl.peng", "Rencana tahun berjalan: pengeluaran", 151440000], ["rl.pajak", "Rencana tahun berjalan: pajak", 3500000]];
  LGRUP.push(["Rencana pengeluaran dan rugi-laba (untuk cetak; kosong = angka Excel 2026)", RENC.map(([k, l, d]) => [k, `${l} <small>(${d.toLocaleString("id-ID")})</small>`])]);

  /* ---- Alat bantu ---- */
  const num = v => { v = Math.round(Number(v) || 0); return !v ? "-" : v < 0 ? "(" + (-v).toLocaleString("en-US") + ")" : v.toLocaleString("en-US"); };
  const muat = src => new Promise((ok, no) => { const s = document.createElement("script"); s.src = src; s.onload = ok; s.onerror = () => { s.remove(); no(new Error("Gagal mengunduh pustaka PDF. Periksa sambungan internet.")); }; document.head.appendChild(s); });
  async function pustaka() {
    if (!window.jspdf) await muat("https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js");
    if (!window.jspdf.jsPDF.API.autoTable) await muat("https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js");
  }
  function judul(d, baris, y = 16) {
    const x = d.internal.pageSize.getWidth() / 2;
    baris.forEach((t, i) => { d.setFont("times", "bold"); d.setFontSize(i ? 12 : 16); d.text(t, x, y, {align: "center"}); y += i ? 5.2 : 6.5; });
    return y;
  }
  /* rows: array sel; baris boleh diberi gaya lewat row.g = "b" (tebal) */
  function tabel(d, y, head, rows, kol, opt = {}) {
    const lebar = Object.values(kol).reduce((a, k) => a + k.cellWidth, 0), kiri = (d.internal.pageSize.getWidth() - lebar) / 2;
    d.autoTable({
      startY: y, head, body: rows, theme: "plain", margin: {left: kiri, right: kiri, top: 14, bottom: 14}, tableWidth: lebar,
      styles: {font: "helvetica", fontSize: opt.fs || 10, textColor: 0, cellPadding: opt.pad ?? {top: 1, bottom: 1, left: 1.5, right: 1.5}, lineColor: 0, lineWidth: {left: .2, right: .2}, overflow: "linebreak"},
      headStyles: {fontStyle: "bold", halign: "center", valign: "middle", lineWidth: .2},
      columnStyles: kol, rowPageBreak: "avoid",
      didParseCell: h => {
        if (h.section !== "body") return;
        const r = h.row.raw;
        if (r.g) h.cell.styles.fontStyle = "bold";
        if (r.garis) h.cell.styles.lineWidth = {left: .2, right: .2, top: .35, bottom: .35};
        if (h.row.index === rows.length - 1) h.cell.styles.lineWidth = {left: .2, right: .2, bottom: .35, top: r.garis ? .35 : 0};
      }
    });
    return d.lastAutoTable.finalY;
  }
  const B = (cells, o) => Object.assign(cells, o);
  const R = {halign: "right"}, C = {halign: "center"};
  const k = (cellWidth, o = {}) => ({cellWidth, ...o});
  function kaki(d, hal, th) {
    const w = d.internal.pageSize.getWidth(), h = d.internal.pageSize.getHeight();
    d.setFont("helvetica", "normal"); d.setFontSize(8.5); d.setLineWidth(.3); d.line(15, h - 11, w - 15, h - 11);
    d.text(hal[0] + " Koperasi Guru dan Karyawan SMK Islam 1 Blitar Tahun " + th, 15, h - 7);
    d.text(String(hal[1]), w - 15, h - 7, {align: "right"});
  }
  function tandaTangan(d, y, D) {
    const w = d.internal.pageSize.getWidth(), h = d.internal.pageSize.getHeight();
    if (y + 46 > h - 12) { d.addPage(); y = 20; }
    d.setFont("helvetica", "normal"); d.setFontSize(9.5);
    d.text("Blitar, " + D.tglTtd, w * .72, y + 8, {align: "center"});
    d.text("Pengurus Koperasi Guru dan Karyawan SMK Islam 1 Blitar", w * .72, y + 13, {align: "center"});
    const lb = (w - 20) / 5;
    TTD.forEach(([jab, nama, key], i) => {
      const x = 10 + lb * i + lb / 2;
      d.text(jab, x, y + 20, {align: "center"});
      d.text(String((key && D.I[key]) || nama), x, y + 42, {align: "center", maxWidth: lb - 1});
    });
  }

  /* ---- Hitungan bersama ---- */
  async function data() {
    const y = +$("#ly").value || new Date().getFullYear(), u = +$("#lm").value || 0;
    const [I, S] = await Promise.all([isianBaca(y), trxBaca(y)]);
    if (!Object.keys(I).some(x => /^[nxrl]\./.test(x))) throw new Error("Isian laporan tahun " + y + " belum ada.");
    return susun(y, u, I, S);
  }
  function susun(y, u, I, S) {
    const c = lapHitung(I, S, u), g = x => Number(I[x]) || 0, {Z, x, r} = c, bn = BLN[u];
    const akhir = new Date(y, u + 1, 0).getDate();
    const v = {}; RENC.forEach(([key, , def]) => v[key] = I[key] != null ? Number(I[key]) : y === 2026 ? def : 0);
    const n = nlajur(c, g, S, u, bn, y);
    const P = {pok: g("n.pokok"), w: g("n.wajib"), k: g("n.khusus"), h: g("n.hibah"), cad: g("n.cad"), shu: g("n.shu"), kas: g("n.kas"), psp: g("n.psp"), itoko: g("n.itoko"), ptoko: g("n.ptoko"), brankas: g("n.brankas"), akum: g("n.akum"), dpend: g("n.dpend"), dsos: g("n.dsos"), suk: g("n.sukarela"), byd: g("n.byd")};
    const N = {pok: Z.pok, w: Z.w, k: Z.k, h: x.dhib, cad: x.cad, shu: c.shu, kas: c.kas, psp: Z.p, itoko: x.itoko, ptoko: x.ptoko, brankas: x.brankas, akum: x.akum, dpend: x.dpend, dsos: x.dsos, suk: Z.s, byd: x.byd};
    return {y, u, I, S, c, g, r, v, n, P, N, per: `PER-${akhir} ${bn.toUpperCase()} ${y}`, tglTtd: `${akhir} ${bn} ${y}`, des: `${akhir} ${bn.slice(0, 3).toUpperCase()} ${y}`, des0: `31 DES ${y - 1}`};
  }

  /* ---- 1. Rencana pengeluaran ---- */
  function rencanaPeng(D) {
    const v = D.v, rows = [], p = v["rp.peserta"]; let total = 0, sub = 0;
    const grup = (no, t) => { rows.push(B([no, {content: t, colSpan: 3}, "", ""], {g: 1})); sub = 0; };
    const item = (t, sat, hrg, jml) => { jml = jml ?? sat * hrg; sub += jml; rows.push(["", t, sat == null ? "" : num(sat), hrg == null ? "" : num(hrg), num(jml), ""]); };
    const tutup = () => { total += sub; rows.push(["", "", "", "", "", num(sub)]); };
    const tunggal = (no, t, jml) => { total += jml; rows.push(B([no, t, "", "", "", num(jml)], {g: 1})); };
    grup(1, "Beban RK & Rapat Rencana Anggaran Belanja (RAPB)");
    item("• Transportasi Peserta", p, v["rp.rk_trans"]); item("• Konsumsi", p, v["rp.rk_kons"]); item("• Administrasi/Foto Copy", null, null, v["rp.rk_adm"]); tutup();
    grup(2, "Beban Rapat Anggota (RAT)");
    item("• Transportasi Peserta", p, v["rp.rat_trans"]); item("• Konsumsi", p, v["rp.rat_kons"]); item("• Administrasi/Foto Copy", null, null, v["rp.rat_adm"]); item("• Transportasi Undangan (Dinkop+Dekopinda)", null, null, v["rp.rat_und"]); tutup();
    grup(3, "Beban Rapat Pengurus");
    item("• Biaya Rapat 1 Tahun", 12, v["rp.rapat"]); item("• Konsumsi Lembur Bulanan", 12, v["rp.lembur"]); tutup();
    grup(4, "Beban HR"); HR.forEach(h => item("• HR " + h[1], 12, v["rp.hr_" + h[0]])); tutup();
    const thr = p * v["rp.thr"]; total += thr;
    rows.push(B([5, "Beban Tunj. Hari Raya (THR)", num(p), num(v["rp.thr"]), num(thr), num(thr)], {g: 1}));
    tunggal(6, "Beban Tunj. Akhir Tahun (TAT)", v["rp.tat"]); tunggal(7, "Beban ATK", v["rp.atk"]);
    grup(8, "Beban Lain-lain");
    item("• Pembinaan dari Dinas Koperasi dan Dekopin", null, null, v["rp.dinas"]); item("• Doorprize", v["rp.door_n"], v["rp.door_h"]); tutup();
    rows.push(B(["", {content: "JUMLAH", colSpan: 4, styles: C}, num(total)], {g: 1, garis: 1}));
    return {rows, total};
  }

  const LAP = {
    peng: {nama: "Ren. Peng", judul: "Rencana Pengeluaran", o: "p", buat(d, D) {
      let y = judul(d, ["RENCANA PENGELUARAN", NAMA, `PER-31 DESEMBER ${D.y + 1}`]);
      y = tabel(d, y, [[{content: "No.", rowSpan: 3}, {content: "URAIAN", colSpan: 4}, "Pengeluaran"], [{content: "", rowSpan: 2}, "Satuan", "Harga", "Jumlah", "Tahun " + (D.y + 1)], ["", "Rp", "Rp", "Rp"]],
        rencanaPeng(D).rows, {0: k(10, C), 1: k(84), 2: k(15, C), 3: k(24, R), 4: k(29, R), 5: k(31, R)}, {fs: 9.5});
      tandaTangan(d, y, {...D, tglTtd: "31 Desember " + D.y});
      kaki(d, ["RK dan RAPB", 3], D.y);
    }},
    rrl: {nama: "Rencana R-L", judul: "Rencana Rugi-Laba", o: "l", buat(d, D) {
      const y = D.y, v = D.v, real = [D.c.jasa, D.r.lain, D.r.atk, D.r.tak, D.r.beban, D.r.pajak];
      const a = real, b = [a[0], 0, 0, 0, rencanaPeng(D).total, v["rl.pajak_renc"]], c = [v["rl.jasa"], 0, 0, 0, v["rl.peng"], v["rl.pajak"]];
      const s = [a, b, c], baris = (no, t, f, o) => rows.push(B([no, t, ...s.map(f).map(num)], o));
      const rows = [B(["I.", "PENGHASILAN", "", "", ""], {g: 1})];
      baris("", "Jasa Simpan Pinjam", q => q[0]); baris("", "Pendapatan Lain-lain", q => q[1]); baris("", "Laba Kotor Usaha", q => q[0] + q[1], {g: 1});
      rows.push(B(["II.", "BEBAN OPERASIONAL", "", "", ""], {g: 1}));
      baris("", "ATK", q => q[2]); baris("", "Biaya Lain-lain", q => q[3]); baris("", "Pengeluaran th. berjalan", q => q[4]); baris("", "Total Beban Operasional", q => q[2] + q[3] + q[4], {g: 1});
      baris("III.", "SISA HASIL USAHA SEBELUM PAJAK", q => q[0] + q[1] - q[2] - q[3] - q[4], {g: 1}); baris("", "Pajak Penghasilan", q => q[5]);
      baris("", "SISA HASIL USAHA (SHU) BERSIH", q => q[0] + q[1] - q[2] - q[3] - q[4] - q[5], {g: 1, garis: 1});
      const yy = judul(d, ["RENCANA PERHITUNGAN RUGI / LABA", NAMA, `PER-31 DESEMBER ${y + 1}`], 24);
      tabel(d, yy + 2, [[{content: "U R A I A N", colSpan: 2, rowSpan: 2}, "REALISASI TH. " + y, "RENCANA TH. " + (y + 1), "RENCANA TH. " + y], ["Rp.", "Rp.", "Rp."]],
        rows, {0: k(12), 1: k(105), 2: k(55, R), 3: k(55, R), 4: k(55, R)}, {fs: 12, pad: 2});
      kaki(d, ["RK dan RAPB", 4], y);
    }},
    nl: {nama: "N Lajur", judul: "Neraca Lajur", o: "l", buat(d, D) {
      const cols = "CDEFGHIJKLMNOP".split("");
      const rows = D.n.R.map(w => [w.k, w.nm, ...cols.map(c => num(w[c]))]);
      rows.push(B(["", "J U M L A H", ...cols.map(c => num(D.n.tot[c]))], {g: 1, garis: 1}));
      const y = judul(d, ["NERACA LAJUR " + NAMA, D.per], 13);
      const kol = {0: k(10, C), 1: k(44)}; cols.forEach((c, i) => kol[i + 2] = k(19.3, R));
      const hd = ["Neraca Awal", "Neraca Perubahan", "Neraca Percobaan", "Neraca Sisa", "Neraca Adjustment", "Neraca Rugi/Laba", "Neraca Akhir"];
      const akhir = tabel(d, y, [["No", "Nama", ...hd.map(h => ({content: h, colSpan: 2}))], ["Perk.", "Perkiraan", ...cols.map((c, i) => i % 2 ? "K" : "D")]],
        rows, kol, {fs: 7, pad: {top: .7, bottom: .7, left: .8, right: .8}});
      tandaTangan(d, akhir - 3, D);
    }},
    kp: {nama: "Komparatif", judul: "Neraca Komparatif", o: "l", buat(d, D) {
      const {N, P} = D, at = q => q.brankas - q.akum, al = q => q.kas + q.psp + q.itoko + q.ptoko, kw = q => q.dpend + q.dsos + q.suk + q.byd, eq = q => q.pok + q.w + q.k + q.h + q.cad + q.shu;
      const n2 = f => [num(f(N)), num(f(P))];
      const h = t => ({content: t, styles: {fontStyle: "bold"}}), j = f => n2(f).map(h);
      const kiri = [[h("ASET LANCAR"), "", ""], ["Kas", ...n2(q => q.kas)], ["Piutang Simpan Pinjam", ...n2(q => q.psp)], ["Investasi Toko", ...n2(q => q.itoko)], ["Piutang Toko", ...n2(q => q.ptoko)], ["", "", ""], [h("Jumlah"), ...j(al)], ["", "", ""],
        [h("ASET TIDAK LANCAR"), "", ""], ["Brankas", ...n2(q => q.brankas)], ["Akumulasi Penyusutan Brankas", ...n2(q => q.akum)], [h("Jumlah"), ...j(at)]];
      const kanan = [[h("KEWAJIBAN JK PENDEK"), "", ""], ["Dana Pendidikan", ...n2(q => q.dpend)], ["Dana Sosial", ...n2(q => q.dsos)], ["Simp. Sukarela", ...n2(q => q.suk)], ["Beban Ymh Dibayar", ...n2(q => q.byd)], ["", "", ""], [h("Jumlah"), ...j(kw)], ["", "", ""],
        [h("KEWAJIBAN JK PANJANG"), "", ""], ["Hutang", "-", "-"], ["Hutang", "-", "-"], [h("Jumlah"), h("-"), h("-")], ["", "", ""], [h("EKUITAS"), "", ""],
        ["Simp. Pokok", ...n2(q => q.pok)], ["Simp. Wajib", ...n2(q => q.w)], ["Simp. Khusus", ...n2(q => q.k)], ["Dana Hibah", ...n2(q => q.h)], ["Cadangan", ...n2(q => q.cad)], ["SHU", ...n2(q => q.shu)], [h("Jumlah"), ...j(eq)]];
      const rows = kanan.map((r, i) => [...(kiri[i] || ["", "", ""]), ...r]);
      rows.push(B(["TOTAL ASET", ...n2(q => al(q) + at(q)), "TOTAL KEWAJIBAN DAN EKUITAS", ...n2(q => kw(q) + eq(q))], {g: 1, garis: 1}));
      const y = judul(d, ["NERACA KOMPARATIF", NAMA, `PER-${D.des} DAN PER-${D.des0}`], 17);
      tabel(d, y + 1, [["ASET", D.des, D.des0, "KEWAJIBAN DAN EKUITAS", D.des, D.des0], ["", "Rp.", "Rp.", "", "Rp.", "Rp."]],
        rows, {0: k(62), 1: k(39, R), 2: k(39, R), 3: k(80), 4: k(39, R), 5: k(39, R)}, {fs: 10.5});
      kaki(d, ["Laporan", 8], D.y);
    }},
    rl: {nama: "Rugi-Laba", judul: "Rugi-Laba", o: "l", buat(d, D) {
      const g = D.g, a = {jasa: D.c.jasa, lain: D.r.lain, atk: D.r.atk, tak: D.r.tak, beban: D.r.beban, pajak: D.r.pajak};
      const b = {}; Object.keys(a).forEach(x => b[x] = g("l." + x));
      const rows = [], L = (no, t, f, o) => rows.push(B([no, t, num(f(a)), num(f(b))], o));
      const jp = q => q.jasa + q.lain, bo = q => q.atk + q.tak + q.beban;
      rows.push(B(["I.", "PENGHASILAN", "", ""], {g: 1})); L("", "Jasa Simpan Pinjam", q => q.jasa); L("", "Pendapatan Lain-lain", q => q.lain); rows.push(["", " ", "", ""]); L("", "Jumlah Penghasilan", jp, {g: 1});
      rows.push(B(["II.", "BEBAN OPERASIONAL", "", ""], {g: 1})); L("", "ATK", q => q.atk); L("", "Beban Piutang Tak Tertagih", q => q.tak); L("", "Pengeluaran th. berjalan", q => q.beban); L("", "Total Beban Operasional", bo, {g: 1});
      L("", "Pajak", q => q.pajak, {g: 1}); L("", "Total Pengeluaran", q => bo(q) + q.pajak, {g: 1}); L("", "SISA HASIL USAHA (SHU)", q => jp(q) - bo(q) - q.pajak, {g: 1, garis: 1});
      const y = judul(d, ["PERHITUNGAN HASIL USAHA (RUGI / LABA)", NAMA, `PER-${D.des} DAN PER-${D.des0}`], 24);
      tabel(d, y + 2, [[{content: "URAIAN", colSpan: 2, rowSpan: 2}, D.des, D.des0], ["Rp.", "Rp."]], rows, {0: k(12), 1: k(130), 2: k(70, R), 3: k(70, R)}, {fs: 12, pad: 2});
      kaki(d, ["Laporan", 9], D.y);
    }},
    ak: {nama: "Arus Kas", judul: "Arus Kas", o: "p", buat(d, D) {
      const {N, P} = D, naik = x => N[x] - P[x], rows = [];
      const bab = (no, t) => rows.push(B([no, t, "", ""], {g: 1}));
      const sub = t => rows.push(B(["", t, "", ""], {g: 1}));
      const item = a => a.forEach(([t, v]) => rows.push(["", t, num(v), ""]));
      const jml = (t, v, o) => rows.push(B(["", t, "", num(v)], o));
      const sum = a => a.reduce((s, q) => s + q[1], 0);
      const masuk = [["Perolehan SHU", N.shu], ["Piutang Simp. Pinj.", P.psp - N.psp], ["Dana Pendidikan", naik("dpend")], ["Dana Sosial", naik("dsos")], ["Simp. Sukarela", naik("suk")], ["Beban Ymh Dibayar", naik("byd")]];
      const keluar = [["Pembagian SHU", P.shu], ["Investasi Toko", naik("itoko")], ["Brankas (nilai buku setelah penyusutan)", (N.brankas - N.akum) - (P.brankas - P.akum)]];
      if (naik("ptoko")) keluar.push(["Piutang Toko", naik("ptoko")]);
      const modal = [["Simp. Pokok", naik("pok")], ["Simp. Wajib", naik("w")], ["Simp. Khusus", naik("k")], ["Dana Hibah", naik("h")], ["Cadangan", naik("cad")]];
      const op = sum(masuk) - sum(keluar), dana = sum(modal);
      bab("I.", "ARUS KAS DARI AKTIVITAS OPERASI"); sub("Penerimaan"); item(masuk); jml("", sum(masuk)); sub("Pengeluaran"); item(keluar); jml("", sum(keluar)); jml("Jumlah Arus Kas dari Aktivitas Operasi", op, {g: 1});
      rows.push(["", " ", "", ""]); bab("II.", "ARUS KAS DARI AKTIVITAS INVESTASI"); sub("Penerimaan"); rows.push(["", " ", "", ""]); sub("Pengeluaran"); rows.push(["", " ", "", ""]); jml("Jumlah Arus Kas dari Aktivitas Investasi", 0, {g: 1});
      rows.push(["", " ", "", ""]); bab("III.", "ARUS KAS DARI AKTIVITAS PENDANAAN"); sub("Penerimaan"); item(modal); jml("", dana); sub("Pengeluaran"); rows.push(["", " ", "", ""]); jml("Jumlah Arus Kas dari Aktivitas Pendanaan", dana, {g: 1});
      rows.push(B([{content: "TOTAL ARUS KAS (I + II + III)", colSpan: 3}, num(op + dana)], {g: 1, garis: 1}));
      rows.push(B([{content: "SALDO AWAL KAS DAN SETARA KAS", colSpan: 3}, num(P.kas)], {g: 1}));
      rows.push(B([{content: "SALDO AKHIR KAS DAN SETARA KAS", colSpan: 3}, num(P.kas + op + dana)], {g: 1, garis: 1}));
      const y = judul(d, ["ARUS KAS", NAMA, D.per], 18);
      tabel(d, y + 2, [[{content: "URAIAN", colSpan: 2, rowSpan: 2}, {content: "TAHUN " + D.y, colSpan: 2}], ["Rp.", "Rp."]], rows, {0: k(11), 1: k(108), 2: k(35, R), 3: k(37, R)}, {fs: 11, pad: 1.3});
      kaki(d, ["Laporan", 10], D.y);
    }},
    ek: {nama: "Ekuitas", judul: "Perubahan Ekuitas", o: "p", buat(d, D) {
      const {N, P} = D, a = [["Simp. Pokok", "pok"], ["Simp. Wajib", "w"], ["Simp. Khusus", "k"], ["Dana Hibah", "h"], ["Cadangan", "cad"]]
        .map(([t, x]) => [t, P[x], Math.max(N[x] - P[x], 0), Math.max(P[x] - N[x], 0), N[x]]);
      a.push(["SHU", P.shu, N.shu, P.shu, N.shu]);
      const rows = a.map(q => [q[0], ...q.slice(1).map(num)]);
      rows.push(B(["JUMLAH", ...[1, 2, 3, 4].map(i => num(a.reduce((s, q) => s + q[i], 0)))], {g: 1, garis: 1}));
      const y = judul(d, ["PERUBAHAN EKUITAS", NAMA, D.per], 22);
      tabel(d, y + 3, [["URAIAN", "SALDO AWAL", "( + )", "( - )", "SALDO AKHIR"], ["", "Rp.", "Rp.", "Rp.", "Rp."]], rows, {0: k(43), 1: k(37, R), 2: k(35, R), 3: k(35, R), 4: k(37, R)}, {fs: 11.5, pad: 1.8});
      kaki(d, ["Laporan", 11], D.y);
    }},
    shu: {nama: "Pemb. SHU", judul: "Pembagian SHU", o: "p", buat(d, D) {
      const a = [["Cadangan", 25], ["Jasa Anggota (Simpanan)", 25], ["Jasa Anggota (Partisipasi)", 25], ["Pengurus", 10], ["Karyawan", 5], ["Pendidikan", 5], ["Sosial", 5]];
      const rows = a.map(([t, p], i) => [i + 1, t, p, num(p / 100 * D.N.shu), num(p / 100 * D.P.shu)]);
      rows.push(B(["", "JUMLAH", 100, num(D.N.shu), num(D.P.shu)], {g: 1, garis: 1}));
      const y = judul(d, ["PROSENTASE SISA HASIL USAHA (SHU)", NAMA, D.per], 40);
      tabel(d, y + 4, [["No.", "DANA", "%", "TH. " + D.y, "TH. " + (D.y - 1)], ["", "", "", "Rp.", "Rp."]], rows, {0: k(13, C), 1: k(72), 2: k(19, C), 3: k(40, R), 4: k(40, R)}, {fs: 11.5, pad: 1.8});
    }}
  };

  function buatPdf(kunci, D) {
    const {jsPDF} = window.jspdf, daftar = kunci === "semua" ? Object.keys(LAP) : [kunci];
    const d = new jsPDF({unit: "mm", format: [W, H], orientation: LAP[daftar[0]].o});
    daftar.forEach((x, i) => { if (i) d.addPage([W, H], LAP[x].o); LAP[x].buat(d, D); });
    return d;
  }

  /* ---- Tombol di tab Laporan ---- */
  const gaya = document.createElement("style");
  gaya.textContent = ".cf{margin:10px 0 4px}.cf b{display:block;font-size:13px;margin-bottom:6px}.cf div{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:6px}.cf button{margin:0!important;width:100%}.cf .semua{grid-column:1/-1}";
  document.head.appendChild(gaya);
  const kotak = document.createElement("div");
  kotak.className = "cf noprint";
  kotak.innerHTML = "<b>Cetak PDF (kertas folio)</b><div>" + Object.entries(LAP).map(([x, q]) => `<button type="button" class="s" data-cf="${x}">${q.judul}</button>`).join("") + '<button type="button" class="p semua" data-cf="semua">Semua (8 laporan, 1 file)</button></div>';
  $("#lbox").before(kotak);
  kotak.onclick = async e => {
    const b = e.target.closest("[data-cf]"); if (!b || b.disabled) return;
    const teks = b.textContent; b.disabled = true; b.textContent = "Membuat PDF…";
    try {
      await pustaka();
      const D = await data(), x = b.dataset.cf, d = buatPdf(x, D);
      d.save(`${x === "semua" ? "Laporan Lengkap" : LAP[x].nama} ${D.y}.pdf`);
    } catch (err) { msg("Gagal membuat PDF: " + (err.message || err), 1); }
    b.disabled = false; b.textContent = teks;
  };
  window.cetakFolio = {susun, buatPdf};
})();
