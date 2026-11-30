/* Mode DEMO: backend tiruan di dalam halaman + data fiktif. Dimuat SEBELUM app.js. */
(function () {
  const GAS = 'https://script.google.com/macros/s/DEMO-LOKAL/exec', PW = 'Demo#2026';
  const AKUN = [
    ['lead@demo.id', 'Rina Lestari', 'LEAD', 'HSE', 'Lead Auditor', 'menetapkan kategori temuan, final skor, laporan'],
    ['auditor@demo.id', 'Andi Pratama', 'AUDITOR', 'HSE', 'Auditor', 'menilai butir, mencatat temuan & catatan lapangan'],
    ['auditee@demo.id', 'Sari Wulandari', 'AUDITEE', 'Workshop', 'Auditee', 'mengisi rencana tindak lanjut (PICA)'],
    ['pjo@demo.id', 'Budi Santoso', 'PJO', 'Operasional', 'PJO', 'memantau hasil, tanpa mengubah penilaian'],
    ['admin@demo.id', 'Admin Demo', 'ADMIN', 'HSE', 'Admin', 'master data, parameter, cadangan audit']
  ];
  const dayStr = off => { const d = new Date(); d.setDate(d.getDate() + off); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  let rs = 20260601; const rnd = () => { rs = (rs * 1103515245 + 12345) & 0x7fffffff; return rs / 0x7fffffff; };

  function seed(env) {
    const x = env.x, call = (a, t, p) => JSON.parse(x.doPost({ postData: { contents: JSON.stringify({ action: a, token: t, payload: p }) } }).s);
    x.setupAppEnvironment();
    AKUN.forEach(a => { x.setCred_(a[0], PW); x.upsertRows_('Users', [{ Email: a[0], Nama: a[1], Role: a[2], Departemen: a[3], Aktif: 1, MustChange: 0 }]); });
    const prm = { NAMA_PERUSAHAAN: 'PT Contoh Mineral', NAMA_HEADER: 'PT Contoh Mineral', ALAMAT_PERUSAHAAN: 'Jl. Contoh No. 1, Kota Contoh', KOTA_LAPORAN: 'Kota Contoh', PJO_NAMA: 'Budi Santoso', SUB_LOGIN: 'Contoh Perusahaan Jasa Pertambangan', NAMA_SITE: 'Site Contoh', NO_IUJP: '000/DEMO/2026' };
    x.upsertRows_('Pengaturan', Object.keys(prm).map(k => ({ Kunci: k, Nilai: prm[k], Terkunci: 0, Keterangan: '' })));
    const tok = e => { const r = call('login', '', { email: e, password: PW }); if (!r.success) throw new Error('login demo gagal: ' + r.message); return r.data.token; };
    const LT = tok('lead@demo.id'), AT = tok('auditor@demo.id');
    const A = 'demo-2026';
    let r = call('save', LT, { items: [{ t: 'Audit', r: { ID: A, Nama: 'Audit Internal SMKP 2026 (Demo)', Tahun: 2026, Jenis: 'Internal', JumlahLokasi: 4, LingkupLokasi: 'Workshop; Gudang Suku Cadang; Laboratorium; Kantor', TglMulai: dayStr(-14), TglSelesai: dayStr(14) } }] }); if (!r.success) throw new Error(r.message);
    call('setStatus', LT, { id: A, status: 'Berjalan' });
    x.upsertRows_('Penugasan', [
      { ID: 'pg1', AuditID: A, Email: 'auditor@demo.id', Nama: 'Andi Pratama', Peran: 'Auditor' },
      { ID: 'pg2', AuditID: A, Email: 'lead@demo.id', Nama: 'Rina Lestari', Peran: 'Lead Auditor' }]);
    x.upsertRows_('Pertemuan', [
      { ID: 'pt1', AuditID: A, Jenis: 'Pembukaan', Tanggal: dayStr(-14), Tempat: 'Ruang Rapat Utama', Catatan: 'Opening meeting audit internal SMKP 2026.' },
      { ID: 'pt2', AuditID: A, Jenis: 'Penutupan', Tanggal: dayStr(14), Tempat: 'Ruang Rapat Utama', Catatan: '' }]);
    // Skor fiktif untuk butir (sebagian dibiarkan kosong agar bisa dicoba)
    const ks = x.readTable_('M_Kriteria', true).filter(k => Number(k.Unit) && Number(k.Aktif) !== 0).sort((a, b) => a.Urutan - b.Urutan);
    const items = []; let na = 0;
    ks.forEach(k => {
      const mx = Number(k.NilaiMaks) || 0, sub = String(k.Kode).split('.').slice(0, 2).join('.'), el = String(k.Kode).split('.')[0];
      const isi = el === 'IV' ? 0.62 : 0.88; if (rnd() > isi) return;
      let v; if (sub === 'IV.4') v = Math.floor(rnd() * Math.max(1, mx / 2)); else v = rnd() < 0.55 ? mx : Math.max(0, mx - 1 - (rnd() < 0.25 ? 1 : 0));
      const rec = { ID: A + '|' + k.Kode, AuditID: A, Kode: k.Kode, Nilai: v, Selesai: rnd() < 0.5 ? 1 : 0, NA: 0, Catatan: '' };
      if (na < 2 && el === 'VII' && rnd() < 0.5) { na++; Object.assign(rec, { Nilai: '', NA: 1, AlasanNA: 'Tidak ada kegiatan terkait di lokasi audit.', Selesai: 1 }); }
      if (rnd() < 0.12) rec.Catatan = 'Dokumen diperiksa sampling; bukti tersedia di folder SMKP.';
      items.push({ t: 'Penilaian', r: rec });
    });
    r = call('save', AT, { items: items }); if (!r.success) throw new Error('seed nilai: ' + r.message);
    const cari = (re, fb) => { const k = ks.filter(q => re.test(q.Nama))[0]; return (k || ks.filter(q => String(q.Kode).indexOf(fb) === 0)[0] || ks[0]).Kode; };
    const T = [
      { ID: 'tm1', Kode: cari(/kebakaran|tanggap darurat/i, 'IV.3'), Lokasi: 'Gudang Suku Cadang', Departemen: 'Logistik', Uraian: 'Tiga unit APAR di Gudang Suku Cadang tidak dilengkapi tanda penunjuk posisi dan tag inspeksi bulanan belum diperbarui sejak dua bulan terakhir.', Kategori: 'Minor', Why1: 'Tanda penunjuk tidak terpasang', Why2: 'Tidak ada pemilik tugas inspeksi bulanan di area gudang' },
      { ID: 'tm2', Kode: cari(/kimia|B3|bahan berbahaya/i, 'IV.3'), Lokasi: 'Laboratorium', Departemen: 'Laboratorium', Uraian: 'Lemari penyimpanan bahan kimia di Laboratorium belum dilengkapi lembar data keselamatan (SDS) terbaru dan label GHS tidak terpasang pada 6 dari 14 wadah.', Kategori: 'Mayor' },
      { ID: 'tm3', Kode: cari(/pelindung diri|APD/i, 'IV.3'), Lokasi: 'Workshop', Departemen: 'Workshop', Uraian: 'Pekerja subkontraktor di area pencucian komponen tidak menggunakan sarung tangan yang sesuai dengan jenis bahaya yang dihadapi.', Kategori: 'Minor' },
      { ID: 'tm4', Kode: cari(/prosedur|izin kerja/i, 'IV.1'), Lokasi: 'Workshop', Departemen: 'Workshop', Uraian: 'Ditemukan pekerja bekerja pada ketinggian di atas 2 meter tanpa full body harness; kondisi ini tidak sesuai dengan penerapan Golden Rule perusahaan tentang bekerja di ketinggian.', Persyaratan: 'Golden Rule: bekerja di ketinggian', Kategori: 'Kritikal', Tenggat: dayStr(-3) },
      { ID: 'tm5', Kode: cari(/kompetensi|pelatihan|pengawas/i, 'III'), Lokasi: 'Workshop', Departemen: 'Workshop', Uraian: 'Matriks kompetensi operator crane belum diperbarui; 2 dari 9 operator belum memiliki SIO yang masih berlaku.', Kategori: 'Minor' },
      { ID: 'tm6', Kode: cari(/ergonomi/i, 'IV.3'), Lokasi: 'Kantor', Departemen: 'Administrasi', Uraian: 'Peluang perbaikan: stasiun kerja administrasi belum memiliki asesmen ergonomi berkala.', Kategori: 'OFI' }
    ].map(t => ({ t: 'Temuan', r: Object.assign({ AuditID: A, Persyaratan: 'Elemen ' + t.Kode }, t) }));
    T.forEach(t => { const q = call('save', LT, { items: [t] }); if (!q.success) throw new Error('seed temuan: ' + q.message); });
    r = call('save', AT, { items: [{ t: 'Temuan', r: { ID: 'tm7', AuditID: A, Kode: cari(/insiden|kecelakaan|investigasi/i, 'V'), Lokasi: 'Kantor', Departemen: 'HSE', Uraian: 'Laporan near miss bulan lalu belum ditindaklanjuti dalam batas waktu tujuh hari yang ditetapkan prosedur.' } }] }); if (!r.success) throw new Error('seed temuan auditor: ' + r.message);
    r = call('save', LT, { items: [
      { t: 'Tindak_Lanjut', r: { ID: 'pc1', TemuanID: 'tm1', AuditID: A, Koreksi: 'Pasang tanda penunjuk posisi APAR dan perbarui tag inspeksi.', Korektif: 'Tetapkan petugas inspeksi bulanan per area dan masukkan ke checklist rutin.', PIC: 'Sari Wulandari', PICEmail: 'auditee@demo.id', Target: dayStr(10), Status: 'Direncanakan' } },
      { t: 'Tindak_Lanjut', r: { ID: 'pc2', TemuanID: 'tm2', AuditID: A, Koreksi: 'Lengkapi SDS dan pasang label GHS pada seluruh wadah.', Korektif: 'Audit bulanan penyimpanan bahan kimia oleh HSE.', PIC: 'Sari Wulandari', PICEmail: 'auditee@demo.id', Target: dayStr(7), Status: 'Direncanakan' } },
      { t: 'Tindak_Lanjut', r: { ID: 'pc4', TemuanID: 'tm4', AuditID: A, Koreksi: 'Hentikan pekerjaan, wajibkan full body harness dan titik jangkar.', Korektif: 'Pelatihan ulang bekerja di ketinggian dan inspeksi pengawas harian.', PIC: 'Sari Wulandari', PICEmail: 'auditee@demo.id', Target: dayStr(-1), Status: 'Direncanakan' } }] });
    if (!r.success) throw new Error('seed PICA: ' + r.message);
    x.upsertRows_('Tindak_Lanjut', [{ ID: 'pc3', TemuanID: 'tm3', AuditID: A, Koreksi: 'Sediakan sarung tangan tahan kimia di area pencucian.', Korektif: 'Masukkan jenis APD per area ke induksi subkontraktor.', PIC: 'Sari Wulandari', PICEmail: 'auditee@demo.id', Target: dayStr(-5), Status: 'Terverifikasi', VerifOleh: 'lead@demo.id', VerifTS: dayStr(-1) + 'T09:00:00', Oleh: 'auditee@demo.id', TS: dayStr(-4) + 'T10:00:00' }]);
    x.upsertRows_('Temuan', [{ ID: 'tm3', Status: 'Closed' }]);
    x.upsertRows_('Praktik_Baik', [
      { ID: 'pb1', AuditID: A, Kode: cari(/komunikasi|konsultasi|partisipasi/i, 'II'), Uraian: 'Safety talk harian berbasis tugas dengan daftar hadir digital sudah berjalan konsisten di seluruh shift.', Lokasi: 'Workshop' },
      { ID: 'pb2', AuditID: A, Kode: cari(/inspeksi/i, 'V'), Uraian: 'Inspeksi bulanan alat pemadam dan P3K terjadwal dan terdokumentasi rapi di kantor.', Lokasi: 'Kantor' }]);
  }

  function start() {
    try { if (navigator.serviceWorker) navigator.serviceWorker.register = () => Promise.resolve(); } catch (e) { }
    try { Object.keys(localStorage).filter(k => /^iasmkp/.test(k) && k !== 'iasmkp_catatan').forEach(k => localStorage.removeItem(k)); } catch (e) { }
    return Promise.resolve().then(() => {
      const env = GasMock.boot(window.__gasFactory); seed(env); window.__demoEnv = env;
      const realFetch = window.fetch.bind(window);
      window.fetch = function (url, opt) {
        if (String(url).indexOf(GAS) !== 0) return realFetch(url, opt);
        return new Promise(res => setTimeout(() => {
          let out;
          try {
            if (opt && opt.method === 'POST') out = env.x.doPost({ postData: { contents: opt.body } }).s;
            else { const q = {}; new URL(url).searchParams.forEach((v, k) => { q[k] = v; }); out = env.x.doGet({ parameter: q }).s; }
          } catch (e) { out = JSON.stringify({ success: false, message: 'Demo: ' + e.message }); }
          res(new Response(out, { status: 200, headers: { 'Content-Type': 'application/json' } }));
        }, 60 + Math.random() * 90));
      };
    });
  }

  /* Penanda mode demo + masuk cepat per peran */
  function ui() {
    const bar = document.createElement('div');
    bar.style.cssText = 'position:fixed;left:max(10px,env(safe-area-inset-left,0px));bottom:calc(12px + env(safe-area-inset-bottom,0px));z-index:9999;background:#7a3e00;color:#fff;font:700 11px/1.2 system-ui,sans-serif;padding:5px 6px 5px 10px;border-radius:999px;display:flex;gap:8px;align-items:center;box-shadow:0 2px 10px rgba(0,0,0,.3)';
    bar.innerHTML = '<span>DEMO · data fiktif</span><button type="button" id="demoReset" title="Muat ulang data demo dari awal" style="background:#fff;color:#7a3e00;border:0;border-radius:999px;padding:3px 9px;font:700 11px system-ui;cursor:pointer">Reset</button>';
    const geser = () => { bar.style.bottom = (innerWidth < 900 ? 'calc(78px + env(safe-area-inset-bottom,0px))' : 'calc(12px + env(safe-area-inset-bottom,0px))'); }; geser(); addEventListener('resize', geser);
    document.body.appendChild(bar); bar.querySelector('#demoReset').onclick = () => location.reload();
    const put = () => {
      const f = document.querySelector('#view-login form, #view-login .login-form, #view-login'); if (!f || document.getElementById('demoQuick')) return !!document.getElementById('demoQuick');
      const box = document.createElement('div'); box.id = 'demoQuick'; box.style.cssText = 'margin:0 0 16px;padding:12px;border:1px dashed #c26a00;border-radius:10px;background:rgba(255,170,60,.12);font-size:13px';
      box.innerHTML = '<div style="font-weight:700;margin-bottom:6px">Coba sebagai peran (klik untuk masuk)</div><div style="display:grid;gap:6px">' + AKUN.map((a, i) => '<button type="button" data-i="' + i + '" style="text-align:left;padding:8px 10px;border-radius:8px;border:1px solid #d8c3a0;background:#fff;color:#222;cursor:pointer;min-height:44px"><b>' + a[4] + '</b> — ' + a[1] + '<br><span style="opacity:.7;font-size:12px">' + a[5] + '</span></button>').join('') + '</div>';
      f.insertBefore(box, f.firstChild);
      box.querySelectorAll('button').forEach(b => b.onclick = () => { const a = AKUN[b.dataset.i], e = document.querySelector('#lgEmail'), p = document.querySelector('#lgPass'); e.value = a[0]; p.value = PW; e.dispatchEvent(new Event('input', { bubbles: true })); p.dispatchEvent(new Event('input', { bubbles: true })); (document.querySelector('#lgBtn') || document.querySelector('#view-login button[type=submit]')).click(); });
      return true;
    };
    new MutationObserver(put).observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['hidden'] }); put();
  }

  window.__demoReady = start().then(() => { ui(); }).catch(e => { document.body.insertAdjacentHTML('afterbegin', '<pre style="padding:16px;color:#b00">Demo gagal dimulai: ' + e.message + '</pre>'); throw e; });
})();
