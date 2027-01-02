/* Dibuat otomatis dari folder backend. Jangan disunting. Hanya dimuat dalam mode demo. */
window.DemoBackend = function (G) {
var SpreadsheetApp = G.SpreadsheetApp, CacheService = G.CacheService, PropertiesService = G.PropertiesService, LockService = G.LockService, Utilities = G.Utilities, ContentService = G.ContentService, Session = G.Session, UrlFetchApp = G.UrlFetchApp, MailApp = G.MailApp, DriveApp = G.DriveApp, ScriptApp = G.ScriptApp, Logger = G.Logger, Date = G.Date;
/* Config.gs */
/* ============================================================================
 * Config.gs — Aturan tetap APM Multi Pos: skema tab, paket, peran, dan pesan bawaan.
 * Tidak ada rahasia di berkas ini. Rahasia hanya di Script Properties.
 * ========================================================================== */
var APP_VERSI = '1.3.0';
var APP_NAMA = 'APM Multi Pos';

/* Skema tab. Kolom berakhiran ":n" = angka, lainnya disimpan sebagai teks. */
var SKEMA_PUSAT = {
  Tenant: 'id kode nama_usaha jenis_usaha status file_id folder_id zona_waktu paket_id no_wa terakhir_aktif_at dibuat_at',
  Pengguna: 'id email nama no_wa hash_sandi salt iterasi:n verifikasi_at mode_tampilan gagal_login:n kunci_sampai versi_sesi:n platform:n status dibuat_at foto_file_id',
  Keanggotaan: 'id tenant_id pengguna_id peran izin_tambahan warna_pribadi status dibuat_at',
  Undangan: 'id tenant_id email peran token_hash berakhir_at status dibuat_at',
  Perangkat: 'id tenant_id pengguna_id nama_perangkat terakhir_at status',
  Paket: 'id nama harga_bulanan:n harga_tahunan:n status_jual versi:n keterangan urutan:n berlaku_sejak',
  Paket_Fitur: 'id paket_id versi:n kunci_fitur aktif:n batas:n',
  Langganan: 'id tenant_id paket_id versi_paket:n siklus mulai_at berakhir_at status berhenti:n',
  Tagihan: 'id nomor tenant_id paket_id siklus harga:n kode_unik:n nominal:n status jatuh_tempo bukti_file_id bukti_at diverifikasi_oleh dibayar_at no_kwitansi catatan dibuat_at',
  Kuota_Ringkas: 'id tenant_id periode penjualan:n wo:n produk:n akun:n lampiran_byte:n jumlah_sel:n dihitung_at',
  Daftar_Tunggu: 'id nama_usaha jenis_usaha email no_wa status dibuat_at',
  Prospek: 'id nama no_wa nama_usaha paket catatan status dibuat_at',
  Tiket: 'id nomor tenant_id kategori tingkat judul isi status dibuat_oleh dibuat_at diperbarui_at',
  Pesan_Tiket: 'id tiket_id dari nama isi waktu',
  Izin_Dukungan: 'id tenant_id alasan diminta_oleh disetujui_oleh jam:n mulai_at berakhir_at status dibuat_at',
  Antrean_Pesan: 'id tenant_id kanal tujuan nama subjek isi kejadian prioritas:n status percobaan:n respon kirim_setelah dibuat_at dikirim_at',
  Catatan_Backup: 'id tenant_id nama file_backup_id jumlah_baris:n status pesan dibuat_at',
  Catatan_Galat: 'id aksi pesan jumlah:n waktu',
  Ingat_Kirim: 'id kunci waktu',
  Audit_Platform: 'id pelaku_id aksi objek tenant_id ringkasan waktu',
  Pengaturan_Platform: 'id nilai',
  Urut: 'id nilai:n'
};
var SKEMA_TOKO = {
  Profil_Toko: 'id nilai',
  Kategori: 'id nama urutan:n status',
  Produk: 'id jenis sku barcode nama kategori_id satuan harga_jual:n hpp_rata:n stok:n foto_file_id status versi:n diubah_at',
  Mutasi_Stok: 'id produk_id jenis qty_masuk:n qty_keluar:n sisa:n hpp:n ref_jenis ref_id ref_nomor alasan oleh waktu',
  Penjualan: 'id nomor kunci_unik shift_id kasir_id kasir pelanggan_id pelanggan wo_id subtotal:n diskon:n pajak:n pembulatan:n total:n hpp:n metode status status_tulis isi_sementara token_struk dibuat_at final_at',
  Item_Penjualan: 'id penjualan_id produk_id nama jenis qty:n harga:n diskon:n hpp:n subtotal:n qty_refund:n waktu',
  Pembayaran: 'id penjualan_id metode nominal:n diterima:n kembali:n status diverifikasi_oleh waktu',
  Refund: 'id nomor penjualan_id kunci_unik shift_id metode alasan nominal:n hpp:n oleh waktu',
  Item_Refund: 'id refund_id item_penjualan_id produk_id qty:n nominal:n kembali_stok:n',
  Shift: 'id kasir_id kasir kas_awal:n buka_at tutup_at kas_harapan:n kas_fisik:n selisih:n alasan ringkasan status',
  Kas: 'id shift_id jenis nominal:n keterangan oleh waktu',
  Supplier: 'id nama no_wa alamat catatan status',
  Pembelian: 'id nomor supplier_id status total:n catatan dibuat_oleh dibuat_at diterima_at',
  Item_Pembelian: 'id pembelian_id produk_id nama qty_pesan:n qty_terima:n qty_retur:n harga_beli:n',
  Opname: 'id nomor status isi oleh waktu',
  Pelanggan: 'id nama no_wa email alamat catatan tag tolak_pesan:n status dibuat_at',
  Interaksi: 'id pelanggan_id kanal ringkasan oleh waktu',
  Kendaraan: 'id pelanggan_id jenis merek model tahun no_polisi no_rangka bahan_bakar odometer:n catatan riwayat_pemilik status',
  Work_Order: 'id nomor kendaraan_id pelanggan_id keluhan odometer:n mekanik_id mekanik status estimasi_aktif_id total:n penjualan_id perkiraan_selesai catatan masuk_at mulai_at selesai_at serah_at',
  Estimasi: 'id wo_id versi:n total:n status cara_setuju disetujui_oleh bukti_file_id disetujui_at dibuat_at',
  Item_Estimasi: 'id estimasi_id jenis produk_id nama qty:n harga:n subtotal:n',
  Pemakaian_Part: 'id wo_id produk_id nama qty:n hpp:n oleh waktu',
  Foto_WO: 'id wo_id tahap file_id keterangan waktu',
  Aktivitas_WO: 'id wo_id teks oleh waktu',
  Kuota: 'id penjualan:n wo:n',
  Urut: 'id nilai:n',
  Audit: 'id pelaku aksi objek objek_id ringkasan waktu'
};
/* Tab transaksi yang terus membesar: hanya N baris terakhir yang dimuat ke memori. Data lebih lama dibaca langsung saat diminta laporan. */
var JENDELA = { Penjualan: 3000, Item_Penjualan: 8000, Pembayaran: 3000, Mutasi_Stok: 5000, Audit: 400, Kas: 2000, Refund: 1000, Item_Refund: 2000, Aktivitas_WO: 3000, Antrean_Pesan: 800, Audit_Platform: 400, Interaksi: 1500 };
/* Tab Pusat yang tidak memengaruhi tampilan toko: menulisnya tidak membatalkan cache toko lain. */
var DIAM = { Antrean_Pesan: 1, Audit_Platform: 1, Catatan_Backup: 1, Catatan_Galat: 1, Ingat_Kirim: 1, Kuota_Ringkas: 1, Prospek: 1 };

var FITUR = {
  barcode: 'Barcode', printer: 'Printer struk', diskon_pajak: 'Diskon & pajak', shift: 'Shift kasir', staf: 'Akun staf', pembelian: 'Pembelian & opname',
  laba: 'Laporan laba kotor', bengkel: 'Work order bengkel', wa_otomatis: 'WhatsApp otomatis', warna_staf: 'Warna pribadi staf', excel_pdf: 'Excel & PDF'
};
var BATAS = { akun: 'Akun', perangkat: 'Perangkat', produk: 'Produk/jasa', penjualan: 'Penjualan per bulan', wo: 'Work order per bulan', lampiran_mb: 'Lampiran (MB)' };
var PAKET_AWAL = [
  { id: 'FREE', nama: 'Free', b: 0, t: 0, s: 'DIJUAL', ket: 'Untuk usaha yang baru mulai', batas: { akun: 1, perangkat: 1, produk: 50, penjualan: 100, wo: 0, lampiran_mb: 25 }, fitur: '' },
  { id: 'BASIC', nama: 'Basic', b: 79000, t: 869000, s: 'DIJUAL', ket: 'Untuk toko dan bengkel yang sudah berjalan', batas: { akun: 3, perangkat: 2, produk: 500, penjualan: 1000, wo: 100, lampiran_mb: 250 }, fitur: 'barcode printer diskon_pajak shift staf pembelian laba bengkel wa_otomatis warna_staf' },
  { id: 'SILVER', nama: 'Silver', b: 169000, t: 1859000, s: 'SEGERA', ket: 'Ekspor Excel & PDF, riwayat servis lengkap', batas: { akun: 8, perangkat: 5, produk: 2000, penjualan: 3500, wo: 350, lampiran_mb: 1024 }, fitur: 'barcode printer diskon_pajak shift staf pembelian laba bengkel wa_otomatis warna_staf excel_pdf' },
  { id: 'GOLD', nama: 'Gold', b: 349000, t: 3839000, s: 'SEGERA', ket: 'Banyak cabang dan QRIS otomatis', batas: { akun: 20, perangkat: 12, produk: 10000, penjualan: 10000, wo: 1000, lampiran_mb: 5120 }, fitur: 'barcode printer diskon_pajak shift staf pembelian laba bengkel wa_otomatis warna_staf excel_pdf' }
];
var PERAN = { PEMILIK: 'Pemilik', KASIR: 'Kasir', GUDANG: 'Gudang', MEKANIK: 'Mekanik' };
var IZIN = { diskon: 'Boleh memberi diskon', refund: 'Boleh refund', verifikasi: 'Boleh verifikasi QRIS/transfer', part: 'Boleh mencatat suku cadang WO' };
var ZONA = { WIB: 7, WITA: 8, WIT: 9 };
var KATEGORI_AWAL = { RETAIL: ['Makanan', 'Minuman', 'Kebutuhan Rumah', 'Lainnya'], BENGKEL: ['Oli', 'Ban', 'Rem', 'Kelistrikan', 'Mesin', 'Jasa Servis'] };
var JENIS_USAHA = { RETAIL: 'Toko/Retail', BENGKEL_MOTOR: 'Bengkel Motor', BENGKEL_MOBIL: 'Bengkel Mobil', LAINNYA: 'Lainnya' };
var KUNCI_PROFIL_BAWAAN = { alamat: '', no_wa: '', logo_file_id: '', qris_file_id: '', rekening: '', warna_merek: '#4452F3', izinkan_warna_staf: '0', pajak_persen: '0', pajak_termasuk: '0', pembulatan: '0',
  struk_atas: '', struk_bawah: 'Terima kasih atas kunjungan Anda', struk_lebar: '58', struk_template: '', wajib_shift: '1', lampiran_byte: '0', panduan_selesai: '', notif_matriks: '', notif_wa: '0', notif_email: '0' };

/* Urutan status work order. Kunci = status sekarang, nilai = status yang boleh dituju. */
var ALUR_WO = {
  MASUK: ['DIAGNOSA', 'BATAL'], DIAGNOSA: ['MENUNGGU_SETUJU', 'BATAL'], MENUNGGU_SETUJU: ['DISETUJUI', 'DIAGNOSA', 'BATAL'], DISETUJUI: ['DIKERJAKAN', 'BATAL'],
  DIKERJAKAN: ['TUNGGU_PART', 'MENUNGGU_SETUJU', 'SIAP_DIAMBIL', 'BATAL'], TUNGGU_PART: ['DIKERJAKAN', 'BATAL'], SIAP_DIAMBIL: ['SELESAI', 'DIKERJAKAN'], SELESAI: [], BATAL: []
};
var LABEL_WO = { MASUK: 'Masuk', DIAGNOSA: 'Diagnosa', MENUNGGU_SETUJU: 'Menunggu Setuju', DISETUJUI: 'Disetujui', DIKERJAKAN: 'Dikerjakan', TUNGGU_PART: 'Tunggu Part', SIAP_DIAMBIL: 'Siap Diambil', SELESAI: 'Diserahkan', BATAL: 'Dibatalkan' };

/* Kejadian yang memicu pesan ke pelanggan toko (bisa diubah pemilik) */
var KEJADIAN_TOKO = {
  WO_MASUK: { label: 'Kendaraan diterima', wa: 1, email: 0, pesan: 'Halo {nama}, kendaraan {kendaraan} ({nopol}) sudah kami terima dengan nomor {nomor}. Kami kabari setelah diperiksa.\n{toko}' },
  WO_ESTIMASI: { label: 'Estimasi menunggu persetujuan', wa: 1, email: 1, pesan: 'Halo {nama}, estimasi servis {nopol} ({nomor}) sebesar {total}:\n{rincian}\nBalas SETUJU bila boleh kami kerjakan.\n{toko}' },
  WO_SIAP: { label: 'Kendaraan siap diambil', wa: 1, email: 1, pesan: 'Halo {nama}, kendaraan {nopol} ({nomor}) sudah selesai dan siap diambil. Total {total}.\n{toko}' },
  STRUK: { label: 'Struk digital setelah lunas', wa: 0, email: 0, pesan: 'Halo {nama}, terima kasih sudah berbelanja di {toko}. Struk {nomor} sebesar {total}: {tautan}' }
};
/* Pesan dari APM ke pemilik toko */
var KEJADIAN_APM = {
  KODE_EMAIL: { p: 1, s: 'Kode ganti email APM Multi Pos', i: 'Halo {nama},\n\nKode untuk memakai alamat email ini di akun Anda: {kode}\n\nKode berlaku 10 menit. Abaikan email ini bila Anda tidak memintanya.' },
  EMAIL_DIGANTI: { p: 1, s: 'Email akun Anda diganti', i: 'Halo {nama},\n\nEmail masuk akun APM Multi Pos Anda diganti menjadi {baru}. Bila ini bukan Anda, segera hubungi pemilik toko atau Tim APM.' },
  VERIFIKASI: { p: 1, s: 'Verifikasi email APM Multi Pos', i: 'Halo {nama},\n\nKlik tautan ini untuk membuka toko {toko}:\n{tautan}\n\nTautan berlaku 24 jam. Abaikan email ini bila Anda tidak mendaftar.' },
  RESET: { p: 1, s: 'Atur ulang kata sandi', i: 'Halo {nama},\n\nBuka tautan ini untuk membuat kata sandi baru:\n{tautan}\n\nTautan berlaku 30 menit dan hanya bisa dipakai sekali.' },
  UNDANGAN: { p: 1, s: 'Undangan bergabung ke {toko}', i: 'Halo,\n\n{toko} mengundang Anda sebagai {peran}. Terima undangan di sini:\n{tautan}\n\nUndangan berlaku 7 hari.' },
  TUNGGU: { p: 3, s: 'Anda masuk daftar tunggu', i: 'Halo,\n\nTempat untuk toko baru sedang penuh. {toko} sudah masuk daftar tunggu dan akan kami kabari lewat email begitu ada tempat.' },
  TEMPAT: { p: 2, s: 'Tempat untuk {toko} sudah tersedia', i: 'Halo,\n\nTempat untuk {toko} sudah tersedia. Daftar sekarang di sini:\n{tautan}' },
  TAGIHAN: { p: 2, s: 'Tagihan {nomor}', i: 'Halo {nama},\n\nTagihan {nomor} untuk paket {paket} sebesar {nominal}. Transfer harus sama persis sampai 3 angka terakhir.\nBayar dan unggah bukti di sini:\n{tautan}' },
  LUNAS: { p: 2, s: 'Pembayaran {nomor} diterima', i: 'Halo {nama},\n\nPembayaran {nomor} sebesar {nominal} sudah kami terima. Paket {paket} aktif sampai {sampai}.\nNomor kwitansi: {kwitansi}' },
  TOLAK: { p: 2, s: 'Bukti pembayaran {nomor} belum cocok', i: 'Halo {nama},\n\nBukti pembayaran {nomor} belum bisa kami terima.\nAlasan: {catatan}\nSilakan unggah ulang di sini:\n{tautan}' },
  INGAT: { p: 2, s: 'Paket {paket} berakhir {hari} hari lagi', i: 'Halo {nama},\n\nPaket {paket} untuk {toko} berakhir pada {sampai}. Perpanjang di sini:\n{tautan}\n\nData Anda tetap aman walau paket berakhir.' },
  TIKET: { p: 2, s: 'Balasan tiket {nomor}', i: 'Halo {nama},\n\nTiket {nomor} sudah kami balas:\n{isi}\n\nBuka di sini:\n{tautan}' }
};

/* Inti.gs */
/* ============================================================================
 * Inti.gs — Pintu masuk API, mesin data Google Sheets (banyak file), cache berlapis,
 * kunci tulis, kriptografi. Pola gas-scale-turbo2 yang diperluas untuk satu file per toko.
 * ========================================================================== */
var _PROP = null; var _PROP_UBAH = {}; var _F = {}; var _NQ = 0; var _KINI = 0; var _DALAM = false;
var A = {};                                                    // registry aksi: { tulis, publik, peran, fitur, cache, terbatas, platform, fn }

/* ---------- Script Properties: satu pintu, dibaca sekali per eksekusi ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k, d) { if (!_PROP) _PROP = props_().getProperties(); var v = _PROP[k]; return v === undefined || v === null || v === '' ? (d === undefined ? '' : d) : v; }
function setProp_(k, v) { props_().setProperty(k, String(v)); if (_PROP) _PROP[k] = String(v); }
function delProp_(k) { props_().deleteProperty(k); if (_PROP) delete _PROP[k]; }

/* ---------- Waktu ---------- */
function kini_() { return new Date().toISOString(); }
function tglLokal_(iso, z) { return new Date(new Date(iso).getTime() + z * 3600000).toISOString().slice(0, 10); }
function jamLokal_(iso, z) { return new Date(new Date(iso).getTime() + z * 3600000).toISOString().slice(11, 16); }
function awalHari_(tgl, z) { return new Date(new Date(tgl + 'T00:00:00.000Z').getTime() - z * 3600000).toISOString(); }
function akhirHari_(tgl, z) { return new Date(new Date(tgl + 'T23:59:59.999Z').getTime() - z * 3600000).toISOString(); }
function tambahHari_(tgl, n) { return new Date(new Date(tgl + 'T00:00:00.000Z').getTime() + n * 86400000).toISOString().slice(0, 10); }
function tambahBulan_(iso, n) { var d = new Date(iso), h = d.getUTCDate(); d.setUTCDate(1); d.setUTCMonth(d.getUTCMonth() + n); var akhir = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate(); d.setUTCDate(Math.min(h, akhir)); return d.toISOString(); }
var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
function tglIndo_(iso, z) { var t = tglLokal_(iso, z === undefined ? 8 : z).split('-'); return +t[2] + ' ' + BLN[t[1] - 1] + ' ' + t[0]; }
function rp_(n) { n = Math.round(Number(n) || 0); return (n < 0 ? '-' : '') + 'Rp' + String(Math.abs(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/* ---------- Kriptografi ---------- */
function uid_() { return Utilities.getUuid(); }
function acak_(n) { var h = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789', s = ''; while (s.length < n) Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid()).forEach(function (b) { if (s.length < n) s += h[(b & 255) % h.length]; }); return s; }
function rahasia_(k) { var s = prop_(k); if (!s) { s = acak_(64); setProp_(k, s); } return s; }
function hmac_(s, k) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, rahasia_(k || 'SESSION_SECRET'))).replace(/=+$/, ''); }
function hashTeks_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)).replace(/=+$/, ''); }
function hashSandi_(sandi, salt, n) { var k = salt + rahasia_('PEPPER'), h = String(sandi); for (var i = 0; i < n; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, k)); return h; }
function sama_(a, b) { a = String(a); b = String(b); if (a.length !== b.length) return false; var r = 0; for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i); return r === 0; }
function b64url_(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function dariB64url_(s) { while (s.length % 4) s += '='; return Utilities.newBlob(Utilities.base64DecodeWebSafe(s)).getDataAsString(); }
function samarkan_(v) { v = String(v || ''); return !v ? '' : v.length <= 8 ? '••••••' : v.slice(0, 4) + '••••••' + v.slice(-3); }

/* ---------- Galat yang aman dibaca pengguna ---------- */
function galat_(kode, pesan, kolom) { var e = new Error(pesan); e.kode = kode; e.kolom = kolom || null; return e; }
function wajib_(p, daftar) { var k = {}; Object.keys(daftar).forEach(function (f) { if (p[f] === undefined || p[f] === null || String(p[f]).trim() === '') k[f] = daftar[f] + ' wajib diisi'; }); if (Object.keys(k).length) throw galat_('ISIAN', k[Object.keys(k)[0]], k); }
function teks_(v, maks) { return String(v === undefined || v === null ? '' : v).trim().slice(0, maks || 200); }
function angka_(v, min, maks) { var n = Number(v); if (!isFinite(n)) n = 0; if (min !== undefined && n < min) n = min; if (maks !== undefined && n > maks) n = maks; return n; }
function bulat3_(n) { return Math.round(n * 1000) / 1000; }
function hp_(v) { var s = String(v || '').replace(/[^\d]/g, ''); if (s.indexOf('62') === 0) s = '0' + s.slice(2); else if (s && s[0] === '8') s = '0' + s; return s; }
function hpSah_(v) { return /^08\d{7,12}$/.test(hp_(v)); }
function hp62_(v) { return '62' + hp_(v).slice(1); }
function emailSah_(v) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(v || '')); }

/* ---------- Cache besar (nilai dipecah 90 KB) ---------- */
var CacheX = {
  c: function () { return CacheService.getScriptCache(); },
  get: function (k) {
    try {
      var c = this.c(), h = c.get(k); if (h === null) return null; if (h.indexOf('__n:') !== 0) return JSON.parse(h);
      var n = +h.slice(4).split('|')[0], cap = h.split('|')[1], ks = []; for (var i = 0; i < n; i++) ks.push(k + '#' + cap + i);
      var m = c.getAll(ks), s = ''; for (i = 0; i < n; i++) { if (m[ks[i]] === undefined || m[ks[i]] === null) return null; s += m[ks[i]]; } return JSON.parse(s);
    } catch (e) { return null; }
  },
  put: function (k, v, ttl) {
    try {
      var s = JSON.stringify(v), c = this.c(), Z = 90000; if (s.length <= Z) { c.put(k, s, ttl); return true; }
      var n = Math.ceil(s.length / Z), cap = acak_(4), m = {}; if (n > 30) return false; for (var i = 0; i < n; i++) m[k + '#' + cap + i] = s.substr(i * Z, Z);
      c.putAll(m, ttl); c.put(k, '__n:' + n + '|' + cap, ttl); return true;                     // kepala ditulis terakhir
    } catch (e) { return false; }
  }
};

/* ---------- Mesin data: satu objek Berkas_ per file spreadsheet ----------
 * Tab dimuat utuh ke memori (atau N baris terakhir), disimpan di cache sebagai DASAR + EKOR.
 * Tulis hanya menambah EKOR, jadi menyimpan 1 transaksi tidak menulis ulang cache besar.
 * Penanda versi berisi 'w:' selama menulis: pembaca saat itu tidak menyimpan hasil setengah jadi. */
function skemaTab_(s, t) { var k = s === 'P' ? SKEMA_PUSAT[t] : SKEMA_TOKO[t]; if (!k) throw new Error('Tab ' + t + ' tidak dikenal.'); if (typeof k !== 'string') return k; var kol = k.split(' ').map(function (x) { var p = x.split(':'); return { n: p[0], a: p[1] === 'n' }; }); if (s === 'P') SKEMA_PUSAT[t] = kol; else SKEMA_TOKO[t] = kol; return kol; }
function Berkas_(id, jenis) { this.id = id; this.jenis = jenis; this.p = id.slice(-10); this.t = {}; this.ub = {}; this.ss = null; this.kotor = {}; }
Berkas_.prototype = {
  _ss: function () { if (!this.ss) this.ss = SpreadsheetApp.openById(this.id); return this.ss; },
  _sh: function (t) { var s = this._ss().getSheetByName(t); if (!s) { s = buatTab_(this._ss(), this.jenis, t); } return s; },
  _kv: function (t) { return 'v_' + this.p + '_' + t; },
  versi: function () { var c = CacheX.c(), k = this._kv('#data'), v = c.get(k); if (!v) { v = acak_(8); c.put(k, v, 21600); } return v; },
  _keObj: function (kol, r) { var o = {}; for (var j = 0; j < kol.length; j++) { var v = r[j]; o[kol[j].n] = kol[j].a ? (Number(v) || 0) : (v === null || v === undefined ? '' : v instanceof Date ? v.toISOString() : String(v).replace(/^'(?=[=+\-@])/, '')); } return o; },
  muat: function (t) {
    if (this.t[t]) return this.t[t];
    var kol = skemaTab_(this.jenis, t), c = CacheX.c(), kv = this._kv(t), v = c.get(kv), self = this, d = null;
    if (v && v.indexOf('b:') === 0) {
      var dasar = CacheX.get('b_' + this.p + '_' + t + '_' + v), ekor = c.get('e_' + this.p + '_' + t + '_' + v);
      if (dasar && ekor !== null) {
        d = { kol: kol, awal: dasar.a, rows: dasar.r.map(function (r) { return self._keObj(kol, r); }), idx: null };
        JSON.parse(ekor).forEach(function (e) { d.rows[e[0] - d.awal] = self._keObj(kol, e[1]); });
      }
    }
    if (!d) {
      var sh = this._sh(t), last = sh.getLastRow(), n = Math.max(0, last - 1), ambil = JENDELA[t] ? Math.min(n, JENDELA[t]) : n, awal = n - ambil;
      var vals = ambil ? sh.getRange(awal + 2, 1, ambil, kol.length).getValues() : [];
      d = { kol: kol, awal: awal, rows: vals.map(function (r) { return self._keObj(kol, r); }), idx: null };
      if (!_DALAM && c.get(kv) === v && !(v && v.indexOf('w:') === 0 && Date.now() - (+v.slice(2)) < 60000)) this._simpanDasar(t, d);
    }
    d.n0 = d.awal + d.rows.length; if (this.ub[t]) this.ub[t].tambah.forEach(function (o) { d.rows.push(o); }); this.t[t] = d; return d;   // baris yang belum ditulis ikut terlihat
  },
  _simpanDasar: function (t, d) {
    var v = 'b:' + acak_(8), self = this;
    if (CacheX.put('b_' + this.p + '_' + t + '_' + v, { a: d.awal, r: d.rows.map(function (o) { return self._baris(d.kol, o); }) }, 21000)) { var c = CacheX.c(); c.put('e_' + this.p + '_' + t + '_' + v, '[]', 21000); c.put(this._kv(t), v, 21000); return v; }
    return '';
  },
  _baris: function (kol, o) { return kol.map(function (k) { var v = o[k.n]; if (k.a) return Number(v) || 0; if (v === undefined || v === null) return ''; if (typeof v === 'object') v = JSON.stringify(v); v = String(v); return v.length > 49000 ? v.slice(0, 49000) : v; }); },
  semua: function (t) { return this.muat(t).rows; },
  cari: function (t, f) { return this.muat(t).rows.filter(f); },
  ambil: function (t, id) { var d = this.muat(t); if (!d.idx) { d.idx = {}; d.rows.forEach(function (r, i) { d.idx[r.id] = i; }); } var i = d.idx[id]; return i === undefined ? null : d.rows[i]; },
  wajib: function (t, id, nama) { var r = this.ambil(t, id); if (!r) throw galat_('TIDAK_ADA', (nama || t.replace(/_/g, ' ')) + ' tidak ditemukan.'); return r; },
  _tandai: function (t) { if (!_DALAM) throw new Error('Menulis ' + t + ' di luar kunci.'); return this.ub[t] = this.ub[t] || { tambah: [], ubah: {} }; },
  /* Tambah tidak perlu memuat isi tab: cukup tahu baris terakhir */
  tambah: function (t, o) { if (!o.id) o.id = uid_(); this._tandai(t).tambah.push(o); var d = this.t[t]; if (d) { if (d.idx) d.idx[o.id] = d.rows.length; d.rows.push(o); } return o; },
  ubah: function (t, id, isi) { var d = this.muat(t), r = this.ambil(t, id); if (!r) throw new Error('Baris ' + id + ' tidak ada di ' + t); Object.keys(isi).forEach(function (k) { r[k] = isi[k]; }); var i = d.idx[id] + d.awal; if (i < d.n0) this._tandai(t).ubah[i] = r; else this._tandai(t); return r; },
  simpan: function (t, id, isi) { return this.ambil(t, id) ? this.ubah(t, id, isi) : this.tambah(t, Object.assign({ id: id }, isi)); },
  /* Tulis semua perubahan. urut: tab yang harus lebih dulu / terakhir ditulis */
  tulis: function (hanya) {
    var self = this, c = CacheX.c(), tabs = Object.keys(this.ub).filter(function (t) { return !hanya || hanya.indexOf(t) > -1; }), adaTampil = false; if (!tabs.length) return;
    tabs.forEach(function (t) {
      var u = self.ub[t], kol = skemaTab_(self.jenis, t), kv = self._kv(t), v = c.get(kv), sh = self._sh(t), d = self.t[t], ops = [];
      if (!DIAM[t]) adaTampil = true; self.kotor[t] = 1;
      c.put(kv, 'w:' + Date.now(), 21000);
      var idx = Object.keys(u.ubah).map(Number).sort(function (a, b) { return a - b; });
      for (var i = 0; i < idx.length; i++) {
        var a = idx[i], b = a; while (i + 1 < idx.length && idx[i + 1] === b + 1) { i++; b = idx[i]; }
        var blok = []; for (var k = a; k <= b; k++) { var br = self._baris(kol, u.ubah[k]); blok.push(br); ops.push([k, br]); }
        sh.getRange(a + 2, 1, blok.length, kol.length).setValues(blok.map(selAman_));
      }
      if (u.tambah.length) {
        var n = d ? d.n0 : Math.max(0, sh.getLastRow() - 1), perlu = n + 1 + u.tambah.length, maks = sh.getMaxRows();
        if (perlu > maks) sh.insertRowsAfter(maks, perlu - maks + 300);
        var baru = u.tambah.map(function (o) { return self._baris(kol, o); });
        sh.getRange(n + 2, 1, baru.length, kol.length).setValues(baru.map(selAman_));
        baru.forEach(function (r, i) { ops.push([n + i, r]); }); if (d) d.n0 = n + baru.length;
      }
      /* write-through: sambung EKOR; bila terlalu panjang, bangun DASAR baru */
      var jadi = 'n:' + acak_(8);
      if (v && v.indexOf('b:') === 0) {
        var ke = 'e_' + self.p + '_' + t + '_' + v, e = c.get(ke);
        if (e !== null) { var s = e === '[]' ? JSON.stringify(ops) : e.slice(0, -1) + ',' + JSON.stringify(ops).slice(1); if (s.length < 80000) { c.put(ke, s, 21000); jadi = v; } else if (d) { var vb = self._simpanDasar(t, d); if (vb) jadi = vb; } }
      } else if (d && d.rows.length < 1500) { var vc = self._simpanDasar(t, d); if (vc) jadi = vc; }
      c.put(kv, jadi, 21000); delete self.ub[t];
    });
    if (adaTampil) c.put(this._kv('#data'), acak_(8), 21600);
  },
  batal: function () { var c = CacheX.c(), s = this; Object.keys(this.kotor).concat(Object.keys(this.kotor).length ? ['#data'] : []).forEach(function (t) { c.remove(s._kv(t)); }); this.ub = {}; this.t = {}; this.kotor = {}; },   // gagal di tengah: cache tab yang tersentuh dibuang
  /* Laporan rentang lama: bila di luar jendela memori, baca seluruh tab langsung (tanpa cache) */
  sejak: function (t, kolWaktu, dari) {
    var d = this.muat(t); if (!d.awal || !d.rows.length || d.rows[0][kolWaktu] <= dari) return d.rows;
    var self = this, sh = this._sh(t), n = sh.getLastRow() - 1; return sh.getRange(2, 1, n, d.kol.length).getValues().map(function (r) { return self._keObj(d.kol, r); });
  }
};
function selAman_(r) { return r.map(function (v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }); }
function buatTab_(ss, jenis, t) {
  var kol = skemaTab_(jenis, t), sh = ss.insertSheet(t); sh.getRange(1, 1, 1, kol.length).setValues([kol.map(function (k) { return k.n; })]).setFontWeight('bold'); sh.setFrozenRows(1);
  var maks = sh.getMaxRows(); kol.forEach(function (k, i) { sh.getRange(2, i + 1, maks - 1, 1).setNumberFormat(k.a ? '0.###' : '@'); }); return sh;
}
function berkas_(id, jenis) { return _F[id] || (_F[id] = new Berkas_(id, jenis)); }
function pusat_() { var id = prop_('PUSAT_ID'); if (!id) throw galat_('BELUM_SETUP', 'Backend belum disiapkan. Jalankan fungsi setupAppEnvironment di editor Apps Script.'); return berkas_(id, 'P'); }

/* ---------- Kunci tulis pendek ---------- */
function kunci_(fn) {
  if (_DALAM) return fn();
  var l = LockService.getScriptLock(); if (!l.tryLock(20000)) throw galat_('SIBUK', 'Server sedang sibuk. Mencoba lagi…');
  _F = {}; _DALAM = true;
  try { var r = fn(); Object.keys(_F).forEach(function (k) { if (_F[k].jenis === 'T') _F[k].tulis(); }); Object.keys(_F).forEach(function (k) { if (_F[k].jenis === 'P') _F[k].tulis(); }); if (Object.keys(_F).some(function (k) { return Object.keys(_F[k].kotor).length; })) SpreadsheetApp.flush(); return r; }   // pastikan tersimpan sebelum kunci dilepas
  catch (e) { Object.keys(_F).forEach(function (k) { _F[k].batal(); }); throw e; }
  finally { _DALAM = false; l.releaseLock(); }
}

/* ---------- Pintu masuk ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.w) { try { hangatkan_(); } catch (x) { } return json_({ ok: true, data: 'hangat' }); }
  return json_({ ok: true, data: { aplikasi: APP_NAMA, versi: APP_VERSI, siap: !!prop_('PUSAT_ID') } });
}
function doPost(e) {
  var t0 = Date.now(), req, res;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: { code: 'ISIAN', message: 'Format permintaan tidak dikenali.' } }); }
  if (req.action === 'batch') {
    res = { ok: true, data: ((req.payload && req.payload.calls) || []).slice(0, 10).map(function (c) { return A[c.action] && !A[c.action].tulis ? jalankan_(c.action, c.payload || {}, req.token) : { ok: false, error: { code: 'ISIAN', message: 'Batch hanya untuk aksi baca.' } }; }) };
  } else {
    var p = req.payload || {}, s = p._sesudah; delete p._sesudah;
    res = jalankan_(req.action, p, req.token);
    if (res.ok && s) res.sesudah = s.slice(0, 6).map(function (c) { return A[c[0]] && !A[c[0]].tulis ? jalankan_(c[0], c[1] || {}, (res.data && res.data.token) || req.token) : { ok: false }; });
  }
  /* Sesi yang masih dipakai diperpanjang sendiri sebelum habis. Perangkat tetap bisa dikeluarkan kapan saja. */
  var o = req.token && req.action !== 'notif.cek' && !(res.error && res.error.code === 'SESI') && bacaToken_(req.token); if (o && (o.k || o.p) && o.x - Date.now() < umurSesi_(o) / 2) res.tokenBaru = buatToken_(o);
  res.ms = Date.now() - t0; res.v = APP_VERSI; if (_NQ) res.nq = _NQ;
  return json_(res);
}
function jalankan_(aksi, p, token) {
  try {
    var a = A[aksi]; if (!a) throw galat_('TIDAK_ADA', 'Aksi tidak dikenal.');
    var ctx = a.publik ? { publik: true } : konteks_(token), segar = p._segar; delete p._segar;
    if (!a.publik) periksa_(a, ctx);
    if (a.cache && !segar) {
      var kunci = 'r_' + hashTeks_([aksi, ctx.publik ? 'publik' : ctx.uid + '.' + ctx.kid + '.' + (ctx.platform ? 1 : 0), ctx.db ? ctx.db.versi() : '', pusat_().versi(), JSON.stringify(p), tglLokal_(kini_(), ctx.z || 8), a.cache > 1 ? Math.floor(Date.now() / a.cache / 1000) : ''].join('|')), hit = CacheX.get(kunci);
      if (hit) return { ok: true, data: hit, cached: true };
      var h = a.fn(ctx, p); CacheX.put(kunci, h, a.cache > 1 ? a.cache : 300); return { ok: true, data: h };
    }
    if (!a.tulis || a.tanpaKunci) return { ok: true, data: a.fn(ctx, p) };
    var hasil = { ok: true, data: kunci_(function () { if (!a.publik) { ctx = konteks_(token); periksa_(a, ctx); if (ctx.db) pulihkanTulis_(ctx.db); } return a.fn(ctx, p); }) };
    if (a.segera) { kirimSegera_(); if (typeof a.segera === 'function') hasil.data = Object.assign({}, hasil.data, a.segera(p)); }
    return hasil;
  } catch (e) {
    if (e.kode) return { ok: false, error: { code: e.kode, message: e.message, fields: e.kolom, data: e.data } };
    try { console.error(aksi + ': ' + (e.stack || e.message)); catatGalat_(aksi, e.message); } catch (x) { }
    return { ok: false, error: { code: 'SERVER', message: 'Ada masalah di server. Coba lagi sebentar. Bila berulang, kirim tiket bantuan.' } };
  }
}
function catatGalat_(aksi, pesan) {
  var c = CacheX.c(), k = 'galat_' + hashTeks_(aksi + pesan).slice(0, 16); if (c.get(k)) return; c.put(k, '1', 300);
  kunci_(function () { pusat_().tambah('Catatan_Galat', { aksi: aksi, pesan: teks_(pesan, 300), jumlah: 1, waktu: kini_() }); });
}

/* ---------- Sesi & hak akses ---------- */
function umurSesi_(o) { return (o.g && !o.p ? 30 * 24 : 12) * 3600000; }                       // g = "tetap masuk di perangkat ini"; Super Admin selalu 12 jam
function buatToken_(isi) { isi.i = Date.now(); isi.x = Date.now() + umurSesi_(isi); var b = b64url_(JSON.stringify(isi)); return b + '.' + hmac_(b); }
function bacaToken_(t) { var b = String(t || '').split('.'); if (b.length !== 2 || !sama_(hmac_(b[0]), b[1])) return null; try { var o = JSON.parse(dariB64url_(b[0])); return o.x > Date.now() ? o : null; } catch (e) { return null; } }
function konteks_(token) {
  var s = bacaToken_(token); if (!s) throw galat_('SESI', 'Sesi berakhir. Silakan masuk lagi.');
  var P = pusat_(), kc = 'c_' + hashTeks_(P.versi() + s.u + (s.k || '') + (s.d || '') + (s.p || '')), k = CacheX.get(kc);
  if (!k) { k = susunKonteks_(P, s); if (!_DALAM) CacheX.put(kc, k, 300); }
  if (k.galat) throw galat_('SESI', k.galat); if (k.vs !== s.v) throw galat_('SESI', 'Sesi sudah diakhiri dari perangkat lain. Silakan masuk lagi.');
  var ctx = Object.assign({}, k); ctx.db = k.file_id ? berkas_(k.file_id, 'T') : null; ctx.P = P; ctx.did = s.d; ctx.ingat = s.g ? 1 : 0; ctx.oleh = k.nama; return ctx;
}
function susunKonteks_(P, s) {
  var u = P.ambil('Pengguna', s.u); if (!u || u.status !== 'AKTIF') return { galat: 'Akun tidak aktif.' };
  var k = { uid: u.id, kid: s.k || '', nama: u.nama, email: u.email, mode: u.mode_tampilan || 'otomatis', vs: u.versi_sesi, platform: u.platform === 1 && s.p === 1, z: 8 };
  if (k.platform || !s.k) { k.perlu2fa = u.platform === 1 && s.p !== 1; return k; }
  var a = P.ambil('Keanggotaan', s.k), t = a && P.ambil('Tenant', a.tenant_id); if (!a || a.status !== 'AKTIF' || a.pengguna_id !== u.id || !t) return { galat: 'Akses Anda ke toko ini sudah dicabut.' };
  var d = s.d && P.ambil('Perangkat', s.d); if (!d || d.status !== 'AKTIF') return { galat: 'Perangkat ini sudah dikeluarkan oleh pemilik toko.' };
  return Object.assign(k, dasarToko_(P, t), { peran: a.peran.split(','), izin: a.izin_tambahan ? JSON.parse(a.izin_tambahan) : {}, warna_pribadi: a.warna_pribadi });
}
function dasarToko_(P, t) {
  var l = P.cari('Langganan', function (x) { return x.tenant_id === t.id; })[0] || { paket_id: 'FREE', versi_paket: 1 }, pk = P.ambil('Paket', l.paket_id), st = 'AKTIF', sisa = null;
  if (l.paket_id !== 'FREE' && l.berakhir_at) {
    sisa = Math.ceil((new Date(l.berakhir_at) - Date.now()) / 86400000);
    if (sisa <= 0) { st = sisa > -7 ? 'TENGGANG' : 'TERBATAS'; if (st === 'TERBATAS' && P.cari('Tagihan', function (x) { return x.tenant_id === t.id && x.status === 'MENUNGGU'; }).length) st = 'TENGGANG'; }
  }
  if (t.status === 'ARSIP') st = 'TERBATAS';
  var f = {}, b = {}; P.semua('Paket_Fitur').forEach(function (x) { if (x.paket_id !== l.paket_id || x.versi !== (l.versi_paket || 1)) return; if (BATAS[x.kunci_fitur]) b[x.kunci_fitur] = x.batas; else f[x.kunci_fitur] = x.aktif; });
  return { tid: t.id, kode: t.kode, toko: t.nama_usaha, jenis: t.jenis_usaha, file_id: t.file_id, folder_id: t.folder_id, z: ZONA[t.zona_waktu] || 8, zona: t.zona_waktu || 'WITA', status: st, sisa: sisa,
    paket: { id: l.paket_id, nama: pk ? pk.nama : l.paket_id, sampai: l.berakhir_at || '', siklus: l.siklus || '', berhenti: l.berhenti || 0 }, fitur: f, batas: b, no_wa: t.no_wa };
}
function periksa_(a, ctx) {
  if (a.platform) { if (!ctx.platform) throw galat_('TOLAK', 'Halaman ini khusus Super Admin.'); return; }
  if (a.bebas) return;
  if (!ctx.tid) throw galat_('TOLAK', ctx.perlu2fa ? 'Masukkan kode autentikator dulu.' : 'Pilih toko dulu.');
  if (a.peran && !punyaPeran_(ctx, a.peran)) throw galat_('TOLAK', 'Peran Anda tidak punya akses untuk ini.');
  if (a.fitur && !ctx.fitur[a.fitur]) throw galat_('PAKET', FITUR[a.fitur] + ' tersedia mulai paket Basic.');
  if (a.tulis && ctx.status === 'TERBATAS' && !a.terbatas) throw galat_('TERBATAS', 'Langganan berakhir. Perpanjang atau pindah ke Free untuk melanjutkan.');
}
function punyaPeran_(ctx, daftar) { return ctx.peran.indexOf('PEMILIK') > -1 || daftar.split(' ').some(function (x) { return ctx.peran.indexOf(x) > -1; }); }
function pemilik_(ctx) { return ctx.peran.indexOf('PEMILIK') > -1; }
function perluIzin_(ctx, k) { if (!pemilik_(ctx) && !ctx.izin[k]) throw galat_('TOLAK', IZIN[k].replace('Boleh', 'Anda belum diizinkan') + '. Minta pemilik toko mengaktifkannya.'); }

/* ---------- Pembantu bersama ---------- */
function profil_(db) { var o = Object.assign({}, KUNCI_PROFIL_BAWAAN); db.semua('Profil_Toko').forEach(function (r) { o[r.id] = r.nilai; }); return o; }
function setProfil_(db, isi) { Object.keys(isi).forEach(function (k) { db.simpan('Profil_Toko', k, { nilai: String(isi[k]) }); }); }
function pengaturan_(k, d) { var r = pusat_().ambil('Pengaturan_Platform', k); return r && r.nilai !== '' ? r.nilai : (d === undefined ? '' : d); }
function nomor_(db, awalan, lebar) { var r = db.ambil('Urut', awalan), n = (r ? r.nilai : 0) + 1; db.simpan('Urut', awalan, { nilai: n }); return awalan + '-' + ('000000' + n).slice(-Math.max(lebar || 3, String(n).length)); }
function audit_(ctx, aksi, objek, id, ringkas) { ctx.db.tambah('Audit', { pelaku: ctx.oleh, aksi: aksi, objek: objek, objek_id: id, ringkasan: teks_(ringkas, 300), waktu: kini_() }); }
function auditP_(ctx, aksi, objek, tid, ringkas) { pusat_().tambah('Audit_Platform', { pelaku_id: ctx.uid || 'SISTEM', aksi: aksi, objek: objek, tenant_id: tid || '', ringkasan: teks_(ringkas, 300), waktu: kini_() }); }
function periode_(ctx, iso) { return tglLokal_(iso || kini_(), ctx.z).slice(0, 7); }
function urlApp_(hash) { return (prop_('APP_URL') || 'https://multi-pos.apmdigital.ai.id/app.html') + (hash ? '#/' + hash : ''); }
function hangatkan_() { var c = CacheX.c(); if (c.get('hangat')) return; c.put('hangat', '1', 50); var P = pusat_();['Pengguna', 'Keanggotaan', 'Tenant', 'Perangkat', 'Langganan', 'Paket', 'Paket_Fitur', 'Pengaturan_Platform'].forEach(function (t) { P.muat(t); }); }
function bersihkanCache() { Object.keys(SKEMA_PUSAT).concat('#data').forEach(function (t) { CacheX.c().remove(pusat_()._kv(t)); }); pusat_().semua('Tenant').forEach(function (t) { if (t.file_id) Object.keys(SKEMA_TOKO).concat('#data').forEach(function (x) { CacheX.c().remove(berkas_(t.file_id, 'T')._kv(x)); }); }); Logger.log('Cache dibersihkan.'); }

/* Akun.gs */
/* ============================================================================
 * Akun.gs — Daftar toko, verifikasi, masuk, undangan staf, perangkat, tema warna, profil toko.
 * ========================================================================== */
var ITERASI_SANDI = 300;
function sandiBaru_(s) { if (String(s || '').length < 8 || !/\d/.test(s) || !/[A-Za-z]/.test(s)) throw galat_('ISIAN', 'Kata sandi minimal 8 karakter, berisi huruf dan angka.', { sandi: 'Minimal 8 karakter, berisi huruf dan angka' }); var salt = acak_(16); return { hash_sandi: hashSandi_(s, salt, ITERASI_SANDI), salt: salt, iterasi: ITERASI_SANDI }; }
function cariEmail_(em) { em = String(em || '').trim().toLowerCase(); return pusat_().cari('Pengguna', function (u) { return u.email === em; })[0] || null; }
function kodeSekali_(jenis, id, menit) { var t = acak_(32); pusat_().tambah('Undangan', { tenant_id: id, email: '', peran: jenis, token_hash: hashTeks_(t), berakhir_at: new Date(Date.now() + menit * 60000).toISOString(), status: 'BARU', dibuat_at: kini_() }); return t; }
function pakaiKode_(jenis, t) { var h = hashTeks_(t || ''), r = pusat_().cari('Undangan', function (x) { return x.token_hash === h && (jenis === 'STAF' ? !!x.email : x.peran === jenis); })[0]; if (!r || r.status !== 'BARU') throw galat_('KEDALUWARSA', 'Tautan ini sudah dipakai atau tidak berlaku.'); if (r.berakhir_at < kini_()) throw galat_('KEDALUWARSA', 'Tautan sudah kedaluwarsa.'); return r; }

/* ---------- Kapasitas pilot ---------- */
function kapasitas_() {
  var P = pusat_(), batas = +pengaturan_('BATAS_TOKO', 20), buka = pengaturan_('PENDAFTARAN', '1') === '1', lusa = new Date(Date.now() - 86400000).toISOString();
  var n = P.cari('Tenant', function (t) { return t.status === 'AKTIF' || (t.status === 'BARU' && t.dibuat_at > lusa); }).length;
  return { batas: batas, terpakai: n, buka: buka, ada: buka && n < batas };
}
A['publik.info'] = { publik: true, cache: 120, fn: function () {
  var P = pusat_(), k = kapasitas_();
  return { kapasitas: { batas: k.batas, terpakai: k.terpakai, ada: k.ada }, paket: daftarPaket_(P).filter(function (x) { return x.status_jual !== 'SEMBUNYI'; }), wa: pengaturan_('WA_APM'), email: pengaturan_('EMAIL_APM') };
} };
function daftarPaket_(P) {
  return P.semua('Paket').slice().sort(function (a, b) { return a.urutan - b.urutan; }).map(function (p) {
    var f = {}, b = {}; P.semua('Paket_Fitur').forEach(function (x) { if (x.paket_id === p.id && x.versi === p.versi) { if (BATAS[x.kunci_fitur]) b[x.kunci_fitur] = x.batas; else f[x.kunci_fitur] = x.aktif; } });
    return { id: p.id, nama: p.nama, bulanan: p.harga_bulanan, tahunan: p.harga_tahunan, status_jual: p.status_jual, versi: p.versi, keterangan: p.keterangan, fitur: f, batas: b };
  });
}
A['publik.prospek'] = { publik: true, tulis: true, fn: function (c, p) {
  wajib_(p, { nama: 'Nama', no_wa: 'Nomor WhatsApp' }); if (!hpSah_(p.no_wa)) throw galat_('ISIAN', 'Nomor WhatsApp belum benar.', { no_wa: 'Contoh: 0812xxxxxxx' }); batasiHarian_('prospek', 60);
  pusat_().tambah('Prospek', { nama: teks_(p.nama, 80), no_wa: hp_(p.no_wa), nama_usaha: teks_(p.nama_usaha, 80), paket: teks_(p.paket, 20), catatan: teks_(p.catatan, 400), status: 'BARU', dibuat_at: kini_() }); return { ok: 1 };
} };
function batasiHarian_(nama, maks) { var c = CacheX.c(), k = 'hari_' + nama + '_' + kini_().slice(0, 10), n = +(c.get(k) || 0); if (n >= maks) throw galat_('PENUH', 'Batas harian sudah tercapai. Coba lagi besok.'); c.put(k, String(n + 1), 21600); }

/* ---------- Daftar toko ---------- */
var statusVerif_ = function (p) { var s = statusEmail_(String(p.email || '').trim().toLowerCase(), 'VERIFIKASI'); return { surat: { status: s.status, waktu: s.waktu } }; };
A['auth.daftar'] = { publik: true, tulis: true, segera: statusVerif_, fn: function (c, p) {
  if (p.situs) return { ok: 1, jenis: 'VERIFIKASI' };                                       // kolom jebakan robot
  wajib_(p, { nama_usaha: 'Nama usaha', jenis_usaha: 'Jenis usaha', nama: 'Nama Anda', email: 'Email', no_wa: 'Nomor WhatsApp', sandi: 'Kata sandi' });
  var em = String(p.email).trim().toLowerCase(), P = pusat_(); if (!emailSah_(em)) throw galat_('ISIAN', 'Email belum benar.', { email: 'Email belum benar' }); if (!hpSah_(p.no_wa)) throw galat_('ISIAN', 'Nomor WhatsApp belum benar.', { no_wa: 'Contoh: 0812xxxxxxx' });
  if (!JENIS_USAHA[p.jenis_usaha]) throw galat_('ISIAN', 'Pilih jenis usaha.', { jenis_usaha: 'Pilih salah satu' });
  var ada = cariEmail_(em); if (ada && ada.status !== 'BARU') throw galat_('ISIAN', 'Email sudah terdaftar.', { email: 'Email sudah terdaftar' });
  batasiHarian_('daftar', +prop_('BATAS_DAFTAR_HARIAN', 25));
  if (!ada && !kapasitas_().ada) {
    if (!P.cari('Daftar_Tunggu', function (x) { return x.email === em && x.status === 'MENUNGGU'; }).length) P.tambah('Daftar_Tunggu', { nama_usaha: teks_(p.nama_usaha, 80), jenis_usaha: p.jenis_usaha, email: em, no_wa: hp_(p.no_wa), status: 'MENUNGGU', dibuat_at: kini_() });
    pesanApm_('TUNGGU', { email: em, nama: p.nama }, { toko: teks_(p.nama_usaha, 80) }); return { jenis: 'TUNGGU', nama_usaha: p.nama_usaha, email: em };
  }
  var u = ada || P.tambah('Pengguna', { email: em, versi_sesi: 1, platform: 0, status: 'BARU', dibuat_at: kini_(), mode_tampilan: 'otomatis' });
  P.ubah('Pengguna', u.id, Object.assign({ nama: teks_(p.nama, 80), no_wa: hp_(p.no_wa) }, sandiBaru_(p.sandi)));
  var t = P.cari('Tenant', function (x) { return x.status === 'BARU' && P.cari('Keanggotaan', function (k) { return k.tenant_id === x.id && k.pengguna_id === u.id; }).length; })[0];
  if (!t) { t = P.tambah('Tenant', { kode: 'T' + ('0000' + (P.semua('Tenant').length + 1)).slice(-4), status: 'BARU', paket_id: 'FREE', dibuat_at: kini_(), terakhir_aktif_at: kini_() }); P.tambah('Keanggotaan', { tenant_id: t.id, pengguna_id: u.id, peran: 'PEMILIK', izin_tambahan: '', status: 'AKTIF', dibuat_at: kini_() }); pesanAdmin_('Pendaftar baru ' + teks_(p.nama_usaha, 80), teks_(p.nama, 80) + ', ' + em + ', ' + hp_(p.no_wa) + '\nBila email verifikasinya tidak sampai, buka Panel APM > Pendaftar untuk mengirim tautannya lewat WhatsApp.\n' + urlApp_('tunggu')); }
  P.ubah('Tenant', t.id, { nama_usaha: teks_(p.nama_usaha, 80), jenis_usaha: p.jenis_usaha, zona_waktu: ZONA[p.zona_waktu] ? p.zona_waktu : 'WITA', no_wa: hp_(p.no_wa) });
  kirimVerifikasi_(u, t); return { jenis: 'VERIFIKASI', email: em };
} };
function kirimVerifikasi_(u, t) { pesanApm_('VERIFIKASI', u, { toko: t.nama_usaha, tautan: urlApp_('verifikasi/' + kodeSekali_('VERIFIKASI', u.id, 1440)) }); }
A['auth.kirimUlang'] = { publik: true, tulis: true, segera: statusVerif_, fn: function (c, p) { var u = cariEmail_(p.email); batasiHarian_('ulang_' + hashTeks_(p.email).slice(0, 10), 5); if (u && u.status === 'BARU') { var k = pusat_().cari('Keanggotaan', function (x) { return x.pengguna_id === u.id; })[0], t = k && pusat_().ambil('Tenant', k.tenant_id); if (t) kirimVerifikasi_(u, t); } return { ok: 1 }; } };
A['auth.verifikasi'] = { publik: true, tulis: true, fn: function (c, p) {
  var P = pusat_(), r = pakaiKode_('VERIFIKASI', p.kode), u = P.wajib('Pengguna', r.tenant_id, 'Akun'); P.ubah('Undangan', r.id, { status: 'DIPAKAI' }); P.ubah('Pengguna', u.id, { status: 'AKTIF', verifikasi_at: kini_() });
  var k = P.cari('Keanggotaan', function (x) { return x.pengguna_id === u.id; })[0], t = P.ambil('Tenant', k.tenant_id); if (t.status === 'BARU') siapkanToko_(t);
  return masukkan_(u, k, p.perangkat);
} };
function siapkanToko_(t) {
  var P = pusat_(), induk = DriveApp.getFolderById(prop_('FOLDER_TOKO')), f = induk.createFolder(t.kode + ' ' + t.nama_usaha), ss;
  try { ss = DriveApp.getFileById(prop_('TEMPLATE_ID')).makeCopy('Data ' + t.kode, f).getId(); } catch (e) { ss = buatFileToko_('Data ' + t.kode, f); }
  P.ubah('Tenant', t.id, { file_id: ss, folder_id: f.getId(), status: 'AKTIF', terakhir_aktif_at: kini_() });
  P.tambah('Langganan', { tenant_id: t.id, paket_id: 'FREE', versi_paket: P.ambil('Paket', 'FREE').versi, siklus: '', mulai_at: kini_(), berakhir_at: '', status: 'AKTIF', berhenti: 0 });
  var db = berkas_(ss, 'T'), bengkel = t.jenis_usaha.indexOf('BENGKEL') === 0;
  setProfil_(db, { no_wa: t.no_wa }); (bengkel ? KATEGORI_AWAL.BENGKEL : KATEGORI_AWAL.RETAIL).forEach(function (n, i) { db.tambah('Kategori', { nama: n, urutan: i + 1, status: 'AKTIF' }); });
}
function buatFileToko_(nama, folder) { var ss = SpreadsheetApp.create(nama), s0 = ss.getSheets()[0]; Object.keys(SKEMA_TOKO).forEach(function (t) { buatTab_(ss, 'T', t); }); ss.deleteSheet(s0); if (folder) DriveApp.getFileById(ss.getId()).moveTo(folder); return ss.getId(); }

/* ---------- Masuk ---------- */
A['auth.masuk'] = { publik: true, tulis: true, fn: function (c, p) {
  wajib_(p, { email: 'Email', sandi: 'Kata sandi' }); var P = pusat_(), u = cariEmail_(p.email), salah = galat_('ISIAN', 'Email atau kata sandi salah.');
  if (!u) { hashSandi_(p.sandi, 'x', ITERASI_SANDI); throw salah; }
  if (u.kunci_sampai && u.kunci_sampai > kini_()) throw galat_('TERKUNCI', 'Akun dikunci sementara. Coba lagi dalam ' + Math.ceil((new Date(u.kunci_sampai) - Date.now()) / 60000) + ' menit.');
  if (!u.hash_sandi || !sama_(hashSandi_(p.sandi, u.salt, u.iterasi), u.hash_sandi)) {
    var n = u.gagal_login + 1, isi = n >= 5 ? { gagal_login: 0, kunci_sampai: new Date(Date.now() + 300000).toISOString() } : { gagal_login: n };
    P.ubah('Pengguna', u.id, isi); P.tulis(['Pengguna']);                                     // dicatat walau masuk gagal
    if (n >= 5) throw galat_('TERKUNCI', 'Akun dikunci sementara. Coba lagi dalam 5 menit.'); throw galat_('ISIAN', 'Email atau kata sandi salah. Sisa ' + (5 - n) + ' percobaan.');
  }
  if (u.status === 'BARU') throw galat_('BELUM_VERIFIKASI', 'Email belum diverifikasi. Periksa kotak masuk Anda.'); if (u.status !== 'AKTIF') throw galat_('TOLAK', 'Akun ini tidak aktif.');
  if (u.gagal_login || u.kunci_sampai) P.ubah('Pengguna', u.id, { gagal_login: 0, kunci_sampai: '' });
  if (u.platform === 1) { var ada = prop_('TOTP_' + u.id), rh = ada || base32Acak_(); if (!ada) setProp_('TOTPB_' + u.id, rh); return { langkah: 'KODE', token: buatToken_({ u: u.id, v: u.versi_sesi }), rahasia: ada ? '' : rh, email: u.email }; }
  var ks = P.cari('Keanggotaan', function (k) { return k.pengguna_id === u.id && k.status === 'AKTIF'; }); if (!ks.length) throw galat_('TOLAK', 'Akun ini belum terhubung ke toko mana pun.');
  if (ks.length > 1 && !p.keanggotaan) return { langkah: 'PILIH', token: buatToken_({ u: u.id, v: u.versi_sesi }), toko: ks.map(function (k) { return { id: k.id, nama: P.ambil('Tenant', k.tenant_id).nama_usaha, peran: k.peran.split(',').map(function (x) { return PERAN[x]; }).join(', ') }; }) };
  return masukkan_(u, ks[0], p.perangkat);
} };
A['auth.pilihToko'] = { tulis: true, bebas: true, terbatas: true, fn: function (c, p) { var P = pusat_(), k = P.wajib('Keanggotaan', p.id, 'Toko'); if (k.pengguna_id !== c.uid || k.status !== 'AKTIF') throw galat_('TOLAK', 'Anda tidak punya akses ke toko ini.'); return masukkan_(P.ambil('Pengguna', c.uid), k, p.perangkat); } };
A['auth.daftarToko'] = { bebas: true, fn: function (c) { var P = pusat_(); return P.cari('Keanggotaan', function (k) { return k.pengguna_id === c.uid && k.status === 'AKTIF'; }).map(function (k) { return { id: k.id, nama: P.ambil('Tenant', k.tenant_id).nama_usaha, peran: k.peran.split(',').map(function (x) { return PERAN[x]; }).join(', '), aktif: k.id === c.kid }; }); } };
A['auth.kode'] = { tulis: true, bebas: true, fn: function (c, p) {
  var ck = CacheX.c(), kk = 'totp_gagal_' + c.uid, n = +(ck.get(kk) || 0); if (n >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan. Coba lagi dalam 5 menit.');
  var r = prop_('TOTP_' + c.uid) || prop_('TOTPB_' + c.uid); if (!r || !totpCocok_(r, p.kode)) { ck.put(kk, String(n + 1), 300); throw galat_('ISIAN', 'Kode belum cocok. Pastikan jam HP Anda otomatis.'); }
  if (!prop_('TOTP_' + c.uid)) { setProp_('TOTP_' + c.uid, r); delProp_('TOTPB_' + c.uid); } ck.remove(kk);
  var u = pusat_().ambil('Pengguna', c.uid); auditP_(c, 'MASUK', 'Super Admin', '', 'Masuk panel APM'); return { token: buatToken_({ u: u.id, v: u.versi_sesi, p: 1 }) };
} };
function masukkan_(u, k, info) {
  var P = pusat_(), t = P.ambil('Tenant', k.tenant_id), b = dasarToko_(P, t).batas.perangkat || 1, nm = teks_((info && info.nama) || 'Perangkat', 60), did = teks_(info && info.id, 60);
  var d = did && P.ambil('Perangkat', did); if (d && (d.tenant_id !== t.id || d.status !== 'AKTIF')) d = null;
  if (!d) {
    var aktif = P.cari('Perangkat', function (x) { return x.tenant_id === t.id && x.status === 'AKTIF'; });
    if (aktif.length >= b) {
      if (k.peran.indexOf('PEMILIK') < 0) throw galat_('PERANGKAT', 'Batas ' + b + ' perangkat sudah penuh. Minta pemilik mengeluarkan perangkat lama di Pengaturan.');
      aktif.sort(function (a, c) { return a.terakhir_at < c.terakhir_at ? -1 : 1; }); aktif.slice(0, aktif.length - b + 1).forEach(function (x) { P.ubah('Perangkat', x.id, { status: 'KELUAR' }); });      // pemilik selalu bisa masuk: perangkat terlama dikeluarkan
    }
    d = P.tambah('Perangkat', { tenant_id: t.id, pengguna_id: u.id, nama_perangkat: nm, terakhir_at: kini_(), status: 'AKTIF' });
  } else P.ubah('Perangkat', d.id, { pengguna_id: u.id, terakhir_at: kini_(), nama_perangkat: nm });
  if (t.terakhir_aktif_at.slice(0, 10) !== kini_().slice(0, 10)) P.ubah('Tenant', t.id, { terakhir_aktif_at: kini_(), status: t.status === 'ARSIP' ? 'AKTIF' : t.status });
  return { token: buatToken_({ u: u.id, k: k.id, d: d.id, v: u.versi_sesi, g: info && info.ingat ? 1 : 0 }), perangkat: d.id };
}
A['auth.keluar'] = { tulis: true, bebas: true, terbatas: true, fn: function (c) { if (c.did && pusat_().ambil('Perangkat', c.did)) pusat_().ubah('Perangkat', c.did, { status: 'KELUAR' }); return { ok: 1 }; } };
A['auth.lupaSandi'] = { publik: true, tulis: true, segera: true, fn: function (c, p) { var u = cariEmail_(p.email); batasiHarian_('lupa_' + hashTeks_(p.email).slice(0, 10), 5); if (u && u.status === 'AKTIF') pesanApm_('RESET', u, { tautan: urlApp_('sandi-baru/' + kodeSekali_('RESET', u.id, 30)) }); return { ok: 1 }; } };
A['auth.resetSandi'] = { publik: true, tulis: true, fn: function (c, p) { var P = pusat_(), r = pakaiKode_('RESET', p.kode), u = P.wajib('Pengguna', r.tenant_id, 'Akun'); P.ubah('Pengguna', u.id, Object.assign(sandiBaru_(p.sandi), { versi_sesi: u.versi_sesi + 1, gagal_login: 0, kunci_sampai: '' })); P.ubah('Undangan', r.id, { status: 'DIPAKAI' }); return { ok: 1 }; } };
A['auth.gantiSandi'] = { tulis: true, bebas: true, terbatas: true, fn: function (c, p) {
  var P = pusat_(), u = P.ambil('Pengguna', c.uid), ck = CacheX.c(), kk = 'sandi_gagal_' + c.uid, n = +(ck.get(kk) || 0);
  if (u.platform === 1 && !c.platform) throw galat_('TOLAK', 'Selesaikan verifikasi 6 angka dulu.');      // sandi saja belum cukup untuk mengubah akun Super Admin
  if (n >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan. Coba lagi dalam 5 menit.');
  if (!sama_(hashSandi_(p.lama, u.salt, u.iterasi), u.hash_sandi)) { ck.put(kk, String(n + 1), 300); throw galat_('ISIAN', 'Kata sandi lama salah.', { lama: 'Kata sandi lama salah' }); }
  if (String(p.sandi) === String(p.lama)) throw galat_('ISIAN', 'Kata sandi baru harus berbeda.', { sandi: 'Harus berbeda dari yang lama' });
  ck.remove(kk); if (u.platform === 1) auditP_(c, 'UBAH', 'Super Admin', '', 'Mengganti kata sandi');
  P.ubah('Pengguna', u.id, Object.assign(sandiBaru_(p.sandi), { versi_sesi: u.versi_sesi + 1 })); return { token: buatToken_({ u: u.id, k: c.kid, d: c.did, v: u.versi_sesi, p: c.platform ? 1 : 0, g: c.ingat }) }; } };
A['auth.ubahAkun'] = { tulis: true, bebas: true, terbatas: true, fn: function (c, p) {
  wajib_(p, { nama: 'Nama' }); wajibLengkap_(c); var wa = hp_(p.no_wa); if (wa && !hpSah_(wa)) throw galat_('ISIAN', 'Nomor WhatsApp belum benar.', { no_wa: 'Contoh: 081234567890' });
  var isi = { nama: teks_(p.nama, 80), no_wa: wa }; if (p.foto_data) isi.foto_file_id = simpanFoto_(p.foto_data); else if (p.foto_hapus) isi.foto_file_id = '';
  pusat_().ubah('Pengguna', c.uid, isi); return { ok: 1 };
} };
/* Super Admin baru boleh mengubah akunnya setelah kode 6 angka benar */
function wajibLengkap_(c) { if (pusat_().ambil('Pengguna', c.uid).platform === 1 && !c.platform) throw galat_('TOLAK', 'Selesaikan verifikasi 6 angka dulu.'); }
function folderFoto_() { var id = prop_('FOLDER_FOTO'); if (!id) { id = DriveApp.getFolderById(prop_('FOLDER_AKAR')).createFolder('Foto Profil').getId(); setProp_('FOLDER_FOTO', id); } return id; }
function simpanFoto_(dataUrl) {
  var m = /^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || '')); if (!m || m[2].length > 400000) throw galat_('ISIAN', 'Foto harus berupa gambar dan tidak terlalu besar.', { foto_data: 'Pilih foto lain' });
  return DriveApp.getFolderById(folderFoto_()).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'foto-' + acak_(8) + '.' + m[1].split('/')[1].replace('jpeg', 'jpg'))).getId();
}
A['profil.gambar'] = { bebas: true, fn: function (c) { var id = pusat_().ambil('Pengguna', c.uid).foto_file_id; return { gambar: id ? bacaBerkas_(id, prop_('FOLDER_FOTO')) : '' }; } };

/* Ganti email: kata sandi diperiksa, lalu kode dikirim ke alamat BARU supaya salah ketik tidak mengunci akun */
A['auth.emailMinta'] = { tulis: true, bebas: true, terbatas: true, segera: function (p) { return { kirim: statusEmail_(String(p.email || '').trim().toLowerCase(), 'KODE_EMAIL') }; }, fn: function (c, p) {
  wajibLengkap_(c); var P = pusat_(), u = P.ambil('Pengguna', c.uid), ck = CacheX.c(), kk = 'sandi_gagal_' + c.uid, n = +(ck.get(kk) || 0), em = String(p.email || '').trim().toLowerCase();
  if (n >= 5) throw galat_('TERKUNCI', 'Terlalu banyak percobaan. Coba lagi dalam 5 menit.');
  if (!sama_(hashSandi_(p.sandi, u.salt, u.iterasi), u.hash_sandi)) { ck.put(kk, String(n + 1), 300); throw galat_('ISIAN', 'Kata sandi salah.', { sandi: 'Kata sandi salah' }); }
  if (!emailSah_(em)) throw galat_('ISIAN', 'Email belum benar.', { email: 'Email belum benar' });
  if (em === u.email) throw galat_('ISIAN', 'Itu email Anda sekarang.', { email: 'Isi email yang berbeda' });
  if (cariEmail_(em)) throw galat_('ISIAN', 'Email ini sudah dipakai akun lain.', { email: 'Sudah dipakai' });
  batasiHarian_('gantiemail_' + c.uid, 5);
  var kode = ('00000' + (parseInt(uid_().replace(/[^0-9a-f]/gi, '').slice(0, 7) || '0', 16) % 1000000)).slice(-6);
  ck.put('gantiemail_' + c.uid, JSON.stringify({ e: em, h: hashTeks_(c.uid + kode), n: 0 }), 600);
  pesanApm_('KODE_EMAIL', { email: em, nama: u.nama }, { kode: kode }); return { email: em };
} };
A['auth.emailSahkan'] = { tulis: true, bebas: true, terbatas: true, segera: true, fn: function (c, p) {
  wajibLengkap_(c); var P = pusat_(), u = P.ambil('Pengguna', c.uid), ck = CacheX.c(), k = 'gantiemail_' + c.uid, d = JSON.parse(ck.get(k) || 'null');
  if (!d || d.n >= 5) throw galat_('ISIAN', 'Kode sudah tidak berlaku. Minta kode baru.', { kode: 'Minta kode baru' });
  if (!sama_(hashTeks_(c.uid + String(p.kode || '').replace(/\D/g, '')), d.h)) { d.n++; ck.put(k, JSON.stringify(d), 600); throw galat_('ISIAN', 'Kode belum cocok.', { kode: 'Kode belum cocok' }); }
  if (cariEmail_(d.e)) throw galat_('ISIAN', 'Email ini sudah dipakai akun lain.');
  ck.remove(k); pesanApm_('EMAIL_DIGANTI', { email: u.email, nama: u.nama }, { baru: d.e }); P.ubah('Pengguna', u.id, { email: d.e }); if (u.platform === 1) auditP_(c, 'UBAH', 'Super Admin', '', 'Mengganti email masuk'); return { email: d.e };
} };

/* TOTP (RFC 6238) untuk Super Admin */
var B32 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
function base32Acak_() { var s = ''; Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, uid_() + uid_()).forEach(function (b) { if (s.length < 32) s += B32[(b & 255) % 32]; }); return s; }
function base32Byte_(s) { var o = [], b = 0, n = 0; s.split('').forEach(function (c) { b = (b << 5) | B32.indexOf(c); n += 5; if (n >= 8) { n -= 8; o.push((b >> n) & 255); b &= (1 << n) - 1; } }); return o.map(function (x) { return x > 127 ? x - 256 : x; }); }
function totp_(r, langkah) { var m = [0, 0, 0, 0, 0, 0, 0, 0]; for (var i = 7; i >= 0; i--) { m[i] = langkah & 255; langkah = Math.floor(langkah / 256); } m = m.map(function (x) { return x > 127 ? x - 256 : x; }); var h = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_1, m, base32Byte_(r)).map(function (x) { return x & 255; }), o = h[19] & 15; return ('000000' + ((((h[o] & 127) << 24) | (h[o + 1] << 16) | (h[o + 2] << 8) | h[o + 3]) % 1000000)).slice(-6); }
function totpCocok_(r, kode) { var n = Math.floor(Date.now() / 30000); kode = String(kode || '').replace(/\D/g, ''); return kode.length === 6 && [0, -1, 1].some(function (d) { return sama_(totp_(r, n + d), kode); }); }

/* ---------- Boot: semua kebutuhan kerangka dalam satu panggilan ---------- */
A['auth.boot'] = { bebas: true, cache: 1, fn: function (c) {
  var o = { saya: { id: c.uid, nama: c.nama, email: c.email, mode: c.mode, platform: c.platform, no_wa: pusat_().ambil('Pengguna', c.uid).no_wa, foto: pusat_().ambil('Pengguna', c.uid).foto_file_id || '' }, versi: APP_VERSI };
  if (c.platform) { var P = pusat_(), kp = kapasitas_(); o.platform = { kapasitas: kp, tagihan: P.cari('Tagihan', function (x) { return x.status === 'MENUNGGU'; }).length, tiket: P.cari('Tiket', function (x) { return x.status === 'BARU'; }).length, baru: P.cari('Tenant', function (x) { return x.status === 'BARU'; }).length }; return o; }
  if (!c.tid) { o.langkah = c.perlu2fa ? 'KODE' : 'PILIH'; return o; }
  var pr = profil_(c.db), pk = pakai_(c), anggota = pusat_().cari('Keanggotaan', function (k) { return k.pengguna_id === c.uid && k.status === 'AKTIF'; }).length;
  o.toko = { nama: c.toko, kode: c.kode, jenis: c.jenis, bengkel: c.jenis.indexOf('BENGKEL') === 0, zona: c.zona, z: c.z, logo: pr.logo_file_id, alamat: pr.alamat, no_wa: pr.no_wa, warna: (pr.izinkan_warna_staf === '1' && c.warna_pribadi) || pr.warna_merek, warna_toko: pr.warna_merek, warna_staf: pr.izinkan_warna_staf === '1', panduan: pr.panduan_selesai, banyak: anggota > 1 };
  o.atur = { pajak: +pr.pajak_persen, pajak_termasuk: pr.pajak_termasuk === '1', bulat: +pr.pembulatan, qris: pr.qris_file_id, rekening: pr.rekening, struk_atas: pr.struk_atas, struk_bawah: pr.struk_bawah, struk_lebar: +pr.struk_lebar || 58, struk_template: pr.struk_template, wajib_shift: pr.wajib_shift === '1', pesan: (function (m) { var x = {}; Object.keys(m).forEach(function (k) { x[k] = m[k].pesan; }); return x; })(matriksNotif_(pr).kejadian), wa_otomatis: pr.notif_wa === '1' && !!prop_('WA_' + c.tid) };
  o.peran = c.peran; o.izin = c.izin; o.fitur = c.fitur; o.batas = c.batas; o.paket = c.paket; o.status = c.status; o.sisa = c.sisa; o.pakai = pk; o.lencana = lencana_(c);
  if (c.fitur.shift) o.shift = c.db.cari('Shift', function (s) { return s.kasir_id === c.uid && s.status === 'BUKA'; }).map(function (s) { return { id: s.id, buka_at: s.buka_at, kas_awal: s.kas_awal }; })[0] || null;
  o.minta_izin = pemilik_(c) ? pusat_().cari('Izin_Dukungan', function (x) { return x.tenant_id === c.tid && x.status === 'DIMINTA'; }).map(function (x) { return { id: x.id, alasan: x.alasan, jam: x.jam }; })[0] || null : null;
  return o;
} };
function lencana_(c) { var o = {}; o.verifikasi = c.db.cari('Penjualan', function (x) { return x.status === 'MENUNGGU'; }).length; if (c.fitur.bengkel) o.siap = c.db.cari('Work_Order', function (w) { return w.status === 'SIAP_DIAMBIL'; }).length; o.habis = c.db.cari('Produk', function (x) { return x.status === 'AKTIF' && x.jenis === 'BARANG' && x.stok <= 0; }).length; return o; }

/* ---------- Staf ---------- */
A['staf.daftar'] = { peran: 'PEMILIK', cache: 1, fn: function (c) {
  var P = pusat_(); return {
    staf: P.cari('Keanggotaan', function (k) { return k.tenant_id === c.tid && k.status !== 'HAPUS'; }).map(function (k) { var u = P.ambil('Pengguna', k.pengguna_id); return { id: k.id, nama: u.nama, email: u.email, peran: k.peran.split(','), izin: k.izin_tambahan ? JSON.parse(k.izin_tambahan) : {}, status: k.status, saya: u.id === c.uid }; }),
    undangan: P.cari('Undangan', function (x) { return x.tenant_id === c.tid && x.email && x.status === 'BARU' && x.berakhir_at > kini_(); }).map(function (x) { return { id: x.id, email: x.email, peran: x.peran.split(','), sampai: x.berakhir_at }; }),
    perangkat: P.cari('Perangkat', function (d) { return d.tenant_id === c.tid && d.status === 'AKTIF'; }).map(function (d) { var u = P.ambil('Pengguna', d.pengguna_id); return { id: d.id, nama: d.nama_perangkat, oleh: u ? u.nama : '', terakhir: d.terakhir_at }; }), batas: { akun: c.batas.akun, perangkat: c.batas.perangkat }, izin: IZIN
  };
} };
function peranSah_(v) { var a = (v || []).filter(function (x) { return PERAN[x] && x !== 'PEMILIK'; }); if (!a.length) throw galat_('ISIAN', 'Pilih minimal satu peran.', { peran: 'Pilih minimal satu' }); return a.join(','); }
function jumlahAkun_(P, tid) { return P.cari('Keanggotaan', function (k) { return k.tenant_id === tid && k.status === 'AKTIF'; }).length + P.cari('Undangan', function (x) { return x.tenant_id === tid && x.email && x.status === 'BARU' && x.berakhir_at > kini_(); }).length; }
A['staf.undang'] = { tulis: true, peran: 'PEMILIK', fitur: 'staf', fn: function (c, p) {
  var P = pusat_(), em = String(p.email || '').trim().toLowerCase(); if (!emailSah_(em)) throw galat_('ISIAN', 'Email belum benar.', { email: 'Email belum benar' }); var pr = peranSah_(p.peran);
  if (jumlahAkun_(P, c.tid) >= c.batas.akun) throw galat_('KUOTA', 'Paket ' + c.paket.nama + ' memuat ' + c.batas.akun + ' akun. Nonaktifkan salah satu akun dulu.');
  var u = cariEmail_(em); if (u && P.cari('Keanggotaan', function (k) { return k.tenant_id === c.tid && k.pengguna_id === u.id && k.status === 'AKTIF'; }).length) throw galat_('ISIAN', 'Email ini sudah menjadi staf.', { email: 'Sudah menjadi staf' });
  var t = acak_(32), r = P.tambah('Undangan', { tenant_id: c.tid, email: em, peran: pr, token_hash: hashTeks_(t), berakhir_at: new Date(Date.now() + 7 * 86400000).toISOString(), status: 'BARU', dibuat_at: kini_() }), url = urlApp_('undangan/' + t);
  pesanApm_('UNDANGAN', { email: em }, { toko: c.toko, peran: pr.split(',').map(function (x) { return PERAN[x]; }).join(' dan '), tautan: url }, c.tid); audit_(c, 'UNDANG', 'Staf', r.id, em + ' sebagai ' + pr); return { tautan: url };
} };
A['staf.batalUndang'] = { tulis: true, peran: 'PEMILIK', fn: function (c, p) { var r = pusat_().wajib('Undangan', p.id, 'Undangan'); if (r.tenant_id !== c.tid) throw galat_('TIDAK_ADA', 'Undangan tidak ditemukan.'); pusat_().ubah('Undangan', r.id, { status: 'BATAL' }); return { ok: 1 }; } };
A['auth.infoUndangan'] = { publik: true, fn: function (c, p) { var P = pusat_(), r = pakaiKode_('STAF', p.kode), t = P.ambil('Tenant', r.tenant_id); return { toko: t.nama_usaha, email: r.email, peran: r.peran.split(',').map(function (x) { return PERAN[x]; }).join(' dan '), punyaAkun: !!cariEmail_(r.email) }; } };
A['auth.terimaUndangan'] = { publik: true, tulis: true, fn: function (c, p) {
  var P = pusat_(), r = pakaiKode_('STAF', p.kode), u = cariEmail_(r.email), t = P.ambil('Tenant', r.tenant_id), b = dasarToko_(P, t).batas.akun;
  if (P.cari('Keanggotaan', function (k) { return k.tenant_id === t.id && k.status === 'AKTIF'; }).length >= b) throw galat_('KUOTA', 'Batas akun toko ini sudah penuh.');
  if (u) { if (!sama_(hashSandi_(p.sandi, u.salt, u.iterasi), u.hash_sandi)) throw galat_('ISIAN', 'Email ini sudah punya akun. Masukkan kata sandi akun tersebut.', { sandi: 'Kata sandi salah' }); }
  else { wajib_(p, { nama: 'Nama lengkap' }); u = P.tambah('Pengguna', Object.assign({ email: r.email, nama: teks_(p.nama, 80), no_wa: '', versi_sesi: 1, platform: 0, status: 'AKTIF', verifikasi_at: kini_(), mode_tampilan: 'otomatis', dibuat_at: kini_() }, sandiBaru_(p.sandi))); }
  var k = P.tambah('Keanggotaan', { tenant_id: t.id, pengguna_id: u.id, peran: r.peran, izin_tambahan: '', status: 'AKTIF', dibuat_at: kini_() }); P.ubah('Undangan', r.id, { status: 'DIPAKAI' }); return masukkan_(u, k, p.perangkat);
} };
A['staf.ubah'] = { tulis: true, peran: 'PEMILIK', fn: function (c, p) {
  var P = pusat_(), k = P.wajib('Keanggotaan', p.id, 'Staf'); if (k.tenant_id !== c.tid) throw galat_('TIDAK_ADA', 'Staf tidak ditemukan.'); if (k.peran.indexOf('PEMILIK') > -1) throw galat_('TOLAK', 'Peran pemilik tidak bisa diubah.');
  if (p.status) { if (p.status === 'AKTIF' && jumlahAkun_(P, c.tid) >= c.batas.akun) throw galat_('KUOTA', 'Batas ' + c.batas.akun + ' akun sudah penuh.'); P.ubah('Keanggotaan', k.id, { status: p.status === 'AKTIF' ? 'AKTIF' : 'NONAKTIF' }); if (p.status !== 'AKTIF') P.cari('Perangkat', function (d) { return d.tenant_id === c.tid && d.pengguna_id === k.pengguna_id && d.status === 'AKTIF'; }).forEach(function (d) { P.ubah('Perangkat', d.id, { status: 'KELUAR' }); }); }
  else { var iz = {}; Object.keys(IZIN).forEach(function (x) { if (p.izin && p.izin[x]) iz[x] = 1; }); P.ubah('Keanggotaan', k.id, { peran: peranSah_(p.peran), izin_tambahan: JSON.stringify(iz) }); }
  audit_(c, 'UBAH', 'Staf', k.id, p.status ? 'Status ' + p.status : 'Peran ' + k.peran + ' izin ' + k.izin_tambahan); return { ok: 1 };
} };
A['perangkat.keluarkan'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) { var d = pusat_().wajib('Perangkat', p.id, 'Perangkat'); if (d.tenant_id !== c.tid) throw galat_('TIDAK_ADA', 'Perangkat tidak ditemukan.'); pusat_().ubah('Perangkat', d.id, { status: 'KELUAR' }); return { ok: 1 }; } };

/* ---------- Tema & profil toko ---------- */
function warnaSah_(w) { w = String(w || '').toUpperCase(); if (!/^#[0-9A-F]{6}$/.test(w)) throw galat_('ISIAN', 'Kode warna harus seperti #4452F3.', { warna: 'Contoh: #4452F3' }); return w; }
A['tema.simpanToko'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) { var i = { warna_merek: warnaSah_(p.warna) }; if (p.izinkan !== undefined) i.izinkan_warna_staf = p.izinkan && c.fitur.warna_staf ? '1' : '0'; setProfil_(c.db, i); audit_(c, 'UBAH', 'Warna toko', '', i.warna_merek); return { ok: 1 }; } };
A['tema.simpanPribadi'] = { tulis: true, bebas: true, terbatas: true, fn: function (c, p) { if (p.mode && ['siang', 'malam', 'otomatis'].indexOf(p.mode) > -1) pusat_().ubah('Pengguna', c.uid, { mode_tampilan: p.mode }); if (p.warna !== undefined && c.kid) { if (profil_(c.db).izinkan_warna_staf !== '1') throw galat_('TOLAK', 'Pemilik belum mengizinkan warna pribadi.'); pusat_().ubah('Keanggotaan', c.kid, { warna_pribadi: p.warna ? warnaSah_(p.warna) : '' }); } return { ok: 1 }; } };
A['toko.ambil'] = { peran: 'PEMILIK', cache: 1, fn: function (c) { var p = profil_(c.db); return { nama: c.toko, jenis: c.jenis, zona: c.zona, profil: p, notif: matriksNotif_(p), wa_token: samarkan_(prop_('WA_' + c.tid)), kejadian: KEJADIAN_TOKO }; } };
A['toko.simpan'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) {
  var P = pusat_(), t = {}; if (p.nama !== undefined) { wajib_(p, { nama: 'Nama toko' }); t.nama_usaha = teks_(p.nama, 80); } if (p.zona && ZONA[p.zona]) t.zona_waktu = p.zona; if (p.jenis && JENIS_USAHA[p.jenis]) t.jenis_usaha = p.jenis; if (Object.keys(t).length) P.ubah('Tenant', c.tid, t);
  var i = {}, q = p.profil || {}; ['alamat', 'rekening', 'struk_atas', 'struk_bawah'].forEach(function (k) { if (q[k] !== undefined) i[k] = teks_(q[k], 300); }); if (q.struk_template !== undefined) i.struk_template = String(q.struk_template).slice(0, 5000);
  if (q.no_wa !== undefined) i.no_wa = hp_(q.no_wa); if (q.struk_lebar) i.struk_lebar = +q.struk_lebar === 80 ? 80 : 58; if (q.pembulatan !== undefined) i.pembulatan = [0, 100, 500, 1000].indexOf(+q.pembulatan) > -1 ? +q.pembulatan : 0; if (q.wajib_shift !== undefined) i.wajib_shift = +q.wajib_shift ? 1 : 0; if (q.panduan_selesai !== undefined) i.panduan_selesai = teks_(q.panduan_selesai, 200);
  if (q.pajak_persen !== undefined) { if (+q.pajak_persen && !c.fitur.diskon_pajak) throw galat_('PAKET', 'Pajak tersedia mulai paket Basic.'); i.pajak_persen = angka_(q.pajak_persen, 0, 100); i.pajak_termasuk = +q.pajak_termasuk ? 1 : 0; }
  ['logo', 'qris'].forEach(function (k) { if (q[k + '_data']) i[k + '_file_id'] = simpanBerkas_(c, q[k + '_data'], k); else if (q[k + '_hapus']) i[k + '_file_id'] = ''; });
  setProfil_(c.db, i); if (!(Object.keys(i).length === 1 && i.panduan_selesai !== undefined)) audit_(c, 'UBAH', 'Pengaturan toko', '', Object.keys(i).concat(Object.keys(t)).join(', ')); return { ok: 1 };
} };

/* ---------- Berkas (foto, logo, bukti) — privat di Drive, dibuka lewat server ---------- */
function simpanBerkas_(c, dataUrl, nama) {
  var m = /^data:(image\/(?:png|jpeg|webp)|application\/pdf);base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || '')); if (!m) throw galat_('ISIAN', 'Berkas harus JPG, PNG, WebP, atau PDF.');
  var byte = Math.floor(m[2].length * 0.75); if (byte > 1100000) throw galat_('ISIAN', 'Ukuran berkas maksimal 1 MB.');
  var pr = profil_(c.db), pakai = +pr.lampiran_byte + byte; if (pakai > (c.batas.lampiran_mb || 25) * 1048576) throw galat_('KUOTA', 'Penyimpanan lampiran sudah penuh (' + c.batas.lampiran_mb + ' MB).');
  var f = DriveApp.getFolderById(c.folder_id).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], teks_(nama, 40) + '-' + acak_(6) + '.' + m[1].split('/')[1].replace('jpeg', 'jpg'))); setProfil_(c.db, { lampiran_byte: pakai }); return f.getId();
}
function bacaBerkas_(id, folder) {
  var k = 'f_' + id, h = CacheX.get(k); if (h && h.f === folder) return h.d; var f = DriveApp.getFileById(id), pr = f.getParents(), ok = false; while (pr.hasNext()) if (pr.next().getId() === folder) ok = true; if (!ok) throw galat_('TOLAK', 'Berkas tidak dapat dibuka.');
  var b = f.getBlob(), d = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); if (d.length < 400000) CacheX.put(k, { f: folder, d: d }, 21600); return d;
}
A['berkas.ambil'] = { fn: function (c, p) { var o = {}; (p.ids || []).slice(0, 8).forEach(function (id) { try { o[id] = bacaBerkas_(String(id), c.folder_id); } catch (e) { o[id] = ''; } }); return o; } };

/* Kasir.gs */
/* ============================================================================
 * Kasir.gs — Penjualan, verifikasi QRIS/transfer, refund, struk digital, shift & kas, kuota.
 * ========================================================================== */
function pakai_(c) {
  var db = c.db, k = db.ambil('Kuota', periode_(c)), P = pusat_();
  return { penjualan: k ? k.penjualan : 0, wo: k ? k.wo : 0, produk: db.cari('Produk', function (x) { return x.status === 'AKTIF'; }).length, akun: P.cari('Keanggotaan', function (x) { return x.tenant_id === c.tid && x.status === 'AKTIF'; }).length,
    perangkat: P.cari('Perangkat', function (x) { return x.tenant_id === c.tid && x.status === 'AKTIF'; }).length, lampiran_mb: Math.round(+profil_(db).lampiran_byte / 104857.6) / 10 };
}
function naikKuota_(c, apa, n) { var id = periode_(c), k = c.db.ambil('Kuota', id), i = {}; i[apa] = Math.max(0, (k ? k[apa] : 0) + n); if (!k) i = Object.assign({ penjualan: 0, wo: 0 }, i); c.db.simpan('Kuota', id, i); }
function cekKuotaJual_(c) { var k = c.db.ambil('Kuota', periode_(c)), n = (k ? k.penjualan : 0), awal = awalHari_(periode_(c) + '-01', c.z), tunggu = c.db.cari('Penjualan', function (x) { return x.status === 'MENUNGGU' && x.dibuat_at >= awal; }).length; if (n + tunggu >= c.batas.penjualan) throw galat_('KUOTA_JUAL', 'Kuota penjualan bulan ini sudah habis, ' + c.batas.penjualan + ' dari ' + c.batas.penjualan + '.'); }

/* Data layar kasir: katalog ringkas, dimuat sekali lalu dicari di perangkat */
A['kasir.data'] = { peran: 'KASIR', cache: 1, fn: function (c) {
  return { produk: c.db.cari('Produk', function (x) { return x.status === 'AKTIF'; }).map(function (x) { return { id: x.id, n: x.nama, j: x.jenis === 'JASA' ? 1 : 0, k: x.kategori_id, h: x.harga_jual, s: x.stok, sku: x.sku, b: x.barcode, st: x.satuan, f: x.foto_file_id, v: x.versi }; }), kategori: kategori_(c.db), pelanggan: c.fitur.bengkel ? c.db.cari('Pelanggan', function (x) { return x.status === 'AKTIF'; }).map(function (x) { return { id: x.id, n: x.nama, w: x.no_wa }; }) : [] };
} };
function kategori_(db) { return db.cari('Kategori', function (k) { return k.status === 'AKTIF'; }).slice().sort(function (a, b) { return a.urutan - b.urutan; }).map(function (k) { return { id: k.id, nama: k.nama }; }); }
function shiftBuka_(c) { return c.db.cari('Shift', function (s) { return s.kasir_id === c.uid && s.status === 'BUKA'; })[0] || null; }

function hitungKeranjang_(c, items, diskonTotal) {
  if (!items || !items.length) throw galat_('ISIAN', 'Keranjang masih kosong.'); if (items.length > 100) throw galat_('ISIAN', 'Maksimal 100 baris per penjualan.');
  var pr = profil_(c.db), sub = 0, adaDiskon = +diskonTotal > 0, gabung = {}, baris = items.map(function (i) {
    var p = c.db.wajib('Produk', i.id, 'Produk'), q = bulat3_(angka_(i.q, 0, 100000)); if (p.status !== 'AKTIF') throw galat_('ISIAN', p.nama + ' sudah diarsipkan.'); if (q <= 0) throw galat_('ISIAN', 'Jumlah ' + p.nama + ' harus lebih dari 0.');
    var h = p.harga_jual || Math.round(angka_(i.h, 0, 1e10)); if (!h) throw galat_('ISIAN', 'Isi dulu harga ' + p.nama + '.'); var d = Math.round(angka_(i.d, 0, h * q)); if (d) adaDiskon = true;
    if (p.jenis === 'BARANG') gabung[p.id] = bulat3_((gabung[p.id] || 0) + q); var s = Math.round(h * q) - d; sub += s; return { p: p, q: q, h: h, d: d, s: s };
  });
  if (adaDiskon) { if (!c.fitur.diskon_pajak) throw galat_('PAKET', 'Diskon tersedia mulai paket Basic.'); perluIzin_(c, 'diskon'); }
  Object.keys(gabung).forEach(function (id) { var p = c.db.ambil('Produk', id); if (p.stok < gabung[id]) { var e = galat_('STOK', p.stok > 0 ? 'Stok ' + p.nama + ' tinggal ' + p.stok + '.' : 'Stok ' + p.nama + ' sudah habis.'); e.data = { id: id, stok: p.stok }; throw e; } });
  var dt = Math.round(angka_(diskonTotal, 0, sub)), dasar = sub - dt, pj = c.fitur.diskon_pajak ? +pr.pajak_persen : 0, pajak = pj ? Math.round(pr.pajak_termasuk === '1' ? dasar - dasar / (1 + pj / 100) : dasar * pj / 100) : 0;
  var tot = dasar + (pr.pajak_termasuk === '1' ? 0 : pajak), b = +pr.pembulatan, bt = b ? Math.round(tot / b) * b : tot; return { baris: baris, gabung: gabung, subtotal: sub, diskon: dt, pajak: pajak, bulat: bt - tot, total: bt };
}
var METODE = { TUNAI: 'Tunai', QRIS: 'QRIS', TRANSFER: 'Transfer' };

/* Simpan penjualan: tahan dobel klik, koneksi putus, dan proses terhenti di tengah jalan */
A['jual.simpan'] = { tulis: true, peran: 'KASIR', fn: function (c, p) {
  var db = c.db; if (!/^[\w-]{12,60}$/.test(p.kunci || '')) throw galat_('ISIAN', 'Kunci transaksi tidak sah.');
  var lama = db.cari('Penjualan', function (x) { return x.kunci_unik === p.kunci; })[0]; if (lama) return hasilJual_(c, lama, true);
  cekKuotaJual_(c); var sh = null; if (c.fitur.shift) { sh = shiftBuka_(c); if (!sh && profil_(db).wajib_shift === '1') throw galat_('SHIFT', 'Buka shift dulu sebelum menyimpan penjualan.'); }
  var h = hitungKeranjang_(c, p.items, p.diskon); if (p.total !== undefined && Math.round(p.total) !== h.total) { var e = galat_('HARGA', 'Harga berubah. Total sekarang ' + rp_(h.total) + '. Periksa lagi sebelum menyimpan.'); e.data = { total: h.total, produk: h.baris.map(function (b) { return { id: b.p.id, h: b.p.harga_jual, s: b.p.stok, v: b.p.versi }; }) }; throw e; }
  return hasilJual_(c, catatJual_(c, { kunci: p.kunci, metode: p.metode, diterima: p.diterima, sudah: p.sudah_diterima, pelanggan_id: p.pelanggan_id, shift: sh, h: h, stok: true }), false);
} };
function catatJual_(c, o) {
  var db = c.db, w = kini_(), h = o.h, m = METODE[o.metode] ? o.metode : 'TUNAI', lunas = m === 'TUNAI', id = uid_(), verif = '';
  o.diterima = Math.round(angka_(o.diterima, 0, 1e12));
  if (m === 'TUNAI') { if (o.diterima < h.total) throw galat_('ISIAN', 'Uang diterima kurang dari total.', { diterima: 'Kurang ' + rp_(h.total - o.diterima) }); }
  else if (o.sudah) { perluIzin_(c, 'verifikasi'); lunas = true; verif = c.oleh; }
  var pl = o.pelanggan_id ? db.wajib('Pelanggan', o.pelanggan_id, 'Pelanggan') : null, nomor = nomor_(db, 'INV-' + tglLokal_(w, c.z).slice(2).split('-').reverse().join(''), 3);
  var item = h.baris.map(function (b) { return { id: uid_(), penjualan_id: id, produk_id: b.p ? b.p.id : '', nama: b.p ? b.p.nama : b.nama, jenis: b.p ? b.p.jenis : b.jenis, qty: b.q, harga: b.h, diskon: b.d || 0, hpp: b.hpp !== undefined ? b.hpp : b.p.hpp_rata, subtotal: b.s, qty_refund: 0, waktu: w }; });
  var stok = o.stok ? Object.keys(h.gabung).map(function (pid) { var x = db.ambil('Produk', pid); return { id: uid_(), pid: pid, q: h.gabung[pid], v: x.versi, sisa: bulat3_(x.stok - h.gabung[pid]), hpp: x.hpp_rata }; }) : [];
  var bayar = { id: uid_(), penjualan_id: id, metode: m, nominal: h.total, diterima: m === 'TUNAI' ? o.diterima : h.total, kembali: m === 'TUNAI' ? o.diterima - h.total : 0, status: lunas ? 'LUNAS' : 'MENUNGGU', diverifikasi_oleh: verif, waktu: w };
  var j = db.tambah('Penjualan', { id: id, nomor: nomor, kunci_unik: o.kunci, shift_id: o.shift ? o.shift.id : '', kasir_id: c.uid, kasir: c.oleh, pelanggan_id: pl ? pl.id : '', pelanggan: pl ? pl.nama : '', wo_id: o.wo_id || '', subtotal: h.subtotal, diskon: h.diskon, pajak: h.pajak, pembulatan: h.bulat, total: h.total,
    hpp: Math.round(item.reduce(function (a, i) { return a + i.hpp * i.qty; }, 0)), metode: m, status: lunas ? 'SELESAI' : 'MENUNGGU', status_tulis: 'MENULIS', token_struk: acak_(22), dibuat_at: w, final_at: lunas ? w : '' });
  var kq = db.ambil('Kuota', periode_(c)); j.isi_sementara = JSON.stringify({ item: item, stok: stok, bayar: bayar, oleh: c.oleh, kuota: lunas ? { id: periode_(c), n: (kq ? kq.penjualan : 0) + 1 } : null });
  j._isi = { item: item, bayar: bayar };
  CacheX.c().put('tulis_' + db.p, '1', 21600); db.tulis(['Urut', 'Penjualan']);                 // 1) induk + salinan lengkap ditulis lebih dulu
  terapkanJual_(db, j);
  db.tulis(['Item_Penjualan', 'Pembayaran', 'Mutasi_Stok', 'Produk', 'Kuota']);                 // 2) rinciannya
  db.ubah('Penjualan', id, { status_tulis: 'SELESAI', isi_sementara: '' }); db.tulis(['Penjualan']); CacheX.c().remove('tulis_' + db.p);   // 3) tandai selesai
  if (lunas && pl) pesanToko_(c, 'STRUK', pl, { nomor: nomor, total: rp_(h.total), tautan: urlApp_('struk/' + c.kode + '.' + j.token_struk) }); return j;
}
function terapkanJual_(db, j, pulih) {
  var s = JSON.parse(j.isi_sementara), ada = {}; if (pulih) ['Item_Penjualan', 'Pembayaran', 'Mutasi_Stok'].forEach(function (t) { db.semua(t).forEach(function (r) { ada[r.id] = 1; }); });
  s.item.forEach(function (i) { if (!ada[i.id]) db.tambah('Item_Penjualan', i); }); if (!ada[s.bayar.id]) db.tambah('Pembayaran', s.bayar);
  s.stok.forEach(function (m) { if (!ada[m.id]) db.tambah('Mutasi_Stok', { id: m.id, produk_id: m.pid, jenis: 'TERJUAL', qty_masuk: 0, qty_keluar: m.q, sisa: m.sisa, hpp: m.hpp, ref_jenis: 'Penjualan', ref_id: j.id, ref_nomor: j.nomor, alasan: '', oleh: s.oleh, waktu: j.dibuat_at }); var p = db.ambil('Produk', m.pid); if (p && p.versi === m.v) db.ubah('Produk', m.pid, { stok: m.sisa, versi: p.versi + 1 }); });
  if (s.kuota) { var k = db.ambil('Kuota', s.kuota.id); if (!k || k.penjualan < s.kuota.n) db.simpan('Kuota', s.kuota.id, { penjualan: s.kuota.n, wo: k ? k.wo : 0 }); }
}
/* Lanjutkan penyimpanan yang terhenti (dipanggil di awal setiap tulis bila ada tanda, dan tiap malam) */
function pulihkanTulis_(db, paksa) {
  if (!paksa && !CacheX.c().get('tulis_' + db.p)) return 0; var r = db.cari('Penjualan', function (x) { return x.status_tulis === 'MENULIS' && x.isi_sementara; });
  r.forEach(function (j) { terapkanJual_(db, j, true); db.ubah('Penjualan', j.id, { status_tulis: 'SELESAI', isi_sementara: '' }); });
  if (r.length) db.tulis(['Item_Penjualan', 'Pembayaran', 'Mutasi_Stok', 'Produk', 'Kuota', 'Penjualan']); CacheX.c().remove('tulis_' + db.p); return r.length;
}
function hasilJual_(c, j, ulang) { if (j.status_tulis === 'MENULIS') { pulihkanTulis_(c.db, true); } var d = rincianJual_(c, j); d.ulang = ulang; d.stok = d.item.filter(function (i) { return i.jenis === 'BARANG' && i.produk_id; }).map(function (i) { var p = c.db.ambil('Produk', i.produk_id); return { id: p.id, s: p.stok, v: p.versi }; }); d.pakai = (c.db.ambil('Kuota', periode_(c)) || {}).penjualan || 0; return d; }
function rincianJual_(c, j) {
  var db = c.db, b = j._isi ? j._isi.bayar : db.cari('Pembayaran', function (x) { return x.penjualan_id === j.id; })[0] || {}, rf = j._isi ? [] : db.cari('Refund', function (x) { return x.penjualan_id === j.id; }), it = j._isi ? j._isi.item : db.cari('Item_Penjualan', function (x) { return x.penjualan_id === j.id; });   // penjualan baru: tidak perlu membaca tab besar
  return { id: j.id, nomor: j.nomor, waktu: j.dibuat_at, kasir: j.kasir, pelanggan: j.pelanggan, pelanggan_wa: j.pelanggan_id ? (db.ambil('Pelanggan', j.pelanggan_id) || {}).no_wa || '' : '', wo_id: j.wo_id, subtotal: j.subtotal, diskon: j.diskon, pajak: j.pajak, bulat: j.pembulatan, total: j.total, metode: j.metode, status: j.status, diterima: b.diterima, kembali: b.kembali, verifikasi: b.diverifikasi_oleh, struk: c.kode + '.' + j.token_struk,
    laba: c.peran && pemilik_(c) && c.fitur.laba ? j.total - j.pajak - j.hpp : null, item: it.map(function (i) { return { id: i.id, produk_id: i.produk_id, nama: i.nama, jenis: i.jenis, qty: i.qty, harga: i.harga, diskon: i.diskon, subtotal: i.subtotal, qty_refund: i.qty_refund }; }), refund: rf.map(function (r) { return { nomor: r.nomor, nominal: r.nominal, alasan: r.alasan, oleh: r.oleh, waktu: r.waktu }; }) };
}
A['jual.daftar'] = { peran: 'KASIR', cache: 1, fn: function (c, p) {
  var r = rentang_(c, p), cari = teks_(p.cari).toLowerCase(), d = c.db.sejak('Penjualan', 'dibuat_at', r.a).filter(function (x) { return x.dibuat_at >= r.a && x.dibuat_at <= r.b && (pemilik_(c) || x.kasir_id === c.uid) && (!p.metode || x.metode === p.metode) && (!p.status || x.status === p.status) && (!cari || (x.nomor + ' ' + x.pelanggan + ' ' + x.kasir).toLowerCase().indexOf(cari) > -1); }).reverse(), n = 25, h = angka_(p.hal, 1, 9999) || 1;
  return { jumlah: d.length, total: d.reduce(function (a, x) { return a + (x.status === 'MENUNGGU' || x.status === 'BATAL' ? 0 : x.total); }, 0), hal: h, maks: Math.max(1, Math.ceil(d.length / n)), baris: d.slice((h - 1) * n, h * n).map(function (x) { return { id: x.id, nomor: x.nomor, waktu: x.dibuat_at, kasir: x.kasir, pelanggan: x.pelanggan, metode: x.metode, total: x.total, status: x.status }; }) };
} };
A['jual.detail'] = { peran: 'KASIR', cache: 1, fn: function (c, p) { var j = c.db.wajib('Penjualan', p.id, 'Penjualan'); if (!pemilik_(c) && j.kasir_id !== c.uid) throw galat_('TOLAK', 'Penjualan ini dibuat kasir lain.'); return rincianJual_(c, j); } };
A['jual.verifikasi'] = { tulis: true, peran: 'KASIR', terbatas: true, fn: function (c, p) {
  perluIzin_(c, 'verifikasi'); var db = c.db, j = db.wajib('Penjualan', p.id, 'Penjualan'), b = db.cari('Pembayaran', function (x) { return x.penjualan_id === j.id; })[0]; if (j.status !== 'MENUNGGU') return rincianJual_(c, j);
  if (p.terima) { db.ubah('Penjualan', j.id, { status: 'SELESAI', final_at: kini_() }); db.ubah('Pembayaran', b.id, { status: 'LUNAS', diverifikasi_oleh: c.oleh }); naikKuota_(c, 'penjualan', 1); if (j.pelanggan_id) pesanToko_(c, 'STRUK', db.ambil('Pelanggan', j.pelanggan_id), { nomor: j.nomor, total: rp_(j.total), tautan: urlApp_('struk/' + c.kode + '.' + j.token_struk) }); }
  else { db.ubah('Penjualan', j.id, { status: 'BATAL', final_at: '' }); db.ubah('Pembayaran', b.id, { status: 'BATAL', diverifikasi_oleh: c.oleh }); if (!j.wo_id) db.cari('Item_Penjualan', function (i) { return i.penjualan_id === j.id && i.jenis === 'BARANG'; }).forEach(function (i) { gerakStok_(c, i.produk_id, i.qty, 'BATAL_JUAL', { jenis: 'Penjualan', id: j.id, nomor: j.nomor }, 'Pembayaran tidak masuk', i.hpp); }); else db.ubah('Work_Order', j.wo_id, { penjualan_id: '' }); }
  audit_(c, p.terima ? 'VERIFIKASI' : 'BATAL', 'Penjualan', j.id, j.nomor + ' ' + rp_(j.total)); return rincianJual_(c, j);
} };
A['jual.refund'] = { tulis: true, peran: 'KASIR', terbatas: true, fn: function (c, p) {
  perluIzin_(c, 'refund'); var db = c.db, j = db.wajib('Penjualan', p.id, 'Penjualan'), sama = p.kunci && db.cari('Refund', function (x) { return x.kunci_unik === p.kunci; })[0]; if (sama) return rincianJual_(c, j);
  if (j.status !== 'SELESAI' && j.status !== 'REFUND_SEBAGIAN') throw galat_('ISIAN', 'Penjualan ini tidak bisa direfund.'); wajib_(p, { alasan: 'Alasan refund' });
  var rid = uid_(), nom = 0, hp = 0, rasio = j.subtotal ? j.total / j.subtotal : 1, nomor = nomor_(db, 'RF-' + tglLokal_(kini_(), c.z).slice(2).split('-').reverse().join(''), 3), n = 0;
  (p.items || []).forEach(function (q) { var i = db.wajib('Item_Penjualan', q.id, 'Barang'), k = bulat3_(angka_(q.q, 0, bulat3_(i.qty - i.qty_refund))); if (i.penjualan_id !== j.id || !k) return; n++; var u = Math.round(i.subtotal / i.qty * k * rasio); nom += u; var balik = q.stok && i.jenis === 'BARANG' && i.produk_id ? 1 : 0; if (balik) { gerakStok_(c, i.produk_id, k, 'REFUND', { jenis: 'Refund', id: rid, nomor: nomor }, teks_(p.alasan), i.hpp); hp += i.hpp * k; } db.tambah('Item_Refund', { refund_id: rid, item_penjualan_id: i.id, produk_id: i.produk_id, qty: k, nominal: u, kembali_stok: balik }); db.ubah('Item_Penjualan', i.id, { qty_refund: bulat3_(i.qty_refund + k) }); });
  if (!n) throw galat_('ISIAN', 'Pilih barang yang direfund.'); var habis = db.cari('Item_Penjualan', function (i) { return i.penjualan_id === j.id; }).every(function (i) { return i.qty_refund >= i.qty; }), sdh = db.cari('Refund', function (r) { return r.penjualan_id === j.id; }).reduce(function (a, r) { return a + r.nominal; }, 0); if (habis || nom > j.total - sdh) nom = j.total - sdh;
  var s = c.fitur.shift ? shiftBuka_(c) : null; db.tambah('Refund', { id: rid, nomor: nomor, penjualan_id: j.id, kunci_unik: p.kunci || '', shift_id: s ? s.id : '', metode: j.metode, alasan: teks_(p.alasan, 200), nominal: nom, hpp: Math.round(hp), oleh: c.oleh, waktu: kini_() });
  db.ubah('Penjualan', j.id, { status: habis ? 'REFUND' : 'REFUND_SEBAGIAN' }); audit_(c, 'REFUND', 'Penjualan', j.id, j.nomor + ' ' + rp_(nom) + ': ' + p.alasan); return rincianJual_(c, j);
} };
/* Struk digital publik: token acak, berlaku 30 hari, hanya isi struk */
A['struk.publik'] = { publik: true, cache: 300, fn: function (c, p) {
  var b = String(p.kode || '').split('.'), t = pusat_().cari('Tenant', function (x) { return x.kode === b[0] && x.file_id; })[0], habis = galat_('KEDALUWARSA', 'Struk ini sudah tidak tersedia.'); if (!t || !b[1] || b[1].length < 20) throw habis;
  var x = dasarToko_(pusat_(), t), k = Object.assign({}, x, { db: berkas_(t.file_id, 'T') }), j = k.db.cari('Penjualan', function (y) { return y.token_struk === b[1]; })[0]; if (!j || new Date(j.dibuat_at) < Date.now() - 30 * 86400000 || j.status === 'BATAL') throw habis;
  var pr = profil_(k.db), d = rincianJual_(k, j); delete d.laba; delete d.pelanggan_wa; delete d.wo_id; delete d.verifikasi; d.item.forEach(function (i) { delete i.produk_id; delete i.id; }); return { toko: { nama: t.nama_usaha, alamat: pr.alamat, no_wa: pr.no_wa, warna: pr.warna_merek, logo: pr.logo_file_id ? bacaBerkas_(pr.logo_file_id, t.folder_id) : '', bawah: pr.struk_bawah, atas: pr.struk_atas, z: x.z }, jual: d };
} };

/* ---------- Shift & kas ---------- */
function hitungShift_(c, s) {
  var db = c.db, o = { kas_awal: s.kas_awal, tunai: 0, qris: 0, transfer: 0, masuk: 0, keluar: 0, refund: 0, jumlah: 0 };
  db.sejak('Penjualan', 'dibuat_at', s.buka_at).forEach(function (j) { if (j.shift_id !== s.id || j.status === 'BATAL' || j.status === 'MENUNGGU') return; o.jumlah++; o[j.metode.toLowerCase()] += j.total; });
  db.sejak('Refund', 'waktu', s.buka_at).forEach(function (r) { if (r.shift_id === s.id && r.metode === 'TUNAI') o.refund += r.nominal; }); db.sejak('Kas', 'waktu', s.buka_at).forEach(function (k) { if (k.shift_id === s.id) o[k.jenis === 'MASUK' ? 'masuk' : 'keluar'] += k.nominal; });
  o.harapan = o.kas_awal + o.tunai - o.refund + o.masuk - o.keluar; return o;
}
A['shift.info'] = { peran: 'KASIR', fitur: 'shift', cache: 1, fn: function (c) {
  var s = shiftBuka_(c), r = c.db.cari('Shift', function (x) { return x.status === 'TUTUP' && (pemilik_(c) || x.kasir_id === c.uid); }).slice(-15).reverse();
  return { buka: s ? { id: s.id, kasir: s.kasir, buka_at: s.buka_at, hitung: hitungShift_(c, s), kas: c.db.cari('Kas', function (k) { return k.shift_id === s.id; }).reverse() } : null, lain: pemilik_(c) ? c.db.cari('Shift', function (x) { return x.status === 'BUKA' && x.kasir_id !== c.uid; }).map(function (x) { return { kasir: x.kasir, buka_at: x.buka_at }; }) : [], riwayat: r.map(function (x) { return { id: x.id, kasir: x.kasir, buka_at: x.buka_at, tutup_at: x.tutup_at, harapan: x.kas_harapan, fisik: x.kas_fisik, selisih: x.selisih, alasan: x.alasan }; }) };
} };
A['shift.buka'] = { tulis: true, peran: 'KASIR', fitur: 'shift', fn: function (c, p) { if (shiftBuka_(c)) throw galat_('ISIAN', 'Shift Anda masih terbuka.'); var s = c.db.tambah('Shift', { kasir_id: c.uid, kasir: c.oleh, kas_awal: Math.round(angka_(p.kas_awal, 0, 1e10)), buka_at: kini_(), status: 'BUKA' }); return { id: s.id }; } };
A['shift.tutup'] = { tulis: true, peran: 'KASIR', fitur: 'shift', terbatas: true, fn: function (c, p) {
  var s = shiftBuka_(c); if (!s) throw galat_('ISIAN', 'Tidak ada shift yang terbuka.'); if (p.fisik === '' || p.fisik === undefined) throw galat_('ISIAN', 'Isi uang yang dihitung di laci.', { fisik: 'Wajib diisi' }); var h = hitungShift_(c, s), f = Math.round(angka_(p.fisik, 0, 1e10)), d = f - h.harapan; if (d && !teks_(p.alasan)) throw galat_('ISIAN', 'Selisih ' + rp_(d) + '. Isi alasannya dulu.', { alasan: 'Wajib diisi karena ada selisih' });
  c.db.ubah('Shift', s.id, { tutup_at: kini_(), kas_harapan: h.harapan, kas_fisik: f, selisih: d, alasan: teks_(p.alasan, 200), ringkasan: JSON.stringify(h), status: 'TUTUP' }); audit_(c, 'TUTUP', 'Shift', s.id, 'Selisih ' + rp_(d)); return { selisih: d, hitung: h };
} };
A['kas.catat'] = { tulis: true, peran: 'KASIR', fitur: 'shift', fn: function (c, p) { var s = shiftBuka_(c); if (!s) throw galat_('SHIFT', 'Buka shift dulu.'); var n = Math.round(angka_(p.nominal, 0, 1e10)); if (!n) throw galat_('ISIAN', 'Nominal wajib diisi.', { nominal: 'Wajib diisi' }); wajib_(p, { keterangan: 'Keterangan' }); if (p.jenis !== 'MASUK' && n > hitungShift_(c, s).harapan) throw galat_('ISIAN', 'Kas di laci tidak cukup.', { nominal: 'Melebihi kas di laci' }); c.db.tambah('Kas', { shift_id: s.id, jenis: p.jenis === 'MASUK' ? 'MASUK' : 'KELUAR', nominal: n, keterangan: teks_(p.keterangan, 120), oleh: c.oleh, waktu: kini_() }); return { ok: 1 }; } };

/* Stok.gs */
/* ============================================================================
 * Stok.gs — Produk, kategori, mutasi stok, opname, supplier, pembelian.
 * ========================================================================== */
/* Satu-satunya pintu perubahan stok (selain penjualan). Saldo dan riwayat selalu ditulis bersama. */
function gerakStok_(c, pid, delta, jenis, ref, alasan, hppMasuk) {
  var db = c.db, p = db.wajib('Produk', pid, 'Produk'); delta = bulat3_(delta); if (!delta || p.jenis === 'JASA') return p; var sisa = bulat3_(p.stok + delta); if (sisa < 0) throw galat_('STOK', 'Stok ' + p.nama + ' tinggal ' + p.stok + '.');
  var hpp = p.hpp_rata; if (delta > 0 && hppMasuk !== undefined) hpp = Math.round((Math.max(0, p.stok) * p.hpp_rata + delta * hppMasuk) / (Math.max(0, p.stok) + delta));
  db.tambah('Mutasi_Stok', { produk_id: pid, jenis: jenis, qty_masuk: delta > 0 ? delta : 0, qty_keluar: delta < 0 ? -delta : 0, sisa: sisa, hpp: hppMasuk !== undefined ? hppMasuk : p.hpp_rata, ref_jenis: ref ? ref.jenis : '', ref_id: ref ? ref.id : '', ref_nomor: ref ? ref.nomor : '', alasan: teks_(alasan, 200), oleh: c.oleh, waktu: kini_() });
  return db.ubah('Produk', pid, { stok: sisa, hpp_rata: hpp, versi: p.versi + 1 });
}
A['produk.daftar'] = { peran: 'KASIR GUDANG', cache: 1, fn: function (c) {
  var lihatModal = pemilik_(c) || c.peran.indexOf('GUDANG') > -1, d = c.db.semua('Produk'), aktif = d.filter(function (x) { return x.status === 'AKTIF'; });
  return { batas: c.batas.produk, aktif: aktif.length, habis: aktif.filter(function (x) { return x.jenis === 'BARANG' && x.stok <= 0; }).length, nilai: lihatModal ? Math.round(aktif.reduce(function (a, x) { return a + (x.jenis === 'BARANG' ? x.stok * x.hpp_rata : 0); }, 0)) : null, kategori: kategori_(c.db),
    produk: d.map(function (x) { return { id: x.id, jenis: x.jenis, sku: x.sku, barcode: x.barcode, nama: x.nama, kategori_id: x.kategori_id, satuan: x.satuan, harga_jual: x.harga_jual, hpp: lihatModal ? x.hpp_rata : null, stok: x.stok, foto: x.foto_file_id, status: x.status }; }) };
} };
A['produk.simpan'] = { tulis: true, peran: 'GUDANG', fn: function (c, p) {
  var db = c.db, l = p.id ? db.wajib('Produk', p.id, 'Produk') : null; wajib_(p, { nama: 'Nama produk' }); var jenis = p.jenis === 'JASA' ? 'JASA' : 'BARANG', hj = Math.round(angka_(p.harga_jual, 0, 1e10)); if (jenis === 'BARANG' && !hj) throw galat_('ISIAN', 'Harga jual wajib diisi.', { harga_jual: 'Harga jual wajib diisi' });
  if (!l) cekProduk_(c, 1); var bc = teks_(p.barcode, 40), sku = teks_(p.sku, 40);
  db.semua('Produk').forEach(function (x) { if (x.id === p.id || x.status !== 'AKTIF') return; if (bc && x.barcode === bc) throw galat_('ISIAN', 'Barcode sudah dipakai ' + x.nama + '.', { barcode: 'Sudah dipakai ' + x.nama }); if (sku && x.sku.toLowerCase() === sku.toLowerCase()) throw galat_('ISIAN', 'SKU sudah dipakai ' + x.nama + '.', { sku: 'Sudah dipakai ' + x.nama }); });
  var i = { jenis: l ? l.jenis : jenis, nama: teks_(p.nama, 100), sku: sku, barcode: bc, kategori_id: p.kategori_id && db.ambil('Kategori', p.kategori_id) ? p.kategori_id : '', satuan: teks_(p.satuan, 20) || (jenis === 'JASA' ? 'jasa' : 'pcs'), harga_jual: hj, diubah_at: kini_() };
  if (p.foto_data) i.foto_file_id = simpanBerkas_(c, p.foto_data, 'produk'); else if (p.foto_hapus) i.foto_file_id = '';
  if (l) { if (l.harga_jual !== hj) audit_(c, 'HARGA', 'Produk', l.id, l.nama + ' ' + rp_(l.harga_jual) + ' menjadi ' + rp_(hj)); i.versi = l.versi + 1; if (p.hpp !== undefined && p.hpp !== '' && l.stok <= 0) i.hpp_rata = Math.round(angka_(p.hpp, 0, 1e10)); db.ubah('Produk', l.id, i); return { id: l.id }; }
  var hpp = Math.round(angka_(p.hpp, 0, 1e10)), n = db.tambah('Produk', Object.assign(i, { hpp_rata: hpp, stok: 0, status: 'AKTIF', versi: 1 })); if (jenis === 'BARANG' && +p.stok_awal > 0) gerakStok_(c, n.id, angka_(p.stok_awal, 0, 1e6), 'STOK_AWAL', null, 'Stok awal', hpp); return { id: n.id };
} };
function cekProduk_(c, n) { var a = c.db.cari('Produk', function (x) { return x.status === 'AKTIF'; }).length; if (a + n > c.batas.produk) throw galat_('KUOTA', 'Paket ' + c.paket.nama + ' memuat ' + c.batas.produk + ' produk aktif. Arsipkan produk lama atau upgrade paket.'); }
A['produk.arsip'] = { tulis: true, peran: 'GUDANG', fn: function (c, p) { var x = c.db.wajib('Produk', p.id, 'Produk'), a = p.arsip !== false; if (!a) cekProduk_(c, 1); c.db.ubah('Produk', x.id, { status: a ? 'ARSIP' : 'AKTIF', versi: x.versi + 1 }); audit_(c, a ? 'ARSIP' : 'PULIH', 'Produk', x.id, x.nama); return { ok: 1 }; } };
/* Impor CSV: baris benar tetap masuk, baris salah dilaporkan dengan nomor baris */
A['produk.impor'] = { tulis: true, peran: 'GUDANG', fn: function (c, p) {
  var db = c.db, salah = [], n = 0, sisa = c.batas.produk - db.cari('Produk', function (x) { return x.status === 'AKTIF'; }).length, kat = {}, ada = {}; db.semua('Kategori').forEach(function (k) { kat[k.nama.toLowerCase()] = k.id; }); db.semua('Produk').forEach(function (x) { if (x.status === 'AKTIF') { if (x.sku) ada['s' + x.sku.toLowerCase()] = 1; if (x.barcode) ada['b' + x.barcode] = 1; } });
  (p.baris || []).slice(0, 500).forEach(function (b, i) {
    var no = i + 2, nama = teks_(b.nama, 100), h = Math.round(angka_(String(b.harga_jual || '').replace(/[^\d]/g, ''), 0, 1e10)), jasa = /jasa/i.test(b.jenis || ''); if (!nama) return salah.push({ no: no, pesan: 'Nama kosong' }); if (!h && !jasa) return salah.push({ no: no, pesan: 'Harga jual kosong' }); if (n >= sisa) return salah.push({ no: no, pesan: 'Batas produk paket sudah penuh' });
    var sku = teks_(b.sku, 40), bc = teks_(b.barcode, 40); if ((sku && ada['s' + sku.toLowerCase()]) || (bc && ada['b' + bc])) return salah.push({ no: no, pesan: 'SKU/barcode sudah dipakai' }); if (sku) ada['s' + sku.toLowerCase()] = 1; if (bc) ada['b' + bc] = 1;
    var kn = teks_(b.kategori, 40), kid = kn ? kat[kn.toLowerCase()] : ''; if (kn && !kid) { kid = db.tambah('Kategori', { nama: kn, urutan: 99, status: 'AKTIF' }).id; kat[kn.toLowerCase()] = kid; } var hpp = Math.round(angka_(String(b.harga_modal || '').replace(/[^\d]/g, ''), 0, 1e10));
    var x = db.tambah('Produk', { jenis: jasa ? 'JASA' : 'BARANG', nama: nama, sku: sku, barcode: bc, kategori_id: kid || '', satuan: teks_(b.satuan, 20) || 'pcs', harga_jual: h, hpp_rata: hpp, stok: 0, status: 'AKTIF', versi: 1, diubah_at: kini_() }); if (!jasa && +b.stok > 0) gerakStok_(c, x.id, angka_(b.stok, 0, 1e6), 'STOK_AWAL', null, 'Impor CSV', hpp); n++;
  }); audit_(c, 'IMPOR', 'Produk', '', n + ' masuk, ' + salah.length + ' dilewati'); return { masuk: n, salah: salah };
} };
A['kategori.simpan'] = { tulis: true, peran: 'GUDANG', fn: function (c, p) {
  var db = c.db; if (p.hapus) { db.ubah('Kategori', p.id, { status: 'ARSIP' }); return { ok: 1 }; } wajib_(p, { nama: 'Nama kategori' }); var n = teks_(p.nama, 40), s = db.cari('Kategori', function (k) { return k.status === 'AKTIF' && k.id !== p.id && k.nama.toLowerCase() === n.toLowerCase(); }); if (s.length) throw galat_('ISIAN', 'Kategori sudah ada.', { nama: 'Sudah ada' });
  if (p.id) { db.ubah('Kategori', p.id, { nama: n }); return { id: p.id }; } return { id: db.tambah('Kategori', { nama: n, urutan: db.semua('Kategori').length + 1, status: 'AKTIF' }).id };
} };
A['stok.sesuaikan'] = { tulis: true, peran: 'GUDANG', fn: function (c, p) { wajib_(p, { alasan: 'Alasan' }); var x = c.db.wajib('Produk', p.id, 'Produk'), baru = bulat3_(angka_(p.stok, 0, 1e7)), d = bulat3_(baru - x.stok); if (!d) throw galat_('ISIAN', 'Stok tidak berubah.'); gerakStok_(c, x.id, d, 'PENYESUAIAN', null, p.alasan); audit_(c, 'STOK', 'Produk', x.id, x.nama + ' menjadi ' + baru + ': ' + p.alasan); return { ok: 1 }; } };
A['stok.mutasi'] = { peran: 'GUDANG', fitur: 'pembelian', cache: 1, fn: function (c, p) { var d = c.db.cari('Mutasi_Stok', function (m) { return !p.id || m.produk_id === p.id; }).slice(-200).reverse(), nm = {}; c.db.semua('Produk').forEach(function (x) { nm[x.id] = x.nama; }); return { produk: p.id ? { id: p.id, nama: nm[p.id], stok: c.db.wajib('Produk', p.id).stok } : null, baris: d.map(function (m) { return { waktu: m.waktu, produk: nm[m.produk_id], jenis: m.jenis, masuk: m.qty_masuk, keluar: m.qty_keluar, sisa: m.sisa, ref: m.ref_nomor || m.alasan, oleh: m.oleh }; }) }; } };
A['opname.ambil'] = { peran: 'GUDANG', fitur: 'pembelian', cache: 1, fn: function (c) { var o = c.db.cari('Opname', function (x) { return x.status === 'DRAF'; })[0]; return { draf: o ? { id: o.id, nomor: o.nomor, isi: JSON.parse(o.isi || '{}'), waktu: o.waktu } : null, riwayat: c.db.cari('Opname', function (x) { return x.status === 'SELESAI'; }).slice(-10).reverse().map(function (x) { return { nomor: x.nomor, oleh: x.oleh, waktu: x.waktu, ringkas: (JSON.parse(x.isi || '{}').ringkas) || {} }; }), produk: c.db.cari('Produk', function (x) { return x.status === 'AKTIF' && x.jenis === 'BARANG'; }).map(function (x) { return { id: x.id, nama: x.nama, sku: x.sku, stok: x.stok, hpp: x.hpp_rata, satuan: x.satuan }; }) }; } };
A['opname.simpan'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) {
  var db = c.db, o = db.cari('Opname', function (x) { return x.status === 'DRAF'; })[0] || db.tambah('Opname', { nomor: nomor_(db, 'OP-' + tglLokal_(kini_(), c.z).slice(2, 7).split('-').reverse().join(''), 3), status: 'DRAF', isi: '{}', oleh: c.oleh, waktu: kini_() }), hit = {}; Object.keys(p.hitung || {}).slice(0, 600).forEach(function (id) { var h = p.hitung[id]; if (h && h.f !== '' && h.f !== undefined) hit[id] = { f: bulat3_(angka_(h.f, 0, 1e7)), a: teks_(h.a, 60) }; });
  if (!p.selesai) { db.ubah('Opname', o.id, { isi: JSON.stringify(hit), oleh: c.oleh, waktu: kini_() }); return { id: o.id }; } if (!Object.keys(hit).length) throw galat_('ISIAN', 'Belum ada produk yang dihitung.');
  var n = 0, nilai = 0, rinci = []; Object.keys(hit).forEach(function (id) { var x = db.ambil('Produk', id); if (!x) return; var d = bulat3_(hit[id].f - x.stok); if (!d) return; if (!hit[id].a) throw galat_('ISIAN', 'Pilih alasan selisih untuk ' + x.nama + '.'); n++; nilai += Math.round(d * x.hpp_rata); rinci.push([x.nama, x.stok, hit[id].f, hit[id].a]); gerakStok_(c, id, d, 'OPNAME', { jenis: 'Opname', id: o.id, nomor: o.nomor }, hit[id].a); });
  db.ubah('Opname', o.id, { status: 'SELESAI', isi: JSON.stringify({ ringkas: { dihitung: Object.keys(hit).length, selisih: n, nilai: nilai }, rinci: rinci.slice(0, 300) }), oleh: c.oleh, waktu: kini_() }); audit_(c, 'OPNAME', 'Stok', o.id, o.nomor + ' selisih ' + n + ' produk, ' + rp_(nilai)); return { selisih: n, nilai: nilai };
} };
/* ---------- Supplier & pembelian ---------- */
A['beli.data'] = { peran: 'GUDANG', fitur: 'pembelian', cache: 1, fn: function (c) {
  var db = c.db, item = {}, jml = {}; db.semua('Item_Pembelian').forEach(function (i) { (item[i.pembelian_id] = item[i.pembelian_id] || []).push({ id: i.id, produk_id: i.produk_id, nama: i.nama, pesan: i.qty_pesan, terima: i.qty_terima, retur: i.qty_retur, harga: i.harga_beli }); }); db.semua('Pembelian').forEach(function (b) { var j = jml[b.supplier_id] = jml[b.supplier_id] || { n: 0, t: '' }; j.n++; j.t = b.dibuat_at; });
  return { beli: db.semua('Pembelian').slice(-150).reverse().map(function (b) { return { id: b.id, nomor: b.nomor, supplier_id: b.supplier_id, status: b.status, total: b.total, catatan: b.catatan, waktu: b.dibuat_at, item: item[b.id] || [] }; }), supplier: db.cari('Supplier', function (s) { return s.status === 'AKTIF'; }).map(function (s) { var j = jml[s.id] || { n: 0, t: '' }; return { id: s.id, nama: s.nama, no_wa: s.no_wa, alamat: s.alamat, jumlah: j.n, terakhir: j.t }; }), produk: db.cari('Produk', function (x) { return x.status === 'AKTIF' && x.jenis === 'BARANG'; }).map(function (x) { return { id: x.id, nama: x.nama, hpp: x.hpp_rata, stok: x.stok }; }) };
} };
A['supplier.simpan'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) { if (p.arsip) { c.db.ubah('Supplier', p.id, { status: 'ARSIP' }); return { ok: 1 }; } wajib_(p, { nama: 'Nama supplier' }); var i = { nama: teks_(p.nama, 80), no_wa: hp_(p.no_wa), alamat: teks_(p.alamat, 200), status: 'AKTIF' }; if (p.id) { c.db.ubah('Supplier', p.id, i); return { id: p.id }; } return { id: c.db.tambah('Supplier', i).id }; } };
A['beli.simpan'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) {
  var db = c.db; wajib_(p, { supplier_id: 'Supplier' }); db.wajib('Supplier', p.supplier_id, 'Supplier'); var it = (p.item || []).filter(function (i) { return i.produk_id && +i.pesan > 0; }); if (!it.length) throw galat_('ISIAN', 'Tambahkan minimal satu barang.');
  var b = db.tambah('Pembelian', { nomor: nomor_(db, 'PB-' + tglLokal_(kini_(), c.z).slice(2, 7).split('-').reverse().join(''), 3), supplier_id: p.supplier_id, status: 'DIPESAN', total: 0, catatan: teks_(p.catatan, 200), dibuat_oleh: c.oleh, dibuat_at: kini_(), diterima_at: '' }), tot = 0;
  it.forEach(function (i) { var x = db.wajib('Produk', i.produk_id, 'Produk'), q = bulat3_(angka_(i.pesan, 0, 1e6)), h = Math.round(angka_(i.harga, 0, 1e10)); if (x.jenis === 'JASA') return; tot += Math.round(q * h); i.id = db.tambah('Item_Pembelian', { pembelian_id: b.id, produk_id: x.id, nama: x.nama, qty_pesan: q, qty_terima: 0, qty_retur: 0, harga_beli: h }).id; }); db.ubah('Pembelian', b.id, { total: tot });
  if (p.terima) terimaBeli_(c, b, it.map(function (i) { return { id: i.id, q: i.terima === undefined || i.terima === '' ? i.pesan : i.terima }; })); return { id: b.id, nomor: b.nomor };
} };
function terimaBeli_(c, b, daftar) {
  var db = c.db, n = 0; daftar.forEach(function (d) { var i = db.wajib('Item_Pembelian', d.id, 'Barang'), q = bulat3_(angka_(d.q, 0, bulat3_(i.qty_pesan - i.qty_terima))); if (i.pembelian_id !== b.id || !q) return; n++; gerakStok_(c, i.produk_id, q, 'PEMBELIAN', { jenis: 'Pembelian', id: b.id, nomor: b.nomor }, '', i.harga_beli); db.ubah('Item_Pembelian', i.id, { qty_terima: bulat3_(i.qty_terima + q) }); });
  if (!n) throw galat_('ISIAN', 'Isi jumlah yang diterima.'); var penuh = db.cari('Item_Pembelian', function (i) { return i.pembelian_id === b.id; }).every(function (i) { return i.qty_terima >= i.qty_pesan; }); db.ubah('Pembelian', b.id, { status: penuh ? 'DITERIMA' : 'SEBAGIAN', diterima_at: kini_() });
}
A['beli.terima'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) { var b = c.db.wajib('Pembelian', p.id, 'Pembelian'); if (b.status === 'DITERIMA' || b.status === 'BATAL') throw galat_('ISIAN', 'Pembelian ini sudah selesai.'); terimaBeli_(c, b, p.item || []); return { ok: 1 }; } };
A['beli.batal'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) { var b = c.db.wajib('Pembelian', p.id, 'Pembelian'); if (b.status !== 'DIPESAN') throw galat_('ISIAN', 'Barang sudah diterima. Gunakan retur.'); c.db.ubah('Pembelian', b.id, { status: 'BATAL' }); return { ok: 1 }; } };
A['beli.retur'] = { tulis: true, peran: 'GUDANG', fitur: 'pembelian', fn: function (c, p) { wajib_(p, { alasan: 'Alasan retur' }); var db = c.db, b = db.wajib('Pembelian', p.id, 'Pembelian'), n = 0; (p.item || []).forEach(function (d) { var i = db.wajib('Item_Pembelian', d.id, 'Barang'), q = bulat3_(angka_(d.q, 0, bulat3_(i.qty_terima - i.qty_retur))); if (i.pembelian_id !== b.id || !q) return; n++; gerakStok_(c, i.produk_id, -q, 'RETUR_BELI', { jenis: 'Pembelian', id: b.id, nomor: b.nomor }, p.alasan); db.ubah('Item_Pembelian', i.id, { qty_retur: bulat3_(i.qty_retur + q) }); }); if (!n) throw galat_('ISIAN', 'Isi jumlah yang diretur.'); audit_(c, 'RETUR', 'Pembelian', b.id, b.nomor + ': ' + p.alasan); return { ok: 1 }; } };

/* Bengkel.gs */
/* ============================================================================
 * Bengkel.gs — Pelanggan, kendaraan, dan work order dari penerimaan sampai serah terima.
 * ========================================================================== */
function nopol_(v) { return teks_(v, 15).toUpperCase().replace(/\s+/g, ' '); }
A['pelanggan.daftar'] = { peran: 'KASIR MEKANIK', fitur: 'bengkel', cache: 1, fn: function (c) {
  var kd = {}; c.db.cari('Kendaraan', function (k) { return k.status !== 'ARSIP'; }).forEach(function (k) { (kd[k.pelanggan_id] = kd[k.pelanggan_id] || []).push(kendaraanRingkas_(k)); });
  return c.db.cari('Pelanggan', function (p) { return p.status === 'AKTIF'; }).map(function (p) { return { id: p.id, nama: p.nama, no_wa: p.no_wa, email: p.email, alamat: p.alamat, catatan: p.catatan, tag: p.tag, tolak: p.tolak_pesan, kendaraan: kd[p.id] || [] }; }).sort(function (a, b) { return a.nama < b.nama ? -1 : 1; });
} };
function kendaraanRingkas_(k) { return { id: k.id, jenis: k.jenis, merek: k.merek, model: k.model, tahun: k.tahun, no_polisi: k.no_polisi, bahan_bakar: k.bahan_bakar, odometer: k.odometer, no_rangka: k.no_rangka, catatan: k.catatan }; }
A['pelanggan.detail'] = { peran: 'KASIR MEKANIK', fitur: 'bengkel', cache: 1, fn: function (c, p) { var km = {}; c.db.semua('Kendaraan').forEach(function (k) { km[k.id] = k.no_polisi || k.model; }); return { wo: c.db.cari('Work_Order', function (w) { return w.pelanggan_id === p.id; }).slice(-10).reverse().map(function (w) { return { id: w.id, nomor: w.nomor, waktu: w.masuk_at, kendaraan: km[w.kendaraan_id], keluhan: w.keluhan, total: w.total, status: w.status }; }), interaksi: c.db.cari('Interaksi', function (i) { return i.pelanggan_id === p.id; }).slice(-20).reverse().map(function (i) { return { kanal: i.kanal, isi: i.ringkasan, oleh: i.oleh, waktu: i.waktu }; }) }; } };
A['pelanggan.simpan'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', fn: function (c, p) {
  var db = c.db; if (p.arsip) { db.ubah('Pelanggan', p.id, { status: 'ARSIP' }); return { ok: 1 }; } wajib_(p, { nama: 'Nama pelanggan' }); var wa = hp_(p.no_wa); if (wa && !hpSah_(wa)) throw galat_('ISIAN', 'Nomor WhatsApp belum benar.', { no_wa: 'Contoh: 0812xxxxxxx' }); if (p.email && !emailSah_(p.email)) throw galat_('ISIAN', 'Email belum benar.', { email: 'Email belum benar' });
  var s = wa && db.cari('Pelanggan', function (x) { return x.no_wa === wa && x.id !== p.id && x.status === 'AKTIF'; })[0]; if (s) throw galat_('ISIAN', 'Nomor ini sudah dipakai ' + s.nama + '.', { no_wa: 'Sudah dipakai ' + s.nama });
  var i = { nama: teks_(p.nama, 80), no_wa: wa, email: teks_(p.email, 80), alamat: teks_(p.alamat, 200), catatan: teks_(p.catatan, 300), tag: teks_(p.tag, 40), tolak_pesan: p.tolak ? 1 : 0, status: 'AKTIF' }; if (p.id) { db.ubah('Pelanggan', p.id, i); return { id: p.id }; } return { id: db.tambah('Pelanggan', Object.assign(i, { dibuat_at: kini_() })).id };
} };
A['pelanggan.catat'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', fn: function (c, p) { wajib_(p, { isi: 'Catatan' }); c.db.wajib('Pelanggan', p.id, 'Pelanggan'); c.db.tambah('Interaksi', { pelanggan_id: p.id, kanal: teks_(p.kanal, 20) || 'CATATAN', ringkasan: teks_(p.isi, 300), oleh: c.oleh, waktu: kini_() }); return { ok: 1 }; } };
A['kendaraan.simpan'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', fn: function (c, p) { return { id: simpanKendaraan_(c, p).id }; } };
function simpanKendaraan_(c, p) {
  var db = c.db, np = nopol_(p.no_polisi); wajib_(p, { pelanggan_id: 'Pemilik', model: 'Merek dan model' }); db.wajib('Pelanggan', p.pelanggan_id, 'Pelanggan');
  var s = np && db.cari('Kendaraan', function (k) { return k.no_polisi === np && k.id !== p.id && k.status !== 'ARSIP'; })[0]; if (s) throw galat_('ISIAN', 'Nomor polisi ' + np + ' sudah terdaftar.', { no_polisi: 'Sudah terdaftar' });
  var i = { pelanggan_id: p.pelanggan_id, jenis: p.jenis === 'MOBIL' ? 'MOBIL' : 'MOTOR', merek: teks_(p.merek, 40), model: teks_(p.model, 60), tahun: teks_(p.tahun, 4), no_polisi: np, no_rangka: teks_(p.no_rangka, 30), bahan_bakar: teks_(p.bahan_bakar, 20) || 'Bensin', odometer: Math.round(angka_(p.odometer, 0, 9999999)), catatan: teks_(p.catatan, 200), status: 'AKTIF' };
  if (!p.id) return db.tambah('Kendaraan', i); var l = db.wajib('Kendaraan', p.id, 'Kendaraan'); if (l.pelanggan_id !== p.pelanggan_id) { var r = l.riwayat_pemilik ? JSON.parse(l.riwayat_pemilik) : []; r.push({ p: (db.ambil('Pelanggan', l.pelanggan_id) || {}).nama || '', s: kini_() }); i.riwayat_pemilik = JSON.stringify(r); } return db.ubah('Kendaraan', p.id, i);
}

/* ---------- Work order ---------- */
function hanyaMekanik_(c) { return !pemilik_(c) && c.peran.indexOf('KASIR') < 0; }
function woMilik_(c, id) { var w = c.db.wajib('Work_Order', id, 'Work order'); if (hanyaMekanik_(c) && w.mekanik_id !== c.kid) throw galat_('TOLAK', 'Work order ini bukan tugas Anda.'); return w; }
function catatWo_(c, w, t) { c.db.tambah('Aktivitas_WO', { wo_id: w.id, teks: t, oleh: c.oleh, waktu: kini_() }); }
function mekanik_(c) { var P = pusat_(); return P.cari('Keanggotaan', function (k) { return k.tenant_id === c.tid && k.status === 'AKTIF' && /MEKANIK|PEMILIK/.test(k.peran); }).map(function (k) { return { id: k.id, nama: P.ambil('Pengguna', k.pengguna_id).nama }; }); }
A['wo.daftar'] = { peran: 'KASIR MEKANIK', fitur: 'bengkel', cache: 1, fn: function (c) {
  var kd = {}, pl = {}, m = hanyaMekanik_(c), lama = new Date(Date.now() - 3 * 86400000).toISOString(), k = c.db.ambil('Kuota', periode_(c)); c.db.semua('Kendaraan').forEach(function (x) { kd[x.id] = x; }); c.db.semua('Pelanggan').forEach(function (x) { pl[x.id] = x; });
  return { kuota: k ? k.wo : 0, batas: c.batas.wo, mekanik: mekanik_(c), wo: c.db.cari('Work_Order', function (w) { return (!m || w.mekanik_id === c.kid) && (['SELESAI', 'BATAL'].indexOf(w.status) < 0 || w.serah_at > lama); }).reverse().map(function (w) { var v = kd[w.kendaraan_id] || {}, p = pl[w.pelanggan_id] || {}; return { id: w.id, nomor: w.nomor, nopol: v.no_polisi, kendaraan: [v.merek, v.model, v.tahun].filter(String).join(' '), jenis: v.jenis, pelanggan: p.nama, keluhan: w.keluhan, mekanik: w.mekanik, mekanik_id: w.mekanik_id, total: m ? null : w.total, status: w.status, masuk: w.masuk_at }; }) };
} };
A['wo.buat'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', fn: function (c, p) {
  var db = c.db, k = db.ambil('Kuota', periode_(c)); if ((k ? k.wo : 0) >= c.batas.wo) throw galat_('KUOTA', 'Kuota ' + c.batas.wo + ' work order bulan ini sudah habis.'); wajib_(p, { keluhan: 'Keluhan pelanggan' }); var pid = p.pelanggan_id, v;
  if (p.kendaraan_id) { v = db.wajib('Kendaraan', p.kendaraan_id, 'Kendaraan'); pid = v.pelanggan_id; if (+p.odometer) { if (+p.odometer < v.odometer) throw galat_('ISIAN', 'Odometer lebih kecil dari catatan terakhir (' + v.odometer + ' km).', { odometer: 'Minimal ' + v.odometer }); db.ubah('Kendaraan', v.id, { odometer: Math.round(+p.odometer) }); } }
  else { if (!pid) pid = A['pelanggan.simpan'].fn(c, { nama: p.pelanggan_nama, no_wa: p.pelanggan_wa }).id; v = simpanKendaraan_(c, Object.assign({}, p.kendaraan, { pelanggan_id: pid, odometer: p.odometer })); }
  if (db.cari('Work_Order', function (w) { return w.kendaraan_id === v.id && ['SELESAI', 'BATAL'].indexOf(w.status) < 0; }).length) throw galat_('ISIAN', 'Kendaraan ini masih punya work order yang berjalan.');
  var mk = p.mekanik_id && mekanik_(c).filter(function (m) { return m.id === p.mekanik_id; })[0], w = db.tambah('Work_Order', { nomor: nomor_(db, 'WO-' + tglLokal_(kini_(), c.z).slice(2, 7).split('-').reverse().join(''), 3), kendaraan_id: v.id, pelanggan_id: pid, keluhan: teks_(p.keluhan, 500), odometer: Math.round(angka_(p.odometer, 0, 9999999)), mekanik_id: mk ? mk.id : '', mekanik: mk ? mk.nama : '', status: 'MASUK', total: 0, perkiraan_selesai: teks_(p.perkiraan, 40), masuk_at: kini_() });
  naikKuota_(c, 'wo', 1); catatWo_(c, w, 'Kendaraan diterima'); (p.foto || []).slice(0, 4).forEach(function (f) { db.tambah('Foto_WO', { wo_id: w.id, tahap: 'MASUK', file_id: simpanBerkas_(c, f.data, 'wo'), keterangan: teks_(f.ket, 40), waktu: kini_() }); }); pesanWo_(c, 'WO_MASUK', w); return { id: w.id, nomor: w.nomor };
} };
function estimasi_(db, w) { return w.estimasi_aktif_id ? db.ambil('Estimasi', w.estimasi_aktif_id) : null; }
A['wo.detail'] = { peran: 'KASIR MEKANIK', fitur: 'bengkel', cache: 1, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id), v = db.ambil('Kendaraan', w.kendaraan_id) || {}, pl = db.ambil('Pelanggan', w.pelanggan_id) || {}, m = hanyaMekanik_(c), jl = w.penjualan_id && db.ambil('Penjualan', w.penjualan_id), untuk = function (t) { return db.cari(t, function (x) { return x.wo_id === w.id; }); };
  var pakai = {}; untuk('Pemakaian_Part').forEach(function (x) { pakai[x.produk_id] = bulat3_((pakai[x.produk_id] || 0) + x.qty); });
  return { id: w.id, nomor: w.nomor, status: w.status, keluhan: w.keluhan, catatan: w.catatan, odometer: w.odometer, mekanik: w.mekanik, mekanik_id: w.mekanik_id, total: m ? null : w.total, masuk: w.masuk_at, serah: w.serah_at, perkiraan: w.perkiraan_selesai, kendaraan: kendaraanRingkas_(v), pelanggan: { id: pl.id, nama: pl.nama, no_wa: m ? '' : pl.no_wa, tolak: pl.tolak_pesan }, tujuan: ALUR_WO[w.status],
    estimasi: untuk('Estimasi').map(function (e) { return { id: e.id, versi: e.versi, total: m ? null : e.total, status: e.status, cara: e.cara_setuju, oleh: e.disetujui_oleh, bukti: e.bukti_file_id, waktu: e.disetujui_at, aktif: e.id === w.estimasi_aktif_id, item: db.cari('Item_Estimasi', function (i) { return i.estimasi_id === e.id; }).map(function (i) { return { id: i.id, jenis: i.jenis, produk_id: i.produk_id, nama: i.nama, qty: i.qty, harga: m ? null : i.harga, subtotal: m ? null : i.subtotal, terpakai: i.jenis === 'BARANG' ? pakai[i.produk_id] || 0 : null }; }) }; }),
    foto: untuk('Foto_WO').map(function (f) { return { id: f.id, tahap: f.tahap, file: f.file_id, ket: f.keterangan }; }), aktivitas: untuk('Aktivitas_WO').reverse().map(function (a) { return { t: a.teks, o: a.oleh, w: a.waktu }; }), jual: jl ? { id: jl.id, nomor: jl.nomor, status: jl.status, total: jl.total, metode: jl.metode } : null, mekanik_daftar: m ? [] : mekanik_(c) };
} };
/* Estimasi yang sudah disetujui terkunci. Perubahan selalu menjadi versi baru dan harus disetujui lagi. */
A['wo.estimasi'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', terbatas: true, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id); if (['DIAGNOSA', 'MENUNGGU_SETUJU', 'MASUK', 'DIKERJAKAN', 'TUNGGU_PART'].indexOf(w.status) < 0) throw galat_('ISIAN', 'Estimasi tidak bisa diubah pada tahap ini.'); var it = (p.item || []).filter(function (i) { return (i.produk_id || teks_(i.nama)) && +i.qty > 0; }); if (!it.length) throw galat_('ISIAN', 'Tambahkan minimal satu jasa atau suku cadang.');
  var pakai = {}; db.cari('Pemakaian_Part', function (x) { return x.wo_id === w.id; }).forEach(function (x) { pakai[x.produk_id] = (pakai[x.produk_id] || 0) + x.qty; }); Object.keys(pakai).forEach(function (id) { if (pakai[id] > 0 && it.filter(function (i) { return i.produk_id === id; }).reduce(function (a, i) { return a + +i.qty; }, 0) < pakai[id]) throw galat_('ISIAN', 'Suku cadang ' + db.ambil('Produk', id).nama + ' sudah terpakai ' + pakai[id] + ' dan tidak bisa dikurangi dari estimasi.'); });
  var l = estimasi_(db, w), e, tot = 0, baru = !l || l.status === 'DISETUJUI'; if (baru) e = db.tambah('Estimasi', { wo_id: w.id, versi: l ? l.versi + 1 : 1, total: 0, status: 'MENUNGGU', dibuat_at: kini_() }); else { e = l; db.ubah('Estimasi', e.id, { status: 'DIGANTI' }); e = db.tambah('Estimasi', { wo_id: w.id, versi: l.versi + 1, total: 0, status: 'MENUNGGU', dibuat_at: kini_() }); }
  it.slice(0, 60).forEach(function (i) { var x = i.produk_id ? db.wajib('Produk', i.produk_id, 'Produk') : null, q = bulat3_(angka_(i.qty, 0, 1e5)), h = x && x.harga_jual ? x.harga_jual : Math.round(angka_(i.harga, 0, 1e10)), s = Math.round(q * h); tot += s; db.tambah('Item_Estimasi', { estimasi_id: e.id, jenis: x ? x.jenis : 'JASA', produk_id: x ? x.id : '', nama: x ? x.nama : teks_(i.nama, 100), qty: q, harga: h, subtotal: s }); });
  db.ubah('Estimasi', e.id, { total: tot }); db.ubah('Work_Order', w.id, { estimasi_aktif_id: e.id, status: 'MENUNGGU_SETUJU', total: tot }); catatWo_(c, w, 'Estimasi versi ' + e.versi + ' dibuat, ' + rp_(tot)); pesanWo_(c, 'WO_ESTIMASI', w, { rincian: it.map(function (i) { var x = i.produk_id && db.ambil('Produk', i.produk_id); return '- ' + (x ? x.nama : i.nama) + ' x' + i.qty; }).join('\n') }); return { ok: 1 };
} };
A['wo.setujui'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', terbatas: true, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id), e = estimasi_(db, w); if (w.status !== 'MENUNGGU_SETUJU' || !e) throw galat_('ISIAN', 'Belum ada estimasi yang menunggu persetujuan.'); if (!p.setuju) throw galat_('ISIAN', 'Centang pernyataan persetujuan pelanggan.'); var cara = { TANDA_TANGAN: 'Tanda tangan', WHATSAPP: 'Chat WhatsApp', LISAN: 'Lisan di tempat' }[p.cara]; if (!cara) throw galat_('ISIAN', 'Pilih cara persetujuan.');
  if (p.cara !== 'LISAN' && !p.bukti_data) throw galat_('ISIAN', 'Unggah bukti persetujuan.', { bukti: 'Wajib diunggah' }); if (p.cara === 'LISAN' && !teks_(p.catatan)) throw galat_('ISIAN', 'Tulis siapa yang menyetujui dan kapan.', { catatan: 'Wajib diisi' });
  db.ubah('Estimasi', e.id, { status: 'DISETUJUI', cara_setuju: cara + (p.catatan ? ': ' + teks_(p.catatan, 200) : ''), disetujui_oleh: c.oleh, disetujui_at: kini_(), bukti_file_id: p.bukti_data ? simpanBerkas_(c, p.bukti_data, 'setuju') : '' }); db.ubah('Work_Order', w.id, { status: w.mulai_at ? 'DIKERJAKAN' : 'DISETUJUI' }); catatWo_(c, w, 'Estimasi versi ' + e.versi + ' disetujui (' + cara + ')'); return { ok: 1 };
} };
A['wo.tugaskan'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', terbatas: true, fn: function (c, p) { var w = woMilik_(c, p.id), m = mekanik_(c).filter(function (x) { return x.id === p.mekanik_id; })[0]; if (!m) throw galat_('ISIAN', 'Pilih mekanik.'); c.db.ubah('Work_Order', w.id, { mekanik_id: m.id, mekanik: m.nama }); catatWo_(c, w, 'Ditugaskan ke ' + m.nama); return { ok: 1 }; } };
A['wo.pindah'] = { tulis: true, peran: 'KASIR MEKANIK', fitur: 'bengkel', terbatas: true, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id), ke = p.ke; if (ALUR_WO[w.status].indexOf(ke) < 0) throw galat_('ISIAN', 'Dari ' + LABEL_WO[w.status] + ' tidak bisa langsung ke ' + (LABEL_WO[ke] || ke) + '.'); if (hanyaMekanik_(c) && ['DIAGNOSA', 'DIKERJAKAN', 'TUNGGU_PART', 'SIAP_DIAMBIL'].indexOf(ke) < 0) throw galat_('TOLAK', 'Minta kasir atau pemilik untuk langkah ini.');
  if (ke === 'MENUNGGU_SETUJU') throw galat_('ISIAN', 'Buat estimasi dulu.'); if (ke === 'DISETUJUI') throw galat_('ISIAN', 'Catat persetujuan pelanggan dulu.'); var e = estimasi_(db, w); if (ke === 'DIKERJAKAN' && (!e || e.status !== 'DISETUJUI')) throw galat_('ISIAN', 'Pekerjaan belum disetujui pelanggan.');
  var i = { status: ke }; if (ke === 'DIKERJAKAN') { if (w.penjualan_id) throw galat_('ISIAN', 'Invoice sudah dibuat.'); if (!w.mulai_at) i.mulai_at = kini_(); } if (ke === 'SIAP_DIAMBIL') i.selesai_at = kini_();
  if (ke === 'SELESAI') { var j = w.penjualan_id && db.ambil('Penjualan', w.penjualan_id); if (!j || ['SELESAI', 'REFUND_SEBAGIAN'].indexOf(j.status) < 0) throw galat_('ISIAN', 'Kendaraan bisa diserahkan setelah lunas.'); i.serah_at = kini_(); }
  if (ke === 'BATAL') { wajib_(p, { alasan: 'Alasan pembatalan' }); var n = 0; var tot = {}; db.cari('Pemakaian_Part', function (x) { return x.wo_id === w.id; }).forEach(function (x) { tot[x.produk_id] = bulat3_((tot[x.produk_id] || 0) + x.qty); }); Object.keys(tot).forEach(function (id) { if (tot[id] > 0) n++; }); if (n) throw galat_('ISIAN', 'Kembalikan dulu suku cadang yang sudah dicatat terpakai.'); i.serah_at = kini_(); i.catatan = 'Dibatalkan: ' + teks_(p.alasan, 200); }
  db.ubah('Work_Order', w.id, i); catatWo_(c, w, 'Status menjadi ' + LABEL_WO[ke] + (p.alasan ? ': ' + teks_(p.alasan, 100) : '')); if (ke === 'SIAP_DIAMBIL') pesanWo_(c, 'WO_SIAP', w); return { ok: 1 };
} };
/* Stok berkurang tepat di sini, bukan saat invoice */
A['wo.part'] = { tulis: true, peran: 'KASIR MEKANIK', fitur: 'bengkel', terbatas: true, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id); if (!hanyaMekanik_(c)) perluIzin_(c, 'part'); if (['DIKERJAKAN', 'TUNGGU_PART'].indexOf(w.status) < 0) throw galat_('ISIAN', 'Suku cadang dicatat saat status Dikerjakan.'); var e = estimasi_(db, w), x = db.wajib('Produk', p.produk_id, 'Suku cadang'), q = bulat3_(angka_(p.qty, 0, 1e5)); if (!q) throw galat_('ISIAN', 'Isi jumlahnya.');
  var bol = db.cari('Item_Estimasi', function (i) { return i.estimasi_id === e.id && i.produk_id === x.id; }).reduce(function (a, i) { return a + i.qty; }, 0), sdh = db.cari('Pemakaian_Part', function (m) { return m.wo_id === w.id && m.produk_id === x.id; }).reduce(function (a, m) { return a + m.qty; }, 0);
  if (p.kembali) { if (q > sdh) throw galat_('ISIAN', 'Yang terpakai hanya ' + sdh + '.'); q = -q; } else if (sdh + q > bol) throw galat_('ISIAN', 'Melebihi yang disetujui (' + bol + '). Tambah pekerjaan dan minta persetujuan lagi.');
  var hpp = x.hpp_rata; if (q < 0) { var pk = db.cari('Pemakaian_Part', function (m) { return m.wo_id === w.id && m.produk_id === x.id && m.qty > 0; }).pop(); if (pk) hpp = pk.hpp; } gerakStok_(c, x.id, -q, q > 0 ? 'SERVIS' : 'KEMBALI_SERVIS', { jenis: 'Work Order', id: w.id, nomor: w.nomor }, '', q < 0 ? hpp : undefined); db.tambah('Pemakaian_Part', { wo_id: w.id, produk_id: x.id, nama: x.nama, qty: q, hpp: hpp, oleh: c.oleh, waktu: kini_() }); catatWo_(c, w, (q > 0 ? 'Memakai ' : 'Mengembalikan ') + Math.abs(q) + ' ' + x.nama); return { ok: 1 };
} };
A['wo.foto'] = { tulis: true, peran: 'KASIR MEKANIK', fitur: 'bengkel', fn: function (c, p) { var w = woMilik_(c, p.id); if (c.db.cari('Foto_WO', function (f) { return f.wo_id === w.id; }).length >= 12) throw galat_('ISIAN', 'Maksimal 12 foto per work order.'); c.db.tambah('Foto_WO', { wo_id: w.id, tahap: ['MASUK', 'PROSES', 'SELESAI'].indexOf(p.tahap) > -1 ? p.tahap : 'PROSES', file_id: simpanBerkas_(c, p.data, 'wo'), keterangan: teks_(p.ket, 40), waktu: kini_() }); return { ok: 1 }; } };
A['wo.invoice'] = { tulis: true, peran: 'KASIR', fitur: 'bengkel', terbatas: true, fn: function (c, p) {
  var db = c.db, w = woMilik_(c, p.id), e = estimasi_(db, w), lama = db.cari('Penjualan', function (x) { return x.kunci_unik === p.kunci; })[0]; if (lama) { if (!w.penjualan_id) db.ubah('Work_Order', w.id, { penjualan_id: lama.id }); return hasilJual_(c, lama, true); } if (w.status !== 'SIAP_DIAMBIL') throw galat_('ISIAN', 'Invoice dibuat setelah status Siap Diambil.'); if (w.penjualan_id) throw galat_('ISIAN', 'Invoice sudah dibuat.'); if (!/^[\w-]{12,60}$/.test(p.kunci || '')) throw galat_('ISIAN', 'Kunci transaksi tidak sah.');
  var sh = null; if (c.fitur.shift) { sh = shiftBuka_(c); if (!sh && profil_(db).wajib_shift === '1') throw galat_('SHIFT', 'Buka shift dulu sebelum menerima pembayaran.'); } var pk = {}; db.cari('Pemakaian_Part', function (x) { return x.wo_id === w.id; }).forEach(function (x) { var o = pk[x.produk_id] = pk[x.produk_id] || { q: 0, n: 0 }; o.q = bulat3_(o.q + x.qty); o.n += x.qty * x.hpp; });
  var sub = 0, baris = []; db.cari('Item_Estimasi', function (i) { return i.estimasi_id === e.id; }).forEach(function (i) { var q = i.qty, hpp = 0; if (i.jenis === 'BARANG') { var o = pk[i.produk_id]; q = o ? Math.min(i.qty, o.q) : 0; if (!q) return; hpp = o.q ? Math.round(o.n / o.q) : 0; o.n -= hpp * q; o.q = bulat3_(o.q - q); } var s = Math.round(q * i.harga); sub += s; baris.push({ p: i.produk_id ? db.ambil('Produk', i.produk_id) : null, nama: i.nama, jenis: i.jenis, q: q, h: i.harga, s: s, hpp: hpp }); });
  if (!baris.length) throw galat_('ISIAN', 'Tidak ada yang ditagih.'); var pr = profil_(db), pj = +pr.pajak_persen, pajak = pj ? Math.round(pr.pajak_termasuk === '1' ? sub - sub / (1 + pj / 100) : sub * pj / 100) : 0, tot = sub + (pr.pajak_termasuk === '1' ? 0 : pajak), b = +pr.pembulatan, bt = b ? Math.round(tot / b) * b : tot;
  var j = catatJual_(c, { kunci: p.kunci, metode: p.metode, diterima: p.diterima, sudah: p.sudah_diterima, pelanggan_id: w.pelanggan_id, wo_id: w.id, shift: sh, stok: false, h: { baris: baris, gabung: {}, subtotal: sub, diskon: 0, pajak: pajak, bulat: bt - tot, total: bt } }); db.ubah('Work_Order', w.id, { penjualan_id: j.id, total: bt }); catatWo_(c, w, 'Invoice ' + j.nomor + ' dibuat'); return hasilJual_(c, j, false);
} };
A['wo.catatan'] = { tulis: true, peran: 'KASIR MEKANIK', fitur: 'bengkel', terbatas: true, fn: function (c, p) { var w = woMilik_(c, p.id); wajib_(p, { isi: 'Catatan' }); catatWo_(c, w, teks_(p.isi, 300)); return { ok: 1 }; } };
function pesanWo_(c, kej, w, tambahan) { var p = c.db.ambil('Pelanggan', w.pelanggan_id), v = c.db.ambil('Kendaraan', w.kendaraan_id) || {}; if (p) pesanToko_(c, kej, p, Object.assign({ nomor: w.nomor, nopol: v.no_polisi || '-', kendaraan: [v.merek, v.model].filter(String).join(' '), total: rp_(w.total) }, tambahan || {})); }

/* Laporan.gs */
/* ============================================================================
 * Laporan.gs — Dashboard dan laporan. Semua angka dihitung dari transaksi yang sama,
 * jadi kartu, grafik, tabel, dan CSV selalu cocok pada rentang yang sama.
 * ========================================================================== */
function rentang_(c, p) {
  var hr = tglLokal_(kini_(), c.z), d, s, ld, ls;
  if (p.dari && p.sampai && /^\d{4}-\d\d-\d\d$/.test(p.dari) && /^\d{4}-\d\d-\d\d$/.test(p.sampai)) { d = p.dari < p.sampai ? p.dari : p.sampai; s = p.dari < p.sampai ? p.sampai : p.dari; if ((new Date(s) - new Date(d)) / 86400000 > 366) throw galat_('ISIAN', 'Rentang maksimal 1 tahun.'); }
  else if (p.r === 'hari') d = s = hr; else if (p.r === '7hari') { d = tambahHari_(hr, -6); s = hr; } else { d = hr.slice(0, 8) + '01'; s = hr; }
  if (d.slice(8) === '01' && d.slice(0, 7) === s.slice(0, 7)) { var b = tambahBulan_(d + 'T00:00:00.000Z', -1).slice(0, 7), ak = new Date(Date.UTC(+b.slice(0, 4), +b.slice(5), 0)).getUTCDate(); ld = b + '-01'; ls = b + '-' + ('0' + Math.min(ak, +s.slice(8))).slice(-2); }
  else { var n = Math.round((new Date(s) - new Date(d)) / 86400000) + 1; ld = tambahHari_(d, -n); ls = tambahHari_(d, -1); }
  return { dari: d, sampai: s, a: awalHari_(d, c.z), b: akhirHari_(s, c.z), ldari: ld, lsampai: ls, la: awalHari_(ld, c.z), lb: akhirHari_(ls, c.z), hari: Math.round((new Date(s) - new Date(d)) / 86400000) + 1 };
}
var LUNAS = { SELESAI: 1, REFUND: 1, REFUND_SEBAGIAN: 1 };
function dataJual_(c, r) {
  var dari = r.la < r.a ? r.la : r.a, o = { kini: [], lalu: [], refund: [], refundLalu: [], item: [], itemLalu: [], byId: {} };
  c.db.sejak('Penjualan', 'dibuat_at', dari).forEach(function (j) { if (!LUNAS[j.status]) return; if (j.dibuat_at >= r.a && j.dibuat_at <= r.b) { o.kini.push(j); o.byId[j.id] = 1; } else if (j.dibuat_at >= r.la && j.dibuat_at <= r.lb) { o.lalu.push(j); o.byId[j.id] = 2; } });
  c.db.sejak('Item_Penjualan', 'waktu', dari).forEach(function (i) { var k = o.byId[i.penjualan_id]; if (k === 1) o.item.push(i); else if (k === 2) o.itemLalu.push(i); });
  c.db.sejak('Refund', 'waktu', dari).forEach(function (x) { if (x.waktu >= r.a && x.waktu <= r.b) o.refund.push(x); else if (x.waktu >= r.la && x.waktu <= r.lb) o.refundLalu.push(x); }); return o;
}
function jml_(a, f) { return a.reduce(function (n, x) { return n + (typeof f === 'string' ? x[f] : f(x)); }, 0); }
function persen_(k, l) { return l ? Math.round((k - l) / l * 1000) / 10 : null; }
A['lap.dashboard'] = { peran: 'PEMILIK', cache: 600, fn: function (c, p) {
  var r = rentang_(c, p), d = dataJual_(c, r), T = jml_(d.kini, 'total') - jml_(d.refund, 'nominal'), L = jml_(d.lalu, 'total') - jml_(d.refundLalu, 'nominal'), q = jml_(d.item, function (i) { return i.qty - i.qty_refund; }), ql = jml_(d.itemLalu, function (i) { return i.qty - i.qty_refund; }), n = d.kini.length, nl = d.lalu.length;
  var lb, ix, g; if (r.hari === 1) { lb = ['00-04', '04-08', '08-12', '12-16', '16-20', '20-24']; ix = function (t) { return Math.floor(+jamLokal_(t, c.z).slice(0, 2) / 4); }; }
  else if (r.hari <= 7 && p.r !== 'bulan') { lb = []; for (var i = 0; i < r.hari; i++) lb.push(+tambahHari_(r.dari, i).slice(8) + ' ' + BLN[+tambahHari_(r.dari, i).slice(5, 7) - 1]); ix = function (t, l) { return Math.round((new Date(tglLokal_(t, c.z)) - new Date(l ? r.ldari : r.dari)) / 86400000); }; }
  else { lb = ['Minggu 1', 'Minggu 2', 'Minggu 3', 'Minggu 4', 'Minggu 5']; ix = function (t) { return Math.min(4, Math.floor((+tglLokal_(t, c.z).slice(8) - 1) / 7)); }; }
  g = { label: lb, kini: lb.map(function () { return 0; }), lalu: lb.map(function () { return 0; }) }; d.kini.forEach(function (j) { g.kini[ix(j.dibuat_at)] += j.total; }); var semuaLalu = p.r === 'bulan' || (!p.r && r.hari > 7) ? c.db.sejak('Penjualan', 'dibuat_at', r.la).filter(function (j) { return LUNAS[j.status] && j.dibuat_at >= r.la && j.dibuat_at < r.a; }) : d.lalu; semuaLalu.forEach(function (j) { g.lalu[ix(j.dibuat_at, true)] += j.total; });
  var pk = {}, kt = {}; c.db.semua('Kategori').forEach(function (k) { kt[k.id] = k.nama; }); c.db.semua('Produk').forEach(function (x) { pk[x.id] = kt[x.kategori_id] || (x.jenis === 'JASA' ? 'Jasa' : 'Tanpa kategori'); }); var kk = {}, kl = {}; d.item.forEach(function (i) { var k = pk[i.produk_id] || 'Lainnya'; kk[k] = (kk[k] || 0) + i.qty - i.qty_refund; }); d.itemLalu.forEach(function (i) { var k = pk[i.produk_id] || 'Lainnya'; kl[k] = (kl[k] || 0) + i.qty - i.qty_refund; });
  var m = {}; Object.keys(METODE).forEach(function (k) { m[k] = { n: 0, total: 0 }; }); d.kini.forEach(function (j) { m[j.metode].n++; m[j.metode].total += j.total; });
  var o = { dari: r.dari, sampai: r.sampai, kartu: { total: T, total_p: persen_(T, L), trx: n, trx_p: persen_(n, nl), rata: n ? Math.round(T / n) : 0, rata_p: persen_(n ? T / n : 0, nl ? L / nl : 0), qty: bulat3_(q), qty_p: persen_(q, ql) }, grafik: g, kategori: Object.keys(kk).map(function (k) { return { nama: k, qty: bulat3_(kk[k]), p: persen_(kk[k], kl[k]) }; }).sort(function (a, b) { return b.qty - a.qty; }).slice(0, 3), metode: m };
  if (c.fitur.bengkel && c.jenis.indexOf('BENGKEL') === 0) { var w = {}; c.db.semua('Work_Order').forEach(function (x) { if (x.status !== 'SELESAI' && x.status !== 'BATAL') w[x.status] = (w[x.status] || 0) + 1; }); o.wo = w; } o.habis = c.db.cari('Produk', function (x) { return x.status === 'AKTIF' && x.jenis === 'BARANG' && x.stok <= 0; }).slice(0, 5).map(function (x) { return x.nama; }); return o;
} };
function saringJual_(p, a) { var q = teks_(p.cari).toLowerCase(); return a.filter(function (j) { return (!p.metode || j.metode === p.metode) && (!q || (j.nomor + ' ' + j.kasir + ' ' + j.pelanggan).toLowerCase().indexOf(q) > -1); }); }
function peringkat_(item, n) { var o = {}; item.forEach(function (i) { var k = i.nama, x = o[k] = o[k] || { nama: k, qty: 0, total: 0 }; x.qty += i.qty - i.qty_refund; x.total += i.qty ? Math.round(i.subtotal * (i.qty - i.qty_refund) / i.qty) : 0; }); return Object.keys(o).map(function (k) { o[k].qty = bulat3_(o[k].qty); return o[k]; }).filter(function (x) { return x.qty > 0; }).sort(function (a, b) { return b.qty - a.qty; }).slice(0, n); }
A['lap.penjualan'] = { peran: 'PEMILIK', cache: 600, fn: function (c, p) {
  var r = rentang_(c, p), d = dataJual_(c, r), k = saringJual_(p, d.kini), id = {}; k.forEach(function (j) { id[j.id] = 1; }); var it = d.item.filter(function (i) { return id[i.penjualan_id]; }), rf = d.refund.filter(function (x) { return !p.metode || x.metode === p.metode; }), hari = {}, m = {}; for (var i = 0; i < r.hari; i++) hari[tambahHari_(r.dari, i)] = 0; Object.keys(METODE).forEach(function (x) { m[x] = 0; }); k.forEach(function (j) { hari[tglLokal_(j.dibuat_at, c.z)] += j.total; m[j.metode] += j.total; });
  var kotor = jml_(k, 'total'), rfn = p.cari ? 0 : jml_(rf, 'nominal'), h = angka_(p.hal, 1, 9999) || 1; return { dari: r.dari, sampai: r.sampai, total: kotor - rfn, kotor: kotor, trx: k.length, refund: rfn, rata: k.length ? Math.round((kotor - rfn) / k.length) : 0, hari: Object.keys(hari).map(function (x) { return [x, hari[x]]; }), laris: peringkat_(it, 5), metode: m, hal: h, maks: Math.max(1, Math.ceil(k.length / 15)), baris: k.slice().reverse().slice((h - 1) * 15, h * 15).map(function (j) { return { id: j.id, nomor: j.nomor, waktu: j.dibuat_at, kasir: j.kasir, metode: j.metode, total: j.total }; }) };
} };
A['lap.laba'] = { peran: 'PEMILIK', fitur: 'laba', cache: 600, fn: function (c, p) {
  var r = rentang_(c, p), d = dataJual_(c, r), jual = jml_(d.kini, function (j) { return j.total - j.pajak; }) - jml_(d.refund, 'nominal'), modal = jml_(d.kini, 'hpp') - jml_(d.refund, 'hpp'), kt = {}, pk = {}, o = {}, g = [0, 1, 2, 3, 4].map(function () { return [0, 0]; }), rs = {};
  c.db.semua('Kategori').forEach(function (k) { kt[k.id] = k.nama; }); c.db.semua('Produk').forEach(function (x) { pk[x.id] = kt[x.kategori_id] || (x.jenis === 'JASA' ? 'Jasa' : 'Tanpa kategori'); }); d.kini.forEach(function (j) { rs[j.id] = j.subtotal ? (j.total - j.pajak) / j.subtotal : 1; var w = Math.min(4, Math.floor((new Date(tglLokal_(j.dibuat_at, c.z)) - new Date(r.dari)) / 86400000 / Math.max(1, Math.ceil(r.hari / 5)))); g[w][0] += j.total - j.pajak; g[w][1] += j.total - j.pajak - j.hpp; });
  d.item.forEach(function (i) { var x = o[pk[i.produk_id] || 'Lainnya'] = o[pk[i.produk_id] || 'Lainnya'] || { jual: 0, modal: 0 }; x.jual += i.subtotal * (rs[i.penjualan_id] || 1); x.modal += i.hpp * i.qty; }); var lb = Math.max(1, Math.ceil(r.hari / 5)); return { dari: r.dari, sampai: r.sampai, jual: jual, modal: modal, laba: jual - modal, persen: jual ? Math.round((jual - modal) / jual * 100) : 0, grafik: g.map(function (x, i) { return { l: +tambahHari_(r.dari, i * lb).slice(8) + ' ' + BLN[+tambahHari_(r.dari, i * lb).slice(5, 7) - 1], j: Math.round(x[0]), b: Math.round(x[1]) }; }).filter(function (x, i) { return i * lb < r.hari; }), kategori: Object.keys(o).map(function (k) { var x = o[k]; return { nama: k, jual: Math.round(x.jual), modal: Math.round(x.modal), laba: Math.round(x.jual - x.modal), p: x.jual ? Math.round((x.jual - x.modal) / x.jual * 100) : 0 }; }).sort(function (a, b) { return b.jual - a.jual; }) };
} };
A['lap.staf'] = { peran: 'PEMILIK', fitur: 'laba', cache: 600, fn: function (c, p) { var r = rentang_(c, p), d = dataJual_(c, r), o = {}; d.kini.forEach(function (j) { var x = o[j.kasir] = o[j.kasir] || { nama: j.kasir, trx: 0, total: 0, refund: 0 }; x.trx++; x.total += j.total; }); d.refund.forEach(function (x) { var y = o[x.oleh] = o[x.oleh] || { nama: x.oleh, trx: 0, total: 0, refund: 0 }; y.refund += x.nominal; }); return { dari: r.dari, sampai: r.sampai, baris: Object.keys(o).map(function (k) { return o[k]; }).sort(function (a, b) { return b.total - a.total; }) }; } };
A['lap.shift'] = { peran: 'KASIR', fitur: 'shift', cache: 600, fn: function (c, p) { var r = rentang_(c, p), s = c.db.cari('Shift', function (x) { return x.status === 'TUTUP' && x.buka_at >= r.a && x.buka_at <= r.b && (pemilik_(c) || x.kasir_id === c.uid); }).reverse(); return { dari: r.dari, sampai: r.sampai, jumlah: s.length, selisih: jml_(s, 'selisih'), cocok: s.filter(function (x) { return !x.selisih; }).length, baris: s.map(function (x) { var h = JSON.parse(x.ringkasan || '{}'); return { kasir: x.kasir, buka: x.buka_at, tutup: x.tutup_at, tunai: h.tunai, qris: h.qris, transfer: h.transfer, harapan: x.kas_harapan, fisik: x.kas_fisik, selisih: x.selisih, alasan: x.alasan }; }) }; } };
A['lap.stok'] = { peran: 'GUDANG', fitur: 'pembelian', cache: 600, fn: function (c, p) { var r = rentang_(c, p), o = {}; c.db.cari('Produk', function (x) { return x.jenis === 'BARANG' && x.status === 'AKTIF'; }).forEach(function (x) { o[x.id] = { nama: x.nama, masuk: 0, keluar: 0, stok: x.stok, nilai: Math.round(x.stok * x.hpp_rata) }; }); c.db.sejak('Mutasi_Stok', 'waktu', r.a).forEach(function (m) { if (m.waktu >= r.a && m.waktu <= r.b && o[m.produk_id]) { o[m.produk_id].masuk += m.qty_masuk; o[m.produk_id].keluar += m.qty_keluar; } }); var b = Object.keys(o).map(function (k) { return o[k]; }).sort(function (a, x) { return x.keluar - a.keluar; }), bl = c.db.cari('Pembelian', function (x) { return x.status !== 'BATAL' && x.dibuat_at >= r.a && x.dibuat_at <= r.b; }); return { dari: r.dari, sampai: r.sampai, nilai: jml_(b, 'nilai'), beli: jml_(bl, 'total'), nbeli: bl.length, habis: b.filter(function (x) { return x.stok <= 0; }).length, baris: b }; } };
A['lap.wo'] = { peran: 'MEKANIK', fitur: 'bengkel', cache: 600, fn: function (c, p) {
  var r = rentang_(c, p), m = hanyaMekanik_(c) || (c.peran.indexOf('KASIR') > -1 && !pemilik_(c)), w = c.db.cari('Work_Order', function (x) { return x.masuk_at >= r.a && x.masuk_at <= r.b && (!m || x.mekanik_id === c.kid); }), st = {}, mk = {}, id = {}, js = {}; w.forEach(function (x) { st[x.status] = (st[x.status] || 0) + 1; if (x.estimasi_aktif_id) id[x.estimasi_aktif_id] = 1; var k = mk[x.mekanik || 'Belum ditugaskan'] = mk[x.mekanik || 'Belum ditugaskan'] || { nama: x.mekanik || 'Belum ditugaskan', selesai: 0, nilai: 0, menit: 0, n: 0 }; if (x.status === 'SELESAI') { k.selesai++; k.nilai += x.total; if (x.mulai_at && x.selesai_at) { k.menit += (new Date(x.selesai_at) - new Date(x.mulai_at)) / 60000; k.n++; } } });
  c.db.semua('Item_Estimasi').forEach(function (i) { if (id[i.estimasi_id] && i.jenis === 'JASA') js[i.nama] = (js[i.nama] || 0) + i.qty; }); return { dari: r.dari, sampai: r.sampai, masuk: w.length, selesai: st.SELESAI || 0, batal: st.BATAL || 0, nilai: jml_(w.filter(function (x) { return x.status === 'SELESAI'; }), 'total'), status: Object.keys(LABEL_WO).filter(function (k) { return st[k]; }).map(function (k) { return { k: k, nama: LABEL_WO[k], n: st[k] }; }), mekanik: Object.keys(mk).map(function (k) { var x = mk[k]; return { nama: x.nama, selesai: x.selesai, nilai: x.nilai, rata: x.n ? Math.round(x.menit / x.n) : null }; }).sort(function (a, b) { return b.selesai - a.selesai; }), jasa: Object.keys(js).map(function (k) { return { nama: k, qty: js[k] }; }).sort(function (a, b) { return b.qty - a.qty; }).slice(0, 5) };
} };
/* CSV: selalu tersedia, juga saat langganan berakhir. Teks diamankan agar tidak menjadi rumus di Excel. */
function csv_(kepala, baris) { return '\ufeff' + [kepala].concat(baris).map(function (r) { return r.map(function (v) { v = v === null || v === undefined ? '' : String(v); if (/^[=+\-@]/.test(v) && !/^-?\d+([.,]\d+)?$/.test(v)) v = "'" + v; return /[",;\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(';'); }).join('\r\n'); }
A['lap.csv'] = { fn: function (c, p) {
  var j = p.jenis, izin = { penjualan: 'PEMILIK', laba: 'PEMILIK', staf: 'PEMILIK', shift: 'KASIR', stok: 'GUDANG', wo: 'MEKANIK', produk: 'GUDANG', pelanggan: 'PEMILIK' }[j]; if (!izin) throw galat_('ISIAN', 'Jenis laporan tidak dikenal.'); if (!punyaPeran_(c, izin)) throw galat_('TOLAK', 'Peran Anda tidak punya akses untuk ini.');
  var a = A['lap.' + j]; if (a) periksa_(a, c); var r = rentang_(c, p), t = function (w) { return w ? tglLokal_(w, c.z) + ' ' + jamLokal_(w, c.z) : ''; }, k, b;
  if (j === 'penjualan') { k = ['Nomor', 'Waktu', 'Kasir', 'Pelanggan', 'Metode', 'Subtotal', 'Diskon', 'Pajak', 'Total', 'Status']; b = saringJual_(p, dataJual_(c, r).kini).map(function (x) { return [x.nomor, t(x.dibuat_at), x.kasir, x.pelanggan, METODE[x.metode], x.subtotal, x.diskon, x.pajak, x.total, x.status]; }); }
  else if (j === 'laba') { k = ['Kategori', 'Penjualan', 'Modal', 'Laba kotor', 'Persen']; b = a.fn(c, p).kategori.map(function (x) { return [x.nama, x.jual, x.modal, x.laba, x.p]; }); }
  else if (j === 'staf') { k = ['Nama', 'Transaksi', 'Total', 'Refund']; b = a.fn(c, p).baris.map(function (x) { return [x.nama, x.trx, x.total, x.refund]; }); }
  else if (j === 'shift') { k = ['Kasir', 'Buka', 'Tutup', 'Tunai', 'QRIS', 'Transfer', 'Kas seharusnya', 'Kas dihitung', 'Selisih', 'Alasan']; b = a.fn(c, p).baris.map(function (x) { return [x.kasir, t(x.buka), t(x.tutup), x.tunai, x.qris, x.transfer, x.harapan, x.fisik, x.selisih, x.alasan]; }); }
  else if (j === 'stok') { k = ['Produk', 'Masuk', 'Keluar', 'Stok', 'Nilai stok']; b = a.fn(c, p).baris.map(function (x) { return [x.nama, x.masuk, x.keluar, x.stok, x.nilai]; }); }
  else if (j === 'wo') { k = ['Nomor', 'Masuk', 'Mekanik', 'Keluhan', 'Status', 'Total']; b = c.db.cari('Work_Order', function (x) { return x.masuk_at >= r.a && x.masuk_at <= r.b && (pemilik_(c) || x.mekanik_id === c.kid); }).map(function (x) { return [x.nomor, t(x.masuk_at), x.mekanik, x.keluhan, LABEL_WO[x.status], x.total]; }); }
  else if (j === 'produk') { k = ['nama', 'jenis', 'kategori', 'sku', 'barcode', 'satuan', 'harga_jual', 'harga_modal', 'stok', 'status']; var kt = {}; c.db.semua('Kategori').forEach(function (x) { kt[x.id] = x.nama; }); b = c.db.semua('Produk').map(function (x) { return [x.nama, x.jenis, kt[x.kategori_id], x.sku, x.barcode, x.satuan, x.harga_jual, x.hpp_rata, x.stok, x.status]; }); }
  else { k = ['Nama', 'WhatsApp', 'Email', 'Alamat', 'Tag']; b = c.db.cari('Pelanggan', function (x) { return x.status === 'AKTIF'; }).map(function (x) { return [x.nama, x.no_wa, x.email, x.alamat, x.tag]; }); }
  return { nama: j + '_' + r.dari + '_' + r.sampai + '.csv', isi: csv_(k, b), jumlah: b.length };
} };
A['audit.daftar'] = { peran: 'PEMILIK', cache: 1, fn: function (c) { return c.db.semua('Audit').slice(-100).reverse().map(function (a) { return { w: a.waktu, p: a.pelaku, a: a.aksi, o: a.objek, r: a.ringkasan }; }); } };

/* Langganan.gs */
/* ============================================================================
 * Langganan.gs — Paket, tagihan dengan kode unik, bukti bayar, kwitansi ber-HMAC, turun paket.
 * ========================================================================== */
A['langganan.info'] = { peran: 'PEMILIK', cache: 1, fn: function (c) {
  var P = pusat_(); return { paket: c.paket, status: c.status, sisa: c.sisa, batas: c.batas, pakai: pakai_(c), daftar: daftarPaket_(P).filter(function (x) { return x.status_jual !== 'SEMBUNYI'; }), tagihan: P.cari('Tagihan', function (t) { return t.tenant_id === c.tid; }).reverse().slice(0, 24).map(tagihanRingkas_), bayar: { rekening: pengaturan_('REKENING'), qris: pengaturan_('QRIS_TEKS'), qris_gambar: pengaturan_('QRIS_GAMBAR') ? 1 : 0, wa: pengaturan_('WA_APM') } };
} };
function tagihanRingkas_(t) { return { id: t.id, nomor: t.nomor, paket_id: t.paket_id, siklus: t.siklus, harga: t.harga, kode_unik: t.kode_unik, nominal: t.nominal, status: t.status === 'TERBUKA' && t.jatuh_tempo < kini_() ? 'KEDALUWARSA' : t.status, tempo: t.jatuh_tempo, dibuat: t.dibuat_at, dibayar: t.dibayar_at, kwitansi: t.no_kwitansi, catatan: t.catatan }; }
A['langganan.qris'] = { peran: 'PEMILIK', fn: function () { return { gambar: pengaturan_('QRIS_GAMBAR') ? bacaBerkas_(pengaturan_('QRIS_GAMBAR'), prop_('FOLDER_BUKTI')) : '' }; } };
A['langganan.pilih'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) {
  var P = pusat_(), pk = P.wajib('Paket', p.paket, 'Paket'); if (pk.id === 'FREE' || pk.status_jual !== 'DIJUAL') throw galat_('ISIAN', 'Paket ini belum bisa dibeli.'); var th = p.siklus === 'TAHUNAN', milik = P.cari('Tagihan', function (t) { return t.tenant_id === c.tid; });
  if (milik.some(function (t) { return t.status === 'MENUNGGU'; })) throw galat_('ISIAN', 'Bukti pembayaran sebelumnya masih diperiksa. Tidak perlu membayar lagi.');
  var sama = milik.filter(function (t) { return t.status === 'TERBUKA' && t.jatuh_tempo > kini_(); }); var lama = sama.filter(function (t) { return t.paket_id === pk.id && t.siklus === (th ? 'TAHUNAN' : 'BULANAN') && t.harga === (th ? pk.harga_tahunan : pk.harga_bulanan); })[0]; if (lama) return tagihanRingkas_(lama); sama.forEach(function (t) { P.ubah('Tagihan', t.id, { status: 'BATAL' }); });
  var h = th ? pk.harga_tahunan : pk.harga_bulanan, pakai = {}, u; P.semua('Tagihan').forEach(function (t) { if (t.status === 'TERBUKA' || t.status === 'MENUNGGU') pakai[t.nominal] = 1; }); for (var i = 0; i < 600; i++) { u = 1 + Math.floor(Math.random() * 499); if (!pakai[h + u]) break; }
  var t = P.tambah('Tagihan', { nomor: nomor_(P, 'TG-' + tglLokal_(kini_(), 8).slice(2, 7).split('-').reverse().join(''), 3), tenant_id: c.tid, paket_id: pk.id, siklus: th ? 'TAHUNAN' : 'BULANAN', harga: h, kode_unik: u, nominal: h + u, status: 'TERBUKA', jatuh_tempo: new Date(Date.now() + 3 * 86400000).toISOString(), dibuat_at: kini_() });
  pesanApm_('TAGIHAN', { email: c.email, nama: c.nama, no_wa: c.no_wa }, { nomor: t.nomor, paket: pk.nama, nominal: rp_(t.nominal), tautan: urlApp_('langganan') }, c.tid); return tagihanRingkas_(t);
} };
A['langganan.bukti'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) {
  var P = pusat_(), t = P.wajib('Tagihan', p.id, 'Tagihan'); if (t.tenant_id !== c.tid) throw galat_('TIDAK_ADA', 'Tagihan tidak ditemukan.'); if (t.status === 'MENUNGGU' || t.status === 'LUNAS') return tagihanRingkas_(t); if (t.status === 'BATAL') throw galat_('ISIAN', 'Tagihan ini sudah diganti.');
  var m = /^data:(image\/(?:png|jpeg|webp)|application\/pdf);base64,([A-Za-z0-9+/=]+)$/.exec(String(p.data || '')); if (!m) throw galat_('ISIAN', 'Unggah bukti bayar berupa JPG, PNG, atau PDF.', { bukti: 'Wajib diunggah' }); if (m[2].length > 1500000) throw galat_('ISIAN', 'Ukuran bukti maksimal 1 MB.');
  var f = DriveApp.getFolderById(prop_('FOLDER_BUKTI')).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], t.nomor + ' ' + c.kode + '.' + m[1].split('/')[1])); P.ubah('Tagihan', t.id, { status: 'MENUNGGU', bukti_file_id: f.getId(), bukti_at: kini_(), catatan: '' }); pesanAdmin_('Bukti bayar ' + t.nomor, c.toko + ' mengunggah bukti ' + rp_(t.nominal) + '. Periksa di Panel APM.'); return tagihanRingkas_(t);
} };
A['langganan.berhenti'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) { var P = pusat_(), l = P.cari('Langganan', function (x) { return x.tenant_id === c.tid; })[0]; P.ubah('Langganan', l.id, { berhenti: p.batal ? 0 : 1 }); auditP_(c, p.batal ? 'LANJUT' : 'BERHENTI', 'Langganan', c.tid, ''); return { ok: 1 }; } };
/* Turun ke Free: pemilik memilih yang tetap aktif, sisanya diarsipkan dan tidak dihapus */
A['langganan.turun'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) {
  var P = pusat_(), db = c.db, l = P.cari('Langganan', function (x) { return x.tenant_id === c.tid; })[0], fr = P.ambil('Paket', 'FREE'), b = daftarPaket_(P)[0].batas; if (l.paket_id === 'FREE') throw galat_('ISIAN', 'Toko sudah memakai paket Free.'); if (c.status === 'AKTIF' && c.sisa > 0) throw galat_('ISIAN', 'Paket masih aktif. Pilih berhenti berlangganan supaya tidak diperpanjang.'); if (P.cari('Tagihan', function (t) { return t.tenant_id === c.tid && t.status === 'MENUNGGU'; }).length) throw galat_('ISIAN', 'Bukti pembayaran masih diperiksa. Tunggu hasilnya dulu.');
  var aktif = db.cari('Produk', function (x) { return x.status === 'AKTIF'; }), pilih = {}; (p.produk || []).forEach(function (x) { pilih[x] = 1; }); if (aktif.length > b.produk) { var n = aktif.filter(function (x) { return pilih[x.id]; }).length; if (!n || n > b.produk) throw galat_('ISIAN', 'Pilih 1 sampai ' + b.produk + ' produk yang tetap aktif.'); aktif.forEach(function (x) { if (!pilih[x.id]) db.ubah('Produk', x.id, { status: 'ARSIP', versi: x.versi + 1 }); }); }
  P.cari('Keanggotaan', function (k) { return k.tenant_id === c.tid && k.status === 'AKTIF' && k.peran.indexOf('PEMILIK') < 0; }).forEach(function (k) { P.ubah('Keanggotaan', k.id, { status: 'NONAKTIF' }); }); P.cari('Perangkat', function (d) { return d.tenant_id === c.tid && d.status === 'AKTIF' && d.id !== c.did; }).forEach(function (d) { P.ubah('Perangkat', d.id, { status: 'KELUAR' }); });
  P.ubah('Langganan', l.id, { paket_id: 'FREE', versi_paket: fr.versi, siklus: '', berakhir_at: '', berhenti: 0 }); P.ubah('Tenant', c.tid, { paket_id: 'FREE' }); auditP_(c, 'TURUN', 'Langganan', c.tid, 'Kembali ke Free'); return { ok: 1 };
} };
A['langganan.kwitansi'] = { peran: 'PEMILIK', fn: function (c, p) { var t = pusat_().wajib('Tagihan', p.id, 'Tagihan'); if (t.tenant_id !== c.tid || t.status !== 'LUNAS') throw galat_('TIDAK_ADA', 'Kwitansi belum tersedia.'); return kwitansi_(t); } };
function kwitansi_(t) { var P = pusat_(), n = P.ambil('Tenant', t.tenant_id); return { nomor: t.no_kwitansi, tagihan: t.nomor, toko: n.nama_usaha, paket: P.ambil('Paket', t.paket_id).nama, siklus: t.siklus, nominal: t.nominal, dibayar: t.dibayar_at, cek: urlApp_('kwitansi/' + t.no_kwitansi + '.' + hmac_(t.no_kwitansi + '|' + t.nominal, 'QR_SECRET').slice(0, 16)) }; }
A['kwitansi.cek'] = { publik: true, fn: function (c, p) { var s = String(p.kode || ''), i = s.lastIndexOf('.'), no = s.slice(0, i), t = pusat_().cari('Tagihan', function (x) { return x.no_kwitansi === no && no; })[0]; if (!t || !sama_(hmac_(no + '|' + t.nominal, 'QR_SECRET').slice(0, 16), s.slice(i + 1))) return { sah: false }; var n = pusat_().ambil('Tenant', t.tenant_id).nama_usaha; return { sah: true, nomor: no, toko: n.split(' ').map(function (x) { return x[0] + '***'; }).join(' '), nominal: t.nominal, dibayar: t.dibayar_at }; } };
function setujuiTagihan_(c, t, catatan) {
  var P = pusat_(), l = P.cari('Langganan', function (x) { return x.tenant_id === t.tenant_id; })[0], pk = P.ambil('Paket', t.paket_id), mulai = l.paket_id === t.paket_id && l.berakhir_at > kini_() ? l.berakhir_at : kini_(), sampai = tambahBulan_(mulai, t.siklus === 'TAHUNAN' ? 12 : 1), kw = nomor_(P, 'KW-' + tglLokal_(kini_(), 8).slice(0, 4), 6);
  P.ubah('Langganan', l.id, { paket_id: pk.id, versi_paket: pk.versi, siklus: t.siklus, mulai_at: l.mulai_at || kini_(), berakhir_at: sampai, status: 'AKTIF', berhenti: 0 }); P.ubah('Tenant', t.tenant_id, { paket_id: pk.id }); P.ubah('Tagihan', t.id, { status: 'LUNAS', dibayar_at: kini_(), diverifikasi_oleh: c.nama, no_kwitansi: kw, catatan: teks_(catatan, 200) });
  var o = pemilikToko_(t.tenant_id); pesanApm_('LUNAS', o, { nomor: t.nomor, nominal: rp_(t.nominal), paket: pk.nama, sampai: tglIndo_(sampai), kwitansi: kw }, t.tenant_id); auditP_(c, 'SETUJU', 'Tagihan', t.tenant_id, t.nomor + ' ' + rp_(t.nominal)); return sampai;
}
function pemilikToko_(tid) { var P = pusat_(), k = P.cari('Keanggotaan', function (x) { return x.tenant_id === tid && x.peran.indexOf('PEMILIK') > -1; })[0]; return k ? P.ambil('Pengguna', k.pengguna_id) : { email: '', nama: '' }; }
/* ---------- Tiket bantuan & izin dukungan (sisi toko) ---------- */
A['tiket.daftar'] = { bebas: true, fn: function (c) { var P = pusat_(); return P.cari('Tiket', function (t) { return t.tenant_id === c.tid; }).reverse().slice(0, 30).map(function (t) { return { id: t.id, nomor: t.nomor, judul: t.judul, kategori: t.kategori, status: t.status, waktu: t.diperbarui_at, pesan: P.cari('Pesan_Tiket', function (m) { return m.tiket_id === t.id; }).map(function (m) { return { dari: m.dari, nama: m.nama, isi: m.isi, waktu: m.waktu }; }) }; }); } };
A['tiket.buat'] = { tulis: true, terbatas: true, fn: function (c, p) { wajib_(p, { judul: 'Judul', isi: 'Cerita masalah' }); batasiHarian_('tiket_' + c.tid, 10); var P = pusat_(), kr = { Pembayaran: 'KRITIS', Keamanan: 'KRITIS', 'Kehilangan data': 'KRITIS' }[p.kategori] || 'BIASA', t = P.tambah('Tiket', { nomor: nomor_(P, 'TIK', 4), tenant_id: c.tid, kategori: teks_(p.kategori, 40), tingkat: kr, judul: teks_(p.judul, 120), isi: '', status: 'BARU', dibuat_oleh: c.oleh, dibuat_at: kini_(), diperbarui_at: kini_() }); P.tambah('Pesan_Tiket', { tiket_id: t.id, dari: 'TOKO', nama: c.oleh, isi: teks_(p.isi, 2000), waktu: kini_() }); pesanAdmin_('Tiket ' + t.nomor + ' (' + kr + ')', c.toko + ': ' + t.judul); return { nomor: t.nomor }; } };
A['tiket.balas'] = { tulis: true, terbatas: true, fn: function (c, p) { var P = pusat_(), t = P.wajib('Tiket', p.id, 'Tiket'); if (t.tenant_id !== c.tid) throw galat_('TIDAK_ADA', 'Tiket tidak ditemukan.'); wajib_(p, { isi: 'Pesan' }); P.tambah('Pesan_Tiket', { tiket_id: t.id, dari: 'TOKO', nama: c.oleh, isi: teks_(p.isi, 2000), waktu: kini_() }); P.ubah('Tiket', t.id, { status: 'BARU', diperbarui_at: kini_() }); return { ok: 1 }; } };
A['izin.jawab'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) { var P = pusat_(), z = P.wajib('Izin_Dukungan', p.id, 'Permintaan'); if (z.tenant_id !== c.tid || z.status !== 'DIMINTA') throw galat_('TIDAK_ADA', 'Permintaan tidak ditemukan.'); P.ubah('Izin_Dukungan', z.id, p.setuju ? { status: 'DISETUJUI', disetujui_oleh: c.oleh, mulai_at: kini_(), berakhir_at: new Date(Date.now() + z.jam * 3600000).toISOString() } : { status: 'DITOLAK', disetujui_oleh: c.oleh }); audit_(c, p.setuju ? 'SETUJU' : 'TOLAK', 'Izin dukungan', z.id, z.alasan); return { ok: 1 }; } };

/* Pesan.gs */
/* ============================================================================
 * Pesan.gs — Notifikasi email dan WhatsApp lewat antrean (tidak pernah memperlambat kasir).
 *   Statis  : tautan wa.me berisi pesan siap kirim, dibuat di layar, gratis untuk semua paket.
 *   Dinamis : terkirim otomatis lewat Fonnte memakai token milik toko (paket dengan fitur wa_otomatis).
 * ========================================================================== */
function isiPesan_(t, v) { return String(t).replace(/\{(\w+)\}/g, function (m, k) { return v[k] !== undefined ? v[k] : ''; }); }
function antre_(o) { pusat_().tambah('Antrean_Pesan', Object.assign({ status: 'ANTRE', percobaan: 0, respon: '', kirim_setelah: kini_(), dibuat_at: kini_(), dikirim_at: '' }, o)); _NQ++; CacheX.c().put('antrean', '1', 21600); }
function pesanApm_(kode, u, v, tid) {
  var k = KEJADIAN_APM[kode]; v = Object.assign({ nama: (u && u.nama) || 'Bapak/Ibu' }, v || {}); if (u && emailSah_(u.email)) antre_({ tenant_id: tid || '', kanal: 'EMAIL', tujuan: u.email, nama: u.nama || '', subjek: isiPesan_(k.s, v), isi: isiPesan_(k.i, v), kejadian: kode, prioritas: k.p });
  if (u && hpSah_(u.no_wa) && prop_('WA_APM_TOKEN') && k.p === 2) antre_({ tenant_id: '', kanal: 'WA', tujuan: hp62_(u.no_wa), nama: u.nama || '', subjek: '', isi: isiPesan_(k.i, v), kejadian: kode, prioritas: k.p });
}
function pesanAdmin_(judul, isi) { var e = pengaturan_('EMAIL_APM'), w = pengaturan_('WA_APM'); if (emailSah_(e)) antre_({ tenant_id: '', kanal: 'EMAIL', tujuan: e, nama: 'APM', subjek: '[APM Multi Pos] ' + judul, isi: isi, kejadian: 'ADMIN', prioritas: 2 }); if (hpSah_(w) && prop_('WA_APM_TOKEN')) antre_({ tenant_id: '', kanal: 'WA', tujuan: hp62_(w), nama: 'APM', subjek: '', isi: judul + '\n' + isi, kejadian: 'ADMIN', prioritas: 2 }); }
function matriksNotif_(p) { var m = {}, s = {}; try { s = JSON.parse(p.notif_matriks || '{}'); } catch (e) { } Object.keys(KEJADIAN_TOKO).forEach(function (k) { var d = KEJADIAN_TOKO[k], x = s[k] || {}; m[k] = { label: d.label, wa: x.wa === undefined ? d.wa : x.wa, email: x.email === undefined ? d.email : x.email, pesan: x.pesan || d.pesan }; }); return { wa: p.notif_wa === '1', email: p.notif_email === '1', kejadian: m }; }
function pesanToko_(c, kej, pl, v) {
  try {
    if (!pl || pl.tolak_pesan) return; var n = matriksNotif_(profil_(c.db)), k = n.kejadian[kej]; v = Object.assign({ nama: pl.nama, toko: c.toko }, v || {}); var isi = isiPesan_(k.pesan, v), kirim = [];
    if (n.wa && k.wa && c.fitur.wa_otomatis && prop_('WA_' + c.tid) && hpSah_(pl.no_wa)) { antre_({ tenant_id: c.tid, kanal: 'WA', tujuan: hp62_(pl.no_wa), nama: pl.nama, subjek: '', isi: isi, kejadian: kej, prioritas: 3 }); kirim.push('WhatsApp'); }
    if (n.email && k.email && c.fitur.wa_otomatis && emailSah_(pl.email)) { antre_({ tenant_id: c.tid, kanal: 'EMAIL', tujuan: pl.email, nama: pl.nama, subjek: k.label + ' - ' + c.toko, isi: isi, kejadian: kej, prioritas: 3 }); kirim.push('Email'); }
    if (kirim.length) c.db.tambah('Interaksi', { pelanggan_id: pl.id, kanal: kirim.join(' & '), ringkasan: k.label, oleh: 'Otomatis', waktu: kini_() });
  } catch (e) { console.error('pesanToko_: ' + e.message); }                                    // notifikasi gagal tidak boleh menggagalkan transaksi
}
A['notif.simpan'] = { tulis: true, peran: 'PEMILIK', terbatas: true, fn: function (c, p) {
  var m = {}; Object.keys(KEJADIAN_TOKO).forEach(function (k) { var x = (p.kejadian || {})[k]; if (x) m[k] = { wa: x.wa ? 1 : 0, email: x.email ? 1 : 0, pesan: String(x.pesan || KEJADIAN_TOKO[k].pesan).slice(0, 700) }; });
  if ((p.wa || p.email) && !c.fitur.wa_otomatis) throw galat_('PAKET', 'Pesan otomatis tersedia mulai paket Basic.'); if (p.token === '__HAPUS__') delProp_('WA_' + c.tid); else if (p.token) { if (!/^[\w!@#$%^&*+=.\-]{10,80}$/.test(p.token)) throw galat_('ISIAN', 'Token Fonnte belum benar.', { token: 'Salin ulang dari dashboard Fonnte' }); setProp_('WA_' + c.tid, p.token); }
  if (p.wa && !prop_('WA_' + c.tid)) throw galat_('ISIAN', 'Isi token Fonnte dulu untuk menyalakan WhatsApp otomatis.', { token: 'Wajib diisi' }); setProfil_(c.db, { notif_wa: p.wa ? 1 : 0, notif_email: p.email ? 1 : 0, notif_matriks: JSON.stringify(m) }); audit_(c, 'UBAH', 'Notifikasi', '', 'WA ' + (p.wa ? 'nyala' : 'mati') + ', email ' + (p.email ? 'nyala' : 'mati')); return { ok: 1 };
} };
A['notif.log'] = { peran: 'PEMILIK', fn: function (c) { return pusat_().cari('Antrean_Pesan', function (a) { return a.tenant_id === c.tid && a.prioritas === 3; }).slice(-40).reverse().map(function (a) { return { kanal: a.kanal, nama: a.nama, tujuan: samarkan_(a.tujuan), kejadian: (KEJADIAN_TOKO[a.kejadian] || {}).label || a.kejadian, status: a.status, respon: a.respon, waktu: a.dibuat_at }; }); } };
A['pesan.kuras'] = { publik: true, tulis: true, tanpaKunci: true, fn: function () { return { terkirim: kurasPesan_(8) }; } };
/* paksa = periksa sheet langsung. Penanda cache hanya penghemat; Google boleh membuangnya kapan saja, jadi tidak boleh jadi satu-satunya penentu. */
function kurasPesan_(maks, paksa, pentingSaja) {
  var c = CacheX.c(); if (!paksa && !c.get('antrean')) return 0; if (c.get('menguras')) return 0; c.put('menguras', '1', 40); var ambil, n = 0;
  try {
    ambil = kunci_(function () { var P = pusat_(), w = kini_(), q = P.cari('Antrean_Pesan', function (a) { return (a.status === 'ANTRE' && a.kirim_setelah <= w) || (a.status === 'PROSES' && a.kirim_setelah < new Date(Date.now() - 600000).toISOString()); }).sort(function (a, b) { return a.prioritas - b.prioritas; }); if (!q.length) { if (!P.cari('Antrean_Pesan', function (a) { return a.status === 'ANTRE'; }).length) c.remove('antrean'); return []; } var sisa = sisaEmail_(P); return q.filter(function (a) { if (pentingSaja && a.prioritas > 1) return false; if (a.kanal !== 'EMAIL') return true; if (sisa <= 0 || (sisa <= 15 && a.prioritas > 1)) return false; sisa--; return true; }).slice(0, maks || 20).map(function (a) { P.ubah('Antrean_Pesan', a.id, { status: 'PROSES', kirim_setelah: w }); return Object.assign({}, a); }); });
    var hasil = ambil.map(function (a) { try { return kirimSatu_(a); } catch (e) { return { ok: false, r: e.message }; } });
    if (ambil.length) kunci_(function () { var P = pusat_(); ambil.forEach(function (a, i) { var h = hasil[i], k = a.percobaan + 1; if (h.ok) n++; P.ubah('Antrean_Pesan', a.id, h.ok ? { status: 'TERKIRIM', respon: h.catat || '', percobaan: k, dikirim_at: kini_(), isi: a.prioritas === 1 ? '(disembunyikan)' : a.isi } : { status: k >= 3 ? 'GAGAL' : 'ANTRE', percobaan: k, respon: teks_(h.r, 200), kirim_setelah: new Date(Date.now() + k * 300000).toISOString() }); }); });
  } finally { c.remove('menguras'); } return n;
}
/* Email penting (verifikasi, reset sandi) dikirim pada permintaan yang sama, tidak menunggu jadwal */
function kirimSegera_() { try { kurasPesan_(4, true, true); } catch (e) { console.error('kirimSegera_: ' + e.message); } }
/* Pesan kesalahan Google diterjemahkan supaya Super Admin tahu harus berbuat apa */
function artiGalat_(r) {
  r = String(r || ''); if (!r) return '';
  if (/api key/i.test(r)) return 'API Key Resend salah atau sudah dihapus. Buat yang baru di Resend, lalu tempel di Pengaturan.';
  if (/not verified|verify your domain/i.test(r)) return 'Domain pengirim belum terverifikasi di Resend. Buka resend.com, menu Domains, lalu tunggu sampai statusnya Verified.';
  if (/(daily|monthly) email sending quota/i.test(r)) return 'Jatah email Resend sudah habis.';
  if (/too many times|quota|limit exceeded|kuota/i.test(r)) return 'Jatah email Google hari ini sudah habis. Terisi lagi dalam 24 jam.';
  if (/permission|authoriz|izin|scope/i.test(r)) return 'Google belum diberi izin mengirim email. Di Apps Script, jalankan setupAppEnvironment sekali lagi lalu tekan Izinkan.';
  if (/invalid email|recipient/i.test(r)) return 'Alamat email tujuan tidak benar.';
  return r;
}
function statusEmail_(tujuan, kejadian) {
  var a = pusat_().cari('Antrean_Pesan', function (x) { return x.kanal === 'EMAIL' && x.tujuan === tujuan && x.kejadian === kejadian; }).pop(); if (!a) return { status: 'TIDAK_ADA', alasan: '', waktu: '' };
  var habis = a.status === 'ANTRE' && !a.percobaan && sisaEmail_(pusat_()) <= 0;
  return { status: a.status === 'TERKIRIM' ? 'TERKIRIM' : a.status === 'GAGAL' || a.percobaan || habis ? 'GAGAL' : 'ANTRE', alasan: habis ? artiGalat_('quota') : artiGalat_(a.respon), waktu: a.dikirim_at || a.dibuat_at };
}
/* Email dikirim lewat Resend dari alamat domain sendiri bila sudah diisi di Pengaturan. Gmail dipakai sebagai cadangan. */
var BATAS_RESEND = 100;                                                                         // paket gratis: 100 email per hari, dihitung ulang tengah malam UTC
function emailDomain_() { var k = prop_('RESEND_KEY'), d = prop_('EMAIL_DARI'); return k && d ? { kunci: k, dari: d } : null; }
function sisaEmail_(P) { var g = MailApp.getRemainingDailyQuota(); if (!emailDomain_()) return g; var h = kini_().slice(0, 10); return g + Math.max(0, BATAS_RESEND - P.cari('Antrean_Pesan', function (a) { return a.kanal === 'EMAIL' && a.dikirim_at.slice(0, 10) === h; }).length); }
function kirimResend_(o, d) {
  var hd = { Authorization: 'Bearer ' + d.kunci }, b = pengaturan_('EMAIL_APM'), isi = { from: APP_NAMA + ' <' + d.dari + '>', to: [o.ke], subject: o.judul, text: o.isi, html: htmlEmail_(o.judul, o.isi) }; if (o.kunci) hd['Idempotency-Key'] = 'pesan-' + o.kunci; if (emailSah_(b)) isi.reply_to = b;
  var r = UrlFetchApp.fetch('https://api.resend.com/emails', { method: 'post', contentType: 'application/json', headers: hd, payload: JSON.stringify(isi), muteHttpExceptions: true }), j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) { }
  return r.getResponseCode() < 300 && j.id ? { ok: true } : { ok: false, r: teks_(j.message || 'Resend membalas ' + r.getResponseCode(), 200) };
}
function kirimEmail_(o, tanpaCadangan) {
  var d = emailDomain_(), h; if (d) { try { h = kirimResend_(o, d); } catch (e) { h = { ok: false, r: teks_(e.message, 200) }; } if (h.ok || tanpaCadangan) { h.lewat = d.dari; return h; } }
  MailApp.sendEmail({ to: o.ke, subject: o.judul, name: APP_NAMA, body: o.isi, htmlBody: htmlEmail_(o.judul, o.isi) }); return { ok: true, lewat: 'Gmail', catat: h ? 'Lewat Gmail. ' + artiGalat_(h.r) : '' };
}
function kirimSatu_(a) {
  if (a.kanal === 'EMAIL') return kirimEmail_({ ke: a.tujuan, judul: a.subjek, isi: a.isi, kunci: a.id });
  var t = prop_(a.tenant_id ? 'WA_' + a.tenant_id : 'WA_APM_TOKEN'); if (!t) return { ok: false, r: 'Token WhatsApp belum diisi' };
  var r = UrlFetchApp.fetch('https://api.fonnte.com/send', { method: 'post', headers: { Authorization: t }, payload: { target: a.tujuan, message: a.isi, countryCode: '62' }, muteHttpExceptions: true }), j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) { } return r.getResponseCode() === 200 && j.status ? { ok: true } : { ok: false, r: j.reason || 'Fonnte membalas ' + r.getResponseCode() };
}
function htmlEmail_(s, isi) { var e = function (x) { return String(x).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }; return '<div style="background:#EDEDF9;padding:24px;font-family:Arial,sans-serif"><div style="max-width:520px;margin:auto;background:#fff;border-radius:20px;padding:28px;color:#16171D"><div style="font-weight:bold;font-size:18px;margin-bottom:16px">' + e(s) + '</div><div style="line-height:1.6">' + e(isi).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" style="display:inline-block;background:#4452F3;color:#fff;text-decoration:none;padding:12px 20px;border-radius:12px;margin:8px 0">Buka tautan</a><br><span style="color:#5F6273;font-size:12px">Bila tombol tidak bisa ditekan, salin alamat ini ke browser:<br>$1</span>').replace(/\n/g, '<br>') + '</div></div><p style="text-align:center;color:#5F6273;font-size:12px">' + APP_NAMA + ' oleh APM Digital</p></div>'; }

/* ---------- Pemberitahuan di dalam aplikasi (suara dan pop-up) ----------
 * Aplikasi menanyakan daftar ini berkala. Tiap kejadian punya kunci tetap, jadi perangkat hanya berbunyi untuk yang baru. */
A['notif.cek'] = { bebas: true, cache: 30, fn: function (c) {
  var item = [], P = pusat_(), rpN = function (n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  var tambah = function (k, j, i, h, g) { item.push({ k: k, j: j, i: i, h: h, g: g }); };
  if (c.platform) {
    P.cari('Tagihan', function (x) { return x.status === 'MENUNGGU'; }).forEach(function (x) { tambah('tg' + x.id + x.bukti_at, 'Bukti bayar masuk', x.nomor + ' ' + rpN(x.nominal) + ' perlu diperiksa', 'tagihan', 'receipt'); });
    P.cari('Tiket', function (x) { return x.status === 'BARU'; }).forEach(function (x) { tambah('tk' + x.id, 'Tiket bantuan baru', x.judul, 'tiket', 'message-square'); });
    P.cari('Tenant', function (x) { return x.status === 'BARU'; }).forEach(function (x) { tambah('tn' + x.id, 'Toko baru mendaftar', x.nama_usaha, 'toko', 'store'); });
    return { item: item.slice(-30) };
  }
  if (!c.tid) return { item: [] };
  var db = c.db, ada = function (r) { return c.peran.indexOf('PEMILIK') > -1 || r.split(' ').some(function (x) { return c.peran.indexOf(x) > -1; }); }, baru = new Date(Date.now() - 30 * 60000).toISOString();
  if (ada('KASIR')) db.cari('Penjualan', function (x) { return x.status === 'MENUNGGU'; }).forEach(function (x) { tambah('pj' + x.id, 'Pembayaran perlu dicek', x.nomor + ' sebesar ' + rpN(x.total), 'penjualan', 'wallet'); });
  if (pemilik_(c)) db.cari('Penjualan', function (x) { return x.status === 'SELESAI' && x.final_at > baru && x.kasir_id !== c.uid; }).forEach(function (x) { tambah('jl' + x.id, 'Penjualan baru ' + rpN(x.total), x.nomor + ' oleh ' + x.kasir, 'penjualan', 'receipt'); });
  if (c.fitur.bengkel) db.cari('Work_Order', function (w) { return w.status !== 'SELESAI' && w.status !== 'BATAL'; }).forEach(function (w) {
    var milikku = w.mekanik_id === c.kid && c.peran.indexOf('MEKANIK') > -1;
    if (w.status === 'SIAP_DIAMBIL' && ada('KASIR')) tambah('ws' + w.id, 'Kendaraan siap diambil', w.nomor + ', hubungi pelanggan', 'bengkel/' + w.id, 'wrench');
    if (w.status === 'DISETUJUI' && (ada('KASIR') || milikku)) tambah('wd' + w.id + w.estimasi_aktif_id, 'Estimasi disetujui', w.nomor + ' bisa mulai dikerjakan', 'bengkel/' + w.id, 'check');
    if (milikku && w.status !== 'SIAP_DIAMBIL' && w.status !== 'DISETUJUI') tambah('wm' + w.id, 'Tugas untuk Anda', w.nomor + ': ' + teks_(w.keluhan, 80), 'bengkel/' + w.id, 'wrench');
  });
  if (ada('GUDANG')) db.cari('Produk', function (x) { return x.status === 'AKTIF' && x.jenis === 'BARANG' && x.stok <= 0; }).forEach(function (x) { tambah('hb' + x.id, 'Stok habis', x.nama, 'produk', 'package'); });
  if (pemilik_(c)) P.cari('Izin_Dukungan', function (x) { return x.tenant_id === c.tid && x.status === 'DIMINTA'; }).forEach(function (x) { tambah('iz' + x.id, 'Tim APM meminta izin', x.alasan, 'dashboard', 'shield'); });
  return { item: item.slice(-30), lencana: lencana_(c) };
} };

/* Panel.gs */
/* ============================================================================
 * Panel.gs — Panel APM untuk Super Admin. Tidak pernah menampilkan isi transaksi toko.
 * ========================================================================== */
A['apm.ringkasan'] = { platform: true, fn: function (c) {
  var P = pusat_(), t = P.cari('Tenant', function (x) { return x.status === 'AKTIF'; }), bl = kini_().slice(0, 7), tg = P.cari('Tagihan', function (x) { return x.status === 'LUNAS'; }), mrr = 0, basic = 0, g = { label: [], free: [], basic: [] }, lk = {}; P.semua('Langganan').forEach(function (l) { lk[l.tenant_id] = l; if (l.paket_id !== 'FREE' && l.berakhir_at > kini_()) { basic++; var pk = P.ambil('Paket', l.paket_id); mrr += l.siklus === 'TAHUNAN' ? Math.round(pk.harga_tahunan / 12) : pk.harga_bulanan; } });
  for (var i = 4; i >= 0; i--) { var a = new Date(Date.now() - (i + 1) * 7 * 86400000).toISOString(), b = new Date(Date.now() - i * 7 * 86400000).toISOString(), z = t.filter(function (x) { return x.dibuat_at > a && x.dibuat_at <= b; }); g.label.push(+tglLokal_(b, 8).slice(8) + ' ' + BLN[+tglLokal_(b, 8).slice(5, 7) - 1]); g.free.push(z.filter(function (x) { return x.paket_id === 'FREE'; }).length); g.basic.push(z.filter(function (x) { return x.paket_id !== 'FREE'; }).length); }
  return { pendapatan: jml_(tg.filter(function (x) { return x.dibayar_at.slice(0, 7) === bl; }), 'nominal'), mrr: mrr, kapasitas: kapasitas_(), basic: basic, free: t.length - basic, menunggu: P.cari('Tagihan', function (x) { return x.status === 'MENUNGGU'; }).length, tunggu: P.cari('Daftar_Tunggu', function (x) { return x.status === 'MENUNGGU'; }).length, baru: P.cari('Tenant', function (x) { return x.status === 'BARU'; }).length, prospek: P.cari('Prospek', function (x) { return x.status === 'BARU'; }).length, tiket: P.cari('Tiket', function (x) { return x.status === 'BARU'; }).length, grafik: g };
} };
A['apm.toko'] = { platform: true, fn: function () {
  var P = pusat_(), q = {}, bl = tglLokal_(kini_(), 8).slice(0, 7); P.semua('Kuota_Ringkas').forEach(function (k) { if (k.periode === bl) q[k.tenant_id] = k; });
  return P.cari('Tenant', function (t) { return t.status !== 'BARU'; }).reverse().map(function (t) { var d = dasarToko_(P, t), o = pemilikToko_(t.id), k = q[t.id] || {}, z = P.cari('Izin_Dukungan', function (x) { return x.tenant_id === t.id; }).pop(); return { id: t.id, kode: t.kode, nama: t.nama_usaha, jenis: JENIS_USAHA[t.jenis_usaha], paket: d.paket.nama, paket_id: d.paket.id, sampai: d.paket.sampai, status: t.status === 'ARSIP' ? 'ARSIP' : d.status, pakai: k.penjualan || 0, batas: d.batas.penjualan, sel: k.jumlah_sel || 0, terakhir: t.terakhir_aktif_at, pemilik: o.nama, email: o.email, no_wa: t.no_wa, izin: z ? { status: z.status === 'DISETUJUI' && z.berakhir_at < kini_() ? 'BERAKHIR' : z.status, sampai: z.berakhir_at } : null }; });
} };
A['apm.tokoStatus'] = { platform: true, tulis: true, fn: function (c, p) { var P = pusat_(), t = P.wajib('Tenant', p.id, 'Toko'); P.ubah('Tenant', t.id, { status: p.arsip ? 'ARSIP' : 'AKTIF' }); auditP_(c, p.arsip ? 'ARSIP' : 'AKTIF', 'Toko', t.id, t.nama_usaha); return { ok: 1 }; } };
A['apm.mintaIzin'] = { platform: true, tulis: true, fn: function (c, p) { wajib_(p, { alasan: 'Alasan' }); var P = pusat_(); P.wajib('Tenant', p.id, 'Toko'); P.tambah('Izin_Dukungan', { tenant_id: p.id, alasan: teks_(p.alasan, 200), jam: angka_(p.jam, 1, 24) || 2, diminta_oleh: c.nama, status: 'DIMINTA', dibuat_at: kini_() }); auditP_(c, 'MINTA', 'Izin akses', p.id, p.alasan); return { ok: 1 }; } };
/* Diagnosa toko: hanya bila pemilik mengizinkan dan masih berlaku */
function punyaIzin_(tid) { return pusat_().cari('Izin_Dukungan', function (z) { return z.tenant_id === tid && z.status === 'DISETUJUI' && z.berakhir_at > kini_(); }).length > 0; }
A['apm.diagnosa'] = { platform: true, tulis: true, fn: function (c, p) { if (!punyaIzin_(p.id)) throw galat_('TOLAK', 'Pemilik toko belum memberi izin.'); var P = pusat_(), t = P.wajib('Tenant', p.id, 'Toko'), db = berkas_(t.file_id, 'T'); auditP_(c, 'LIHAT', 'Data toko', t.id, 'Diagnosa'); return { stok: cekStok_(db), menulis: db.cari('Penjualan', function (x) { return x.status_tulis === 'MENULIS'; }).length, pengaturan: (function (x) { return { struk_lebar: x.struk_lebar, pajak: x.pajak_persen, pembulatan: x.pembulatan, wajib_shift: x.wajib_shift, notif_wa: x.notif_wa }; })(profil_(db)), audit: db.semua('Audit').slice(-30).reverse().map(function (a) { return { w: a.waktu, p: a.pelaku, r: a.aksi + ' ' + a.objek + ': ' + a.ringkasan }; }) }; } };
A['apm.kapasitas'] = { platform: true, fn: function () { var P = pusat_(); return { kapasitas: kapasitas_(), baru: belumVerif_(P), tunggu: P.cari('Daftar_Tunggu', function (x) { return x.status === 'MENUNGGU'; }).map(function (x) { return { id: x.id, nama: x.nama_usaha, jenis: JENIS_USAHA[x.jenis_usaha], email: x.email, no_wa: x.no_wa, waktu: x.dibuat_at }; }), prospek: P.semua('Prospek').slice(-60).reverse().map(function (x) { return { id: x.id, nama: x.nama, usaha: x.nama_usaha, no_wa: x.no_wa, paket: x.paket, catatan: x.catatan, status: x.status, waktu: x.dibuat_at }; }) }; } };
/* Pendaftar yang belum membuka email verifikasi: admin bisa mengirim tautannya sendiri atau mengaktifkan */
function belumVerif_(P) { return P.cari('Tenant', function (t) { return t.status === 'BARU'; }).slice(-40).reverse().map(function (t) { var o = pemilikToko_(t.id) || {}; return { id: t.id, nama: t.nama_usaha, jenis: JENIS_USAHA[t.jenis_usaha], pemilik: o.nama || '', email: o.email || '', no_wa: t.no_wa, waktu: t.dibuat_at, surat: o.email ? statusEmail_(o.email, 'VERIFIKASI') : null }; }); }
function pendaftar_(id) { var t = pusat_().wajib('Tenant', id, 'Pendaftar'), o = pemilikToko_(id); if (t.status !== 'BARU' || !o) throw galat_('ISIAN', 'Pendaftar ini sudah aktif.'); return { t: t, u: o }; }
A['apm.verifTautan'] = { platform: true, tulis: true, fn: function (c, p) { var x = pendaftar_(p.id); auditP_(c, 'BUAT', 'Tautan verifikasi', x.t.id, x.u.email); return { tautan: urlApp_('verifikasi/' + kodeSekali_('VERIFIKASI', x.u.id, 1440)), nama: x.u.nama, toko: x.t.nama_usaha, no_wa: x.t.no_wa }; } };
A['apm.verifAktifkan'] = { platform: true, tulis: true, fn: function (c, p) { var x = pendaftar_(p.id), P = pusat_(); P.ubah('Pengguna', x.u.id, { status: 'AKTIF', verifikasi_at: kini_() }); siapkanToko_(x.t); auditP_(c, 'AKTIF', 'Pendaftar', x.t.id, 'Diaktifkan tanpa email: ' + x.u.email); return { ok: 1, no_wa: x.t.no_wa, nama: x.u.nama, toko: x.t.nama_usaha, masuk: urlApp_('masuk') }; } };
/* Tes email dikirim langsung, jadi pesan kesalahan dari Google terlihat apa adanya */
A['apm.tesEmail'] = { platform: true, tulis: true, tanpaKunci: true, fn: function (c) {
  var ke = pengaturan_('EMAIL_APM') || c.email, r = { ke: ke, sisa: sisaEmail_(pusat_()) };
  try { var h = kirimEmail_({ ke: ke, judul: 'Tes email ' + APP_NAMA, isi: 'Kalau Anda membaca ini, email verifikasi untuk pendaftar juga bisa terkirim.' }, true); r.lewat = h.lewat; if (!h.ok) throw new Error(h.r); r.ok = 1; } catch (e) { r.ok = 0; r.alasan = artiGalat_(teks_(e.message, 300)); r.asli = teks_(e.message, 300); }
  return r;
} };
A['apm.pesanUlang'] = { platform: true, tulis: true, tanpaKunci: true, fn: function () {
  var b = new Date(Date.now() - 2 * 86400000).toISOString(); kunci_(function () { var P = pusat_(); P.cari('Antrean_Pesan', function (a) { return a.dibuat_at > b && (a.status === 'GAGAL' || a.status === 'ANTRE'); }).forEach(function (a) { P.ubah('Antrean_Pesan', a.id, { status: 'ANTRE', percobaan: 0, kirim_setelah: kini_() }); }); });
  return { terkirim: kurasPesan_(20, true) };
} };
A['apm.pasangJadwal'] = { platform: true, tulis: true, tanpaKunci: true, fn: function () { pasangPemicu(); setProp_('PEMICU_AKHIR', prop_('PEMICU_AKHIR') || ''); return { ok: 1 }; } };
function jadwalAktif_() { try { return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'pemicuBerkala'; }) ? 1 : 0; } catch (e) { return -1; } }
A['apm.kapasitasSimpan'] = { platform: true, tulis: true, fn: function (c, p) { var P = pusat_(); P.simpan('Pengaturan_Platform', 'BATAS_TOKO', { nilai: String(angka_(p.batas, 0, 1000)) }); P.simpan('Pengaturan_Platform', 'PENDAFTARAN', { nilai: p.buka ? '1' : '0' }); auditP_(c, 'UBAH', 'Batas toko', '', p.batas + ', pendaftaran ' + (p.buka ? 'dibuka' : 'ditutup')); return { ok: 1 }; } };
A['apm.beriTempat'] = { platform: true, tulis: true, fn: function (c, p) { var P = pusat_(), k = kapasitas_(); if (k.terpakai >= k.batas) throw galat_('PENUH', 'Tempat masih penuh. Naikkan batas dulu.'); var x = P.wajib('Daftar_Tunggu', p.id, 'Pendaftar'); P.ubah('Daftar_Tunggu', x.id, { status: 'DIUNDANG' }); pesanApm_('TEMPAT', { email: x.email, no_wa: x.no_wa }, { toko: x.nama_usaha, tautan: urlApp_('daftar') }); return { ok: 1 }; } };
A['apm.prospekStatus'] = { platform: true, tulis: true, fn: function (c, p) { pusat_().ubah('Prospek', p.id, { status: p.status === 'SELESAI' ? 'SELESAI' : 'DIHUBUNGI' }); return { ok: 1 }; } };
A['apm.paket'] = { platform: true, fn: function () { return { paket: daftarPaket_(pusat_()), fitur: FITUR, batas: BATAS }; } };
/* Perubahan paket selalu menjadi versi baru: masa aktif yang sudah dibayar tetap memakai versi lamanya */
A['apm.paketSimpan'] = { platform: true, tulis: true, fn: function (c, p) { var P = pusat_(), k = P.wajib('Paket', p.id, 'Paket'), v = P.semua('Paket_Fitur').reduce(function (a, x) { return x.paket_id === k.id ? Math.max(a, x.versi) : a; }, 0) + 1; P.ubah('Paket', k.id, { harga_bulanan: Math.round(angka_(p.bulanan, 0, 1e9)), harga_tahunan: Math.round(angka_(p.tahunan, 0, 1e10)), status_jual: ['DIJUAL', 'SEGERA', 'SEMBUNYI'].indexOf(p.status_jual) > -1 ? p.status_jual : k.status_jual, keterangan: teks_(p.keterangan, 120), versi: v, berlaku_sejak: kini_() }); tulisFitur_(P, k.id, v, p.batas || {}, p.fitur || {}); if (k.id === 'FREE') P.cari('Langganan', function (l) { return l.paket_id === 'FREE'; }).forEach(function (l) { P.ubah('Langganan', l.id, { versi_paket: v }); }); auditP_(c, 'UBAH', 'Paket', '', k.nama + ' versi ' + v); return { versi: v }; } };
function tulisFitur_(P, id, v, b, f) { Object.keys(BATAS).forEach(function (k) { P.tambah('Paket_Fitur', { paket_id: id, versi: v, kunci_fitur: k, aktif: 1, batas: Math.round(angka_(b[k], 0, 1e7)) }); }); Object.keys(FITUR).forEach(function (k) { P.tambah('Paket_Fitur', { paket_id: id, versi: v, kunci_fitur: k, aktif: f[k] ? 1 : 0, batas: 0 }); }); }
A['apm.tagihan'] = { platform: true, fn: function () { var P = pusat_(); return P.cari('Tagihan', function (t) { return t.status !== 'BATAL'; }).slice(-200).reverse().map(function (t) { var n = P.ambil('Tenant', t.tenant_id); return Object.assign(tagihanRingkas_(t), { toko: n ? n.nama_usaha : '-', paket: P.ambil('Paket', t.paket_id).nama, bukti: t.bukti_file_id ? 1 : 0, bukti_at: t.bukti_at }); }); } };
A['apm.bukti'] = { platform: true, fn: function (c, p) { var t = pusat_().wajib('Tagihan', p.id, 'Tagihan'); return { data: t.bukti_file_id ? bacaBerkas_(t.bukti_file_id, prop_('FOLDER_BUKTI')) : '' }; } };
A['apm.tagihanSetujui'] = { platform: true, tulis: true, fn: function (c, p) { var t = pusat_().wajib('Tagihan', p.id, 'Tagihan'); if (t.status === 'LUNAS') return { ulang: true }; if (t.status !== 'MENUNGGU') throw galat_('ISIAN', 'Tagihan ini tidak sedang menunggu pemeriksaan.'); return { sampai: setujuiTagihan_(c, t, p.catatan) }; } };
A['apm.tagihanTolak'] = { platform: true, tulis: true, fn: function (c, p) { wajib_(p, { catatan: 'Alasan' }); var P = pusat_(), t = P.wajib('Tagihan', p.id, 'Tagihan'); if (t.status !== 'MENUNGGU') throw galat_('ISIAN', 'Tagihan ini tidak sedang menunggu pemeriksaan.'); P.ubah('Tagihan', t.id, { status: 'DITOLAK', catatan: teks_(p.catatan, 200) }); pesanApm_('TOLAK', pemilikToko_(t.tenant_id), { nomor: t.nomor, catatan: p.catatan, tautan: urlApp_('langganan') }, t.tenant_id); auditP_(c, 'TOLAK', 'Tagihan', t.tenant_id, t.nomor + ': ' + p.catatan); return { ok: 1 }; } };
A['apm.tiket'] = { platform: true, fn: function () { var P = pusat_(), u = { KRITIS: 0, TINGGI: 1, BIASA: 2 }; return P.semua('Tiket').slice(-150).reverse().sort(function (a, b) { return (a.status === 'SELESAI') - (b.status === 'SELESAI') || (u[a.tingkat] - u[b.tingkat]); }).map(function (t) { var n = P.ambil('Tenant', t.tenant_id) || {}, d = dasarToko_(P, n), z = P.cari('Izin_Dukungan', function (x) { return x.tenant_id === t.tenant_id; }).pop(); return { id: t.id, nomor: t.nomor, toko: n.nama_usaha, tid: n.id, paket: d.paket.nama, kategori: t.kategori, tingkat: t.tingkat, judul: t.judul, status: t.status, waktu: t.diperbarui_at, izin: z ? (z.status === 'DISETUJUI' && z.berakhir_at < kini_() ? 'BERAKHIR' : z.status) : '', pesan: P.cari('Pesan_Tiket', function (m) { return m.tiket_id === t.id; }).map(function (m) { return { dari: m.dari, nama: m.nama, isi: m.isi, waktu: m.waktu }; }) }; }); } };
A['apm.tiketBalas'] = { platform: true, tulis: true, fn: function (c, p) { var P = pusat_(), t = P.wajib('Tiket', p.id, 'Tiket'); if (p.isi) { P.tambah('Pesan_Tiket', { tiket_id: t.id, dari: 'APM', nama: 'Tim APM', isi: teks_(p.isi, 2000), waktu: kini_() }); pesanApm_('TIKET', pemilikToko_(t.tenant_id), { nomor: t.nomor, isi: teks_(p.isi, 600), tautan: urlApp_('bantuan') }, t.tenant_id); } P.ubah('Tiket', t.id, { status: p.selesai ? 'SELESAI' : 'DIBALAS', diperbarui_at: kini_() }); return { ok: 1 }; } };
A['apm.kesehatan'] = { platform: true, fn: function () {
  var P = pusat_(), bk = P.semua('Catatan_Backup'), hr = {}, akhir = bk.length ? bk[bk.length - 1].dibuat_at.slice(0, 10) : '', tk = {}, q = P.semua('Antrean_Pesan'), hari = kini_().slice(0, 10), bl = tglLokal_(kini_(), 8).slice(0, 7); P.semua('Tenant').forEach(function (t) { tk[t.id] = t.nama_usaha; }); var bh = bk.filter(function (b) { return b.dibuat_at.slice(0, 10) === akhir; }), gagal = bh.filter(function (b) { return b.status !== 'BERHASIL' && !bh.some(function (x) { return x.tenant_id === b.tenant_id && x.status === 'BERHASIL'; }); });
  return { backup: { waktu: bh.length ? bh[bh.length - 1].dibuat_at : '', berhasil: bh.filter(function (b) { return b.status === 'BERHASIL'; }).length, gagal: gagal.map(function (b) { return { nama: b.nama, pesan: b.pesan }; }), basi: !bh.length || new Date(bh[bh.length - 1].dibuat_at) < Date.now() - 36 * 3600000 }, email: { kirim: q.filter(function (a) { return a.kanal === 'EMAIL' && a.dikirim_at.slice(0, 10) === hari; }).length, sisa: sisaEmail_(P), lewat: (emailDomain_() || { dari: 'Gmail' }).dari, catatan: (q.filter(function (a) { return a.kanal === 'EMAIL' && a.status === 'TERKIRIM'; }).pop() || { respon: '' }).respon, antre: q.filter(function (a) { return a.status === 'ANTRE'; }).length, gagal: q.filter(function (a) { return a.status === 'GAGAL'; }).length, jadwal: jadwalAktif_(), jadwal_akhir: prop_('PEMICU_AKHIR'), macet: q.filter(function (a) { return a.status === 'GAGAL' || a.status === 'ANTRE' || a.status === 'PROSES'; }).slice(-12).reverse().map(function (a) { return { kanal: a.kanal, ke: a.tujuan, judul: a.subjek || a.kejadian, status: a.status, respon: artiGalat_(a.respon), waktu: a.dibuat_at }; }) }, app_url: prop_('APP_URL') || urlApp_(''), file: P.cari('Kuota_Ringkas', function (k) { return k.periode === bl; }).sort(function (a, b) { return b.jumlah_sel - a.jumlah_sel; }).slice(0, 8).map(function (k) { return { toko: tk[k.tenant_id], sel: k.jumlah_sel }; }), galat: P.semua('Catatan_Galat').slice(-20).reverse().map(function (g) { return { aksi: g.aksi, pesan: g.pesan, waktu: g.waktu }; }), audit: P.semua('Audit_Platform').slice(-25).reverse().map(function (a) { return { w: a.waktu, r: a.aksi + ' ' + a.objek + (a.tenant_id ? ' · ' + (tk[a.tenant_id] || '') : '') + (a.ringkasan ? ': ' + a.ringkasan : '') }; }), malam: prop_('MALAM_SELESAI') };
} };
A['apm.backupSekarang'] = { platform: true, tulis: true, tanpaKunci: true, fn: function () { setProp_('MALAM_IDX', '0'); jadwalLanjut_(); return { ok: 1 }; } };
A['apm.atur'] = { platform: true, fn: function () { var o = {}; ['WA_APM', 'EMAIL_APM', 'REKENING', 'QRIS_TEKS'].forEach(function (k) { o[k] = pengaturan_(k); }); o.qris = pengaturan_('QRIS_GAMBAR') ? 1 : 0; o.token = samarkan_(prop_('WA_APM_TOKEN')); o.app_url = prop_('APP_URL'); o.email_dari = prop_('EMAIL_DARI'); o.resend = samarkan_(prop_('RESEND_KEY')); return o; } };
/* Email dari domain sendiri. Kunci hanya disimpan di Script Properties dan tidak pernah dikirim balik utuh. */
A['apm.emailSimpan'] = { platform: true, tulis: true, fn: function (c, p) {
  if (p.hapus) { delProp_('RESEND_KEY'); delProp_('EMAIL_DARI'); auditP_(c, 'UBAH', 'Pengirim email', '', 'Kembali ke Gmail'); return { ok: 1 }; }
  var d = String(p.email_dari || '').trim().toLowerCase(), k = String(p.resend_key || '').trim(); if (!emailSah_(d) || /@(gmail|yahoo|outlook|hotmail)\./.test(d)) throw galat_('ISIAN', 'Alamat pengirim harus memakai domain sendiri.', { email_dari: 'Contoh: halo@apmdigital.ai.id' });
  if (k && !/^re_[\w-]{8,}$/.test(k)) throw galat_('ISIAN', 'API Key Resend belum benar.', { resend_key: 'Diawali re_ dan disalin utuh' }); if (!k && !prop_('RESEND_KEY')) throw galat_('ISIAN', 'API Key Resend wajib diisi.', { resend_key: 'Wajib diisi' });
  setProp_('EMAIL_DARI', d); if (k) setProp_('RESEND_KEY', k); auditP_(c, 'UBAH', 'Pengirim email', '', d); return { ok: 1 };
} };
A['apm.aturSimpan'] = { platform: true, tulis: true, fn: function (c, p) {
  var P = pusat_(); ['EMAIL_APM', 'REKENING', 'QRIS_TEKS'].forEach(function (k) { if (p[k] !== undefined) P.simpan('Pengaturan_Platform', k, { nilai: teks_(p[k], 300) }); }); if (p.WA_APM !== undefined) P.simpan('Pengaturan_Platform', 'WA_APM', { nilai: hp_(p.WA_APM) }); if (p.app_url) { if (!/^https:\/\/[^\s]+$/.test(p.app_url)) throw galat_('ISIAN', 'Alamat aplikasi harus diawali https://', { app_url: 'Contoh: https://multi-pos.apmdigital.ai.id/app.html' }); setProp_('APP_URL', p.app_url); }
  if (p.token === '__HAPUS__') delProp_('WA_APM_TOKEN'); else if (p.token) setProp_('WA_APM_TOKEN', teks_(p.token, 80)); if (p.qris_data) { var m = /^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+/=]+)$/.exec(p.qris_data); if (!m) throw galat_('ISIAN', 'Gambar QRIS harus JPG atau PNG.'); P.simpan('Pengaturan_Platform', 'QRIS_GAMBAR', { nilai: DriveApp.getFolderById(prop_('FOLDER_BUKTI')).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'QRIS APM')).getId() }); } auditP_(c, 'UBAH', 'Pengaturan platform', '', ''); return { ok: 1 };
} };

/* Tugas.gs */
/* ============================================================================
 * Tugas.gs — Pekerjaan otomatis: antrean pesan, backup malam, pemeriksaan stok, pengingat langganan.
 * ========================================================================== */
function pemicuBerkala() { try { setProp_('PEMICU_AKHIR', kini_()); kurasPesan_(25, true); } catch (e) { console.error('antrean: ' + e.message); } }
function jadwalLanjut_() { ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'lanjutMalam') ScriptApp.deleteTrigger(t); }); ScriptApp.newTrigger('lanjutMalam').timeBased().after(60000).create(); }
function tugasMalam() { setProp_('MALAM_IDX', '0'); lanjutMalam(); }
function lanjutMalam() {
  var mulai = Date.now(), i = +prop_('MALAM_IDX', '0'), P = pusat_(), t = P.cari('Tenant', function (x) { return x.file_id; }), f = folderBackup_();
  if (i === 0) { try { ingatkan_(); } catch (e) { console.error(e.message); } catatBackup_('', 'File Pusat', prop_('PUSAT_ID'), f); }
  for (; i < t.length; i++) { if (Date.now() - mulai > 270000) { setProp_('MALAM_IDX', i); jadwalLanjut_(); return; } malamToko_(t[i], f); }
  setProp_('MALAM_IDX', '0'); setProp_('MALAM_SELESAI', kini_()); bersihBackup_();
}
function folderBackup_() { var n = tglLokal_(kini_(), 8), r = DriveApp.getFolderById(prop_('FOLDER_BACKUP')), it = r.getFoldersByName(n); return it.hasNext() ? it.next() : r.createFolder(n); }
function catatBackup_(tid, nama, id, f, baris) { var o = { tenant_id: tid, nama: nama, jumlah_baris: baris || 0, dibuat_at: kini_() }; try { o.file_backup_id = DriveApp.getFileById(id).makeCopy(nama + ' ' + tglLokal_(kini_(), 8), f).getId(); o.status = 'BERHASIL'; } catch (e) { o.status = 'GAGAL'; o.pesan = teks_(e.message, 200); } kunci_(function () { pusat_().tambah('Catatan_Backup', o); if (o.status === 'GAGAL') pesanAdmin_('Backup gagal', nama + ': ' + o.pesan); }); }
function malamToko_(t, f) {
  try {
    var db = berkas_(t.file_id, 'T'), n = kunci_(function () { return pulihkanTulis_(berkas_(t.file_id, 'T'), true); }); db = berkas_(t.file_id, 'T'); var s = cekStok_(db), sel = 0, br = 0; Object.keys(SKEMA_TOKO).forEach(function (x) { var d = db.muat(x), k = d.awal + d.rows.length; br += k; sel += (k + 1) * d.kol.length; });
    var z = ZONA[t.zona_waktu] || 8, bl = tglLokal_(kini_(), z).slice(0, 7), k = db.ambil('Kuota', bl) || {}, pr = db.cari('Produk', function (x) { return x.status === 'AKTIF'; }).length, lp = +profil_(db).lampiran_byte;
    kunci_(function () { var P = pusat_(); P.simpan('Kuota_Ringkas', t.id + '_' + bl, { tenant_id: t.id, periode: bl, penjualan: k.penjualan || 0, wo: k.wo || 0, produk: pr, lampiran_byte: lp, jumlah_sel: sel, dihitung_at: kini_() }); if (s.length) { P.tambah('Catatan_Galat', { aksi: 'cek stok', pesan: t.kode + ': ' + s.length + ' produk berselisih dengan mutasinya', jumlah: s.length, waktu: kini_() }); pesanAdmin_('Selisih stok ' + t.kode, s.slice(0, 5).map(function (x) { return x.nama + ' saldo ' + x.saldo + ', mutasi ' + x.mutasi; }).join('\n')); } if (sel > 3000000) pesanAdmin_('File toko mulai penuh', t.nama_usaha + ' berisi ' + sel + ' sel. Rencanakan pindah database.'); if (n) P.tambah('Catatan_Galat', { aksi: 'pulihkan', pesan: t.kode + ': ' + n + ' penjualan dilengkapi otomatis', jumlah: n, waktu: kini_() }); });
    catatBackup_(t.id, 'Data ' + t.kode, t.file_id, f, br);
  } catch (e) { kunci_(function () { pusat_().tambah('Catatan_Backup', { tenant_id: t.id, nama: 'Data ' + t.kode, status: 'GAGAL', pesan: teks_(e.message, 200), dibuat_at: kini_() }); }); }
}
/* Saldo stok harus sama dengan sisa pada mutasi terakhirnya. Selisih dilaporkan, tidak diperbaiki diam-diam. */
function cekStok_(db) { var a = {}; db.semua('Mutasi_Stok').forEach(function (m) { a[m.produk_id] = m.sisa; }); return db.cari('Produk', function (p) { return p.jenis === 'BARANG' && a[p.id] !== undefined && a[p.id] !== p.stok; }).map(function (p) { return { nama: p.nama, saldo: p.stok, mutasi: a[p.id] }; }); }
function bersihBackup_() { var batas = tambahHari_(tglLokal_(kini_(), 8), -14), it = DriveApp.getFolderById(prop_('FOLDER_BACKUP')).getFolders(); while (it.hasNext()) { var f = it.next(); if (/^\d{4}-\d\d-\d\d$/.test(f.getName()) && f.getName() < batas) f.setTrashed(true); } }
function ingatkan_() {
  kunci_(function () { var P = pusat_(), sdh = {}; P.semua('Ingat_Kirim').forEach(function (x) { sdh[x.kunci] = 1; }); P.semua('Langganan').forEach(function (l) { if (l.paket_id === 'FREE' || !l.berakhir_at || l.berhenti) return; var h = Math.ceil((new Date(l.berakhir_at) - Date.now()) / 86400000), k = l.tenant_id + '|' + l.berakhir_at + '|H' + h; if ([7, 3, 1].indexOf(h) < 0 || sdh[k]) return; var t = P.ambil('Tenant', l.tenant_id); if (P.cari('Tagihan', function (g) { return g.tenant_id === t.id && g.status === 'MENUNGGU'; }).length) return; pesanApm_('INGAT', pemilikToko_(t.id), { paket: P.ambil('Paket', l.paket_id).nama, hari: h, toko: t.nama_usaha, sampai: tglIndo_(l.berakhir_at), tautan: urlApp_('langganan') }, t.id); P.tambah('Ingat_Kirim', { kunci: k, waktu: kini_() }); });
    var lama = new Date(Date.now() - 90 * 86400000).toISOString(); P.cari('Tenant', function (t) { return t.status === 'AKTIF' && t.paket_id === 'FREE' && t.terakhir_aktif_at < lama; }).forEach(function (t) { P.ubah('Tenant', t.id, { status: 'ARSIP' }); auditP_({ uid: 'SISTEM' }, 'ARSIP', 'Toko', t.id, 'Tidak aktif 90 hari'); }); });
}

/* Migrasi.gs */
/* ============================================================================
 * Migrasi.gs — Naik versi skema & pindah data dari spreadsheet lama (mis. BengkelPro).
 * Spreadsheet lama hanya dibaca. Aman diulang: data yang sudah ada dilewati.
 * ========================================================================== */
/* Jalankan sekali setelah memasang versi baru: menambah tab/kolom yang belum ada di semua file. */
function perbaruiSkema() {
  var n = 0, cek = function (id, jenis) { var ss = SpreadsheetApp.openById(id); Object.keys(jenis === 'P' ? SKEMA_PUSAT : SKEMA_TOKO).forEach(function (t) { var kol = skemaTab_(jenis, t).map(function (k) { return k.n; }), sh = ss.getSheetByName(t); if (!sh) { buatTab_(ss, jenis, t); n++; return; } var ada = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String); ada.forEach(function (h, i) { if (h && kol[i] !== h) throw new Error('Urutan kolom tab ' + t + ' berbeda di kolom ' + (i + 1) + '. Kolom baru harus ditambahkan di akhir skema.'); }); if (ada.length < kol.length) { sh.getRange(1, ada.length + 1, 1, kol.length - ada.length).setValues([kol.slice(ada.length)]); n++; } }); };
  cek(prop_('PUSAT_ID'), 'P'); cek(prop_('TEMPLATE_ID'), 'T'); pusat_().semua('Tenant').forEach(function (t) { if (t.file_id) cek(t.file_id, 'T'); }); bersihkanCache(); Logger.log('Skema siap. Perubahan: ' + n);
}
var SINONIM = {
  produk: { nama: 'nama namaproduk namabarang namasparepart produk barang item', sku: 'sku kode kodeproduk kodebarang', barcode: 'barcode', kategori: 'kategori jenisbarang', satuan: 'satuan unit', harga_jual: 'hargajual harga hargasatuan', harga_modal: 'hargamodal hargabeli hpp modal', stok: 'stok stock jumlahstok sisa', jenis: 'jenis tipe' },
  pelanggan: { nama: 'nama namapelanggan pelanggan customer namacustomer', no_wa: 'nowa wa nohp hp telepon telp whatsapp nomorwa', email: 'email', alamat: 'alamat', no_polisi: 'nopol nopolisi platnomor plat nomorpolisi', model: 'kendaraan model tipemotor motor tipekendaraan', merek: 'merek merk', tahun: 'tahun' }
};
function petaKolom_(kepala, jenis) { var m = {}, s = SINONIM[jenis]; kepala.forEach(function (h, i) { var k = String(h).toLowerCase().replace(/[^a-z]/g, ''); Object.keys(s).forEach(function (f) { if (m[f] === undefined && s[f].split(' ').indexOf(k) > -1) m[f] = i; }); }); return m; }
A['apm.migrasi'] = { platform: true, tulis: true, fn: function (c, p) {
  if (!punyaIzin_(p.id)) throw galat_('TOLAK', 'Pemilik toko belum memberi izin.'); var jenis = p.jenis === 'pelanggan' ? 'pelanggan' : 'produk', P = pusat_(), t = P.wajib('Tenant', p.id, 'Toko'), idm = /\/d\/([\w-]{20,})/.exec(p.sumber || ''), sid = idm ? idm[1] : teks_(p.sumber, 80), ss; if (sid === prop_('PUSAT_ID') || sid === t.file_id) throw galat_('ISIAN', 'Masukkan spreadsheet lama, bukan file aplikasi ini.'); try { ss = SpreadsheetApp.openById(sid); } catch (e) { throw galat_('ISIAN', 'Spreadsheet lama tidak bisa dibuka. Bagikan dulu ke akun Google backend.'); }
  var sh = p.tab ? ss.getSheetByName(p.tab) : null; if (!sh) return { tab: ss.getSheets().map(function (s) { return { nama: s.getName(), baris: Math.max(0, s.getLastRow() - 1) }; }) };
  var v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), Math.max(1, sh.getLastColumn())).getValues(), m = petaKolom_(v[0], jenis); if (m.nama === undefined) throw galat_('ISIAN', 'Kolom nama tidak ditemukan di tab ' + p.tab + '.'); var brs = v.slice(1).filter(function (r) { return String(r[m.nama]).trim(); }).map(function (r) { var o = {}; Object.keys(m).forEach(function (f) { o[f] = r[m[f]]; }); return o; });
  var kx = Object.assign({ uid: c.uid, nama: c.nama, oleh: 'Migrasi APM', peran: ['PEMILIK'], izin: {}, db: berkas_(t.file_id, 'T') }, dasarToko_(P, t)); kx.fitur = Object.assign({}, kx.fitur, { bengkel: 1 }); var db = kx.db, r = { jumlah: brs.length, kolom: Object.keys(m), baru: 0, lewat: 0, contoh: brs.slice(0, 3) };
  if (jenis === 'produk') { var ada = {}; db.semua('Produk').forEach(function (x) { ada[x.nama.toLowerCase()] = 1; if (x.sku) ada['#' + x.sku.toLowerCase()] = 1; }); var baru = brs.filter(function (b) { var k = String(b.nama).trim().toLowerCase(), s = b.sku ? '#' + String(b.sku).trim().toLowerCase() : ''; if (ada[k] || (s && ada[s])) { r.lewat++; return false; } ada[k] = 1; if (s) ada[s] = 1; return true; }); r.baru = baru.length; if (p.tulis) { r.hasil = A['produk.impor'].fn(kx, { baris: baru }); } }
  else { var wa = {}, nm = {}, np = {}; db.semua('Pelanggan').forEach(function (x) { if (x.no_wa) wa[x.no_wa] = x.id; nm[x.nama.toLowerCase()] = x.id; }); db.semua('Kendaraan').forEach(function (x) { if (x.no_polisi) np[x.no_polisi] = 1; }); brs.forEach(function (b) { var h = hp_(b.no_wa), k = String(b.nama).trim().toLowerCase(), id = (hpSah_(h) && wa[h]) || (!hpSah_(h) && nm[k]); if (id) r.lewat++; else { r.baru++; id = uid_(); if (p.tulis) db.tambah('Pelanggan', { id: id, nama: teks_(b.nama, 80), no_wa: hpSah_(h) ? h : '', email: teks_(b.email, 80), alamat: teks_(b.alamat, 200), tag: 'Impor', tolak_pesan: 0, status: 'AKTIF', dibuat_at: kini_() }); if (hpSah_(h)) wa[h] = id; nm[k] = id; } var pl = nopol_(b.no_polisi); if (pl && !np[pl]) { np[pl] = 1; r.kendaraan = (r.kendaraan || 0) + 1; if (p.tulis) db.tambah('Kendaraan', { pelanggan_id: id, jenis: 'MOTOR', merek: teks_(b.merek, 40), model: teks_(b.model, 60) || '-', tahun: teks_(b.tahun, 4), no_polisi: pl, bahan_bakar: 'Bensin', odometer: 0, status: 'AKTIF' }); } }); }
  if (p.tulis) auditP_(c, 'MIGRASI', jenis, t.id, r.baru + ' data dari ' + p.tab); return r;
} };
/* ---------- Pemulihan satu toko dari backup (dua langkah: siapkan, periksa, baru pakai) ---------- */
function siapkanPemulihan(kode, tanggal) { var t = pusat_().cari('Tenant', function (x) { return x.kode === kode; })[0]; if (!t) throw new Error('Kode toko tidak ditemukan.'); var b = pusat_().cari('Catatan_Backup', function (x) { return x.tenant_id === t.id && x.status === 'BERHASIL' && (!tanggal || tglLokal_(x.dibuat_at, 8) === tanggal); }).pop(); if (!b) throw new Error('Backup tanggal itu tidak ada.'); var f = DriveApp.getFileById(b.file_backup_id).makeCopy('PEMULIHAN ' + t.kode + ' ' + b.dibuat_at.slice(0, 10), DriveApp.getFolderById(t.folder_id)), l = berkas_(t.file_id, 'T'), p = berkas_(f.getId(), 'T'), h = ['Produk', 'Penjualan', 'Pelanggan', 'Work_Order'].map(function (x) { return x + ': sekarang ' + (l.muat(x).awal + l.muat(x).rows.length) + ', backup ' + (p.muat(x).awal + p.muat(x).rows.length); }); Logger.log('File pemulihan: ' + f.getId() + '\n' + h.join('\n') + '\nPeriksa isinya. Bila benar, jalankan pakaiPemulihan("' + kode + '", "' + f.getId() + '")'); return { id: f.getId(), banding: h }; }
function pakaiPemulihan(kode, fileId) { kunci_(function () { var P = pusat_(), t = P.cari('Tenant', function (x) { return x.kode === kode; })[0]; auditP_({ uid: 'EDITOR' }, 'PULIH', 'File toko', t.id, 'File lama ' + t.file_id); P.ubah('Tenant', t.id, { file_id: fileId }); }); Logger.log('Toko ' + kode + ' sekarang memakai file pemulihan. File lama tidak dihapus.'); }

/* Setup.gs */
/* ============================================================================
 * Setup.gs — Dijalankan dari editor Apps Script. Aman diulang: tidak menimpa yang sudah ada.
 *   1) setupAppEnvironment  → membuat folder, File Pusat, template toko, akun Super Admin, pemicu
 *   2) resetSuperAdmin      → bila lupa sandi atau HP autentikator hilang
 * ========================================================================== */
function setupAppEnvironment() {
  var akar = prop_('FOLDER_AKAR') ? DriveApp.getFolderById(prop_('FOLDER_AKAR')) : DriveApp.createFolder(APP_NAMA); setProp_('FOLDER_AKAR', akar.getId());
  [['FOLDER_TOKO', 'Toko'], ['FOLDER_BUKTI', 'Bukti Bayar Langganan'], ['FOLDER_BACKUP', 'Backup']].forEach(function (x) { if (!prop_(x[0])) setProp_(x[0], akar.createFolder(x[1]).getId()); });
  if (!prop_('PUSAT_ID')) { var ss = SpreadsheetApp.create('File Pusat ' + APP_NAMA), s0 = ss.getSheets()[0]; Object.keys(SKEMA_PUSAT).forEach(function (t) { buatTab_(ss, 'P', t); }); ss.deleteSheet(s0); DriveApp.getFileById(ss.getId()).moveTo(akar); setProp_('PUSAT_ID', ss.getId()); }
  if (!prop_('TEMPLATE_ID')) setProp_('TEMPLATE_ID', buatFileToko_('Template Toko (jangan dihapus)', akar)); ['SESSION_SECRET', 'PEPPER', 'QR_SECRET'].forEach(rahasia_); var email = Session.getEffectiveUser().getEmail(), sandi = '';
  kunci_(function () {
    var P = pusat_(); if (!P.semua('Paket').length) PAKET_AWAL.forEach(function (x, i) { P.tambah('Paket', { id: x.id, nama: x.nama, harga_bulanan: x.b, harga_tahunan: x.t, status_jual: x.s, versi: 1, keterangan: x.ket, urutan: i + 1, berlaku_sejak: kini_() }); var f = {}; x.fitur.split(' ').forEach(function (k) { f[k] = 1; }); tulisFitur_(P, x.id, 1, x.batas, f); });
    [['BATAS_TOKO', '20'], ['PENDAFTARAN', '1'], ['WA_APM', '087793887453'], ['EMAIL_APM', email], ['REKENING', ''], ['QRIS_TEKS', ''], ['QRIS_GAMBAR', '']].forEach(function (x) { if (!P.ambil('Pengaturan_Platform', x[0])) P.tambah('Pengaturan_Platform', { id: x[0], nilai: x[1] }); });
    if (!P.cari('Pengguna', function (u) { return u.platform === 1; }).length) { sandi = acak_(10) + '7a'; P.tambah('Pengguna', Object.assign({ email: email.toLowerCase(), nama: 'Super Admin', no_wa: '', versi_sesi: 1, platform: 1, status: 'AKTIF', verifikasi_at: kini_(), mode_tampilan: 'otomatis', dibuat_at: kini_() }, sandiBaru_(sandi))); }
  });
  pasangPemicu(); Logger.log('SETUP SELESAI'); if (sandi) { Logger.log('Email Super Admin : ' + email); Logger.log('Kata sandi        : ' + sandi); Logger.log('Catat sekarang. Kata sandi ini hanya tampil sekali.'); } else Logger.log('Akun Super Admin sudah ada, tidak diubah.'); return sandi;
}
function pasangPemicu() { var ada = {}; ScriptApp.getProjectTriggers().forEach(function (t) { ada[t.getHandlerFunction()] = 1; }); if (!ada.pemicuBerkala) ScriptApp.newTrigger('pemicuBerkala').timeBased().everyMinutes(5).create(); if (!ada.tugasMalam) ScriptApp.newTrigger('tugasMalam').timeBased().atHour(2).everyDays(1).create(); }
function resetSuperAdmin() { var s = acak_(10) + '7a', u; kunci_(function () { var P = pusat_(); u = P.cari('Pengguna', function (x) { return x.platform === 1; })[0]; P.ubah('Pengguna', u.id, Object.assign(sandiBaru_(s), { versi_sesi: u.versi_sesi + 1, gagal_login: 0, kunci_sampai: '' })); }); delProp_('TOTP_' + u.id); delProp_('TOTPB_' + u.id); Logger.log('Email : ' + u.email + '\nKata sandi baru : ' + s + '\nKode autentikator akan diminta didaftarkan ulang saat masuk.'); return s; }
function gantiEmailSuperAdmin(email) { if (!emailSah_(email)) throw new Error('Tulis email di dalam kurung, contoh: gantiEmailSuperAdmin("nama@gmail.com")'); kunci_(function () { var P = pusat_(), u = P.cari('Pengguna', function (x) { return x.platform === 1; })[0]; P.ubah('Pengguna', u.id, { email: email.toLowerCase() }); }); Logger.log('Email Super Admin menjadi ' + email); }
function rotasiSesi() { setProp_('SESSION_SECRET', acak_(64)); Logger.log('Semua sesi diakhiri. Semua pengguna harus masuk lagi.'); }

return { doPost, doGet, setupAppEnvironment, gantiEmailSuperAdmin, pemicuBerkala, tugasMalam, totp_, reset: function () { _PROP = null; _PROP_UBAH = {}; _F = {}; _NQ = 0; _KINI = 0; _DALAM = false; } };
};
