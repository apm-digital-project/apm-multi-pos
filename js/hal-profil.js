/* hal-profil.js — Profil untuk semua peran, serta pemberitahuan dengan suara dan pop-up. */
'use strict';
const ava = (c) => { const s = S.boot.saya, d = s.foto && Gambar.m[s.foto]; return `<span class="in av ${c || ''}">${e(inisial(s.nama))}<img data-av alt=""${d ? ` src="${d}"` : ' hidden'}></span>`; };
const Foto = {
  async muat() {
    const id = S.boot && S.boot.saya.foto; if (!id) return;
    if (!Gambar.m[id]) { let d = await Gambar.lama(id); if (!d) { if (this._j === id) return; this._j = id; try { d = (await API.panggil('profil.gambar', {}, { diam: true })).gambar; } catch (x) { } this._j = ''; if (d) Gambar.taruh(id, d); } if (!d) return; Gambar.m[id] = d; }
    if (S.boot && S.boot.saya.foto === id) $$('img[data-av]').forEach(g => { g.src = Gambar.m[id]; g.hidden = false; });
  }
};

/* ---------- Profil ---------- */
const Profil = {
  peran() { const b = S.boot; return b.saya.platform ? 'Super Admin' : (b.peran || []).map(p => ({ PEMILIK: 'Pemilik', KASIR: 'Kasir', GUDANG: 'Gudang', MEKANIK: 'Mekanik' }[p] || p)).join(', '); },
  html() {
    const b = S.boot, s = b.saya; setTimeout(() => Foto.muat(), 0);
    return `<div class="r g2 sm1" style="align-items:start"><div class="jr b"><form class="k jr b" data-f-prf><h2>Data saya</h2><div class="br" style="gap:14px">${ava('bsr')}<div><b>${e(s.nama)}</b><br><small>${e(this.peran())}${b.toko ? ' di ' + e(b.toko.nama) : ''}</small></div></div><label class="ug" data-ug><span class="jr s tengah" style="justify-items:center">${ik('image-up')}<span>Ganti foto profil</span></span><input type="file" name="foto_data" accept="image/*" data-maks="360" aria-label="Ganti foto profil"></label>${s.foto ? '<button type="button" class="t x kc" data-a="pfhapus" style="padding:0">Hapus foto</button>' : ''}${UI.f('Nama', 'nama', s.nama, { maks: 80 })}${UI.f('Nomor WhatsApp', 'no_wa', s.no_wa, { t: 'tel' })}<button type="button" class="t" data-a="pfsimpan" style="justify-self:start">Simpan Profil</button></form>
<form class="k jr b" data-f-em><h2>Email untuk masuk</h2><p class="k2">Sekarang: <b>${e(s.email)}</b></p>${DEMO ? '<p class="k2">Ganti email tidak dijalankan di mode demo karena tidak ada email yang dikirim.</p>' : `${UI.f('Email baru', 'email', '', { t: 'email' })}${sandiF('Kata sandi Anda', 'sandi', 'current-password')}<button type="button" class="t s" data-a="pfemail" style="justify-self:start">Kirim Kode ke Email Baru</button>`}</form></div>
<div class="jr b">${Notif.kartu()}<form class="k jr b" data-f-sd><h2>Ganti kata sandi</h2>${sandiF('Kata sandi lama', 'lama', 'current-password')}${sandiF('Kata sandi baru', 'sandi', 'new-password')}<small>Perangkat lain akan keluar dari akun ini.</small><button type="button" class="t" data-a="pfsandi" style="justify-self:start">Ganti Kata Sandi</button></form></div></div>${b.toko && b.toko.banyak ? '<p style="margin-top:16px"><a class="t s" href="#/pilih">Ganti Toko</a></p>' : ''}`;
  },
  aksi: {
    async pfsimpan(t) { const f = t.closest('form'), o = UI.baca(f); await T('auth.ubahAkun', o); UI.toast('h', 'Profil tersimpan'); },
    async pfhapus() { const s = S.boot.saya; await T('auth.ubahAkun', { nama: s.nama, no_wa: s.no_wa, foto_hapus: 1 }); UI.toast('h', 'Foto dihapus'); },
    async pfsandi(t) { const f = t.closest('form'); await kirimSandi(UI.baca(f)); f.reset(); },
    async pfemail(t) {
      const f = t.closest('form'), o = UI.baca(f); let r;
      try { r = await API.panggil('auth.emailMinta', o); } catch (x) { return UI.galat(x, f); }
      const gagal = r.kirim && r.kirim.status === 'GAGAL';
      UI.form({ judul: 'Masukkan kode', sub: 'Dikirim ke ' + r.email, ya: 'Ganti Email', isi: `${gagal ? `<div class="kot y">${e(r.kirim.alasan || 'Email belum terkirim.')}</div>` : '<p class="k2">Periksa juga folder Spam. Kode berlaku 10 menit.</p>'}${UI.f('Kode 6 angka', 'kode', '', { maks: 6, x: ' inputmode="numeric" autocomplete="one-time-code"' })}`, kirim: async v => { await T('auth.emailSahkan', v); f.reset(); UI.toast('h', 'Email masuk sudah diganti'); } });
    },
    nuji() { Notif.bunyi(true); Notif.popup([{ j: 'Contoh pemberitahuan', i: 'Suara dan pop-up berfungsi di perangkat ini.', h: 'profil', g: 'bell' }]); },
    async nizin() { if (!('Notification' in window)) return UI.toast('y', 'Browser ini belum mendukung notifikasi. Di iPhone, pasang dulu aplikasinya ke layar utama.'); const p = await Notification.requestPermission(); Notif.setel({ hp: p === 'granted' }); if (p === 'granted') { UI.toast('h', 'Notifikasi perangkat aktif'); Notif.sistem({ k: 'uji', j: 'Notifikasi aktif', i: 'Pemberitahuan akan muncul seperti ini.', h: 'profil' }); } else UI.toast('y', 'Izin ditolak. Ubah lewat pengaturan situs di browser.'); Router.muatUlang(); }
  }
};
Hal.profil = { muat: () => [], judul: 'Profil Saya', sub: () => 'Data akun, kata sandi, dan pemberitahuan', umum: true, statis: true, gambar: () => Profil.html(), pasang: el => Profil.pasang(el), aksi: Profil.aksi };
Profil.pasang = el => {
  $$('form', el).forEach(f => f.addEventListener('submit', v => { v.preventDefault(); const b = $('[data-a^=pf]:not([data-a=pfhapus])', f); b && b.click(); }));
  el.addEventListener('change', v => { const i = v.target; if (i.dataset.nt) Notif.setel({ [i.dataset.nt]: i.checked }); });
};
/* Tab "Akun Saya" di Pengaturan memakai halaman yang sama */
Hal.pengaturan._akun = () => Profil.html();
Object.assign(Hal.pengaturan.aksi, Profil.aksi);
{ const asal = Hal.pengaturan.pasang; Hal.pengaturan.pasang = function (el, d, q) { asal.call(this, el, d, q); if (this.kini(q) === 'akun') Profil.pasang(el); }; }
MENU[MENU.length - 1][1].splice(1, 0, ['profil', 'Profil Saya', 'user-round', ['KASIR', 'GUDANG', 'MEKANIK']]);
MENUP[MENUP.length - 1][1].push(['profil', 'Profil Saya', 'user-round']);

/* ---------- Pemberitahuan ----------
 * Aplikasi menanyakan server berkala selama terbuka. Yang berbunyi hanya kejadian yang belum pernah terlihat di perangkat ini. */
const Notif = {
  item: [], jalan: false, mati: false, t: 0, ctx: null, aktifTerakhir: Date.now(),
  atur() { return Object.assign({ suara: true, popup: true, hp: false }, lokalS.a('apm_nt_atur', {})); },
  setel(x) { lokalS.s('apm_nt_atur', Object.assign(this.atur(), x)); },
  kunci() { const s = S.boot.saya; return 'apm_nt_' + s.id + '_' + ((S.boot.toko && S.boot.toko.nama) || 'apm'); },
  kartu() {
    const a = this.atur(), izin = 'Notification' in window ? Notification.permission : 'tidak', sk = (l, n, k) => `<label class="sk"><span>${l}<br><small>${k}</small></span><input type="checkbox" role="switch" data-nt="${n}"${a[n] ? ' checked' : ''}></label>`;
    return `<div class="k jr b"><div><h2>Pemberitahuan di perangkat ini</h2><p class="k2">Berlaku selama aplikasi terbuka, termasuk saat diperkecil. Diperiksa sekitar setiap 45 detik.</p></div>${sk('Suara', 'suara', 'Bunyi saat ada pemberitahuan baru')}${sk('Pop-up di layar', 'popup', 'Kartu muncul di atas halaman')}${izin === 'granted' ? sk('Notifikasi HP atau laptop', 'hp', 'Muncul di bar notifikasi saat aplikasi diperkecil') : `<button type="button" class="t s" data-a="nizin" style="justify-self:start">${ik('bell')}Aktifkan Notifikasi HP</button>${izin === 'denied' ? '<small>Izin sedang diblokir. Buka pengaturan situs di browser untuk mengizinkan.</small>' : ''}`}<button type="button" class="t s" data-a="nuji" style="justify-self:start">Tes Suara dan Pop-up</button></div>`;
  },
  siapSuara() { try { const A = window.AudioContext || window.webkitAudioContext; if (!A) return; if (!this.ctx) this.ctx = new A(); if (this.ctx.state === 'suspended') this.ctx.resume(); } catch (x) { } },
  bunyi(paksa) {
    if (!paksa && !this.atur().suara) return; this.siapSuara(); const c = this.ctx; if (!c) return;
    const main = () => { [[0, 880], [.16, 1175], [.32, 1568]].forEach(([d, hz]) => { const o = c.createOscillator(), g = c.createGain(), t = c.currentTime + d; o.type = 'sine'; o.frequency.value = hz; g.gain.setValueAtTime(.0001, t); g.gain.exponentialRampToValueAtTime(.32, t + .02); g.gain.exponentialRampToValueAtTime(.0001, t + .4); o.connect(g); g.connect(c.destination); o.start(t); o.stop(t + .45); }); this.terbunyi = (this.terbunyi || 0) + 1; };
    if (c.state === 'running') main(); else c.resume().then(main).catch(() => { });
  },
  popup(daftar) {
    let w = $('#ppn'); if (!w) { w = document.body.appendChild(Object.assign(document.createElement('div'), { id: 'ppn' })); w.setAttribute('aria-live', 'assertive'); }
    const tampil = daftar.length > 3 ? daftar.slice(-2).concat({ j: (daftar.length - 2) + ' pemberitahuan lainnya', i: 'Buka lonceng untuk melihat semuanya.', h: '', g: 'bell' }) : daftar;
    tampil.forEach(x => {
      const d = document.createElement('div'); d.className = 'pp'; d.setAttribute('role', 'alert');
      d.innerHTML = `<span class="ub p">${ik(x.g || 'bell')}</span><span class="tm"><b>${e(x.j)}</b><br><small>${e(x.i)}</small><span class="br" style="gap:8px;margin-top:10px">${x.h ? '<button class="t kc" data-b>Lihat</button>' : ''}<button class="t s kc" data-x>Tutup</button></span></span>`;
      const hilang = () => d.remove(); $('[data-x]', d).onclick = hilang; const l = $('[data-b]', d); if (l) l.onclick = () => { hilang(); Router.ke(x.h); };
      w.append(d); while (w.children.length > 3) w.firstChild.remove(); setTimeout(hilang, 15000);
    });
  },
  async sistem(x) {
    if (!('Notification' in window) || Notification.permission !== 'granted') return;
    const o = { body: x.i, tag: x.k, icon: 'img/logo-192.png', badge: 'img/logo-192.png', vibrate: [120, 60, 120], data: { url: location.href.split('#')[0] + '#/' + x.h } };
    try { const r = 'serviceWorker' in navigator && await navigator.serviceWorker.getRegistration(); if (r && r.showNotification) return await r.showNotification(x.j, o); const n = new Notification(x.j, o); n.onclick = () => { focus(); location.hash = '#/' + x.h; n.close(); }; } catch (y) { }
  },
  async cek() {
    if (this.jalan || this.mati || !S.token || !S.boot || !navigator.onLine) return; this.jalan = true; const tk = S.token;
    try {
      const r = await API.panggil('notif.cek', {}, { diam: true }); if (S.token !== tk || !S.boot) return;
      const k = this.kunci(), lihat = lokalS.a(k, null), baru = lihat ? r.item.filter(x => !lihat.includes(x.k)) : [];
      this.item = r.item; lokalS.s(k, [...new Set([...(lihat || []), ...r.item.map(x => x.k)])].slice(-300));
      this.angka(r);
      if (!baru.length) return;
      const a = this.atur(); this.bunyi(); if (navigator.vibrate && a.suara) try { navigator.vibrate([120, 60, 120]); } catch (x) { }
      if (a.popup) this.popup(baru); if (a.hp && document.hidden) baru.slice(-3).forEach(x => this.sistem(x));
      Data.habisTulis(); Router._sg();
    } catch (x) { if (x.kode === 'TIDAK_ADA') this.mati = true; } finally { this.jalan = false; }
  },
  /* Angka di lonceng dan menu ikut diperbarui tanpa memuat ulang */
  angka(r) {
    const b = S.boot, n = (h) => r.item.filter(x => x.h === h).length;
    const beda = b.platform ? (b.platform.tagihan !== n('tagihan') || b.platform.tiket !== n('tiket')) : r.lencana && JSON.stringify(b.lencana) !== JSON.stringify(r.lencana);
    if (!beda) return; if (b.platform) { b.platform.tagihan = n('tagihan'); b.platform.tiket = n('tiket'); } else b.lencana = r.lencana;
    lokalS.s('apm_boot', b); Kerangka.gambar(); const t = $('#hd [data-a=notif]'); if (t && Router.kini) Kerangka.kepala(Router.kini.h, Router.perlu().map(x => Data.lihat(x[0], x[1])), Router.kini.r);
  },
  putar(awal) {
    clearTimeout(this.t); const diam = Date.now() - this.aktifTerakhir > 6e5;
    this.t = setTimeout(async () => { await this.cek(); this.putar(); }, awal || (document.hidden ? 6e4 : diam ? 9e4 : 45e3));
  }
};
['pointerdown', 'keydown'].forEach(v => addEventListener(v, () => { Notif.aktifTerakhir = Date.now(); if (Notif.atur().suara) Notif.siapSuara(); }, { passive: true, capture: true }));
document.addEventListener('visibilitychange', () => { if (!document.hidden) Notif.putar(400); });
addEventListener('hashchange', () => { if (Notif.item.length === 0) Notif.putar(1500); });
if ('serviceWorker' in navigator) navigator.serviceWorker.addEventListener('message', v => { if (v.data && v.data.buka) location.hash = v.data.buka; });
Notif.putar(2500);
