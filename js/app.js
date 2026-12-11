/* =====================================================================
   SIMA TERPADU — js/app.js  (METODE PRO: frontend statis + Apps Script REST API)
   - Semua komunikasi lewat fetch POST ke GAS_URL (text/plain → tanpa CORS preflight)
   - Navigasi tanpa reload, halaman "hidup" (DOM disimpan)
   - SWR: tampilkan cache lokal seketika, segarkan di latar belakang
   - Optimistic UI + reqId idempoten untuk setiap aksi tulis
   ===================================================================== */
'use strict';
const CFG = Object.assign({ GAS_URL: '' }, window.SIMA_CONFIG || {}); // js/config.js hanya berisi GAS_URL
const APP_VER = '1.1.0';
const NS = 'sima:v1:';
const FRESH_MS = 60000;

// ---------------------------------------------------------------------
// 1. UTILITAS
// ---------------------------------------------------------------------
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => Array.from(el.querySelectorAll(s));
const esc = (s) => String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const debounce = (fn, ms = 260) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const BULAN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const thisMonth = () => today().slice(0, 7);
function fmtTgl(s) { if (!s) return ''; const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? (+m[3]) + ' ' + BULAN[+m[2] - 1] + ' ' + m[1] : s; }
function fmtWaktu(s) { if (!s) return ''; const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/); return m ? fmtTgl(s) + ', ' + m[4] + '.' + m[5] : s; }
const label = (n) => String(n).replace(/ID$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').replace(/^Tgl/, 'Tgl ').trim();
const initials = (n) => String(n || '?').replace(/^(KH\.|H\.|Hj\.|Dr\.|Drs\.)\s*/i, '').split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0]).join('').toUpperCase();
function hashStr(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return h; }
function fileUrl(v, size) { if (!v) return ''; if (/^https?:/.test(v)) return v; return 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(v) + '&sz=w' + (size || 1000); }
function loadScript(src) {
  loadScript.c = loadScript.c || {};
  if (!loadScript.c[src]) loadScript.c[src] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('Gagal memuat pustaka')); document.head.appendChild(s); });
  return loadScript.c[src];
}
const LIB = {
  chart: 'https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js',
  xlsx: 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
  jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
  autotable: 'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js',
  qr: 'https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.min.js'
};

// Penyimpanan lokal aman (iframe / mode privat bisa melempar error)
const Store = {
  get(k) { try { const v = localStorage.getItem(NS + k); return v ? JSON.parse(v) : null; } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(NS + k, JSON.stringify(v)); } catch (e) { this.prune(); try { localStorage.setItem(NS + k, JSON.stringify(v)); } catch (x) { } } },
  del(k) { try { localStorage.removeItem(NS + k); } catch (e) { } },
  prune() { try { Object.keys(localStorage).filter((k) => k.indexOf(NS + 'd:') === 0).forEach((k) => localStorage.removeItem(k)); } catch (e) { } }
};

// ---------------------------------------------------------------------
// 2. UI DASAR: toast, loadbar, modal
// ---------------------------------------------------------------------
function toast(msg, kind = '', ms = 3200) {
  const t = document.createElement('div');
  t.className = 'toast ' + kind;
  t.innerHTML = '<i class="bi ' + (kind === 'bad' ? 'bi-exclamation-octagon' : kind === 'warn' ? 'bi-exclamation-triangle' : 'bi-check2-circle') + '"></i><span>' + esc(msg) + '</span>';
  $('#toasts').appendChild(t);
  setTimeout(() => { t.style.opacity = '0'; setTimeout(() => t.remove(), 300); }, ms);
}
let _busy = 0;
function loadbar(d) {
  _busy = Math.max(0, _busy + d);
  const b = $('#loadbar');
  if (_busy > 0) { b.classList.remove('done'); requestAnimationFrame(() => b.classList.add('on')); }
  else { b.classList.remove('on'); b.classList.add('done'); }
}
const Modal = {
  open({ title, body, foot = '', wide = false, onClose = null }) {
    $('#md-title').textContent = title;
    const mb = $('#md-body'); mb.innerHTML = ''; if (typeof body === 'string') mb.innerHTML = body; else mb.appendChild(body);
    const mf = $('#md-foot'); mf.innerHTML = ''; if (typeof foot === 'string') mf.innerHTML = foot; else mf.appendChild(foot);
    $('.md-box').classList.toggle('wide', wide);
    $('#modal').hidden = false; this._onClose = onClose;
    setTimeout(() => { const f = $('#md-body input:not([type=hidden]):not([readonly]), #md-body select, #md-body textarea'); if (f && window.innerWidth > 700) f.focus(); }, 60);
    return mb;
  },
  close() { $('#modal').hidden = true; const c = this._onClose; this._onClose = null; if (c) c(); }
};
function confirmBox(title, text, okLabel = 'Ya, lanjutkan', danger = false) {
  return new Promise((res) => {
    const f = document.createElement('div');
    f.innerHTML = '<button class="btn btn-ghost" data-x="0">Batal</button><button class="btn ' + (danger ? 'btn-danger' : 'btn-y') + '" data-x="1">' + esc(okLabel) + '</button>';
    let done = false;
    f.addEventListener('click', (e) => { const b = e.target.closest('[data-x]'); if (!b) return; done = true; Modal.close(); res(b.dataset.x === '1'); });
    Modal.open({ title, body: '<p>' + esc(text) + '</p>', foot: f, onClose: () => { if (!done) res(false); } });
  });
}
function askText(title, lbl) {
  return new Promise((res) => {
    const b = document.createElement('div'); b.innerHTML = '<div class="fld"><label>' + esc(lbl) + '</label><textarea class="inp" data-v></textarea></div>';
    const f = document.createElement('div'); f.innerHTML = '<button class="btn btn-ghost" data-x="0">Batal</button><button class="btn btn-y" data-x="1">Kirim</button>';
    let done = false;
    f.onclick = (e) => { const x = e.target.closest('[data-x]'); if (!x) return; done = true; const v = $('[data-v]', b).value.trim(); Modal.close(); res(x.dataset.x === '1' ? v : null); };
    Modal.open({ title, body: b, foot: f, onClose: () => { if (!done) res(null); } });
  });
}
function previewFile(id, title) {
  if (!id) return;
  const isUrl = /^https?:/.test(id);
  const body = document.createElement('div');
  const img = document.createElement('img'); img.className = 'preview-img'; img.alt = title || 'Pratinjau'; img.src = fileUrl(id, 1600);
  img.onerror = () => { body.innerHTML = '<iframe class="preview-frame" src="' + (isUrl ? esc(id) : 'https://drive.google.com/file/d/' + encodeURIComponent(id) + '/preview') + '" title="Pratinjau"></iframe>'; };
  body.appendChild(img);
  const dl = isUrl ? id : 'https://drive.google.com/uc?export=download&id=' + encodeURIComponent(id);
  Modal.open({ title: title || 'Pratinjau Berkas', body, wide: true, foot: '<a class="btn btn-g" href="' + esc(dl) + '" target="_blank" rel="noopener"><i class="bi bi-download"></i> Unduh</a><button class="btn btn-ghost" data-act="md-close">Tutup</button>' });
}

// ---------------------------------------------------------------------
// 3. API — satu pintu, 2 transport, retry & timeout, idempoten
// ---------------------------------------------------------------------
const S = { token: null, role: null, boot: null, data: {}, pages: {}, cur: null, hist: [], views: new Set(), dash: null, portal: null, online: true };

function transport(req, timeout) {
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(CFG.GAS_URL) && !/^https?:\/\/(127\.0\.0\.1|localhost)/.test(CFG.GAS_URL)) return Promise.reject(Object.assign(new Error('Konfigurasi belum lengkap: isi GAS_URL di js/config.js'), { code: 'CONFIG' }));
  const ac = new AbortController(); const t = setTimeout(() => ac.abort(), timeout);
  return fetch(CFG.GAS_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(req), redirect: 'follow', signal: ac.signal })
    .then((r) => { if (!r.ok) throw new Error('Server HTTP ' + r.status); return r.json(); })
    .catch((e) => { throw new Error(e.name === 'AbortError' ? 'Waktu habis — jaringan lambat' : (navigator.onLine ? 'Koneksi ke server gagal' : 'Anda sedang offline')); })
    .finally(() => clearTimeout(t));
}

// Batcher: panggilan 'list' pada tick yang sama digabung jadi 1 aksi 'batch' (hemat eksekusi server)
const Batcher = {
  q: [], t: null,
  list(data, silent) {
    return new Promise((res, rej) => {
      this.q.push({ data, res, rej, silent });
      if (!this.t) this.t = setTimeout(() => this.flush(), 0);
    });
  },
  async flush() {
    const q = this.q.splice(0, 10); this.t = this.q.length ? setTimeout(() => this.flush(), 0) : null;
    if (q.length === 1) { const x = q[0]; return API.call('list', x.data, { silent: x.silent }).then(x.res, x.rej); }
    try {
      const out = await API.call('batch', { calls: q.map((x) => ({ action: 'list', data: x.data })) }, { silent: q.every((x) => x.silent) });
      out.forEach((r, i) => r.success ? q[i].res(r.data) : q[i].rej(Object.assign(new Error(r.message), { code: r.code })));
    } catch (e) { q.forEach((x) => x.rej(e)); }
  }
};
const API = {
  epoch: 0, // naik setiap aksi tulis → respons baca lama yang masih di jalan tidak dipakai menimpa
  async call(action, data = {}, opt = {}) {
    if (opt.write) this.epoch++;
    const write = !!opt.write;
    const req = { action, data, token: S.token, role: S.role };
    if (write) req.reqId = opt.reqId || uid();
    if (!opt.silent) loadbar(1);
    const t0 = performance.now();
    try {
      for (let i = 0; ; i++) {
        try {
          const res = await transport(req, write ? 90000 : 25000);
          setOnline(true);
          if (res && res.ms && performance.now() - t0 > 3000) console.info('[perf]', action, 'total', Math.round(performance.now() - t0), 'server', res.ms);
          if (!res || !res.success) {
            const err = Object.assign(new Error((res && res.message) || 'Terjadi kesalahan'), { code: res && res.code });
            if (err.code === 'AUTH' && action !== 'login' && S.token) sessionEnded(err.message);
            throw err;
          }
          if (write && !(data && data.dryRun) && (/^(akunGenerate|impor|tutupTahun|migrasi)$/.test(action) || (/^(save|remove)$/.test(action) && REF_SRC.test((data && data.table) || '')))) Refs.segarkan();
          return res.data;
        } catch (e) {
          if (e.code || i >= 2) { if (!e.code) setOnline(navigator.onLine); throw e; }
          await sleep(700 * (i + 1)); // retry jaringan; aksi tulis aman diulang karena reqId sama
        }
      }
    } finally { if (!opt.silent) loadbar(-1); }
  }
};
function setOnline(v) { if (S.online === v) return; S.online = v; const b = $('#net-bar'); if (b) b.hidden = v; }
window.addEventListener('online', () => { setOnline(true); revalidateVisible(); });
window.addEventListener('offline', () => setOnline(false));

// ---------------------------------------------------------------------
// 4. DATA — SWR cache per pengguna & peran, event re-render, optimistic save
// ---------------------------------------------------------------------
const BIG = { AbsensiSiswa: 1, AbsensiPegawai: 1, LaporanKBM: 1, SiswaTerlambat: 1, IzinKeluarKBM: 1, JurnalMengajar: 1, AntrianNotif: 1, LogAktivitas: 1, CRM_Interaksi: 1 };
const RELATED = { PoinPelanggaran: ['RujukanBK'], DelegasiLomba: ['Prestasi', 'DelegasiLomba'], ProsesTiket: ['TiketPengajuan'], Disposisi: ['SuratMasuk'], Naskah: ['AntreanPublikasi'], AntreanPublikasi: ['Naskah', 'Terbitan', 'Prestasi', 'DokumentasiKegiatan'] };
const Data = {
  inflight: {},
  key(t) { return 'd:' + S.boot.user.id + ':' + S.role + ':' + t; },
  get(t) { if (!S.data[t]) { const c = Store.get(this.key(t)); if (c) S.data[t] = c; } return S.data[t] || null; },
  put(t, c) { S.data[t] = c; Store.set(this.key(t), c); },
  /** SWR: kembalikan cache seketika; segarkan bila basi */
  load(t, opt = {}) {
    const c = this.get(t);
    if (c && !opt.force) { if (Date.now() - c.ts > FRESH_MS) this.fetch(t).catch(() => { }); return Promise.resolve(c); }
    return this.fetch(t);
  },
  fetch(t) {
    if (this.inflight[t]) return this.inflight[t];
    const c = this.get(t);
    const ep = API.epoch;
    const p = Batcher.list({ table: t, ver: c && c.ver }, !!c).then((r) => {
      if (ep !== API.epoch && S.data[t] && S.data[t].rows.some((x) => x._pending)) return S.data[t]; // tulis sedang berjalan
      if (r.same && c) { c.ts = Date.now(); this.put(t, c); return c; }
      const n = { rows: r.rows || [], ver: r.ver, ts: Date.now(), level: r.level, rentang: r.rentang };
      const changed = !c || hashStr(JSON.stringify(c.rows)) !== hashStr(JSON.stringify(n.rows));
      this.put(t, n);
      if (changed) emit(t);
      return n;
    }).finally(() => { delete this.inflight[t]; });
    this.inflight[t] = p;
    return p;
  },
  /** Muat banyak tabel dalam 1 round-trip (batch, maks 10) */
  async prefetch(tables) {
    const need = tables.filter((t) => { const c = this.get(t); return !c || Date.now() - c.ts > FRESH_MS; }).filter((t) => !this.inflight[t]);
    for (let i = 0; i < need.length; i += 10) {
      const chunk = need.slice(i, i + 10);
      try {
        const out = await API.call('batch', { calls: chunk.map((t) => ({ action: 'list', data: { table: t, ver: (this.get(t) || {}).ver } })) }, { silent: true });
        out.forEach((r, j) => {
          const t = chunk[j]; if (!r.success) return;
          const c = this.get(t), d = r.data;
          if (d.same && c) { c.ts = Date.now(); this.put(t, c); return; }
          const changed = !c || hashStr(JSON.stringify(c.rows)) !== hashStr(JSON.stringify(d.rows));
          this.put(t, { rows: d.rows, ver: d.ver, ts: Date.now(), level: d.level, rentang: d.rentang });
          if (changed) emit(t);
        });
      } catch (e) { break; }
    }
  },
  stale(t) { const c = this.get(t); if (c) { c.ts = 0; c.ver = ''; } }
};
function emit(t) { S.views.forEach((v) => { if (v.tables.indexOf(t) > -1 && v.el.isConnected && !v.el.closest('[hidden]')) v.render(); }); }
function registerView(v) { S.views.add(v); return v; }
function revalidateVisible() { S.views.forEach((v) => { if (v.el.isConnected && !v.el.closest('[hidden]')) v.tables.forEach((t) => Data.load(t).catch(() => { })); }); }

async function saveRow(t, row, opt = {}) {
  const key = S.boot.meta[t].key;
  const c = Data.get(t) || { rows: [], ver: '', ts: Date.now() };
  const isNew = !row[key] || !c.rows.some((r) => String(r[key]) === String(row[key]));
  const prev = c.rows.slice();
  const tmpKey = 'tmp-' + uid();
  if (isNew) c.rows.unshift(Object.assign({}, row, { [key]: row[key] || tmpKey, _pending: 1, DibuatOleh: S.boot.user.id, DibuatPada: new Date().toISOString().slice(0, 19) }));
  else c.rows = c.rows.map((r) => String(r[key]) === String(row[key]) ? Object.assign({}, r, row, { _pending: 1 }) : r);
  S.data[t] = c; emit(t);
  try {
    const r = await API.call('save', { table: t, row: isNew && !row[key] ? Object.assign({}, row, { [key]: '' }) : row }, { write: true });
    c.rows = c.rows.map((x) => (isNew ? x[key] === (row[key] || tmpKey) : String(x[key]) === String(row[key])) ? r.row : x);
    c.ver = ''; c.ts = Date.now(); Data.put(t, c); emit(t);
    (RELATED[t] || []).forEach((x) => { Data.stale(x); Data.fetch(x).catch(() => { }); });
    S.dash = null;
    if (!opt.silent) toast(opt.msg || (isNew ? 'Data tersimpan' : 'Perubahan tersimpan'));
    return r.row;
  } catch (e) {
    c.rows = prev; S.data[t] = c; emit(t);
    toast(e.message, 'bad', 5000);
    throw e;
  }
}
async function removeRow(t, id) {
  const key = S.boot.meta[t].key, c = Data.get(t); if (!c) return;
  const prev = c.rows.slice();
  c.rows = c.rows.filter((r) => String(r[key]) !== String(id)); emit(t);
  try { await API.call('remove', { table: t, id }, { write: true }); c.ver = ''; Data.put(t, c); toast('Data dihapus'); S.dash = null; }
  catch (e) { c.rows = prev; emit(t); toast(e.message, 'bad', 5000); }
}

// ---------------------------------------------------------------------
// 5. HAK AKSES di sisi klien (cermin server — server tetap penentu)
// ---------------------------------------------------------------------
const RANK = { Penuh: 6, Kelola: 5, Setujui: 4, Terbatas: 3, Lihat: 2, Tidak: 0 };
function menuLv(m) { const x = (S.boot.menus || []).find((y) => y.kode === m); return x ? x.level : 'Tidak'; }
function tableLv(t) { let best = 'Tidak'; (S.boot.menus || []).forEach((m) => { if (m.tabel.indexOf(t) > -1 && RANK[m.level] > RANK[best]) best = m.level; }); return best; }
const R = () => S.boot.rules || {};
function canAdd(t) {
  const lv = tableLv(t);
  if (['AntrianNotif', 'LogAktivitas', 'AntreanPublikasi', 'RekapAbsensi'].indexOf(t) > -1) return false;
  if (lv === 'Setujui') return !!(R().approveCreate || {})[t];
  if (lv === 'Terbatas' && (R().terbatasBaca || {})[t]) return false;
  return RANK[lv] >= 3;
}
const OWN_USER = ['DibuatOleh', 'PenulisID', 'PemohonID', 'PengajuID', 'PelaporID', 'PeminjamID', 'KepadaID', 'PenggunaID', 'PetugasID', 'PerujukID'];
const OWN_PTK = ['GuruID', 'PTKID', 'PembinaID', 'WaliKelasID'];
function isOwn(row) {
  const u = S.boot.user;
  if (OWN_USER.some((k) => row[k] && row[k] === u.id)) return true;
  if (u.ptkId && OWN_PTK.some((k) => row[k] && row[k] === u.ptkId)) return true;
  const kel = S.boot.scope.kelas || [];
  if (row.KelasID && kel.indexOf(row.KelasID) > -1) return true;
  if (row.SiswaID) { const s = Ref.siswa(row.SiswaID); if (s && kel.indexOf(s.kelas) > -1) return true; }
  return false;
}
function canEdit(t, row) {
  if (row._pending) return false;
  const lv = tableLv(t);
  if (t === 'AntrianNotif' || t === 'LogAktivitas' || t === 'AntreanPublikasi') return false;
  if (lv === 'Penuh' || lv === 'Kelola') return true;
  if (lv === 'Setujui') return !!(R().approveFields || {})[t];
  if (lv === 'Terbatas') return !(R().terbatasBaca || {})[t] && isOwn(row) && !(t === 'KonselingBK');
  return false;
}
function canDelete(t, row) { const lv = tableLv(t); return !row._pending && (lv === 'Penuh' || (RANK[lv] >= 3 && lv !== 'Setujui' && row.DibuatOleh === S.boot.user.id)); }

// ---------------------------------------------------------------------
// 6. REFERENSI (nama siswa, PTK, kelas, dst.)
// ---------------------------------------------------------------------
// Nama pengguna/siswa/guru di tabel diambil dari daftar rujukan (refs). Setelah data induk berubah
// (akun PTK dibuat otomatis, siswa/guru ditambah, impor), daftar itu disegarkan agar tidak tampil sebagai kode.
const REF_SRC = /^(Siswa|PTK|Kelas|Mapel|Pengguna|Peran)$/;
const Refs = {
  _t: null, _akhir: 0,
  segarkan(lunak) {
    if (lunak && Date.now() - this._akhir < 60000) return; // dipicu dari tampilan: paling sering 1×/menit, cegah putaran
    this._akhir = Date.now();
    clearTimeout(this._t);
    this._t = setTimeout(async () => {
      try {
        const r = await API.call('refs', {}, { silent: true });
        if (!S.boot) return;
        S.boot.refs = r; Ref.build(); Store.set('boot:' + S.boot.user.id + ':' + S.role, strip(S.boot));
        S.views.forEach((v) => { if (v.el.isConnected && !v.el.closest('[hidden]')) v.render(); });
      } catch (e) { }
    }, 400);
  }
};
const Ref = {
  _m: null,
  build() {
    const r = S.boot.refs || {}, m = { kelas: {}, siswa: {}, ptk: {}, mapel: {}, user: {}, peran: {} };
    (r.kelas || []).forEach((k) => { m.kelas[k[0]] = { id: k[0], nama: k[1], tingkat: k[2], wali: k[3] }; });
    (r.siswa || []).forEach((s) => { m.siswa[s[0]] = { id: s[0], nama: s[1], kelas: s[2], nis: s[3], jk: s[4] }; });
    (r.ptk || []).forEach((p) => { m.ptk[p[0]] = { id: p[0], nama: p[1], jabatan: p[2] }; });
    (r.mapel || []).forEach((p) => { m.mapel[p[0]] = { id: p[0], nama: p[1] }; });
    (r.user || []).forEach((p) => { m.user[p[0]] = { id: p[0], nama: p[1], jenis: p[2] }; });
    (r.peran || []).forEach((p) => { m.peran[p[0]] = { id: p[0], nama: p[1] }; });
    this._m = m;
  },
  siswa(id) { return this._m.siswa[id]; },
  name(type, id) {
    if (!id) return '';
    if (id === 'SISTEM') return 'Sistem';
    const m = this._m[type];
    if (m) {
      const x = m[id]; if (x) return x.nama;
      if (type === 'user') { const c = Data.get('Pengguna'); const u = c && c.rows.find((r) => r.ID === id); if (u) return u.Nama || u.Username || id; Refs.segarkan(true); }
      return id;
    }
    const t = REF_TABLES[type]; if (!t) return id;
    const c = Data.get(t); if (!c) return id;
    const row = c.rows.find((r) => r.ID === id); if (!row) return id;
    return row.Nama || row.Perihal || (row.Nomor ? row.Nomor + ' — ' + row.Judul : '') || row.Judul || id;
  },
  options(type, opt = {}) {
    let list;
    if (this._m[type]) list = Object.values(this._m[type]);
    else { const c = Data.get(REF_TABLES[type]); list = c ? c.rows.map((r) => ({ id: r.ID, nama: Ref.name(type, r.ID) })) : []; }
    if (type === 'siswa' && opt.scoped) { const k = S.boot.scope.kelas || []; if (k.length) list = list.filter((s) => k.indexOf(s.kelas) > -1); }
    if (type === 'kelas' && opt.scoped) { const k = S.boot.scope.kelas || []; if (k.length) list = list.filter((s) => k.indexOf(s.id) > -1); }
    return list.sort((a, b) => String(a.nama).localeCompare(String(b.nama)));
  }
};
const REF_TABLES = { lomba: 'EventLomba', ekskul: 'Ekskul', organisasi: 'Organisasi', surat: 'SuratMasuk', tiket: 'TiketPengajuan', kontak: 'CRM_Kontak' };
const USER_REF_FIELDS = { DibuatOleh: 1, PelaporID: 1, PengajuID: 1, PemohonID: 1, PenulisID: 1, PetugasID: 1, PerujukID: 1, PeminjamID: 1, Oleh: 1, PenggunaID: 1, KepadaID: 1 };

// ---------------------------------------------------------------------
// 7. TAMPILAN NILAI (pill status, tanggal, referensi, berkas)
// ---------------------------------------------------------------------
const PILL = {
  ok: 'Hadir,H,Disetujui,Selesai,Tayang,Diterima,Sesuai,Terkirim,Aktif,Ditandatangani,Ya,Baik,Dikembalikan,Terdaftar,Sesuai,Juara 1,Juara 2,Juara 3',
  warn: 'Menunggu,Diajukan,Diproses,Disunting,Dijadwalkan,Terlambat,Izin,I,Revisi,Proses,Dikirim,Baru,Didisposisi,Berjalan,Dibaca,Sedang,Rusak Ringan,Diperiksa,Antri,Terjadwal,Belum,Ditangani',
  bad: 'Alpa,A,Ditolak,Kosong,Tinggi,Gagal,Rusak Berat,Nonaktif,Dihentikan,Tidak Terdaftar,Keluar,Batal',
  info: 'S,Sakit,Dinas Luar,Tugas,Dipinjam,Rendah,Lulus,Pindah,Harapan'
};
const PILL_MAP = {}; Object.keys(PILL).forEach((k) => PILL[k].split(',').forEach((v) => { PILL_MAP[v] = k; }));
const STATUS_TXT = { H: 'Hadir', S: 'Sakit', I: 'Izin', A: 'Alpa' };
function pill(v) { if (!v) return '<span class="muted">—</span>'; return '<span class="pill ' + (PILL_MAP[v] || (/^(Menunggu|Perlu|Rujukan)/.test(v) ? 'warn' : '')) + '">' + esc(STATUS_TXT[v] || v) + '</span>'; }
function fieldMeta(t, n) { return (S.boot.meta[t].f || []).find((f) => f.n === n) || { n, t: 'text' }; }
function cellHtml(t, f, row) {
  const v = row[f.n];
  if (f.ref) {
    const type = Object.keys(REF_TABLE_TYPE).find((k) => REF_TABLE_TYPE[k] === f.ref) || f.t;
    const nm = Ref.name(type, v);
    if (type === 'siswa' && v) { const s = Ref.siswa(v); return '<div class="t1">' + esc(nm) + '</div>' + (s ? '<div class="t2">' + esc(Ref.name('kelas', s.kelas)) + '</div>' : ''); }
    return esc(nm) || '<span class="muted">—</span>';
  }
  if (USER_REF_FIELDS[f.n]) return esc(Ref.name('user', v)) || '<span class="muted">—</span>';
  if (f.t === 'sel' || /^Status|Prioritas|Kondisi/.test(f.n)) return /^(Status|StatusTTD|StatusCek|StatusLPJ|StatusPublik|StatusWA|Prioritas|Kondisi|Hasil|Aktif|Tampil|TampilPortal|OptOut|Level)$/.test(f.n) ? pill(v) : esc(v);
  if (f.t === 'date') return v ? '<span class="mono">' + esc(fmtTgl(v)) + '</span>' : '<span class="muted">—</span>';
  if (/Pada$|^Waktu$|^Tanggal$/.test(f.n) && /T\d/.test(v || '')) return '<span class="mono">' + esc(fmtWaktu(v)) + '</span>';
  if (f.t === 'num' || f.t === 'time') return '<span class="mono">' + esc(v) + '</span>';
  if (f.t === 'file') return v ? (MEDIA_FIELDS[f.n] ? '<button class="cell-thumb" data-prev="' + esc(v) + '" title="Lihat foto"><img src="' + esc(fileUrl(v, 120)) + '" alt="" loading="lazy" onerror="this.replaceWith(Object.assign(document.createElement(\'i\'),{className:\'bi bi-image\'}))"></button>' : '<button class="btn btn-soft btn-xs" data-prev="' + esc(v) + '"><i class="bi bi-eye"></i> Lihat</button>') : '<span class="muted">—</span>';
  if (f.t === 'url') return v ? '<a href="' + esc(v) + '" target="_blank" rel="noopener">Buka</a>' : '';
  if (f.t === 'area') return esc(String(v || '').slice(0, 90)) + (String(v || '').length > 90 ? '…' : '');
  return esc(v);
}
const REF_TABLE_TYPE = { siswa: 'Siswa', ptk: 'PTK', kelas: 'Kelas', mapel: 'Mapel', user: 'Pengguna', peran: 'Peran', lomba: 'EventLomba', ekskul: 'Ekskul', organisasi: 'Organisasi', surat: 'SuratMasuk', tiket: 'TiketPengajuan', kontak: 'CRM_Kontak' };
function plainVal(t, f, row) {
  const v = row[f.n];
  if (f.ref) { const type = Object.keys(REF_TABLE_TYPE).find((k) => REF_TABLE_TYPE[k] === f.ref); return Ref.name(type, v); }
  if (USER_REF_FIELDS[f.n]) return Ref.name('user', v);
  if (f.t === 'date') return fmtTgl(v);
  return STATUS_TXT[v] && f.n === 'Status' ? STATUS_TXT[v] : (v === undefined ? '' : v);
}

// Kolom yang ditampilkan per tabel (default: otomatis dari skema)
const COLS = {
  Siswa: ['Nama', 'NIS', 'KelasID', 'JK', 'WAOrtu', 'Status'], PTK: ['Nama', 'NIP', 'Jabatan', 'Mapel', 'NoWA', 'Status'],
  PoinPelanggaran: ['SiswaID', 'Jenis', 'PelaporID', 'Poin', 'Tanggal'], RujukanBK: ['SiswaID', 'Alasan', 'PerujukID', 'Tanggal', 'Status'],
  KonselingBK: ['SiswaID', 'Tanggal', 'JenisLayanan', 'Status'], Naskah: ['Judul', 'Jenis', 'PenulisID', 'CatatanPembina', 'Status', 'StatusPublik'],
  TiketPengajuan: ['Nomor', 'Judul', 'Kategori', 'Prioritas', 'Status'], AbsensiSiswa: ['SiswaID', 'Tanggal', 'Jenis', 'JamKe', 'Status', 'Keterangan'],
  SuratKeluar: ['Nomor', 'Perihal', 'Tujuan', 'Tanggal', 'StatusTTD'], SuratMasuk: ['NoAgenda', 'Perihal', 'Pengirim', 'Tanggal', 'Status'],
  Agenda: ['Judul', 'Sasaran', 'Tanggal', 'Selesai', 'Status'], Pengumuman: ['Judul', 'Sasaran', 'TayangMulai', 'TayangSelesai', 'TampilPortal'],
  AntreanPublikasi: ['Judul', 'Sumber', 'Bidang', 'PengajuID', 'Status'], DokumentasiKegiatan: ['Kegiatan', 'Tanggal', 'Foto', 'StatusPublik'],
  Prestasi: ['SiswaID', 'Lomba', 'Tingkat', 'Juara', 'Jenis', 'StatusPublik'], AbsensiPegawai: ['PTKID', 'Tanggal', 'JamDatang', 'JamPulang', 'Status'],
  LaporanKBM: ['Tanggal', 'JamKe', 'KelasID', 'GuruID', 'Status', 'Keterangan'], Pengguna: ['Nama', 'Username', 'Jenis', 'Status', 'LoginTerakhir'],
  CRM_Kontak: ['Nama', 'Segmen', 'NoWA', 'Tag', 'StatusWA', 'OptOut'], AntrianNotif: ['Event', 'Kanal', 'NamaPenerima', 'Tujuan', 'Status', 'DibuatPada'],
  BlastWA: ['Judul', 'Sasaran', 'Total', 'Terkirim', 'Gagal', 'Status'], LogAktivitas: ['Waktu', 'PenggunaID', 'Aksi', 'Modul', 'RefID'],
  HakAkses: ['Peran', 'Menu', 'Level'], Mitra: ['Nama', 'Jenis', 'BerlakuSampai', 'MoU', 'TampilPortal']
};
function listCols(t) {
  const m = S.boot.meta[t]; if (!m) return [];
  if (COLS[t]) return COLS[t].map((n) => fieldMeta(t, n)).filter((f) => m.f.some((x) => x.n === f.n));
  const lv = tableLv(t);
  const fs = m.f.filter((f) => !f.sys && f.t !== 'area' && f.t !== 'hide' && !(f.secret && RANK[lv] < 5) && !(f.n === 'ID' && m.key === 'ID'));
  const st = fs.filter((f) => /^Status/.test(f.n));
  return fs.filter((f) => !/^Status/.test(f.n)).slice(0, 6 - st.length).concat(st);
}

// ---------------------------------------------------------------------
// 8. EKSPOR EXCEL / PDF (pustaka dimuat saat dibutuhkan)
// ---------------------------------------------------------------------
async function exportData(kind, title, cols, rows) {
  try {
    if (!rows.length) return toast('Tidak ada data untuk diunduh', 'warn');
    const head = cols.map((c) => c.label), body = rows.map((r) => cols.map((c) => String(c.val(r) === undefined ? '' : c.val(r))));
    const fname = (title + ' ' + today()).replace(/[^\w\- ]+/g, '').replace(/\s+/g, '_');
    if (kind === 'xlsx') {
      await loadScript(LIB.xlsx);
      const ws = XLSX.utils.aoa_to_sheet([head].concat(body));
      ws['!cols'] = head.map((h, i) => ({ wch: Math.min(40, Math.max(h.length, ...body.map((b) => b[i].length)) + 2) }));
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, title.slice(0, 30));
      XLSX.writeFile(wb, fname + '.xlsx');
    } else {
      await loadScript(LIB.jspdf); await loadScript(LIB.autotable);
      const doc = new jspdf.jsPDF({ orientation: cols.length > 5 ? 'landscape' : 'portrait', unit: 'pt', format: 'a4' });
      const st = S.boot ? S.boot.settings : {};
      doc.setFontSize(13); doc.setFont(undefined, 'bold'); doc.text(String(st.NAMA_MADRASAH || 'SIMA Terpadu'), 40, 40);
      doc.setFontSize(10); doc.setFont(undefined, 'normal'); doc.text(title + ' — dicetak ' + fmtTgl(today()), 40, 58);
      doc.autoTable({ head: [head], body, startY: 72, styles: { fontSize: 8.5, cellPadding: 4 }, headStyles: { fillColor: [15, 61, 46], textColor: 255 }, alternateRowStyles: { fillColor: [246, 243, 234] }, margin: { left: 40, right: 40 } });
      doc.save(fname + '.pdf');
    }
    toast('Berkas ' + kind.toUpperCase() + ' diunduh');
  } catch (e) { toast('Gagal mengunduh: ' + e.message, 'bad'); }
}

// Instagram: tautan postingan / reels → alamat embed resmi (tampil bila akun publik)
function igEmbed(url) {
  const m = String(url || '').match(/instagram\.com\/(?:[\w.]+\/)?(p|reel|reels|tv)\/([\w-]+)/i);
  return m ? 'https://www.instagram.com/' + (m[1].toLowerCase() === 'p' ? 'p' : 'reel') + '/' + m[2] + '/embed/' : '';
}
function openIG(judul, links) {
  const ok = links.filter((u) => igEmbed(u));
  if (!ok.length) return toast('Tautan Instagram tidak dikenali', 'warn');
  Modal.open({ title: judul || 'Pratinjau Instagram', wide: ok.length > 1,
    body: '<div class="ig-grid">' + ok.map((u) => '<div class="ig-item"><iframe src="' + esc(igEmbed(u)) + '" loading="lazy" allowtransparency="true" allow="encrypted-media" title="Pratinjau Instagram"></iframe><a class="btn btn-ghost btn-sm" href="' + esc(u) + '" target="_blank" rel="noopener"><i class="bi bi-box-arrow-up-right"></i> Buka di Instagram</a></div>').join('') + '</div><p class="muted" style="margin-top:.6rem">Pratinjau tampil bila akun Instagram madrasah publik.</p>' });
}
const STATUS_KET = ['Izin', 'Sakit', 'Dinas Luar', 'Lainnya'];
const FORM_COND = {
  AbsensiPegawai: [
    { fields: ['Keterangan'], req: (v) => STATUS_KET.indexOf(v('Status')) > -1 },
    { fields: ['Bukti'], show: (v) => STATUS_KET.indexOf(v('Status')) > -1 || v('PulangAwal') === 'Ya' },
    { fields: ['AlasanPulangAwal'], show: (v) => v('PulangAwal') === 'Ya', req: (v) => v('PulangAwal') === 'Ya' }
  ],
  Alumni: [{ fields: ['JalurMasuk', 'TahunMasukKuliah', 'NamaKampus', 'Prodi'], show: (v) => v('Kelanjutan') === 'Kuliah' }]
};
// Impor Excel: unduh templat → isi → unggah → periksa (dry-run) → impor
const IMPOR_EXCEL = { Alumni: 1 };
function openImpor(t, title) {
  const m = S.boot.meta[t], cols = m.f.filter((f) => !f.sys && f.t !== 'ro' && f.t !== 'hide' && f.t !== 'file' && f.n !== m.key);
  const b = document.createElement('div');
  b.innerHTML = '<p class="muted">1) Unduh templat · 2) isi di Excel (satu baris satu data, judul kolom jangan diubah) · 3) unggah di sini. Data yang sudah ada (NISN sama, atau nama + tahun lulus sama) akan <b>diperbarui</b>, sisanya ditambahkan.</p>' +
    '<div style="display:flex;gap:.5rem;flex-wrap:wrap;margin:.6rem 0 1rem"><button class="btn btn-soft btn-sm" data-tpl><i class="bi bi-file-earmark-arrow-down"></i> Unduh Templat Excel</button></div>' +
    '<label class="fld"><span>Berkas Excel (.xlsx / .xls / .csv)</span><input type="file" class="inp" accept=".xlsx,.xls,.csv" data-file></label><div data-hasil style="margin-top:.8rem"></div>';
  let rows = null;
  const foot = document.createElement('div');
  foot.innerHTML = '<button class="btn btn-ghost" data-batal>Batal</button><button class="btn btn-y" data-go disabled><i class="bi bi-upload"></i> Impor Sekarang</button>';
  Modal.open({ title: 'Impor Excel · ' + title, body: b, foot });
  const hasil = $('[data-hasil]', b), go = $('[data-go]', foot);
  const tampil = (r, final) => {
    hasil.innerHTML = '<div class="banner ' + (r.jumlahGalat ? 'warn' : 'ok') + '"><div><b>' + (final ? 'Selesai: ' : 'Hasil pemeriksaan: ') + r.tambah + ' data baru, ' + r.ubah + ' diperbarui' + (r.jumlahGalat ? ', ' + r.jumlahGalat + ' baris dilewati' : '') + '.</b>' +
      (r.galat.length ? '<ul style="margin:.4rem 0 0;padding-left:1.1rem">' + r.galat.slice(0, 8).map((g) => '<li>Baris ' + g.baris + ': ' + esc(g.pesan) + '</li>').join('') + '</ul>' : '') + '</div></div>';
  };
  $('[data-tpl]', b).onclick = async () => {
    try {
      await loadScript(LIB.xlsx);
      const contoh = { Nama: 'Contoh Nama Alumni', NISN: '0012345678', TahunLulus: '2025', Kelanjutan: 'Kuliah', JalurMasuk: 'SNBP', TahunMasukKuliah: '2025', NamaKampus: 'UIN Sunan Kudus', Prodi: 'Pendidikan Agama Islam' };
      const ws = XLSX.utils.aoa_to_sheet([cols.map((f) => label(f.n)), cols.map((f) => contoh[f.n] || '')]);
      ws['!cols'] = cols.map((f) => ({ wch: Math.max(14, label(f.n).length + 2) }));
      const ket = XLSX.utils.aoa_to_sheet([['Kolom', 'Pilihan yang diterima']].concat(cols.filter((f) => f.o).map((f) => [label(f.n), f.o.join(', ')])));
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Data'); XLSX.utils.book_append_sheet(wb, ket, 'Petunjuk');
      XLSX.writeFile(wb, 'Templat_Impor_' + t + '.xlsx');
    } catch (e) { toast(e.message, 'bad'); }
  };
  $('[data-file]', b).onchange = async (e) => {
    const file = e.target.files[0]; if (!file) return;
    go.disabled = true; hasil.innerHTML = '<div class="skel" style="height:3rem"></div>';
    try {
      await loadScript(LIB.xlsx);
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', raw: false });
      rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '', raw: false });
      if (!rows.length) throw new Error('Lembar pertama kosong.');
      const r = await API.call('impor', { table: t, rows, dryRun: true });
      tampil(r, false); go.disabled = !(r.tambah || r.ubah);
    } catch (err) { hasil.innerHTML = '<div class="banner bad">' + esc(err.message) + '</div>'; }
  };
  foot.onclick = async (e) => {
    if (e.target.closest('[data-batal]')) return Modal.close();
    if (!e.target.closest('[data-go]') || !rows) return;
    go.disabled = true; go.innerHTML = '<span class="spin"></span> Mengimpor…';
    try { const r = await API.call('impor', { table: t, rows }, { write: true }); tampil(r, true); go.innerHTML = '<i class="bi bi-check2"></i> Selesai'; Data.stale(t); revalidateVisible(); toast('Impor selesai: ' + r.tambah + ' baru, ' + r.ubah + ' diperbarui'); }
    catch (err) { go.disabled = false; go.innerHTML = '<i class="bi bi-upload"></i> Impor Sekarang'; toast(err.message, 'bad'); }
  };
}

// ---------------------------------------------------------------------
// 9. KOMPONEN TABEL DATA (cari, filter, halaman, aksi, ekspor, kartu di HP)
// ---------------------------------------------------------------------
const ROW_ACTIONS = {}; // diisi di bagian 13
function TableView(t, host, opt = {}) {
  const m = S.boot.meta[t];
  if (!m) { host.innerHTML = '<div class="card card-pad empty"><i class="bi bi-lock"></i>Tidak ada akses ke data ini.</div>'; return null; }
  const v = { t, el: host, tables: [t].concat(opt.extraTables || []), q: '', f: {}, page: 0, per: opt.per || 15, opt };
  const cols = opt.cols ? opt.cols.map((n) => fieldMeta(t, n)) : listCols(t);
  const filters = (opt.filters || m.f.filter((f) => f.t === 'sel' && /^(Status|StatusTTD|Jenis|Kategori|Prioritas|Segmen|Kanal|Sasaran|Level|Tingkat|Peran)$/.test(f.n)).map((f) => f.n)).slice(0, 2);
  const hasKelas = m.f.some((f) => f.n === 'KelasID') || m.f.some((f) => f.n === 'SiswaID');
  const add = canAdd(t) && opt.add !== false;
  const title = opt.title || label(t);
  host.innerHTML =
    '<div class="card tcard">' +
    (opt.head ? '<div class="sec-mini">' + opt.head + '</div>' : '') +
    '<div class="tools">' +
    '<label class="search"><i class="bi bi-search"></i><input type="search" placeholder="Cari ' + esc(title.toLowerCase()) + '…" aria-label="Cari"></label>' +
    filters.map((n) => { const f = fieldMeta(t, n); return '<select class="fsel" data-f="' + n + '" aria-label="Filter ' + esc(label(n)) + '"><option value="">' + esc(label(n)) + ': Semua</option>' + (f.o || []).map((o) => '<option>' + esc(o) + '</option>').join('') + '</select>'; }).join('') +
    (hasKelas && Ref.options('kelas').length > 1 ? '<select class="fsel" data-f="_kelas" aria-label="Filter kelas"><option value="">Kelas: Semua</option>' + Ref.options('kelas', { scoped: tableLv(t) === 'Terbatas' }).map((k) => '<option value="' + esc(k.id) + '">' + esc(k.nama) + '</option>').join('') + '</select>' : '') +
    (BIG[t] ? '<input type="date" class="fsel" data-range="dari" aria-label="Dari tanggal"><input type="date" class="fsel" data-range="sampai" aria-label="Sampai tanggal">' : '') +
    '<button class="btn btn-soft btn-sm" data-x="xlsx"><i class="bi bi-file-earmark-spreadsheet"></i><span class="hide-m"> Unduh Excel</span></button>' +
    '<button class="btn btn-g btn-sm" data-x="pdf"><i class="bi bi-file-earmark-pdf"></i><span class="hide-m"> Unduh PDF</span></button>' +
    (IMPOR_EXCEL[t] && ['Penuh', 'Kelola'].indexOf(tableLv(t)) > -1 ? '<button class="btn btn-soft btn-sm" data-x="impor"><i class="bi bi-upload"></i><span class="hide-m"> Impor Excel</span></button>' : '') +
    (add ? '<button class="btn btn-y btn-sm" data-x="add"><i class="bi bi-plus-lg"></i> ' + esc(opt.addLabel || 'Tambah') + '</button>' : '') +
    '</div><div class="tbl-wrap"></div><div class="pager"></div></div>';
  const wrap = $('.tbl-wrap', host), pager = $('.pager', host);
  let range = null;
  const filtered = () => {
    const c = range ? range.c : Data.get(t); if (!c) return null;
    let rows = c.rows;
    const q = v.q.toLowerCase();
    Object.keys(v.f).forEach((k) => {
      if (!v.f[k]) return;
      if (k === '_kelas') rows = rows.filter((r) => r.KelasID === v.f[k] || (r.SiswaID && (Ref.siswa(r.SiswaID) || {}).kelas === v.f[k]));
      else rows = rows.filter((r) => String(r[k]) === v.f[k]);
    });
    if (opt.where) rows = rows.filter(opt.where);
    if (q) rows = rows.filter((r) => cols.some((f) => String(plainVal(t, f, r)).toLowerCase().indexOf(q) > -1) || Object.values(r).some((x) => String(x).toLowerCase().indexOf(q) > -1));
    const sortCol = opt.sort || (m.f.some((f) => f.n === 'Tanggal') ? 'Tanggal' : 'DibuatPada');
    return rows.slice().sort((a, b) => (a._pending ? -1 : b._pending ? 1 : 0) || String(b[sortCol] || '').localeCompare(String(a[sortCol] || '')) || String(b.DibuatPada || '').localeCompare(String(a.DibuatPada || '')));
  };
  v.render = () => {
    const rows = filtered();
    if (!rows) { wrap.innerHTML = '<div class="skel"></div><div class="skel"></div><div class="skel" style="width:70%"></div>'; pager.innerHTML = ''; return; }
    const pages = Math.max(1, Math.ceil(rows.length / v.per)); if (v.page >= pages) v.page = pages - 1;
    const slice = rows.slice(v.page * v.per, v.page * v.per + v.per);
    if (!rows.length) { wrap.innerHTML = '<div class="empty"><i class="bi bi-inbox"></i>' + (v.q || Object.values(v.f).some(Boolean) ? 'Tidak ada data yang cocok dengan pencarian.' : 'Belum ada data.') + '</div>'; pager.innerHTML = ''; return; }
    const extra = ROW_ACTIONS[t] || (() => '');
    wrap.innerHTML = '<table class="tbl"><thead><tr>' + cols.map((f) => '<th>' + esc(label(f.n)) + '</th>').join('') + '<th class="act">Aksi</th></tr></thead><tbody>' +
      slice.map((r) => '<tr class="' + (r._pending ? 'pending' : '') + '" data-id="' + esc(r[m.key]) + '">' +
        cols.map((f, i) => '<td class="' + (i === 0 ? 'first' : '') + '" data-l="' + esc(label(f.n)) + '">' + (i === 0 && !f.ref && f.t !== 'sel' ? '<span class="t1">' + cellHtml(t, f, r) + '</span>' : cellHtml(t, f, r)) + '</td>').join('') +
        '<td class="act">' + (r._pending ? '<span class="pill warn"><i class="bi bi-arrow-repeat"></i> Menyimpan</span>' :
          extra(r, v) + (canEdit(t, r) ? '<button class="btn btn-ghost btn-xs" data-a="edit" aria-label="Ubah"><i class="bi bi-pencil"></i></button>' : '<button class="btn btn-ghost btn-xs" data-a="view" aria-label="Detail"><i class="bi bi-eye"></i></button>') +
          (canDelete(t, r) ? '<button class="btn btn-ghost btn-xs" data-a="del" aria-label="Hapus"><i class="bi bi-trash3"></i></button>' : '')) + '</td></tr>').join('') +
      '</tbody></table>';
    pager.innerHTML = '<span>' + rows.length + ' data' + (range ? ' · rentang ' + esc(fmtTgl(range.dari)) + ' – ' + esc(fmtTgl(range.sampai || today())) : (BIG[t] && Data.get(t) && Data.get(t).rentang ? ' · sejak ' + esc(fmtTgl(Data.get(t).rentang.dari)) : '')) + '</span>' +
      (pages > 1 ? '<span><button class="btn btn-ghost btn-xs" data-pg="-1" ' + (v.page ? '' : 'disabled') + ' aria-label="Sebelumnya"><i class="bi bi-chevron-left"></i></button> ' + (v.page + 1) + ' / ' + pages + ' <button class="btn btn-ghost btn-xs" data-pg="1" ' + (v.page < pages - 1 ? '' : 'disabled') + ' aria-label="Berikutnya"><i class="bi bi-chevron-right"></i></button></span>' : '');
    if (opt.onRender) opt.onRender(rows);
  };
  $('.search input', host).addEventListener('input', debounce((e) => { v.q = e.target.value; v.page = 0; v.render(); }));
  $$('select[data-f]', host).forEach((s) => s.addEventListener('change', () => { v.f[s.dataset.f] = s.value; v.page = 0; v.render(); }));
  $$('input[data-range]', host).forEach((inp) => inp.addEventListener('change', async () => {
    const dari = $('[data-range=dari]', host).value, sampai = $('[data-range=sampai]', host).value;
    if (!dari) { range = null; v.render(); return; }
    try { const r = await API.call('list', { table: t, dari, sampai }); range = { c: { rows: r.rows }, dari, sampai }; v.page = 0; v.render(); } catch (e) { toast(e.message, 'bad'); }
  }));
  pager.addEventListener('click', (e) => { const b = e.target.closest('[data-pg]'); if (!b) return; v.page += +b.dataset.pg; v.render(); });
  host.addEventListener('click', (e) => {
    const x = e.target.closest('[data-x]');
    if (x) {
      if (x.dataset.x === 'add') return (opt.onAdd ? opt.onAdd() : openForm(t, null, { prefill: opt.prefill }));
      if (x.dataset.x === 'impor') return openImpor(t, title);
      const rows = filtered() || [];
      return exportData(x.dataset.x, title, cols.map((f) => ({ label: label(f.n), val: (r) => plainVal(t, f, r) })), rows);
    }
    const pv = e.target.closest('[data-prev]'); if (pv) return previewFile(pv.dataset.prev, title);
    const b = e.target.closest('[data-a]'); if (!b) return;
    const tr = b.closest('tr'), id = tr && tr.dataset.id;
    const row = ((range ? range.c : Data.get(t)) || { rows: [] }).rows.find((r) => String(r[m.key]) === id);
    if (!row) return;
    const a = b.dataset.a;
    if (a === 'edit') openForm(t, row);
    else if (a === 'view') openDetail(t, row);
    else if (a === 'del') confirmBox('Hapus data?', 'Data ini akan dihapus permanen dari database.', 'Hapus', true).then((y) => y && removeRow(t, id));
    else if (ROW_HANDLERS[a]) ROW_HANDLERS[a](row, t, v, b);
  });
  registerView(v);
  v.render();
  if (!opt.noLoad) Data.load(t).then(() => v.render()).catch((e) => { wrap.innerHTML = '<div class="empty"><i class="bi bi-cloud-slash"></i>' + esc(e.message) + '<br><button class="btn btn-soft btn-sm" style="margin-top:.6rem" data-retry>Coba lagi</button></div>'; const rb = $('[data-retry]', wrap); if (rb) rb.onclick = () => Data.load(t, { force: true }).then(v.render).catch((x) => toast(x.message, 'bad')); });
  (opt.extraTables || []).forEach((x) => Data.load(x).then(() => v.render()).catch(() => { }));
  // tabel referensi non-bawaan (mis. EventLomba untuk DelegasiLomba)
  m.f.forEach((f) => { if (f.ref && REF_TABLES[Object.keys(REF_TABLE_TYPE).find((k) => REF_TABLE_TYPE[k] === f.ref)] && tableLv(f.ref) !== 'Tidak') { v.tables.push(f.ref); Data.load(f.ref).then(() => v.render()).catch(() => { }); } });
  return v;
}

function openDetail(t, row) {
  const m = S.boot.meta[t];
  const lv = tableLv(t);
  const fs = m.f.filter((f) => f.t !== 'hide' && !(f.secret && RANK[lv] < 5) && row[f.n] !== undefined && row[f.n] !== '');
  const body = '<dl style="display:grid;grid-template-columns:minmax(110px,35%) 1fr;gap:.5rem .9rem;margin:0">' + fs.map((f) => '<dt class="muted" style="font-size:.8rem;font-weight:700">' + esc(label(f.n)) + '</dt><dd style="margin:0">' + (f.t === 'area' ? '<div class="naskah-isi">' + esc(row[f.n]) + '</div>' : cellHtml(t, f, row)) + '</dd>').join('') + '</dl>';
  const mb = Modal.open({ title: 'Detail ' + label(t), body, foot: '<button class="btn btn-ghost" data-act="md-close">Tutup</button>' });
  mb.addEventListener('click', (e) => { const pv = e.target.closest('[data-prev]'); if (pv) previewFile(pv.dataset.prev); });
}

// ---------------------------------------------------------------------
// 10. FORM OTOMATIS dari skema (validasi, referensi, unggah berkas terkompresi)
// ---------------------------------------------------------------------
const MEDIA_FIELDS = { Foto: 1, Logo: 1, Sampul: 1, Dokumentasi: 1 };
async function compressImage(file, max = 1600, q = 0.78) {
  const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = URL.createObjectURL(file); });
  const k = Math.min(1, max / Math.max(img.width, img.height));
  const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
  c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
  URL.revokeObjectURL(img.src);
  return c.toDataURL('image/jpeg', q);
}
const readAsDataURL = (file) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(file); });
async function uploadFile(file, kind) {
  if (!/^image\/|application\/pdf/.test(file.type)) throw new Error('Pilih gambar atau PDF');
  const isImg = /^image\//.test(file.type);
  const data = isImg ? await compressImage(file) : await readAsDataURL(file);
  if (data.length > 6 * 1.37 * 1024 * 1024) throw new Error('Ukuran maksimal 6 MB');
  return API.call('upload', { name: file.name.replace(/\.\w+$/, '') + (isImg ? '.jpg' : '.pdf'), mime: isImg ? 'image/jpeg' : 'application/pdf', data, kind }, { write: true });
}

function openForm(t, row, opt = {}) {
  const m = S.boot.meta[t], lv = tableLv(t), isNew = !row;
  const approveOnly = !isNew && lv === 'Setujui';
  const allowed = approveOnly ? ((R().approveFields || {})[t] || []) : null;
  const vals = Object.assign({}, opt.prefill || {}, row || {});
  const fs = m.f.filter((f) => !f.sys && f.t !== 'hide' && !(f.secret && RANK[lv] < 5) && !(f.n === m.key && m.key === 'ID') && !(f.t === 'ro' && isNew) && !(f.t === 'ro' && !vals[f.n]));
  const form = document.createElement('form');
  form.className = 'form cols2'; form.noValidate = true;
  const secretNote = m.f.some((f) => f.secret && RANK[lv] >= 5) ? '<div class="secret-note full"><i class="bi bi-shield-lock"></i><span>Kolom bertanda gembok bersifat rahasia — hanya terlihat oleh peran Guru BK.</span></div>' : '';
  form.innerHTML = secretNote + fs.map((f) => {
    const ro = f.t === 'ro' || (approveOnly && allowed.indexOf(f.n) === -1) || (!isNew && f.n === m.key && m.key !== 'ID');
    const id = 'f_' + f.n, v = vals[f.n] === undefined ? '' : vals[f.n];
    const lab = '<label for="' + id + '">' + esc(label(f.n)) + (f.req && !ro ? ' <span class="req">*</span>' : '') + (f.secret ? ' <i class="bi bi-lock-fill" title="Rahasia"></i>' : '') + '</label>';
    const full = f.t === 'area' || f.t === 'file' ? ' full' : '';
    let inp;
    if (ro) inp = '<input class="inp" id="' + id + '" value="' + esc(f.ref || USER_REF_FIELDS[f.n] ? plainVal(t, f, vals) : (f.t === 'date' ? fmtTgl(v) : v)) + '" readonly>';
    else if (f.t === 'area') inp = '<textarea class="inp" id="' + id + '" name="' + f.n + '" ' + (f.req ? 'required' : '') + '>' + esc(v) + '</textarea>';
    else if (f.t === 'sel') inp = '<select class="inp" id="' + id + '" name="' + f.n + '" ' + (f.req ? 'required' : '') + '><option value="">— pilih —</option>' + f.o.map((o) => '<option ' + (o === v ? 'selected' : '') + ' value="' + esc(o) + '">' + esc(STATUS_TXT[o] && f.n === 'Status' ? o + ' — ' + STATUS_TXT[o] : o) + '</option>').join('') + '</select>';
    else if (f.ref) {
      const type = Object.keys(REF_TABLE_TYPE).find((k) => REF_TABLE_TYPE[k] === f.ref);
      const list = Ref.options(type, { scoped: lv === 'Terbatas' && (type === 'siswa' || type === 'kelas') });
      if (type === 'siswa') {
        const byK = {}; list.forEach((s) => { (byK[s.kelas] = byK[s.kelas] || []).push(s); });
        inp = '<select class="inp" id="' + id + '" name="' + f.n + '" ' + (f.req ? 'required' : '') + '><option value="">— pilih siswa —</option>' + Object.keys(byK).sort((a, b) => Ref.name('kelas', a).localeCompare(Ref.name('kelas', b))).map((k) => '<optgroup label="' + esc(Ref.name('kelas', k) || 'Tanpa kelas') + '">' + byK[k].map((s) => '<option value="' + esc(s.id) + '" ' + (s.id === v ? 'selected' : '') + '>' + esc(s.nama) + (s.nis ? ' (' + esc(s.nis) + ')' : '') + '</option>').join('') + '</optgroup>').join('') + '</select>';
      } else inp = '<select class="inp" id="' + id + '" name="' + f.n + '" ' + (f.req ? 'required' : '') + '><option value="">— pilih —</option>' + list.map((o) => '<option value="' + esc(o.id) + '" ' + (o.id === v ? 'selected' : '') + '>' + esc(o.nama) + '</option>').join('') + (v && !list.some((o) => o.id === v) ? '<option value="' + esc(v) + '" selected>' + esc(Ref.name(type, v)) + '</option>' : '') + '</select>';
    } else if (f.t === 'file') {
      inp = '<div class="filebox"><input type="hidden" name="' + f.n + '" value="' + esc(v) + '">' +
        (v ? '<img class="thumb" src="' + esc(fileUrl(v, 200)) + '" alt="" onerror="this.style.display=\'none\'">' : '') +
        '<label class="btn btn-soft btn-sm"><i class="bi bi-upload"></i> ' + (v ? 'Ganti berkas' : 'Pilih berkas') + '<input type="file" accept="image/*,application/pdf" hidden data-file="' + f.n + '"></label>' +
        (v ? '<button type="button" class="btn btn-ghost btn-sm" data-prev="' + esc(v) + '">Lihat</button>' : '') + '<span class="muted" data-st="' + f.n + '"></span></div><div class="hint">' + (MEDIA_FIELDS[f.n] ? 'Foto dikompres otomatis & disimpan di Gudang Media.' : 'Gambar dikompres otomatis · PDF maks 6 MB.') + '</div>';
    } else {
      const type = { date: 'date', time: 'time', num: 'number', email: 'email', url: 'url', wa: 'tel' }[f.t] || 'text';
      const dv = f.t === 'date' && !v && f.n === 'Tanggal' && isNew ? today() : v;
      inp = '<input class="inp" type="' + type + '" id="' + id + '" name="' + f.n + '" value="' + esc(dv) + '" ' + (f.req ? 'required' : '') + (type === 'number' ? ' inputmode="decimal" step="any"' : '') + (f.t === 'wa' ? ' placeholder="08…"' : '') + '>';
    }
    return '<div class="fld' + full + '">' + lab + inp + '<div class="err" hidden></div></div>';
  }).join('');
  form.addEventListener('change', async (e) => {
    const fi = e.target.closest('[data-file]'); if (!fi || !fi.files[0]) return;
    const n = fi.dataset.file, st = $('[data-st="' + n + '"]', form);
    const kind = MEDIA_FIELDS[n] ? 'media' : (t === 'Terbitan' ? 'terbitan' : (t === 'KonselingBK' ? 'bk' : 'dokumen'));
    st.textContent = 'Mengunggah…'; submitBtn.disabled = true;
    try { const r = await uploadFile(fi.files[0], kind); $('input[name="' + n + '"]', form).value = r.id; st.innerHTML = '<span class="pill ok"><i class="bi bi-check2"></i> Terunggah</span>';
      if (/^image\//.test(fi.files[0].type)) { const box = fi.closest('.filebox'); let im = $('img.thumb', box); if (!im) { im = document.createElement('img'); im.className = 'thumb'; im.alt = ''; box.insertBefore(im, box.children[1]); }
        im.style.display = ''; im.src = URL.createObjectURL(fi.files[0]); } }
    catch (err) { st.innerHTML = '<span class="pill bad">' + esc(err.message) + '</span>'; }
    finally { submitBtn.disabled = false; }
  });
  form.addEventListener('click', (e) => { const pv = e.target.closest('[data-prev]'); if (pv) { e.preventDefault(); previewFile(pv.dataset.prev); } });
  // Kolom bersyarat: tampil / wajib hanya bila pilihan tertentu dipilih
  const cond = FORM_COND[t];
  const nilai = (n) => { const el = $('[name="' + n + '"]', form); return el ? el.value : ''; };
  const terapkan = () => {
    if (!cond) return;
    cond.forEach((c) => c.fields.forEach((n) => {
      const el = $('[name="' + n + '"]', form), fld = el && el.closest('.fld'); if (!fld) return;
      if (c.show) fld.hidden = !c.show(nilai);
      if (c.req) { const w = c.req(nilai); fld.classList.toggle('wajib', w); const lb = $('label', fld); if (lb && !lb.dataset.base) lb.dataset.base = lb.innerHTML; if (lb) lb.innerHTML = lb.dataset.base + (w ? ' <b class="req">*</b>' : ''); }
    }));
  };
  form.addEventListener('change', terapkan); form.addEventListener('input', (e) => { if (e.target.tagName === 'SELECT') terapkan(); });
  setTimeout(terapkan, 0);
  const foot = document.createElement('div');
  foot.innerHTML = '<button type="button" class="btn btn-ghost" data-act="md-close">Batal</button><button type="button" class="btn btn-y" data-save><i class="bi bi-check2"></i> ' + (isNew ? 'Simpan' : 'Simpan Perubahan') + '</button>';
  const submitBtn = $('[data-save]', foot);
  const submit = async () => {
    let ok = true; const out = {};
    $$('[name]', form).forEach((el) => {
      const f = fieldMeta(t, el.name), errEl = el.closest('.fld') && $('.err', el.closest('.fld'));
      let msg = '';
      const val = el.value.trim();
      const fld = el.closest('.fld');
      if (fld && fld.hidden) return;
      if ((f.req || (fld && fld.classList.contains('wajib'))) && !val) msg = 'Wajib diisi';
      else if (f.t === 'email' && val && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(val)) msg = 'Format email tidak valid';
      else if (f.t === 'num' && val && isNaN(+val)) msg = 'Harus angka';
      else if (f.t === 'wa' && val && !/^(\+?62|0)?8\d{7,13}$/.test(val.replace(/[\s-]/g, ''))) msg = 'Nomor WA tidak valid';
      if (errEl) { errEl.hidden = !msg; errEl.textContent = msg; }
      el.classList.toggle('bad', !!msg);
      if (msg) ok = false;
      out[el.name] = val;
    });
    if (!ok) { toast('Periksa kembali isian yang ditandai', 'warn'); return; }
    if (row) out[m.key] = row[m.key];
    else if (m.key !== 'ID' && out[m.key] === undefined) out[m.key] = '';
    Modal.close(); // instant: tutup dulu, baris tampil "Menyimpan"
    try { const saved = await saveRow(t, out); if (opt.onSaved) opt.onSaved(saved); }
    catch (e) { openForm(t, row, Object.assign({}, opt, { prefill: out })); }
  };
  submitBtn.addEventListener('click', submit);
  form.addEventListener('submit', (e) => { e.preventDefault(); submit(); });
  form.addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.tagName === 'INPUT' && e.target.type !== 'file') { e.preventDefault(); submit(); } });
  Modal.open({ title: opt.title || ((isNew ? 'Tambah ' : approveOnly ? 'Tindak Lanjut ' : 'Ubah ') + label(t)), body: form, foot, wide: fs.length > 8 });
}

// ---------------------------------------------------------------------
// 11. PORTAL PUBLIK (sebelum login) — ber-cache, instan saat dibuka ulang
// ---------------------------------------------------------------------
function showView(id) { $$('.view').forEach((v) => { v.hidden = v.id !== id; }); window.scrollTo(0, 0); }
async function showPortal(opt = {}) {
  showView('view-portal');
  const cache = Store.get('portal');
  if (cache) renderPortal(cache, opt);
  else $('#view-portal').innerHTML = '<div style="padding:4rem 1rem;text-align:center"><div class="skel" style="max-width:420px;margin:1rem auto;height:28px"></div><div class="skel" style="max-width:300px;margin:auto"></div></div>';
  try {
    const d = await API.call('portal', {}, { silent: !!cache });
    if (!cache || cache.v !== d.v || hashStr(JSON.stringify(cache)) !== hashStr(JSON.stringify(d))) { Store.set('portal', d); renderPortal(d, opt); }
  } catch (e) { if (!cache) $('#view-portal').innerHTML = '<div class="verif card"><div class="big">📡</div><h3>Portal belum dapat dimuat</h3><p class="muted">' + esc(e.message) + '</p><button class="btn btn-y" data-act="login">Masuk Aplikasi</button> <button class="btn btn-ghost" data-act="portal">Coba lagi</button></div>'; }
}
function logoHtml(st) { return st.LOGO_URL ? '<img src="' + esc(fileUrl(st.LOGO_URL, 200)) + '" alt="Logo">' : '<i class="bi bi-mortarboard-fill"></i>'; }
function renderPortal(d, opt = {}) {
  S.portal = d;
  const st = d.settings || {}, nama = st.NAMA_MADRASAH || 'Madrasah';
  if (st.WARNA_UTAMA) document.documentElement.style.setProperty('--g9', st.WARNA_UTAMA);
  if (st.WARNA_AKSEN) document.documentElement.style.setProperty('--y5', st.WARNA_AKSEN);
  const navMap = { program: 'Program', berita: 'Berita', prestasi: 'Prestasi', karya: 'Jurnalistik', mitra: 'Mitra' };
  const psb = st.PSB_URL ? '<a class="btn btn-y btn-sm" href="' + esc(st.PSB_URL) + '" target="_blank" rel="noopener">' + esc(st.PSB_LABEL || 'PSB') + '</a>' : '';
  const sec = {
    hero: () => {
      const sl = (d.slider || [])[0] || {};
      const foto = sl.Foto || st.HERO_FOTO;
      const pts = String(st.HERO_POIN || '').split('|').filter(Boolean);
      const kartu = String(st.HERO_KARTU || 'Ya').trim().toLowerCase() !== 'tidak';
      return '<section class="hero' + (kartu ? '' : ' solo') + '" id="pt-hero">' + (foto ? '<div class="hero-bg" style="background-image:url(\'' + esc(fileUrl(foto, 1800)) + '\')"></div>' : '') +
        '<div class="pt-in"><div><span class="hero-label">' + esc(st.HERO_LABEL || 'PORTAL RESMI MADRASAH') + '</span>' +
        '<h2>' + esc(sl.Judul || st.HERO_JUDUL || 'Selamat Datang') + '<span>' + esc(st.HERO_JUDUL_AKSEN || '') + '</span></h2>' +
        '<p>' + esc(sl.Subjudul || st.HERO_SUBJUDUL || '') + '</p>' +
        '<div class="hero-btns">' + (st.PSB_URL ? '<a class="btn btn-y" href="' + esc(sl.Tautan || st.PSB_URL) + '" target="_blank" rel="noopener">' + esc(sl.TeksTombol || 'Daftar PSB Sekarang') + ' <i class="bi bi-arrow-right"></i></a>' : '') +
        (st.PROFIL_URL ? '<a class="btn btn-ghost" href="' + esc(st.PROFIL_URL) + '" target="_blank" rel="noopener"><i class="bi bi-bank"></i> Profil Madrasah</a>' : '<button class="btn btn-ghost" data-scroll="pt-program"><i class="bi bi-bank"></i> Profil Madrasah</button>') + '</div>' +
        (pts.length ? '<div class="hero-pts">' + pts.map((p, i) => '<span><i class="bi ' + ['bi-patch-check', 'bi-book', 'bi-shield-check'][i % 3] + '"></i>' + esc(p) + '</span>').join('') + '</div>' : '') + '</div>' +
        (kartu ? '<div class="hero-art"><div class="ha"><b>' + d.statistik.siswa + '</b><small>Siswa aktif belajar</small></div><div class="ha"><b>' + d.statistik.prestasi + '</b><small>Prestasi tercatat</small></div><div class="ha" style="grid-column:1/-1"><b><i class="bi bi-phone"></i> Satu Akun</b><small>Absensi, konseling, surat ber-QR, jurnalistik dalam SIMA Terpadu</small></div></div>' : '') + '</div></section>';
    },
    statistik: () => '<div class="pt-in"><div class="stats">' + [['people', d.statistik.siswa, 'Siswa Aktif'], ['person-badge', d.statistik.ptk, 'Guru & PTK'], ['trophy', d.statistik.prestasi, 'Prestasi Terdata'], ['mortarboard', d.statistik.alumni, 'Alumni Tersebar']]
      .map((x) => '<div class="card stat"><div class="si"><i class="bi bi-' + x[0] + '"></i></div><div><b>' + Number(x[1]).toLocaleString('id-ID') + '</b><small>' + x[2] + '</small></div></div>').join('') + '</div></div>',
    program: () => (d.program || []).length ? '<section class="sec pt-in" id="pt-program"><div class="sec-h"><div><div class="sec-k">Program Unggulan</div><h2>' + esc(st.JUDUL_PROGRAM || 'Program Unggulan') + '</h2><p class="lead">Kurikulum madrasah memadukan pendalaman ilmu agama, riset sains, penguasaan bahasa, dan teknologi terapan.</p></div></div><div class="cards4">' +
      d.program.map((p, i) => '<article class="card pcard"><div class="pimg ' + ['', 'alt1', 'alt2', 'alt3'][i % 4] + '">' + (p.Foto ? '<img src="' + esc(fileUrl(p.Foto, 800)) + '" alt="' + esc(p.Judul) + '" loading="lazy">' : '<i class="bi ' + ['bi-book-half', 'bi-lightbulb', 'bi-translate', 'bi-cpu'][i % 4] + '"></i>') + '</div><div class="pbody"><h4>' + esc(p.Judul) + '</h4><p>' + esc(p.Deskripsi) + '</p></div></article>').join('') + '</div></section>' : '',
    berita: () => (d.berita || []).length ? '<section class="sec pt-in" id="pt-berita"><div class="sec-h"><div><div class="sec-k">Berita & Dokumentasi</div><h2>Kabar Terbaru Madrasah</h2></div></div><div class="cards4">' +
      d.berita.map((b, i) => '<article class="card pcard"><div class="pimg ' + ['alt1', '', 'alt3', 'alt2'][i % 4] + '">' + (b.foto ? '<img src="' + esc(fileUrl(b.foto, 800)) + '" alt="" loading="lazy">' : '<i class="bi bi-camera"></i>') + '</div><div class="pbody"><span class="muted mono">' + esc(fmtTgl(b.tanggal)) + '</span><h4>' + esc(b.judul) + '</h4><p>' + esc(String(b.isi || '').slice(0, 110)) + '</p><button class="more" data-berita="' + esc(b.id) + '">Selengkapnya →</button></div></article>').join('') + '</div></section>' : '',
    pengumuman: () => (d.pengumuman || []).length ? '<section class="sec pt-in" id="pt-pengumuman"><div class="sec-k">Pengumuman</div><div style="display:grid;gap:.7rem;margin-top:.6rem">' +
      d.pengumuman.map((p) => '<div class="card ann"><i class="bi bi-megaphone-fill"></i><div><b>' + esc(p.judul) + '</b><div class="muted" style="font-size:.86rem">' + esc(p.isi) + '</div></div></div>').join('') + '</div></section>' : '',
    prestasi: () => (d.prestasi || []).length ? '<section class="sec pt-in" id="pt-prestasi"><div class="sec-h"><div><div class="sec-k">Prestasi & Lomba</div><h2>Jejak Juara Siswa</h2></div></div><div class="cards4">' +
      d.prestasi.map((p) => '<div class="card pres"><div class="medal"><i class="bi bi-trophy-fill"></i></div><div><b>' + esc(p.juara) + ' · ' + esc(p.lomba) + '</b><div class="muted" style="font-size:.8rem">' + esc(p.siswa) + (p.kelas ? ' (' + esc(p.kelas) + ')' : '') + ' — Tingkat ' + esc(p.tingkat) + '</div></div></div>').join('') + '</div></section>' : '',
    karya: () => ((d.karya || []).length || (d.terbitan || []).length) ? '<section class="sec pt-in" id="pt-karya"><div class="sec-h"><div><div class="sec-k">Karya Jurnalistik</div><h2>Ruang Karya Tim Redaksi</h2><p class="lead">Cerpen, puisi, artikel, majalah, dan buletin karya siswa.</p></div></div><div class="cards4">' +
      (d.terbitan || []).map((x) => '<article class="card pcard"><div class="pimg alt2">' + (x.sampul ? '<img src="' + esc(fileUrl(x.sampul, 700)) + '" alt="" loading="lazy">' : '<i class="bi bi-journal-richtext"></i>') + '</div><div class="pbody"><span class="pill warn">' + esc(x.jenis) + ' ' + esc(x.edisi || '') + '</span><h4>' + esc(x.judul) + '</h4>' + (x.pdf ? '<button class="more" data-pdf="' + esc(x.pdf) + '">Baca PDF →</button>' : '') + '</div></article>').join('') +
      (d.karya || []).map((k) => '<article class="card pcard"><div class="pbody"><span class="pill ok">' + esc(k.jenis) + '</span><h4>' + esc(k.judul) + '</h4><p>' + esc(String(k.isi || '').slice(0, 120)) + '…</p><small class="muted">oleh ' + esc(k.penulis) + '</small><button class="more" data-karya="' + esc(k.id) + '">Baca karya →</button></div></article>').join('') + '</div></section>' : '',
    testimoni: () => (d.testimoni || []).length ? '<section class="sec pt-in" id="pt-testimoni"><div class="sec-k">Testimoni</div><h2>Kata Mereka</h2><div class="cards4">' +
      d.testimoni.map((x) => { const teks = x.Kutipan || x.Kesan || x.Pesan || ''; const lebih = !!(x.Kesan || x.Pesan) || teks.length > 140;
        return '<div class="card testi"><div class="testi-h">' + testiFoto(x, 'avatar') + '<div><b>' + esc(x.Nama) + '</b><div class="muted" style="font-size:.78rem">' + esc(x.Status) + '</div></div></div><p class="testi-q">“' + esc(teks) + '”</p>' +
          (lebih ? '<button class="more" data-testi="' + esc(x.ID) + '">Baca selengkapnya <i class="bi bi-arrow-right"></i></button>' : '') + '</div>'; }).join('') + '</div></section>' : '',
    mitra: () => (d.mitra || []).length ? '<section class="sec pt-in" id="pt-mitra"><div class="sec-k">Mitra & Kerja Sama</div><h2>Dipercaya Lembaga Mitra</h2><div class="mitra">' +
      d.mitra.map((x) => '<div class="card">' + (x.logo ? '<img src="' + esc(fileUrl(x.logo, 120)) + '" alt="" style="height:28px">' : '<i class="bi bi-building-check" style="color:var(--g7)"></i>') + esc(x.nama) + '</div>').join('') + '</div></section>' : '',
    psb: () => st.PSB_URL ? '<div class="pt-in"><div class="cta"><div><h3>' + esc(st.JUDUL_PSB || 'Bergabung Bersama Kami') + '</h3><p>Penerimaan Santri Baru dibuka. Daftar sekarang secara online.</p></div><a class="btn btn-y" href="' + esc(st.PSB_URL) + '" target="_blank" rel="noopener">Mulai Pendaftaran PSB <i class="bi bi-arrow-right"></i></a></div></div>' : ''
  };
  const order = (d.bagian || Object.keys(sec)).filter((k) => sec[k]);
  if (order.indexOf('statistik') > -1 && order.indexOf('hero') > -1 && order.indexOf('statistik') !== order.indexOf('hero') + 1) { order.splice(order.indexOf('statistik'), 1); order.splice(order.indexOf('hero') + 1, 0, 'statistik'); }
  const soc = String(st.MEDSOS || '').split(';').filter(Boolean).map((x) => x.split('|')).filter((x) => x[1]);
  $('#view-portal').innerHTML = '<div class="pt">' +
    (opt.preview ? '<div class="net-bar" style="background:var(--g9);color:#fff"><i class="bi bi-eye"></i> Mode pratinjau portal <button data-act="back-app">Kembali ke aplikasi</button></div>' : '') +
    '<header class="pt-head"><div class="pt-in"><a class="pt-brand" href="javascript:void(0)" data-scroll="pt-hero"><span class="logo-box">' + logoHtml(st) + '</span><span>' + esc(nama) + '<small>SIMA TERPADU</small></span></a>' +
    '<nav class="pt-nav"><button data-scroll="pt-hero">Beranda</button>' + Object.keys(navMap).filter((k) => order.indexOf(k) > -1 && $('#pt-' + k) !== undefined).map((k) => '<button data-scroll="pt-' + k + '">' + navMap[k] + '</button>').join('') + '</nav>' +
    '<div class="pt-acts">' + psb + '<button class="btn btn-g btn-sm" data-act="login"><i class="bi bi-box-arrow-in-right"></i> Login</button></div></div></header>' +
    order.map((k) => sec[k]()).join('') +
    '<footer class="pt-foot"><div class="pt-in"><div class="cols"><div><div class="pt-brand" style="color:#fff"><span class="logo-box">' + logoHtml(st) + '</span><span>' + esc(nama) + '<small>SIMA TERPADU</small></span></div><p style="margin-top:.8rem">' + esc(st.ALAMAT || '') + '</p>' +
    (soc.length ? '<div class="soc">' + soc.map((x) => '<a href="' + esc(x[1]) + '" target="_blank" rel="noopener" aria-label="' + esc(x[0]) + '"><i class="bi bi-' + esc(x[0]) + '"></i></a>').join('') + '</div>' : '') + '</div>' +
    '<div><h5>Jelajahi</h5>' + Object.keys(navMap).filter((k) => order.indexOf(k) > -1).map((k) => '<button class="lnk" data-scroll="pt-' + k + '">' + navMap[k] + '</button>').join('') + '</div>' +
    '<div><h5>Layanan</h5>' + (st.PSB_URL ? '<a href="' + esc(st.PSB_URL) + '" target="_blank" rel="noopener">Pendaftaran PSB</a>' : '') + '<button class="lnk" data-act="login">Login SIMA Terpadu</button>' + (st.KONTAK_WA ? '<a href="https://wa.me/' + esc(String(st.KONTAK_WA).replace(/^0/, '62').replace(/\D/g, '')) + '" target="_blank" rel="noopener">WhatsApp Layanan</a>' : '') + (st.KONTAK_EMAIL ? '<a href="mailto:' + esc(st.KONTAK_EMAIL) + '">' + esc(st.KONTAK_EMAIL) + '</a>' : '') + (st.PETA_URL ? '<a href="' + esc(st.PETA_URL) + '" target="_blank" rel="noopener">Lokasi di Peta</a>' : '') + '</div></div>' +
    '<div class="copy">© ' + new Date().getFullYear() + ' ' + esc(nama) + ' · Ditenagai SIMA Terpadu</div></div></footer></div>';
  document.title = nama + ' — SIMA Terpadu';
}
function testiFoto(x, cls) {
  const ini = '<span class="' + cls + '">' + esc(initials(x.Nama)) + '</span>';
  return x.Foto ? '<span class="' + cls + ' has-img"><img src="' + esc(fileUrl(x.Foto, 300)) + '" alt="' + esc(x.Nama) + '" loading="lazy" onerror="this.parentNode.classList.remove(\'has-img\');this.parentNode.textContent=\'' + esc(initials(x.Nama)) + '\'"></span>' : ini;
}
function portalClick(e) {
  const sc = e.target.closest('[data-scroll]');
  if (sc) { const el = document.getElementById(sc.dataset.scroll); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
  const d = S.portal || {};
  const kb = e.target.closest('[data-karya]');
  if (kb) { const k = (d.karya || []).find((x) => x.id === kb.dataset.karya); if (k) Modal.open({ title: k.judul, body: '<p class="muted">' + esc(k.jenis) + ' · oleh ' + esc(k.penulis) + '</p><div class="naskah-isi">' + esc(k.isi) + '</div>' }); return; }
  const tb = e.target.closest('[data-testi]');
  if (tb) { const x = (d.testimoni || []).find((t) => t.ID === tb.dataset.testi); if (x) Modal.open({ title: 'Testimoni', body: '<div class="testi-m">' + testiFoto(x, 'testi-foto') + '<div><b>' + esc(x.Nama) + '</b><div class="muted">' + esc(x.Status) + '</div></div></div>' +
    (x.Kutipan ? '<blockquote class="testi-kut">“' + esc(x.Kutipan) + '”</blockquote>' : '') +
    [['Kesan', x.Kesan, 'bi-chat-heart'], ['Pesan', x.Pesan, 'bi-send']].filter((k) => k[1]).map((k) => '<div class="testi-sec"><div class="sec-k"><i class="bi ' + k[2] + '"></i> ' + k[0] + '</div><p>' + esc(k[1]) + '</p></div>').join('') }); return; }
  const bb = e.target.closest('[data-berita]');
  if (bb) { const b = (d.berita || []).find((x) => x.id === bb.dataset.berita); if (b) Modal.open({ title: b.judul, body: (b.foto ? '<img class="preview-img" src="' + esc(fileUrl(b.foto, 1400)) + '" alt="">' : '') + '<p class="muted mono">' + esc(fmtTgl(b.tanggal)) + '</p><p>' + esc(b.isi) + '</p>' + ((b.ig || b.reels) && (igEmbed(b.ig) || igEmbed(b.reels)) ? '<div class="ig-grid" style="margin:.8rem 0">' + [b.ig, b.reels].filter((u) => igEmbed(u)).map((u) => '<div class="ig-item"><iframe src="' + esc(igEmbed(u)) + '" loading="lazy" allow="encrypted-media" title="Instagram"></iframe></div>').join('') + '</div>' : '') +
      '<div style="display:flex;gap:.5rem;flex-wrap:wrap">' + (b.album ? '<a class="btn btn-soft" href="' + esc(b.album) + '" target="_blank" rel="noopener"><i class="bi bi-images"></i> Lihat album lengkap</a>' : '') + [[b.ig, 'Foto di Instagram'], [b.reels, 'Reels di Instagram']].filter((x) => x[0]).map((x) => '<a class="btn btn-ghost" href="' + esc(x[0]) + '" target="_blank" rel="noopener"><i class="bi bi-instagram"></i> ' + x[1] + '</a>').join('') + '</div>', wide: !!(b.ig && b.reels) }); return; }
  const pd = e.target.closest('[data-pdf]'); if (pd) previewFile(pd.dataset.pdf, 'Terbitan');
}

// ---------------------------------------------------------------------
// 12. LOGIN, SESI, PERAN
// ---------------------------------------------------------------------
function showLogin(tab = 'masuk', ctx = {}) {
  showView('view-login');
  const st = (S.portal && S.portal.settings) || (Store.get('portal') || {}).settings || {};
  const nama = st.NAMA_MADRASAH || 'Madrasah';
  $('#view-login').innerHTML = '<div class="lg"><div class="lg-left"><button class="back" data-act="portal"><i class="bi bi-arrow-left"></i> Kembali ke Portal Madrasah</button>' +
    '<div class="lg-brand"><span class="logo-box">' + logoHtml(st) + '</span><div><div class="sb-name">' + esc(nama) + '</div><div class="sb-app">SIMA TERPADU</div></div></div>' +
    '<div class="lg-hero"><span class="pill">EKOSISTEM DIGITAL MADRASAH</span><h2>Satu Akun untuk Semua <span>Urusan Madrasah</span></h2><p>Kelola kurikulum, absensi harian, konseling BK, persuratan ber-QR, sarpras, humas, hingga karya jurnalistik siswa dalam satu sesi terintegrasi.</p>' +
    '<div class="lg-feat"><div><i class="bi bi-arrow-left-right"></i><span><b>Ganti Peran Tanpa Logout</b><small>Satu akun dapat merangkap hingga 14 peran tugas madrasah.</small></span></div>' +
    '<div><i class="bi bi-shield-check"></i><span><b>Akses Sesuai Matriks & Privasi BK</b><small>Catatan konseling rahasia terlindungi khusus untuk Guru BK.</small></span></div>' +
    '<div><i class="bi bi-ui-checks"></i><span><b>Terhubung Asesmen & CBT</b><small>Gunakan akun SIMA yang sudah dikenal oleh guru dan siswa.</small></span></div></div></div></div>' +
    '<div class="lg-right"><div class="lg-box"><div class="tabs" style="width:100%"><button class="tab ' + (tab === 'masuk' ? 'on' : '') + '" data-lt="masuk" style="flex:1">Masuk Akun</button><button class="tab ' + (tab === 'peran' ? 'on' : '') + '" data-lt="peran" style="flex:1">Pilih Peran</button><button class="tab ' + (tab === 'lupa' ? 'on' : '') + '" data-lt="lupa" style="flex:1">Lupa Sandi</button></div>' +
    '<div class="card lg-card" id="lg-body"></div></div></div></div>';
  const body = $('#lg-body');
  const tabs = {
    masuk: () => {
      body.innerHTML = '<h3>Masuk ke SIMA Terpadu</h3><p class="muted" style="font-size:.86rem;margin:0 0 1rem">Masukkan username, NIP, atau NIS serta kata sandi akun madrasah Anda.</p>' +
        '<form class="form" id="lg-form" novalidate><div class="fld"><label for="lg-u">Username / NIP / NIS</label><input class="inp" id="lg-u" autocomplete="username" autocapitalize="none" required value="' + esc(Store.get('lastUser') || '') + '"></div>' +
        '<div class="fld"><label for="lg-p" style="display:flex;justify-content:space-between">Kata Sandi <a href="javascript:void(0)" data-lt="lupa" style="font-weight:600">Lupa kata sandi?</a></label><div class="pw-wrap"><input class="inp" id="lg-p" type="password" autocomplete="current-password" required><button type="button" data-pw aria-label="Tampilkan sandi"><i class="bi bi-eye"></i></button></div></div>' +
        '<label class="check"><input type="checkbox" id="lg-r" checked> Ingat sesi di perangkat ini</label><div class="err" id="lg-err" hidden style="color:var(--r6);font-size:.84rem"></div>' +
        '<button class="btn btn-y" id="lg-btn" style="width:100%">Masuk ke Aplikasi <i class="bi bi-arrow-right"></i></button></form>' +
        '<p style="display:flex;justify-content:space-between;font-size:.84rem;margin:1rem 0 0;border-top:1px solid var(--line);padding-top:.9rem"><span class="muted">Calon siswa baru?</span>' + (st.PSB_URL ? '<a href="' + esc(st.PSB_URL) + '" target="_blank" rel="noopener" style="font-weight:700">Buka Portal PSB</a>' : '<a href="javascript:void(0)" data-act="portal" style="font-weight:700">Buka Portal</a>') + '</p>';
      $('[data-pw]', body).onclick = () => { const p = $('#lg-p'); p.type = p.type === 'password' ? 'text' : 'password'; };
      $('#lg-form').onsubmit = async (e) => {
        e.preventDefault();
        const u = $('#lg-u').value.trim(), p = $('#lg-p').value, er = $('#lg-err'), b = $('#lg-btn');
        if (!u || !p) { er.hidden = false; er.textContent = 'Username dan kata sandi wajib diisi.'; return; }
        b.disabled = true; b.innerHTML = '<i class="bi bi-arrow-repeat"></i> Memeriksa…'; er.hidden = true;
        try {
          const d = await API.call('login', { username: u, password: p, ingat: $('#lg-r').checked });
          Store.set('lastUser', u);
          startSession(d, $('#lg-r').checked);
          if (d.roles.length > 1) showLogin('peran', { boot: d }); else enterApp();
        } catch (err) { er.hidden = false; er.textContent = err.message; b.disabled = false; b.innerHTML = 'Masuk ke Aplikasi <i class="bi bi-arrow-right"></i>'; }
      };
    },
    peran: () => {
      if (!S.boot) { body.innerHTML = '<p class="muted">Masuk terlebih dahulu untuk memilih peran.</p>'; return; }
      body.innerHTML = '<h3>Pilih Peran Aktif</h3><p class="muted" style="font-size:.86rem">Akun <b>' + esc(S.boot.user.nama) + '</b> memiliki ' + S.boot.roles.length + ' peran. Anda bisa berganti peran kapan saja tanpa logout.</p>' +
        S.boot.roles.map((r) => '<button class="role-card" data-role="' + esc(r.kode) + '"><i class="bi bi-person-badge"></i><span><b>' + esc(r.nama) + '</b>' + (r.kode === S.boot.role ? ' <span class="pill ok">utama</span>' : '') + '</span></button>').join('');
      body.onclick = async (e) => { const b = e.target.closest('[data-role]'); if (!b) return; await switchRole(b.dataset.role, true); };
    },
    lupa: () => {
      body.innerHTML = '<h3>Lupa Kata Sandi</h3><p class="muted" style="font-size:.88rem">Demi keamanan, kata sandi direset oleh <b>Admin Sistem / Operator TU</b>. Setelah direset, kata sandi sementara = username Anda dan wajib diganti saat login pertama.</p>' +
        (st.KONTAK_WA ? '<a class="btn btn-soft" style="width:100%" href="https://wa.me/' + esc(String(st.KONTAK_WA).replace(/^0/, '62').replace(/\D/g, '')) + '?text=' + encodeURIComponent('Assalamu\'alaikum, saya ingin reset kata sandi SIMA Terpadu. Username: ') + '" target="_blank" rel="noopener"><i class="bi bi-whatsapp"></i> Hubungi Admin via WhatsApp</a>' : '<div class="banner"><i class="bi bi-info-circle"></i> Hubungi operator TU madrasah secara langsung.</div>') +
        '<button class="btn btn-ghost" style="width:100%;margin-top:.6rem" data-lt="masuk">Kembali ke Masuk</button>';
    }
  };
  $('#view-login').onclick = (e) => { const t = e.target.closest('[data-lt]'); if (!t) return; e.preventDefault(); $$('[data-lt].tab').forEach((x) => x.classList.toggle('on', x.dataset.lt === t.dataset.lt)); tabs[t.dataset.lt](); };
  tabs[tab]();
}

function startSession(d, remember) {
  S.token = d.token || S.token; S.boot = d; S.role = d.role;
  const sess = { token: S.token, role: S.role, uid: d.user.id, remember: !!remember };
  if (remember) Store.set('sess', sess); else { Store.del('sess'); try { sessionStorage.setItem(NS + 'sess', JSON.stringify(sess)); } catch (e) { } }
  Store.set('boot:' + d.user.id + ':' + d.role, strip(d));
  if (d.wajibGantiSandi) S.mustChange = true;
}
const strip = (d) => { const o = Object.assign({}, d); delete o.token; return o; };
function readSess() { let s = Store.get('sess'); if (!s) { try { s = JSON.parse(sessionStorage.getItem(NS + 'sess') || 'null'); } catch (e) { } } return s; }
function saveRole() { const s = readSess(); if (s) { s.role = S.role; if (s.remember) Store.set('sess', s); else try { sessionStorage.setItem(NS + 'sess', JSON.stringify(s)); } catch (e) { } } }

async function switchRole(role, enter) {
  try {
    const d = await API.call('gantiPeran', { role });
    S.role = d.role; S.boot = Object.assign({}, d, { token: undefined });
    saveRole(); Store.set('boot:' + d.user.id + ':' + d.role, strip(d));
    S.data = {}; S.pages = {}; S.views.clear(); S.dash = null; S.cur = null; S.hist = [];
    if (enter || $('#view-app').hidden) enterApp(); else { renderShell(); go('beranda', { noHist: true }); }
    toast('Peran aktif: ' + ((d.roles.find((r) => r.kode === d.role) || {}).nama || d.role));
  } catch (e) { toast(e.message, 'bad'); }
}

function sessionEnded(msg) {
  Store.del('sess'); try { sessionStorage.removeItem(NS + 'sess'); } catch (e) { }
  S.token = null; S.boot = null; S.data = {}; S.pages = {}; S.views.clear();
  $('#page').innerHTML = '';
  toast(msg || 'Sesi berakhir', 'warn');
  showLogin();
}
function logout() { confirmBox('Keluar dari SIMA Terpadu?', 'Data tersimpan di perangkat ini akan dibersihkan.', 'Keluar').then((y) => { if (!y) return; Store.prune(); sessionEnded('Anda telah keluar'); }); }

// ---------------------------------------------------------------------
// 13. SHELL APLIKASI, ROUTER (in-memory, tanpa URL), HALAMAN HIDUP
// ---------------------------------------------------------------------
function enterApp() {
  showView('view-app');
  Ref.build();
  S.pages = {}; S.views.clear(); $('#page').innerHTML = ''; S.cur = null; S.hist = [];
  renderShell();
  go('beranda', { noHist: true });
  // Prefetch semua tabel yang bisa diakses (1 round-trip per 10 tabel) saat idle → pindah menu instan
  const all = []; (S.boot.menus || []).forEach((m) => m.tabel.forEach((t) => { if (all.indexOf(t) < 0 && S.boot.meta[t] && !BIG[t]) all.push(t); }));
  (window.requestIdleCallback || ((f) => setTimeout(f, 900)))(() => Data.prefetch(all));
  if (S.mustChange) { S.mustChange = false; setTimeout(() => openProfil(true), 600); }
  Tour.auto();
}
function renderShell() {
  const b = S.boot, st = b.settings || {};
  $('#sb-name').textContent = st.NAMA_MADRASAH || 'Madrasah';
  $('#sb-logo').innerHTML = logoHtml(st);
  if (st.WARNA_UTAMA) document.documentElement.style.setProperty('--g9', st.WARNA_UTAMA);
  $('#sb-nav').innerHTML = b.modules.map((m) => '<button class="sb-link" data-act="go" data-p="' + esc(m.kode) + '"><i class="bi bi-' + esc(m.ikon) + '"></i><span>' + esc(m.label) + '</span></button>').join('');
  $('#role-select').innerHTML = b.roles.map((r) => '<option value="' + esc(r.kode) + '" ' + (r.kode === S.role ? 'selected' : '') + '>' + esc(r.nama) + '</option>').join('');
  $('.role-pick').hidden = b.roles.length < 2;
  $('#av').textContent = initials(b.user.nama);
  $('#av-nama').textContent = b.user.nama;
  $('#av-jab').textContent = (b.roles.find((r) => r.kode === S.role) || {}).nama || b.user.jabatan || '';
  updateBell();
}
function moduleOf(code) { return (S.boot.modules || []).find((m) => m.kode === code); }
function go(page, opt = {}) {
  if (Tour.root && Tour.soft) Tour.end();
  if (!moduleOf(page)) page = 'beranda';
  if (S.cur === page && !opt.menu) { closeSb(); return; }
  if (S.cur && S.cur !== page && !opt.noHist) S.hist.push(S.cur);
  S.cur = page;
  Object.keys(S.pages).forEach((k) => { S.pages[k].hidden = k !== page; });
  let el = S.pages[page];
  const mod = moduleOf(page);
  if (!el) { el = document.createElement('section'); el.className = 'pg'; $('#page').appendChild(el); S.pages[page] = el; (page === 'beranda' ? renderBeranda : renderModule)(mod, el); Tour.modul(mod, el); }
  else { el.hidden = false; revalidateVisible(); if (page === 'beranda') loadDash(el); }
  if (opt.menu && el._show) el._show(opt.menu);
  $('#pg-title').textContent = page === 'beranda' ? 'Dashboard Utama' : mod.label;
  $('#pg-sub').textContent = page === 'beranda' ? (fmtHari() + ' — Ringkasan seluruh modul') : mod.sub;
  $$('#sb-nav .sb-link').forEach((b) => b.classList.toggle('active', b.dataset.p === page));
  $$('.bnav button').forEach((b) => b.classList.toggle('on', b.dataset.p === page));
  closeSb();
  window.scrollTo(0, 0);
}
function goMenu(menu) { const mod = (S.boot.modules || []).find((m) => m.menus.indexOf(menu) > -1); if (mod) go(mod.kode, { menu }); }
function fmtHari() { const d = new Date(); return ['Ahad', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][d.getDay()] + ', ' + fmtTgl(today()); }
function closeSb() { $('#sb').classList.remove('open'); }

// ----- Halaman modul: KPI + tab menu + tabel -----
function renderModule(mod, el) {
  const menus = mod.menus.map((k) => S.boot.menus.find((m) => m.kode === k)).filter(Boolean);
  el.innerHTML = (MODULE_BANNER[mod.kode] ? MODULE_BANNER[mod.kode]() : '') + '<div class="kpis" data-kpi></div><div class="tabs' + (menus.length < 2 ? ' single' : '') + '" role="tablist">' + menus.map((m) => '<button class="tab" role="tab" data-menu="' + esc(m.kode) + '">' + esc(m.label) + '</button>').join('') + '</div><div data-body></div>';
  const body = $('[data-body]', el), mc = {};
  el._show = (code) => {
    $$('.tab[data-menu]', el).forEach((b) => b.classList.toggle('on', b.dataset.menu === code));
    Object.keys(mc).forEach((k) => { mc[k].hidden = k !== code; });
    if (!mc[code]) { const d = document.createElement('div'); body.appendChild(d); mc[code] = d; const m = menus.find((x) => x.kode === code); (MENU_RENDER[code] || renderMenuTables)(m, d); }
    else revalidateVisible();
  };
  $('.tabs', el).addEventListener('click', (e) => { const b = e.target.closest('[data-menu]'); if (b) el._show(b.dataset.menu); });
  el._show(menus[0].kode);
  // KPI modul (dihitung dari cache lokal, diperbarui otomatis saat data berubah)
  const defs = (KPI[mod.kode] || KPI._generic(menus)).filter((k) => k.t.every((t) => tableLv(t) !== 'Tidak'));
  const kEl = $('[data-kpi]', el);
  if (!defs.length) { kEl.hidden = true; return; }
  const v = registerView({ el: kEl, tables: [].concat(...defs.map((d) => d.t)), render: () => {
    kEl.innerHTML = defs.slice(0, 4).map((d) => {
      const rows = d.t.map((t) => (Data.get(t) || {}).rows);
      if (rows.some((r) => !r)) return '<div class="card kpi"><div class="kpi-top">' + esc(d.l) + '<i class="bi bi-' + d.i + '"></i></div><div class="skel" style="width:50%;height:26px"></div><div class="skel" style="width:80%"></div></div>';
      const r = d.f(...rows);
      return '<div class="card kpi"><div class="kpi-top">' + esc(d.l) + '<i class="bi bi-' + d.i + '"></i></div><div class="kpi-row"><span class="kpi-val ' + (r.red ? 'red' : '') + '">' + esc(r.v) + '</span>' + (r.p ? '<span class="pill ' + (r.pc || 'ok') + '">' + esc(r.p) + '</span>' : '') + '</div><div class="kpi-note">' + esc(r.n || '') + '</div></div>';
    }).join('');
  } });
  v.render();
  [...new Set(v.tables)].forEach((t) => { if (!BIG[t]) Data.load(t).catch(() => { }); });
}
function renderMenuTables(m, host) {
  const tables = m.tabel.filter((t) => S.boot.meta[t]);
  if (!tables.length) { host.innerHTML = '<div class="card card-pad empty"><i class="bi bi-info-circle"></i>Menu ini tidak memiliki tabel data.</div>'; return; }
  if (tables.length === 1) { TableView(tables[0], host, TABLE_OPTS[tables[0]] ? TABLE_OPTS[tables[0]]() : {}); return; }
  host.innerHTML = '<div class="subtabs">' + tables.map((t, i) => '<button class="subtab ' + (i ? '' : 'on') + '" data-t="' + t + '">' + esc(TABLE_LABEL[t] || label(t)) + '</button>').join('') + '</div><div data-tb></div>';
  const tb = $('[data-tb]', host), cache = {};
  const show = (t) => {
    $$('.subtab', host).forEach((b) => b.classList.toggle('on', b.dataset.t === t));
    Object.keys(cache).forEach((k) => { cache[k].hidden = k !== t; });
    if (!cache[t]) { const d = document.createElement('div'); tb.appendChild(d); cache[t] = d; TableView(t, d, Object.assign({ title: TABLE_LABEL[t] || label(t) }, TABLE_OPTS[t] ? TABLE_OPTS[t]() : {})); }
    else revalidateVisible();
  };
  host.querySelector('.subtabs').addEventListener('click', (e) => { const b = e.target.closest('[data-t]'); if (b) show(b.dataset.t); });
  show(tables[0]);
}
const TABLE_LABEL = {
  PTK: 'Guru & PTK', TahunAjaran: 'Tahun Ajaran', JadwalPelajaran: 'Jadwal Pelajaran', KalenderAkademik: 'Kalender Akademik', JurnalMengajar: 'Jurnal Mengajar', PerangkatAjar: 'Perangkat Ajar',
  EventLomba: 'Event Lomba', DelegasiLomba: 'Delegasi Lomba', AnggotaEkskul: 'Anggota Ekskul', PengurusOrganisasi: 'Susunan Pengurus', KegiatanOrganisasi: 'Kegiatan & LPJ',
  PanggilanOrtu: 'Panggilan Ortu', HomeVisit: 'Home Visit', LaporanKBM: 'Laporan KBM', SiswaTerlambat: 'Siswa Terlambat', IzinKeluarKBM: 'Izin Keluar KBM', JadwalPiket: 'Jadwal Piket',
  PortalPengaturan: 'Identitas & Hero', PortalBagian: 'Urutan Bagian', PortalSlider: 'Slider', ProgramUnggulan: 'Program Unggulan', BukuTamu: 'Buku Tamu', LaporanKerusakan: 'Laporan Perbaikan',
  SuratMasuk: 'Surat Masuk', MutasiSiswa: 'Mutasi Siswa', TimRedaksi: 'Tim Redaksi', KegiatanRedaksi: 'Kegiatan Redaksi', TiketPengajuan: 'Tiket', ProsesTiket: 'Riwayat Proses',
  PenugasanPeran: 'Penugasan Peran', HakAkses: 'Hak Akses', LogAktivitas: 'Log Aktivitas', CRM_Kontak: 'Kontak', CRM_Interaksi: 'Interaksi', BlastWA: 'Blast WA', AntrianNotif: 'Antrean Notifikasi'
};
const MODULE_BANNER = {
  bk: () => '<div class="banner"><i class="bi bi-shield-lock-fill"></i><span><b>Privasi Konseling Aktif:</b> Catatan sesi konseling BK hanya dapat diakses oleh peran <b>Guru BK</b>. Kepala Sekolah, Kesiswaan, dan Wali Kelas hanya melihat status tindak lanjut.</span><span class="pill dark">Ambang Rujukan: ' + esc((S.boot.settings || {}).AMBANG_RUJUKAN || 50) + ' Poin</span></div>'
};

// ----- Definisi KPI per modul -----
const cnt = (rows, fn) => rows.filter(fn).length;
const KPI = {
  _generic: (menus) => menus.flatMap((m) => m.tabel).filter((t, i, a) => a.indexOf(t) === i && !BIG[t]).slice(0, 4).map((t) => ({ l: TABLE_LABEL[t] || label(t), i: 'collection', t: [t], f: (r) => ({ v: r.length, n: 'Total data tersimpan' }) })),
  master: [
    { l: 'Siswa Aktif', i: 'people', t: ['Siswa'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Aktif').toLocaleString('id-ID'), n: cnt(r, (x) => x.Status === 'Lulus') + ' lulus · ' + cnt(r, (x) => x.Status === 'Pindah') + ' pindah' }) },
    { l: 'Guru & PTK', i: 'person-badge', t: ['PTK'], f: (r) => ({ v: cnt(r, (x) => x.Status !== 'Nonaktif'), n: 'Pendidik & tenaga kependidikan' }) },
    { l: 'Rombel', i: 'grid-3x3-gap', t: ['Kelas'], f: (r) => ({ v: r.length, n: 'X: ' + cnt(r, (x) => x.Tingkat === 'X') + ' · XI: ' + cnt(r, (x) => x.Tingkat === 'XI') + ' · XII: ' + cnt(r, (x) => x.Tingkat === 'XII') }) },
    { l: 'Mata Pelajaran', i: 'book', t: ['Mapel'], f: (r) => ({ v: r.length, n: 'Terhubung ke jadwal & nilai' }) }
  ],
  kurikulum: [
    { l: 'Jadwal Pelajaran', i: 'calendar3', t: ['JadwalPelajaran'], f: (r) => ({ v: r.length, n: 'Jam pelajaran terjadwal' }) },
    { l: 'Perangkat Ajar', i: 'folder-check', t: ['PerangkatAjar'], f: (r) => { const w = cnt(r, (x) => x.StatusCek === 'Menunggu'); return { v: r.length, p: w ? w + ' perlu cek' : 'Lengkap', pc: w ? 'warn' : 'ok', n: 'Modul ajar, ATP, prota' }; } },
    { l: 'Kalender Akademik', i: 'calendar-event', t: ['KalenderAkademik'], f: (r) => ({ v: cnt(r, (x) => (x.Tanggal || '') >= today()), n: 'Agenda akademik mendatang' }) },
    { l: 'Nilai Terinput', i: 'clipboard-data', t: ['Nilai'], f: (r) => ({ v: r.length, n: 'Termasuk nilai asesmen SIMA' }) }
  ],
  kesiswaan: [
    { l: 'Izin Menunggu', i: 'envelope-check', t: ['IzinSiswa'], f: (r) => { const w = cnt(r, (x) => x.Status === 'Menunggu'); return { v: w, p: w ? 'Perlu ACC' : 'Bersih', pc: w ? 'warn' : 'ok', n: cnt(r, (x) => x.Status === 'Disetujui') + ' izin disetujui' }; } },
    { l: 'Prestasi', i: 'trophy', t: ['Prestasi'], f: (r) => ({ v: r.length, p: cnt(r, (x) => x.StatusPublik === 'Tayang') + ' tayang', n: 'Akademik ' + cnt(r, (x) => x.Jenis === 'Akademik') + ' · Non ' + cnt(r, (x) => x.Jenis !== 'Akademik') }) },
    { l: 'Ekstrakurikuler', i: 'dribbble', t: ['Ekskul'], f: (r) => ({ v: r.length, n: 'Ekskul aktif' }) },
    { l: 'Organisasi Siswa', i: 'flag', t: ['Organisasi'], f: (r) => ({ v: r.length, n: r.map((x) => x.Kode || x.Nama).join(' · ') }) }
  ],
  bk: [
    { l: 'Rujukan BK Otomatis', i: 'bell', t: ['RujukanBK'], f: (r) => { const w = cnt(r, (x) => x.Status === 'Menunggu'); return { v: w, red: w > 0, p: '≥ ' + ((S.boot.settings || {}).AMBANG_RUJUKAN || 50) + ' poin', pc: 'bad', n: w + ' menunggu jadwal konseling awal' }; } },
    { l: 'Laporan Poin Bulan Ini', i: 'exclamation-circle', t: ['PoinPelanggaran'], f: (r) => { const m = thisMonth(), n = cnt(r, (x) => String(x.Tanggal).slice(0, 7) === m); return { v: n, p: 'Guru & Piket', pc: 'warn', n: r.reduce((a, x) => a + (String(x.Tanggal).slice(0, 7) === m ? +x.Poin || 0 : 0), 0) + ' poin tercatat bulan ini' }; } },
    { l: 'Panggilan Ortu & Visit', i: 'house-heart', t: ['PanggilanOrtu', 'HomeVisit'], f: (a, b) => ({ v: a.length + b.length, p: 'Surat ber-QR', pc: 'info', n: a.length + ' surat panggilan, ' + b.length + ' home visit' }) },
    { l: 'Konseling Berjalan', i: 'chat-heart', t: ['KonselingBK'], f: (r) => ({ v: cnt(r, (x) => x.Status !== 'Selesai'), p: cnt(r, (x) => x.Status === 'Selesai') + ' selesai', n: 'Isi catatan bersifat rahasia' }) }
  ],
  piket: [
    { l: 'KBM Kosong Hari Ini', i: 'door-open', t: ['LaporanKBM'], f: (r) => { const n = cnt(r, (x) => x.Tanggal === today() && x.Status === 'Kosong'); return { v: n, red: n > 0, n: cnt(r, (x) => x.Tanggal === today()) + ' laporan KBM hari ini' }; } },
    { l: 'Siswa Terlambat', i: 'alarm', t: ['SiswaTerlambat'], f: (r) => ({ v: cnt(r, (x) => x.Tanggal === today()), n: 'Tercatat hari ini' }) },
    { l: 'Izin Keluar KBM', i: 'box-arrow-right', t: ['IzinKeluarKBM'], f: (r) => ({ v: cnt(r, (x) => x.Tanggal === today()), n: cnt(r, (x) => x.Tanggal === today() && !x.JamKembali) + ' belum kembali' }) },
    { l: 'Petugas Piket Hari Ini', i: 'person-check', t: ['JadwalPiket'], f: (r) => { const h = ['Ahad', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'][new Date().getDay()]; const p = r.filter((x) => x.Hari === h).map((x) => Ref.name('ptk', x.GuruID)); return { v: p.length, p: h, pc: 'info', n: p.join(', ') || 'Belum dijadwalkan' }; } }
  ],
  humas: [
    { l: 'Agenda & Pengumuman', i: 'megaphone', t: ['Agenda', 'Pengumuman'], f: (a, p) => ({ v: cnt(a, (x) => (x.Tanggal || '') >= today() || x.Status === 'Tayang') + cnt(p, (x) => !x.TayangSelesai || x.TayangSelesai >= today()), p: 'Aktif Tayang', n: 'Target Semua, Guru & Siswa' }) },
    { l: 'Mitra & MoU Aktif', i: 'patch-check', t: ['Mitra'], f: (r) => { const soon = new Date(Date.now() + 60 * 864e5).toISOString().slice(0, 10); const s = cnt(r, (x) => x.BerlakuSampai && x.BerlakuSampai >= today() && x.BerlakuSampai <= soon); return { v: cnt(r, (x) => !x.BerlakuSampai || x.BerlakuSampai >= today()), p: s ? s + ' segera habis' : 'Aman', pc: s ? 'warn' : 'ok', n: 'Lembaga, kampus & mitra industri' }; } },
    { l: 'Antrean Portal', i: 'broadcast', t: ['AntreanPublikasi'], f: (r) => { const w = cnt(r, (x) => x.Status === 'Diajukan'); return { v: w, p: w ? 'Perlu ACC' : 'Bersih', pc: w ? 'warn' : 'ok', n: cnt(r, (x) => x.Status === 'Tayang') + ' konten sudah tayang' }; } },
    { l: 'Dokumentasi', i: 'camera', t: ['DokumentasiKegiatan'], f: (r) => ({ v: r.length, p: cnt(r, (x) => x.StatusPublik === 'Tayang') + ' tayang', n: 'Foto di Gudang Media & portal' }) }
  ],
  sarpras: [
    { l: 'Inventaris', i: 'box-seam', t: ['Inventaris'], f: (r) => ({ v: r.length, p: cnt(r, (x) => x.Kondisi && x.Kondisi !== 'Baik') + ' rusak', pc: 'warn', n: 'Barang tercatat' }) },
    { l: 'Laporan Perbaikan', i: 'tools', t: ['LaporanKerusakan'], f: (r) => { const w = cnt(r, (x) => x.Status !== 'Selesai'); return { v: w, red: cnt(r, (x) => x.Prioritas === 'Tinggi' && x.Status !== 'Selesai') > 0, p: cnt(r, (x) => x.Prioritas === 'Tinggi' && x.Status !== 'Selesai') + ' prioritas tinggi', pc: 'bad', n: 'Belum selesai ditangani' }; } },
    { l: 'Peminjaman Aktif', i: 'arrow-left-right', t: ['Peminjaman'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Dipinjam' || x.Status === 'Disetujui'), n: cnt(r, (x) => x.Status === 'Diajukan') + ' pengajuan baru' }) },
    { l: 'Pengadaan Menunggu', i: 'cart-check', t: ['Pengadaan'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Diajukan' || x.Status === 'Diproses'), p: 'ACC KS', pc: 'warn', n: cnt(r, (x) => x.Status === 'Disetujui') + ' disetujui' }) }
  ],
  tu: [
    { l: 'Surat Masuk Baru', i: 'inbox', t: ['SuratMasuk'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Baru'), p: 'Perlu disposisi', pc: 'warn', n: r.length + ' surat tahun ini' }) },
    { l: 'Surat Keluar', i: 'send-check', t: ['SuratKeluar'], f: (r) => ({ v: r.length, p: cnt(r, (x) => x.StatusTTD === 'Diajukan') + ' perlu TTD', pc: 'warn', n: cnt(r, (x) => x.StatusTTD === 'Ditandatangani') + ' sudah ber-QR' }) },
    { l: 'Mutasi Siswa', i: 'arrow-repeat', t: ['MutasiSiswa'], f: (r) => ({ v: r.length, n: 'Masuk ' + cnt(r, (x) => x.Jenis === 'Masuk') + ' · Keluar ' + cnt(r, (x) => x.Jenis === 'Keluar') + ' · Lulus ' + cnt(r, (x) => x.Jenis === 'Lulus') }) },
    { l: 'Data Alumni', i: 'mortarboard', t: ['Alumni'], f: (r) => ({ v: r.length, p: r.length ? Math.round(100 * cnt(r, (x) => x.Kelanjutan === 'Kuliah') / r.length) + '% kuliah' : '', n: 'Kelanjutan studi & karier' }) }
  ],
  jurnalistik: [
    { l: 'Naskah Masuk', i: 'file-earmark-text', t: ['Naskah'], f: (r) => ({ v: r.length, p: cnt(r, (x) => x.Status === 'Disunting') + ' disunting', pc: 'warn', n: 'Cerpen, puisi, artikel & berita siswa' }) },
    { l: 'Antrean Tayang Portal', i: 'upload', t: ['AntreanPublikasi'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Diajukan'), p: 'Perlu ACC Waka', pc: 'ok', n: 'Waka Kesiswaan & Waka Humas' }) },
    { l: 'Terbitan PDF', i: 'journal-richtext', t: ['Terbitan'], f: (r) => ({ v: r.length, p: 'Edisi Arsip', pc: 'ok', n: 'Majalah, buletin & antologi' }) },
    { l: 'Anggota Tim Redaksi', i: 'people', t: ['TimRedaksi'], f: (r) => ({ v: r.length, p: 'Aktif', n: 'Siswa redaksi kelas X–XII' }) }
  ],
  layanan: [
    { l: 'Total Tiket Aktif', i: 'ticket-perforated', t: ['TiketPengajuan'], f: (r) => ({ v: cnt(r, (x) => x.Status !== 'Selesai' && x.Status !== 'Ditolak'), p: 'Semua Peran', n: 'Diteruskan ke Sarpras, TU & Admin' }) },
    { l: 'Prioritas Tinggi', i: 'exclamation-lg', t: ['TiketPengajuan'], f: (r) => { const n = cnt(r, (x) => x.Prioritas === 'Tinggi' && x.Status !== 'Selesai'); return { v: n, red: n > 0, p: 'Mendesak', pc: 'bad', n: 'Perlu ditangani segera' }; } },
    { l: 'Sedang Diproses', i: 'hourglass-split', t: ['TiketPengajuan'], f: (r) => ({ v: cnt(r, (x) => x.Status === 'Diproses'), p: 'Berjalan', pc: 'warn', n: cnt(r, (x) => x.Status === 'Diajukan') + ' baru diajukan' }) },
    { l: 'Selesai Bulan Ini', i: 'check2-circle', t: ['TiketPengajuan'], f: (r) => { const s = cnt(r, (x) => x.Status === 'Selesai' && String(x.DiperbaruiPada || x.DibuatPada).slice(0, 7) === thisMonth()); const tot = cnt(r, (x) => String(x.DibuatPada).slice(0, 7) === thisMonth()); return { v: s, p: tot ? Math.round(100 * s / tot) + '% tuntas' : '', n: 'Riwayat proses tersimpan utuh' }; } }
  ],
  pengaturan: [
    { l: 'Akun Pengguna', i: 'people', t: ['Pengguna'], f: (r) => ({ v: cnt(r, (x) => x.Status !== 'Nonaktif'), n: cnt(r, (x) => x.Jenis === 'Siswa') + ' akun siswa redaksi' }) },
    { l: 'Peran', i: 'person-badge', t: ['Peran'], f: (r) => ({ v: cnt(r, (x) => x.Aktif !== 'Tidak'), n: 'Bisa ditambah tanpa kode' }) },
    { l: 'Penugasan', i: 'diagram-3', t: ['PenugasanPeran'], f: (r) => ({ v: r.length, n: 'Satu akun bisa banyak peran' }) },
    { l: 'Menu Aktif', i: 'list-check', t: ['Menu'], f: (r) => ({ v: cnt(r, (x) => x.Aktif !== 'Tidak') + '/' + r.length, n: 'Nyalakan/matikan dari panel' }) }
  ]
};

// ---------------------------------------------------------------------
// 14. BERANDA / DASHBOARD
// ---------------------------------------------------------------------
function renderBeranda(mod, el) {
  el.innerHTML = '<div data-checkin></div><div class="kpis" data-kpi>' + '<div class="card kpi"><div class="skel"></div><div class="skel" style="height:26px;width:50%"></div></div>'.repeat(4) + '</div><div data-insight></div>' +
    '<div class="grid2" style="margin-bottom:1rem"><div class="card card-pad" data-ringkas><h3>Data Siswa & Guru</h3><div class="skel" style="height:5rem"></div></div><div class="card card-pad" data-info><h3>Agenda & Pengumuman</h3><div class="skel" style="height:5rem"></div></div></div>' +
    '<div class="grid2"><div class="card card-pad"><div class="bar"><div class="grow"><h3>Kehadiran Siswa per Bulan</h3><p class="sub">Persentase hadir 6 bulan terakhir</p></div></div><div class="chart-box"><canvas id="c-siswa" aria-label="Grafik kehadiran siswa"></canvas></div></div>' +
    '<div class="card card-pad"><h3>Kehadiran Pegawai & Keterlambatan</h3><p class="sub">Garis % hadir dan batang jumlah terlambat</p><div class="chart-box"><canvas id="c-pegawai"></canvas></div></div>' +
    // grafik poin & prestasi hanya untuk peran yang punya akses ke menunya
    (menuLv('poin') !== 'Tidak' ? '<div class="card card-pad"><h3>Poin Pelanggaran Siswa</h3><p class="sub">Total poin per bulan</p><div class="chart-box"><canvas id="c-poin"></canvas></div></div>' : '') +
    (menuLv('prestasi') !== 'Tidak' ? '<div class="card card-pad"><h3>Prestasi Akademik & Non-Akademik</h3><p class="sub">Perbandingan capaian tingkat Kab/Prov/Nasional</p><div class="chart-box"><canvas id="c-prestasi"></canvas></div></div>' : '') + '</div>' +
    '<div class="card tcard" style="margin-top:1rem"><div class="bar"><div class="grow"><h3>Antrean Persetujuan & Tugas Terbuka</h3><p class="sub" style="margin:0">Disposisi surat, pengadaan sarpras, dan laporan harian yang menunggu tindak lanjut.</p></div>' +
    '<label class="search" style="flex:0 1 240px"><i class="bi bi-search"></i><input type="search" data-tq placeholder="Cari nomor atau modul…"></label><button class="btn btn-soft btn-sm" data-tx="xlsx"><i class="bi bi-file-earmark-spreadsheet"></i> Excel</button><button class="btn btn-g btn-sm" data-tx="pdf"><i class="bi bi-file-earmark-pdf"></i> PDF</button></div><div data-tugas class="tbl-wrap"></div></div>';
  renderCheckin($('[data-checkin]', el));
  $('[data-tq]', el).addEventListener('input', debounce(() => renderTugas(el)));
  el.addEventListener('click', (e) => {
    const x = e.target.closest('[data-tx]'); if (x && S.dash) return exportData(x.dataset.tx, 'Tugas Terbuka', [{ label: 'Nomor', val: (r) => r.no }, { label: 'Modul', val: (r) => r.modul }, { label: 'Perihal', val: (r) => r.perihal }, { label: 'Pengaju', val: (r) => r.pengaju }, { label: 'Status', val: (r) => r.status }], S.dash.tugas);
    const g = e.target.closest('[data-goto]'); if (g) goMenu(g.dataset.goto);
  });
  loadDash(el);
}
async function loadDash(el) {
  const key = 'dash:' + S.boot.user.id + ':' + S.role;
  const c = S.dash || Store.get(key);
  if (c) drawDash(el, c);
  if (c && S.dash && Date.now() - (S.dash._ts || 0) < 30000) return;
  try { const d = await API.call('dashboard', {}, { silent: !!c }); d._ts = Date.now(); S.dash = d; Store.set(key, d); drawDash(el, d); updateBell(); }
  catch (e) { if (!c) $('[data-kpi]', el).innerHTML = '<div class="card card-pad empty" style="grid-column:1/-1"><i class="bi bi-cloud-slash"></i>' + esc(e.message) + '</div>'; }
}
function drawDash(el, d) {
  S.dash = d;
  const k = d.kpi;
  $('[data-kpi]', el).innerHTML = [
    ['Kehadiran Siswa', 'person-check', k.hadirSiswa === null ? '—' : k.hadirSiswa + '%', k.hadirSiswaN ? k.hadirSiswaN.toLocaleString('id-ID') + ' Hadir' : 'Belum diisi', 'ok', k.sakitIzin + ' izin/sakit, ' + k.alpa + ' alpa (notifikasi WA terkirim)'],
    ['Kehadiran Pegawai', 'briefcase', k.hadirPegawai === null ? '—' : k.hadirPegawai + '%', k.hadirPegawaiN + '/' + k.ptkAktif + ' Hadir', 'ok', k.terlambatHariIni + ' pegawai terlambat hari ini'],
    ['Menunggu Persetujuan', 'hourglass-split', k.menunggu, k.menunggu ? 'Perlu tindakan' : 'Bersih', k.menunggu ? 'warn' : 'ok', 'Surat, pengadaan, publikasi & laporan'],
    ['Rujukan BK & Piket', 'exclamation-triangle', k.rujukan, k.rujukan || k.kbmKosong ? 'Prioritas' : 'Aman', k.rujukan || k.kbmKosong ? 'bad' : 'ok', k.rujukan + ' rujukan poin otomatis, ' + k.kbmKosong + ' jam KBM kosong']
  ].map((x, i) => '<div class="card kpi"><div class="kpi-top">' + x[0] + '<i class="bi bi-' + x[1] + '"></i></div><div class="kpi-row"><span class="kpi-val ' + (i === 3 && x[2] > 0 ? 'red' : '') + '">' + esc(x[2]) + '</span><span class="pill ' + x[4] + '">' + esc(x[3]) + '</span></div><div class="kpi-note">' + esc(x[5]) + '</div></div>').join('');
  $('[data-insight]', el).innerHTML = '<div class="insight"><i class="bi bi-stars"></i><div><b>Analisis Otomatis</b><div>' + esc(d.insight) + '</div></div></div>';
  renderTugas(el);
  drawRingkas(el, d);
  drawCharts(d.grafik);
}
function drawRingkas(el, d) {
  const r = d.ringkas, rk = $('[data-ringkas]', el), inf = $('[data-info]', el);
  if (rk && r) {
    const mx = Math.max(1, ...r.perKelas.map((k) => k.n));
    rk.innerHTML = '<div class="bar"><div class="grow"><h3>Data Siswa & Guru</h3><p class="sub">Siswa dan PTK berstatus aktif</p></div>' + (menuLv('master') !== 'Tidak' ? '<button class="btn btn-ghost btn-sm" data-goto="master">Data Master <i class="bi bi-arrow-right"></i></button>' : '') + '</div>' +
      '<div class="rk-angka"><div><b>' + r.siswa + '</b><span>Siswa aktif</span><small>L ' + r.siswaL + ' · P ' + r.siswaP + '</small></div><div><b>' + r.ptk + '</b><span>Guru & PTK</span><small>L ' + r.ptkL + ' · P ' + r.ptkP + '</small></div><div><b>' + r.kelas + '</b><span>Rombel</span><small>' + r.perKelas.filter((k) => k.kelas !== 'Tanpa kelas').length + ' terisi</small></div></div>' +
      (r.perKelas.length ? '<div class="rk-kelas">' + r.perKelas.map((k) => '<div class="rk-row"><span>' + esc(k.kelas) + '</span><i><em style="width:' + Math.round(100 * k.n / mx) + '%"></em></i><b>' + k.n + '</b></div>').join('') + '</div>' : '');
  }
  if (inf) {
    const ag = d.agenda || [], pg = d.pengumuman || [];
    inf.innerHTML = '<div class="bar"><div class="grow"><h3>Agenda & Pengumuman</h3><p class="sub">Dari Humas · agenda terdekat dan pengumuman yang sedang tayang</p></div>' + (menuLv('agenda') !== 'Tidak' ? '<button class="btn btn-ghost btn-sm" data-goto="agenda">Lihat semua <i class="bi bi-arrow-right"></i></button>' : '') + '</div>' +
      (ag.length ? '<div class="ag-list">' + ag.map((a) => { const t = a.tanggal || ''; return '<div class="ag-item"><div class="ag-tgl"><b>' + Number(t.slice(8, 10)) + '</b><span>' + (BULAN[+t.slice(5, 7) - 1] || '') + '</span></div><div><b>' + esc(a.judul) + '</b><small>' + esc([a.selesai && a.selesai !== a.tanggal ? 's.d. ' + fmtTgl(a.selesai) : '', a.tempat].filter(Boolean).join(' · ')) + '</small></div></div>'; }).join('') + '</div>' : '<p class="muted">Belum ada agenda terdekat.</p>') +
      (pg.length ? '<div class="pg-list">' + pg.map((p) => '<details class="pg-item"><summary><i class="bi bi-megaphone"></i> <b>' + esc(p.judul) + '</b><small>' + esc(fmtTgl(p.tanggal)) + '</small></summary><p>' + esc(p.isi) + '</p></details>').join('') + '</div>' : '');
  }
}
function renderTugas(el) {
  const d = S.dash; if (!d) return;
  const q = ($('[data-tq]', el).value || '').toLowerCase();
  const rows = d.tugas.filter((t) => !q || JSON.stringify(t).toLowerCase().indexOf(q) > -1);
  $('[data-tugas]', el).innerHTML = rows.length ? '<table class="tbl"><thead><tr><th>Nomor</th><th>Modul</th><th>Perihal</th><th>Pengaju</th><th>Status</th><th class="act">Aksi</th></tr></thead><tbody>' +
    rows.map((t) => '<tr><td class="first" data-l="Nomor"><span class="mono">' + esc(t.no) + '</span></td><td data-l="Modul">' + esc(t.modul) + '</td><td data-l="Perihal"><b>' + esc(t.perihal) + '</b></td><td data-l="Pengaju">' + esc(t.pengaju) + '</td><td data-l="Status">' + pill(t.status) + '</td><td class="act"><button class="btn btn-y btn-xs" data-goto="' + esc(t.aksi) + '">Tindak lanjut</button></td></tr>').join('') + '</tbody></table>'
    : '<div class="empty"><i class="bi bi-check2-all"></i>Tidak ada tugas yang menunggu. Semua beres!</div>';
}
async function drawCharts(g) {
  try { await loadScript(LIB.chart); } catch (e) { return; }
  const dark = document.documentElement.dataset.theme === 'dark';
  Chart.defaults.font.family = getComputedStyle(document.body).fontFamily;
  Chart.defaults.color = dark ? '#9FB3A8' : '#5F6E66';
  const grid = dark ? 'rgba(255,255,255,.07)' : 'rgba(15,61,46,.07)';
  const lbl = g.bulan.map((b) => BULAN[+b.slice(5) - 1]);
  const G = dark ? '#3FAE82' : '#1F6B4F', Y = '#F5C531', RD = dark ? '#E0675A' : '#C0392B', DG = dark ? '#8FDDB9' : '#0F3D2E';
  const base = (extra = {}) => Object.assign({ responsive: true, maintainAspectRatio: false, animation: { duration: 350 }, plugins: { legend: { display: false }, tooltip: { padding: 10, cornerRadius: 10 } }, scales: { x: { grid: { display: false } }, y: { grid: { color: grid }, beginAtZero: false } } }, extra);
  S.charts = S.charts || {};
  const mk = (id, cfg) => { const c = document.getElementById(id); if (!c) return; if (S.charts[id]) S.charts[id].destroy(); S.charts[id] = new Chart(c, cfg); };
  mk('c-siswa', { type: 'line', data: { labels: lbl, datasets: [{ label: '% hadir', data: g.hadirSiswa, borderColor: DG, backgroundColor: DG, tension: .35, pointRadius: 4, spanGaps: true }] }, options: base({ scales: { x: { grid: { display: false } }, y: { grid: { color: grid }, suggestedMin: 80, suggestedMax: 100, ticks: { callback: (v) => v + '%' } } } }) });
  mk('c-pegawai', { data: { labels: lbl, datasets: [{ type: 'line', label: '% hadir', data: g.hadirPegawai, borderColor: DG, backgroundColor: DG, yAxisID: 'y', tension: .3, pointRadius: 3, spanGaps: true }, { type: 'bar', label: 'Terlambat', data: g.terlambat, backgroundColor: Y, borderRadius: 6, yAxisID: 'y1', maxBarThickness: 26 }] },
    options: base({ plugins: { legend: { display: true, position: 'top', align: 'end', labels: { boxWidth: 10, usePointStyle: true } } }, scales: { x: { grid: { display: false } }, y: { grid: { color: grid }, suggestedMin: 80, suggestedMax: 100, ticks: { callback: (v) => v + '%' } }, y1: { position: 'right', grid: { display: false }, beginAtZero: true, ticks: { precision: 0 } } } }) });
  mk('c-poin', { type: 'bar', data: { labels: lbl, datasets: [{ label: 'Poin', data: g.poin, backgroundColor: RD, borderRadius: 8, maxBarThickness: 34 }] }, options: base({ scales: { x: { grid: { display: false } }, y: { grid: { color: grid }, beginAtZero: true } } }) });
  mk('c-prestasi', { type: 'bar', data: { labels: g.prestasiTingkat.map((x) => x[0]), datasets: [{ label: 'Akademik', data: g.prestasiTingkat.map((x) => x[1]), backgroundColor: G, borderRadius: 6, maxBarThickness: 30 }, { label: 'Non-Akademik', data: g.prestasiTingkat.map((x) => x[2]), backgroundColor: Y, borderRadius: 6, maxBarThickness: 30 }] },
    options: base({ plugins: { legend: { display: true, position: 'top', align: 'end', labels: { boxWidth: 10, usePointStyle: true } } }, scales: { x: { grid: { display: false } }, y: { grid: { color: grid }, beginAtZero: true, ticks: { precision: 0 } } } }) });
}
function renderCheckin(host) {
  if (!S.boot.user.ptkId || !S.boot.menus.some((m) => m.kode === 'absenpegawai' && RANK[m.level] >= 3)) { host.innerHTML = ''; return; }
  const k = 'absen:' + S.boot.user.id + ':' + today(), st = Store.get(k);
  host.innerHTML = '<div class="card card-pad checkin" style="margin-bottom:1rem"><span class="circ" style="background:var(--g1);color:var(--g7)"><i class="bi bi-fingerprint"></i></span><div class="grow" style="flex:1"><b>Absensi Pegawai Hari Ini</b><div class="muted" style="font-size:.82rem">' +
    (st ? 'Datang ' + esc(st.jamDatang || '-') + (st.jamPulang ? ' · Pulang ' + esc(st.jamPulang) : '') + ' · ' + pill(st.status) : 'Belum absen. Catat kehadiran Anda dengan satu ketukan.') + '</div></div>' +
    (!st ? '<button class="btn btn-y" data-ci="datang"><i class="bi bi-box-arrow-in-right"></i> Absen Datang</button>' : !st.jamPulang ? '<button class="btn btn-g" data-ci="pulang"><i class="bi bi-box-arrow-right"></i> Absen Pulang</button>' : '<span class="pill ok"><i class="bi bi-check2-all"></i> Lengkap</span>') + '</div>';
  const b = $('[data-ci]', host);
  if (b) b.onclick = async () => {
    b.disabled = true; b.innerHTML = '<i class="bi bi-arrow-repeat"></i> Mencatat…';
    const kirim = (alasan) => API.call('absenPegawai', { mode: b.dataset.ci, alasan }, { write: true });
    try {
      let r;
      try { r = await kirim(''); }
      catch (e1) {
        if (e1.code !== 'PULANG_AWAL') throw e1;
        const alasan = await askText('Pulang lebih awal', e1.message + ' Alasan ini tercatat di Absensi Pegawai.', 'Contoh: mengantar anak berobat', 'Kirim');
        if (!alasan) { renderCheckin(host); return; }
        r = await kirim(alasan);
      }
      Store.set(k, Object.assign(st || {}, r)); toast(r.sudah ? 'Anda sudah absen datang hari ini' : r.pulangAwal ? 'Pulang awal tercatat beserta alasannya' : 'Absensi tercatat: ' + (r.status || '')); Data.stale('AbsensiPegawai'); renderCheckin(host); }
    catch (e) { toast(e.message, 'bad'); b.disabled = false; renderCheckin(host); }
  };
}
function updateBell() {
  const n = S.dash ? S.dash.tugas.length : 0, b = $('#bell-n');
  if (!b) return; b.hidden = !n; b.textContent = n > 99 ? '99+' : n;
}
function openTugas() {
  const d = S.dash;
  if (!d) { go('beranda'); return; }
  const body = document.createElement('div');
  body.innerHTML = d.tugas.length ? '<ul class="list-plain">' + d.tugas.map((t) => '<li><span class="circ" style="background:var(--y1);color:#7A5900"><i class="bi bi-hourglass-split"></i></span><div style="flex:1"><b>' + esc(t.perihal) + '</b><div class="muted" style="font-size:.78rem">' + esc(t.modul) + ' · ' + esc(t.pengaju) + '</div></div><button class="btn btn-y btn-xs" data-goto="' + esc(t.aksi) + '">Buka</button></li>').join('') + '</ul>' : '<div class="empty"><i class="bi bi-check2-all"></i>Tidak ada tugas menunggu.</div>';
  body.onclick = (e) => { const g = e.target.closest('[data-goto]'); if (g) { Modal.close(); goMenu(g.dataset.goto); } };
  Modal.open({ title: 'Tugas Menunggu (' + d.tugas.length + ')', body });
}

// ---------------------------------------------------------------------
// 15. TAMPILAN KHUSUS PER MENU
// ---------------------------------------------------------------------
const MENU_RENDER = {};
const TABLE_OPTS = {};

// ----- Absensi harian per kelas (grid H/S/I/A) -----
MENU_RENDER.absensi = (m, host) => {
  const can = RANK[m.level] >= 3;
  const kelas = Ref.options('kelas', { scoped: m.level === 'Terbatas' && S.role !== 'PIKET' });
  host.innerHTML = '<div class="subtabs"><button class="subtab on" data-v="input">Input Absensi</button><button class="subtab" data-v="riwayat">Riwayat & Rekap</button></div><div data-vin></div><div data-vrw hidden></div>';
  const vin = $('[data-vin]', host), vrw = $('[data-vrw]', host);
  host.querySelector('.subtabs').onclick = (e) => { const b = e.target.closest('[data-v]'); if (!b) return; $$('.subtab', host).forEach((x) => x.classList.toggle('on', x === b)); vin.hidden = b.dataset.v !== 'input'; vrw.hidden = b.dataset.v !== 'riwayat'; if (!vrw.firstChild && b.dataset.v === 'riwayat') TableView('AbsensiSiswa', vrw, { title: 'Riwayat Absensi', add: false }); };
  if (!kelas.length) { vin.innerHTML = '<div class="card card-pad empty"><i class="bi bi-info-circle"></i>Belum ada kelas dalam cakupan Anda. Minta Admin mengisi penugasan wali kelas.</div>'; return; }
  const st = { kelas: Store.get('absK') && kelas.some((k) => k.id === Store.get('absK')) ? Store.get('absK') : kelas[0].id, tgl: today(), jenis: 'Harian', jam: '1', items: {}, dirty: false };
  vin.innerHTML = '<div class="card card-pad" style="margin-bottom:.9rem"><div class="absen-head">' +
    '<div class="fld"><label>Kelas</label><select class="inp" data-k>' + kelas.map((k) => '<option value="' + esc(k.id) + '">' + esc(k.nama) + ' (' + Ref.options('siswa').filter((s) => s.kelas === k.id).length + ' Siswa)</option>').join('') + '</select></div>' +
    '<div class="fld"><label>Tanggal</label><input class="inp" type="date" data-t value="' + st.tgl + '" max="' + today() + '"></div>' +
    '<div class="fld"><label>Jenis Input</label><select class="inp" data-j><option value="Harian">Absensi Harian (Wali Kelas)</option><option value="Mapel">Per Jam Pelajaran</option></select></div>' +
    '<div class="fld" data-jamw hidden><label>Jam ke</label><select class="inp" data-jam>' + [1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((i) => '<option>' + i + '</option>').join('') + '</select></div>' +
    (can ? '<button class="btn btn-soft" data-all><i class="bi bi-check2-all"></i> Semua Hadir</button><button class="btn btn-y" data-save><i class="bi bi-save"></i> Simpan Absensi</button>' : '') + '</div></div>' +
    '<div class="kpis" data-sum></div><div class="card tcard"><div class="tools"><label class="search"><i class="bi bi-search"></i><input type="search" data-q placeholder="Cari nama atau NIS siswa…"></label><button class="btn btn-soft btn-sm" data-xx="xlsx"><i class="bi bi-file-earmark-spreadsheet"></i> Unduh Excel</button><button class="btn btn-g btn-sm" data-xx="pdf"><i class="bi bi-file-earmark-pdf"></i> Unduh PDF</button></div><div class="tbl-wrap" data-grid></div></div>';
  $('[data-k]', vin).value = st.kelas;
  const siswa = () => Ref.options('siswa').filter((s) => s.kelas === st.kelas);
  const ck = () => 'abs:' + st.kelas + ':' + st.tgl + ':' + st.jenis + ':' + (st.jenis === 'Mapel' ? st.jam : '');
  const draw = () => {
    const q = ($('[data-q]', vin).value || '').toLowerCase();
    const list = siswa();
    const n = { H: 0, S: 0, I: 0, A: 0 }; list.forEach((s) => { const it = st.items[s.id]; if (it && n[it.status] !== undefined) n[it.status]++; });
    $('[data-sum]', vin).innerHTML = [['H', 'Hadir', 'var(--g1)', 'var(--g7)'], ['S', 'Sakit', 'var(--g0)', 'var(--g6)'], ['I', 'Izin', 'var(--y1)', '#7A5900'], ['A', 'Alpa — Auto WA', 'var(--r1)', 'var(--r6)']]
      .map((x) => '<div class="card kpi-mini"><div><div class="muted" style="font-size:.78rem;font-weight:700">' + x[1] + ' (' + x[0] + ')</div><div class="kpi-val' + (x[0] === 'A' && n.A ? ' red' : '') + '">' + n[x[0]] + '</div></div><span class="circ" style="background:' + x[2] + ';color:' + x[3] + '">' + x[0] + '</span></div>').join('');
    const rows = list.filter((s) => !q || (s.nama + ' ' + s.nis).toLowerCase().indexOf(q) > -1);
    $('[data-grid]', vin).innerHTML = rows.length ? '<table class="tbl"><thead><tr><th>NIS</th><th>Nama Siswa</th><th>Status Kehadiran</th><th>Keterangan</th><th class="act">Notifikasi Ortu</th></tr></thead><tbody>' + rows.map((s) => {
      const it = st.items[s.id] || {};
      return '<tr data-s="' + esc(s.id) + '"><td data-l="NIS"><span class="mono">' + esc(s.nis) + '</span></td><td class="first" data-l="Nama"><b>' + esc(s.nama) + '</b></td><td data-l="Status"><span class="hsia" role="radiogroup" aria-label="Status ' + esc(s.nama) + '">' + ['H', 'S', 'I', 'A'].map((x) => '<button type="button" data-s="' + x + '" class="' + (it.status === x ? 'on' : '') + '" aria-label="' + STATUS_TXT[x] + '" ' + (can ? '' : 'disabled') + '>' + x + '</button>').join('') + '</span></td>' +
        '<td data-l="Keterangan"><input class="inp" style="min-height:36px;font-size:.84rem" data-ket value="' + esc(it.ket || '') + '" placeholder="' + (it.status === 'A' ? 'Belum ada keterangan' : 'Opsional') + '" ' + (can ? '' : 'readonly') + '></td>' +
        '<td class="act" data-l="Notifikasi">' + (it.status === 'A' ? (it.saved ? '<span class="pill bad">WA Terkirim</span>' : '<span class="pill warn">Akan dikirim</span>') : it.status === 'S' || it.status === 'I' ? '<span class="pill ok">Disetujui Walas</span>' : '<span class="muted">—</span>') + '</td></tr>';
    }).join('') + '</tbody></table>' : '<div class="empty"><i class="bi bi-people"></i>Tidak ada siswa di kelas ini.</div>';
  };
  const loadDay = async () => {
    const key = ck(), cached = Store.get(key);
    st.items = cached || {}; st.dirty = false; draw();
    try {
      const r = await API.call('list', { table: 'AbsensiSiswa', dari: st.tgl, sampai: st.tgl, kelasId: st.kelas }, { silent: !!cached });
      if (key !== ck()) return;
      const items = {};
      r.rows.filter((a) => a.Jenis === st.jenis && (st.jenis !== 'Mapel' || String(a.JamKe) === st.jam)).forEach((a) => { items[a.SiswaID] = { status: a.Status, ket: a.Keterangan, saved: 1 }; });
      if (!st.dirty) { st.items = items; Store.set(key, items); draw(); }
    } catch (e) { if (!cached) toast(e.message, 'bad'); }
  };
  vin.addEventListener('click', async (e) => {
    const b = e.target.closest('.hsia button');
    if (b && can) { const sid = b.closest('tr').dataset.s; st.items[sid] = Object.assign(st.items[sid] || {}, { status: b.dataset.s, saved: 0 }); st.dirty = true; draw(); return; }
    if (e.target.closest('[data-all]')) { siswa().forEach((s) => { if (!st.items[s.id] || !st.items[s.id].status) st.items[s.id] = { status: 'H', saved: 0 }; }); st.dirty = true; draw(); toast('Semua siswa yang belum diisi ditandai Hadir'); return; }
    const x = e.target.closest('[data-xx]');
    if (x) return exportData(x.dataset.xx, 'Absensi ' + Ref.name('kelas', st.kelas) + ' ' + st.tgl, [{ label: 'NIS', val: (s) => s.nis }, { label: 'Nama', val: (s) => s.nama }, { label: 'Status', val: (s) => STATUS_TXT[(st.items[s.id] || {}).status] || '-' }, { label: 'Keterangan', val: (s) => (st.items[s.id] || {}).ket || '' }], siswa());
    const sv = e.target.closest('[data-save]');
    if (sv) {
      const items = siswa().filter((s) => st.items[s.id] && st.items[s.id].status).map((s) => ({ siswaId: s.id, status: st.items[s.id].status, ket: st.items[s.id].ket || '' }));
      if (!items.length) return toast('Belum ada status yang diisi', 'warn');
      const belum = siswa().length - items.length;
      sv.disabled = true; sv.innerHTML = '<i class="bi bi-arrow-repeat"></i> Menyimpan…';
      try {
        const r = await API.call('absensiSimpan', { kelasId: st.kelas, tanggal: st.tgl, jenis: st.jenis, jamKe: st.jam, items }, { write: true });
        items.forEach((i) => { st.items[i.siswaId].saved = 1; }); st.dirty = false; Store.set(ck(), st.items); draw();
        Data.stale('AbsensiSiswa'); S.dash = null;
        toast('Absensi tersimpan (' + r.baru + ' baru, ' + r.ubah + ' diubah)' + (r.alpa ? ' · ' + r.alpa + ' notifikasi WA ortu diantrekan' : '') + (belum ? ' · ' + belum + ' siswa belum diisi' : ''));
      } catch (err) { toast(err.message, 'bad', 5000); }
      finally { sv.disabled = false; sv.innerHTML = '<i class="bi bi-save"></i> Simpan Absensi'; }
    }
  });
  vin.addEventListener('input', (e) => { const k = e.target.closest('[data-ket]'); if (k) { const sid = k.closest('tr').dataset.s; st.items[sid] = Object.assign(st.items[sid] || {}, { ket: k.value, saved: 0 }); st.dirty = true; } if (e.target.matches('[data-q]')) debounce(draw, 200)(); });
  vin.addEventListener('change', (e) => {
    if (e.target.matches('[data-k]')) { st.kelas = e.target.value; Store.set('absK', st.kelas); loadDay(); }
    if (e.target.matches('[data-t]')) { st.tgl = e.target.value || today(); loadDay(); }
    if (e.target.matches('[data-j]')) { st.jenis = e.target.value; $('[data-jamw]', vin).hidden = st.jenis !== 'Mapel'; loadDay(); }
    if (e.target.matches('[data-jam]')) { st.jam = e.target.value; loadDay(); }
  });
  loadDay();
};

// ----- RBAC: matriks hak akses editable -----
MENU_RENDER.rbac = (m, host) => {
  host.innerHTML = '<div class="subtabs"><button class="subtab on" data-v="mx">Matriks Hak Akses</button><button class="subtab" data-v="Peran">Peran</button><button class="subtab" data-v="PenugasanPeran">Penugasan Peran</button><button class="subtab" data-v="Menu">Menu</button></div><div data-c="mx"></div>';
  const panes = { mx: $('[data-c=mx]', host) };
  host.querySelector('.subtabs').onclick = (e) => {
    const b = e.target.closest('[data-v]'); if (!b) return;
    $$('.subtab', host).forEach((x) => x.classList.toggle('on', x === b));
    Object.keys(panes).forEach((k) => { panes[k].hidden = k !== b.dataset.v; });
    if (!panes[b.dataset.v]) { const d = document.createElement('div'); host.appendChild(d); panes[b.dataset.v] = d; TableView(b.dataset.v, d, Object.assign({ title: TABLE_LABEL[b.dataset.v] || b.dataset.v }, b.dataset.v === 'PenugasanPeran' ? { head: '<p class="muted" style="margin:0 0 .6rem;font-size:.84rem">Beri peran ke akun. <b>Cakupan</b> diisi kode/nama kelas untuk wali kelas (mis. <span class="mono">X-1</span>). Guru Piket aktif otomatis sesuai Jadwal Piket.</p>' } : {})); }
  };
  const mx = panes.mx;
  mx.innerHTML = '<div class="card card-pad"><div class="skel"></div><div class="skel"></div></div>';
  const LV = ['Penuh', 'Kelola', 'Setujui', 'Terbatas', 'Lihat', 'Tidak'];
  API.call('matriks').then((d) => {
    const dirty = {};
    mx.innerHTML = '<div class="card card-pad"><div class="bar"><div class="grow"><h3>Matriks Hak Akses</h3><p class="sub" style="margin:0">Ubah level per menu & peran tanpa menyentuh kode. Perubahan berlaku saat pengguna memuat ulang / ganti peran.</p></div><span class="muted" data-n></span><button class="btn btn-y" data-save disabled><i class="bi bi-save"></i> Simpan Perubahan</button></div>' +
      '<div class="mx-wrap"><table class="mx"><thead><tr><th class="mn">Menu / Modul</th>' + d.peran.map((p) => '<th title="' + esc(p.nama) + '">' + esc(p.nama) + '</th>').join('') + '</tr></thead><tbody>' +
      d.menu.map((mn) => '<tr><th class="mn">' + esc(mn.label) + (mn.aktif ? '' : ' <span class="pill bad">nonaktif</span>') + '</th>' + d.peran.map((p) => { const lv = (d.level[p.kode] || {})[mn.kode] || 'Tidak'; return '<td><select class="lv-' + lv + '" data-p="' + esc(p.kode) + '" data-m="' + esc(mn.kode) + '" aria-label="' + esc(mn.label + ' — ' + p.nama) + '">' + LV.map((l) => '<option ' + (l === lv ? 'selected' : '') + '>' + l + '</option>').join('') + '</select></td>'; }).join('') + '</tr>').join('') +
      '</tbody></table></div></div>';
    const sb = $('[data-save]', mx);
    mx.addEventListener('change', (e) => { const s = e.target.closest('select[data-p]'); if (!s) return; s.className = 'lv-' + s.value + ' dirty'; dirty[s.dataset.p + '|' + s.dataset.m] = { peran: s.dataset.p, menu: s.dataset.m, level: s.value }; sb.disabled = false; $('[data-n]', mx).textContent = Object.keys(dirty).length + ' perubahan'; });
    sb.onclick = async () => {
      sb.disabled = true;
      try { const r = await API.call('matriksSimpan', { changes: Object.values(dirty) }, { write: true }); Object.keys(dirty).forEach((k) => delete dirty[k]); $$('select.dirty', mx).forEach((s) => s.classList.remove('dirty')); $('[data-n]', mx).textContent = ''; toast(r.diubah + ' hak akses diperbarui'); }
      catch (e) { toast(e.message, 'bad'); sb.disabled = false; }
    };
  }).catch((e) => { mx.innerHTML = '<div class="card card-pad empty"><i class="bi bi-lock"></i>' + esc(e.message) + '</div>'; });
};

// ----- Akun & pengaturan: pengguna, pengaturan, migrasi, tahun ajaran, log -----
MENU_RENDER.akun = (m, host) => {
  host.innerHTML = '<div class="subtabs"><button class="subtab on" data-v="Pengguna">Akun Pengguna</button><button class="subtab" data-v="Pengaturan">Pengaturan Aplikasi</button><button class="subtab" data-v="migrasi">Migrasi & Tahun Ajaran</button><button class="subtab" data-v="LogAktivitas">Log Aktivitas</button>' + (menuLv('akun') === 'Penuh' ? '<button class="subtab" data-v="rahasia">Kunci & Rahasia</button>' : '') + '</div>';
  const panes = {};
  const show = (k) => {
    $$('.subtab', host).forEach((x) => x.classList.toggle('on', x.dataset.v === k));
    Object.keys(panes).forEach((x) => { panes[x].hidden = x !== k; });
    if (panes[k]) return;
    const d = document.createElement('div'); host.appendChild(d); panes[k] = d;
    if (k === 'Pengguna') TableView('Pengguna', d, { title: 'Akun Pengguna', head: '<div class="bar"><span class="muted grow" style="font-size:.84rem">Sandi awal akun baru = username. Pengguna wajib menggantinya saat login pertama.</span><button class="btn btn-soft btn-sm" data-gen><i class="bi bi-magic"></i> Buat akun PTK otomatis</button></div>' });
    else if (k === 'migrasi') renderMigrasi(d);
    else if (k === 'rahasia') renderRahasia(d);
    else TableView(k, d, { title: TABLE_LABEL[k] || k });
    const g = $('[data-gen]', d);
    if (g) g.onclick = async () => { if (!await confirmBox('Buat akun otomatis?', 'Semua PTK aktif yang belum punya akun akan dibuatkan akun dengan peran Guru (username = NIP).', 'Buat Akun')) return; try { const r = await API.call('akunGenerate', {}, { write: true }); toast(r.dibuat + ' akun dibuat. ' + r.info, '', 6000); Data.stale('Pengguna'); Data.fetch('Pengguna'); } catch (e) { toast(e.message, 'bad'); } };
  };
  host.querySelector('.subtabs').onclick = (e) => { const b = e.target.closest('[data-v]'); if (b) show(b.dataset.v); };
  show('Pengguna');
};
// Kunci rahasia disimpan di Script Properties server. Browser hanya melihat versi tersamar.
async function renderRahasia(d) {
  d.innerHTML = '<div class="card card-pad"><h3><i class="bi bi-shield-lock"></i> Kunci & Rahasia (Script Properties)</h3><p class="sub">Nilai asli tidak pernah dikirim ke browser. Kosongkan kolom = tidak berubah · ketik <code>__HAPUS__</code> = hapus.</p><div data-list class="form"><div class="skel" style="height:6rem"></div></div></div>';
  const draw = (list) => {
    $('[data-list]', d).innerHTML = list.map((x) => '<div class="fld"><label>' + esc(x.label) + ' <span class="pill ' + (x.ada ? 'ok' : '') + '">' + (x.ada ? esc(x.samaran) : 'belum diisi') + '</span></label><input class="inp" type="password" autocomplete="new-password" data-k="' + esc(x.kunci) + '" placeholder="Isi untuk mengganti ' + esc(x.kunci) + '"></div>').join('') +
      '<div style="display:flex;gap:.5rem;flex-wrap:wrap"><button class="btn btn-y" data-simpan><i class="bi bi-save"></i> Simpan</button></div>';
  };
  try { draw(await API.call('rahasiaInfo', {})); } catch (e) { $('[data-list]', d).innerHTML = '<div class="banner">' + esc(e.message) + '</div>'; return; }
  d.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-simpan]'); if (!b) return;
    const nilai = {}; $$('[data-k]', d).forEach((i) => { if (i.value.trim()) nilai[i.dataset.k] = i.value.trim(); });
    if (!Object.keys(nilai).length) return toast('Tidak ada yang diubah', 'warn');
    b.disabled = true;
    try { const r = await API.call('rahasiaSimpan', { nilai }, { write: true }); draw(r.daftar); toast(r.diubah + ' kunci disimpan'); } catch (err) { toast(err.message, 'bad'); } finally { b.disabled = false; }
  });
}
function renderMigrasi(d) {
  d.innerHTML = '<div class="grid2"><div class="card card-pad"><h3><i class="bi bi-arrow-down-up"></i> Migrasi dari SIMA Lama</h3><p class="sub">Spreadsheet lama hanya <b>dibaca</b>. Data dicocokkan berdasarkan nama kolom, aman diulang (tanpa duplikat). Jalankan "Pindai" dulu.</p>' +
    '<div class="form"><div class="fld"><label>ID / URL spreadsheet lama</label><input class="inp" data-src placeholder="https://docs.google.com/spreadsheets/d/…"></div><div class="fld"><label>Data</label><select class="inp" data-tb><option value="Semua">Siswa & PTK</option><option>Siswa</option><option>PTK</option></select></div>' +
    '<div style="display:flex;gap:.5rem;flex-wrap:wrap"><button class="btn btn-soft" data-mg="dry"><i class="bi bi-search"></i> Pindai (dry-run)</button><button class="btn btn-y" data-mg="run"><i class="bi bi-cloud-download"></i> Impor Sekarang</button></div><div data-out></div></div></div>' +
    '<div class="card card-pad"><h3><i class="bi bi-calendar2-check"></i> Tutup Tahun Ajaran</h3><p class="sub">Siswa kelas XII aktif diluluskan, otomatis masuk data <b>Alumni</b> & riwayat mutasi. Kenaikan kelas lain cukup ubah kolom Kelas di Data Master.</p><div style="display:flex;gap:.5rem;flex-wrap:wrap"><button class="btn btn-soft" data-th="dry">Pratinjau</button><button class="btn btn-danger" data-th="run">Luluskan Kelas XII</button></div><div data-out2></div></div></div>';
  d.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-mg]');
    if (b) {
      const src = $('[data-src]', d).value.trim(); if (!src) return toast('Isi ID/URL spreadsheet lama', 'warn');
      if (b.dataset.mg === 'run' && !await confirmBox('Impor data?', 'Data dari spreadsheet lama akan ditambahkan/diperbarui. Aman diulang.', 'Impor')) return;
      b.disabled = true;
      try {
        const r = await API.call('migrasi', { sumber: src, tabel: $('[data-tb]', d).value, dryRun: b.dataset.mg === 'dry' }, { write: b.dataset.mg === 'run' });
        $('[data-out]', d).innerHTML = '<div class="banner" style="margin-top:.8rem"><i class="bi bi-info-circle"></i>' + esc(r.info) + '</div>' + Object.keys(r.hasil).map((k) => { const h = r.hasil[k]; return '<div class="card card-pad" style="margin-top:.5rem"><b>' + esc(k) + '</b> ' + (h.ditemukan === false ? '<span class="pill bad">' + esc(h.info) + '</span>' : '— sheet <span class="mono">' + esc(h.sheet) + '</span><br>' + pill('Tambah ' + h.ditambah) + ' ' + '<span class="pill warn">Perbarui ' + h.diperbarui + '</span> <span class="pill">Lewati ' + h.dilewati + '</span>' + (h.kelasBaru ? ' <span class="pill info">Kelas baru ' + h.kelasBaru + '</span>' : '') + '<div class="muted" style="font-size:.76rem;margin-top:.3rem">Kolom dikenali: ' + esc((h.kolomDikenali || []).join(', ')) + '</div>') + '</div>'; }).join('');
        if (b.dataset.mg === 'run') { ['Siswa', 'PTK', 'Kelas'].forEach((t) => Data.stale(t)); toast('Impor selesai. Muat ulang aplikasi agar daftar siswa di formulir ikut diperbarui.', '', 6000); }
      } catch (err) { toast(err.message, 'bad', 6000); } finally { b.disabled = false; }
    }
    const t = e.target.closest('[data-th]');
    if (t) {
      if (t.dataset.th === 'run' && !await confirmBox('Luluskan seluruh kelas XII?', 'Status siswa XII berubah menjadi Lulus dan dipindah ke data Alumni. Tindakan ini tidak dapat dibatalkan otomatis.', 'Luluskan', true)) return;
      try { const r = await API.call('tutupTahun', { dryRun: t.dataset.th === 'dry' }, { write: t.dataset.th === 'run' }); $('[data-out2]', d).innerHTML = '<div class="banner" style="margin-top:.8rem"><i class="bi bi-info-circle"></i>' + esc(r.info) + '</div>'; } catch (err) { toast(err.message, 'bad'); }
    }
  });
}

// ----- CRM & Notifikasi -----
MENU_RENDER.crm = (m, host) => {
  host.innerHTML = '<div class="subtabs"><button class="subtab on" data-v="CRM_Kontak">Kontak</button><button class="subtab" data-v="BlastWA">Blast WA</button><button class="subtab" data-v="AntrianNotif">Antrean</button><button class="subtab" data-v="CRM_Interaksi">Interaksi</button><button class="subtab" data-v="setel">Pengaturan Notifikasi</button></div>';
  const panes = {};
  const show = (k) => {
    $$('.subtab', host).forEach((x) => x.classList.toggle('on', x.dataset.v === k));
    Object.keys(panes).forEach((x) => { panes[x].hidden = x !== k; });
    if (panes[k]) return;
    const d = document.createElement('div'); host.appendChild(d); panes[k] = d;
    if (k === 'setel') return renderNotifSetel(d);
    if (k === 'CRM_Kontak') return TableView(k, d, { title: 'Kontak', head: '<div class="bar"><span class="muted grow" style="font-size:.84rem">Kontak digabung otomatis dari wali murid, PTK & alumni. Tag, catatan & opt-out buatan Anda tidak ditimpa.</span><button class="btn btn-soft btn-sm" data-sync><i class="bi bi-arrow-repeat"></i> Sinkronkan</button></div>' }) && ($('[data-sync]', d).onclick = async () => { try { const r = await API.call('crmSync', {}, { write: true }); toast(r.baru + ' kontak baru, ' + r.diperbarui + ' diperbarui' + (r.duplikat ? ', ' + r.duplikat + ' nomor duplikat' : '')); Data.stale('CRM_Kontak'); Data.fetch('CRM_Kontak'); } catch (e) { toast(e.message, 'bad'); } });
    if (k === 'BlastWA') return TableView(k, d, { title: 'Blast WA', addLabel: 'Blast Baru', onAdd: openBlast });
    TableView(k, d, { title: TABLE_LABEL[k] || k });
  };
  host.querySelector('.subtabs').onclick = (e) => { const b = e.target.closest('[data-v]'); if (b) show(b.dataset.v); };
  show('CRM_Kontak');
};
function openBlast() {
  const f = document.createElement('form'); f.className = 'form';
  f.innerHTML = '<div class="fld"><label>Judul</label><input class="inp" name="judul" required placeholder="Info rapat wali murid"></div><div class="fld"><label>Sasaran</label><select class="inp" name="sasaran"><option>Semua</option><option>Wali Murid</option><option>PTK</option><option>Alumni</option></select><div class="hint">Atau ketik tag: <span class="mono">tag:komite</span></div></div>' +
    '<div class="fld"><label>Pesan</label><textarea class="inp" name="pesan" required placeholder="Assalamu\'alaikum {nama}, …"></textarea><div class="hint">Variabel: {nama}, {institusi}. Kontak opt-out otomatis dilewati.</div></div>' +
    '<div class="form cols2"><div class="fld"><label>Ukuran batch</label><select class="inp" name="batch"><option>10</option><option selected>20</option><option>50</option></select></div><div class="fld"><label>Jeda antar pesan (detik)</label><input class="inp" type="number" name="jeda" value="5" min="3" max="15"></div></div>';
  const foot = document.createElement('div'); foot.innerHTML = '<button class="btn btn-ghost" data-act="md-close">Batal</button><button class="btn btn-y" data-go><i class="bi bi-send"></i> Mulai Blast</button>';
  $('[data-go]', foot).onclick = async () => {
    const o = Object.fromEntries(new FormData(f)); if (!o.pesan.trim()) return toast('Pesan wajib diisi', 'warn');
    try { const r = await API.call('blastBuat', o, { write: true }); Modal.close(); toast('Blast dimulai ke ' + r.total + ' kontak (dikirim bertahap)'); Data.stale('BlastWA'); Data.fetch('BlastWA'); } catch (e) { toast(e.message, 'bad', 6000); }
  };
  Modal.open({ title: 'Blast WhatsApp', body: f, foot });
}
function renderNotifSetel(d) {
  d.innerHTML = '<div class="card card-pad"><div class="skel"></div></div>';
  API.call('notifInfo').then((n) => {
    const ev = (S.boot.rules || {}).notifEvents || [];
    d.innerHTML = '<div class="grid2"><div class="card card-pad"><h3>Saklar Utama</h3><p class="sub">Pengiriman lewat antrean di latar belakang — aplikasi tetap instan.</p>' +
      '<label class="check"><input type="checkbox" data-sw="waAktif" ' + (n.waAktif ? 'checked' : '') + '> WhatsApp (Fonnte)</label><label class="check"><input type="checkbox" data-sw="emailAktif" ' + (n.emailAktif ? 'checked' : '') + '> Email (kuota tersisa: ' + (n.kuotaEmail === null ? '-' : n.kuotaEmail) + ')</label>' +
      '<div class="fld" style="margin-top:.7rem"><label>Token Fonnte</label><input class="inp" data-token placeholder="' + esc(n.token || 'Belum diisi') + '" autocomplete="off"><div class="hint">Disimpan aman di Script Properties, hanya tampil tersamar. Kosongkan bila tidak diubah.</div></div>' +
      '<div class="fld"><label>Tes kirim ke nomor</label><input class="inp" data-tes placeholder="08…"></div><div style="display:flex;gap:.5rem;margin-top:.6rem"><button class="btn btn-y" data-sv>Simpan</button><button class="btn btn-soft" data-ts>Kirim Tes</button></div>' +
      '<p class="muted" style="font-size:.8rem;margin-top:.8rem">Antrean: ' + n.antrean.antri + ' menunggu · ' + n.antrean.terkirim + ' terkirim · ' + n.antrean.gagal + ' gagal</p></div>' +
      '<div class="card card-pad"><h3>Notifikasi per Kejadian</h3><p class="sub">Pilih kanal untuk setiap kejadian otomatis.</p><table class="tbl"><thead><tr><th>Kejadian</th><th>WA</th><th>Email</th></tr></thead><tbody>' +
      ev.map((e) => { const c = n.matriks[e[0]] || {}; return '<tr><td class="first" data-l="Kejadian">' + esc(e[1]) + '</td><td data-l="WA"><input type="checkbox" data-ev="' + e[0] + '" data-k="wa" ' + (c.wa ? 'checked' : '') + '></td><td data-l="Email"><input type="checkbox" data-ev="' + e[0] + '" data-k="email" ' + (c.email ? 'checked' : '') + '></td></tr>'; }).join('') + '</tbody></table></div></div>';
    const collect = () => { const mx = {}; $$('[data-ev]', d).forEach((c) => { (mx[c.dataset.ev] = mx[c.dataset.ev] || {})[c.dataset.k] = c.checked; }); return { waAktif: $('[data-sw=waAktif]', d).checked, emailAktif: $('[data-sw=emailAktif]', d).checked, matriks: mx, token: $('[data-token]', d).value.trim() || undefined }; };
    $('[data-sv]', d).onclick = async () => { try { await API.call('notifSimpan', collect(), { write: true }); toast('Pengaturan notifikasi tersimpan'); renderNotifSetel(d); } catch (e) { toast(e.message, 'bad'); } };
    $('[data-ts]', d).onclick = async () => { const no = $('[data-tes]', d).value.trim(); if (!no) return toast('Isi nomor tujuan tes', 'warn'); try { const r = await API.call('notifSimpan', Object.assign(collect(), { tesWA: no }), { write: true }); toast('Respon Fonnte: ' + r.tes, '', 7000); } catch (e) { toast(e.message, 'bad'); } };
  }).catch((e) => { d.innerHTML = '<div class="card card-pad empty"><i class="bi bi-lock"></i>' + esc(e.message) + '</div>'; });
}

// ----- Pengaturan Portal: tombol pratinjau -----
MENU_RENDER.portaltampilan = (m, host) => {
  const top = document.createElement('div');
  top.innerHTML = '<div class="banner"><i class="bi bi-window-desktop"></i><span>Atur hero, slider, urutan bagian, program unggulan, testimoni & tautan PSB. Konten berita/prestasi/karya tayang lewat <b>Antrean Publikasi</b>.</span><button class="btn btn-y btn-sm" style="margin-left:auto" data-act="preview-portal"><i class="bi bi-eye"></i> Pratinjau Portal</button></div>';
  host.appendChild(top);
  const d = document.createElement('div'); host.appendChild(d);
  renderMenuTables(m, d);
};

// ----- Pusat layanan: panel riwayat proses -----
MENU_RENDER.layanan = (m, host) => {
  host.innerHTML = '<div class="split side"><div data-l></div><div class="card card-pad" data-r><h3>Riwayat Proses Tiket</h3><p class="sub">Pilih tombol <b>Riwayat</b> pada tiket untuk melihat alur penanganan.</p></div></div>';
  TableView('TiketPengajuan', $('[data-l]', host), { title: 'Tiket', addLabel: 'Ajukan Tiket Baru', extraTables: tableLv('ProsesTiket') !== 'Tidak' ? ['ProsesTiket'] : [] });
  host._riwayat = (row) => showRiwayat(row, $('[data-r]', host));
};
function showRiwayat(row, box) {
  const ps = ((Data.get('ProsesTiket') || {}).rows || []).filter((p) => p.TiketID === row.ID).sort((a, b) => String(a.Waktu).localeCompare(String(b.Waktu)));
  const canProc = RANK[tableLv('ProsesTiket')] >= 5 || row.PJ === S.role;
  box.innerHTML = '<div class="bar"><div class="grow"><small class="muted">Riwayat Proses Tiket</small><h3 class="mono" style="font-size:1rem">' + esc(row.Nomor) + '</h3></div>' + pill(row.Status) + '</div><ul class="timeline">' +
    '<li><span class="dot"><i class="bi bi-check2"></i></span><b>Tiket Diajukan' + (row.Lampiran ? ' + Lampiran' : '') + '</b><small>' + esc(fmtWaktu(row.DibuatPada)) + ' — diteruskan otomatis ke ' + esc(Ref.name('peran', row.PJ) || row.PJ) + '</small><div style="font-size:.84rem;margin-top:.2rem">' + esc(row.Judul) + '</div></li>' +
    ps.map((p) => '<li><span class="dot" style="background:var(--y5);color:var(--g9)"><i class="bi bi-tools"></i></span><b>' + esc(p.StatusBaru || 'Catatan') + '</b><small>' + esc(fmtWaktu(p.Waktu)) + ' — ' + esc(Ref.name('user', p.PetugasID)) + '</small><div style="font-size:.84rem;margin-top:.2rem">' + esc(p.Tindakan) + '</div></li>').join('') +
    (row.Status !== 'Selesai' ? '<li><span class="dot" style="background:var(--line);color:var(--muted)"><i class="bi bi-three-dots"></i></span><b>Selesai & Konfirmasi Pengaju</b><small>Menunggu penyelesaian</small></li>' : '') + '</ul>' +
    (canProc ? '<button class="btn btn-y btn-sm" data-proc style="width:100%"><i class="bi bi-plus-lg"></i> Tambah Proses</button>' : '');
  const b = $('[data-proc]', box);
  if (b) b.onclick = () => openForm('ProsesTiket', null, { prefill: { TiketID: row.ID, StatusBaru: 'Diproses' }, title: 'Proses ' + row.Nomor, onSaved: () => setTimeout(() => showRiwayat(Object.assign({}, row, { Status: ((Data.get('TiketPengajuan') || { rows: [] }).rows.find((x) => x.ID === row.ID) || row).Status }), box), 900) });
  if (window.innerWidth < 1100) box.scrollIntoView({ behavior: 'smooth' });
}

// ----- Tombol aksi tambahan per tabel -----
const ROW_HANDLERS = {
  ig: (row) => openIG(row.Kegiatan, [row.LinkFotoIG, row.LinkReelsIG]),
  ajukan: async (row, t) => { if (!await confirmBox('Ajukan ke Portal?', 'Konten akan masuk antrean dan tayang setelah disetujui Waka ' + (t === 'DokumentasiKegiatan' ? 'Humas' : 'Kesiswaan') + '.', 'Ajukan')) return; try { await API.call('ajukanPortal', { table: t, id: row.ID }, { write: true }); toast('Diajukan ke antrean portal'); Data.stale(t); Data.fetch(t); Data.stale('AntreanPublikasi'); } catch (e) { toast(e.message, 'bad'); } },
  tayang: (row) => putusPublikasi(row, 'Tayang'),
  tolak: (row) => putusPublikasi(row, 'Ditolak'),
  ttd: async (row) => { if (!await confirmBox('Tandatangani surat?', 'Surat "' + row.Perihal + '" akan ditandatangani secara digital dan diberi QR verifikasi.', 'Tandatangani')) return; try { const r = await saveRow('SuratKeluar', { ID: row.ID, StatusTTD: 'Ditandatangani' }, { msg: 'Surat ditandatangani & ber-QR' }); cetakSurat(r); } catch (e) { } },
  cetak: (row) => cetakSurat(row),
  cetakPanggilan: (row) => cetakPanggilan(row),
  riwayat: (row, t, v) => { const h = v.el.closest('[data-l]') && v.el.closest('.split').parentElement; if (h && h._riwayat) h._riwayat(row); else showRiwayatModal(row); },
  baca: (row) => Modal.open({ title: row.Judul, body: '<p class="muted">' + esc(row.Jenis) + ' · oleh ' + esc(Ref.name('user', row.PenulisID)) + '</p><div class="naskah-isi">' + esc(row.Isi) + '</div>' + (row.CatatanPembina ? '<div class="banner" style="margin-top:.8rem"><i class="bi bi-chat-left-text"></i><span><b>Catatan pembina:</b> ' + esc(row.CatatanPembina) + '</span></div>' : '') }),
  reset: async (row) => { if (!await confirmBox('Reset kata sandi?', 'Sandi ' + row.Nama + ' akan direset menjadi username (' + row.Username + ').', 'Reset')) return; try { const r = await API.call('resetSandi', { id: row.ID }, { write: true }); toast(r.info, '', 6000); } catch (e) { toast(e.message, 'bad'); } },
  setujuiIzin: (row) => saveRow('IzinSiswa', { ID: row.ID, Status: 'Disetujui' }, { msg: 'Izin disetujui' }).catch(() => { }),
  tolakIzin: (row) => saveRow('IzinSiswa', { ID: row.ID, Status: 'Ditolak' }, { msg: 'Izin ditolak' }).catch(() => { }),
  konseling: (row) => { if (tableLv('KonselingBK') === 'Tidak' || RANK[tableLv('KonselingBK')] < 5) return toast('Hanya Guru BK yang dapat membuka sesi konseling', 'warn'); openForm('KonselingBK', null, { prefill: { SiswaID: row.SiswaID, JenisLayanan: 'Individu', Status: 'Proses' }, title: 'Buka Konseling', onSaved: () => saveRow('RujukanBK', { ID: row.ID, Status: 'Ditangani' }, { silent: true }).catch(() => { }) }); },
  henti: async (row) => { try { const r = await API.call('blastHenti', { id: row.ID }, { write: true }); toast(r.dibatalkan + ' pesan dibatalkan'); Data.stale('BlastWA'); Data.fetch('BlastWA'); } catch (e) { toast(e.message, 'bad'); } },
  selesai: (row, t) => saveRow(t, { ID: row.ID, Status: 'Selesai' }, { msg: 'Ditandai selesai' }).catch(() => { }),
  kembali: (row) => { const d = new Date(); saveRow('IzinKeluarKBM', { ID: row.ID, JamKembali: String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') }, { msg: 'Siswa tercatat kembali' }).catch(() => { }); }
};
function showRiwayatModal(row) { const box = document.createElement('div'); Modal.open({ title: 'Riwayat ' + row.Nomor, body: box }); showRiwayat(row, box); }
async function putusPublikasi(row, kep) {
  let catatan = '';
  if (kep === 'Ditolak') { catatan = await askText('Tolak publikasi', 'Alasan penolakan (opsional)'); if (catatan === null) return; }
  try { await API.call('publikasiPutus', { id: row.ID, keputusan: kep, catatan }, { write: true }); toast(kep === 'Tayang' ? 'Konten tayang di portal' : 'Konten ditolak'); Data.stale('AntreanPublikasi'); Data.fetch('AntreanPublikasi'); (RELATED.AntreanPublikasi || []).forEach((t) => { if (S.boot.meta[t]) Data.stale(t); }); Store.del('portal'); }
  catch (e) { toast(e.message, 'bad', 5000); }
}
const btnA = (a, icon, txt, cls = 'btn-soft') => '<button class="btn ' + cls + ' btn-xs" data-a="' + a + '"><i class="bi bi-' + icon + '"></i> ' + txt + '</button>';
const canAjukan = (t, r) => RANK[tableLv(t)] >= 3 && (!r.StatusPublik || r.StatusPublik === 'Ditolak') && (tableLv(t) !== 'Terbatas' || isOwn(r));
['DokumentasiKegiatan', 'Prestasi', 'Terbitan'].forEach((t) => { ROW_ACTIONS[t] = (r) => (t === 'DokumentasiKegiatan' && (igEmbed(r.LinkFotoIG) || igEmbed(r.LinkReelsIG)) ? btnA('ig', 'instagram', 'Pratinjau IG', 'btn-ghost') : '') + (canAjukan(t, r) ? btnA('ajukan', 'upload', 'Ajukan Portal', 'btn-y') : ''); });
ROW_ACTIONS.Naskah = (r) => btnA('baca', 'book', 'Baca', 'btn-ghost') + (r.Status === 'Diterima' && canAjukan('Naskah', r) ? btnA('ajukan', 'upload', 'Ajukan Portal', 'btn-y') : '');
ROW_ACTIONS.AntreanPublikasi = (r) => {
  if (r.Status !== 'Diajukan') return '';
  const ok = S.role === 'ADMIN' || (r.Bidang === 'Humas' && S.role === 'HUMAS') || (r.Bidang === 'Kesiswaan' && S.role === 'WAKES');
  return ok ? btnA('tayang', 'check2', 'Tayangkan', 'btn-y') + btnA('tolak', 'x', 'Tolak', 'btn-danger') : '<span class="pill warn">Menunggu Waka ' + esc(r.Bidang) + '</span>';
};
ROW_ACTIONS.SuratKeluar = (r) => (r.StatusTTD === 'Diajukan' && (S.role === 'KS' || S.role === 'ADMIN') ? btnA('ttd', 'pen', 'Tanda Tangani', 'btn-y') : '') + (r.KodeVerifikasi ? btnA('cetak', 'qr-code', 'Cetak QR', 'btn-g') : '');
ROW_ACTIONS.PanggilanOrtu = () => btnA('cetakPanggilan', 'qr-code', 'Cetak Surat', 'btn-g');
ROW_ACTIONS.TiketPengajuan = () => btnA('riwayat', 'clock-history', 'Riwayat', 'btn-ghost');
ROW_ACTIONS.Pengguna = () => menuLv('akun') === 'Penuh' ? btnA('reset', 'key', 'Reset Sandi', 'btn-ghost') : '';
ROW_ACTIONS.IzinSiswa = (r) => r.Status === 'Menunggu' && canEdit('IzinSiswa', r) ? btnA('setujuiIzin', 'check2', 'Setujui', 'btn-y') + btnA('tolakIzin', 'x', 'Tolak', 'btn-danger') : '';
ROW_ACTIONS.RujukanBK = (r) => r.Status === 'Menunggu' && S.role === 'BK' ? btnA('konseling', 'chat-heart', 'Buka Konseling', 'btn-y') : '';
ROW_ACTIONS.BlastWA = (r) => r.Status === 'Berjalan' && RANK[tableLv('BlastWA')] >= 5 ? btnA('henti', 'stop-circle', 'Hentikan', 'btn-danger') : '';
ROW_ACTIONS.Disposisi = (r) => r.KepadaID === S.boot.user.id && r.Status !== 'Selesai' ? btnA('selesai', 'check2', 'Selesai', 'btn-y') : '';
ROW_ACTIONS.IzinKeluarKBM = (r) => !r.JamKembali && r.Tanggal === today() && canEdit('IzinKeluarKBM', r) ? btnA('kembali', 'arrow-return-left', 'Kembali', 'btn-y') : '';
TABLE_OPTS.PoinPelanggaran = () => ({ title: 'Poin & Rujukan Otomatis', addLabel: 'Catat Pelanggaran' });
TABLE_OPTS.TiketPengajuan = () => ({ addLabel: 'Ajukan Tiket Baru' });
TABLE_OPTS.Naskah = () => ({ addLabel: S.role === 'SISWA_RED' ? 'Kirim Naskah Baru' : 'Tambah Naskah' });
TABLE_OPTS.LaporanKBM = () => ({ addLabel: 'Lapor KBM' });
TABLE_OPTS.AbsensiPegawai = () => ({ head: '' });

// ----- Cetak surat ber-QR (jsPDF di browser) -----
async function qrDataUrl(text) { await loadScript(LIB.qr); const q = qrcode(0, 'M'); q.addData(text); q.make(); return q.createDataURL(5, 8); }
function verifUrl(kode) { const base = (S.boot.settings || {}).APP_URL || (location.origin + location.pathname); return base + (base.indexOf('?') > -1 ? '&' : '?') + 'verif=' + kode; }
async function pdfSurat({ nomor, tanggal, tujuan, perihal, isi, kode, ttdNama, jabatan }) {
  await loadScript(LIB.jspdf);
  const st = S.boot.settings || {}, doc = new jspdf.jsPDF({ unit: 'pt', format: 'a4' }), W = 595;
  doc.setFillColor(15, 61, 46); doc.rect(0, 0, W, 8, 'F');
  doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text(String(st.NAMA_MADRASAH || 'Madrasah').toUpperCase(), W / 2, 50, { align: 'center' });
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.text(String(st.ALAMAT || ''), W / 2, 66, { align: 'center' });
  doc.setLineWidth(1.4); doc.line(50, 78, W - 50, 78); doc.setLineWidth(.5); doc.line(50, 81, W - 50, 81);
  doc.setFontSize(10.5);
  [['Nomor', nomor], ['Tanggal', fmtTgl(tanggal)], ['Kepada', tujuan], ['Perihal', perihal]].forEach((r, i) => { doc.text(r[0], 50, 110 + i * 16); doc.text(': ' + (r[1] || '-'), 110, 110 + i * 16); });
  doc.text(doc.splitTextToSize(String(isi || ''), W - 100), 50, 190, { lineHeightFactor: 1.5 });
  const y = 560;
  doc.text(jabatan || 'Kepala Madrasah,', W - 220, y);
  if (kode) { const qr = await qrDataUrl(verifUrl(kode)); doc.addImage(qr, 'PNG', W - 220, y + 10, 86, 86); doc.setFontSize(7.5); doc.text('Ditandatangani secara digital · kode ' + kode, W - 220, y + 108); doc.setFontSize(10.5); }
  doc.setFont('helvetica', 'bold'); doc.text(ttdNama || '', W - 220, y + 128);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(7.5); doc.setTextColor(110); doc.text('Keaslian dokumen dapat diperiksa dengan memindai QR di atas. Dibuat oleh SIMA Terpadu.', 50, 800);
  doc.save((perihal || 'surat').replace(/[^\w ]+/g, '').slice(0, 40) + '.pdf');
}
function namaKS() { const p = Object.values(Ref._m.ptk).find((x) => /kepala/i.test(x.jabatan || '')); return p ? p.nama : ''; }
async function cetakSurat(row) { if (!row.KodeVerifikasi) return toast('Surat belum ditandatangani Kepala Sekolah', 'warn'); try { await pdfSurat({ nomor: row.Nomor, tanggal: row.Tanggal, tujuan: row.Tujuan, perihal: row.Perihal, isi: row.Isi, kode: row.KodeVerifikasi, ttdNama: namaKS() }); toast('PDF surat ber-QR diunduh'); } catch (e) { toast(e.message, 'bad'); } }
async function cetakPanggilan(row) {
  const s = Ref.siswa(row.SiswaID) || {};
  try { await pdfSurat({ nomor: '-', tanggal: row.Tanggal, tujuan: 'Orang Tua/Wali dari ' + (s.nama || ''), perihal: 'Panggilan Orang Tua/Wali', isi: 'Dengan hormat,\nKami mengharap kehadiran Bapak/Ibu orang tua/wali dari ananda ' + (s.nama || '') + ' (' + Ref.name('kelas', s.kelas) + ') di madrasah pada ' + fmtTgl(row.Tanggal) + ' untuk membicarakan: ' + (row.Alasan || '') + '.\n\nAtas perhatian dan kerja samanya kami ucapkan terima kasih.', jabatan: 'Guru BK / Waka Kesiswaan,', ttdNama: S.boot.user.nama }); toast('Surat panggilan diunduh'); } catch (e) { toast(e.message, 'bad'); }
}

// ---------------------------------------------------------------------
// 16. PROFIL, INPUT CEPAT, VERIFIKASI QR
// ---------------------------------------------------------------------
function openProfil(force) {
  const b = S.boot, f = document.createElement('div');
  f.innerHTML = (force ? '<div class="secret-note" style="margin-bottom:.8rem"><i class="bi bi-shield-exclamation"></i><span>Kata sandi Anda masih bawaan (sama dengan username). <b>Wajib diganti</b> demi keamanan.</span></div>' : '') +
    '<div style="display:flex;gap:.8rem;align-items:center;margin-bottom:1rem"><span class="avatar" style="width:52px;height:52px">' + esc(initials(b.user.nama)) + '</span><div><b>' + esc(b.user.nama) + '</b><div class="muted" style="font-size:.82rem">' + esc(b.user.username) + ' · ' + esc(b.roles.map((r) => r.nama).join(', ')) + '</div></div></div>' +
    '<form class="form" data-pw><h3 style="margin:0;font-size:.95rem">Ganti Kata Sandi</h3><div class="fld"><label>Sandi lama</label><input class="inp" type="password" name="lama" autocomplete="current-password" required></div><div class="fld"><label>Sandi baru (min. 6 karakter)</label><input class="inp" type="password" name="baru" minlength="6" autocomplete="new-password" required></div><button class="btn btn-y">Simpan Sandi Baru</button></form>' +
    '<div style="display:flex;gap:.5rem;flex-wrap:wrap;margin-top:1rem;border-top:1px solid var(--line);padding-top:1rem"><button class="btn btn-ghost btn-sm" data-act="theme"><i class="bi bi-moon-stars"></i> Mode Gelap/Terang</button><button class="btn btn-ghost btn-sm" data-act="preview-portal"><i class="bi bi-globe"></i> Lihat Portal</button><button class="btn btn-ghost btn-sm" data-act="tour"><i class="bi bi-signpost-split"></i> Tur Aplikasi</button><button class="btn btn-danger btn-sm" data-act="logout"><i class="bi bi-box-arrow-left"></i> Keluar</button></div><p class="muted" style="font-size:.72rem;margin:.8rem 0 0">' + esc((b.app || {}).nama || 'SIMA Terpadu') + ' v' + esc((b.app || {}).versi || '') + ' · Metode PRO (REST API)</p><button class="btn btn-ghost btn-sm" data-act="keluar-semua" style="margin-top:.5rem"><i class="bi bi-phone-flip"></i> Keluar di semua perangkat</button>';
  $('[data-pw]', f).onsubmit = async (e) => { e.preventDefault(); const o = Object.fromEntries(new FormData(e.target)); try { const r = await API.call('gantiSandi', Object.assign(o, { ingat: !!(readSess() || {}).remember }), { write: true }); if (r.token) { S.token = r.token; const ss = readSess(); if (ss) { ss.token = r.token; if (ss.remember) Store.set('sess', ss); else try { sessionStorage.setItem(NS + 'sess', JSON.stringify(ss)); } catch (x) { } } } toast('Kata sandi diganti · sesi di perangkat lain diakhiri'); Modal.close(); } catch (err) { toast(err.message, 'bad'); } };
  Modal.open({ title: 'Profil & Keamanan', body: f });
}
function openQuick() {
  const items = [['absensi', 'person-check', 'Absensi Kelas', null], ['poin', 'exclamation-octagon', 'Catat Pelanggaran', 'PoinPelanggaran'], ['piket', 'clock-history', 'Laporan KBM', 'LaporanKBM'], ['piket', 'alarm', 'Siswa Terlambat', 'SiswaTerlambat'],
    ['jurnal', 'journal-text', 'Jurnal Mengajar', 'JurnalMengajar'], ['layanan', 'life-preserver', 'Tiket Layanan', 'TiketPengajuan'], ['jurnalistik', 'pen', 'Kirim Naskah', 'Naskah'], ['dokumentasi', 'camera', 'Dokumentasi', 'DokumentasiKegiatan'], ['peminjaman', 'tools', 'Lapor Kerusakan', 'LaporanKerusakan'], ['izin', 'envelope-check', 'Izin Siswa', 'IzinSiswa']]
    .filter((x) => x[3] ? canAdd(x[3]) : RANK[menuLv(x[0])] >= 3);
  const body = document.createElement('div');
  body.innerHTML = items.length ? '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:.6rem">' + items.map((x, i) => '<button class="role-card" style="flex-direction:column;align-items:flex-start;margin:0" data-q="' + i + '"><i class="bi bi-' + x[1] + '"></i><b style="font-size:.86rem">' + x[2] + '</b></button>').join('') + '</div>' : '<div class="empty">Tidak ada input cepat untuk peran ini.</div>';
  body.onclick = (e) => { const b = e.target.closest('[data-q]'); if (!b) return; const x = items[+b.dataset.q]; Modal.close(); if (x[3]) Data.load(x[3]).catch(() => { }).finally(() => openForm(x[3], null)); else goMenu(x[0]); };
  Modal.open({ title: 'Input Cepat', body });
}
async function showVerif(kode) {
  showView('view-verif');
  const el = $('#view-verif');
  el.innerHTML = '<div class="verif card"><div class="skel"></div><div class="skel"></div></div>';
  try {
    const r = await API.call('verifikasi', { kode });
    el.innerHTML = '<div class="verif card">' + (r.valid ? '<div class="big" style="color:var(--g7)"><i class="bi bi-patch-check-fill"></i></div><h2>Dokumen Asli</h2><p class="muted">Surat ini diterbitkan dan ditandatangani secara digital oleh ' + esc(r.lembaga) + '.</p><table class="tbl" style="text-align:left"><tr><td>Nomor</td><td><b class="mono">' + esc(r.nomor) + '</b></td></tr><tr><td>Tanggal</td><td>' + esc(fmtTgl(r.tanggal)) + '</td></tr><tr><td>Perihal</td><td>' + esc(r.perihal) + '</td></tr><tr><td>Kepada</td><td>' + esc(r.tujuan) + '</td></tr></table>'
      : '<div class="big" style="color:var(--r6)"><i class="bi bi-x-octagon-fill"></i></div><h2>Tidak Terverifikasi</h2><p class="muted">Kode QR tidak dikenal. Dokumen mungkin tidak asli atau belum ditandatangani.</p>') +
      '<button class="btn btn-y" style="margin-top:1rem" data-act="portal">Ke Portal Madrasah</button></div>';
  } catch (e) { el.innerHTML = '<div class="verif card"><h3>Gagal memeriksa</h3><p class="muted">' + esc(e.message) + '</p><button class="btn btn-ghost" data-act="portal">Ke Portal</button></div>'; }
}

// ---------------------------------------------------------------------
// 17. EVENT GLOBAL, TEMA, PWA, INISIALISASI
// ---------------------------------------------------------------------
function setTheme(t) { document.documentElement.dataset.theme = t; Store.set('theme', t); const m = document.querySelector('meta[name=theme-color]'); if (m) m.content = t === 'dark' ? '#08110D' : '#0F3D2E'; if (S.dash && S.cur === 'beranda') drawCharts(S.dash.grafik); }
document.addEventListener('click', (e) => {
  const a = e.target.closest('[data-act]'); if (!a) return;
  const act = a.dataset.act;
  if (a.tagName === 'A') e.preventDefault();
  ({
    go: () => go(a.dataset.p),
    'sb-open': () => $('#sb').classList.add('open'),
    'sb-close': closeSb,
    'md-close': () => Modal.close(),
    theme: () => setTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark'),
    logout: () => { Modal.close(); logout(); },
    login: () => { if (S.token && S.boot) enterApp(); else showLogin(); },
    portal: () => showPortal(),
    'preview-portal': () => { Modal.close(); showPortal({ preview: true }); },
    'back-app': () => { showView('view-app'); },
    tugas: openTugas, profil: () => openProfil(false), quick: openQuick, tour: () => { Modal.close(); if (S.cur !== 'beranda') go('beranda'); setTimeout(() => Tour.utama(), 350); },
    retry: () => { revalidateVisible(); if (S.cur === 'beranda') loadDash(S.pages.beranda); },
    'keluar-semua': () => confirmBox('Keluar di semua perangkat?', 'Semua sesi akun ini (HP, laptop lain) akan diakhiri.', 'Keluar Semua', true).then(async (y) => { if (!y) return; try { await API.call('keluarSemua', {}, { write: true }); } catch (e) { } Modal.close(); Store.prune(); sessionEnded('Semua sesi diakhiri'); })
  }[act] || (() => { }))();
});
$('#view-portal').addEventListener('click', portalClick);
$('#modal').addEventListener('click', (e) => { if (e.target.id === 'modal') Modal.close(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#modal').hidden) Modal.close(); });
$('#role-select').addEventListener('change', (e) => switchRole(e.target.value));
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && S.boot && !$('#view-app').hidden) { revalidateVisible(); if (S.cur === 'beranda') loadDash(S.pages.beranda); } });


// ---------------------------------------------------------------------
// TUR PENGENALAN (onboarding) — sorotan elemen + kartu langkah, sesuai peran
//  - Tur utama muncul sekali per akun setelah login pertama (bisa diulang dari Profil / menu kiri)
//  - Petunjuk singkat (tidak menghalangi klik) saat sebuah modul dibuka pertama kali
//  - Tersimpan di perangkat: tour:<uid>:<nama>
// ---------------------------------------------------------------------
const TOUR_VER = 'v1';
const PERAN_TIP = {
  KS: 'Pantau ringkasan semua modul, beri disposisi surat masuk, dan tanda tangani surat keluar ber-QR.',
  WAKUR: 'Kelola jadwal, pantau jurnal mengajar, perangkat ajar, dan nilai.',
  WAKES: 'Pantau kehadiran, prestasi, ekskul & organisasi; setujui konten portal bidang kesiswaan; lihat ringkasan BK.',
  BK: 'Poin pelanggaran memicu rujukan otomatis. Catatan konseling bersifat rahasia dan hanya terlihat oleh BK.',
  HUMAS: 'Kelola agenda, dokumentasi, tampilan portal, mitra, absensi pegawai, serta CRM & notifikasi WhatsApp.',
  SARPRAS: 'Catat inventaris, proses peminjaman, laporan kerusakan, dan pengadaan barang.',
  TU: 'Catat surat masuk & disposisi, buat surat keluar ber-QR, mutasi siswa, dan data alumni.',
  WALAS: 'Isi absensi kelas Anda tiap hari (sekali klik "Semua Hadir"), proses izin, dan pantau siswa kelas Anda.',
  GURU: 'Isi jurnal mengajar & nilai, laporkan pelanggaran, dan ajukan tiket layanan ke bagian mana pun.',
  ADMIN: 'Kelola akun, peran & hak akses tanpa kode, pengaturan aplikasi, kunci rahasia, dan migrasi data.',
  PIKET: 'Peran ini aktif otomatis di hari piket Anda: laporan KBM per jam, siswa terlambat, dan izin keluar.',
  PEMBINA_JUR: 'Bimbing naskah tim redaksi, terbitkan PDF, lalu ajukan karya terbaik ke portal.',
  SISWA_RED: 'Kirim naskah jurnalistik dan pantau statusnya sampai tayang di portal.'
};
const Tour = {
  steps: [], i: 0, name: '', root: null, soft: false,
  key(n) { return 'tour:' + ((S.boot && S.boot.user && S.boot.user.id) || 'x') + ':' + TOUR_VER + ':' + n; },
  seen(n) { return !!Store.get(this.key(n)); },
  mark(n) { Store.set(this.key(n), Date.now()); },
  vis(el) { if (!el) return false; const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0 && getComputedStyle(el).visibility !== 'hidden' && el.offsetParent !== null; },
  pick(sel) { return (Array.isArray(sel) ? sel : [sel]).map((x) => typeof x === 'function' ? x() : $(x)).find((el) => this.vis(el)) || null; },
  start(steps, name, soft) {
    this.end(true);
    this.steps = steps.filter((st) => !st.el || this.pick(st.el)); if (!this.steps.length) return;
    this.i = 0; this.name = name; this.soft = !!soft;
    const r = document.createElement('div'); r.className = 'tour' + (soft ? ' soft' : ''); r.setAttribute('role', 'dialog'); r.setAttribute('aria-modal', soft ? 'false' : 'true'); r.setAttribute('aria-label', 'Tur pengenalan');
    r.innerHTML = '<div class="tour-dim"></div><div class="tour-hole"></div><div class="tour-card" tabindex="-1"><div class="tour-ico"></div><h3 class="tour-t"></h3><div class="tour-b"></div><div class="tour-foot"><span class="tour-dots"></span><span class="tour-btns"></span></div></div>';
    document.body.appendChild(r); this.root = r;
    r.addEventListener('click', (e) => {
      const b = e.target.closest('[data-tour]'); if (!b) return;
      const a = b.dataset.tour;
      if (a === 'next') this.go(1); else if (a === 'prev') this.go(-1); else if (a === 'skip' || a === 'done') this.end();
      else if (a === 'menu' && b.dataset.p) { this.end(); go(b.dataset.p); }
    });
    this._kb = (e) => { if (!this.root) return; if (e.key === 'Escape') { e.stopPropagation(); this.end(); } else if (!this.soft && e.key === 'ArrowRight') this.go(1); else if (!this.soft && e.key === 'ArrowLeft') this.go(-1); };
    this._rs = () => this.place();
    document.addEventListener('keydown', this._kb, true); window.addEventListener('resize', this._rs); window.addEventListener('scroll', this._rs, true);
    this._out = (e) => { if (this.soft && this.root && !e.target.closest('.tour-card')) this.end(); };
    if (soft) document.addEventListener('pointerdown', this._out, true);
    this.show();
  },
  go(d) { const n = this.i + d; if (n < 0) return; if (n >= this.steps.length) return this.end(); this.i = n; this.show(); },
  show() {
    const st = this.steps[this.i], r = this.root, last = this.i === this.steps.length - 1;
    if (st.before) try { st.before(); } catch (e) { }
    $('.tour-ico', r).innerHTML = st.icon ? '<i class="bi bi-' + st.icon + '"></i>' : ''; $('.tour-ico', r).hidden = !st.icon;
    $('.tour-t', r).textContent = st.title;
    $('.tour-b', r).innerHTML = st.html;
    $('.tour-dots', r).innerHTML = this.steps.length > 1 ? this.steps.map((x, k) => '<i class="' + (k === this.i ? 'on' : k < this.i ? 'past' : '') + '"></i>').join('') + '<small>' + (this.i + 1) + '/' + this.steps.length + '</small>' : '';
    $('.tour-btns', r).innerHTML = (this.soft ? '<button class="btn btn-y btn-sm" data-tour="done">Mengerti</button>'
      : (this.i === 0 ? '<button class="btn btn-ghost btn-sm" data-tour="skip">Lewati</button>' : '<button class="btn btn-ghost btn-sm" data-tour="prev"><i class="bi bi-arrow-left"></i> Kembali</button>') +
        '<button class="btn btn-y btn-sm" data-tour="' + (last ? 'done' : 'next') + '">' + (last ? 'Mulai Bekerja <i class="bi bi-check2"></i>' : (this.i === 0 ? 'Mulai Tur' : 'Lanjut') + ' <i class="bi bi-arrow-right"></i>') + '</button>');
    const el = st.el ? this.pick(st.el) : null; this.target = el;
    if (el) { const rc = el.getBoundingClientRect(); if (rc.top < 70 || rc.bottom > window.innerHeight - 20) el.scrollIntoView({ block: 'center', behavior: 'instant' in document.documentElement.style ? 'instant' : 'auto' }); }
    this.place();
    if (!this.soft) setTimeout(() => { const b = $('.tour-btns .btn-y', r); if (b) b.focus({ preventScroll: true }); }, 30);
  },
  place() {
    const r = this.root; if (!r) return;
    const hole = $('.tour-hole', r), card = $('.tour-card', r), el = this.target, W = window.innerWidth, H = window.innerHeight, mob = W < 700;
    r.classList.toggle('center', !el);
    if (!el) { hole.style.cssText = 'display:none'; card.style.cssText = ''; return; }
    const b = el.getBoundingClientRect(), pad = 6;
    hole.style.cssText = 'display:block;top:' + (b.top - pad) + 'px;left:' + (b.left - pad) + 'px;width:' + (b.width + pad * 2) + 'px;height:' + (b.height + pad * 2) + 'px';
    const cw = Math.min(360, W - 24), ch = card.offsetHeight || 200;
    let top, left;
    if (mob) { left = 12; top = (b.top + b.height / 2 > H / 2) ? Math.max(12, b.top - ch - 16) : Math.min(H - ch - 12, b.bottom + 16); }
    else if (b.right + cw + 24 < W && b.height > H * 0.45) { left = b.right + 18; top = Math.min(Math.max(12, b.top), H - ch - 12); }
    else { left = Math.min(Math.max(12, b.left + b.width / 2 - cw / 2), W - cw - 12); top = b.bottom + 16 + ch < H ? b.bottom + 16 : Math.max(12, b.top - ch - 16); }
    card.style.cssText = 'width:' + cw + 'px;top:' + top + 'px;left:' + left + 'px';
  },
  end(silent) {
    if (!this.root) return;
    if (!silent && this.name) this.mark(this.name);
    document.removeEventListener('keydown', this._kb, true); window.removeEventListener('resize', this._rs); window.removeEventListener('scroll', this._rs, true); document.removeEventListener('pointerdown', this._out, true);
    this.root.remove(); this.root = null; this.target = null;
  },
  // ----- tur utama (disusun dari hak akses pengguna) -----
  utama() {
    const b = S.boot, mob = window.innerWidth < 1000, peran = (b.roles.find((r) => r.kode === S.role) || {});
    const mods = (b.modules || []).filter((m) => m.kode !== 'beranda');
    const nama = (b.user.nama || '').split(' ')[0];
    const steps = [
      { icon: 'stars', title: 'Selamat datang' + (nama ? ', ' + nama : '') + '!', html: '<p>Ini <b>' + esc((b.app || {}).nama || 'SIMA Terpadu') + '</b>: satu akun untuk semua urusan madrasah. Tur singkat ini (±1 menit) mengenalkan bagian penting sesuai peran Anda sebagai <b>' + esc(peran.nama || '-') + '</b>.</p><p class="muted">Bisa diulang kapan saja dari menu <b>Profil → Tur Aplikasi</b>.</p>' },
      mob ? { el: '.bnav [data-act="sb-open"]', title: 'Menu utama', html: '<p>Ketuk <b>Menu</b> untuk membuka ' + mods.length + ' modul yang bisa Anda akses. Menu hanya menampilkan yang sesuai hak akses Anda.</p>' }
        : { el: '#sb-nav', title: 'Menu utama', html: '<p>Ada <b>' + mods.length + ' modul</b> sesuai hak akses Anda. Klik untuk pindah: halaman terbuka seketika tanpa memuat ulang, dan posisi terakhir tetap tersimpan.</p>' },
      { el: '#view-app .pg:not([hidden]) [data-kpi]', title: 'Ringkasan hari ini', html: '<p>Kartu angka dan grafik di Beranda diperbarui otomatis selama aplikasi terbuka: kehadiran, poin & prestasi, surat, tiket, dan lainnya.</p>' },
      b.roles.length > 1 ? { el: '.role-pick', title: 'Ganti peran tanpa keluar', html: '<p>Anda punya <b>' + b.roles.length + ' peran</b> (' + esc(b.roles.map((r) => r.nama).join(', ')) + '). Pilih di sini; menu dan hak akses langsung menyesuaikan.</p>' } : null,
      { el: '.topbar .bell', title: 'Tugas menunggu', html: '<p>Lonceng menunjukkan pekerjaan yang menunggu Anda: persetujuan, disposisi, tiket, rujukan, dan lainnya. Angkanya diperbarui otomatis.</p>' },
      mob ? { el: '.bnav [data-act="quick"]', title: 'Input Cepat', html: '<p>Pintasan untuk pekerjaan harian: absensi kelas, catat pelanggaran, jurnal mengajar, laporan KBM, tiket layanan, dan lainnya.</p>' } : null,
      { icon: 'person-badge', title: 'Tugas utama Anda', html: (S.boot.roles.map((r) => PERAN_TIP[r.kode] ? '<div class="tour-role"><b>' + esc(r.nama) + '</b><span>' + esc(PERAN_TIP[r.kode]) + '</span></div>' : '').join('') || '<p>Gunakan menu di kiri untuk mulai bekerja.</p>') +
        '<div class="tour-mods">' + mods.slice(0, 8).map((m) => '<button class="tour-mod" data-tour="menu" data-p="' + esc(m.kode) + '"><i class="bi bi-' + esc(m.ikon) + '"></i><span><b>' + esc(m.label) + '</b><small>' + esc(m.sub || '') + '</small></span></button>').join('') + '</div>' },
      { icon: 'table', title: 'Semua tabel bisa dicari & diunduh', html: '<ul class="tour-list"><li><i class="bi bi-search"></i>Ketik di kotak cari: hasil muncul saat mengetik.</li><li><i class="bi bi-funnel"></i>Saring per status, kelas, atau tanggal.</li><li><i class="bi bi-file-earmark-spreadsheet"></i>Unduh <b>Excel</b> atau <b>PDF</b> dari setiap menu.</li><li><i class="bi bi-lightning-charge"></i>Simpan terasa instan; bila sinyal putus, data tetap tampil dan terkirim saat online.</li></ul>' },
      { el: '.avatar-btn', title: 'Profil & keamanan', html: '<p>Ganti kata sandi, mode gelap, lihat portal, ulangi tur ini, atau <b>keluar di semua perangkat</b> bila HP Anda hilang.</p>' },
      { el: '#btn-install', title: 'Pasang di HP', html: '<p>Pasang SIMA di layar utama HP: terbuka layar penuh seperti aplikasi biasa, tanpa Play Store.</p>' },
      { icon: 'rocket-takeoff', title: 'Siap digunakan!', html: '<p>Saat membuka sebuah modul untuk pertama kali, akan muncul petunjuk singkat. Selamat bekerja 🎉</p>' }
    ].filter(Boolean);
    if (mob) closeSb();
    this.start(steps, 'utama');
  },
  // ----- petunjuk singkat saat modul pertama kali dibuka -----
  modul(mod, el) {
    if (!mod || mod.kode === 'beranda' || this.root || !this.seen('utama') || this.seen('m:' + mod.kode)) return;
    setTimeout(() => {
      if (S.cur !== mod.kode || this.root || !$('#modal').hidden) return;
      const tabs = $$('.tabs .tab', el).length;
      const steps = [];
      if (tabs > 1) steps.push({ el: () => $('.tabs', el), title: mod.label, html: '<p>' + esc(mod.sub || '') + '. Modul ini punya <b>' + tabs + ' menu</b>; pilih di sini. Isinya tetap tersimpan saat Anda berpindah.</p>' });
      else steps.push({ el: () => $('[data-body]', el) || el, title: mod.label, html: '<p>' + esc(mod.sub || '') + '.</p>' });
      steps[0].html += '<p class="muted">Tombol <b>+ Tambah</b>, kotak cari, saringan, dan unduh <b>Excel/PDF</b> ada di atas setiap tabel.</p>';
      this.start(steps, 'm:' + mod.kode, true);
    }, 900);
  },
  auto() {
    if (this.seen('utama')) return;
    let n = 0;
    const tunggu = () => { if (!S.boot || $('#view-app').hidden) return; if (!$('#modal').hidden || S.cur !== 'beranda') { if (++n < 400) setTimeout(tunggu, 800); return; } this.utama(); };
    setTimeout(tunggu, 1200);
  }
};

// Cek ulang peran saat tab kembali dibuka (>10 menit tersembunyi) agar perubahan penugasan oleh Admin langsung berlaku
let _hiddenAt = 0;
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') { _hiddenAt = Date.now(); return; }
  if (!_hiddenAt || Date.now() - _hiddenAt < 600000 || !S.token || !S.boot) return;
  _hiddenAt = 0;
  API.call('bootstrap', {}, { silent: true }).then((d) => {
    const a = S.boot.role + '|' + S.boot.roles.map((r) => r.kode).join(','), b = d.role + '|' + d.roles.map((r) => r.kode).join(',');
    if (a === b) return;
    S.boot = d; S.role = d.role; saveRole(); Store.set('boot:' + d.user.id + ':' + d.role, d);
    S.data = {}; S.dash = null; enterApp(); toast('Hak akses diperbarui');
  }).catch(() => { });
});

// Polling adaptif ringan: segarkan ringkasan & lonceng tugas hanya saat tab terlihat
let _lastAct = Date.now();
['click', 'keydown', 'touchstart'].forEach((ev) => document.addEventListener(ev, () => { _lastAct = Date.now(); }, { passive: true }));
(function poll() {
  const aktif = Date.now() - _lastAct < 120000;
  setTimeout(() => {
    if (document.visibilityState === 'visible' && S.token && S.boot && !$('#view-app').hidden && S.online) {
      API.call('dashboard', {}, { silent: true }).then((d) => { d._ts = Date.now(); S.dash = d; Store.set('dash:' + S.boot.user.id + ':' + S.role, d); updateBell(); if (S.cur === 'beranda' && S.pages.beranda) drawDash(S.pages.beranda, d); }).catch(() => { });
    }
    poll();
  }, aktif ? 60000 : 180000);
})();

// PWA: service worker + tombol pasang (hanya di mode PWA / GitHub Pages)
let installEvt = null;
if ('serviceWorker' in navigator && location.protocol !== 'file:') window.addEventListener('load', () => navigator.serviceWorker.register('./sw.js').catch(() => { }));
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); installEvt = e; const b = $('#btn-install'); if (b) b.hidden = false; });
$('#btn-install').addEventListener('click', async () => { if (!installEvt) return; installEvt.prompt(); const r = await installEvt.userChoice; if (r.outcome === 'accepted') $('#btn-install').hidden = true; installEvt = null; });

(function init() {
  setTheme(Store.get('theme') || (window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'));
  const verif = new URLSearchParams(location.search).get('verif');
  if (verif) return showVerif(String(verif).replace(/[^\w-]/g, ''));
  const sess = readSess();
  if (sess && sess.token) {
    S.token = sess.token; S.role = sess.role;
    const cached = Store.get('boot:' + sess.uid + ':' + sess.role);
    if (cached) { S.boot = cached; enterApp(); } // tampil seketika dari cache
    else { $('#view-login').innerHTML = '<div class="verif card"><div class="skel"></div><div class="skel" style="width:60%"></div><p class="muted">Memulihkan sesi…</p></div>'; showView('view-login'); }
    API.call('bootstrap', {}, { silent: !!cached }).then((d) => {
      const changed = !cached || hashStr(JSON.stringify(cached.menus) + JSON.stringify(cached.refs.v) + JSON.stringify(cached.settings)) !== hashStr(JSON.stringify(d.menus) + JSON.stringify(d.refs.v) + JSON.stringify(d.settings));
      // Peran bisa berubah dari luar (Admin menambah/mengganti penugasan): sinkronkan dan bangun ulang tampilan
      const sig = (b) => b ? b.role + '|' + (b.roles || []).map((r) => r.kode).join(',') : '';
      const roleChanged = !!cached && sig(cached) !== sig(d);
      S.boot = d; S.role = d.role; Store.set('boot:' + sess.uid + ':' + d.role, d);
      if (roleChanged || d.role !== sess.role) saveRole();
      if (!cached) enterApp();
      else if (roleChanged) { S.data = {}; S.dash = null; enterApp(); toast('Hak akses diperbarui: ' + ((d.roles.find((r) => r.kode === d.role) || {}).nama || d.role)); }
      else if (changed) { Ref.build(); renderShell(); }
    }).catch((e) => { if (!cached && e.code !== 'AUTH') { toast(e.message, 'bad'); showPortal(); } });
    return;
  }
  showPortal();
})();
