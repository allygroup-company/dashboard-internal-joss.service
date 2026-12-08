/* ==========================================================
   Joss Service | Dashboard Internal Endorse
   Semua angka dihitung ulang dari data konten, meniru rumus
   pada file Excel (Dashboard, Data Konten, Rekap Sales).
   ========================================================== */
(() => {
  'use strict';

  /* ---------------------------------------------------------
     1. DATA (disalin dari sheet Data Konten, Rekap Sales, Panduan)
        null = sel berisi tanda "-" pada Excel
     --------------------------------------------------------- */
  let SALES = [
    { name: 'Fauzia', store: 'Cinta Kamu',      tiktok: '@stfza_1',        instagram: null },
    { name: 'Sandi',  store: 'Tuan Muda',       tiktok: '@nearesr091',     instagram: null },
    { name: 'Resti',  store: 'Joss Service',    tiktok: '@restiemanda',    instagram: null },
    { name: 'Indah',  store: 'Pendekar Cinta',  tiktok: '@sgr8725',        instagram: null },
    { name: 'Wulan',  store: 'Prindavan Store', tiktok: null,              instagram: '@prindavan.store' },
    { name: 'Dinda',  store: 'Tampan Store',    tiktok: '@cancercrab_30',  instagram: null }
  ];

  let KONTEN = [
    { no: 1, date: '2026-12-02', sales: 'Resti',  store: 'Joss Service',    platform: 'TikTok',              akun: '@restiemanda',     link: 'https://vt.tiktok.com/ZSsQ6Dct8/', pilar: 'Fasilitas Joss', hook: 'Service day with me',          views: 113, likes: 5,  komentar: null, shares: 1,    saves: null, profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' },
    { no: 2, date: '2026-12-02', sales: 'Indah',  store: 'Pendekar Cinta',  platform: 'TikTok',              akun: '@sgr8725',         link: 'https://vt.tiktok.com/ZSsQCCJwF/', pilar: 'Testimoni',      hook: 'Handphone kalian rusak?',     views: 15,  likes: 3,  komentar: null, shares: null, saves: null, profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' },
    { no: 3, date: '2026-12-02', sales: 'Wulan',  store: 'Prindavan Store', platform: 'Instagram & TikTok',  akun: '@prindavan.store', link: 'https://vt.tiktok.com/ZSsQnp1Wx/', pilar: 'Promo',          hook: 'Pusat service terpercaya',    views: 279, likes: 5,  komentar: null, shares: 1,    saves: null, profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' },
    { no: 4, date: '2026-12-02', sales: 'Dinda',  store: 'Tampan Store',    platform: 'TikTok',              akun: '@cancercrab_30',   link: 'https://vt.tiktok.com/ZSsCkXp4P/', pilar: 'Promo',          hook: 'Warga bogor harus tau banget', views: 393, likes: 8,  komentar: null, shares: 1,    saves: null, profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' },
    { no: 5, date: '2026-12-02', sales: 'Sandi',  store: 'Tuan Muda',       platform: 'TikTok',              akun: '@nearesr091',      link: 'https://vt.tiktok.com/ZSsCncHNe/', pilar: 'Hiburan',        hook: 'Bermain game',                views: 347, likes: 9,  komentar: 5,    shares: null, saves: null, profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' },
    { no: 6, date: '2026-12-02', sales: 'Fauzia', store: 'Cinta Kamu',      platform: 'TikTok',              akun: '@stfza_1',         link: 'https://vt.tiktok.com/ZSsXYnfHJ/', pilar: 'Testimoni',      hook: 'Daily Vlog',                  views: 915, likes: 38, komentar: 7,    shares: 18,   saves: 1,    profile: null, klik: null, leads: null, customer: null, transaksi: null, status: 'Menunggu Review' }
  ];

  const SAMPLE = { sales: SALES, konten: KONTEN };

  const STATUSES = ['Menunggu Review', 'Terverifikasi', 'Revisi', 'Tidak Valid'];
  const STATUS_COLOR = {
    'Menunggu Review': 'var(--st-wait)',
    'Terverifikasi':   'var(--st-ok)',
    'Revisi':          'var(--st-rev)',
    'Tidak Valid':     'var(--st-bad)'
  };

  const PANDUAN = [
    ['01', 'Daftarkan sales',        'Isi nama sales, store, dan username TikTok/Instagram pada sheet Rekap Sales.'],
    ['02', 'Input setiap konten',    'Satu baris untuk satu video. Cantumkan tanggal upload, platform, username, link, dan jenis konten.'],
    ['03', 'Catat traffic',          'Masukkan views, likes, komentar, shares, saves, profile visits, klik WA/chat, leads, customer datang, dan transaksi service.'],
    ['04', 'Verifikasi',             'Pilih Menunggu Review, Terverifikasi, Revisi, atau Tidak Valid. Views valid dan insentif otomatis dihitung hanya untuk status Terverifikasi.'],
    ['05', 'Evaluasi hari ke-7',     'Update angka insight pada hari ke-7 dan simpan screenshot insight sebagai bukti internal.'],
    ['06', 'Skema insentif pilot',   'Rp10.000 per 1.000 views valid, maksimal Rp100.000 per video. Pembayaran menunggu persetujuan manajemen.'],
    ['07', 'Standar konten',         'Video original 15–60 detik. Tema: edukasi kerusakan, proses service, before-after, fasilitas, testimoni, atau hiburan relevan.'],
    ['08', 'Etika publikasi',        'Tag akun resmi Joss Service dan lokasi Joss Service. Dilarang membeli views, membuat klaim palsu, atau memakai data/media pelanggan tanpa izin.'],
    ['09', 'Target program',         'Target usulan 4 video per sales per bulan. Pantau chat masuk dan customer service, bukan views saja.']
  ];

  const DEFAULT_CFG = { rate: 10000, per: 1000, cap: 100000 };
  const AVATAR_COLORS = ['var(--c1)', 'var(--c2)', 'var(--c3)', 'var(--c4)', 'var(--c5)', 'var(--blue)'];

  /* ---------------------------------------------------------
     2. Utilitas
     --------------------------------------------------------- */
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const nf = new Intl.NumberFormat('id-ID');
  const num = n => nf.format(Math.round(n));
  const rp = n => 'Rp' + nf.format(Math.round(n));
  const pct = x => (x * 100).toLocaleString('id-ID', { maximumFractionDigits: 1, minimumFractionDigits: 0 }) + '%';
  const dateFmt = iso => new Date(iso + 'T00:00:00').toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' });
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const n0 = v => (typeof v === 'number' ? v : 0);
  const reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  const store = {
    get(k, fallback) { try { const v = localStorage.getItem(k); return v === null ? fallback : JSON.parse(v); } catch (e) { return fallback; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* abaikan */ } },
    del(k) { try { localStorage.removeItem(k); } catch (e) { /* abaikan */ } }
  };

  /* ---------------------------------------------------------
     3. State & perhitungan (rumus sama dengan Excel)
     --------------------------------------------------------- */
  const state = {
    overrides: store.get('joss.status', {}),
    cfg: Object.assign({}, DEFAULT_CFG, store.get('joss.cfg', {})),
    q: '', fSales: '', fPlatform: '', fStatus: '',
    sortKey: 'no', sortDir: 1,
    allCols: false,
    live: false
  };

  // Excel: =MIN(cap, ROUNDDOWN(viewsValid/1000,0)*10000)
  const incentive = (validViews, cfg = state.cfg) =>
    Math.min(cfg.cap, Math.floor(validViews / Math.max(1, cfg.per)) * cfg.rate);

  function derive(r) {
    const status = (!state.live && state.overrides[r.no]) || r.status;
    const valid = status === 'Terverifikasi' ? r.views : 0;
    const eng = n0(r.likes) + n0(r.komentar) + n0(r.shares) + n0(r.saves);
    return Object.assign({}, r, {
      status, valid, eng,
      er: r.views ? eng / r.views : 0,
      ins: incentive(valid),
      edited: !state.live && Boolean(state.overrides[r.no]) && state.overrides[r.no] !== r.status
    });
  }
  const rows = () => KONTEN.map(derive);
  const sum = (arr, f) => arr.reduce((a, x) => a + f(x), 0);

  function totals(list) {
    return {
      konten: list.length,
      sales: SALES.length,
      views: sum(list, r => r.views),
      valid: sum(list, r => r.valid),
      eng: sum(list, r => r.eng),
      klik: sum(list, r => n0(r.klik)),
      customer: sum(list, r => n0(r.customer)),
      transaksi: sum(list, r => n0(r.transaksi)),
      ins: sum(list, r => r.ins),
      verified: list.filter(r => r.status === 'Terverifikasi').length,
      pending: list.filter(r => r.status === 'Menunggu Review').length
    };
  }

  function salesStats(list) {
    return SALES.map((s, i) => {
      const mine = list.filter(r => r.sales === s.name);
      const t = totals(mine);
      return Object.assign({}, s, t, { idx: i });
    }).sort((a, b) => b.views - a.views);
  }

  /* ---------------------------------------------------------
     4. Animasi angka & aktivasi elemen saat terlihat
     --------------------------------------------------------- */
  const FMT = {
    int: v => num(v),
    rp: v => rp(v),
    pct: v => pct(v / 100)
  };

  function countTo(el, to) {
    const fmt = FMT[el.dataset.fmt || 'int'];
    const from = el._cur ?? 0;
    cancelAnimationFrame(el._raf);
    if (reduceMotion || from === to) { el._cur = to; el.textContent = fmt(to); return; }
    const t0 = performance.now(), dur = 1100;
    const step = now => {
      const p = Math.min(1, (now - t0) / dur);
      const e = 1 - Math.pow(1 - p, 3);
      const v = from + (to - from) * e;
      el._cur = v;
      el.textContent = fmt(v);
      if (p < 1) el._raf = requestAnimationFrame(step);
      else { el._cur = to; el.textContent = fmt(to); }
    };
    el._raf = requestAnimationFrame(step);
  }

  function activate(root) {
    $$('[data-w]', root).forEach(el => { el.style.width = el.dataset.w + '%'; el.classList.add('done'); });
    $$('.seg[data-len]', root).forEach(el => { el.style.strokeDasharray = el.dataset.len + ' ' + (100 - el.dataset.len); });
    $$('[data-count]', root).forEach(el => countTo(el, parseFloat(el.dataset.count)));
    if (root.matches && root.matches('[data-count]')) countTo(root, parseFloat(root.dataset.count));
  }
  const isShown = el => el.classList.contains('in') || (el.closest && el.closest('.in'));
  function afterRender(root) {
    if (isShown(root)) requestAnimationFrame(() => requestAnimationFrame(() => activate(root)));
  }

  const io = new IntersectionObserver(entries => {
    entries.forEach(en => {
      if (!en.isIntersecting) return;
      en.target.classList.add('in');
      activate(en.target);
      io.unobserve(en.target);
    });
  }, { threshold: 0.15, rootMargin: '0px 0px -6% 0px' });
  const watch = el => io.observe(el);

  /* ---------------------------------------------------------
     5. KPI
     --------------------------------------------------------- */
  const KPI_DEFS = [
    { id: 'konten',    label: 'Total Konten',        icon: 'video',  color: 'var(--c1)', fmt: 'int' },
    { id: 'sales',     label: 'Sales Terdaftar',     icon: 'users',  color: 'var(--c2)', fmt: 'int' },
    { id: 'views',     label: 'Total Views',         icon: 'eye',    color: 'var(--c4)', fmt: 'int' },
    { id: 'valid',     label: 'Views Valid',         icon: 'check',  color: 'var(--st-ok)', fmt: 'int' },
    { id: 'eng',       label: 'Total Engagement',    icon: 'heart',  color: 'var(--c5)', fmt: 'int' },
    { id: 'klik',      label: 'Klik WA / Chat',      icon: 'chat',   color: 'var(--c2)', fmt: 'int' },
    { id: 'customer',  label: 'Customer Datang',     icon: 'door',   color: 'var(--c3)', fmt: 'int' },
    { id: 'transaksi', label: 'Transaksi Service',   icon: 'wrench', color: 'var(--c1)', fmt: 'int' },
    { id: 'ins',       label: 'Estimasi Insentif',   icon: 'coin',   color: 'var(--c3)', fmt: 'rp', wide: true },
    { id: 'er',        label: 'Engagement Rate',     icon: 'spark',  color: 'var(--c4)', fmt: 'pct' },
    { id: 'verified',  label: 'Konten Terverifikasi', icon: 'check', color: 'var(--st-ok)', fmt: 'int' }
  ];
  // Urutan tampil: 8 kartu utama sesuai Excel, lalu insentif (lebar), engagement rate, terverifikasi
  const kpiGrid = $('#kpiGrid');

  function buildKPIs() {
    kpiGrid.innerHTML = KPI_DEFS.map((k, i) => `
      <article class="kpi reveal${k.wide ? ' wide' : ''}" data-kpi="${k.id}" style="--k:${k.color};--d:${(i * 0.06).toFixed(2)}s">
        <div class="kpi-top">
          <span class="kpi-label">${k.label}</span>
          <span class="kpi-ic"><svg class="ic"><use href="#i-${k.icon}"/></svg></span>
        </div>
        <div class="kpi-val" data-fmt="${k.fmt}" data-count="0">0</div>
        <div class="kpi-sub"></div>
      </article>`).join('');
    $$('.kpi', kpiGrid).forEach(watch);
  }

  function updateKPIs(list) {
    const t = totals(list);
    const er = t.views ? (t.eng / t.views) * 100 : 0;
    const subs = {
      konten: t.konten ? `Rata-rata ${num(t.views / t.konten)} views per konten` : '',
      sales: `${SALES.length} sales, ${new Set(SALES.map(s => s.store)).size} store`,
      views: 'Views sementara dari semua konten',
      valid: t.valid ? `${pct(t.valid / t.views)} dari total views` : 'Menunggu verifikasi',
      eng: 'Likes, komentar, shares, saves',
      klik: t.klik ? '' : 'Belum ada data',
      customer: t.customer ? '' : 'Belum ada data',
      transaksi: t.transaksi ? '' : 'Belum ada data',
      ins: t.ins ? 'Dari konten berstatus Terverifikasi' : 'Cair setelah verifikasi dan persetujuan manajemen',
      er: 'Engagement dibagi total views',
      verified: `${num(t.verified)} dari ${num(t.konten)} konten`
    };
    const values = Object.assign({}, t, { er });
    KPI_DEFS.forEach(k => {
      const card = $(`.kpi[data-kpi="${k.id}"]`, kpiGrid);
      const val = $('.kpi-val', card);
      val.dataset.count = values[k.id];
      $('.kpi-sub', card).textContent = subs[k.id];
      if (card.classList.contains('in')) countTo(val, values[k.id]);
    });
  }

  /* ---------------------------------------------------------
     6. Hero
     --------------------------------------------------------- */
  function renderHero(list) {
    const t = totals(list);
    const dates = KONTEN.map(r => r.date).sort();
    const first = dateFmt(dates[0]), last = dateFmt(dates[dates.length - 1]);
    $('#heroLead').textContent =
      `Ringkasan ${t.konten} konten dari ${t.sales} sales. Views valid dan insentif dihitung otomatis dan hanya berlaku untuk konten berstatus Terverifikasi.`;
    $('#heroChips').innerHTML = `
      <span class="chip">Upload ${first === last ? first : first + ' sampai ' + last}</span>
      <span class="chip">${num(t.konten)} konten</span>
      <span class="chip"><i></i>${num(t.pending)} menunggu review</span>
      <span class="chip">${num(t.verified)} terverifikasi</span>`;
  }

  /* ---------------------------------------------------------
     7. Grafik
     --------------------------------------------------------- */
  function barRow({ label, sub, value, text, max, color, tip, delay }) {
    const w = max > 0 ? Math.max(0, Math.min(100, (value / max) * 100)) : 0;
    return `
      <div class="bar-row${value ? '' : ' zero'}" data-tip="${esc(tip || label + ': ' + text)}">
        <span class="bar-label">${esc(label)}${sub ? `<small>${esc(sub)}</small>` : ''}</span>
        <div class="bar-track"><div class="bar-fill" data-w="${w.toFixed(2)}" style="--bc:${color};--bd:${delay}s"></div></div>
        <span class="bar-val">${esc(text)}</span>
      </div>`;
  }

  function renderBarsSales(list) {
    const st = salesStats(list);
    const max = Math.max(...st.map(s => s.views), 1);
    $('#barsSales').innerHTML = st.map((s, i) => barRow({
      label: s.name, sub: s.store, value: s.views, text: num(s.views), max,
      color: 'var(--c1)', delay: i * 0.08,
      tip: `${s.name}: ${num(s.views)} views, ${num(s.valid)} valid`
    })).join('');
    afterRender($('#cardSales'));
  }

  function renderFunnel(list) {
    const t = totals(list);
    const stages = [
      ['Views', t.views, 'var(--c1)'],
      ['Engagement', t.eng, 'var(--c2)'],
      ['Klik WA / Chat', t.klik, 'var(--c3)'],
      ['Customer Datang', t.customer, 'var(--c4)'],
      ['Transaksi Service', t.transaksi, 'var(--c5)']
    ];
    $('#barsFunnel').innerHTML = stages.map(([label, v, color], i) => barRow({
      label, value: v, text: num(v), max: t.views, color, delay: i * 0.1,
      tip: `${label}: ${num(v)}${t.views ? ' (' + pct(v / t.views) + ' dari views)' : ''}`
    })).join('');
    afterRender($('#cardFunnel'));
  }

  function renderER(list) {
    const sorted = list.slice().sort((a, b) => b.er - a.er);
    const max = Math.max(...sorted.map(r => r.er), 0.0001);
    $('#barsER').innerHTML = sorted.map((r, i) => barRow({
      label: r.sales, sub: r.hook, value: r.er, text: pct(r.er), max, color: 'var(--c4)', delay: i * 0.08,
      tip: `${r.sales} | ${r.hook}: ${r.eng} engagement dari ${num(r.views)} views`
    })).join('');
    afterRender($('#barsER').closest('.card'));
  }

  function donut(el, segs, centerLabel) {
    const total = sum(segs, s => s.value);
    let cum = 0;
    const gap = segs.filter(s => s.value > 0).length > 1 ? 1.2 : 0;
    const circles = segs.filter(s => s.value > 0).map((s, i) => {
      const len = (s.value / total) * 100 - gap;
      const c = `<circle class="seg" cx="50" cy="50" r="40" pathLength="100" stroke="${s.color}"
        data-len="${len.toFixed(2)}" stroke-dashoffset="${(-cum).toFixed(2)}" stroke-linecap="butt"
        style="--sd:${(i * 0.12).toFixed(2)}s" data-tip="${esc(s.label)}: ${s.value} (${pct(s.value / total)})"/>`;
      cum += (s.value / total) * 100;
      return c;
    }).join('');
    el.innerHTML = `
      <div class="donut">
        <svg viewBox="0 0 100 100" role="img" aria-label="${esc(centerLabel)}"><circle class="bg" cx="50" cy="50" r="40"/>${circles}</svg>
        <div class="donut-center"><strong>${num(total)}</strong><span>${esc(centerLabel)}</span></div>
      </div>
      <ul class="legend">${segs.map(s => `
        <li style="--lc:${s.color}" data-tip="${esc(s.label)}: ${s.value}"><i></i>${esc(s.label)}<b>${s.value}</b></li>`).join('')}
      </ul>`;
    // sorot segmen saat legenda di-hover
    const segEls = $$('.seg', el);
    $$('.legend li', el).forEach(li => {
      const idx = segs.filter(s => s.value > 0).findIndex(s => s.label === li.textContent.replace(/\d+$/, '').trim());
      li.addEventListener('mouseenter', () => segEls[idx] && segEls[idx].classList.add('on'));
      li.addEventListener('mouseleave', () => segEls[idx] && segEls[idx].classList.remove('on'));
    });
    afterRender(el.closest('.card'));
  }

  function renderDonuts(list) {
    const pal = ['var(--c1)', 'var(--c2)', 'var(--c3)', 'var(--c4)', 'var(--c5)'];
    const counts = {};
    list.forEach(r => { counts[r.pilar] = (counts[r.pilar] || 0) + 1; });
    const pilar = Object.entries(counts).sort((a, b) => b[1] - a[1]).map(([label, value], i) => ({ label, value, color: pal[i % pal.length] }));
    donut($('#donutPilar'), pilar, 'konten');

    const status = STATUSES.map(s => ({ label: s, value: list.filter(r => r.status === s).length, color: STATUS_COLOR[s] }));
    donut($('#donutStatus'), status, 'konten');
  }

  function renderHighlights(list) {
    const items = [];
    const topV = list.slice().sort((a, b) => b.views - a.views)[0];
    if (topV) items.push(['trophy', 'Views tertinggi', `${topV.sales} | ${num(topV.views)} views`, `${topV.hook}, ${topV.store}`]);

    const topE = list.slice().sort((a, b) => b.er - a.er)[0];
    if (topE) items.push(['spark', 'Engagement rate tertinggi', `${topE.sales} | ${pct(topE.er)}`,
      `${topE.hook}${topE.views < 100 ? ', dari hanya ' + num(topE.views) + ' views' : ''}`]);

    const counts = {};
    list.forEach(r => { counts[r.pilar] = (counts[r.pilar] || 0) + 1; });
    const mx = Math.max(...Object.values(counts));
    const names = Object.keys(counts).filter(k => counts[k] === mx);
    items.push(['video', 'Jenis konten terbanyak', `${names.join(' dan ')} | ${mx} konten`, `Dari ${list.length} konten`]);

    const t = totals(list);
    items.push(['check', 'Antrean verifikasi', `${num(t.pending)} dari ${num(t.konten)} menunggu review`,
      t.pending ? 'Views valid dan insentif baru terhitung setelah verifikasi' : 'Semua konten sudah ditinjau']);

    $('#highlightList').innerHTML = items.map(([ic, h, p, small]) => `
      <div class="hl">
        <span class="kpi-ic"><svg class="ic"><use href="#i-${ic}"/></svg></span>
        <div><h3>${esc(h)}</h3><p>${esc(p)}<br><small>${esc(small)}</small></p></div>
      </div>`).join('');
  }

  /* ---------------------------------------------------------
     8. Simulasi insentif
     --------------------------------------------------------- */
  function bindSim() {
    const rate = $('#cfgRate'), per = $('#cfgPer'), cap = $('#cfgCap');
    const sync = () => { rate.value = state.cfg.rate; per.value = state.cfg.per; cap.value = state.cfg.cap; };
    sync();
    const upd = () => {
      state.cfg = {
        rate: Math.max(0, parseInt(rate.value, 10) || 0),
        per: Math.max(1, parseInt(per.value, 10) || 1),
        cap: Math.max(0, parseInt(cap.value, 10) || 0)
      };
      store.set('joss.cfg', state.cfg);
      renderAll({ keepTable: true });
    };
    [rate, per, cap].forEach(i => i.addEventListener('input', upd));
    $('#cfgReset').addEventListener('click', () => {
      state.cfg = Object.assign({}, DEFAULT_CFG);
      store.del('joss.cfg');
      sync();
      renderAll({ keepTable: true });
    });
  }

  function renderSim() {
    const all = sum(KONTEN, r => incentive(r.views));
    const el = $('#simAll');
    el.dataset.fmt = 'rp';
    el.dataset.count = all;
    countTo(el, all);
  }

  /* ---------------------------------------------------------
     9. Tabel Data Konten
     --------------------------------------------------------- */
  const COLS = [
    { k: 'no',        label: 'No',               core: true,  num: true, v: r => r.no },
    { k: 'date',      label: 'Tanggal Upload',   core: true,  v: r => r.date, html: r => dateFmt(r.date) },
    { k: 'sales',     label: 'Nama Sales',       core: true,  v: r => r.sales, html: r => `<strong>${esc(r.sales)}</strong>` },
    { k: 'store',     label: 'Store',            core: true,  v: r => r.store },
    { k: 'platform',  label: 'Platform',         core: true,  v: r => r.platform },
    { k: 'akun',      label: 'Akun / Username',  core: false, v: r => r.akun },
    { k: 'link',      label: 'Link',             core: true,  v: r => r.link, html: r => `<a class="lnk" href="${esc(r.link)}" target="_blank" rel="noopener noreferrer"><svg class="ic"><use href="#i-link"/></svg>Buka</a>`, nosort: true },
    { k: 'pilar',     label: 'Jenis Konten',     core: true,  v: r => r.pilar },
    { k: 'hook',      label: 'Hook / Judul',     core: true,  v: r => r.hook, cls: 'hook' },
    { k: 'views',     label: 'Views',            core: true,  num: true, v: r => r.views, html: r => num(r.views), sum: true },
    { k: 'likes',     label: 'Likes',            core: false, num: true, v: r => n0(r.likes), html: r => dash(r.likes), sum: true },
    { k: 'komentar',  label: 'Komentar',         core: false, num: true, v: r => n0(r.komentar), html: r => dash(r.komentar), sum: true },
    { k: 'shares',    label: 'Shares',           core: false, num: true, v: r => n0(r.shares), html: r => dash(r.shares), sum: true },
    { k: 'saves',     label: 'Saves',            core: false, num: true, v: r => n0(r.saves), html: r => dash(r.saves), sum: true },
    { k: 'profile',   label: 'Profile Visits',   core: false, num: true, v: r => n0(r.profile), html: r => dash(r.profile), sum: true },
    { k: 'klik',      label: 'Klik WA / Chat',   core: false, num: true, v: r => n0(r.klik), html: r => dash(r.klik), sum: true },
    { k: 'leads',     label: 'Leads',            core: false, num: true, v: r => n0(r.leads), html: r => dash(r.leads), sum: true },
    { k: 'customer',  label: 'Customer Datang',  core: false, num: true, v: r => n0(r.customer), html: r => dash(r.customer), sum: true },
    { k: 'transaksi', label: 'Transaksi',        core: false, num: true, v: r => n0(r.transaksi), html: r => dash(r.transaksi), sum: true },
    { k: 'status',    label: 'Status Verifikasi', core: true, v: r => r.status,
      html: r => state.live ? `<span class="pill" style="--pc:${STATUS_COLOR[r.status] || 'var(--muted)'}">${esc(r.status)}</span>` : `<select class="status" data-no="${r.no}" style="--pc:${STATUS_COLOR[r.status]}" aria-label="Status konten ${r.no}">
        ${STATUSES.map(s => `<option${s === r.status ? ' selected' : ''}>${s}</option>`).join('')}</select>${r.edited ? '<span class="edited-dot" title="Diubah (simulasi)"></span>' : ''}` },
    { k: 'valid',     label: 'Views Valid',      core: true,  num: true, v: r => r.valid, html: r => num(r.valid), sum: true },
    { k: 'er',        label: 'Engagement Rate',  core: true,  num: true, v: r => r.er, html: r => pct(r.er) },
    { k: 'ins',       label: 'Insentif (Rp)',    core: true,  num: true, v: r => r.ins, html: r => rp(r.ins), sum: true, fmt: rp }
  ];
  function dash(v) { return v === null || v === undefined ? '<span class="muted">-</span>' : num(v); }

  const tbl = $('#tbl');

  function fillFilters() {
    const opt = (sel, all, values) => {
      const keep = sel.value;
      sel.innerHTML = `<option value="">${all}</option>` + values.map(v => `<option>${esc(v)}</option>`).join('');
      if (values.includes(keep)) sel.value = keep; else if (sel === $('#fSales')) state.fSales = ''; else if (sel === $('#fPlatform')) state.fPlatform = ''; else state.fStatus = '';
    };
    opt($('#fSales'), 'Semua sales', SALES.map(s => s.name).sort());
    opt($('#fPlatform'), 'Semua platform', Array.from(new Set(KONTEN.map(r => r.platform))));
    opt($('#fStatus'), 'Semua status', STATUSES);
  }

  function visibleRows() {
    const q = state.q.trim().toLowerCase();
    let list = rows().filter(r =>
      (!state.fSales || r.sales === state.fSales) &&
      (!state.fPlatform || r.platform === state.fPlatform) &&
      (!state.fStatus || r.status === state.fStatus) &&
      (!q || [r.sales, r.store, r.hook, r.akun, r.pilar, r.platform].join(' ').toLowerCase().includes(q))
    );
    const col = COLS.find(c => c.k === state.sortKey) || COLS[0];
    list.sort((a, b) => {
      const x = col.v(a), y = col.v(b);
      return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), 'id')) * state.sortDir || a.no - b.no;
    });
    return list;
  }

  function renderTable(animate) {
    const list = visibleRows();
    tbl.classList.toggle('show-all', state.allCols);

    $('thead', tbl).innerHTML = '<tr>' + COLS.map(c =>
      `<th class="${c.core ? '' : 'extra'} ${c.num ? 'num' : ''} ${c.nosort ? '' : 'sortable'} ${state.sortKey === c.k ? 'sorted' + (state.sortDir < 0 ? ' desc' : '') : ''}" data-k="${c.k}" scope="col"
        ${state.sortKey === c.k ? `aria-sort="${state.sortDir > 0 ? 'ascending' : 'descending'}"` : ''}>${c.label}${c.nosort ? '' : '<span class="arr">&#9650;</span>'}</th>`).join('') + '</tr>';

    $('tbody', tbl).innerHTML = list.map((r, i) =>
      `<tr class="${animate ? 'enter' : ''}" style="--rd:${Math.min(i * 0.05, 0.6)}s">` +
      COLS.map(c => `<td data-label="${c.label}" class="${c.core ? '' : 'extra'} ${c.num ? 'num' : ''} ${c.cls || ''}">${c.html ? c.html(r) : esc(c.v(r))}</td>`).join('') +
      '</tr>').join('');

    const t = list;
    $('tfoot', tbl).innerHTML = list.length ? '<tr>' + COLS.map((c, i) => {
      let content = '';
      if (i === 0) content = '';
      else if (c.k === 'sales') content = `Total (${list.length})`;
      else if (c.sum) content = (c.fmt || num)(sum(t, r => (c.k === 'views' || c.k === 'valid' || c.k === 'ins') ? r[c.k] : n0(r[c.k])));
      else if (c.k === 'er') { const v = sum(t, r => r.views), e = sum(t, r => r.eng); content = v ? pct(e / v) : '-'; }
      return `<td class="${c.core ? '' : 'extra'} ${c.num ? 'num' : ''}">${content}</td>`;
    }).join('') + '</tr>' : '';

    $('#emptyMsg').hidden = list.length > 0;
    const hasEdits = Object.keys(state.overrides).some(no => {
      const base = KONTEN.find(r => String(r.no) === String(no));
      return base && base.status !== state.overrides[no];
    });
    $('#resetStatus').hidden = !hasEdits || state.live;
    $('#simBanner').hidden = !hasEdits || state.live;
  }

  function bindTable() {
    const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
    $('#q').addEventListener('input', debounce(e => { state.q = e.target.value; renderTable(true); }, 120));
    $('#fSales').addEventListener('change', e => { state.fSales = e.target.value; renderTable(true); });
    $('#fPlatform').addEventListener('change', e => { state.fPlatform = e.target.value; renderTable(true); });
    $('#fStatus').addEventListener('change', e => { state.fStatus = e.target.value; renderTable(true); });
    $('#allCols').addEventListener('change', e => { state.allCols = e.target.checked; renderTable(false); });

    $('thead', tbl).addEventListener('click', e => {
      const th = e.target.closest('th.sortable');
      if (!th) return;
      if (state.sortKey === th.dataset.k) state.sortDir *= -1; else { state.sortKey = th.dataset.k; state.sortDir = 1; }
      renderTable(true);
    });

    $('tbody', tbl).addEventListener('change', e => {
      const sel = e.target.closest('select.status');
      if (!sel) return;
      const no = sel.dataset.no;
      const base = KONTEN.find(r => String(r.no) === no);
      if (sel.value === base.status) delete state.overrides[no]; else state.overrides[no] = sel.value;
      store.set('joss.status', state.overrides);
      renderAll({ keepTable: false, animateTable: false });
    });

    $('#resetStatus').addEventListener('click', () => {
      state.overrides = {};
      store.del('joss.status');
      renderAll({ keepTable: false, animateTable: false });
    });

    $('#exportBtn').addEventListener('click', exportCSV);
  }

  function exportCSV() {
    const list = visibleRows();
    const q = v => '"' + String(v ?? '').replace(/"/g, '""') + '"';
    const head = COLS.filter(c => c.k !== 'link').map(c => c.label).concat('Link');
    const lines = list.map(r => COLS.filter(c => c.k !== 'link').map(c => {
      const v = c.v(r);
      return c.k === 'er' ? (v * 100).toFixed(2) + '%' : v;
    }).concat(r.link).map(q).join(','));
    const csv = '﻿' + [head.map(q).join(',')].concat(lines).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    a.download = 'data-konten-joss-service.csv';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  /* ---------------------------------------------------------
     10. Rekap Sales
     --------------------------------------------------------- */
  function renderSales(list) {
    const st = salesStats(list);
    const maxV = Math.max(...st.map(s => s.views), 1);
    const grid = $('#salesGrid');
    grid.innerHTML = st.map((s, i) => `
      <article class="sales-card reveal" style="--d:${(i * 0.07).toFixed(2)}s" data-tip="${esc(s.name)}: ${num(s.views)} views">
        <span class="rank">${String(i + 1).padStart(2, '0')}</span>
        <div class="sales-head">
          <span class="avatar" style="--ac:${AVATAR_COLORS[s.idx % AVATAR_COLORS.length]}">${esc(s.name[0])}</span>
          <div>
            <h3>${esc(s.name)}</h3>
            <p>${esc(s.store)} | ${esc(s.tiktok || s.instagram || '-')}</p>
          </div>
        </div>
        <div class="mini-grid">
          <div class="mini"><span>Konten</span><strong>${num(s.konten)}</strong></div>
          <div class="mini"><span>Views</span><strong>${num(s.views)}</strong></div>
          <div class="mini"><span>Valid</span><strong>${num(s.valid)}</strong></div>
          <div class="mini"><span>Engage</span><strong>${num(s.eng)}</strong></div>
          <div class="mini"><span>Klik WA</span><strong>${num(s.klik)}</strong></div>
          <div class="mini"><span>Insentif</span><strong>${rp(s.ins)}</strong></div>
        </div>
        <div class="sales-bar"><div class="bar-track"><div class="bar-fill" data-w="${((s.views / maxV) * 100).toFixed(2)}" style="--bc:${AVATAR_COLORS[s.idx % AVATAR_COLORS.length]};--bd:.2s"></div></div></div>
      </article>`).join('');
    $$('.sales-card', grid).forEach(el => { watch(el); if (el.closest('.in')) el.classList.add('in'); });
    // kartu yang sudah pernah tampil harus langsung terlihat setelah render ulang
    if (grid._seen) $$('.sales-card', grid).forEach(el => { el.classList.add('in'); io.unobserve(el); });
    if (grid._seen) afterRender(grid.firstElementChild || grid);
    if (grid._seen) requestAnimationFrame(() => requestAnimationFrame(() => activate(grid)));

    // Tabel rekap (sama dengan sheet Rekap Sales)
    const t = totals(list);
    const headers = ['Nama Sales', 'Store', 'Akun TikTok', 'Akun Instagram', 'Jumlah Konten', 'Views Sementara', 'Views Valid', 'Engagement', 'Klik WA / Chat', 'Customer Datang', 'Transaksi Service', 'Estimasi Insentif (Rp)'];
    $('#rekapTbl thead').innerHTML = '<tr>' + headers.map((h, i) => `<th class="${i > 3 ? 'num' : ''}" scope="col">${h}</th>`).join('') + '</tr>';
    const base = SALES.map(s => Object.assign({}, s, totals(list.filter(r => r.sales === s.name))));
    $('#rekapTbl tbody').innerHTML = base.map(s => `<tr>
      <td><strong>${esc(s.name)}</strong></td><td>${esc(s.store)}</td><td>${esc(s.tiktok || '-')}</td><td>${esc(s.instagram || '-')}</td>
      <td class="num">${num(s.konten)}</td><td class="num">${num(s.views)}</td><td class="num">${num(s.valid)}</td><td class="num">${num(s.eng)}</td>
      <td class="num">${num(s.klik)}</td><td class="num">${num(s.customer)}</td><td class="num">${num(s.transaksi)}</td><td class="num">${rp(s.ins)}</td></tr>`).join('');
    $('#rekapTbl tfoot').innerHTML = `<tr><td colspan="4">Total</td>
      <td class="num">${num(t.konten)}</td><td class="num">${num(t.views)}</td><td class="num">${num(t.valid)}</td><td class="num">${num(t.eng)}</td>
      <td class="num">${num(t.klik)}</td><td class="num">${num(t.customer)}</td><td class="num">${num(t.transaksi)}</td><td class="num">${rp(t.ins)}</td></tr>`;
  }

  /* ---------------------------------------------------------
     11. Panduan
     --------------------------------------------------------- */
  function renderSteps() {
    const wrap = $('#steps');
    wrap.innerHTML = PANDUAN.map(([no, title, body], i) => `
      <article class="step reveal" style="--d:${((i % 3) * 0.09).toFixed(2)}s">
        <span class="no">${no}</span>
        <h3>${esc(title)}</h3>
        <p>${esc(body)}</p>
      </article>`).join('');
    $$('.step', wrap).forEach(watch);
  }

  /* ---------------------------------------------------------
     12. Render semua
     --------------------------------------------------------- */
  function renderAll(opts = {}) {
    const list = rows();
    renderHero(list);
    updateKPIs(list);
    renderBarsSales(list);
    renderFunnel(list);
    renderER(list);
    renderDonuts(list);
    renderHighlights(list);
    renderSim();
    renderSales(list);
    if (!opts.keepTable) renderTable(opts.animateTable !== false);
    else renderTable(false);
    $('#footNote').textContent = state.live ? 'Sumber data: Google Sheets (langsung, diperbarui otomatis tiap menit).' : 'Sumber data: file Report Internal Endorse Joss Service (Excel). Status verifikasi dan aturan insentif di halaman ini bisa disimulasikan.';
  }

  /* ---------------------------------------------------------
     13. Tooltip, navigasi, tema, scroll
     --------------------------------------------------------- */
  function bindTooltip() {
    const tip = $('#tip');
    const show = (el, x, y) => { tip.textContent = el.dataset.tip; tip.hidden = false; tip.style.left = x + 'px'; tip.style.top = y + 'px'; };
    document.addEventListener('pointermove', e => {
      if (e.pointerType === 'touch') return;
      const el = e.target.closest && e.target.closest('[data-tip]');
      if (!el) { tip.hidden = true; return; }
      show(el, Math.min(Math.max(e.clientX, 120), window.innerWidth - 120), e.clientY);
    });
    document.addEventListener('pointerleave', () => { tip.hidden = true; });
    document.addEventListener('pointerdown', e => {
      if (e.pointerType !== 'touch') return;
      const el = e.target.closest && e.target.closest('[data-tip]');
      if (!el) { tip.hidden = true; return; }
      show(el, Math.min(Math.max(e.clientX, 120), window.innerWidth - 120), e.clientY);
      clearTimeout(tip._t); tip._t = setTimeout(() => { tip.hidden = true; }, 2200);
    });
  }

  function bindNav() {
    const nav = $('#nav'), btn = $('#menuBtn');
    const close = () => { nav.classList.remove('open'); btn.setAttribute('aria-expanded', 'false'); };
    btn.addEventListener('click', () => {
      const open = nav.classList.toggle('open');
      btn.setAttribute('aria-expanded', String(open));
    });
    nav.addEventListener('click', e => { if (e.target.closest('a')) close(); });
    document.addEventListener('keydown', e => { if (e.key === 'Escape') close(); });
    document.addEventListener('click', e => { if (!e.target.closest('#nav, #menuBtn')) close(); });

    const links = $$('a', nav);
    const secs = links.map(a => $(a.getAttribute('href')));
    const bar = $('#progress'), top = $('#topbar');
    let ticking = false;
    const onScroll = () => {
      ticking = false;
      const h = document.documentElement;
      const max = h.scrollHeight - h.clientHeight;
      bar.style.transform = `scaleX(${max > 0 ? h.scrollTop / max : 0})`;
      top.classList.toggle('stuck', h.scrollTop > 8);
      const y = h.scrollTop + 140;
      let cur = 0;
      secs.forEach((s, i) => { if (s && s.offsetTop <= y) cur = i; });
      if (max - h.scrollTop < 4) cur = secs.length - 1;
      links.forEach((a, i) => a.classList.toggle('active', i === cur));
    };
    window.addEventListener('scroll', () => { if (!ticking) { ticking = true; requestAnimationFrame(onScroll); } }, { passive: true });
    window.addEventListener('resize', onScroll);
    onScroll();
  }

  function bindTheme() {
    const root = document.documentElement;
    const saved = store.get('joss.theme', null);
    if (saved === 'light' || saved === 'dark') root.dataset.theme = saved;
    $('#themeBtn').addEventListener('click', () => {
      const dark = root.dataset.theme ? root.dataset.theme === 'dark' : window.matchMedia('(prefers-color-scheme: dark)').matches;
      const next = dark ? 'light' : 'dark';
      root.dataset.theme = next;
      store.set('joss.theme', next);
    });
  }


  /* ---------------------------------------------------------
     13b. Sinkronisasi langsung dengan Google Sheets
          Membaca sheet "Data Konten" (header di baris 4) dan
          "Rekap Sales" (header di baris 4) lewat endpoint gviz.
          Syarat: spreadsheet dibagikan "Anyone with the link: Viewer".
     --------------------------------------------------------- */
  const LIVE = {
    dataSheet: 'Data Konten', dataRange: 'A4:W204',
    salesSheet: 'Rekap Sales', salesRange: 'A4:D54',
    refreshMs: 60000
  };
  const live = { id: store.get('joss.sheetId', '') || '', timer: null, last: null, busy: false };

  function parseCSV(text) {
    const out = []; let row = [], cur = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c;
      } else if (c === '"') q = true;
      else if (c === ',') { row.push(cur); cur = ''; }
      else if (c === '\n') { row.push(cur); out.push(row); row = []; cur = ''; }
      else if (c !== '\r') cur += c;
    }
    if (cur !== '' || row.length) { row.push(cur); out.push(row); }
    return out;
  }

  const MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, mei: 4, may: 4, jun: 5, jul: 6, agu: 7, aug: 7, ags: 7, sep: 8, okt: 9, oct: 9, nov: 10, des: 11, dec: 11 };
  function toISO(y, m, d) { return `${y}-${String(m + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`; }
  function parseDate(t) {
    t = String(t || '').trim();
    if (!t) return '';
    let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return toISO(+m[1], +m[2] - 1, +m[3]);
    m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/);
    if (m) {
      let a = +m[1], b = +m[2];
      if (b > 12) [a, b] = [b, a];            // m/d/yyyy
      return toISO(+m[3], b - 1, a);          // d/m/yyyy (asumsi Indonesia)
    }
    m = t.match(/^(\d{1,2})\s+([A-Za-z]{3})[A-Za-z]*\.?\s+(\d{4})/);
    if (m && MONTHS[m[2].toLowerCase()] !== undefined) return toISO(+m[3], MONTHS[m[2].toLowerCase()], +m[1]);
    return '';
  }
  function parseNum(t) {
    t = String(t ?? '').trim();
    if (!t || t === '-') return null;
    const n = parseFloat(t.replace(/\./g, '').replace(',', '.').replace(/[^\d.\-]/g, ''));
    return Number.isFinite(n) ? n : null;
  }
  function normPlatform(p) {
    return String(p || '').replace(/tiktok/ig, 'TikTok').replace(/instagram/ig, 'Instagram').trim();
  }
  const clean = v => { v = String(v || '').trim(); return v === '-' ? '' : v; };

  async function fetchTable(id, sheet, range) {
    const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheet)}&range=${range}&headers=1`;
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const text = await res.text();
    if (/^\s*<(!doctype|html)/i.test(text)) throw new Error('private');
    return parseCSV(text);
  }

  function indexer(header) {
    const h = header.map(x => x.trim().toLowerCase());
    return (...names) => { for (const n of names) { const i = h.indexOf(n.toLowerCase()); if (i >= 0) return i; } return -1; };
  }

  function buildKonten(table) {
    const col = indexer(table[0] || []);
    const I = {
      date: col('Tanggal Upload'), sales: col('Nama Sales'), store: col('Store'), platform: col('Platform'),
      akun: col('Nama Akun / Username'), link: col('Link Konten'), pilar: col('Pilar / Jenis Konten'), hook: col('Hook / Judul Konten'),
      views: col('Views Sementara'), likes: col('Likes'), komentar: col('Komentar'), shares: col('Shares'), saves: col('Saves'),
      profile: col('Profile Visits'), klik: col('Klik WA / Chat Masuk'), leads: col('Leads Potensial'),
      customer: col('Customer Datang'), transaksi: col('Transaksi Service'), status: col('Status Verifikasi')
    };
    if (I.sales < 0 || I.views < 0) throw new Error('format');
    const g = (r, k) => (I[k] >= 0 ? r[I[k]] : '');
    return table.slice(1).filter(r => clean(g(r, 'sales'))).map((r, i) => ({
      no: i + 1,
      date: parseDate(g(r, 'date')),
      sales: clean(g(r, 'sales')), store: clean(g(r, 'store')), platform: normPlatform(g(r, 'platform')) || '-',
      akun: clean(g(r, 'akun')).replace(/^\(|\)$/g, ''), link: clean(g(r, 'link')),
      pilar: clean(g(r, 'pilar')) || '-', hook: clean(g(r, 'hook')),
      views: n0(parseNum(g(r, 'views'))),
      likes: parseNum(g(r, 'likes')), komentar: parseNum(g(r, 'komentar')), shares: parseNum(g(r, 'shares')), saves: parseNum(g(r, 'saves')),
      profile: parseNum(g(r, 'profile')), klik: parseNum(g(r, 'klik')), leads: parseNum(g(r, 'leads')),
      customer: parseNum(g(r, 'customer')), transaksi: parseNum(g(r, 'transaksi')),
      status: STATUSES.includes(clean(g(r, 'status'))) ? clean(g(r, 'status')) : 'Menunggu Review'
    }));
  }

  function buildSales(table, konten) {
    let list = [];
    if (table && table.length) {
      const col = indexer(table[0]);
      const iN = col('Nama Sales'), iS = col('Store'), iT = col('Nama Akun TikTok'), iI = col('Nama Akun Instagram');
      if (iN >= 0) list = table.slice(1).filter(r => clean(r[iN])).map(r => ({
        name: clean(r[iN]), store: clean(r[iS]), tiktok: clean(r[iT]).replace(/^\(|\)$/g, '') || null, instagram: clean(r[iI]).replace(/^\(|\)$/g, '') || null
      }));
    }
    // sales yang ada di data konten tapi belum terdaftar di rekap tetap ditampilkan
    konten.forEach(k => { if (!list.some(s => s.name === k.sales)) list.push({ name: k.sales, store: k.store, tiktok: null, instagram: null }); });
    return list;
  }

  function setSource(kind, text) {
    const el = $('#source');
    el.dataset.state = kind;
    $('#srcText').textContent = text;
    $('#srcRefresh').hidden = !live.id;
    $('#srcBtn').textContent = live.id ? 'Ubah sumber' : 'Hubungkan Google Sheets';
  }
  const clock = d => d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit', second: '2-digit' }).replace(/\./g, ':');

  async function syncLive(manual) {
    if (!live.id || live.busy) return;
    live.busy = true;
    $('#srcRefresh').disabled = true;
    if (manual) setSource('loading', 'Membaca spreadsheet');
    try {
      const [dt, st] = await Promise.all([
        fetchTable(live.id, LIVE.dataSheet, LIVE.dataRange),
        fetchTable(live.id, LIVE.salesSheet, LIVE.salesRange).catch(() => null)
      ]);
      const konten = buildKonten(dt);
      if (!konten.length) throw new Error('empty');
      KONTEN = konten;
      SALES = buildSales(st, konten);
      state.live = true;
      live.last = new Date();
      fillFilters();
      renderAll({ keepTable: false, animateTable: false });
      setSource('ok', `Terhubung langsung ke Google Sheets, diperbarui ${clock(live.last)}`);
    } catch (e) {
      const msg = e.message === 'private' ? 'Spreadsheet belum bisa dibaca. Bagikan dengan akses "Siapa saja yang memiliki link: Pelihat".'
        : e.message === 'format' ? 'Struktur sheet tidak cocok. Pastikan sheet bernama "Data Konten" dengan header di baris 4.'
        : e.message === 'empty' ? 'Sheet Data Konten belum berisi konten.'
        : 'Gagal membaca spreadsheet. Periksa koneksi internet dan ID spreadsheet.';
      setSource('error', msg + (state.live ? ' Menampilkan data terakhir.' : ' Menampilkan data contoh.'));
    } finally {
      live.busy = false;
      $('#srcRefresh').disabled = false;
    }
  }

  function startPolling() {
    clearInterval(live.timer);
    if (!live.id) return;
    live.timer = setInterval(() => { if (!document.hidden) syncLive(false); }, LIVE.refreshMs);
  }

  function extractId(v) {
    v = String(v || '').trim();
    const m = v.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
    if (m) return m[1];
    return /^[a-zA-Z0-9_-]{20,}$/.test(v) ? v : '';
  }

  function connect(id) {
    live.id = id;
    store.set('joss.sheetId', id);
    startPolling();
    syncLive(true);
  }

  function disconnect() {
    clearInterval(live.timer);
    live.id = '';
    store.del('joss.sheetId');
    state.live = false;
    KONTEN = SAMPLE.konten; SALES = SAMPLE.sales;
    fillFilters();
    renderAll({ keepTable: false, animateTable: false });
    setSource('sample', 'Menampilkan data contoh dari file Excel. Hubungkan Google Sheets agar data aktual.');
  }

  function bindSource() {
    const panel = $('#srcPanel'), input = $('#srcInput');
    $('#srcBtn').addEventListener('click', () => {
      panel.hidden = !panel.hidden;
      if (!panel.hidden) { input.value = live.id ? `https://docs.google.com/spreadsheets/d/${live.id}` : ''; input.focus(); }
    });
    $('#srcRefresh').addEventListener('click', () => syncLive(true));
    $('#srcConnect').addEventListener('click', () => {
      const id = extractId(input.value);
      if (!id) { $('#srcHint').textContent = 'Link atau ID spreadsheet tidak valid.'; return; }
      $('#srcHint').textContent = '';
      panel.hidden = true;
      connect(id);
    });
    input.addEventListener('keydown', e => { if (e.key === 'Enter') $('#srcConnect').click(); });
    $('#srcDisconnect').addEventListener('click', () => { panel.hidden = true; disconnect(); });
    document.addEventListener('visibilitychange', () => { if (!document.hidden && live.id) syncLive(false); });

    // ?sheet=LINK_ATAU_ID pada URL juga bisa dipakai
    let fromUrl = '';
    try { fromUrl = extractId(new URLSearchParams(location.search).get('sheet')); } catch (e) { /* abaikan */ }
    if (fromUrl) { live.id = fromUrl; store.set('joss.sheetId', fromUrl); }
    if (live.id) { setSource('loading', 'Membaca spreadsheet'); startPolling(); syncLive(true); }
    else setSource('sample', 'Menampilkan data contoh dari file Excel. Hubungkan Google Sheets agar data aktual.');
  }

  /* ---------------------------------------------------------
     14. Mulai
     --------------------------------------------------------- */
  function init() {
    bindTheme();
    buildKPIs();
    fillFilters();
    renderSteps();
    bindSim();
    bindTable();
    bindTooltip();
    bindNav();
    bindSource();

    $$('.reveal').forEach(el => { if (!el.classList.contains('kpi') && !el.classList.contains('step') && !el.classList.contains('sales-card')) watch(el); });
    renderAll();

    // tandai grid sales sudah pernah dirender, agar render ulang tidak menyembunyikan kartu
    const grid = $('#salesGrid');
    const gio = new IntersectionObserver(es => { if (es.some(e => e.isIntersecting)) { grid._seen = true; gio.disconnect(); } }, { threshold: 0.1 });
    gio.observe(grid);

    // cadangan: jika IntersectionObserver tidak menembak (cetak, screenshot), tampilkan semuanya
    window.addEventListener('beforeprint', () => $$('.reveal').forEach(el => { el.classList.add('in'); activate(el); }));
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
