/* ============================================================
   Portföy Takip - Arayüz (Excel tabanlı PWA)
   Motor: engine.js (PFEngine) · Veri: seed-data.js
   ============================================================ */
(function () {
  'use strict';

  const E = window.PFEngine;
  const SEED = E.SEED;
  if (!E || !SEED) {
    document.body.innerHTML = '<p style="padding:24px;font-family:sans-serif">Veri veya hesaplama motoru yüklenemedi (seed-data.js / engine.js).</p>';
    return;
  }
  const fmtNum = E.fmtNum, fmtTL = E.fmtTL, fmtPct = E.fmtPct, fmtPctSigned = E.fmtPctSigned,
    fmtSignedTL = E.fmtSignedTL, fmtCompact = E.fmtCompact, fmtBirim = E.fmtBirim, fmtDate = E.fmtDate,
    fmtDateShort = E.fmtDateShort, esc = E.esc, signClass = E.signClass, round = E.round, round2 = E.round2,
    round4 = E.round4, parseNum = E.parseNum, fmtInput = E.fmtInput, fmtTime = E.fmtTime, todayISO = E.todayISO,
    fxOn = E.fxOn, inflFactor = E.inflFactor, TUR_AD = E.TUR_AD, TUR_SIRA = E.TUR_SIRA, SINIFLAR = E.SINIFLAR;
  const P = E.P;
  const STORE_KEY = 'pf_excel_pwa_v1';
  const APP_VERSION = '1.0.0';
  const ALIM_KOM_ORANI = E.ALIM_KOM_ORANI;
  const el = function (id) { return document.getElementById(id); };

  /* ------------------------------------------------------------------
     Depolama
  ------------------------------------------------------------------ */
  function loadStore() {
    let s = null;
    try { s = JSON.parse(localStorage.getItem(STORE_KEY) || 'null'); } catch (e) { s = null; }
    if (!s || typeof s !== 'object') s = {};
    if (!s.fiyatlar || typeof s.fiyatlar !== 'object') s.fiyatlar = {};
    if (!Array.isArray(s.kayitlar)) s.kayitlar = [];
    return s;
  }
  let STORE = loadStore();
  function saveStore() {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(STORE)); }
    catch (e) { toast('Değişiklik kaydedilemedi: ' + e.message, 'err'); }
  }

  /* ------------------------------------------------------------------
     Uygulama durumu
  ------------------------------------------------------------------ */
  let DATA = null, CALC = null, HIST = null;
  const ui = {
    page: 'ozet',
    portfoyFilter: 'Tumu', portfoySort: 'deger',
    islemTip: 'Alim', islemKod: '', islemYil: '', islemLimit: 40,
    temettuYil: '', temettuLimit: 30, temettuAcikKod: '',
    chartMetric: 'tl'
  };
  let deferredPrompt = null;
  let refreshing = false;
  let formState = null;

  function recalc() {
    DATA = E.buildData(STORE);
    CALC = E.computeAll(DATA);
    HIST = E.buildHistory(DATA, CALC);
  }

  /* ------------------------------------------------------------------
     Toast & modal
  ------------------------------------------------------------------ */
  let toastTimer = null;
  function toast(msg, kind) {
    const t = el('toast'); if (!t) return;
    t.textContent = msg;
    t.className = 'toast show' + (kind === 'err' ? ' err' : kind === 'ok' ? ' ok' : '');
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.className = 'toast'; }, 3600);
  }
  function openModal(html) {
    const root = el('modal-root');
    root.innerHTML = '<div class="modal-backdrop" data-action="modal-backdrop"><div class="sheet" role="dialog" aria-modal="true">' + html + '</div></div>';
    document.body.style.overflow = 'hidden';
  }
  function closeModal() {
    const root = el('modal-root');
    if (root) root.innerHTML = '';
    document.body.style.overflow = '';
  }

  /* ------------------------------------------------------------------
     Ortak parçalar
  ------------------------------------------------------------------ */
  function qtyText(a) {
    if (a.tur === 'TL') return fmtNum(a.mevcut, 0) + ' ₺';
    if (a.kod === 'USD') return fmtNum(a.mevcut, 2) + ' $';
    if (a.kod === 'EURO') return fmtNum(a.mevcut, 2) + ' €';
    if (a.tur === 'Altin') return fmtNum(a.mevcut, 2) + ' gr';
    const dec = Math.abs(a.mevcut - Math.round(a.mevcut)) > 1e-6 ? 2 : 0;
    return fmtNum(a.mevcut, dec) + ' adet';
  }
  function qtyUnit(a) {
    if (a.tur === 'TL') return '₺';
    if (a.kod === 'USD') return '$';
    if (a.kod === 'EURO') return '€';
    if (a.tur === 'Altin') return 'gr';
    return 'adet';
  }
  function priceDec(v) {
    if (v === null || v === undefined) return 2;
    if (Math.abs(v) >= 1) return 2;
    if (Math.abs(v) >= 0.1) return 4;
    return 6;
  }
  function metaText(a) {
    if (a.tur === 'TL') return qtyText(a) + ' × 1,00 ₺';
    return qtyText(a) + ' × ' + fmtNum(a.fiyat, priceDec(a.fiyat)) + ' ₺';
  }
  function kaynakText(k) { return k === 'excel' ? 'Excel' : k === 'canli' ? 'Canlı' : 'Elle'; }
  function logoIcon(n) {
    if (n === 'usd') return '$';
    if (n === 'eur') return '€';
    return 'Au';
  }

  /* ------------------------------------------------------------------
     Özet
  ------------------------------------------------------------------ */
  function cmpRowOzet(k) {
    const x = CALC.compare[k];
    const cls = k === 'usd' ? 'usd' : k === 'eur' ? 'eur' : 'altin';
    const fc = signClass(x.farkBirim);
    return '<div class="cmp-row">' +
      '<div class="cmp-ico ' + cls + '">' + logoIcon(k) + '</div>' +
      '<div class="cmp-main">' +
        '<div class="cmp-title">' + x.ad + ' <span class="cmp-kur">1 ' + (k === 'altin' ? 'gr' : 'birim') + ' = ' + fmtNum(x.kur, k === 'altin' ? 2 : 4) + ' ₺</span></div>' +
        '<div class="cmp-vals"><span>Portföy: <b>' + fmtBirim(k, x.portfoyBirim) + '</b></span><span>Alsaydım: <b>' + fmtBirim(k, x.birim) + '</b></span></div>' +
      '</div>' +
      '<div class="cmp-fark ' + fc + '"><b>' + (x.farkBirim >= 0 ? '+' : '') + fmtBirim(k, x.farkBirim) + '</b><span>' + fmtPctSigned(x.farkYuzde) + '</span><small>' + fmtSignedTL(x.farkTl) + '</small></div>' +
    '</div>';
  }

  function renderOzet() {
    const c = CALC, t = c.totals, d = c.dividends;
    const cur = d.byYear.find(function (y) { return y.yil === d.curYear; }) || null;
    const top3 = d.byCompany.slice(0, 3);
    const maxY = Math.max.apply(null, d.byYear.map(function (y) { return y.temettu; }).concat([1]));
    const heroFarkCls = t.kar >= 0 ? '#bbf7d0' : '#fecaca';

    let html = '';
    html += '<div class="hero">' +
      '<div class="hero-top"><span class="hero-label">Toplam Portföy Değeri</span><span class="hero-date">Fiyat: ' + fmtDate(c.priceDate) + '</span></div>' +
      '<div class="hero-value">' + fmtTL(t.deger) + '</div>' +
      '<div class="hero-sub"><span class="pill" style="color:' + heroFarkCls + '">' + (t.kar >= 0 ? '+' : '') + fmtTL(t.kar) + ' (' + fmtPctSigned(t.karYuzde) + ')</span><span>Net yatırılan: ' + fmtTL(t.netYatirilan) + '</span></div>' +
      '<div class="hero-units">' +
        '<div><b>' + fmtBirim('usd', c.units.usd) + '</b><span>Dolar karşılığı</span></div>' +
        '<div><b>' + fmtBirim('eur', c.units.eur) + '</b><span>Euro karşılığı</span></div>' +
        '<div><b>' + fmtBirim('altin', c.units.altin) + '</b><span>Altın karşılığı</span></div>' +
      '</div>' +
    '</div>';

    html += '<div class="kpi-grid">' +
      '<div class="kpi"><div class="kpi-label">Net Yatırılan</div><div class="kpi-value">' + fmtTL(t.netYatirilan) + '</div><div class="kpi-sub">Brüt: ' + fmtTL(t.yatirilan) + '</div></div>' +
      '<div class="kpi"><div class="kpi-label">Toplam Kâr</div><div class="kpi-value ' + signClass(t.kar) + '">' + fmtSignedTL(t.kar) + '</div><div class="kpi-sub"><span class="' + signClass(t.kar) + '">' + fmtPctSigned(t.karYuzde) + '</span> · Değer − net yatırılan</div></div>' +
      '<div class="kpi"><div class="kpi-label">Reel Kâr (TÜFE)</div><div class="kpi-value ' + signClass(t.reelKar) + '">' + fmtSignedTL(t.reelKar) + '</div><div class="kpi-sub"><span class="' + signClass(t.reelKar) + '">' + fmtPctSigned(t.reelKarYuzde) + '</span> · Enflasyon bazlı maliyet</div></div>' +
      '<div class="kpi"><div class="kpi-label">Alınan Temettü</div><div class="kpi-value">' + fmtTL(t.alinanTemettu) + '</div><div class="kpi-sub">' + (cur ? cur.yil + ': ' + fmtTL(cur.temettu) + ' · toplam ' + d.records.length + ' kayıt' : '—') + '</div></div>' +
    '</div>';

    html += '<div class="card">' +
      '<div class="card-head"><h2>Döviz ve Altın Karşılığı</h2><button class="link-btn" data-goto="kiyaslama">Detay</button></div>' +
      '<p class="cmp-intro">Tüm alım tutarlarını işlem günkü kurdan o varlıkta tutsaydınız (satışlar düşülmüş) bugünkü birim miktarı ile portföyün aynı birimdeki karşılığı karşılaştırılır.</p>' +
      cmpRowOzet('usd') + cmpRowOzet('eur') + cmpRowOzet('altin') +
    '</div>';

    const stack = c.classes.filter(function (x) { return x.deger > 0; }).map(function (x) {
      return '<span style="width:' + (x.sepet * 100).toFixed(2) + '%;background:' + x.renk + '"></span>';
    }).join('');
    const alloc = c.classes.map(function (x) {
      return '<div class="alloc-row">' +
        '<div class="alloc-name"><span class="dot" style="background:' + x.renk + '"></span>' + x.ad + '<small class="' + signClass(x.kar) + '">' + fmtPctSigned(x.karYuzde) + ' kâr</small></div>' +
        '<div class="alloc-val">' + fmtTL(x.deger) + '</div>' +
        '<div class="alloc-pct">' + fmtPct(x.sepet) + '</div>' +
      '</div>';
    }).join('');
    html += '<div class="card"><h2>Varlık Dağılımı</h2><div class="stackbar">' + stack + '</div>' + alloc + '</div>';

    const bars = d.byYear.map(function (y) {
      const h = Math.max(4, Math.round(78 * y.temettu / maxY));
      return '<div class="dv-col"><div class="dv-val">' + fmtCompact(y.temettu) + '</div><div class="dv-bar" style="height:' + h + 'px"></div><div class="dv-lbl">' + y.yil + '</div></div>';
    }).join('');
    html += '<div class="card">' +
      '<div class="card-head"><h2>Temettü Özeti</h2><button class="link-btn" data-goto="temettu">Tümü</button></div>' +
      '<div class="kpi-grid" style="margin-bottom:8px">' +
        '<div class="kpi"><div class="kpi-label">Toplam Temettü</div><div class="kpi-value">' + fmtTL(d.total) + '</div><div class="kpi-sub">' + d.byCompany.length + ' şirket · ' + d.records.length + ' kayıt</div></div>' +
        '<div class="kpi"><div class="kpi-label">' + (cur ? cur.yil : 'Bu Yıl') + '</div><div class="kpi-value">' + fmtTL(cur ? cur.temettu : 0) + '</div><div class="kpi-sub">Aylık ort. ' + fmtTL(cur ? cur.temettu / 12 : 0) + '</div></div>' +
      '</div>' +
      '<div class="dv-bars">' + bars + '</div>' +
      '<div class="divider"></div>' +
      '<div class="summary-line">' + top3.map(function (x) { return '<span><b>' + esc(x.kod) + '</b> ' + fmtTL(x.toplam) + '</span>'; }).join('') + '</div>' +
    '</div>';

    html += '<div class="card"><h2>Diğer Kalemler</h2>' +
      '<div class="kv"><span>Vadeli hesap faiz geliri</span><span>' + fmtTL(c.other.vadeliFaiz) + '</span></div>' +
      '<div class="kv"><span>Kira geliri (Excel)</span><span>' + fmtTL(c.other.kira) + '</span></div>' +
      '<div class="kv big"><span>Toplam diğer gelir</span><span>' + fmtTL(c.other.digerToplam) + '</span></div>' +
      '<div class="kv"><span>Hisse ana parasından kalan</span><span>' + fmtTL(c.other.kalan) + '</span></div>' +
      '<p class="small muted" style="margin-top:6px">Hisse senedi net ana parası ' + fmtTL(c.other.hisseAna) + ' − diğer gelirler ' + fmtTL(c.other.digerToplam) + '</p>' +
    '</div>';

    html += '<div class="card"><h2>Şahsi Toplam</h2>' +
      '<div class="kv"><span>İlkay — ' + fmtNum(c.other.ilkayAltinGr, 0) + ' gr altın</span><span>' + fmtTL(c.other.ilkayAltinTL) + '</span></div>' +
      '<div class="kv"><span>İlkay — ' + fmtNum(c.other.ilkayUsd, 0) + ' $</span><span>' + fmtTL(c.other.ilkayUsdTL) + '</span></div>' +
      '<div class="kv"><span>İlkay toplam</span><span>' + fmtTL(c.other.ilkayToplam) + '</span></div>' +
      '<div class="kv"><span>Haydar toplam (portföy)</span><span>' + fmtTL(c.other.haydarToplam) + '</span></div>' +
      '<div class="kv big"><span>Genel toplam</span><span>' + fmtTL(c.other.genelToplam) + '</span></div>' +
      '<p class="small muted" style="margin-top:6px">Excel’deki kayıtlı değerler (14.12.2026): İlkay 1.797.017 ₺ · Haydar 8.800.769 ₺ · Genel 10.597.786 ₺. Burada 16.12.2026 tarihli BIMAS alımı da dahildir.</p>' +
    '</div>';

    html += '<div class="card note-card"><p><b>Nasıl hesaplanıyor?</b> Bu ekran <b>Alım Satım Bilgileri.xlsm</b> dosyasındaki Portföy, Alımlar, Satımlar, Temettüler, DovizAltin ve Değişim sayfalarından üretilen başlangıç verisiyle çalışır. Fiyatlar Excel’deki ' + fmtDate(SEED.meta.asOf) + ' tarihli değerlerdir; Portföy ekranındaki varlık detayından veya Ayarlar’dan fiyatları güncelleyebilirsiniz. Excel’deki Portföy toplamı 8.800.769 ₺’dir; 16.12.2026 tarihli BIMAS alımı (4 adet) dahil edildiğinde toplam ' + fmtTL(t.deger) + ' olur. Yatırım tavsiyesi değildir.</p></div>';

    el('page-ozet').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     Portföy
  ------------------------------------------------------------------ */
  function assetCardHTML(a) {
    const karCls = signClass(a.kar);
    const pctPart = a.netYatirilan > 0 ? ' (' + fmtPctSigned(a.karYuzde) + ')' : '';
    const hedefBar = a.hedef ? '<div class="target"><span class="tbar"><div style="width:' + (a.hedefYuzde * 100).toFixed(1) + '%"></div></span><span>Hedef %' + fmtNum(a.hedefYuzde * 100, 1) + '</span></div>' : '<span></span>';
    const reelPct = Math.abs(a.reelMaliyet) > 1e-9 ? ' (' + fmtPctSigned(a.reelKarYuzde) + ')' : '';
    const temettuTxt = a.alinanTemettu > 0 ? fmtTL(a.alinanTemettu) + (a.netYatirilan > 0 ? ' · ' + fmtPct(a.temettuVerimi) : '') : '—';
    return '<div class="asset-card" data-action="asset-detail" data-kod="' + esc(a.kod) + '">' +
      '<div class="asset-top">' +
        '<div class="asset-id"><span class="asset-code">' + esc(a.kod) + '</span><span class="badge t-' + a.tur + '">' + TUR_AD[a.tur] + '</span>' + (a.sektor ? '<span class="asset-sector">' + esc(a.sektor) + '</span>' : '') + '</div>' +
        '<div class="asset-val"><b>' + fmtTL(a.deger) + '</b><span class="' + karCls + '">' + (a.kar >= 0 ? '+' : '') + fmtTL(a.kar) + pctPart + '</span></div>' +
      '</div>' +
      '<div class="asset-meta"><span>' + metaText(a) + '</span><span>Pay %' + fmtNum(a.oran * 100, 1) + '</span></div>' +
      '<div class="sharebar"><div style="width:' + Math.min(100, a.oran * 100).toFixed(2) + '%"></div></div>' +
      '<div class="asset-grid">' +
        '<div><small>Net Yatırılan</small><b>' + fmtSignedTL(a.netYatirilan) + '</b></div>' +
        '<div><small>Maliyet (birim)</small><b>' + (Math.abs(a.mevcut) > 1e-9 ? fmtTL(a.maliyet, 2) : '—') + '</b></div>' +
        '<div><small>Alınan Temettü</small><b>' + temettuTxt + '</b></div>' +
        '<div><small>Reel Kâr (TÜFE)</small><b class="' + signClass(a.reelKar) + '">' + fmtSignedTL(a.reelKar) + reelPct + '</b></div>' +
      '</div>' +
      '<div class="asset-foot">' +
        hedefBar +
        '<span>' + fmtNum(a.fiyat, priceDec(a.fiyat)) + ' ₺ · ' + fmtDate(a.fiyatTarih) + ' · ' + kaynakText(a.fiyatKaynak) + '</span>' +
      '</div>' +
    '</div>';
  }

  function renderPortfoy() {
    const t = CALC.totals;
    let html = '<div class="card compact"><div class="summary-line">' +
      '<span><b>' + CALC.assets.length + '</b> varlık</span>' +
      '<span>Toplam <b>' + fmtTL(t.deger) + '</b></span>' +
      '<span>Kâr <b class="' + signClass(t.kar) + '">' + fmtSignedTL(t.kar) + ' (' + fmtPctSigned(t.karYuzde) + ')</b></span>' +
      '<span>Temettü <b>' + fmtTL(t.alinanTemettu) + '</b></span>' +
    '</div></div>';

    const counts = {};
    CALC.assets.forEach(function (a) { counts[a.tur] = (counts[a.tur] || 0) + 1; });
    html += '<div class="toolbar"><div class="chips">';
    html += '<button class="chip' + (ui.portfoyFilter === 'Tumu' ? ' active' : '') + '" data-action="pf-filter" data-val="Tumu">Tümü <small>' + CALC.assets.length + '</small></button>';
    TUR_SIRA.forEach(function (tur) {
      html += '<button class="chip' + (ui.portfoyFilter === tur ? ' active' : '') + '" data-action="pf-filter" data-val="' + tur + '">' + TUR_AD[tur] + ' <small>' + (counts[tur] || 0) + '</small></button>';
    });
    html += '</div>';
    html += '<select class="select" id="pf-sort" aria-label="Sıralama">' +
      '<option value="deger"' + (ui.portfoySort === 'deger' ? ' selected' : '') + '>Sırala: Değer (yüksek → düşük)</option>' +
      '<option value="karYuzde"' + (ui.portfoySort === 'karYuzde' ? ' selected' : '') + '>Sırala: Kâr % (yüksek → düşük)</option>' +
      '<option value="karYuzdeAsc"' + (ui.portfoySort === 'karYuzdeAsc' ? ' selected' : '') + '>Sırala: Kâr % (düşük → yüksek)</option>' +
      '<option value="kar"' + (ui.portfoySort === 'kar' ? ' selected' : '') + '>Sırala: Kâr tutarı</option>' +
      '<option value="temettu"' + (ui.portfoySort === 'temettu' ? ' selected' : '') + '>Sırala: Alınan temettü</option>' +
      '<option value="ad"' + (ui.portfoySort === 'ad' ? ' selected' : '') + '>Sırala: İsim (A → Z)</option>' +
    '</select></div>';

    let list = CALC.assets.filter(function (a) { return ui.portfoyFilter === 'Tumu' || a.tur === ui.portfoyFilter; });
    const sorters = {
      deger: function (a, b) { return b.deger - a.deger; },
      karYuzde: function (a, b) { return (b.netYatirilan > 0 ? b.karYuzde : -9e9) - (a.netYatirilan > 0 ? a.karYuzde : -9e9); },
      karYuzdeAsc: function (a, b) { return (a.netYatirilan > 0 ? a.karYuzde : 9e9) - (b.netYatirilan > 0 ? b.karYuzde : 9e9); },
      kar: function (a, b) { return b.kar - a.kar; },
      temettu: function (a, b) { return b.alinanTemettu - a.alinanTemettu; },
      ad: function (a, b) { return a.kod.localeCompare(b.kod); }
    };
    list = list.slice().sort(sorters[ui.portfoySort] || sorters.deger);
    html += list.map(assetCardHTML).join('') || '<div class="empty">Bu sınıfta varlık yok.</div>';
    el('page-portfoy').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     İşlemler (Alımlar / Satımlar)
  ------------------------------------------------------------------ */
  function txItemHTML(x, tip) {
    const tl = x.toplam || 0;
    const usd = x.usdKur ? tl / x.usdKur : null;
    const eur = x.eurKur ? tl / x.eurKur : null;
    const xau = x.xauKur ? tl / x.xauKur : null;
    const bedelsiz = x.bedelsiz || x.tip === 'Bedelsiz';
    const bedelsizTxt = bedelsiz ? (tl > 0 ? 'Bedelli/Bedelsiz' : 'Bedelsiz') : '';
    const fiyatTxt = bedelsiz && x.fiyat === 0 ? 'bedelsiz' : fmtTL(x.fiyat, 2);
    const reel = round2(tl * inflFactor(x.tarih));
    const fxLine = (usd !== null ? fmtNum(usd, 2) + ' $' : '') + (eur !== null ? ' · ' + fmtNum(eur, 2) + ' €' : '') + (xau !== null ? ' · ' + fmtNum(xau, 4) + ' gr' : '');
    const kurLine = (x.usdKur ? fmtNum(x.usdKur, 4) + ' ₺/$' : '') + (x.eurKur ? ' · ' + fmtNum(x.eurKur, 4) + ' ₺/€' : '') + (x.xauKur ? ' · ' + fmtNum(x.xauKur, 2) + ' ₺/gr' : '');
    return '<div class="tx-item" data-action="tx-toggle">' +
      '<div class="tx-main">' +
        '<div class="tx-left"><span class="tx-date">' + fmtDate(x.tarih) + '</span><b class="tx-code">' + esc(x.kod) + '</b>' +
          (bedelsiz ? '<span class="badge elle">' + bedelsizTxt + '</span>' : '') +
          (x.kaynak === 'kullanici' ? '<span class="badge elle">Elle</span>' : '') +
        '</div>' +
        '<div class="tx-right">' + fmtTL(tl, 2) + '</div>' +
      '</div>' +
      '<div class="tx-sub"><span>' + fmtNum(x.adet, 4) + ' adet × ' + fiyatTxt + (x.komisyon ? ' · Kom. ' + fmtNum(x.komisyon, 2) + ' ₺' : '') + '</span><span class="tx-fx">' + fxLine + '</span></div>' +
      '<div class="tx-detail">' +
        '<div class="row"><span>' + (tip === 'Alim' ? 'Alım tutarı' : 'Satım tutarı') + '</span><span>' + fmtTL(tl, 2) + '</span></div>' +
        '<div class="row"><span>İşlem günü kurları</span><span>' + (kurLine || '—') + '</span></div>' +
        '<div class="row"><span>Döviz / altın karşılığı</span><span>' + (fxLine || '—') + '</span></div>' +
        '<div class="row"><span>TÜFE reel maliyet (bugünkü alım gücü)</span><span>' + fmtTL(reel, 2) + '</span></div>' +
        (x.not ? '<div class="row"><span>Not</span><span>' + esc(x.not) + '</span></div>' : '') +
        '<div class="row"><span>Kaynak</span><span>' + (x.kaynak === 'kullanici' ? 'Elle eklendi' : 'Excel (' + (tip === 'Alim' ? 'Alımlar' : 'Satımlar') + ')') + '</span></div>' +
        (x.kaynak === 'kullanici' ? '<button class="del-btn" data-action="del-kayit" data-id="' + esc(x.id) + '">Kaydı Sil</button>' : '') +
      '</div>' +
    '</div>';
  }

  function renderIslemler() {
    const tip = ui.islemTip;
    const kaynak = tip === 'Alim' ? DATA.trades : DATA.sales;
    const yillar = Array.from(new Set(kaynak.map(function (x) { return x.tarih.slice(0, 4); }))).sort().reverse();
    if (ui.islemYil && yillar.indexOf(ui.islemYil) < 0) ui.islemYil = '';
    const kodSet = {};
    kaynak.forEach(function (x) { kodSet[x.kod] = (kodSet[x.kod] || 0) + 1; });
    const kodlar = Object.keys(kodSet).sort(function (a, b) { return a.localeCompare(b); });
    if (ui.islemKod && !kodSet[ui.islemKod]) ui.islemKod = '';

    let html = '<div class="segmented">' +
      '<button class="' + (tip === 'Alim' ? 'active' : '') + '" data-action="islem-tip" data-val="Alim">Alımlar <small>(' + DATA.trades.length + ')</small></button>' +
      '<button class="' + (tip === 'Satim' ? 'active' : '') + '" data-action="islem-tip" data-val="Satim">Satımlar <small>(' + DATA.sales.length + ')</small></button>' +
    '</div>';
    html += '<div class="filters">' +
      '<select class="select" id="islem-kod" aria-label="Varlık filtresi"><option value="">Tüm varlıklar</option>' +
        kodlar.map(function (k) { return '<option value="' + esc(k) + '"' + (ui.islemKod === k ? ' selected' : '') + '>' + esc(k) + ' (' + kodSet[k] + ')</option>'; }).join('') +
      '</select>' +
      '<select class="select" id="islem-yil" aria-label="Yıl filtresi"><option value="">Tüm yıllar</option>' +
        yillar.map(function (y) { return '<option value="' + y + '"' + (ui.islemYil === y ? ' selected' : '') + '>' + y + '</option>'; }).join('') +
      '</select>' +
    '</div>';

    const filtreli = kaynak.filter(function (x) {
      return (!ui.islemKod || x.kod === ui.islemKod) && (!ui.islemYil || x.tarih.slice(0, 4) === ui.islemYil);
    }).sort(function (a, b) {
      return b.tarih.localeCompare(a.tarih) || String(b.id).localeCompare(String(a.id));
    });

    let sumT = 0, sumUsd = 0, sumEur = 0, sumXau = 0;
    filtreli.forEach(function (x) {
      sumT += x.toplam || 0;
      if (x.usdKur) sumUsd += x.toplam / x.usdKur;
      if (x.eurKur) sumEur += x.toplam / x.eurKur;
      if (x.xauKur) sumXau += x.toplam / x.xauKur;
    });
    html += '<div class="card compact"><div class="summary-line">' +
      '<span><b>' + filtreli.length + '</b> ' + (tip === 'Alim' ? 'alım' : 'satım') + '</span>' +
      '<span>Toplam <b>' + fmtTL(sumT, 2) + '</b></span>' +
      '<span><b>' + fmtNum(sumUsd, 0) + ' $</b></span>' +
      '<span><b>' + fmtNum(sumEur, 0) + ' €</b></span>' +
      '<span><b>' + fmtNum(sumXau, 1) + ' gr</b></span>' +
    '</div><p class="small muted" style="margin-top:5px">Döviz / altın karşılığı, her işlemin kendi günkü kuru üzerinden toplanır. Bir satıra dokunarak kur, TÜFE reel maliyeti ve detayları görebilirsiniz.</p></div>';

    const goster = filtreli.slice(0, ui.islemLimit);
    html += goster.map(function (x) { return txItemHTML(x, tip); }).join('') || '<div class="empty">Bu filtrede kayıt yok.</div>';
    if (filtreli.length > goster.length) {
      html += '<button class="more-btn" data-action="islem-more">Daha fazla göster (' + (filtreli.length - goster.length) + ' kayıt)</button>';
    }
    el('page-islemler').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     Temettüler
  ------------------------------------------------------------------ */
  function divItemHTML(d) {
    return '<div class="tx-item" data-action="tx-toggle">' +
      '<div class="tx-main">' +
        '<div class="tx-left"><span class="tx-date">' + fmtDate(d.tarih) + '</span><b class="tx-code">' + esc(d.kod) + '</b>' + (d.kaynak === 'kullanici' ? '<span class="badge elle">Elle</span>' : '') + '</div>' +
        '<div class="tx-right">' + fmtTL(d.toplam, 2) + '</div>' +
      '</div>' +
      '<div class="tx-sub"><span>Brüt ' + fmtNum(d.brut, 4) + ' ₺ × ' + fmtNum(d.lot, 0) + ' lot</span><span class="tx-fx">Net ' + fmtNum(d.net, 4) + ' ₺/hisse</span></div>' +
      '<div class="tx-detail">' +
        '<div class="row"><span>Brüt temettü / hisse</span><span>' + fmtNum(d.brut, 4) + ' ₺</span></div>' +
        '<div class="row"><span>Net temettü / hisse (%15 stopaj)</span><span>' + fmtNum(d.net, 4) + ' ₺</span></div>' +
        '<div class="row"><span>Lot (temettü günü eldeki)</span><span>' + fmtNum(d.lot, 2) + '</span></div>' +
        '<div class="row"><span>Düzeltme</span><span>' + fmtNum(d.duzeltme || 0, 2) + ' ₺</span></div>' +
        '<div class="row"><span>Toplam (komisyon sonrası)</span><span>' + fmtTL(d.toplam, 2) + '</span></div>' +
        '<div class="row"><span>O günkü maliyet bazı</span><span>' + fmtTL(d.maliyet, 2) + '</span></div>' +
        '<div class="row"><span>Maliyetten verim</span><span>' + (d.verim !== null && d.verim !== undefined ? fmtPctSigned(d.verim, 2) : '—') + '</span></div>' +
        (d.not ? '<div class="row"><span>Not</span><span>' + esc(d.not) + '</span></div>' : '') +
        '<div class="row"><span>Kaynak</span><span>' + (d.kaynak === 'kullanici' ? 'Elle eklendi' : 'Excel (Temettüler)') + '</span></div>' +
        (d.kaynak === 'kullanici' ? '<button class="del-btn" data-action="del-kayit" data-id="' + esc(d.id) + '">Kaydı Sil</button>' : '') +
      '</div>' +
    '</div>';
  }

  function renderTemettu() {
    const d = CALC.dividends;
    const cur = d.byYear.find(function (y) { return y.yil === d.curYear; }) || null;
    const sepet = CALC.other.temettuSepeti;
    const maxY = Math.max.apply(null, d.byYear.map(function (y) { return y.temettu; }).concat([1]));

    let html = '<div class="kpi-grid">' +
      '<div class="kpi"><div class="kpi-label">Toplam Temettü</div><div class="kpi-value">' + fmtTL(d.total) + '</div><div class="kpi-sub">' + d.records.length + ' kayıt · ' + d.byCompany.length + ' şirket</div></div>' +
      '<div class="kpi"><div class="kpi-label">' + (cur ? cur.yil : 'Bu Yıl') + ' Temettüsü</div><div class="kpi-value">' + fmtTL(cur ? cur.temettu : 0) + '</div><div class="kpi-sub">Aylık ort. ' + fmtTL(cur ? cur.temettu / 12 : 0) + '</div></div>' +
      '<div class="kpi"><div class="kpi-label">Maliyet Verimi</div><div class="kpi-value">' + (d.toplamVerim !== null ? fmtPct(d.toplamVerim) : '—') + '</div><div class="kpi-sub">Temettü ÷ yıllık maliyet bazı</div></div>' +
      '<div class="kpi"><div class="kpi-label">Temettü Sepeti</div><div class="kpi-value">' + fmtTL(sepet.deger) + '</div><div class="kpi-sub">Ana para ' + fmtTL(sepet.anaPara) + ' · Kâr ' + fmtTL(sepet.kar) + '</div></div>' +
    '</div>';

    // Yıllara göre
    const bars = d.byYear.map(function (y) {
      const h = Math.max(4, Math.round(82 * y.temettu / maxY));
      return '<div class="dv-col"><div class="dv-val">' + fmtCompact(y.temettu) + '</div><div class="dv-bar" style="height:' + h + 'px"></div><div class="dv-lbl">' + y.yil + '</div></div>';
    }).join('');
    let rows = d.byYear.map(function (y) {
      return '<div class="dv-trow"><span>' + y.yil + '</span><span>' + fmtTL(y.temettu, 0) + '</span><span>' + fmtTL(y.maliyet, 0) + '</span><span class="' + signClass(y.verim === null ? 0 : y.verim) + '">' + (y.verim === null ? '—' : fmtPctSigned(y.verim, 2)) + '</span><span>' + fmtTL(y.aylik, 0) + '</span></div>';
    }).join('');
    html += '<div class="card"><h2>Yıllara Göre Temettü</h2>' +
      '<div class="dv-bars">' + bars + '</div>' +
      '<div class="dv-table">' +
        '<div class="dv-trow head"><span>Yıl</span><span>Temettü</span><span>Maliyet</span><span>Verim</span><span>Aylık</span></div>' + rows +
      '</div>' +
      '<p class="small muted" style="margin-top:8px">Maliyet sütunu, Excel’deki Temettüler sayfasında o yılki temettülerin karşılaştırıldığı maliyet bazıdır (negatif olabilir). Aylık = yıllık temettü ÷ 12.</p>' +
    '</div>';

    // Şirket bazında
    let co = d.byCompany.map(function (x) {
      const open = ui.temettuAcikKod === x.kod;
      const recs = x.kayitlar.map(function (r) {
        return '<div class="co-rec"><span>' + fmtDate(r.tarih) + '</span><span>Brüt ' + fmtNum(r.brut, 4) + ' ₺ · ' + fmtNum(r.lot, 0) + ' lot</span><b>' + fmtTL(r.toplam, 2) + '</b></div>';
      }).join('');
      return '<div class="co-item' + (open ? ' open' : '') + '">' +
        '<div class="co-head" data-action="co-toggle" data-kod="' + esc(x.kod) + '">' +
          '<div class="co-left"><div class="co-name">' + esc(x.kod) + ' <span class="badge t-' + x.tur + '">' + TUR_AD[x.tur] + '</span></div>' +
            '<div class="co-meta">' + x.adet + ' temettü · son ' + fmtDate(x.sonTarih) + ' · son brüt ' + fmtNum(x.sonBrut, 4) + ' ₺ · elde ' + fmtNum(x.mevcut, 0) + ' adet</div>' +
          '</div>' +
          '<div class="co-right"><b>' + fmtTL(x.toplam) + '</b><span>Pay %' + fmtNum(x.hissePay * 100, 1) + (x.temettuVerimi && x.netYatirilan > 0 ? ' · Verim ' + fmtPct(x.temettuVerimi) : '') + '</span></div>' +
        '</div>' +
        '<div class="co-bar"><div style="width:' + (x.hissePay * 100).toFixed(2) + '%"></div></div>' +
        '<div class="co-detail">' +
          '<div class="co-meta" style="margin-bottom:5px">Net yatırılan ' + fmtTL(x.netYatirilan) + ' · son işlemde maliyetten verim ' + (x.sonVerim !== null && x.sonVerim !== undefined ? fmtPctSigned(x.sonVerim, 2) : '—') + '</div>' +
          recs +
        '</div>' +
      '</div>';
    }).join('');
    html += '<div class="card"><h2>Şirket Bazında Temettüler</h2><p class="small muted" style="margin-bottom:8px">Toplam tutara göre sıralı. Şirkete dokunarak tüm temettü geçmişini açabilirsiniz.</p>' + co + '</div>';

    // Projeksiyon
    const proj = (SEED.divProj || []).filter(function (p) { return p.yil >= 2027; });
    let projRows = proj.map(function (p) {
      return '<tr><td>' + p.yil + '</td><td>' + fmtTL(p.q, 0) + '</td><td>' + fmtTL(p.t, 0) + '</td></tr>';
    }).join('');
    html += '<div class="card"><h2>Gelecek Projeksiyonu <span class="sub-tag">Excel varsayımı</span></h2>' +
      '<div class="table-wrap"><table class="tbl"><thead><tr><th>Yıl</th><th>1,87× büyüme serisi</th><th>2× katlanma serisi</th></tr></thead><tbody>' + projRows + '</tbody></table></div>' +
      '<p class="small muted" style="margin-top:8px">Bu değerler Excel’deki Temettüler sayfasında bulunan varsayımsal projeksiyondur (2026 sonrası için sırasıyla ~%87 büyüme ve her yıl 2 katına çıkma). Gerçekleşme garantisi yoktur; yatırım tavsiyesi değildir.</p>' +
    '</div>';

    // Kayıtlar
    const yillar = d.byYear.map(function (y) { return String(y.yil); }).reverse();
    let chips = '<button class="chip' + (ui.temettuYil === '' ? ' active' : '') + '" data-action="temettu-yil" data-val="">Tümü <small>' + d.records.length + '</small></button>';
    yillar.forEach(function (y) {
      const c = d.records.filter(function (r) { return String(r.yil) === y; }).length;
      chips += '<button class="chip' + (ui.temettuYil === y ? ' active' : '') + '" data-action="temettu-yil" data-val="' + y + '">' + y + ' <small>' + c + '</small></button>';
    });
    const recs = d.records.filter(function (r) { return ui.temettuYil === '' || String(r.yil) === ui.temettuYil; });
    const goster = recs.slice(0, ui.temettuLimit);
    let recHtml = goster.map(divItemHTML).join('') || '<div class="empty">Kayıt yok.</div>';
    if (recs.length > goster.length) recHtml += '<button class="more-btn" data-action="temettu-more">Daha fazla göster (' + (recs.length - goster.length) + ' kayıt)</button>';
    html += '<div class="card"><h2>Temettü Kayıtları</h2><div class="chips">' + chips + '</div>' + recHtml + '</div>';

    el('page-temettu').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     Döviz & Altın (Karşılaştırma + Grafik)
  ------------------------------------------------------------------ */
  function axisFmt(v, metric) {
    if (metric === 'altin') return fmtNum(v, Math.abs(v) < 100 ? 1 : 0) + ' gr';
    const a = Math.abs(v);
    let s;
    if (a >= 1e9) s = fmtNum(v / 1e9, 2) + ' Mr';
    else if (a >= 1e6) s = fmtNum(v / 1e6, 2) + ' Mn';
    else if (a >= 1e3) s = fmtNum(v / 1e3, 1) + ' B';
    else s = fmtNum(v, 1);
    return s + (metric === 'tl' ? ' ₺' : metric === 'usd' ? ' $' : ' €');
  }
  function metricVal(metric, v) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    if (metric === 'tl') return fmtTL(v);
    return fmtBirim(metric, v, metric === 'altin' ? 1 : 0);
  }

  function svgChart(points, benchPoints, metric) {
    if (!points || points.length < 2) return '<div class="empty">Grafik için yeterli veri yok.</div>';
    const W = 640, H = 250, L = 58, R = 12, T = 16, B = 26;
    const mw = W - L - R, mh = H - T - B;
    let all = points.map(function (p) { return p.v; });
    if (benchPoints) all = all.concat(benchPoints.map(function (p) { return p.v; }));
    all = all.filter(function (v) { return isFinite(v); });
    let min = Math.min.apply(null, all), max = Math.max.apply(null, all);
    if (!isFinite(min) || !isFinite(max)) return '<div class="empty">Grafik için veri yok.</div>';
    if (min === max) { min = min * 0.98; max = max * 1.02; if (min === max) { min -= 1; max += 1; } }
    const pad = (max - min) * 0.08; min -= pad; max += pad;
    const n = points.length;
    const xOf = function (i) { return L + (n === 1 ? mw / 2 : (i / (n - 1)) * mw); };
    const yOf = function (v) { return T + (1 - (v - min) / (max - min)) * mh; };
    const pc = points.map(function (p, i) { return [xOf(i), yOf(p.v)]; });
    const bc = benchPoints ? benchPoints.map(function (p, i) { return [xOf(i), yOf(p.v)]; }) : null;
    const line = pc.map(function (c) { return c[0].toFixed(1) + ',' + c[1].toFixed(1); }).join(' ');
    const area = 'M' + pc[0][0].toFixed(1) + ',' + (T + mh).toFixed(1) + ' ' +
      pc.map(function (c) { return 'L' + c[0].toFixed(1) + ',' + c[1].toFixed(1); }).join(' ') +
      ' L' + pc[pc.length - 1][0].toFixed(1) + ',' + (T + mh).toFixed(1) + ' Z';
    let grid = '';
    const ticks = 4;
    for (let g = 0; g <= ticks; g++) {
      const val = max - (g / ticks) * (max - min);
      const y = T + (g / ticks) * mh;
      grid += '<line x1="' + L + '" y1="' + y.toFixed(1) + '" x2="' + (W - R) + '" y2="' + y.toFixed(1) + '" stroke="#e2e8f0" stroke-width="1"' + (g === ticks ? '' : ' stroke-dasharray="3 4"') + '/>';
      grid += '<text x="' + (L - 7) + '" y="' + (y + 3.5).toFixed(1) + '" text-anchor="end" font-size="10" fill="#94a3b8">' + axisFmt(val, metric) + '</text>';
    }
    const idxs = n > 2 ? [0, Math.floor((n - 1) / 2), n - 1] : [0, n - 1];
    const xl = idxs.map(function (i) {
      const anchor = i === 0 ? 'start' : (i === n - 1 ? 'end' : 'middle');
      return '<text x="' + xOf(i).toFixed(1) + '" y="' + (H - 6) + '" text-anchor="' + anchor + '" font-size="10" fill="#94a3b8">' + (points[i].now ? 'Bugün' : fmtDateShort(points[i].date)) + '</text>';
    }).join('');
    const gradId = 'grad' + Math.random().toString(36).slice(2, 8);
    const benchSvg = bc ? '<polyline points="' + bc.map(function (c) { return c[0].toFixed(1) + ',' + c[1].toFixed(1); }).join(' ') + '" fill="none" stroke="#f59e0b" stroke-width="2.2" stroke-dasharray="6 4" stroke-linejoin="round" stroke-linecap="round"/>' : '';
    const last = pc[pc.length - 1];
    return '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="Portföy değer grafiği">' +
      '<defs><linearGradient id="' + gradId + '" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#14b8a6" stop-opacity=".30"/><stop offset="100%" stop-color="#14b8a6" stop-opacity="0"/></linearGradient></defs>' +
      grid +
      '<path d="' + area + '" fill="url(#' + gradId + ')"/>' +
      benchSvg +
      '<polyline points="' + line + '" fill="none" stroke="#0f766e" stroke-width="2.8" stroke-linejoin="round" stroke-linecap="round"/>' +
      '<circle cx="' + last[0].toFixed(1) + '" cy="' + last[1].toFixed(1) + '" r="4.5" fill="#0f766e" stroke="#fff" stroke-width="2"/>' +
      xl +
    '</svg>';
  }

  function chartBlock() {
    const metric = ui.chartMetric;
    const map = {
      tl: { label: 'TL', ad: 'Portföy (₺)', bkey: null, bad: '' },
      usd: { label: 'USD', ad: 'Portföy ($)', bkey: 'bUsd', bad: 'Dolar alsaydım' },
      eur: { label: 'EUR', ad: 'Portföy (€)', bkey: 'bEur', bad: 'Euro alsaydım' },
      altin: { label: 'Altın', ad: 'Portföy (gr)', bkey: 'bAltin', bad: 'Altın alsaydım' }
    }[metric];
    const series = HIST.series.filter(function (r) { return r[metric] !== null && r[metric] !== undefined && isFinite(r[metric]); });
    const points = series.map(function (r) { return { date: r.date, v: r[metric], now: r.now }; });
    const benchPoints = map.bkey ? series.map(function (r) { return { date: r.date, v: r[map.bkey] }; }) : null;
    let stats = '<div class="empty">Veri yok.</div>';
    let legend = '';
    let chart = '<div class="empty">Grafik için yeterli veri yok.</div>';
    if (points.length >= 2) {
      chart = svgChart(points, benchPoints, metric);
      const vals = points.map(function (p) { return p.v; });
      const first = vals[0], last = vals[vals.length - 1];
      const min = Math.min.apply(null, vals), max = Math.max.apply(null, vals);
      const chg = first ? (last - first) / first : 0;
      stats = '<div class="chart-stats">' +
        '<div><small>Dönem başı (' + fmtDate(points[0].date) + ')</small><b>' + metricVal(metric, first) + '</b></div>' +
        '<div><small>Son değer</small><b>' + metricVal(metric, last) + '</b></div>' +
        '<div><small>Dönem değişimi</small><b class="' + signClass(chg) + '">' + fmtPctSigned(chg) + '</b></div>' +
        '<div><small>En yüksek / en düşük</small><b>' + metricVal(metric, max) + ' / ' + metricVal(metric, min) + '</b></div>';
      if (benchPoints) {
        const bLast = benchPoints[benchPoints.length - 1].v;
        const bDiff = last - bLast;
        const bPct = bLast ? bDiff / bLast : 0;
        stats += '<div><small>' + map.bad + ' (son)</small><b>' + metricVal(metric, bLast) + '</b></div>' +
          '<div><small>Portföy farkı</small><b class="' + signClass(bDiff) + '">' + (bDiff >= 0 ? '+' : '') + metricVal(metric, bDiff) + ' (' + fmtPctSigned(bPct) + ')</b></div>';
      }
      stats += '</div>';
      legend = '<div class="chart-legend"><span><i style="background:#0f766e"></i>' + map.ad + '</span>' +
        (benchPoints ? '<span><i style="background:#f59e0b"></i>' + map.bad + '</span>' : '') + '</div>';
    }
    return { chart: chart, stats: stats, legend: legend };
  }

  function renderKiyaslama() {
    const c = CALC, cmp = c.compare;
    let html = '<div class="card compact"><h2>Güncel Kurlar</h2>' +
      '<div class="rates-edit">' +
        '<div><label for="rate-usd">1 $ (₺)</label><input id="rate-usd" type="text" inputmode="decimal" value="' + fmtInput(c.rates.usd, 6) + '"></div>' +
        '<div><label for="rate-eur">1 € (₺)</label><input id="rate-eur" type="text" inputmode="decimal" value="' + fmtInput(c.rates.eur, 6) + '"></div>' +
        '<div><label for="rate-altin">1 gr altın (₺)</label><input id="rate-altin" type="text" inputmode="decimal" value="' + fmtInput(c.rates.altin, 6) + '"></div>' +
      '</div>' +
      '<div class="btn-row"><button class="btn primary sm" data-action="rates-save">Kurları Kaydet</button><button class="btn ghost sm" data-action="rates-reset">Excel Değerleri</button></div>' +
      '<p class="small muted" style="margin-top:8px">Bu kurlar, USD / EURO / XAU varlıklarının Portföy ekranındaki güncel fiyatlarıdır. Kaydettiğinizde tüm döviz ve altın karşılıkları anında güncellenir.</p>' +
    '</div>';

    const rows = [
      { k: 'usd', cls: 'usd', ad: 'ABD Doları', birimAd: '1 $ = ' + fmtNum(cmp.usd.kur, 4) + ' ₺', alsaydim: 'Baştan beri Dolar alsaydım' },
      { k: 'eur', cls: 'eur', ad: 'Euro', birimAd: '1 € = ' + fmtNum(cmp.eur.kur, 4) + ' ₺', alsaydim: 'Baştan beri Euro alsaydım' },
      { k: 'altin', cls: 'altin', ad: 'Gram Altın', birimAd: '1 gr = ' + fmtNum(cmp.altin.kur, 2) + ' ₺', alsaydim: 'Baştan beri altın alsaydım' }
    ];
    let cmpHtml = '<p class="cmp-intro">Portföyün şu anki değerinin döviz / altın cinsinden karşılığı ile, tüm alım tutarlarını işlem günkü kurdan o varlığa çevirip satışları düşerek elde edeceğiniz birim miktar karşılaştırılır. Excel’deki “Dolar / Euro / Altın Alsaydım” hesabının aynısıdır.</p>';
    rows.forEach(function (r) {
      const x = cmp[r.k];
      const fc = signClass(x.farkBirim);
      cmpHtml += '<div class="klass-row">' +
        '<div class="klass-top"><div class="klass-name"><span class="cmp-ico ' + r.cls + '" style="width:28px;height:28px;font-size:12px;border-radius:9px">' + logoIcon(r.k) + '</span>' + r.ad + '<small class="muted" style="font-weight:500">' + r.birimAd + '</small></div>' +
          '<b class="' + fc + '">' + (x.farkBirim >= 0 ? '+' : '') + fmtBirim(r.k, x.farkBirim) + '<span style="font-size:11px"> (' + fmtPctSigned(x.farkYuzde) + ')</span></b></div>' +
        '<div class="kv"><span>Portföyün karşılığı</span><span>' + fmtBirim(r.k, x.portfoyBirim) + ' · ' + fmtTL(x.portfoyTl) + '</span></div>' +
        '<div class="kv"><span>' + r.alsaydim + '</span><span>' + fmtBirim(r.k, x.birim) + ' · ' + fmtTL(x.tl) + '</span></div>' +
        '<div class="kv"><span>Fark</span><span class="' + fc + '">' + (x.farkBirim >= 0 ? '+' : '') + fmtBirim(r.k, x.farkBirim) + ' · ' + fmtSignedTL(x.farkTl) + '</span></div>' +
      '</div>';
    });
    html += '<div class="card"><h2>Portföy vs Döviz / Altın</h2>' + cmpHtml + '</div>';

    const cb = chartBlock();
    const metricChips = [['tl', 'TL'], ['usd', 'USD'], ['eur', 'EUR'], ['altin', 'Altın']].map(function (m) {
      return '<button class="chip' + (ui.chartMetric === m[0] ? ' active' : '') + '" data-action="chart-metric" data-val="' + m[0] + '">' + m[1] + '</button>';
    }).join('');
    html += '<div class="card"><h2>Değer Grafiği</h2>' +
      '<div class="chips">' + metricChips + '</div>' +
      '<div class="chart-wrap">' + cb.chart + '</div>' + cb.legend + cb.stats +
      '<p class="small muted" style="margin-top:8px">Haftalık fiyatlarla hesaplanır (Excel “Değişim” sayfası, ortak fiyat kapsamı olan dönem: ' + fmtDate(HIST.startDate) + ' – ' + fmtDate(HIST.endDate) + '). Son nokta, güncel portföy değerinizdir. Kesikli çizgi, ilgili döviz/altın cinsinden “alsaydım” birikimidir.</p>' +
    '</div>';

    let clsRows = c.classes.map(function (x) {
      return '<div class="klass-row">' +
        '<div class="klass-top"><span class="klass-name"><span class="dot" style="width:9px;height:9px;border-radius:50%;background:' + x.renk + '"></span>' + x.ad + '</span><b>' + fmtTL(x.deger) + '</b></div>' +
        '<div class="klass-sub"><span>Pay <b>' + fmtPct(x.sepet) + '</b></span><span><b>' + fmtNum(x.usd, 0) + ' $</b></span><span><b>' + fmtNum(x.eur, 0) + ' €</b></span><span><b>' + fmtNum(x.altin, 1) + ' gr</b></span><span>Kâr <b class="' + signClass(x.kar) + '">' + fmtPctSigned(x.karYuzde) + '</b></span></div>' +
      '</div>';
    }).join('');
    clsRows += '<div class="klass-row" style="border-top:2px solid var(--line)">' +
      '<div class="klass-top"><span class="klass-name">Toplam</span><b>' + fmtTL(c.totals.deger) + '</b></div>' +
      '<div class="klass-sub"><span>Pay <b>%100</b></span><span><b>' + fmtNum(c.units.usd, 0) + ' $</b></span><span><b>' + fmtNum(c.units.eur, 0) + ' €</b></span><span><b>' + fmtNum(c.units.altin, 1) + ' gr</b></span><span>Kâr <b class="' + signClass(c.totals.kar) + '">' + fmtPctSigned(c.totals.karYuzde) + '</b></span></div>' +
    '</div>';
    html += '<div class="card"><h2>Sınıf Bazında Döviz / Altın Karşılığı</h2>' + clsRows + '</div>';

    el('page-kiyaslama').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     Ayarlar
  ------------------------------------------------------------------ */
  function renderAyarlar() {
    const kullaniciSay = (STORE.kayitlar || []).length;
    const fiyatOverride = Object.keys(STORE.fiyatlar || {}).length;
    let html = '<div class="card"><h2>Veri Kaynağı</h2>' +
      '<div class="kv"><span>Kaynak dosya</span><span>' + esc(SEED.meta.kaynak) + '</span></div>' +
      '<div class="kv"><span>Excel fiyat / değerleme tarihi</span><span>' + fmtDate(SEED.meta.asOf) + '</span></div>' +
      '<div class="kv"><span>Son işlem tarihi</span><span>' + fmtDate(SEED.meta.sonIslem) + '</span></div>' +
      '<div class="kv"><span>Kayıtlar</span><span>' + SEED.trades.length + ' alım · ' + SEED.sales.length + ' satım · ' + SEED.dividends.length + ' temettü' + (kullaniciSay ? ' + ' + kullaniciSay + ' elle' : '') + '</span></div>' +
      '<div class="kv"><span>Enflasyon parametresi (TÜFE)</span><span>' + fmtNum(P.enflasyon, 4) + ' / yıl · ' + fmtDate(SEED.meta.asOf) + ' değerleme tarihine göre</span></div>' +
      '<div class="kv"><span>Temettü stopajı</span><span>%' + fmtNum((1 - P.temettuNet) * 100, 0) + ' (net = brüt × ' + fmtNum(P.temettuNet, 2) + ')</span></div>' +
      '<div class="kv"><span>Temettü komisyonu</span><span>× ' + fmtNum(P.temettuKomisyon, 4) + '</span></div>' +
      '<div class="kv"><span>Varsayılan alım komisyonu</span><span>%' + fmtNum(ALIM_KOM_ORANI * 100, 3) + ' (hisse alımlarında önerilir)</span></div>' +
    '</div>';

    html += '<div class="card"><h2>Fiyatlar</h2>' +
      '<p class="small muted" style="margin-bottom:8px">Bir varlığa dokunarak fiyatını güncelleyebilirsiniz. Değişiklikler yalnızca bu cihazda saklanır' + (fiyatOverride ? ' (' + fiyatOverride + ' güncel fiyat)' : '') + '.</p>' +
      '<div class="table-wrap"><table class="tbl"><thead><tr><th>Kod</th><th>Fiyat (₺)</th><th>Tarih</th><th>Kaynak</th></tr></thead><tbody>' +
      CALC.assets.map(function (a) {
        return '<tr data-action="edit-price" data-kod="' + esc(a.kod) + '" style="cursor:pointer"><td>' + esc(a.kod) + '</td><td>' + fmtNum(a.fiyat, priceDec(a.fiyat)) + '</td><td>' + fmtDate(a.fiyatTarih) + '</td><td>' + kaynakText(a.fiyatKaynak) + '</td></tr>';
      }).join('') +
      '</tbody></table></div>' +
      (fiyatOverride ? '<div class="btn-row"><button class="btn danger sm" data-action="prices-reset">Tüm Fiyatları Excel Değerlerine Sıfırla</button></div>' : '') +
    '</div>';

    html += '<div class="card"><h2>Canlı Fiyat (Opsiyonel)</h2>' +
      '<p class="small muted" style="margin-bottom:8px">BIST hisseleri (Yahoo Finance), USD/TRY, EUR/TRY ve ons altın (gram altına çevrilir) internetten çekilir. Fon ve BES fiyatları otomatik gelmez; bunları elle güncelleyebilirsiniz. Veri kaynağına erişilemezse mevcut fiyatlar korunur.</p>' +
      '<button class="btn primary block" data-action="live-refresh"' + (refreshing ? ' disabled' : '') + '>' + (refreshing ? 'Fiyatlar çekiliyor…' : 'Piyasa Fiyatlarını Çek') + '</button>' +
    '</div>';

    html += '<div class="card"><h2>Veri Yedeği</h2>' +
      '<p class="small muted" style="margin-bottom:8px">Elle eklediğiniz işlem/temettüler ve güncellediğiniz fiyatlar tarayıcıda saklanır. Başka cihaza taşımak veya yedeklemek için JSON kullanabilirsiniz.</p>' +
      '<div class="btn-row">' +
        '<button class="btn ghost sm" data-action="export">JSON Yedek İndir</button>' +
        '<label class="btn ghost sm" style="cursor:pointer">JSON Yedek Yükle<input type="file" id="file-import" accept=".json,application/json" style="display:none"></label>' +
        '<button class="btn danger sm" data-action="store-reset">Değişiklikleri Sıfırla</button>' +
      '</div>' +
    '</div>';

    html += '<div class="card"><h2>Uygulama Kurulumu (PWA)</h2>' +
      '<p class="small muted" style="margin-bottom:8px">Bu uygulama telefonun ana ekranına eklenebilir ve internet olmadan açılabilir. Kurulum için dosyaların bir web sunucusu veya HTTPS adresi üzerinden açılması gerekir (ör. GitHub Pages, yerel ağ sunucusu).</p>' +
      '<button class="btn primary block" data-action="install">Ana Ekrana Ekle</button>' +
      '<p class="small muted" id="install-hint" style="margin-top:8px">Android Chrome: menü → “Uygulamayı yükle” / “Ana ekrana ekle”. iPhone Safari: Paylaş → “Ana Ekrana Ekle”.</p>' +
    '</div>';

    html += '<div class="card note-card"><h2>Hakkında</h2><p>Portföy Takip v' + APP_VERSION + ' · Excel tabanlı çevrimdışı PWA.<br>Başlangıç verisi <b>' + esc(SEED.meta.kaynak) + '</b> dosyasından üretilmiştir. Hesaplamalar Excel’deki formüllerle uyumludur: net yatırılan = alımlar − satımlar − temettüler; kâr = değer − net yatırılan; reel kâr = TÜFE parametresiyle bugünkü alım gücüne taşınmış maliyet; “alsaydım” = işlem günü kurlarıyla döviz/altın birikimi. Yatırım tavsiyesi değildir.</p></div>';

    el('page-ayarlar').innerHTML = html;
  }

  /* ------------------------------------------------------------------
     Varlık detay penceresi
  ------------------------------------------------------------------ */
  function openAssetModal(kod) {
    const a = CALC.map[kod];
    if (!a) return;
    const recs = [];
    DATA.trades.forEach(function (t) {
      if (t.kod === kod) recs.push({ tarih: t.tarih, tip: t.bedelsiz ? 'Bedelsiz' : 'Alım', metin: (t.bedelsiz ? 'Bedelsiz/bedelli ' : '') + fmtNum(t.adet, 2) + ' adet × ' + fmtTL(t.fiyat, 2), tutar: t.toplam });
    });
    DATA.sales.forEach(function (s) {
      if (s.kod === kod) recs.push({ tarih: s.tarih, tip: 'Satım', metin: fmtNum(s.adet, 2) + ' adet × ' + fmtTL(s.fiyat, 2), tutar: s.toplam });
    });
    DATA.dividends.forEach(function (d) {
      if (d.kod === kod) recs.push({ tarih: d.tarih, tip: 'Temettü', metin: 'Brüt ' + fmtNum(d.brut, 4) + ' ₺ × ' + fmtNum(d.lot, 0) + ' lot', tutar: d.toplam });
    });
    recs.sort(function (x, y) { return y.tarih.localeCompare(x.tarih); });
    const son = recs.slice(0, 8);
    const kv = function (k, v, valCls, big) {
      return '<div class="kv' + (big ? ' big' : '') + '"><span>' + k + '</span><span class="' + (valCls || '') + '">' + v + '</span></div>';
    };
    const pctPart = a.netYatirilan > 0 ? ' (' + fmtPctSigned(a.karYuzde) + ')' : '';
    let html = '<div class="sheet-handle"></div>' +
      '<div class="sheet-head"><div><div class="sheet-title">' + esc(a.kod) + ' <span class="badge t-' + a.tur + '">' + TUR_AD[a.tur] + '</span></div>' +
        '<div class="sheet-sub">' + esc(a.ad) + (a.sektor ? ' · ' + esc(a.sektor) : '') + '</div></div>' +
        '<button class="close-btn" data-action="modal-close" aria-label="Kapat">×</button></div>';

    html += '<div class="card compact" style="background:#f8fafc;box-shadow:none;margin-bottom:9px">' +
      '<div class="hero-label" style="color:var(--muted)">Güncel Değer</div>' +
      '<div style="font-size:25px;font-weight:800;letter-spacing:-.3px;margin-top:2px">' + fmtTL(a.deger) + '</div>' +
      '<div class="' + signClass(a.kar) + '" style="font-size:12.5px;font-weight:700;margin-top:2px">' + (a.kar >= 0 ? '+' : '') + fmtTL(a.kar) + pctPart + ' · Pay %' + fmtNum(a.oran * 100, 1) + '</div>' +
      '<div class="btn-row"><button class="btn primary sm" data-action="add-for" data-kod="' + esc(a.kod) + '">Bu Varlığa Kayıt Ekle</button>' +
        '<button class="btn ghost sm" data-action="edit-price" data-kod="' + esc(a.kod) + '">Fiyatı Güncelle (' + fmtNum(a.fiyat, priceDec(a.fiyat)) + ' ₺)</button></div>' +
    '</div>';

    html += kv('Mevcut miktar', qtyText(a)) +
      kv('Güncel fiyat', fmtNum(a.fiyat, priceDec(a.fiyat)) + ' ₺ · ' + fmtDate(a.fiyatTarih) + ' · ' + kaynakText(a.fiyatKaynak)) +
      kv('Net yatırılan (temettü sonrası)', fmtSignedTL(a.netYatirilan)) +
      kv('Yatırılan para (brüt nakit)', fmtSignedTL(a.yatirilan)) +
      kv('Maliyet (birim)', fmtTL(a.maliyet, 2)) +
      kv('Alınan temettü', a.alinanTemettu > 0 ? fmtTL(a.alinanTemettu) + ' (' + a.temettuSay + ' kayıt)' : '—') +
      kv('Temettü verimi (net yatırılana göre)', a.netYatirilan > 0 ? fmtPct(a.temettuVerimi) : '—') +
      kv('Reel maliyet (TÜFE, birim)', fmtTL(a.reelMaliyet, 2)) +
      kv('Reel kâr (TÜFE)', fmtSignedTL(a.reelKar) + (Math.abs(a.reelMaliyet) > 1e-9 ? ' (' + fmtPctSigned(a.reelKarYuzde) + ')' : ''), signClass(a.reelKar)) +
      kv('Hedef', fmtNum(a.hedef, 0) + ' ' + qtyUnit(a) + ' · gerçekleşme %' + fmtNum(a.hedefYuzde * 100, 1)) +
      kv('Hedef tutar / eksik', fmtTL(a.hedefTutar) + ' / ' + fmtTL(Math.max(0, a.eksikTutar))) +
      kv('Portföydeki payı', fmtPct(a.oran, 2)) +
      kv('Dolaşımdaki pay adedi', a.dolasimdakiPay ? fmtNum(a.dolasimdakiPay, 0) : '—') +
      kv('1 milyon payda kaç adet', a.payMilyonda !== null && a.payMilyonda !== undefined ? fmtNum(a.payMilyonda, 2) : '—') +
      kv('İşlem geçmişi', a.alimSay + ' alım · ' + a.satimSay + ' satım' + (a.ilkIslem ? ' · ' + fmtDate(a.ilkIslem) + ' → ' + fmtDate(a.sonIslem) : ''));

    if (son.length) {
      html += '<div class="divider"></div><h3 style="font-size:12px;color:var(--brand-dark);margin-bottom:5px">Son Hareketler' + (recs.length > son.length ? ' (son ' + son.length + ' / ' + recs.length + ')' : '') + '</h3>';
      son.forEach(function (r) {
        html += '<div class="co-rec"><span>' + fmtDate(r.tarih) + '</span><span>' + r.tip + ' · ' + r.metin + '</span><b>' + fmtTL(r.tutar, 2) + '</b></div>';
      });
      if (recs.length > son.length) {
        html += '<p class="small muted" style="margin-top:6px">Tüm hareketler İşlemler ve Temettü sekmelerinde listelenir.</p>';
      }
    }
    openModal(html);
  }

  function priceLabel(kod) {
    if (kod === 'XAU') return '1 gram altın fiyatı (₺)';
    if (kod === 'USD') return '1 $ fiyatı (₺)';
    if (kod === 'EURO') return '1 € fiyatı (₺)';
    return 'Güncel Fiyat (₺ / birim)';
  }

  function openPriceModal(kod) {
    const a = CALC.map[kod];
    const ex = SEED.assets.find(function (x) { return x.kod === kod; });
    if (!a) return;
    const isManual = !!STORE.fiyatlar[kod];
    openModal('<div class="sheet-handle"></div>' +
      '<div class="sheet-head"><div><div class="sheet-title">' + esc(kod) + ' Fiyatı</div><div class="sheet-sub">' + esc(a.ad) + ' · ' + TUR_AD[a.tur] + '</div></div><button class="close-btn" data-action="modal-close" aria-label="Kapat">×</button></div>' +
      '<label class="field"><span>' + priceLabel(kod) + '</span><input id="price-input" type="text" inputmode="decimal" value="' + fmtInput(a.fiyat, 6) + '"></label>' +
      '<p class="small muted" style="margin:2px 0 12px">Excel fiyatı: ' + fmtNum(ex.fiyat, priceDec(ex.fiyat)) + ' ₺ (' + fmtDate(SEED.meta.asOf) + '). Kaydettiğinizde fiyat bugünün tarihiyle manuel olarak saklanır ve tüm hesaplar anında güncellenir.</p>' +
      '<div class="btn-row"><button class="btn primary" data-action="price-save" data-kod="' + esc(kod) + '">Kaydet</button>' +
        (isManual ? '<button class="btn danger" data-action="price-reset" data-kod="' + esc(kod) + '">Excel Fiyatına Sıfırla</button>' : '') +
        '<button class="btn ghost" data-action="modal-close">Vazgeç</button></div>');
    const inp = el('price-input');
    if (inp) setTimeout(function () { inp.focus(); inp.select(); }, 80);
  }

  function savePrice(kod) {
    const inp = el('price-input');
    const v = inp ? parseNum(inp.value) : NaN;
    if (!(v > 0)) { toast('Geçerli, 0’dan büyük bir fiyat girin', 'err'); return; }
    STORE.fiyatlar[kod] = { f: v, t: todayISO(), k: 'manuel' };
    saveStore(); recalc(); renderAll(); closeModal();
    toast(kod + ' fiyatı güncellendi', 'ok');
  }
  function resetPrice(kod) {
    delete STORE.fiyatlar[kod];
    saveStore(); recalc(); renderAll(); closeModal();
    toast(kod + ' Excel fiyatına döndü', 'ok');
  }
  function resetAllPrices() {
    if (!Object.keys(STORE.fiyatlar).length) return;
    if (!window.confirm('Tüm manuel/canlı fiyatlar silinip Excel fiyatlarına dönülecek. Devam edilsin mi?')) return;
    STORE.fiyatlar = {};
    saveStore(); recalc(); renderAll();
    toast('Fiyatlar Excel değerlerine sıfırlandı', 'ok');
  }

  /* ------------------------------------------------------------------
     Yeni kayıt ekleme (Alım / Satım / Bedelsiz / Temettü)
  ------------------------------------------------------------------ */
  function formFx() {
    const f = formState;
    const fx = (f.tarih && /^\d{4}-\d{2}-\d{2}$/.test(f.tarih)) ? fxOn(f.tarih) : null;
    return {
      usd: (fx && fx.usd) || CALC.rates.usd, eur: (fx && fx.eur) || CALC.rates.eur,
      altin: (fx && fx.altin) || CALC.rates.altin, fxDate: fx ? fx.date : null
    };
  }
  function autoKomisyon() {
    const f = formState; if (!f.komisyonAuto) return;
    const adet = parseNum(f.adet), fiyat = parseNum(f.fiyat);
    const asset = CALC.map[f.kod];
    if (f.tip === 'Alim') {
      if (asset && asset.tur === 'Hisse' && adet > 0 && fiyat > 0) f.komisyon = String(round4(adet * fiyat * ALIM_KOM_ORANI)).replace('.', ',');
      else if (asset && asset.tur !== 'Hisse') f.komisyon = '0';
    } else if (f.tip === 'Bedelsiz' && (fiyat === 0 || isNaN(fiyat))) {
      f.komisyon = '0';
    }
  }
  function autoLot() {
    const f = formState; if (!f.lotAuto) return;
    if (!f.tarih || !/^\d{4}-\d{2}-\d{2}$/.test(f.tarih)) return;
    const q = E.holdingBefore(DATA, f.kod, f.tarih);
    f.lot = q > 0 ? String(round(q, 4)).replace('.', ',') : '';
  }
  function openAddModal(preset) {
    const firstKod = (preset && preset.kod) || 'ASELS';
    formState = {
      tip: (preset && preset.tip) || 'Alim', tarih: todayISO(), kod: firstKod,
      adet: '', fiyat: '', komisyon: '', komisyonAuto: true,
      brut: '', lot: '', lotAuto: true, duzeltme: '', not: ''
    };
    if (formState.tip === 'Temettu') autoLot();
    renderAddModal();
  }
  function renderAddModal() {
    const f = formState; const tip = f.tip;
    const isDiv = tip === 'Temettu';
    const tips = [['Alim', 'Alım'], ['Satim', 'Satım'], ['Bedelsiz', 'Bedelsiz'], ['Temettu', 'Temettü']];
    const opts = CALC.assets.map(function (a) {
      return '<option value="' + esc(a.kod) + '"' + (a.kod === f.kod ? ' selected' : '') + '>' + esc(a.kod) + ' — ' + TUR_AD[a.tur] + (a.ad !== a.kod ? ' (' + esc(a.ad) + ')' : '') + '</option>';
    }).join('');
    let html = '<div class="sheet-handle"></div>' +
      '<div class="sheet-head"><div><div class="sheet-title">Yeni Kayıt Ekle</div><div class="sheet-sub">Girdiğiniz kayıtlar bu cihazda saklanır; Excel dosyası değiştirilmez.</div></div>' +
      '<button class="close-btn" data-action="modal-close" aria-label="Kapat">×</button></div>';
    html += '<div class="segmented">' + tips.map(function (t) {
      return '<button class="' + (tip === t[0] ? 'active' : '') + '" data-action="f-tip" data-val="' + t[0] + '">' + t[1] + '</button>';
    }).join('') + '</div>';
    html += '<div class="form-row">' +
      '<label class="field"><span>Tarih</span><input type="date" name="tarih" max="' + todayISO() + '" value="' + esc(f.tarih) + '"></label>' +
      '<label class="field"><span>Varlık</span><select name="kod">' + opts + '</select></label>' +
    '</div>';

    if (isDiv) {
      html += '<div class="form-row">' +
        '<label class="field"><span>Brüt Temettü (₺ / hisse)</span><input type="text" inputmode="decimal" name="brut" value="' + esc(f.brut) + '" placeholder="ör. 6,05"></label>' +
        '<label class="field"><span>Lot (temettü günü eldeki)<span class="hint">Otomatik; değiştirebilirsiniz</span></span><input type="text" inputmode="decimal" name="lot" value="' + esc(f.lot) + '"></label>' +
      '</div>' +
      '<label class="field"><span>Düzeltme (₺, isteğe bağlı)</span><input type="text" inputmode="decimal" name="duzeltme" value="' + esc(f.duzeltme) + '" placeholder="0"></label>';
    } else {
      const fiyatLabel = tip === 'Satim' ? 'Satım Fiyatı (₺)' : (tip === 'Bedelsiz' ? 'Birim Fiyat (₺, genelde 0)' : 'Alım Fiyatı (₺)');
      html += '<div class="form-row">' +
        '<label class="field"><span>Adet</span><input type="text" inputmode="decimal" name="adet" value="' + esc(f.adet) + '" placeholder="0"></label>' +
        '<label class="field"><span>' + fiyatLabel + '</span><input type="text" inputmode="decimal" name="fiyat" value="' + esc(f.fiyat) + '" placeholder="0"></label>' +
      '</div>' +
      '<label class="field"><span>Komisyon (₺, isteğe bağlı)<span class="hint">' + (tip === 'Alim' ? 'Hisse alımında %0,105 oranı otomatik önerilir; silebilirsiniz' : 'Genelde 0') + '</span></span><input type="text" inputmode="decimal" name="komisyon" value="' + esc(f.komisyon) + '" placeholder="0"></label>';
    }
    html += '<div class="preview-box" id="f-preview"></div>';
    html += '<label class="field"><span>Not (isteğe bağlı)</span><input type="text" name="not" value="' + esc(f.not) + '" maxlength="120" placeholder="ör. temettü, ek alım…"></label>';
    html += '<div class="btn-row"><button class="btn primary block" data-action="add-save">Kaydet</button></div>' +
      '<div class="btn-row"><button class="btn ghost block" data-action="add-cancel">Vazgeç</button></div>';
    openModal(html);
    updateAddPreview();
  }
  function syncFormFromDOM() {
    if (!formState) return;
    const root = el('modal-root'); if (!root) return;
    ['tarih', 'kod', 'adet', 'fiyat', 'komisyon', 'brut', 'lot', 'duzeltme', 'not'].forEach(function (n) {
      const node = root.querySelector('[name="' + n + '"]');
      if (node) formState[n] = node.value;
    });
  }
  function setFieldValue(name, val) {
    const root = el('modal-root'); if (!root) return;
    const node = root.querySelector('[name="' + name + '"]');
    if (node && node.value !== val) node.value = val;
  }
  function switchFormTip(tip) {
    syncFormFromDOM();
    formState.tip = tip;
    if (tip === 'Temettu') { formState.lotAuto = true; autoLot(); }
    if (tip === 'Alim') { formState.komisyonAuto = true; formState.fiyat = formState.fiyat || ''; autoKomisyon(); }
    if (tip === 'Satim') { formState.komisyonAuto = false; formState.komisyon = ''; }
    if (tip === 'Bedelsiz') { formState.komisyonAuto = false; formState.komisyon = ''; formState.fiyat = '0'; }
    renderAddModal();
  }
  function updateAddPreview() {
    const box = el('f-preview'); if (!box || !formState) return;
    const f = formState;
    if (f.tip === 'Temettu') {
      const brut = parseNum(f.brut), lot = parseNum(f.lot), duz = parseNum(f.duzeltme) || 0;
      const net = brut > 0 ? brut * P.temettuNet : 0;
      const toplam = (brut > 0 && lot > 0) ? round2(lot * net * P.temettuKomisyon + duz) : 0;
      box.innerHTML = '<b>Önizleme:</b> Net ' + fmtNum(net, 4) + ' ₺/hisse · Toplam <b>' + fmtTL(toplam, 2) + '</b><br>' +
        fmtNum(lot > 0 ? lot : 0, 2) + ' lot × net × ' + fmtNum(P.temettuKomisyon, 4) + (duz ? ' + düzeltme ' + fmtNum(duz, 2) + ' ₺' : '') +
        '<br><span class="muted">Lot, temettü tarihinden önce elde tutulan adettir (Excel formülüyle aynı).</span>';
      return;
    }
    const adet = parseNum(f.adet) || 0, fiyat = parseNum(f.fiyat) || 0, kom = parseNum(f.komisyon) || 0;
    let toplam = f.tip === 'Satim' ? adet * fiyat - kom : adet * fiyat + kom;
    if (!isFinite(toplam) || toplam < 0) toplam = 0;
    const cur = formFx();
    box.innerHTML = '<b>Önizleme:</b> Toplam <b>' + fmtTL(round2(toplam), 2) + '</b><br>' +
      fmtNum(toplam / cur.usd, 2) + ' $ · ' + fmtNum(toplam / cur.eur, 2) + ' € · ' + fmtNum(toplam / cur.altin, 4) + ' gr' +
      '<br><span class="muted">İşlem günü kurları: 1 $ = ' + fmtNum(cur.usd, 4) + ' ₺ · 1 € = ' + fmtNum(cur.eur, 4) + ' ₺ · 1 gr altın = ' + fmtNum(cur.altin, 2) + ' ₺' + (cur.fxDate && cur.fxDate !== f.tarih ? ' (en yakın kur tarihi: ' + fmtDate(cur.fxDate) + ')' : '') + '</span>';
  }
  function onModalInput(ev) {
    if (!formState || !ev.target || !ev.target.getAttribute) return;
    const name = ev.target.getAttribute('name');
    if (!name) return;
    formState[name] = ev.target.value;
    if (name === 'komisyon') formState.komisyonAuto = false;
    if (name === 'lot') formState.lotAuto = false;
    if (name === 'adet' || name === 'fiyat' || name === 'kod') {
      autoKomisyon();
      setFieldValue('komisyon', formState.komisyon);
    }
    if (name === 'kod' || name === 'tarih') {
      if (formState.tip === 'Temettu') { formState.lotAuto = true; autoLot(); setFieldValue('lot', formState.lot); }
    }
    updateAddPreview();
  }

  function saveNewRecord() {
    if (!formState) return;
    syncFormFromDOM();
    const f = formState;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(f.tarih || '')) { toast('Geçerli bir tarih seçin', 'err'); return; }
    if (f.tarih > todayISO()) { toast('Gelecek tarihli kayıt eklenemez', 'err'); return; }
    const asset = CALC.map[f.kod];
    if (!asset) { toast('Varlık seçin', 'err'); return; }
    const rec = {
      id: 'u' + Date.now() + Math.floor(Math.random() * 1000), kaynak: 'kullanici', tip: f.tip,
      tarih: f.tarih, kod: f.kod, not: String(f.not || '').trim(), olusturma: new Date().toISOString()
    };
    if (f.tip === 'Temettu') {
      const brut = parseNum(f.brut), lot = parseNum(f.lot), duz = parseNum(f.duzeltme) || 0;
      if (!(brut > 0)) { toast('Brüt temettü 0’dan büyük olmalı', 'err'); return; }
      if (!(lot > 0)) { toast('Lot 0’dan büyük olmalı', 'err'); return; }
      const net = round(brut * P.temettuNet, 6);
      rec.brut = brut; rec.net = net; rec.lot = lot; rec.duzeltme = duz;
      rec.toplam = round2(lot * net * P.temettuKomisyon + duz);
    } else {
      const adet = parseNum(f.adet), fiyat = parseNum(f.fiyat), kom = parseNum(f.komisyon) || 0;
      if (!(adet > 0)) { toast('Adet 0’dan büyük olmalı', 'err'); return; }
      if (!(fiyat >= 0) || (f.tip !== 'Bedelsiz' && !(fiyat > 0)) || (f.tip === 'Bedelsiz' && isNaN(fiyat))) { toast('Geçerli bir fiyat girin', 'err'); return; }
      if (kom < 0) { toast('Komisyon negatif olamaz', 'err'); return; }
      if (f.tip === 'Satim' && adet > asset.mevcut + 1e-9) { toast('Eldeki adet yetersiz (' + fmtNum(asset.mevcut, 2) + ' adet)', 'err'); return; }
      const toplam = round4(f.tip === 'Satim' ? adet * fiyat - kom : adet * fiyat + kom);
      if (toplam < 0) { toast('Komisyon tutardan büyük olamaz', 'err'); return; }
      const cur = formFx();
      rec.adet = adet; rec.fiyat = fiyat; rec.komisyon = kom; rec.toplam = toplam;
      rec.usdKur = cur.usd; rec.eurKur = cur.eur; rec.xauKur = cur.altin;
      if (f.tip === 'Bedelsiz') rec.bedelsiz = true;
    }
    STORE.kayitlar.push(rec);
    saveStore(); recalc(); renderAll(); closeModal();
    toast(f.tip === 'Temettu' ? 'Temettü kaydı eklendi' : (f.tip === 'Satim' ? 'Satım kaydı eklendi' : 'Alım kaydı eklendi'), 'ok');
  }

  function deleteKayit(id) {
    const i = STORE.kayitlar.findIndex(function (r) { return r.id === id; });
    if (i < 0) return;
    if (!window.confirm('Bu kaydı silmek istediğinize emin misiniz?')) return;
    STORE.kayitlar.splice(i, 1);
    saveStore(); recalc(); renderAll(); closeModal();
    toast('Kayıt silindi', 'ok');
  }

  /* ------------------------------------------------------------------
     Kurlar
  ------------------------------------------------------------------ */
  function saveRates() {
    const u = parseNum(el('rate-usd').value), eu = parseNum(el('rate-eur').value), al = parseNum(el('rate-altin').value);
    if (!(u > 0) || !(eu > 0) || !(al > 0)) { toast('Geçerli, 0’dan büyük kur değerleri girin', 'err'); return; }
    const t = todayISO();
    STORE.fiyatlar.USD = { f: u, t: t, k: 'manuel' };
    STORE.fiyatlar.EURO = { f: eu, t: t, k: 'manuel' };
    STORE.fiyatlar.XAU = { f: al, t: t, k: 'manuel' };
    saveStore(); recalc(); renderAll();
    toast('Kurlar kaydedildi', 'ok');
  }
  function resetRates() {
    ['USD', 'EURO', 'XAU'].forEach(function (k) { delete STORE.fiyatlar[k]; });
    saveStore(); recalc(); renderAll();
    toast('Kurlar Excel değerlerine döndü', 'ok');
  }

  /* ------------------------------------------------------------------
     Canlı fiyat (Yahoo Finance, CORS proxy yedekli)
  ------------------------------------------------------------------ */
  async function fetchMarketPrices() {
    if (navigator.onLine === false) throw new Error('İnternet bağlantısı yok');
    const stocks = CALC.assets.filter(function (a) { return a.tur === 'Hisse'; }).map(function (a) { return a.kod; });
    const syms = stocks.map(function (c) { return c + '.IS'; }).concat(['USDTRY=X', 'EURTRY=X', 'GC=F']);
    const proxies = [
      function (u) { return u; },
      function (u) { return 'https://corsproxy.io/?url=' + encodeURIComponent(u); },
      function (u) { return 'https://api.allorigins.win/raw?url=' + encodeURIComponent(u); },
      function (u) { return 'https://api.codetabs.com/v1/proxy?quest=' + encodeURIComponent(u); }
    ];
    async function fetchJSON(url) {
      let lastErr = null;
      for (let i = 0; i < proxies.length; i++) {
        try {
          const ctrl = new AbortController();
          const timer = setTimeout(function () { ctrl.abort(); }, 9000);
          const resp = await fetch(proxies[i](url), { signal: ctrl.signal, headers: { 'Accept': 'application/json,text/plain,*/*' } });
          clearTimeout(timer);
          if (!resp.ok) throw new Error('HTTP ' + resp.status);
          const txt = await resp.text();
          return JSON.parse(txt);
        } catch (e) { lastErr = e; }
      }
      throw lastErr || new Error('Veri kaynağına ulaşılamadı');
    }
    function parseSpark(js, out) {
      const results = (js && js.spark && (js.spark.result || (js.spark.response && js.spark.response.result))) || [];
      results.forEach(function (item) {
        const symbol = item.symbol || item.requestSymbol;
        const responses = Array.isArray(item.response) ? item.response : [item.response];
        const resp = responses.find(function (x) { return !!x; }) || {};
        const meta = resp.meta || item.meta || {};
        let price = meta.regularMarketPrice;
        if (price === null || price === undefined) {
          const closes = (resp.indicators && resp.indicators.quote && resp.indicators.quote[0] && resp.indicators.quote[0].close) || resp.close || [];
          for (let j = closes.length - 1; j >= 0; j--) { if (closes[j] !== null && closes[j] !== undefined) { price = closes[j]; break; } }
        }
        if (symbol && price !== null && price !== undefined && isFinite(price)) out[symbol] = Number(price);
      });
    }
    const raw = {};
    for (let i = 0; i < syms.length; i += 10) {
      const chunk = syms.slice(i, i + 10);
      const url = 'https://query1.finance.yahoo.com/v8/finance/spark?symbols=' + chunk.map(encodeURIComponent).join(',') + '&range=5d&interval=1d';
      try { parseSpark(await fetchJSON(url), raw); } catch (e) { /* sonraki parça */ }
    }
    const missing = syms.filter(function (s) { return raw[s] === undefined; });
    await Promise.all(missing.slice(0, 10).map(async function (sym) {
      try {
        const url = 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(sym) + '?range=5d&interval=1d';
        const js = await fetchJSON(url);
        const res = js && js.chart && js.chart.result && js.chart.result[0];
        if (!res) return;
        let price = res.meta && res.meta.regularMarketPrice;
        const closes = (res.indicators && res.indicators.quote && res.indicators.quote[0] && res.indicators.quote[0].close) || [];
        if (price === null || price === undefined) { for (let j = closes.length - 1; j >= 0; j--) { if (closes[j] !== null && closes[j] !== undefined) { price = closes[j]; break; } } }
        if (price !== null && price !== undefined && isFinite(price)) raw[sym] = Number(price);
      } catch (e) { /* yok say */ }
    }));
    const prices = {};
    stocks.forEach(function (kod) { const v = raw[kod + '.IS']; if (v > 0) prices[kod] = v; });
    const usd = raw['USDTRY=X'], eur = raw['EURTRY=X'], gc = raw['GC=F'];
    if (usd > 0) prices.USD = usd;
    if (eur > 0) prices.EURO = eur;
    if (gc > 0 && usd > 0) prices.XAU = gc * usd / 31.1034768;
    const count = Object.keys(prices).length;
    if (!count) throw new Error('Kaynak yanıt vermedi');
    return { prices: prices, count: count };
  }
  async function refreshLive() {
    if (refreshing) return;
    refreshing = true;
    const spin = el('btn-refresh'); if (spin) spin.classList.add('spinning');
    if (ui.page === 'ayarlar') { const b = document.querySelector('[data-action="live-refresh"]'); if (b) { b.disabled = true; b.textContent = 'Fiyatlar çekiliyor…'; } }
    try {
      const res = await fetchMarketPrices();
      const t = todayISO();
      Object.keys(res.prices).forEach(function (kod) { STORE.fiyatlar[kod] = { f: round(res.prices[kod], 6), t: t, k: 'canli' }; });
      saveStore(); recalc(); renderAll();
      toast(res.count + ' fiyat güncellendi (BIST / dolar / euro / altın). Fon ve BES fiyatları elle güncellenir.', 'ok');
    } catch (e) {
      toast('Canlı fiyat alınamadı: ' + (e && e.message ? e.message : 'bağlantı yok') + '. Mevcut fiyatlar korundu.', 'err');
    } finally {
      refreshing = false;
      if (spin) spin.classList.remove('spinning');
      if (ui.page === 'ayarlar') renderAyarlar();
    }
  }

  /* ------------------------------------------------------------------
     Yedekleme / sıfırlama
  ------------------------------------------------------------------ */
  function exportBackup() {
    const data = { uygulama: 'Portföy Takip', surum: APP_VERSION, disaAktarim: new Date().toISOString(), store: STORE };
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'portfoy-yedek-' + todayISO() + '.json';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
    toast('Yedek dosyası indirildi', 'ok');
  }
  function importBackup(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function () {
      try {
        const js = JSON.parse(String(reader.result));
        const s = js && js.store ? js.store : js;
        if (!s || typeof s !== 'object' || !Array.isArray(s.kayitlar) || !s.fiyatlar || typeof s.fiyatlar !== 'object') throw new Error('Geçersiz yedek dosyası');
        if (!window.confirm('Mevcut değişiklikleriniz yedekteki verilerle değiştirilecek. Devam edilsin mi?')) return;
        STORE = { fiyatlar: s.fiyatlar, kayitlar: s.kayitlar };
        saveStore(); recalc(); renderAll();
        toast('Yedek geri yüklendi (' + STORE.kayitlar.length + ' elle kayıt)', 'ok');
      } catch (e) { toast('Yedek yüklenemedi: ' + e.message, 'err'); }
    };
    reader.readAsText(file, 'utf-8');
  }
  function resetStore() {
    if (!Object.keys(STORE.fiyatlar).length && !STORE.kayitlar.length) { toast('Sıfırlanacak değişiklik yok', ''); return; }
    if (!window.confirm('Elle eklediğiniz tüm kayıtlar ve fiyat güncellemeleri silinecek, uygulama Excel verilerine dönecek. Devam edilsin mi?')) return;
    try { localStorage.removeItem(STORE_KEY); } catch (e) {}
    STORE = loadStore(); recalc(); renderAll();
    toast('Değişiklikler sıfırlandı; Excel verilerine dönüldü', 'ok');
  }

  /* ------------------------------------------------------------------
     Kurulum (PWA)
  ------------------------------------------------------------------ */
  function updateInstallUI() {
    const hint = el('install-hint');
    if (!hint) return;
    const standalone = window.matchMedia && window.matchMedia('(display-mode: standalone)').matches;
    if (standalone) hint.textContent = 'Uygulama ana ekrandan (PWA olarak) açılmış durumda.';
    else if (deferredPrompt) hint.textContent = '“Ana Ekrana Ekle” düğmesine dokunarak kurabilirsiniz.';
    else hint.textContent = 'Android Chrome: menü → “Uygulamayı yükle” / “Ana ekrana ekle”. iPhone Safari: Paylaş → “Ana Ekrana Ekle”. (Düğme bazı tarayıcılarda görünmez.)';
  }
  function installApp() {
    if (deferredPrompt) {
      deferredPrompt.prompt();
      const p = deferredPrompt.userChoice;
      deferredPrompt = null;
      if (p && p.finally) p.finally(updateInstallUI); else updateInstallUI();
    } else {
      toast('Tarayıcı menüsünden “Ana ekrana ekle” seçeneğini kullanın', '');
    }
  }

  /* ------------------------------------------------------------------
     Sayfa yönlendirme & olaylar
  ------------------------------------------------------------------ */
  function switchPage(name) {
    ui.page = name;
    const pages = document.querySelectorAll('.page');
    for (let i = 0; i < pages.length; i++) pages[i].classList.toggle('active', pages[i].id === 'page-' + name);
    const navs = document.querySelectorAll('.nav-btn');
    for (let i = 0; i < navs.length; i++) navs[i].classList.toggle('active', navs[i].getAttribute('data-tab') === name);
    const fab = el('fab'); if (fab) fab.classList.toggle('hidden', name === 'ayarlar');
    window.scrollTo(0, 0);
  }

  function onDocClick(ev) {
    const target = ev.target;
    if (!target || !target.closest) return;
    const backdrop = target.closest('.modal-backdrop');
    if (backdrop && target === backdrop) { closeModal(); return; }
    const goto = target.closest('[data-goto]');
    if (goto) { switchPage(goto.getAttribute('data-goto')); return; }
    const node = target.closest('[data-action]');
    if (!node) return;
    const action = node.getAttribute('data-action');
    switch (action) {
      case 'modal-close': closeModal(); break;
      case 'pf-filter': ui.portfoyFilter = node.getAttribute('data-val'); renderPortfoy(); break;
      case 'islem-tip': ui.islemTip = node.getAttribute('data-val'); ui.islemKod = ''; ui.islemYil = ''; ui.islemLimit = 40; renderIslemler(); break;
      case 'islem-more': ui.islemLimit += 40; renderIslemler(); break;
      case 'temettu-yil': ui.temettuYil = node.getAttribute('data-val'); ui.temettuLimit = 30; renderTemettu(); break;
      case 'temettu-more': ui.temettuLimit += 30; renderTemettu(); break;
      case 'chart-metric': ui.chartMetric = node.getAttribute('data-val'); renderKiyaslama(); break;
      case 'tx-toggle': node.classList.toggle('open'); break;
      case 'del-kayit': ev.stopPropagation(); deleteKayit(node.getAttribute('data-id')); break;
      case 'co-toggle': {
        const kod = node.getAttribute('data-kod');
        ui.temettuAcikKod = (ui.temettuAcikKod === kod ? '' : kod);
        renderTemettu();
        break;
      }
      case 'asset-detail': openAssetModal(node.getAttribute('data-kod')); break;
      case 'edit-price': openPriceModal(node.getAttribute('data-kod')); break;
      case 'price-save': savePrice(node.getAttribute('data-kod')); break;
      case 'price-reset': resetPrice(node.getAttribute('data-kod')); break;
      case 'prices-reset': resetAllPrices(); break;
      case 'add-for': openAddModal({ kod: node.getAttribute('data-kod'), tip: 'Alim' }); break;
      case 'rates-save': saveRates(); break;
      case 'rates-reset': resetRates(); break;
      case 'live-refresh': refreshLive(); break;
      case 'export': exportBackup(); break;
      case 'store-reset': resetStore(); break;
      case 'install': installApp(); break;
      case 'f-tip': switchFormTip(node.getAttribute('data-val')); break;
      case 'add-save': saveNewRecord(); break;
      case 'add-cancel': closeModal(); break;
    }
  }

  function onDocInput(ev) {
    const target = ev.target;
    if (!target || !target.closest) return;
    if (target.closest('#modal-root') && target.getAttribute && target.getAttribute('name')) onModalInput(ev);
  }
  function onDocChange(ev) {
    const target = ev.target;
    if (!target) return;
    const id = target.id || '';
    if (id === 'pf-sort') { ui.portfoySort = target.value; renderPortfoy(); return; }
    if (id === 'islem-kod') { ui.islemKod = target.value; ui.islemLimit = 40; renderIslemler(); return; }
    if (id === 'islem-yil') { ui.islemYil = target.value; ui.islemLimit = 40; renderIslemler(); return; }
    if (id === 'file-import') { importBackup(target.files && target.files[0]); target.value = ''; return; }
    if (target.closest && target.closest('#modal-root') && target.getAttribute && target.getAttribute('name')) onModalInput(ev);
  }

  function bindEvents() {
    const navs = document.querySelectorAll('.nav-btn');
    for (let i = 0; i < navs.length; i++) {
      navs[i].addEventListener('click', function () { switchPage(this.getAttribute('data-tab')); });
    }
    el('btn-settings').addEventListener('click', function () { switchPage('ayarlar'); });
    el('btn-refresh').addEventListener('click', function () { refreshLive(); });
    el('fab').addEventListener('click', function () { openAddModal(null); });
    document.addEventListener('click', onDocClick);
    document.addEventListener('input', onDocInput);
    document.addEventListener('change', onDocChange);
    window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferredPrompt = e; updateInstallUI(); });
    window.addEventListener('appinstalled', function () { deferredPrompt = null; updateInstallUI(); toast('Uygulama yüklendi', 'ok'); });
  }

  function renderHeader() {
    const sub = el('hdr-sub');
    if (!sub) return;
    const ov = Object.keys(STORE.fiyatlar || {}).length;
    sub.textContent = 'Excel ' + fmtDate(SEED.meta.asOf) + ' fiyatlı · son işlem ' + fmtDate(SEED.meta.sonIslem) + (ov ? ' · ' + ov + ' güncel fiyat' : '');
  }

  function renderAll() {
    renderHeader();
    renderOzet();
    renderPortfoy();
    renderIslemler();
    renderTemettu();
    renderKiyaslama();
    renderAyarlar();
  }

  /* ------------------------------------------------------------------
     Başlatma
  ------------------------------------------------------------------ */
  window.PF_DEBUG = {
    engine: E, recalc: recalc, get store() { return STORE; }, get data() { return DATA; },
    get calc() { return CALC; }, get hist() { return HIST; }
  };

  function init() {
    recalc();
    if (!el('page-ozet')) return;
    bindEvents();
    renderAll();
    switchPage('ozet');
    updateInstallUI();
    if ('serviceWorker' in navigator && location.protocol.indexOf('http') === 0) {
      window.addEventListener('load', function () { navigator.serviceWorker.register('./sw.js').catch(function () {}); });
    }
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

})();
