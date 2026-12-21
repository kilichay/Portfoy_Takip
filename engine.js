/* ============================================================
   Portföy Takip - Hesaplama motoru (DOM bağımsız)
   Kaynak: Alım Satım Bilgileri.xlsm
   ============================================================ */
(function (global) {
  'use strict';

  const SEED = global.PF_SEED;
  const P = (SEED && SEED.meta && SEED.meta.parametreler) || {};
  const ALIM_KOM_ORANI = 0.00105;

  const SINIFLAR = [
    { tur: 'Hisse', ad: 'Hisse Senedi', renk: '#0f766e' },
    { tur: 'Fon', ad: 'Fon', renk: '#7c3aed' },
    { tur: 'Doviz', ad: 'Döviz', renk: '#f97316' },
    { tur: 'Altin', ad: 'Altın', renk: '#ca8a04' },
    { tur: 'TL', ad: 'Vadeli TL', renk: '#64748b' },
    { tur: 'BES', ad: 'BES', renk: '#2563eb' }
  ];
  const TUR_SIRA = ['Hisse', 'Fon', 'BES', 'Doviz', 'Altin', 'TL'];
  const TUR_AD = { Hisse: 'Hisse', Fon: 'Fon', BES: 'BES', Doviz: 'Döviz', Altin: 'Altın', TL: 'Vadeli TL' };
  const TEMETTU_SEPETI_HARIC = ['ASELS', 'PGSUS', 'OTKAR', 'THYAO'];
  const SD = (SEED && SEED.snapshot && SEED.snapshot.diger) || {};
  const FIXED_KIRA = SD.kira || 0;
  const ILKAY_ALTIN_GR = SD.ilkayAltinGr || 0;
  const ILKAY_USD = SD.ilkayUsd || 0;

  /* ---------------- Biçimlendirme ---------------- */
  const nfCache = {};
  function fmtNum(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    if (dec === undefined) dec = 2;
    const key = 'n' + dec;
    if (!nfCache[key]) nfCache[key] = new Intl.NumberFormat('tr-TR', { minimumFractionDigits: 0, maximumFractionDigits: dec });
    return nfCache[key].format(v);
  }
  function fmtTL(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    return fmtNum(v, dec === undefined ? 0 : dec) + ' ₺';
  }
  function fmtPct(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    if (dec === undefined) dec = 1;
    return fmtNum(v * 100, dec) + '%';
  }
  function fmtPctSigned(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    return (v > 0 ? '+' : '') + fmtPct(v, dec);
  }
  function fmtSignedTL(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    return (v > 0 ? '+' : '') + fmtTL(v, dec);
  }
  function fmtCompact(v) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    const a = Math.abs(v);
    if (a >= 1e9) return fmtNum(v / 1e9, 1) + ' Mr';
    if (a >= 1e6) return fmtNum(v / 1e6, 1) + ' Mn';
    if (a >= 1e3) return fmtNum(v / 1e3, 1) + ' B';
    return fmtNum(v, 0);
  }
  function fmtBirim(k, v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '—';
    if (k === 'usd') return fmtNum(v, dec === undefined ? 0 : dec) + ' $';
    if (k === 'eur') return fmtNum(v, dec === undefined ? 0 : dec) + ' €';
    return fmtNum(v, dec === undefined ? 1 : dec) + ' gr';
  }
  function fmtDate(iso) {
    if (!iso) return '—';
    const p = String(iso).slice(0, 10).split('-');
    return p.length === 3 ? p[2] + '.' + p[1] + '.' + p[0] : String(iso);
  }
  function fmtDateShort(iso) {
    if (!iso) return '—';
    const p = String(iso).slice(0, 10).split('-');
    return p.length === 3 ? p[2] + '.' + p[1] + '.' + p[0].slice(2) : String(iso);
  }
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function todayISO() { const d = new Date(); return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
  function parseISO(s) { const p = String(s).slice(0, 10).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  function daysBetween(a, b) { return (parseISO(b) - parseISO(a)) / 86400000; }
  function round(v, d) { const p = Math.pow(10, d === undefined ? 2 : d); return Math.round((v + (v >= 0 ? 1 : -1) * 1e-10) * p) / p; }
  function round2(v) { return round(v, 2); }
  function round4(v) { return round(v, 4); }
  function round6(v) { return round(v, 6); }
  function esc(s) {
    return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function signClass(v) { return v > 1e-9 ? 'pos' : (v < -1e-9 ? 'neg' : ''); }
  function sum(arr, fn) { let t = 0; for (let i = 0; i < arr.length; i++) t += fn ? fn(arr[i]) : arr[i]; return t; }
  function parseNum(v) {
    if (typeof v === 'number') return v;
    if (v === null || v === undefined) return NaN;
    let s = String(v).trim().replace(/\s/g, '');
    if (!s) return NaN;
    if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
    const n = Number(s);
    return isFinite(n) ? n : NaN;
  }
  function fmtInput(v, dec) {
    if (v === null || v === undefined || !isFinite(v)) return '';
    return String(round(v, dec === undefined ? 6 : dec)).replace('.', ',');
  }
  function fmtTime(iso) {
    if (!iso) return '—';
    const d = new Date(iso);
    if (isNaN(d.getTime())) return '—';
    return pad2(d.getDate()) + '.' + pad2(d.getMonth() + 1) + '.' + d.getFullYear() + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
  }
  function upperBound(arr, val) {
    let lo = 0, hi = arr.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (arr[mid] <= val) lo = mid + 1; else hi = mid; }
    return lo;
  }

  /* ---------------- Kur / enflasyon ---------------- */
  function fxOn(dateStr) {
    const fx = SEED.fx;
    const i = upperBound(fx.dates, dateStr) - 1;
    if (i < 0) return null;
    const res = { date: fx.dates[i] };
    ['usd', 'eur', 'altin'].forEach(function (k) {
      let j = i;
      while (j >= 0 && (fx[k][j] === null || fx[k][j] === undefined)) j--;
      res[k] = j >= 0 ? fx[k][j] : null;
      res[k + 'Date'] = j >= 0 ? fx.dates[j] : null;
    });
    return res;
  }
  function inflFactor(dateStr) {
    const days = daysBetween(dateStr, SEED.meta.asOf);
    const f = Math.pow(P.enflasyon, days / 365);
    return isFinite(f) ? f : 1;
  }

  /* ---------------- Veri modeli ---------------- */
  function buildData(store) {
    store = store || { fiyatlar: {}, kayitlar: [] };
    const trades = [], sales = [], dividends = [];
    SEED.trades.forEach(function (t, i) {
      trades.push({
        id: 'b' + i, kaynak: 'excel', tip: t[9] ? 'Bedelsiz' : 'Alim', bedelsiz: !!t[9],
        tarih: t[0], kod: t[1], adet: t[2], fiyat: t[3], komisyon: t[4] || 0, toplam: t[5],
        usdKur: t[6], eurKur: t[7], xauKur: t[8]
      });
    });
    SEED.sales.forEach(function (s, i) {
      sales.push({
        id: 's' + i, kaynak: 'excel', tip: 'Satim', tarih: s[0], kod: s[1], adet: s[2], fiyat: s[3],
        komisyon: s[4] || 0, toplam: s[5], usdKur: s[6], eurKur: s[7], xauKur: s[8]
      });
    });
    SEED.dividends.forEach(function (d, i) {
      dividends.push({
        id: 'd' + i, kaynak: 'excel', tip: 'Temettu', tarih: d[0], kod: d[1], brut: d[2], net: d[3],
        lot: d[4], duzeltme: d[5] || 0, toplam: d[6]
      });
    });
    (store.kayitlar || []).forEach(function (r) {
      const base = {
        id: r.id, kaynak: 'kullanici', tip: r.tip, tarih: r.tarih, kod: r.kod, not: r.not || '',
        olusturma: r.olusturma || ''
      };
      if (r.tip === 'Alim' || r.tip === 'Satim' || r.tip === 'Bedelsiz') {
        const toplam = (r.toplam !== undefined && r.toplam !== null) ? r.toplam : round4(
          r.tip === 'Satim' ? r.adet * r.fiyat - (r.komisyon || 0) : r.adet * r.fiyat + (r.komisyon || 0)
        );
        const rec = Object.assign(base, {
          adet: r.adet, fiyat: r.fiyat, komisyon: r.komisyon || 0, toplam: toplam,
          usdKur: r.usdKur, eurKur: r.eurKur, xauKur: r.xauKur, bedelsiz: r.tip === 'Bedelsiz'
        });
        if (r.tip === 'Satim') sales.push(rec); else trades.push(rec);
      } else if (r.tip === 'Temettu') {
        dividends.push(Object.assign(base, {
          brut: r.brut, net: r.net, lot: r.lot, duzeltme: r.duzeltme || 0, toplam: r.toplam
        }));
      }
    });
    trades.sort(function (a, b) { return a.tarih.localeCompare(b.tarih) || String(a.id).localeCompare(String(b.id)); });
    sales.sort(function (a, b) { return a.tarih.localeCompare(b.tarih) || String(a.id).localeCompare(String(b.id)); });
    dividends.sort(function (a, b) { return a.tarih.localeCompare(b.tarih) || String(a.id).localeCompare(String(b.id)); });

    const assets = SEED.assets.map(function (a) {
      const ov = store.fiyatlar ? store.fiyatlar[a.kod] : null;
      return Object.assign({}, a, {
        fiyat: ov && isFinite(ov.f) ? ov.f : a.fiyat,
        fiyatTarih: ov && ov.t ? ov.t : SEED.meta.asOf,
        fiyatKaynak: ov ? (ov.k || 'manuel') : 'excel'
      });
    });
    return { trades: trades, sales: sales, dividends: dividends, assets: assets };
  }

  function enrichDividends(data) {
    const divs = data.dividends.slice();
    divs.forEach(function (d) {
      let cost = 0;
      data.trades.forEach(function (t) { if (t.kod === d.kod && t.tarih < d.tarih) cost += t.toplam; });
      data.sales.forEach(function (s) { if (s.kod === d.kod && s.tarih < d.tarih) cost -= s.toplam; });
      data.dividends.forEach(function (x) { if (x.kod === d.kod && x.tarih < d.tarih) cost -= x.toplam; });
      d.maliyet = round2(cost);
      d.verim = Math.abs(cost) > 1e-9 ? d.toplam / cost : null;
      d.yil = Number(String(d.tarih).slice(0, 4));
    });
    return divs;
  }

  function holdingBefore(data, kod, dateStr) {
    let q = 0;
    data.trades.forEach(function (t) { if (t.kod === kod && t.tarih < dateStr) q += t.adet; });
    data.sales.forEach(function (s) { if (s.kod === kod && s.tarih < dateStr) q -= s.adet; });
    return round6(q);
  }

  function computeAll(data) {
    const acc = {};
    data.assets.forEach(function (a) {
      acc[a.kod] = {
        buyQty: 0, buyTutar: 0, sellQty: 0, sellTutar: 0, buyReel: 0, sellReel: 0,
        temettu: 0, temettuSay: 0, sonTemettu: null, alimSay: 0, satimSay: 0, ilkIslem: null, sonIslem: null
      };
    });
    data.trades.forEach(function (t) {
      const x = acc[t.kod]; if (!x) return;
      x.buyQty += t.adet; x.buyTutar += t.toplam; x.buyReel += t.toplam * inflFactor(t.tarih);
      x.alimSay++;
      if (!x.ilkIslem || t.tarih < x.ilkIslem) x.ilkIslem = t.tarih;
      if (!x.sonIslem || t.tarih > x.sonIslem) x.sonIslem = t.tarih;
    });
    data.sales.forEach(function (s) {
      const x = acc[s.kod]; if (!x) return;
      x.sellQty += s.adet; x.sellTutar += s.toplam; x.sellReel += s.toplam * inflFactor(s.tarih);
      x.satimSay++;
      if (!x.ilkIslem || s.tarih < x.ilkIslem) x.ilkIslem = s.tarih;
      if (!x.sonIslem || s.tarih > x.sonIslem) x.sonIslem = s.tarih;
    });
    data.dividends.forEach(function (d) {
      const x = acc[d.kod]; if (!x) return;
      x.temettu += d.toplam; x.temettuSay++;
      if (!x.sonTemettu || d.tarih > x.sonTemettu) x.sonTemettu = d.tarih;
    });

    const assets = data.assets.map(function (def) {
      const x = acc[def.kod];
      const mevcut = round6(x.buyQty - x.sellQty);
      const fiyat = def.fiyat;
      const deger = round2(fiyat * mevcut);
      const yatirilan = round2(x.buyTutar - x.sellTutar);
      const netYatirilan = round2(yatirilan - x.temettu);
      const kar = round2(deger - netYatirilan);
      const karYuzde = Math.abs(netYatirilan) > 1e-9 ? kar / netYatirilan : 0;
      const reelMaliyetToplam = x.buyReel - x.sellReel;
      const reelMaliyet = Math.abs(mevcut) > 1e-12 ? reelMaliyetToplam / mevcut : 0;
      const reelKar = round2(deger - reelMaliyetToplam);
      const reelKarYuzde = Math.abs(reelMaliyet) > 1e-12 ? (fiyat - reelMaliyet) / reelMaliyet : 0;
      const maliyet = Math.abs(mevcut) > 1e-12 ? netYatirilan / mevcut : 0;
      const hedef = def.hedef || 0;
      const hedefTutar = hedef * fiyat;
      const eksikTutar = hedef ? hedefTutar - deger : 0;
      const hedefYuzde = hedef ? Math.min(1, mevcut / hedef) : 0;
      const payMilyonda = def.dolasimdakiPay ? mevcut / def.dolasimdakiPay * 1e6 : null;
      return Object.assign({}, def, {
        mevcut: mevcut, deger: deger, yatirilan: yatirilan, netYatirilan: netYatirilan,
        kar: kar, karYuzde: karYuzde, maliyet: maliyet, reelMaliyetToplam: reelMaliyetToplam,
        reelMaliyet: reelMaliyet, reelKar: reelKar, reelKarYuzde: reelKarYuzde,
        alinanTemettu: round2(x.temettu), temettuVerimi: Math.abs(netYatirilan) > 1e-9 ? x.temettu / netYatirilan : 0,
        hedef: hedef, hedefTutar: hedefTutar, eksikTutar: eksikTutar, hedefYuzde: hedefYuzde,
        payMilyonda: payMilyonda, alimSay: x.alimSay, satimSay: x.satimSay, temettuSay: x.temettuSay,
        sonTemettu: x.sonTemettu, ilkIslem: x.ilkIslem, sonIslem: x.sonIslem
      });
    });

    const map = {};
    assets.forEach(function (a) { map[a.kod] = a; });

    const totalDeger = sum(assets, function (a) { return a.deger; });
    const totalYatirilan = sum(assets, function (a) { return a.yatirilan; });
    const totalNet = sum(assets, function (a) { return a.netYatirilan; });
    const totalKar = totalDeger - totalNet;
    const totalReelMaliyet = sum(assets, function (a) { return a.reelMaliyetToplam; });
    const totalReelKar = totalDeger - totalReelMaliyet;
    const totalHedef = sum(assets, function (a) { return a.hedefTutar; });
    const totalTemettu = sum(assets, function (a) { return a.alinanTemettu; });
    const totalEksik = sum(assets, function (a) { return Math.max(0, a.eksikTutar); });
    assets.forEach(function (a) {
      a.oran = totalDeger ? a.deger / totalDeger : 0;
      a.yatirimOrani = totalHedef ? a.hedefTutar / totalHedef : 0;
    });

    const rateUsd = map.USD ? map.USD.fiyat : 0;
    const rateEur = map.EURO ? map.EURO.fiyat : 0;
    const rateAltin = map.XAU ? map.XAU.fiyat : 0;
    const rates = { usd: rateUsd, eur: rateEur, altin: rateAltin };
    const units = {
      usd: rateUsd ? totalDeger / rateUsd : 0,
      eur: rateEur ? totalDeger / rateEur : 0,
      altin: rateAltin ? totalDeger / rateAltin : 0
    };

    const classes = SINIFLAR.map(function (c) {
      const list = assets.filter(function (a) { return a.tur === c.tur; });
      const deger = sum(list, function (a) { return a.deger; });
      const anaPara = sum(list, function (a) { return a.netYatirilan; });
      const kar = deger - anaPara;
      return {
        tur: c.tur, ad: c.ad, renk: c.renk, adet: list.length, deger: deger, anaPara: anaPara, kar: kar,
        karYuzde: Math.abs(anaPara) > 1e-9 ? kar / anaPara : 0,
        sepet: totalDeger ? deger / totalDeger : 0,
        usd: rateUsd ? deger / rateUsd : 0, eur: rateEur ? deger / rateEur : 0, altin: rateAltin ? deger / rateAltin : 0
      };
    });

    const alsaydim = { usd: 0, eur: 0, altin: 0 };
    data.trades.forEach(function (t) {
      if (t.usdKur) alsaydim.usd += t.toplam / t.usdKur;
      if (t.eurKur) alsaydim.eur += t.toplam / t.eurKur;
      if (t.xauKur) alsaydim.altin += t.toplam / t.xauKur;
    });
    data.sales.forEach(function (s) {
      if (s.usdKur) alsaydim.usd -= s.toplam / s.usdKur;
      if (s.eurKur) alsaydim.eur -= s.toplam / s.eurKur;
      if (s.xauKur) alsaydim.altin -= s.toplam / s.xauKur;
    });
    const compare = {};
    [['usd', 'ABD Doları', '$'], ['eur', 'Euro', '€'], ['altin', 'Gram Altın', 'Au']].forEach(function (it) {
      const k = it[0], kur = rates[k], birim = alsaydim[k], portfoyBirim = units[k];
      const farkBirim = portfoyBirim - birim;
      compare[k] = {
        ad: it[1], sembol: it[2], kur: kur, birim: birim, tl: birim * kur,
        portfoyBirim: portfoyBirim, portfoyTl: totalDeger, farkBirim: farkBirim,
        farkTl: farkBirim * kur, farkYuzde: Math.abs(birim) > 1e-9 ? farkBirim / birim : 0
      };
    });

    const dividendsE = enrichDividends(data);
    const totalDiv = sum(dividendsE, function (d) { return d.toplam; });
    const yilMap = {};
    dividendsE.forEach(function (d) {
      if (!yilMap[d.yil]) yilMap[d.yil] = { yil: d.yil, temettu: 0, maliyet: 0, adet: 0 };
      yilMap[d.yil].temettu += d.toplam; yilMap[d.yil].maliyet += d.maliyet; yilMap[d.yil].adet++;
    });
    const byYear = Object.keys(yilMap).map(function (y) {
      const o = yilMap[y];
      return {
        yil: o.yil, temettu: round2(o.temettu), maliyet: round2(o.maliyet),
        verim: Math.abs(o.maliyet) > 1e-9 ? o.temettu / o.maliyet : null, aylik: o.temettu / 12, adet: o.adet
      };
    }).sort(function (a, b) { return a.yil - b.yil; });
    const totalDivMaliyet = sum(byYear, function (y) { return y.maliyet; });
    const yilToplamVerim = Math.abs(totalDivMaliyet) > 1e-9 ? totalDiv / totalDivMaliyet : null;
    const byCompany = assets.filter(function (a) { return a.temettuSay > 0; }).map(function (a) {
      const recs = dividendsE.filter(function (d) { return d.kod === a.kod; }).sort(function (x, y) { return y.tarih.localeCompare(x.tarih); });
      const last = recs[0];
      return {
        kod: a.kod, ad: a.ad, tur: a.tur, toplam: a.alinanTemettu, adet: a.temettuSay,
        sonTarih: last ? last.tarih : null, sonBrut: last ? last.brut : null, sonNet: last ? last.net : null,
        sonToplam: last ? last.toplam : null, sonVerim: last ? last.verim : null,
        mevcut: a.mevcut, netYatirilan: a.netYatirilan, temettuVerimi: a.temettuVerimi,
        hissePay: totalDiv ? a.alinanTemettu / totalDiv : 0, kayitlar: recs
      };
    }).sort(function (x, y) { return y.toplam - x.toplam; });

    const hisseClass = classes.find(function (c) { return c.tur === 'Hisse'; });
    const tlAsset = map.TL;
    const vadeliFaiz = tlAsset ? tlAsset.kar : 0;
    const digerToplam = vadeliFaiz + FIXED_KIRA;
    const sepetList = assets.filter(function (a) { return a.tur === 'Hisse' && TEMETTU_SEPETI_HARIC.indexOf(a.kod) < 0; });
    const sepetAna = sum(sepetList, function (a) { return a.netYatirilan; });
    const sepetDeger = sum(sepetList, function (a) { return a.deger; });
    const temettuSepeti = {
      anaPara: sepetAna, kar: sepetDeger - sepetAna, deger: sepetDeger,
      yuzde: Math.abs(sepetAna) > 1e-9 ? (sepetDeger - sepetAna) / sepetAna : 0, adet: sepetList.length
    };
    const ilkayAltinTL = ILKAY_ALTIN_GR * rateAltin;
    const ilkayUsdTL = ILKAY_USD * rateUsd;
    const ilkayToplam = ilkayAltinTL + ilkayUsdTL;
    const hisseAna = hisseClass ? hisseClass.anaPara : 0;
    const other = {
      vadeliFaiz: vadeliFaiz, kira: FIXED_KIRA, digerToplam: digerToplam,
      kalan: hisseAna - digerToplam, hisseAna: hisseAna,
      ilkayAltinGr: ILKAY_ALTIN_GR, ilkayAltinTL: ilkayAltinTL, ilkayUsd: ILKAY_USD, ilkayUsdTL: ilkayUsdTL,
      ilkayToplam: ilkayToplam, haydarToplam: totalDeger, genelToplam: ilkayToplam + totalDeger,
      temettuSepeti: temettuSepeti
    };

    const fiyatTarihleri = assets.map(function (a) { return a.fiyatTarih; }).filter(Boolean).sort();
    return {
      assets: assets, map: map, totals: {
        deger: totalDeger, yatirilan: totalYatirilan, netYatirilan: totalNet, kar: totalKar,
        karYuzde: Math.abs(totalNet) > 1e-9 ? totalKar / totalNet : 0,
        reelMaliyet: totalReelMaliyet, reelKar: totalReelKar,
        reelKarYuzde: Math.abs(totalReelMaliyet) > 1e-9 ? totalReelKar / totalReelMaliyet : 0,
        alinanTemettu: totalTemettu, hedefTutar: totalHedef, eksikTutar: totalEksik
      },
      classes: classes, rates: rates, units: units, compare: compare,
      dividends: {
        records: dividendsE.slice().sort(function (a, b) { return b.tarih.localeCompare(a.tarih) || String(b.id).localeCompare(String(a.id)); }),
        total: totalDiv, byYear: byYear, byCompany: byCompany, toplamVerim: yilToplamVerim,
        maliyetToplam: totalDivMaliyet, curYear: byYear.length ? byYear[byYear.length - 1].yil : new Date().getFullYear()
      },
      other: other,
      priceDate: fiyatTarihleri.length ? fiyatTarihleri[fiyatTarihleri.length - 1] : SEED.meta.asOf
    };
  }

  function buildHistory(data, calc) {
    const ph = SEED.priceHistory;
    const dates = ph.dates || [];
    const ff = {};
    Object.keys(ph.prices || {}).forEach(function (kod) {
      const arr = ph.prices[kod];
      const out = new Array(arr.length).fill(null);
      let last = kod === 'TL' ? 1 : null;
      for (let i = 0; i < arr.length; i++) { if (arr[i] !== null && arr[i] !== undefined) last = arr[i]; out[i] = last; }
      ff[kod] = out;
    });
    const events = [];
    data.trades.forEach(function (t) {
      events.push({
        tarih: t.tarih, kod: t.kod, q: t.adet,
        usd: t.usdKur ? t.toplam / t.usdKur : 0, eur: t.eurKur ? t.toplam / t.eurKur : 0, xau: t.xauKur ? t.toplam / t.xauKur : 0
      });
    });
    data.sales.forEach(function (s) {
      events.push({
        tarih: s.tarih, kod: s.kod, q: -s.adet,
        usd: s.usdKur ? -s.toplam / s.usdKur : 0, eur: s.eurKur ? -s.toplam / s.eurKur : 0, xau: s.xauKur ? -s.toplam / s.xauKur : 0
      });
    });
    events.sort(function (a, b) { return a.tarih.localeCompare(b.tarih); });
    let ei = 0;
    const pos = {};
    const bench = { usd: 0, eur: 0, altin: 0 };
    const rows = [];
    for (let i = 0; i < dates.length; i++) {
      const d = dates[i];
      while (ei < events.length && events[ei].tarih <= d) {
        const e = events[ei++];
        pos[e.kod] = (pos[e.kod] || 0) + e.q;
        bench.usd += e.usd; bench.eur += e.eur; bench.altin += e.xau;
      }
      let val = 0, covered = true;
      Object.keys(pos).forEach(function (kod) {
        const q = pos[kod];
        if (Math.abs(q) < 1e-9) return;
        const p = ff[kod] ? ff[kod][i] : null;
        if (p === null || p === undefined) { covered = false; return; }
        val += q * p;
      });
      const fx = fxOn(d) || {};
      rows.push({
        date: d, tl: val,
        usd: fx.usd ? val / fx.usd : null, eur: fx.eur ? val / fx.eur : null, altin: fx.altin ? val / fx.altin : null,
        bUsd: bench.usd, bEur: bench.eur, bAltin: bench.altin, covered: covered
      });
    }
    let start = 0;
    for (let i = rows.length - 1; i >= 0; i--) { if (!rows[i].covered) { start = i + 1; break; } }
    if (rows.length - start < 4) start = 0;
    const series = rows.slice(start);
    const today = todayISO();
    if (series.length) {
      const lastRow = series[series.length - 1];
      if (today > lastRow.date) {
        series.push({
          date: today, tl: calc.totals.deger, usd: calc.units.usd, eur: calc.units.eur, altin: calc.units.altin,
          bUsd: calc.compare.usd.birim, bEur: calc.compare.eur.birim, bAltin: calc.compare.altin.birim, covered: true, now: true
        });
      } else if (today === lastRow.date) {
        lastRow.tl = calc.totals.deger; lastRow.usd = calc.units.usd; lastRow.eur = calc.units.eur; lastRow.altin = calc.units.altin;
        lastRow.bUsd = calc.compare.usd.birim; lastRow.bEur = calc.compare.eur.birim; lastRow.bAltin = calc.compare.altin.birim; lastRow.now = true;
      }
    }
    return {
      rows: rows, series: series, bench: bench,
      startDate: series.length ? series[0].date : null, endDate: series.length ? series[series.length - 1].date : null
    };
  }

  global.PFEngine = {
    SEED: SEED, P: P, ALIM_KOM_ORANI: ALIM_KOM_ORANI, SINIFLAR: SINIFLAR, TUR_SIRA: TUR_SIRA, TUR_AD: TUR_AD,
    TEMETTU_SEPETI_HARIC: TEMETTU_SEPETI_HARIC,
    fmtNum: fmtNum, fmtTL: fmtTL, fmtPct: fmtPct, fmtPctSigned: fmtPctSigned, fmtSignedTL: fmtSignedTL,
    fmtCompact: fmtCompact, fmtBirim: fmtBirim, fmtDate: fmtDate, fmtDateShort: fmtDateShort,
    todayISO: todayISO, round: round, round2: round2, round4: round4, round6: round6, esc: esc,
    signClass: signClass, sum: sum, parseNum: parseNum, fmtInput: fmtInput, fmtTime: fmtTime,
    fxOn: fxOn, inflFactor: inflFactor, buildData: buildData, computeAll: computeAll,
    buildHistory: buildHistory, enrichDividends: enrichDividends, holdingBefore: holdingBefore
  };
})(typeof window !== 'undefined' ? window : this);
