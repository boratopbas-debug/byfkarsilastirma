// BYF karşılaştırma veri hattı. GitHub Actions'ta çalışır (KAP, Netlify/AWS IP'lerinden gelen bağlantıları düşürüyor).
// Çıktı: public/data/byf.json (fonlar, getiriler, sınıflama, içerikler) ve public/data/fiyat.json (günlük fiyat geçmişi)
//
// Kaynaklar
//  - TEFAS  fonGetiriBazliBilgiGetir  → tüm BYF'ler, 1A/3A/6A/YB/1Y getiri, fon türü, risk değeri
//  - TEFAS  fonGnlBlgSiraliGetir      → günlük fiyat, fon büyüklüğü, yatırımcı sayısı (1H getiri buradan hesaplanır)
//  - TEFAS  dagilimSiraliGetirT       → varlık sınıfı dağılımı (günlük)
//  - KAP    Portföy Dağılım Raporu    → fon içeriği (kalem kalem)
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import { parseAttachment, quality, fold } from "./lib/parse.mjs";
import { siniflandir } from "./endeks.mjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const OUT = path.join(ROOT, "public/data/byf.json");
const OUT_FIYAT = path.join(ROOT, "public/data/fiyat.json");
const UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0 Safari/537.36";
const KAP = "https://www.kap.org.tr";
const TEFAS = "https://www.tefas.gov.tr/api/funds";
const SUBJECT_PDR = "8aca490d502e34b801502e380044002b"; // KAP konu: Portföy Dağılım Raporu
const KAP_GERI_GUN = +(process.env.KAP_GERI_GUN || 50);
const FIYAT_GUN = +(process.env.FIYAT_GUN || 400);

const sleep = ms => new Promise(r => setTimeout(r, ms));
const ymd = d => d.toISOString().slice(0, 10);
const compact = d => ymd(d).replace(/-/g, "");
const LOG = [];
const log = (...a) => { console.log(...a); LOG.push(a.map(String).join(" ")); };
const readJson = (f, def) => { try { return JSON.parse(fs.readFileSync(f, "utf8")); } catch { return def; } };

async function req(url, opts = {}) {
  const tries = opts.tries || 3;
  let last;
  for (let i = 0; i < tries; i++) {
    try {
      const ctl = new AbortController();
      const to = setTimeout(() => ctl.abort(), opts.timeout || 45000);
      const r = await fetch(url, { ...opts, signal: ctl.signal, headers: { "User-Agent": UA, ...(opts.headers || {}) } });
      clearTimeout(to);
      if (r.ok) return r;
      last = new Error(`HTTP ${r.status} ${url}`);
      if (r.status === 404) break;
      if (r.status === 429) { await sleep(15000 * (i + 1)); continue; }
    } catch (e) { last = e; }
    if (i < tries - 1) await sleep(1500 * (i + 1));
  }
  throw last;
}

const tefasPost = async (ep, body) => {
  const r = await req(`${TEFAS}/${ep}`, { tries: 4,
    method: "POST", body: JSON.stringify(body),
    headers: { "Content-Type": "application/json", Accept: "*/*", Origin: "https://www.tefas.gov.tr", Referer: "https://www.tefas.gov.tr/tr/fon-verileri" }
  });
  const j = await r.json();
  return j.resultList || [];
};

// ---------- TEFAS ----------
async function tefasGetiriler() {
  const list = await tefasPost("fonGetiriBazliBilgiGetir", {
    dil: "TR", fonTipi: "BYF", kurucuKodu: null, sfonTurKod: null, fonTurAciklama: null, islem: 1, fonTurKod: null, fonGrubu: null,
    donemGetiri1a: "1", donemGetiri3a: "1", donemGetiri6a: "1", donemGetiri1y: "1", donemGetiriyb: "1", donemGetiri3y: "1", donemGetiri5y: "0",
    basTarih: null, bitTarih: null, calismaTipi: 2, getiriOrani: "1"
  });
  if (!list.length) throw new Error("TEFAS BYF getiri listesi boş geldi");
  return list;
}

const gnlBody = (bas, bit) => ({ fonTipi: "BYF", fonKodu: null, aramaMetni: null, fonTurKod: null, fonGrubu: null, sfonTurKod: null, fonTurAciklama: null, kurucuKod: null, basTarih: bas, bitTarih: bit, basSira: 1, bitSira: 100000, dil: "TR", sFonTurKod: "", fonKod: "", fonGrup: "", fonUnvanTip: "" });
const fiyatAl = x => x.fiyat ?? x.birimPayDegeri ?? x.fonFiyat ?? null;
const tarihAl = x => String(x.tarih || "").slice(0, 10).replace(/^(\d{2})\.(\d{2})\.(\d{4})$/, "$3-$2-$1");

// Belirli bir tarih aralığındaki günlük fiyatlar → { "YYYY-MM-DD": { KOD: fiyat } }
async function tefasFiyatAraligi(bas, bit) {
  const list = await tefasPost("fonGnlBlgSiraliGetir", gnlBody(compact(bas), compact(bit)));
  if (!globalThis.__ornek && list.length) { globalThis.__ornek = 1; log("TEFAS fiyat satırı örneği:", JSON.stringify(list[0]).slice(0, 300)); }
  const out = {};
  for (const x of list) {
    const t = tarihAl(x), f = fiyatAl(x);
    if (!t || f == null) continue;
    (out[t] ||= {})[x.fonKodu] = +f;
  }
  return { out, list };
}

// Son işlem günü genel bilgileri (büyüklük, yatırımcı, fiyat)
async function tefasGenel() {
  const d = new Date();
  for (let back = 0; back < 10; back++) {
    const day = new Date(d.getTime() - back * 864e5);
    const list = await tefasPost("fonGnlBlgSiraliGetir", gnlBody(compact(day), compact(day)));
    if (list.length > 5) {
      if (back === 0 || !globalThis.__alanlar) { globalThis.__alanlar = Object.keys(list[0]); log("TEFAS genel bilgi alanları:", globalThis.__alanlar.join(", ")); }
      const out = {};
      for (const x of list) out[x.fonKodu] = { fiyat: fiyatAl(x), borsaFiyat: x.borsaBultenFiyat ?? null, buyukluk: x.portfoyBuyukluk ?? null, yatirimci: x.kisiSayisi ?? null, pay: x.tedPaySayisi ?? null, tarih: tarihAl(x) };
      return out;
    }
  }
  throw new Error("TEFAS genel bilgi alınamadı");
}

async function tefasDagilim() {
  const d = new Date();
  for (let back = 0; back < 10; back++) {
    const s = compact(new Date(d.getTime() - back * 864e5));
    const list = await tefasPost("dagilimSiraliGetirT", gnlBody(s, s));
    if (list.length > 5) {
      const out = {};
      for (const x of list) {
        const a = {};
        for (const [k, v] of Object.entries(x)) if (typeof v === "number" && Math.abs(v) >= 0.01 && !/^(fonKodu|tarih)$/.test(k)) a[k] = Math.round(v * 100) / 100;
        out[x.fonKodu] = { tarih: tarihAl(x), d: a };
      }
      return out;
    }
  }
  return {};
}

// Fiyat geçmişini güncelle: önceki dosyadaki son tarihten (yoksa FIYAT_GUN gün önceden) bugüne.
// Önce aralık sorgusu denenir; TEFAS aralıkta tek gün döndürürse gün gün sorgulanır (hafta sonları atlanır).
async function fiyatGecmisi(prev) {
  const g = prev?.g || {};
  const tarihler = Object.keys(g).sort();
  const bugun = new Date();
  const bas0 = tarihler.length ? new Date(new Date(tarihler[tarihler.length - 1]).getTime() - 3 * 864e5) : new Date(bugun.getTime() - FIYAT_GUN * 864e5);
  let aralikCalisiyor = false;
  try {
    const { out } = await tefasFiyatAraligi(new Date(bugun.getTime() - 14 * 864e5), bugun);
    aralikCalisiyor = Object.keys(out).length >= 3;
    for (const [t, m] of Object.entries(out)) g[t] = { ...(g[t] || {}), ...m };
    log(`Fiyat aralık sorgusu: ${Object.keys(out).length} gün döndü`);
  } catch (e) { log("Fiyat aralık sorgusu hatası:", e.message); }
  let ok = 0, hata = 0;
  if (aralikCalisiyor) {
    const pencere = new Date(bugun.getTime() - FIYAT_GUN * 864e5);
    for (let bas = pencere; bas <= bugun;) {
      const bit = new Date(Math.min(bas.getTime() + 13 * 864e5, bugun.getTime()));
      // parça zaten doluysa (iş günlerinin en az %80'i kayıtlı) ve son parça değilse atla — böylece eski boşluklar da doldurulur
      let isGunu = 0, kayitli = 0;
      for (let d = new Date(bas); d <= bit; d = new Date(d.getTime() + 864e5)) if (d.getUTCDay() % 6 !== 0) { isGunu++; if (g[ymd(d)]) kayitli++; }
      if (bit < new Date(bugun.getTime() - 14 * 864e5) && kayitli >= isGunu * 0.8) { bas = new Date(bit.getTime() + 864e5); continue; }
      try { const { out } = await tefasFiyatAraligi(bas, bit); if (!Object.keys(out).length) log(`Fiyat ${ymd(bas)}–${ymd(bit)}: boş`); for (const [t, m] of Object.entries(out)) g[t] = { ...(g[t] || {}), ...m }; ok++; }
      catch (e) { hata++; log(`Fiyat ${ymd(bas)}–${ymd(bit)}: ${e.message}`); }
      bas = new Date(bit.getTime() + 864e5); await sleep(2500);
    }
  } else {
    const gunler = [];
    for (let d = new Date(bugun); d >= bas0; d = new Date(d.getTime() - 864e5)) if (d.getUTCDay() % 6 !== 0 && !g[ymd(d)]) gunler.push(new Date(d));
    // bugünün verisi gün içinde değişebilir: son 3 günü her seferinde yeniden çek
    for (let i = 0; i < 3; i++) { const d = new Date(bugun.getTime() - i * 864e5); if (d.getUTCDay() % 6 !== 0 && !gunler.some(x => ymd(x) === ymd(d))) gunler.push(d); }
    await havuz(gunler, 3, async d => {
      try { const { out } = await tefasFiyatAraligi(d, d); for (const [t, m] of Object.entries(out)) g[t] = { ...(g[t] || {}), ...m }; ok++; }
      catch (e) { hata++; }
      await sleep(250);
    });
  }
  const esik = ymd(new Date(bugun.getTime() - FIYAT_GUN * 864e5));
  for (const t of Object.keys(g)) if (t < esik) delete g[t];
  log(`Fiyat geçmişi: ${Object.keys(g).length} gün (${ok} istek başarılı, ${hata} hata, yöntem: ${aralikCalisiyor ? "aralık" : "gün gün"})`);
  const sirali = {}; for (const t of Object.keys(g).sort()) sirali[t] = g[t];
  return { g: sirali };
}

// Fiyat geçmişinden getiri: son fiyat / (son tarihten N gün önceki ya da hemen öncesindeki ilk işlem günü fiyatı) − 1
function getiriHesapla(g, kod, gun) {
  const t = Object.keys(g).filter(d => g[d][kod] != null).sort();
  if (t.length < 2) return null;
  const son = t[t.length - 1];
  const hedef = ymd(new Date(new Date(son).getTime() - gun * 864e5));
  let i = t.length - 1;
  while (i >= 0 && t[i] > hedef) i--;
  if (i < 0) return null;
  // 3 günden fazla boşluk varsa (fon henüz yoksa) hesaplama
  if ((new Date(hedef) - new Date(t[i])) / 864e5 > 10) return null;
  const p0 = g[t[i]][kod], p1 = g[son][kod];
  return p0 > 0 ? Math.round((p1 / p0 - 1) * 1e6) / 1e4 : null;
}

function getiriYB(g, kod) {
  const t = Object.keys(g).filter(d => g[d][kod] != null).sort();
  if (t.length < 2) return null;
  const son = t[t.length - 1], yilBasi = `${son.slice(0, 4)}-01-01`;
  const once = t.filter(d => d < yilBasi);
  if (!once.length || (new Date(yilBasi) - new Date(once[once.length - 1])) / 864e5 > 6) return null;
  const p0 = g[once[once.length - 1]][kod];
  return p0 > 0 ? Math.round((g[son][kod] / p0 - 1) * 1e6) / 1e4 : null;
}

// ---------- KAP ----------
const parseTrDate = s => { const m = String(s).match(/(\d{2})\.(\d{2})\.(\d{4})\s+(\d{2}):(\d{2}):(\d{2})/); return m ? `${m[3]}-${m[2]}-${m[1]}T${m[4]}:${m[5]}:${m[6]}` : ""; };

async function kapGun(day, fundTypeList) {
  const p = { fromDate: day, toDate: day, fundTypeList, mkkMemberOidList: [], fundOidList: [], passiveFundOidList: [], disclosureClass: "", isLate: "", subjectList: [SUBJECT_PDR], discIndex: [], fromSrc: false, srcCategory: "" };
  for (let i = 0; i < 4; i++) {
    try {
      const r = await req(`${KAP}/tr/api/disclosure/funds/byCriteria`, { method: "POST", body: JSON.stringify(p), headers: { "Content-Type": "application/json", Accept: "application/json", Referer: `${KAP}/tr/bildirim-sorgu` } });
      const j = await r.json();
      return Array.isArray(j) ? j : [];
    } catch (e) { if (i === 3) throw e; await sleep(3000 * (i + 1)); }
  }
}

// KAP'taki fon kodu ile TEFAS kodu eşleşmezse unvandan eşleştir
const unvanKey = s => fold(s).replace(/[^A-Z0-9]/g, "");

async function kapRaporlari(fonlar) {
  const kodlar = new Set(Object.keys(fonlar));
  const unvanlar = Object.fromEntries(Object.entries(fonlar).map(([k, f]) => [unvanKey(f.unvan), k]));
  const bugun = new Date();
  const enSon = {};
  let ornekYazildi = false, eslesmeyen = new Set();
  // BYF'lerin KAP fon türü kodu: önce "BYF" denenir; hiç sonuç yoksa tür filtresi olmadan aranır
  for (const tur of [["BYF"], []]) {
    let bulunan = 0;
    for (let d = bugun; d >= new Date(bugun.getTime() - KAP_GERI_GUN * 864e5); d = new Date(d.getTime() - 864e5)) {
      const day = ymd(d);
      let list = [];
      try { list = await kapGun(day, tur); } catch (e) { log(`KAP ${day}: ${e.message}`); continue; }
      if (list.length && !ornekYazildi) { log("KAP bildirim alanları:", Object.keys(list[0]).join(", ")); ornekYazildi = true; }
      for (const x of list) {
        let kod = kodlar.has(x.fundCode) ? x.fundCode : null;
        if (!kod) for (const alan of ["fundName", "kapTitle", "title", "companyName"]) if (x[alan] && unvanlar[unvanKey(x[alan])]) { kod = unvanlar[unvanKey(x[alan])]; break; }
        if (!kod) { if (tur.length) eslesmeyen.add(`${x.fundCode} ${x.fundName || x.kapTitle || ""}`.trim()); continue; }
        bulunan++;
        const r = { idx: x.disclosureIndex, yayin: parseTrDate(x.publishDate), donem: x.ruleType || "", kapKod: x.fundCode };
        const b = enSon[kod];
        if (!b || r.yayin > b.yayin || (r.yayin === b.yayin && r.idx > b.idx)) enSon[kod] = r;
      }
      await sleep(150);
    }
    log(`KAP tür filtresi ${JSON.stringify(tur)}: ${bulunan} rapor, ${Object.keys(enSon).length} fon`);
    if (Object.keys(enSon).length) break;
  }
  if (eslesmeyen.size) log("KAP'ta eşleşmeyen BYF bildirimleri:", [...eslesmeyen].slice(0, 30).join(" | "));
  return enSon;
}

async function kapIcerik(rep) {
  const det = await (await req(`${KAP}/tr/api/notification/attachment-detail/${rep.idx}`, { headers: { Accept: "application/json" } })).json();
  const atts = (det?.[0]?.attachments || []).filter(a => /^(pdf|xlsx|xls)$/i.test(a.fileExtension));
  if (!atts.length) return { status: "ek_yok", holdings: [] };
  let best = null;
  for (const a of atts.slice(0, 4)) {
    try {
      let buf = null;
      for (let t = 0; t < 3 && !buf; t++) {
        buf = Buffer.from(await (await req(`${KAP}/tr/api/file/download/${a.objId}`, { timeout: 90000 })).arrayBuffer());
        const head = buf.subarray(0, 600);
        if (head.indexOf("%PDF") >= 0 || head.indexOf(Buffer.from([0x50, 0x4b, 0x03, 0x04])) >= 0 || head.indexOf(Buffer.from([0xd0, 0xcf, 0x11, 0xe0])) >= 0) break;
        buf = null; await sleep(2000 * (t + 1));
      }
      if (!buf) throw new Error("KAP geçerli dosya döndürmedi");
      const r = await parseAttachment(buf, a.fileExtension.toLowerCase());
      const q = quality(r.holdings);
      const score = r.holdings.length ? -Math.abs(100 - q.toplamOran) : -1e9;
      if (!best || score > best.score) best = { ...r, ...q, score, dosya: a.fileName };
    } catch (e) {
      if (!best) best = { status: "hata", holdings: [], hata: String(e.message || e).slice(0, 120), score: -1e10 };
    }
  }
  return best;
}

async function havuz(isler, n, fn) {
  let i = 0;
  await Promise.all(Array.from({ length: n }, async () => { while (i < isler.length) { const j = i++; await fn(isler[j], j); } }));
}

// ---------- ana akış ----------
const onceki = readJson(OUT, { fonlar: {} });
const oncekiFiyat = readJson(OUT_FIYAT, null);

const getiri = await tefasGetiriler();
log(`TEFAS: ${getiri.length} BYF`);
const fonlar = {};
for (const x of getiri) {
  const s = siniflandir(x.fonUnvan, x.fonKodu);
  fonlar[x.fonKodu] = {
    kod: x.fonKodu, unvan: x.fonUnvan.replace(/\s+/g, " ").trim(), kurucu: s.kurucu, tur: s.tur, endeks: s.endeks,
    tefasTur: x.fonTurAciklama, risk: x.riskDegeri ? +x.riskDegeri : null,
    getiri: { "1A": x.getiri1a, "3A": x.getiri3a, "6A": x.getiri6a, "YB": x.getiriyb, "1Y": x.getiri1y, "3Y": x.getiri3y }
  };
}

const [genel, dagilim, fiyat] = await Promise.all([
  tefasGenel().catch(e => { log("Genel bilgi hatası:", e.message); return {}; }),
  tefasDagilim().catch(e => { log("Dağılım hatası:", e.message); return {}; }),
  fiyatGecmisi(oncekiFiyat).catch(e => { log("Fiyat geçmişi hatası:", e.message); return oncekiFiyat || { g: {} }; })
]);

for (const [k, f] of Object.entries(fonlar)) {
  Object.assign(f, genel[k] || {});
  // Tüm dönemler aynı fiyat serisinden ve aynı son tarihten hesaplanır; seri yetmezse TEFAS'ın verdiği değer kullanılır
  f.getiriTefas = { ...f.getiri };
  const hes = { "1H": getiriHesapla(fiyat.g, k, 7), "1A": getiriHesapla(fiyat.g, k, 30), "3A": getiriHesapla(fiyat.g, k, 91), "6A": getiriHesapla(fiyat.g, k, 182), "1Y": getiriHesapla(fiyat.g, k, 365), "YB": getiriYB(fiyat.g, k) };
  for (const [d, v] of Object.entries(hes)) if (v != null) f.getiri[d] = v; else if (d === "1H") f.getiri[d] = null;
  if (dagilim[k]) f.dagilim = dagilim[k];
}

// İçerikler: KAP'ta yeni rapor varsa oku, yoksa öncekini koru
let kapHata = null, okunan = 0;
try {
  const raporlar = await kapRaporlari(fonlar);
  const isler = [];
  for (const [k, r] of Object.entries(raporlar)) {
    const eski = onceki.fonlar?.[k]?.icerik;
    if (eski && eski.idx === r.idx && eski.status === "ok") continue;
    isler.push([k, r]);
  }
  log(`KAP: ${Object.keys(raporlar).length} fonun raporu var, ${isler.length} tanesi okunacak`);
  await havuz(isler, 4, async ([k, r]) => {
    try {
      const p = await kapIcerik(r);
      fonlar[k].icerik = {
        idx: r.idx, yayin: r.yayin, donem: r.donem, status: p.status || (p.holdings.length ? "ok" : "bos"), kalite: p.kalite, toplamOran: p.toplamOran, dosya: p.dosya,
        kalemler: (p.holdings || []).map(h => [h.isin || "", h.kod || "", h.ad || "", h.tur || "", h.oran ?? null, h.deger ?? null])
      };
      okunan++;
      log(`  ${k}: ${fonlar[k].icerik.kalemler.length} kalem, toplam %${p.toplamOran} (${p.kalite || p.status})`);
    } catch (e) { log(`  ${k}: okunamadı (${e.message})`); }
  });
} catch (e) { kapHata = e.message; log("KAP hatası:", e.message); }
for (const [k, f] of Object.entries(fonlar)) if (!f.icerik && onceki.fonlar?.[k]?.icerik) f.icerik = onceki.fonlar[k].icerik;

const veri = {
  guncelleme: new Date().toISOString(),
  fiyatTarihi: Object.values(genel).map(x => x.tarih).filter(Boolean).sort().pop() || null,
  kaynak: { getiri: "TEFAS", icerik: "KAP Portföy Dağılım Raporu" },
  kapHata,
  fonlar
};
fs.mkdirSync(path.dirname(OUT), { recursive: true });
fs.writeFileSync(OUT, JSON.stringify(veri));
fs.writeFileSync(OUT_FIYAT, JSON.stringify(fiyat));
fs.writeFileSync(path.join(ROOT, "public/data/durum.json"), JSON.stringify({ zaman: veri.guncelleme, log: LOG }, null, 1));
const icerikli = Object.values(fonlar).filter(f => f.icerik?.kalemler?.length).length;
log(`Bitti: ${Object.keys(fonlar).length} fon, ${icerikli} fonda içerik (${okunan} yeni okundu), fiyat ${Object.keys(fiyat.g).length} gün`);
