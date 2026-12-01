// Portföy dağılım raporu ayrıştırıcı (PDF ve Excel) — sütun konumuna dayalı.
// Çıktı: [{isin, kod, ad, tur, oran, deger}]  oran = fon toplam değerine göre %
import * as XLSX from "xlsx";

let pdfjsPromise = null;
const pdfjs = () => (pdfjsPromise ||= (async () => {
  // Node'da worker'ı ana iş parçacığına yükle (globalThis.pdfjsWorker); paketleyicinin dosyayı dahil etmesini de sağlar
  await import("pdfjs-dist/legacy/build/pdf.worker.mjs");
  return import("pdfjs-dist/legacy/build/pdf.mjs");
})());

export function stripKapHeader(buf, ext) {
  const b = Buffer.from(buf);
  const sigs = { pdf: [Buffer.from("%PDF")], xlsx: [Buffer.from([0x50, 0x4b, 0x03, 0x04])], xls: [Buffer.from([0xd0, 0xcf, 0x11, 0xe0])] };
  for (const sig of sigs[ext] || []) { const i = b.indexOf(sig); if (i > 0 && i < 600) return b.subarray(i); }
  return b;
}

const FIX = { "Ġ": "İ", "ġ": "ş", "Ģ": "Ş", "Ý": "İ", "ý": "ı", "Þ": "Ş", "þ": "ş", "Ð": "Ğ", "ð": "ğ" };
export const normText = s => String(s ?? "").replace(/[ĠġĢÝýÞþÐð]/g, c => FIX[c]).replace(/([A-Za-zÇĞİÖŞÜçğıöşü])>/g, "$1ı").replace(/([A-Za-zÇĞİÖŞÜçğıöşü])[=<](?=\s|$|:)/g, "$1ı");
export const fold = s => normText(s).toLocaleUpperCase("tr").replace(/[İI]/g, "I").replace(/Ş/g, "S").replace(/Ğ/g, "G").replace(/Ü/g, "U").replace(/Ö/g, "O").replace(/Ç/g, "C");

// satır = {tokens:[{s,x}]}  (x = token merkezinin yatay konumu)
export async function pdfToRows(buf) {
  const { getDocument } = await pdfjs();
  const doc = await getDocument({ data: new Uint8Array(buf), disableFontFace: true, useSystemFonts: false, isEvalSupported: false, verbosity: 0 }).promise;
  const rows = [];
  const maxPages = Math.min(doc.numPages, 60);
  let chars = 0, started = false, stopAt = 0;
  for (let p = 1; p <= maxPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const items = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const x = it.transform[4], y = it.transform[5], w = it.width, h = Math.abs(it.transform[3]) || it.height || 6;
      const s = normText(it.str);
      chars += s.trim().length;
      // öğeyi boşluklardan tokenlara böl, x'i orantılı dağıt
      const cw = s.length ? w / s.length : h * 0.5;
      let re = /\S+(?: \S+)*/g, m;
      // çoklu boşlukla ayrılmış parçalar ayrı hücre; tek boşluklu kelimeler ayrı token
      for (const part of s.matchAll(/\S+/g)) {
        items.push({ s: part[0], x0: x + part.index * cw, x1: x + (part.index + part[0].length) * cw, y, h });
      }
    }
    items.sort((a, b) => b.y - a.y || a.x0 - b.x0);
    const pr = [];
    for (const it of items) {
      const r = pr.find(r => Math.abs(r.y - it.y) <= Math.max(1.5, it.h * 0.35));
      if (r) r.t.push(it); else pr.push({ y: it.y, t: [it] });
    }
    pr.sort((a, b) => b.y - a.y);
    for (const r of pr) {
      r.t.sort((a, b) => a.x0 - b.x0);
      // yakın kelimeleri birleştir (tek hücre metni) ama sayıları ayrı tut
      rows.push({ tokens: r.t.map(t => ({ s: t.s, x: (t.x0 + t.x1) / 2, x0: t.x0, x1: t.x1 })), page: p });
    }
    rows.push({ tokens: [], page: p, pageBreak: true });
    page.cleanup();
    // portföy tablosu bittiyse kalan sayfaları (alım-satım listeleri) okuma
    const pt0 = pr.map(r => fold(r.t.map(t => t.s).join(" ")));
    const pageText = pt0.map((l, i) => (l + " " + (pt0[i + 1] || "")).replace(/[:;]/g, " ").replace(/\s+/g, " "));
    if (pageText.some(l => START_F.test(l))) started = true;
    // tablo bitti: IV. toplam değer tablosu sonraki sayfaya taşmış olabilir, bir sayfa daha oku
    if (stopAt) break;
    if ((started || p >= 3) && pageText.some(l => STOP_F.test(l))) stopAt = p;
  }
  const numPages = doc.numPages, pagesRead = rows.filter(r => r.pageBreak).length;
  await doc.destroy();
  return { rows, chars, numPages, pagesRead };
}

import { ISIN_RE, isinCheck, isIsin, fixIsin } from "./isin.mjs";
export { fixIsin };
const NUM_TOK = /^[-(]?\d[\d.,]*%?\)?$/;
const DATE_TOK = /^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}$/;

function detectLocale(rows) {
  let tr = 0, us = 0;
  for (const r of rows) for (const t of r.tokens) {
    if (/^\d{1,3}(\.\d{3})+,\d+$/.test(t.s)) tr++;
    else if (/^\d{1,3}(,\d{3})+\.\d+$/.test(t.s)) us++;
    else if (/^\d+,\d{1,6}$/.test(t.s)) tr += 0.3;
    else if (/^\d+\.\d{1,2}$/.test(t.s)) us += 0.3;
  }
  return us > tr ? "us" : "tr";
}
function toNum(tok, loc) {
  let s = tok.replace(/[%()]/g, "");
  const neg = /^-/.test(s) || /^\(/.test(tok);
  s = s.replace(/^-/, "");
  if (!/\d/.test(s)) return null;
  const hasC = s.includes(","), hasD = s.includes(".");
  if (hasC && hasD) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
  else if (hasC) s = (s.match(/,/g).length > 1 || (loc === "us" && /,\d{3}$/.test(s))) ? s.replace(/,/g, "") : s.replace(",", ".");
  else if (hasD) s = (s.match(/\./g).length > 1 || (loc === "tr" && /^\d{1,3}\.\d{3}$/.test(s))) ? s.replace(/\./g, "") : s;
  const n = parseFloat(s);
  return isNaN(n) ? null : (neg ? -n : n);
}

const SECTION_F = /(HISSE|TAHVIL|BONO|BORCLANMA|KIRA SERT|REPO|MEVDUAT|KATILMA|FON SEPET|YATIRIM FON|Y\.FONU|BORSA YATIRIM|VIOP|VOB|OPSIYON|VARANT|EUROBOND|YABANCI|ALTIN|KIYMETLI MADEN|TPP|BPP|TEMINAT|DIGER|FINANSMAN|VARLIGA DAYALI|GELIR ORTAKLI|MENKUL KIYMET|OZEL SEKTOR|DEVLET|HAZINE|TUREV|VADELI|SWAP|FORWARD|EMTIA|KATILIM HESAB|SERTIFIKA)/;
const START_F = /PORTFOY DEGERI TABLOSU|PORTFOY DAGILIM TABLOSU|PORTFOY DEGER TABLOSU/;
const STOP_F = /TOPLAM DEGERI TABLOSU|YAPILAN GIDERLER|PORTFOYDEN SATIS|PORTFOYE ALIS|NET VARLIK DEGERI TABLOSU|RUCHAN HAKKI|FON TOPLAM DEGER TABLOSU/;
const TOTAL_F = /^((ANA |ARA |ALT )?GRUP TOPLAM|GENEL TOPLAM|GRUP TOPLAMI|TOPLAM|GENEL TOPLAM|ARA TOPLAM|FON TOPLAM|PORTFOY TOPLAM|TOTAL|FON PORTFOY DEGERI|PORTFOY DEGERI|NET VARLIK|FON TOPLAM DEGERI)\b|\bTOPLAMI?\s*:?\s*$|^[A-Z ]+ TOPLAMI\b/;
const MONTH_F = /^(OCAK|SUBAT|MART|NISAN|MAYIS|HAZIRAN|TEMMUZ|AGUSTOS|EYLUL|EKIM|KASIM|ARALIK)[- ]?\d{4}$/;

// başlık satırından ağırlık ve değer sütunlarının x'ini çıkar
function headerCols(tokens) {
  const F = tokens.map(t => fold(t.s));
  const joined = F.join(" ");
  let wx = null, wScore = 0, vx = null; const pcts = [];
  for (let i = 0; i < tokens.length; i++) {
    const f = F[i], nxt = F[i + 1] || "", prev = F[i - 1] || "";
    if (/^GRUP\s?%?$|^GRUP\(%\)$/.test(f) && (/%/.test(f) || /%/.test(nxt))) pcts.push(tokens[i].x);
    let sc = 0;
    if (/^\(?FTD/.test(f) || /^TOPLAM\s?%$/.test(f) || (f === "TOPLAM" && /^\(?%\)?$/.test(nxt)) || /^FON\s?%$/.test(f)) sc = 5;
    else if (/^\(?FPD/.test(f)) sc = 2;
    else if (/^(FAIZ|ISKT\.?|ISKONTO|IC|NOM\.?|NOMINAL|KUPON|GETIRI|FIYAT)$/.test(prev) && /^ORANI?/.test(f)) sc = 0;
    else if (f === "ORAN" && /\(%\)|%/.test(nxt)) sc = 4;
    else if (/^ORAN(\(%\)|%)$/.test(f)) sc = 4;
    else if (f === "ORAN") sc = 3;
    else if (f === "ORANI" && /TOPLAM|FON/.test(prev)) sc = 4;
    else if (/^GRUP\s?%$/.test(f)) sc = 0;
    else if (f === "%" || f === "(%)") sc = /FPD|FTD|TOPLAM%/.test(joined) ? 0 : 2;
    else if (f === "AGIRLIK" || f === "AGIRLIGI" || f === "AGIRLIK(%)") sc = 4;
    if (sc > wScore) { wScore = sc; wx = tokens[i].x; }
    if ((f === "DEGER" || f === "DEGERI" || f === "DEG") && /TOPLAM|RAYIC|PIYASA|BORSA/.test(prev)) vx = (tokens[i].x + tokens[i - 1].x) / 2;
    else if (f === "RAYIC" && !vx) vx = tokens[i].x;
  }
  return { wx, wScore, vx, pcts };
}

// Raporun başındaki / IV. tablodaki fon toplam değeri (TL)
function findFundTotal(allRows, F, loc) {
  for (let i = 0; i < allRows.length; i++) {
    const f = F[i];
    if (!/TOPLAM DEGER|NET VARLIK DEGERI/.test(f) || /PORTFOY DEGER|TABLOSU|GRUP/.test(f)) continue;
    const nums = allRows[i].tokens.map(t => NUM_TOK.test(t.s) ? toNum(t.s, loc) : null).filter(v => v != null && v > 1e4);
    if (nums.length) return nums[0];
  }
  return null;
}
export function parseRows(allRows, opts = {}) {
  const OPT = { fb: true, fixDeger: true, prec: true, ...opts };
  let F = allRows.map(r => fold(r.tokens.map(t => t.s).join(" ")));
  const FTD = findFundTotal(allRows, F, detectLocale(allRows));
  const J = F.map((l, i) => (l + " " + (F[i + 1] || "")).replace(/[:;]/g, " ").replace(/\s+/g, " ")); // bölünmüş başlıklar için
  let st = J.findIndex(l => START_F.test(l));
  if (st < 0) st = 0;
  let en = J.findIndex((l, i) => i > st && STOP_F.test(l) && !START_F.test(l));
  if (en < 0) en = allRows.length;
  const rows = allRows.slice(st, en); F = F.slice(st, en);
  const loc = detectLocale(rows);
  let W = null, V = null, wScore = 0, inHdr = false, OTH = []; // aktif sütun konumları
  const recs = [];
  let cur = null, section = "", cont = 0;
  for (let ri = 0; ri < rows.length; ri++) {
    const r = rows[ri], f = F[ri];
    if (r.pageBreak) { cur = null; continue; }
    if (!r.tokens.length) continue;
    // "%4,34" / "-%2,90" biçimindeki yüzdeleri "4,34%" biçimine çevir
    const toks = r.tokens.map(t => /^[-(]?%\d[\d.,]*\)?$/.test(t.s) ? { ...t, s: t.s.replace(/^([-(]?)%/, "$1") + "%" } : t);
    const nums = [];
    for (const t of toks) {
      if (DATE_TOK.test(t.s)) continue;
      if (NUM_TOK.test(t.s)) { const v = toNum(t.s, loc); if (v !== null) nums.push({ v, x: t.x, s: t.s, dec: /[.,]\d+%?\)?$/.test(t.s) || /%/.test(t.s) }); }
    }
    const isins = toks.map(t => fixIsin(t.s)).filter(isIsin);
    // başlık satırı
    if (nums.length <= 1 && /(ORAN|FTD|FPD|%|RAYIC|DEGER|NOMINAL|IHRAC)/.test(f) && !isins.length) {
      const h = headerCols(toks);
      if (!inHdr) { inHdr = true; wScore = 0; }
      if (h.wx != null && h.wScore > wScore) { W = h.wx; wScore = h.wScore; OTH = h.pcts.filter(x => Math.abs(x - h.wx) > 5); }
      if (h.vx != null) V = h.vx;
      cur = null; continue;
    }
    inHdr = false;
    if (TOTAL_F.test(f)) { cur = null; continue; }
    // "Finansman Bonosu Toplam 61.000.000 ..." gibi: sayılardan önceki metin Toplam ile bitiyorsa ara toplam satırı
    { const lead = []; for (const t of toks) { if (NUM_TOK.test(t.s) || DATE_TOK.test(t.s)) break; lead.push(t.s); }
      if (lead.length && /\bTOPLAMI?\s*:?$/.test(fold(lead.join(" ")))) { cur = null; continue; } }
    if (nums.length === 0 && !isins.length) {
      if (MONTH_F.test(f.trim()) || /^[A-Z0-9]{2,4}\s*-\s*\S/.test(f) && ri < rows.length && /FON/.test(f) && f.length > 25) { cur = null; continue; }
      if (SECTION_F.test(f) && f.length < 70 && toks[0].x < 120) { section = normText(toks.map(t => t.s).join(" ")).replace(/^[A-Za-zİ0-9]{1,3}\s*[-.)]+\s*/, "").replace(/\s*:\s*$/, "").slice(0, 60); cur = null; continue; }
    }
    if (/\s:\s|^\S.*\s:$/.test(toks.map(t => t.s).join(" ")) && !isins.length) { cur = null; continue; }
    if (/\bSAYFA\b|\bPAGE\b/.test(f) && !isins.length) { continue; }
    // sayfa altlığı / üstlüğü: "Kasım 2026 • Aylık Fon Raporu 3" gibi, sadece tam sayı ve bir yıl içeren satırlar
    if (!isins.length && nums.length && nums.length <= 3 && nums.every(n => !n.dec && Number.isInteger(n.v)) && nums.some(n => n.v >= 1990 && n.v <= 2100)) { cur = null; continue; }
    if (nums.length >= 2) {
      let oran = null, deger = null, ox = null;
      const dec = nums.filter(n => Math.abs(n.v) <= 100.0001);
      if (W != null && !OPT.sondanOku) {
        let best = null, bd = 1e9;
        for (const n of dec) { const d = Math.abs(n.x - W); if (d < bd) { bd = d; best = n; } }
        // başka bir yüzde sütununa (ör. Grup%) daha yakınsa ağırlık sayma
        if (best && OTH.some(o => Math.abs(best.x - o) < bd)) { best = null; }
        if (best && bd < 45) { oran = best.v; ox = best.x; }
        else if (wScore >= 4) {
          // ağırlık sütunu boş: kimliği (ISIN/kod) olan satırlarda değerden hesapla; diğerlerinde eski yedek yönteme bırak
          const t0 = toks[0]?.s || "", t1 = toks[1]?.s || "";
          const ident = isins.length || /^[A-Z0-9]{2,6}(\.[EF])?$/.test(t0) || (/^\d{1,4}\.?$/.test(t0) && /^[A-Z0-9]{2,6}(\.[EF])?$/.test(t1));
          if (ident) oran = NaN;
        }
      }
      if (oran === null) {
        // yedek: sondaki yüzde bloğunun son değeri (ağırlık sütunu bilinmiyorsa)
        let k = nums.length, blk = [];
        while (k > 0 && blk.length < 4 && Math.abs(nums[k - 1].v) <= 100.0001 && nums[k - 1].dec) { blk.unshift(nums[k - 1]); k--; }
        if (blk.length) { oran = blk[blk.length - 1].v; ox = blk[blk.length - 1].x; deger = k > 0 ? nums[k - 1].v : null; }
      }
      if (V != null) {
        let best = null, bd = 1e9;
        for (const n of nums) { const d = Math.abs(n.x - V); if (d < bd) { bd = d; best = n; } }
        if (best && bd < 60) deger = best.v;
      }
      if (deger === null) { const big = nums.filter(n => Math.abs(n.v) > 100).map(n => n.v); if (big.length) deger = big[big.length - 1]; }
      if (oran === null) { if (cur && cont < 5) { cur.words.push(...toks.map(t => t.s)); cont++; } continue; }
      const numSet = new Set(nums.map(n => n.s));
      const words = toks.filter(t => !numSet.has(t.s) && !DATE_TOK.test(t.s) && !isIsin(fixIsin(t.s))).map(t => t.s);
      // ilk hücre (kod): ilk token grubu, x'e göre ilk boşluk aralığına kadar
      let code = "";
      // baştaki sıra numarasını atla ("1 AEFES.E ...")
      const c0 = toks.length > 1 && /^\d{1,4}\.?$/.test(toks[0].s) && /^[A-ZÇĞİÖŞÜ0-9_]{2,12}(\.[A-Z]{1,2})?$/.test(toks[1].s) ? 1 : 0;
      if (toks.length > c0 && !NUM_TOK.test(toks[c0].s) && !DATE_TOK.test(toks[c0].s)) {
        code = toks[c0].s;
        for (let j = c0 + 1; j < toks.length; j++) {
          const gap = toks[j].x0 - toks[j - 1].x1;
          if (gap > 6 || NUM_TOK.test(toks[j].s) || DATE_TOK.test(toks[j].s)) break;
          code += " " + toks[j].s;
        }
      }
      // yedek ağırlık: satır sonundaki yüzde değeri (tutar yanlış okunursa kullanılır)
      let fb = null; { let k2 = nums.length; while (k2 > 0 && Math.abs(nums[k2 - 1].v) <= 100.0001 && nums[k2 - 1].dec) { fb = nums[k2 - 1].v; break; } }
      cur = { isin: isins[0] || "", code, words, section, oran, deger, fb, sig: `${r.page || 0}|${toks.map(t => t.s).join(" ")}`, ox, pc: nums.filter(n => Math.abs(n.v) <= 100.0001).map(n => ({ v: n.v, x: n.x })), bn: nums.filter(n => Math.abs(n.v) > 100).map(n => n.v) };
      recs.push(cur); cont = 0;
      continue;
    }
    if (cur && cont < 5) {
      if (!cur.isin && isins.length) cur.isin = isins[0];
      cur.words.push(...toks.filter(t => !isIsin(fixIsin(t.s))).map(t => t.s));
      cont++;
    }
  }
  // ağırlık sütunu boş kalan satırlar: değer / fon toplam değeri, yoksa at
  for (const r of recs) if (Number.isNaN(r.oran)) {
    const ident = r.isin || /^[A-Z0-9]{2,6}(\.[EF])?$/.test((r.code || "").split(" ")[0]);
    const calc = ident && FTD && r.deger ? Math.round(r.deger / FTD * 1e8) / 1e6 : null;
    r.oran = calc === null ? null : Math.abs(calc) <= 100 ? calc : (OPT.fb ? (r.fb ?? null) : null);
  }
  // ağırlık sütununu veriden öğren: tutar / fon toplam değeri hangi yüzde sütunuyla tutuyor?
  // (başlığı kaymış ya da birden çok yüzde sütunu olan raporlar: Grup %, FPD %, FTD %)
  if (FTD && OPT.calib !== false) {
    // sadece toplamı rapordaki portföy payına (IV. tablo) ya da %100'e yaklaştırıyorsa uygula
    const sum = () => recs.reduce((a, r) => a + (typeof r.oran === "number" && !Number.isNaN(r.oran) && !isDerivative({ kod: r.code, tur: r.section }) ? r.oran : 0), 0);
    const tv = parseToplamDeger(allRows), target = tv?.P?.pct ?? 100;
    const before = sum(), saved = recs.map(r => r.oran);
    calibrateWeights(recs, FTD);
    if (Math.abs(sum() - target) > Math.abs(before - target) - 0.05) recs.forEach((r, i) => { r.oran = saved[i]; });
  }
  // tutar sütunu kaymışsa (birim fiyat ya da 0 okunmuş): ağırlık × fon toplam değeri ile tutan tutarı seç
  if (FTD && OPT.fixDeger) for (const r of recs) {
    if (typeof r.oran !== "number" || Number.isNaN(r.oran) || Math.abs(r.oran) < 0.05 || !r.bn?.length) continue;
    const exp = Math.abs(r.oran) / 100 * FTD, ok = v => Math.abs(Math.abs(v) - exp) <= exp * 0.03 + 1;
    if (r.deger != null && ok(r.deger)) continue;
    const m = r.bn.filter(ok); if (m.length) r.deger = m[m.length - 1];
  }
  if (FTD && OPT.fixDeger) for (const r of recs) if (r.deger && Math.abs(r.deger) > FTD * 1.02 && r.oran !== null && !Number.isNaN(r.oran)) r.deger = Math.round(r.oran / 100 * FTD * 100) / 100;
  const out = clean(recs.filter(r => r.oran !== null));
  // yuvarlanmış ağırlıkları değer / fon toplam değeri ile hassaslaştır
  // (sadece yuvarlamanın anlamlı hata yarattığı yerlerde: küçük ağırlıklar ve çok lotlu kalemler)
  if (FTD && OPT.prec) {
    let agree = 0, cmp = 0;
    for (const h of out) if (h.deger && Math.abs(h.oran) >= 0.5 && h.lot === 1) { cmp++; if (Math.abs(h.deger / FTD * 100 - h.oran) <= Math.max(0.05, Math.abs(h.oran) * 0.03)) agree++; }
    if (cmp >= 2 && agree / cmp >= 0.8) {
      // yüzde yerine oran (0,0151 = %1,51) yazılmış satırlar
      for (const h of out) if (h.deger && h.oran) { const calc = h.deger / FTD * 100, r = calc / h.oran; if (r > 97 && r < 103) h.oran = Math.round(calc * 1e6) / 1e6; }
      for (const h of out) if (h.deger != null && (Math.abs(h.oran) < 1 || h.lot > 1)) {
        const calc = h.deger / FTD * 100;
        if (Math.abs(calc - h.oran) <= 0.0051 * h.lot + 0.01) h.oran = Math.round(calc * 1e6) / 1e6;
      }
    }
  }
  return out.map(({ lot, ...h }) => h);
}

function calibrateWeights(recs, FTD) {
  const tolOf = c => Math.max(0.011, Math.abs(c) * 0.015);
  const base = recs.filter(r => r.deger && r.deger > 0 && r.deger < FTD * 1.2 && r.pc?.length && r.deger / FTD * 100 >= 0.05);
  if (base.length < 3) return;
  // her satır için tutar/FTD ile tutan yüzde hücrelerinin x'leri (Grup %, FPD %, FTD % aynı değeri taşıyabilir)
  const M = base.map(r => { const c = r.deger / FTD * 100; return r.pc.filter(n => Math.abs(n.v - c) <= tolOf(c)).map(n => n.x); });
  const score = x => M.filter(xs => xs.some(v => Math.abs(v - x) <= 12)).length;
  let bg = null;
  for (const x of [...new Set(M.flat().map(v => Math.round(v)))]) { const n = score(x); if (!bg || n > bg.n || (n === bg.n && x > bg.x)) bg = { n, x }; }
  if (!bg || bg.n < Math.max(3, base.length * 0.5)) return;
  const cache = new Map(), sc = x => { const k = Math.round(x); if (!cache.has(k)) cache.set(k, score(k)); return cache.get(k); };
  for (const r of recs) {
    if (!r.pc || r.ox == null || Math.abs(r.ox - bg.x) <= 20) continue; // zaten bu sütundan okunmuş (ya da tutardan hesaplanmış)
    if (sc(r.ox) >= bg.n * 0.95) continue; // okunduğu sütun da aynı derecede tutarlı
    let best = null; for (const n of r.pc) { const d = Math.abs(n.x - bg.x); if (d <= 20 && (!best || d < best.d)) best = { d, v: n.v }; }
    if (best) r.oran = best.v;
    else if (r.deger != null && Math.abs(r.deger) < FTD * 1.2) r.oran = Math.round(r.deger / FTD * 1e8) / 1e6; // sütun boş (çok küçük kalem): tutardan
  }
}

const CUR_RE = /^(TL|TRY|USD|EUR|GBP|CHF|JPY|XAU|ALTIN)$/;
const isTickerLike = s => /^[A-ZÇĞİÖŞÜ0-9]{2,6}$/.test(s) || /^[A-Z0-9]{1,6} (US|LN|GY|GR|FP|NA|SW|JP|HK|IM|SM|CN|AU|EQUITY)$/.test(s);
function clean(recs) {
  const out = [], seen = new Set();
  for (const r of recs) {
    let kod = normText(r.code).replace(/\s+/g, " ").trim().replace(/\.E$/, "").replace(/ US EQUITY$/, " US").replace(/ EQUITY$/, "");
    if (isIsin(fixIsin(kod))) { if (!r.isin) r.isin = fixIsin(kod); kod = ""; }
    if (kod === r.isin) kod = "";
    const curCode = /^(TL|TRY|USD|EUR|GBP|CHF|JPY|XAU|ALTIN)$/.test(kod) ? kod : "";
    if (curCode) kod = "";
    if (kod && !isTickerLike(kod)) { const m = kod.match(/^([A-Z0-9]{2,6})\s*-/) || kod.match(/^([A-Z0-9]{3,6})(?:\.[EF])?\s/); if (m) kod = m[1]; }
    if (!isTickerLike(kod)) kod = kod.length <= 24 && /^[A-ZÇĞİÖŞÜ0-9 .\-/]+$/.test(kod) ? kod : "";
    // ilk sütun döviz olan şablonlar ("TRY AGESA HAYAT ..."): kısaltmadan sonra kalan kod para birimiyse kod değildir
    // (yoksa bütün hisseler "TRY" koduyla tek kaleme birleşiyordu)
    if (CUR_RE.test(kod)) kod = "";
    const skip = new Set([r.isin, r.code, "TL", "USD", "EUR", "TRY", "GBP"]);
    let ad = r.words.filter(w => !skip.has(w) && !/^[\d.,%/-]+$/.test(w)).join(" ").replace(/\s+/g, " ").trim().slice(0, 90);
    // satırın başındaki para birimi sütunu ada karışmasın
    ad = ad.replace(/^(TRY|TL|USD|EUR|GBP|CHF|JPY)\s+(?=\S)/, "");
    // sadece para birimi yazan satırlar (ör. VİOP nakit teminatı "TRY"): bölüm adıyla tut
    if (!r.isin && !kod && !ad && curCode && r.deger) ad = `${normText(r.section) || "Nakit"} (${curCode})`;
    // kimliksiz ama tutarı olan satır (ör. "VİOP Nakit Teminatı" altında sadece tutar): bölüm adıyla tut
    if (!r.isin && !kod && !ad && r.deger && r.section && Math.abs(r.oran) >= 0.01) {
      if (out.some(o => o.tur === r.section && Math.abs((o.deger || 0) - r.deger) < 0.01)) continue; // satıra taşmış ara toplam (aynı tutar)
      ad = normText(r.section).replace(/\s*:\s*$/, "");
    }
    if (!r.isin && !kod && !ad) continue;
    if (!r.isin && (r.deger == null || Math.abs(r.deger) < 1) ) continue;
    if (r.oran < -100 || r.oran > 100) continue;
    const dk = r.sig ? r.sig.replace(/^\d+\|/, "") + "|" + r.isin : [r.isin, kod, r.oran, r.deger].join("|");
    out.push({ isin: r.isin, kod, ad: normText(ad), tur: r.section, oran: r.oran, deger: r.deger });
  }
  // aynı kıymetin lot satırlarını birleştir
  const agg = new Map(), res = [];
  for (const h of out) {
    // ISIN'li kalemler ISIN'le, ISIN'siz ama kodlu kalemler kod + adla birleşir (adı farklı iki kalem asla birleşmez)
    const key = h.isin ? [h.isin, h.tur].join("|") : h.kod ? [h.kod, h.tur, fold(h.ad)].join("|") : null;
    if (!key) { res.push(h); continue; }
    const a = agg.get(key);
    if (!a) { const c = { ...h, lot: 1 }; agg.set(key, c); res.push(c); }
    else { a.oran = Math.round((a.oran + h.oran) * 1e6) / 1e6; a.deger = (a.deger ?? 0) + (h.deger ?? 0); a.lot++; if (!a.ad && h.ad) a.ad = h.ad; }
  }
  for (const h of res) if (!h.lot) h.lot = 1;
  return res;
}

export function xlsxToRows(buf) {
  const wb = XLSX.read(buf, { type: "buffer" });
  const rows = [];
  for (const sn of wb.SheetNames) {
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null });
    for (const r of aoa) {
      const tokens = [];
      r.forEach((c, i) => {
        if (c == null || c === "") return;
        const str = typeof c === "number" ? String(c).replace(".", ",") : normText(String(c));
        const parts = str.split(/\s+/).filter(Boolean);
        parts.forEach((p, j) => tokens.push({ s: p, x: i * 100 + j * 4, x0: i * 100 + j * 4, x1: i * 100 + j * 4 + 3 }));
      });
      rows.push({ tokens });
    }
    rows.push({ tokens: [], pageBreak: true });
  }
  return rows;
}


// Ziraat Portföy "FonAylık_" şablonu (Halkbank ve Vakıf'ın bazı fonları da aynı şablonu kullanıyor):
// sütunlar ... Toplam Değer | Grup (%) | Toplam (%). Hücreler iki satıra taşıyor (18.262.3 / 07,34),
// ara toplamlar iki satıra bölünüyor (ARA GRUP / TOPLAMI). Genel ayrıştırıcı Grup (%) sütununu ve ara toplamları
// sayıp toplamı %400'e çıkarıyordu; bu şablon sütun konumlarıyla ayrıca okunur.
export function parseZiraat(allRows) {
  const F = allRows.map(r => fold(r.tokens.map(t => t.s).join(" ")));
  if (!F.some(l => /ISIN KODU IHRAC/.test(l) && /GRUP \(%\) TOPLAM/.test(l))) return null;
  const loc = "tr", out = [];
  let C = null, sec = "", sub = "", alt = [], cur = null, state = "hdr";
  const col = t => !C ? null : t.x0 >= C.wt - 4 ? "wt" : t.x0 >= C.grup - 4 ? "grup" : t.x0 >= C.val - 6 ? "val" : t.x0 >= C.vade - 4 ? "mid" : t.x0 >= C.ihr - 6 ? "ihr" : t.x0 >= C.isin - 6 ? "isin" : "sol";
  const flush = () => { if (cur) { const d = toNum(cur.val.join(""), loc); out.push({ isin: cur.isin, kod: cur.kod, ad: cur.ad.join(" ").replace(/\s+/g, " ").trim(), tur: cur.tur, oran: cur.oran, deger: d }); cur = null; } };
  for (let i = 0; i < allRows.length; i++) {
    const T = allRows[i].tokens, f = F[i];
    if (!T.length) continue;
    if (/ISIN KODU IHRAC/.test(f)) {
      flush();
      const g = s => T.find(t => fold(t.s) === s), tops = T.filter(t => fold(t.s) === "TOPLAM");
      const isinT = g("ISIN"), ihrT = T.find(t => /^IHRAC/.test(fold(t.s))), vadeT = g("VADE"), grupT = g("GRUP");
      if (!isinT || !ihrT || !grupT || tops.length < 2) continue;
      C = { isin: isinT.x0, ihr: ihrT.x0, vade: vadeT ? vadeT.x0 : ihrT.x0 + 60, val: tops[0].x0, grup: grupT.x0, wt: tops[tops.length - 1].x0 };
      sec = T.filter(t => t.x0 < C.isin - 6).map(t => t.s).join(" "); sub = ""; alt = []; state = "hdr"; continue;
    }
    if (!C) continue;
    if (/^SAYFA NO/.test(f) || /^\d+ - /.test(f)) { if (/^\d+ - /.test(f) && !/PORTFOY DEGERI/.test(f)) { flush(); C = null; } continue; }
    const cells = T.map(t => ({ t, c: col(t) }));
    const wt = cells.filter(x => x.c === "wt" && NUM_TOK.test(x.t.s)).pop();
    const onlyLeft = cells.every(x => x.c === "sol");
    const bolum = /^[A-ZÇĞİÖŞÜ]\.\d+\.?\s/.test(T.map(t => t.s).join(" "));
    if (state === "hdr") { // başlığın devam satırları
      if (onlyLeft || wt || bolum) state = "veri"; else { sec += " " + cells.filter(x => x.c === "sol").map(x => x.t.s).join(" "); continue; }
    }
    if (wt) {
      flush();
      const solTxt = fold(cells.filter(x => x.c === "sol").map(x => x.t.s).join(" "));
      if (/^(ARA GRUP|GRUP TOPLAM|GENEL TOPLAM|TOPLAM)/.test(solTxt) || /^(ARA GRUP|GRUP TOPLAM)/.test(f) || /PORTFOY DEGERI|NET VARLIK|TOPLAM DEGER|FON TOPLAM|^FON\/ORTAKLIK/.test(f) || /^(PORTFOY|DEGERI|TOPLAMI)\b/.test(F[i + 1] || "") && !cells.some(x => x.c === "isin")) { state = "toplam"; continue; }
      const kodT = cells.find(x => x.c === "isin");
      const k = kodT ? (isIsin(fixIsin(kodT.t.s)) ? fixIsin(kodT.t.s) : kodT.t.s) : "";
      const tur = [sub, alt.join(" ")].filter(Boolean).join(" / ") || sec;
      const adT = cells.filter(x => x.c === "ihr").map(x => x.t.s);
      if (!k && !adT.length && !sub && !alt.length) { state = "toplam"; continue; } // başlıksız toplam satırı
      cur = { isin: isIsin(k) ? k : "", kod: isIsin(k) ? "" : k, ad: adT.length || k ? adT : [sub.replace(/^[A-ZÇĞİÖŞÜ]\.\d+\.?\s*/, "")], val: cells.filter(x => x.c === "val").map(x => x.t.s), oran: toNum(wt.t.s, loc), tur: /PAY/.test(fold(sec)) && !sub && !alt.length ? "Hisse Senetleri" : tur };
      state = "kalem"; continue;
    }
    if (onlyLeft || (bolum && !wt)) { // bölüm başlığı (B.1. ÖZEL SEKTÖR..., Finansman / Bonosu, G.2. Takasbank Para Piyasası)
      flush();
      const txt = T.map(t => t.s).join(" ");
      if (/^[A-ZÇĞİÖŞÜ]\.\d+\.?/.test(txt)) { sub = txt; alt = []; }
      else if (/^TOPLAMI?$/.test(fold(txt))) { /* bölünmüş ara toplam */ }
      else { if (state !== "alt") alt = []; alt.push(txt); state = "alt"; continue; }
      state = "veri"; continue;
    }
    // devam satırı: ad ve değer hücreleri alttaki satıra taşmış
    if (state === "kalem" && cur) { for (const x of cells) { if (x.c === "ihr") cur.ad.push(x.t.s); if (x.c === "val") cur.val.push(x.t.s); } }
  }
  flush();
  return out.filter(h => h.oran != null);
}

// Bazı serbest fonlar (ör. Osmanlı Portföy) kalem detayı vermeden sadece grup toplamlarını yayımlıyor.
// Kalem okunamazsa grup toplamları (Hisse Türk, Eurobond Türk, Mevduat ...) fon toplam değerine göre ağırlıklarıyla alınır.
export function parseGrupOnly(allRows) {
  const loc = detectLocale(allRows), out = [];
  const F = allRows.map(r => fold(r.tokens.map(t => t.s).join(" ")));
  const st = F.findIndex(l => START_F.test(l)); if (st < 0) return [];
  let label = "", prevTotal = false;
  for (let i = st + 1; i < allRows.length; i++) {
    const f = F[i], T = allRows[i].tokens;
    if (STOP_F.test(f) || /^FON PORTFOY DEGERI/.test(f)) break;
    if (!T.length) continue;
    const nums = T.filter(t => NUM_TOK.test(t.s));
    if (/^GRUP TOPLAMI?\b/.test(f)) {
      if (!prevTotal && nums.length && label) { const w = toNum(nums[nums.length - 1].s, loc); if (w != null && Math.abs(w) >= 0.005) out.push({ isin: "", kod: "", ad: label + " (grup toplamı)", tur: label, oran: w, deger: nums.length >= 4 ? toNum(nums[nums.length - 4].s, loc) : null }); }
      prevTotal = true; continue;
    }
    prevTotal = false;
    if (!nums.length && T.length <= 6 && !/[0-9]/.test(f)) label = T.map(t => t.s).join(" ");
  }
  return out;
}

// IV. FON TOPLAM DEĞERİ TABLOSU: portföy / hazır değerler / alacaklar / diğer varlıklar / borçlar (fon toplam değerine göre %)
// Portföy tablosu sadece "fon portföy değeri"ni listeler; nakit, alacak ve borçlar çoğu raporda yalnız bu tabloda yer alır.
const IV_ITEMS = [["P", /^(FON )?PORTFOY DEGERI\b/], ["H", /^HAZIR DEGERLER\b/], ["A", /^ALACAKLAR\b/], ["D", /^DIGER VARLIKLAR\b/], ["B", /^BORCLAR\b/]];
export function parseToplamDeger(allRows) {
  const F = allRows.map(r => fold(r.tokens.map(t => t.s).join(" ")));
  const loc = detectLocale(allRows);
  const st = F.findIndex((l, i) => /TOPLAM DEGERI? TABLOSU/.test((l + " " + (F[i + 1] || "")).replace(/[:;]/g, " ").replace(/\s+/g, " ")) && !/PORTFOY DEGERI? TABLOSU/.test(l));
  if (st < 0) return null;
  const out = {}, FTD = findFundTotal(allRows, F, loc);
  for (let i = st; i < Math.min(allRows.length, st + 70); i++) {
    const lab = F[i].replace(/^[A-F]\s*[-.)]+\s*\)?\s*/, "").replace(/^[IV]+\s*[-.]\s*/, "");
    const it = IV_ITEMS.find(([, re]) => re.test(lab));
    if (!it || out[it[0]] != null) continue;
    if (it[0] === "P" && /TABLOSU/.test(lab)) continue;
    const nums = allRows[i].tokens.filter(t => NUM_TOK.test(t.s.replace(/^%/, "")) && !DATE_TOK.test(t.s)).map(t => ({ v: toNum(t.s.replace(/^([-(]?)%/, "$1"), loc), s: t.s }));
    let pct = null, amt = null;
    const last = nums[nums.length - 1];
    if (nums.length >= 2 && last && Math.abs(last.v) <= 100.0001) { pct = last.v; amt = nums[nums.length - 2].v; }
    else if (nums.length) { amt = nums[0].v; if (FTD) pct = amt / FTD * 100; }
    if (pct == null && amt === 0) pct = 0;
    if (pct == null) continue;
    if (FTD && amt && Math.abs(amt) > 1000 && Math.abs(Math.abs(amt) / FTD * 100 - Math.abs(pct)) > Math.max(0.5, Math.abs(pct) * 0.05)) pct = amt / FTD * 100; // yüzde sütunu kaymışsa tutardan hesapla
    out[it[0]] = { pct: Math.round(pct * 1e6) / 1e6, amt };
  }
  if (out.B) { out.B.pct = -Math.abs(out.B.pct); if (out.B.amt) out.B.amt = -Math.abs(out.B.amt); }
  if (!out.P) return null;
  // tutarlılık: kalemler toplamı fon toplam değerine (%100) eşit olmalı; değilse yanlış satır okunmuştur
  const top = ["P", "H", "A", "D", "B"].reduce((a, k) => a + (out[k]?.pct || 0), 0);
  return Math.abs(top - 100) <= 0.3 ? out : null;
}
// Okunan kalemlerin toplamı portföy payına (veya portföy + hazır değerler) eşitse, eksik kalan portföy dışı kalemleri ekle
export function completeWithToplam(holdings, tv) {
  if (!tv || !holdings.length) return { holdings, eklendi: false };
  const s = holdings.filter(h => !isDerivative(h)).reduce((a, h) => a + (h.oran || 0), 0);
  const v = k => tv[k]?.pct || 0, tol = x => Math.max(1.0, Math.abs(x) * 0.015);
  const ad = { H: "Hazır değerler (nakit, banka)", A: "Alacaklar", D: "Diğer varlıklar", B: "Borçlar" };
  let add = null;
  if (tv.P && Math.abs(s - v("P")) <= tol(v("P"))) add = ["H", "A", "D", "B"];
  else if (tv.P && tv.H && Math.abs(s - v("P") - v("H")) <= tol(v("P") + v("H"))) add = ["A", "D", "B"];
  // hazır değerlerin bir kısmı (ör. döviz nakit, mevduat) portföy tablosunda listelenmiş: kalanını ekle
  let kalanH = null;
  if (!add && tv.P && tv.H && v("H") > 0 && s > v("P") && s < v("P") + v("H")) { add = ["A", "D", "B"]; kalanH = v("P") + v("H") - s; }
  // yüzdeler fon portföy değerine göre verilmiş (toplam ≈ %100, portföy ≠ fon toplam değeri): fon toplam değerine çevir
  if (!add && tv.P && Math.abs(s - 100) <= tol(100) && Math.abs(v("P") - 100) > tol(100) && v("P") >= 60 && v("P") <= 140) {
    const k = v("P") / 100;
    holdings = holdings.map(h => isDerivative(h) ? h : { ...h, oran: Math.round(h.oran * k * 1e6) / 1e6 });
    add = ["H", "A", "D", "B"];
  }
  if (!add) return { holdings, eklendi: false };
  const extra = add.filter(k => tv[k] && Math.abs(tv[k].pct) >= 0.005).map(k => ({ isin: "", kod: "", ad: ad[k], tur: "Portföy dışı", oran: tv[k].pct, deger: tv[k].amt ?? null }));
  if (kalanH >= 0.005) extra.unshift({ isin: "", kod: "", ad: "Hazır değerler (tabloda olmayan kısım)", tur: "Portföy dışı", oran: Math.round(kalanH * 1e6) / 1e6, deger: null });
  return { holdings: [...holdings, ...extra], eklendi: extra.length > 0 };
}
// Aynı ISIN'in aynı bölümdeki birden çok satırını (ör. aynı tahvil teminatlı ayrı ters repo sözleşmeleri) tek satırda topla
function birlestir(h) {
  const m = new Map(), out = [];
  for (const x of h) {
    if (!x.isin) { out.push(x); continue; }
    const k = x.isin + "|" + x.tur, a = m.get(k);
    if (!a) { const c = { ...x }; m.set(k, c); out.push(c); continue; }
    a.oran = Math.round(((a.oran || 0) + (x.oran || 0)) * 1e6) / 1e6;
    a.deger = a.deger == null && x.deger == null ? null : Math.round(((a.deger || 0) + (x.deger || 0)) * 100) / 100;
  }
  return out;
}
const finish = (h, rows, extra = {}) => {
  const c = completeWithToplam(birlestir(h), parseToplamDeger(rows));
  // raporun yazdığı fon toplam değeri: TEFAS'ta büyüklüğü görünmeyen fonlar için yedek
  const ftd = findFundTotal(rows, rows.map(r => fold(r.tokens.map(t => t.s).join(" "))), detectLocale(rows));
  // Tutar sütunu yerine birim fiyat / nominal okunmuş satırlar (ör. 0,57 ağırlıklı hissenin tutarı 65 TL):
  // ağırlıklar tutarlıysa (toplam %97–103) tutarı ağırlık × fon toplam değerinden yeniden hesapla
  if (ftd && /^(iyi)$/.test(quality(c.holdings).kalite)) for (const h of c.holdings) {
    if (h.tur === "Portföy dışı" || isDerivative(h) || h.deger == null || h.oran == null || Math.abs(h.oran) < 0.05) continue;
    const calc = h.deger / ftd * 100;
    if (Math.abs(calc - h.oran) > Math.max(0.3, Math.abs(h.oran) * 0.25)) h.deger = Math.round(h.oran / 100 * ftd * 100) / 100;
  }
  return { holdings: c.holdings, status: c.holdings.length ? "ok" : "okunamadi", ...(c.eklendi ? { portfoyDisi: true } : {}), ...(ftd ? { ftd } : {}), ...extra };
};

// Başlıktan bulunan ağırlık sütunu tutarsız bir sonuç verdiyse (toplam %100'den uzak), satır sonundaki
// yüzde sütunuyla bir kez daha oku ve %100'e yakın olanı al. (Ör. "TOPLAM (%)" başlığı iki satıra bölünmüş
// raporlarda başlık okuyucu iskonto oranı sütununu seçiyor, bütün ağırlıklar 0 çıkıyordu.)
function enIyi(rows, h) {
  const a = finish(h, rows);
  if (quality(a.holdings).kalite === "iyi") return a;
  const b = finish(parseRows(rows, { sondanOku: true }), rows);
  const d = r => r.holdings.length ? Math.abs(100 - quality(r.holdings).toplamOran) : 1e9;
  return d(b) + 0.5 < d(a) ? b : a;
}

export async function parseAttachment(buf, ext) {
  ext = (ext || "").toLowerCase();
  const b = stripKapHeader(buf, ext);
  if (ext === "pdf") {
    const { rows, chars } = await pdfToRows(b);
    if (chars < 80) return { holdings: [], status: "taranmis" };
    const F0 = rows.slice(0, 80).map(r => fold(r.tokens.map(t => t.s).join(" "))).join(" ");
    if (/PERFORMANS SUNU ?M RAPORU/.test(F0) && !rows.some(r => START_F.test(fold(r.tokens.map(t => t.s).join(" "))))) return { holdings: [], status: "rapor_degil" };
    const z = parseZiraat(rows);
    if (z && z.length) { const r = finish(z, rows, { sablon: "ziraat" }); if (/^(iyi|supheli)$/.test(quality(r.holdings).kalite)) return r; }
    const h = parseRows(rows);
    if (!h.length) { const g = parseGrupOnly(rows); if (g.length && /^(iyi|supheli)$/.test(quality(g).kalite)) return { holdings: g, status: "ok", grupDuzeyi: true }; }
    return enIyi(rows, h);
  }
  if (ext === "xlsx" || ext === "xls") {
    const rows = xlsxToRows(b);
    return enIyi(rows, parseRows(rows));
  }
  return { holdings: [], status: "desteklenmiyor" };
}

export const PARSER_VERSION = 15; // 15: döviz sütunlu şablonda çöken hisse bölümü, kalite eşiği, ISIN OCR düzeltmesi, tutar onarımı
// OCR raporları: birkaç okuma ayarını dene, toplamı %100'e en yakın olanı seç (sadece %90–110 kabul)
export function parseOcrRows(rows) {
  // OCR kırıntılarını at: tek başına "o", "Oo", "(o", "|", "—", "©" gibi tokenlar
  rows = rows.map(r => ({ ...r, tokens: (r.tokens || []).filter(t => !/^[\(\)\[\]|—–_©®‘’'"“”=;:.,~*•°oO0]{1,3}$/.test(t.s) || /^\d$/.test(t.s)) }));
  const variants = [{}, { fb: false }, { fixDeger: false }, { fb: false, fixDeger: false }, { fb: false, fixDeger: false, prec: false }];
  // OCR bazı taranmış raporlarda ondalık noktasını düşürüyor ("0.82" → "082", "5.86" → "586").
  // Yüzde sütunları iki ondalıklı yazıldığı için ISIN'li satırların sonundaki noktasız 3–5 haneli sayıları
  // iki ondalıklı oku; bu sürüm de denenir, toplamı %100'e en yakın olan seçilir.
  const ondalik = rows.map(r => {
    const T = r.tokens || []; if (!T.some(t => isIsin(fixIsin(t.s)))) return r;
    const n = T.length, out = T.map((t, i) => (i >= n - 3 && /^\d{3,5}$/.test(t.s)) ? { ...t, s: t.s.slice(0, -2) + "." + t.s.slice(-2) } : t);
    return { ...r, tokens: out };
  });
  let best = null;
  for (const src of [rows, ondalik]) for (const v of variants) {
    const h = parseRows(src, v), q = quality(h), dist = Math.abs(100 - q.toplamOran);
    if (!best || dist < best.dist) best = { h, q, dist, v };
  }
  // %110 üstü: yanlış satır okunmuş → reddet. %75–110: kabul (85 altı "kısmi" olarak işaretlenir)
  const ok = best && best.q.toplamOran >= 75 && best.q.toplamOran <= 110;
  return ok ? { holdings: best.h, ...best.q, ok: true } : { holdings: [], ...(best ? best.q : {}), ok: false };
}
// Türev pozisyonları (vadeli, opsiyon, forward, swap) varlık değil, nominal pozisyondur: toplam kontrolüne girmez
export const isDerivative = h => /^[FO]_/.test(h.kod || "") || (/(VIOP ISLEM|VOB SOZLESME|VIOP SOZLESME|OPSIYON|FORWARD|SWAP|VADELI ISLEM SOZ)/.test(fold(h.tur || "")) && !/TEMINAT/.test(fold(h.tur || "")));
// Okuma kalitesi. "iyi" sadece toplam %97–103 arasındaysa ve tek tek satırlarda okuma hatası izi yoksa verilir;
// toplam %85–115 arasında olup bu şartları sağlamayan raporlar "supheli" (kontrol edilmeli) olur.
const HISSE_TUR = t => /HISSE|PAY SENED/.test(t) && !/FON|BYF|BORSA Y/.test(t);
export function quality(holdings) {
  const s = holdings.filter(h => !isDerivative(h)).reduce((a, h) => a + (h.oran || 0), 0);
  const uyari = [];
  for (const h of holdings) {
    if (isDerivative(h)) continue;
    const t = fold(h.tur), o = h.oran || 0;
    if (Math.abs(o) > 100.0001) { uyari.push(`tek satır %${Math.round(o * 100) / 100} (${String(h.ad || h.kod || h.isin).slice(0, 40)})`); continue; }
    // ISIN'siz tek bir hisse satırı portföyün %40'ından fazlası: büyük ihtimalle bölüm toplamı bir kaleme yazılmış
    if (!h.isin && !h.kod && t !== "PORTFOY DISI" && HISSE_TUR(t) && o >= 40 && !/GRUP TOPLAM/.test(fold(h.ad))) uyari.push(`kimliksiz hisse satırı %${Math.round(o * 100) / 100} (${String(h.ad || h.kod).slice(0, 40)})`);
  }
  const top = Math.round(s * 100) / 100;
  const kalite = s > 115 ? "fazla" : s < 40 ? "zayif" : s < 85 ? "kismi"
    : (s < 97 || s > 103 || uyari.length) ? "supheli" : "iyi";
  if (kalite === "supheli" && !uyari.length) uyari.push(`okunan toplam %${top}`);
  return { toplamOran: top, kalite, ...(uyari.length ? { uyari: uyari.slice(0, 3).join("; ") } : {}) };
}
