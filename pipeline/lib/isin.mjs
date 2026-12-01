// ISIN doğrulama ve OCR düzeltmesi (bağımlılıksız; veri fonksiyonu da kullanıyor)
export const ISIN_RE = /^[A-Z]{2}[A-Z0-9]{9}\d$/;
// ISIN kontrol hanesi (Luhn) doğrulaması
export function isinCheck(s) {
  const digits = s.slice(0, 11).split("").map(c => /\d/.test(c) ? c : String(c.charCodeAt(0) - 55)).join("");
  let sum = 0, dbl = true;
  for (let i = digits.length - 1; i >= 0; i--) { let d = +digits[i]; if (dbl) { d *= 2; if (d > 9) d -= 9; } sum += d; dbl = !dbl; }
  return (10 - (sum % 10)) % 10 === +s[11];
}
export const isIsin = s => ISIN_RE.test(s) && /\d/.test(s.slice(2, 11)) && isinCheck(s);
// OCR / kötü fontlu PDF'lerde Türk ISIN'lerinin rakam olması gereken yerlerinde O↔0, I/l↔1 karışıyor
// (TREASTROO013 → TREASTR00013). Kontrol hanesi bu karışmayı her zaman yakalamıyor, bu yüzden
// bilinen kalıplara göre düzeltilmiş hali kontrol hanesini sağlıyorsa onu kullan.
export function fixIsin(s) {
  s = String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
  if (s.length !== 12 || !/^TR/.test(s)) return s;
  const dig = (str, from, to) => str.slice(0, from) + str.slice(from, to).replace(/O/g, "0").replace(/[IL]/g, "1") + str.slice(to);
  let c = s;
  if (/^TRE[A-Z]{4}[0-9OIL]{4}[0-9]$/.test(s)) c = dig(s, 7, 11);                  // TRE + 4 harf + 4 rakam + kontrol (hisse)
  else if (/^TR[TBDSF][0-9OIL]{6}[A-Z1][0-9OIL]{2}$/.test(s)) {                    // TRT060127T10: gün-ay-yıl + harf + 2 rakam (borçlanma)
    c = dig(s, 3, 9); c = dig(c, 10, 12);
    if (c[9] === "1" && !isinCheck(c)) c = c.slice(0, 9) + "T" + c.slice(10);    // TRD270127113 → TRD270127T13
  }
  return c !== s && ISIN_RE.test(c) && isinCheck(c) ? c : s;
}
