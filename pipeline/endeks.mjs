// BYF unvanından kurucu, izlenen endeks ve tür çıkarımı.
// Yeni bir BYF yanlış gruba düşerse KURALLAR listesine (sıra önemli: özelden genele) bir satır eklemek yeterli.
import { fold } from "./lib/parse.mjs";

export const TURLER = ["Hisse endeksleri", "Kıymetli maden", "Para piyasası (TLREF)", "Döviz"];

const KURALLAR = [
  [/BIST 30 KALDIRACLI 2X/, "BIST 30 Kaldıraçlı 2x", "Hisse endeksleri"],
  [/BIST 30 ESIT AGIRLIK/, "BIST 30 Eşit Ağırlıklı", "Hisse endeksleri"],
  [/BIST 50.?30/, "BIST 50-30", "Hisse endeksleri"],
  [/BIST 30\b/, "BIST 30", "Hisse endeksleri"],
  [/BIST 100\b/, "BIST 100 (model portföy)", "Hisse endeksleri"],
  [/KATILIM 100\b/, "BIST Katılım 100 (model portföy)", "Hisse endeksleri"],
  [/KATILIM 30 ESIT AGIRLIK/, "BIST Katılım 30 Eşit Ağırlıklı", "Hisse endeksleri"],
  [/KATILIM 30\b/, "BIST Katılım 30", "Hisse endeksleri"],
  [/RISK ESIT BANKA DISI 20/, "Risk Eşit Banka Dışı 20", "Hisse endeksleri"],
  [/BANKA DISI LIKIT 10/, "BIST Banka Dışı Likit 10", "Hisse endeksleri"],
  [/LIKIT BANKA/, "BIST Likit Banka", "Hisse endeksleri"],
  [/TEMETTU 25/, "BIST Temettü 25", "Hisse endeksleri"],
  [/SURDURULEBILIRLIK 25/, "BIST Sürdürülebilirlik 25", "Hisse endeksleri"],
  [/\bGYO\b/, "BIST GYO (kâr payı ödeyen)", "Hisse endeksleri"],
  [/DEGER TEMALI 25/, "Değer Temalı 25", "Hisse endeksleri"],
  [/TEKNOLOJI/, "Yıldız Pazar Teknoloji ve İletişim 10", "Hisse endeksleri"],
  [/TEMIZ ENERJI/, "Temiz Enerji", "Hisse endeksleri"],
  [/TLREFK/, "BIST TLREFK (katılım)", "Para piyasası (TLREF)"],
  [/TLREF/, "BIST TLREF", "Para piyasası (TLREF)"],
  [/GUMUS/, "Gümüş", "Kıymetli maden"],
  [/ALTIN/, "Altın", "Kıymetli maden"],
  [/DOLAR|\bUSD\b|EURO|AVRO/, "Döviz", "Döviz"],
];

const bas = s => s.toLocaleLowerCase("tr").replace(/(^|\s)(\S)/g, (m, a, b) => a + b.toLocaleUpperCase("tr"));

export function siniflandir(unvan) {
  const u = String(unvan || "").replace(/\s+/g, " ").trim();
  const F = fold(u);
  const m = u.match(/^(.*?)\s+PORTFÖY\b/i);
  const kurucu = m ? bas(m[1]) + " Portföy" : u.split(" ")[0];
  for (const [re, endeks, tur] of KURALLAR) if (re.test(F)) return { kurucu, endeks, tur };
  // bilinmeyen: unvanda "ENDEKSİ"nden önceki kısım
  const govde = u.replace(/^.*?\s+PORTFÖY\s+/i, "").split(/\s+ENDEKS/i)[0].replace(/\s+(HİSSE SENEDİ YOĞUN|BORSA YATIRIM FONU).*$/i, "");
  return { kurucu, endeks: bas(govde), tur: /HİSSE|HISSE/i.test(u) ? "Hisse endeksleri" : "Diğer" };
}
