// INPRO GROUP — branje zneskov, ki jih vpiše uporabnik (ena sama funkcija za vse strani)
(function () {
  "use strict";
  /**
   * Slovenski zapis: pika pred natanko tremi števkami loči tisočice (2.400 = dva tisoč štiristo), vejica je decimalna (2.400,50).
   * Sprejme tudi 2400.50 in angleški 2,400.50. Prazno → null, nerazumljiv zapis → NaN (nikoli ugibanje).
   */
  function parsePrice(v, opts) {
    const s = String(v == null ? "" : v).replace(/\s|€|EUR/gi, "").replace(/−/g, "-").replace(/[.,](?:-+)?$/, "");
    if (!s) return null;
    let t;
    if (/^-?\d+$/.test(s)) t = s;
    else if (/^-?[1-9]\d{0,2}(?:\.\d{3})+(?:,\d{1,2})?$/.test(s)) t = s.replace(/\./g, "").replace(",", "."); // 2.400 · 2.400,50
    else if (/^-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d{1,2})?$/.test(s)) t = s.replace(/,/g, ""); // 2,400.50
    else if (/^-?\d+[.,]\d{1,2}$/.test(s)) t = s.replace(",", "."); // 2400,50 · 2400.50 · 2,40
    else return NaN;
    const n = Number(t);
    if (n < 0 && !(opts && opts.negative)) return NaN;
    return Math.round(n * 100) / 100;
  }
  globalThis.INPRO_PRICE = { parsePrice };
})();
