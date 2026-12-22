// 2027-yildan amaldagi yangi o'zbek lotin alifbosi: o' -> ō, g' -> ğ, sh -> ş, ch -> ç
const SKIP = /:\/\/|www\.|\.(uz|ru|com|net|org)\b|Scholar|Research|Scopus|^RANCH$/i;
const word = (w) => SKIP.test(w) ? w : w
  .replace(/O['‘’ʻ]/g, "Ō").replace(/o['‘’ʻ]/g, "ō")
  .replace(/G['‘’ʻ]/g, "Ğ").replace(/g['‘’ʻ]/g, "ğ")
  .replace(/SH/g, "Ş").replace(/Sh/g, "Ş").replace(/sh/g, "ş")
  .replace(/CH/g, "Ç").replace(/Ch/g, "Ç").replace(/ch/g, "ç");
const yangi = (s) => s.split(/(\s+)/).map(word).join("");
const typo = (s) => yangi(s).replace(/'/g, "\u2019");
module.exports = { typo, yangi };
