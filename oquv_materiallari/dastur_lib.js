// UrDU namunasidagi o'quv dasturi generatori: build(ma'lumot, chiqish_fayli)
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  AlignmentType, BorderStyle, ShadingType, VerticalAlign, Footer, PageNumber, PageBreak,
} = require("docx");

const { typo } = require("./yangi_alifbo.js");
const FONT = "Times New Roman";
const W = 9354; // matn kengligi (A4, chap 1701, o'ng 851)
const C = AlignmentType.CENTER, J = AlignmentType.JUSTIFIED, L = AlignmentType.LEFT;

const r = (text, o = {}) => new TextRun({ text: typo(text), font: FONT, ...o });
// **qalin** belgilarini qo'llab-quvvatlaydigan runlar
const rich = (text, o = {}) => text.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((t) =>
  t.startsWith("**") ? r(t.slice(2, -2), { ...o, bold: true }) : r(t, o));
const p = (text, o = {}) => {
  const { size = 28, bold, italics, align = L, before = 0, after = 0, indent, line = 240, keepNext } = o;
  return new Paragraph({
    alignment: align, indent, keepNext, spacing: { before, after, line },
    children: (Array.isArray(text) ? text : [text]).flatMap((t) =>
      typeof t === "string" ? rich(t, { size, bold, italics }) : [t]),
  });
};

// ---- jadval yordamchilari ----
const B = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
const borders = { top: B, bottom: B, left: B, right: B };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const GRAY = "D9D9D9";

function cell(content, o = {}) {
  const { w, span, vMerge, shade, size = 24, bold, italics, align = L, brd = borders, keepNext } = o;
  const children = Array.isArray(content) && content.length && content[0] instanceof Paragraph
    ? content
    : (Array.isArray(content) ? content : [content]).map((t) => p(t, { size, bold, italics, align, keepNext }));
  return new TableCell({
    children, columnSpan: span, verticalMerge: vMerge, verticalAlign: VerticalAlign.CENTER, borders: brd,
    width: { size: w, type: WidthType.DXA },
    shading: shade ? { fill: shade, type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 30, bottom: 30, left: 80, right: 80 },
  });
}
const table = (widths, rows) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows });
const row = (cells, o = {}) => new TableRow({ children: cells, cantSplit: true, ...o });
const gap = () => p("", { size: 24, after: 120 });
const bullet = (t, o = {}) => new Paragraph({
  indent: { left: 567, hanging: 283 }, spacing: { after: 0 }, alignment: o.align || L,
  tabStops: [{ type: "left", position: 567 }],
  children: [r(`${o.sym || "\u2022"}\t`, { size: o.size || 24 }), ...rich(t, { size: o.size || 24 })],
});


function build(d, out) {
  const check = (n, got, want) => { if (want !== undefined && got !== want) throw new Error(`${n}: ${got} != ${want}`); };
const tasdiq = new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: [4677, 4677],
  borders: { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE },
  rows: [row([
    cell("", { w: 4677, brd: noBorders }),
    cell([
      p("\u201CTASDIQLAYMAN\u201D", { bold: true, align: C, after: 120 }),
      p("Filologiya fakulteti dekani", { bold: true, align: C, after: 120 }),
      p("_________________D.A.Xajiyeva", { align: C, after: 120 }),
      p("2027-yil __-_________", { align: C }),
    ], { w: 4677, brd: noBorders }),
  ])],
});
const titul = [
  p("O'ZBEKISTON RESPUBLIKASI", { bold: true, align: C }),
  p("TA'LIM VA ILM-FAN VAZIRLIGI", { bold: true, align: C, after: 360 }),
  p("ABU RAYHON BERUNIY NOMIDAGI", { bold: true, align: C, size: 24 }),
  p("URGANCH DAVLAT UNIVERSITETI", { bold: true, align: C, size: 24, after: 480 }),
  tasdiq,
  p(d.fan.toUpperCase(), { bold: true, align: C, before: 1800, after: 240 }),
  p("FANINING O'QUV DASTURI", { bold: true, align: C }),
  p("(Magistratura ta'limi uchun, kunduzgi ta'lim shakli)", { align: C, after: 2000 }),
  p("**Bilim sohasi:** 200 000 – San'at va gumanitar fanlar", { after: 160 }),
  p("**Ta'lim sohasi:** 230 000 – Tillar", { after: 160 }),
  p("**Magistratura mutaxassisligi:** 70230103 – Folklorshunoslik va dialektologiya"),
  p("Urganch – 2027", { bold: true, align: C, before: 3000 }),
  new Paragraph({ children: [new PageBreak()] }),
];
const ind = { firstLine: 709 };
const ikkinchi = [
  p("Mazkur o'quv dastur Abu Rayhon Beruniy nomidagi Urganch davlat universiteti Kengashining 2027-yil ___-__________ dagi ____-sonli bayoni bilan ma'qullangan.", { align: J, indent: ind, after: 360 }),
  p("Mazkur o'quv dastur Abu Rayhon Beruniy nomidagi Urganch davlat universitetining O'zbek tilshunosligi kafedrasi tomonidan taqdim etilgan (kafedraning 2027-yil ___-_______dagi ___-sonli yig'ilish bayoni).", { align: J, indent: ind, after: 720 }),
  p("Tuzuvchi:", { bold: true, indent: ind, after: 240 }),
  p("Sh.Alimova – f.f.f.d. (PhD), Abu Rayhon Beruniy nomidagi Urganch davlat universitetining O'zbek tilshunosligi kafedrasi dotsenti", { align: J, indent: ind, after: 480, line: 360 }),
  p("Taqrizchilar:", { bold: true, indent: ind, after: 240 }),
  p("Sh.Norbayeva – UrDU \u201CO'zbek tilshunosligi\u201D kafedrasi professori, f.f.d.", { align: J, indent: ind, after: 120, line: 360 }),
  p("Q.Olloyorov – Urganch RANCH texnologiya universiteti dotsenti, filologiya fanlari bo'yicha falsafa doktori, dotsent.", { align: J, indent: ind, line: 360 }),
  new Paragraph({ children: [new PageBreak()] }),
];

// --- 1. Fan ma'lumotlari ---
const cw = [1560, 950, 950, 950, 850, 850, 900, 1100, 1244]; // = 9354
const sp = (a, b) => cw.slice(a, b + 1).reduce((s, x) => s + x, 0);
const hd = (t, v, a, b) => cell([p(t, { bold: true, align: C, size: 22 }), p(v, { align: C, size: 22 })], { w: sp(a, b), span: b - a + 1, shade: GRAY });
const h = (t, i, o = {}) => cell(t, { w: cw[i], bold: true, align: C, size: 18, ...o });
const v = (t, i, o = {}) => cell(t, { w: cw[i], align: C, size: i === 0 ? 20 : 22, ...o });
const cont = (i) => cell("", { w: cw[i], vMerge: "continue" });
const t1 = table(cw, [
  row([cell("1.", { w: sp(0, 1), span: 2, bold: true, align: C }), cell("Fan ma'lumotlari", { w: sp(2, 8), span: 7, bold: true, align: C })]),
  row([hd("Fan/modul kodi", d.kod, 0, 1), hd("O'quv yili", d.oquvYili || "2026-2027", 2, 3), hd("Kursi", d.kurs, 4, 6), hd("Ta'lim shakli", "kunduzgi", 7, 8)]),
  row([hd("Fan/modul turi", d.turi, 0, 1), hd("Ta'lim tili", "O'zbek", 2, 3), hd("O'quv rejadagi tartib raqami", d.tartib, 4, 6), hd("Haftadagi dars soatlari", d.haftalik, 7, 8)]),
  row([
    cell([p("Fanning nomi", { bold: true, align: C, size: 22 }), p(d.fan, { align: C, size: 20 })], { w: cw[0], vMerge: "restart" }),
    h("Semestr", 1, { vMerge: "restart" }), h("ECTS - Kreditlar", 2, { vMerge: "restart" }),
    h("Jami yuklama (soat)", 3, { vMerge: "restart" }),
    cell("Auditoriya mashg'ulotlari (soat)", { w: sp(4, 6), span: 3, bold: true, align: C, size: 20 }),
    h("Mustaqil ta'lim (soat)", 7, { vMerge: "restart" }), h("Kurs ishi", 8, { vMerge: "restart" }),
  ]),
  row([cont(0), cont(1), cont(2), cont(3), h("Ma'ruza", 4), h("Amaliy", 5), h("Seminar", 6), cont(7), cont(8)]),
  ...d.semestrlar.map((s) => row(s.map((t, i) => v(String(t), i)))),
  ...(d.semestrlar.length > 1 ? [row(["Jami", "", ...[2, 3, 4, 5, 6, 7].map((k) => {
    const n = d.semestrlar.map((s) => Number(s[k])).filter((x) => !isNaN(x));
    return n.length ? String(n.reduce((a, b) => a + b, 0)) : "-";
  }), "-"].map((t, i) => v(t, i, { bold: true })))] : []),
]);

// --- 2-4 ---
const nw = [700, W - 700];
const hdr = (n, t) => row([cell(n, { w: nw[0], bold: true, align: C, keepNext: true }), cell(t, { w: nw[1], bold: true, keepNext: true })]);
const t2 = table(nw, [
  hdr("2.", "Fan mazmuni"),
  row([cell(d.fanMazmuni.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 } })), { w: W, span: 2 })], { cantSplit: false }),
]);
const t3 = table(nw, [
  hdr("3.", "Fanni o'zlashtirish uchun zarur boshlang'ich bilimlar"),
  ...d.boshlangich.map((t, i) => row([cell(`${i + 1}.`, { w: nw[0], align: C }), cell(t, { w: nw[1] })])),
]);
const tw = [800, W - 800];
let tn = 0;
const t4 = table(tw, [
  row([cell("4.", { w: tw[0], bold: true, align: C, keepNext: true }), cell("Ta'lim natijalari (TN)", { w: tw[1], bold: true, keepNext: true })]),
  ...d.tnGuruh.flatMap(([g, list]) => [
    row([cell("", { w: tw[0], keepNext: true }), cell(g, { w: tw[1], bold: true, italics: true, keepNext: true })]),
    ...list.map((t) => row([cell(`TN${++tn}`, { w: tw[0], bold: true, align: C }), cell(t, { w: tw[1], align: J })])),
  ]),
]);

// --- 5 ---
const sw = [800, W - 800 - 750, 750];
const sRow = (k, t, h = 2) => row([cell(k, { w: sw[0], bold: true, align: C }), cell(t, { w: sw[1], align: J }), cell(String(h), { w: sw[2], align: C })]);
const semRow = (t) => row([cell("", { w: sw[0], keepNext: true }), cell(t, { w: sw[1], italics: true, bold: true, align: C, keepNext: true }), cell("", { w: sw[2], keepNext: true })]);
const headRow = (t, hrs) => row([cell("", { w: sw[0], keepNext: true }), cell(t, { w: sw[1], bold: true, align: C, keepNext: true }), cell(String(hrs), { w: sw[2], bold: true, align: C, keepNext: true })]);
const norm = (x) => (Array.isArray(x) ? x : [x, 2]);
const block = ([title, k, list]) => [headRow(title, list.map(norm).reduce((a, [, h]) => a + h, 0)), ...list.map(norm).map(([t, h], i) => sRow(`${k}${i + 1}`, t, h))];
const t5 = table(sw, [
  row([cell("5.", { w: sw[0], bold: true, align: C }), cell("Fan mazmuni va mashg'ulotlar shakli:", { w: sw[1], bold: true }), cell("Soat", { w: sw[2], bold: true, align: C })], { tableHeader: true }),
  ...d.mashgulot.flatMap((s) => [...(s.sem ? [semRow(s.sem)] : []), ...s.bloklar.flatMap(block)]),
]);

// --- 6 ---
const mw = [700, W - 700 - 750, 750];
const mRows = (list) => list.map(([t, x], i) => row([
  cell(`${i + 1}.`, { w: mw[0], align: C, size: 22 }), cell(t, { w: mw[1], align: J, size: 22 }), cell(String(x), { w: mw[2], align: C, size: 22 }),
]));
const mSem = (t, x) => row([cell("", { w: mw[0], keepNext: true }), cell(t, { w: mw[1], italics: true, bold: true, align: C, size: 22, keepNext: true }), cell(String(x), { w: mw[2], bold: true, align: C, size: 22, keepNext: true })]);
const t6 = table(mw, [
  row([cell("6.", { w: mw[0], bold: true, align: C }), cell("Mustaqil ta'lim topshiriqlari", { w: mw[1], bold: true }), cell(String(d.mustaqil.reduce((a, s) => a + s.items.reduce((x, [, h]) => x + h, 0), 0)), { w: mw[2], bold: true, align: C })], { tableHeader: true }),
  ...d.mustaqil.flatMap((s) => [...(s.sem ? [mSem(s.sem, s.items.reduce((x, [, h]) => x + h, 0))] : []), ...mRows(s.items)]),
]);

// --- 7, 8 ---
const t7 = table(nw, [
  hdr("7.", "Ta'lim texnologiyalari va metodlari:"),
  row([cell("", { w: nw[0] }), cell(d.texnologiyalar.map((t) => bullet(t)), { w: nw[1] })]),
  hdr("8.", "Talabalar tomonidan kreditlarni olish uchun talablar"),
  row([cell("", { w: nw[0] }), cell(d.kreditTalab.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 }, line: 300 })), { w: nw[1] })], { cantSplit: false }),
]);

// --- 9 ---
const t9 = table(nw, [
  row([cell("9.", { w: nw[0], bold: true, align: C }), cell("Talabalar bilimini baholash mezoni", { w: nw[1], bold: true })]),
  ...d.baholash.map(([title, items]) => row([cell([
    p(title, { size: 22, bold: true }),
    ...items.map((t) => bullet(t, { sym: "\u27A2", size: 22, align: J })),
  ], { w: W, span: 2 })], { cantSplit: false })),
  row([cell([
    p("Nazoratlarni amalga oshirish tartibi", { size: 22, bold: true, align: C, after: 60 }),
    ...d.nazorat.map((t) => p(t, { size: 22, align: J, indent: { firstLine: 567 }, after: 40 })),
  ], { w: W, span: 2 })], { cantSplit: false }),
  ...(d.testlar || []).map(([title, qs]) => row([cell([
    p(title, { size: 22, bold: true, align: C, after: 60 }),
    ...qs.flatMap(([q, opts], i) => [
      p(`${i + 1}. ${q}`, { size: 22, bold: true, indent: { firstLine: 567 } }),
      ...opts.map((o) => p(o, { size: 22, align: J, indent: { left: 567 } })),
    ]),
  ], { w: W, span: 2 })], { cantSplit: false })),
  ...(d.biletlar || []).map(([title, vars]) => row([cell([
    p(title, { size: 22, bold: true, align: C, after: 60 }),
    ...vars.flatMap(([name, qs, lines = [], src]) => [
      p(name, { size: 22, bold: true, align: C, before: 80 }),
      ...qs.map((q, i) => p(`${i + 1}. ${q}`, { size: 22, align: J, indent: { firstLine: 567 } })),
      ...lines.map((l) => p(l, { size: 22, italics: true, indent: { left: 1134 } })),
      ...(src ? [p(src, { size: 22, italics: true, align: AlignmentType.RIGHT })] : []),
    ]),
  ], { w: W, span: 2 })], { cantSplit: false })),
]);

// --- 10 ---
const aw = [700, W - 700];
const subHead = (t) => row([cell(t, { w: W, span: 2, bold: true, align: C, keepNext: true })]);
const litRows = (list) => list.map((t, i) => row([cell(`${i + 1}.`, { w: aw[0], align: C }), cell(t, { w: aw[1], align: J })]));
const t10 = table(aw, [
  row([cell("10. Foydalanilgan adabiyotlar", { w: W, span: 2, bold: true, keepNext: true })]),
  subHead("Asosiy adabiyotlar"), ...litRows(d.asosiy),
  subHead("Qo'shimcha adabiyotlar"), ...litRows(d.qoshimcha),
  subHead("Axborot manbalari"), ...litRows(d.axborot),
]);

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: 28 } } } },
  sections: [{
    properties: {
      titlePage: true,
      page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 993, left: 1701, right: 851, footer: 709 } },
    },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: C, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] }),
      first: new Footer({ children: [new Paragraph({ children: [] })] }),
    },
    children: [...titul, ...ikkinchi, t1, gap(), t2, gap(), t3, gap(), t4, gap(), t5, gap(), t6, gap(), t7, gap(), t9, gap(), t10],
  }],
});
return Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("OK", out); });
}
module.exports = { build };
