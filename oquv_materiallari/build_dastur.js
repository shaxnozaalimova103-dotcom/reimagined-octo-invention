// "Areal lingvistika" fanining o'quv dasturi – UrDU namunasi shaklida,
// mazmuni ToshDO'TAU 1-kurs magistratura fan dasturi asosida.
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  AlignmentType, BorderStyle, ShadingType, VerticalAlign, Footer, PageNumber, PageBreak,
} = require("docx");

const typo = (s) => s.replace(/([oOgG])'/g, "$1\u2018").replace(/'/g, "\u2019");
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

// ===================== MAZMUN =====================
const FAN = "Areal lingvistika";
const fanMazmuni = [
  "Fanni o'qitishdan maqsad – talabalarni \u201CAreal lingvistika\u201Dning zaruriy ma'lumotlari majmuasi (tushunchalar, nazariyalar va ularning isboti, sohaning amaliy masalalarini yechish usullari va boshqalar) bilan tanishtirish, ya'ni areal, izoglossa, takson kabi zaruriy tushunchalar, uning dialektologiya bag'ridan o'sib chiqqanligi, lingvistik geografiya ma'lumotlarini talabalar ongiga singdirish hamda shu asosda mantiqiy fikrlashga, ilmiy xulosa chiqarishga, \u201CAreal lingvistika\u201Dning nazariy va amaliy muammolarini amalga oshirishga xizmat qilishdan iborat.",
  "Fanni o'qitishning vazifasi – talabalarga \u201CAreal lingvistika\u201D nazariyasi hamda amaliyotiga oid bilimlarni berish, olgan nazariy bilimlarini amaliyotda qo'llay bilishga va oqibat natijada ularni areal lingvistika va dialektologiya munosabatlari, ularga xos jarayonlarning modellarini tuzish va tekshira olishga o'rgatishdir.",
];
const boshlangich = [
  "O'zbek dialektologiyasi",
  "O'zbek tili tarixi",
  "Tilshunoslik nazariyasi",
  "Hozirgi o'zbek adabiy tili",
];
const tnKasbiy = [
  "Areal lingvistikaning yuzaga kelishi, undagi sotsial jarayonlar, \u201Curban dialekt\u201D, dunyo tillari areallari to'g'risida bilimga ega bo'lishi kerak;",
  "Areal lingvistika va yondosh fanlar, areal lingvistika talqinlari, uning umumlingvistik muammolari, til va dialektlarni o'rganish metodlari to'g'risida tasavvurga ega bo'lishi kerak;",
  "Areal lingvistikaning shakllanishidagi tayyorgarlik davri, Mahmud Koshg'ariy va areal lingvistika, areal lingvistikaning yangi davri va o'z metodlarini bilishi lozim;",
  "Lingvistik areal, uning turlari, izoglossa, takson, kontinuum, taksonomik areal lingvistikaga oid bilimlarni egallagan bo'lishi kerak;",
  "Intensional va ekstensional takson, ekstensional takson piramidasini bilishi lozim;",
  "Areal lingvistikada innovatsiya masalasi, \u201Ctil ittifoqi\u201D, til va dialektal zona haqida bilimga ega bo'lishi kerak.",
];
const tnKonikma = [
  "Lingvistik kontaktologiya bilimlarini amaliyotga tatbiq eta oladi;",
  "O'zbek tilining dialektal zonalarini farqlay oladi;",
  "Lingvistik karta va atlas tuza oladi;",
  "Til va dialektlar sistematikasini amaliyotga tatbiq eta olish ko'nikmasini egallaydi.",
];

const maruza1 = [
  "\u201CAreal lingvistika\u201D fanining predmeti va vazifalari.",
  "\u201CAreal lingvistika\u201D va yondosh fanlar.",
  "\u201CAreal lingvistika\u201Dning shakllanishidagi tayyorgarlik davri.",
  "\u201CAreal lingvistika\u201Dning yangi davri.",
  "Til va dialektlarni o'rganish metodlari. Lingvistik geografiya metodi.",
  "\u201CAreal lingvistika\u201Dning qayd qilish va sharhlash metodlari.",
  "Lingvistik areal.",
  "Areallarning turlari.",
  "Areallarning tiplari.",
  "Izoglossa.",
  "Genetik va konvergent izoglossalar.",
  "Takson va taksonomiya.",
  "Taksonomik areal lingvistika.",
  "Intensional takson.",
  "Ekstensional takson.",
];
const maruza2 = [
  "\u201CAreal lingvistika\u201Dda innovatsiya masalasi.",
  "Lingvistik kontaktologiya va \u201Ctil ittifoqi\u201D.",
  "Til zonasi va dialektal zona.",
  "Tillar oilasi va zona.",
  "O'zbek tilining dialektal zonalari.",
  "O'zbek tilining azonal hududlari.",
  "Lingvistik geografiya. Lingvistik karta va atlas.",
  "Turkiy tillar lingvistik geografiyasining rivojlantirilishi.",
  "Kontinuum.",
  "Kontinuum zonalari.",
  "Til va dialektlar sistematikasi. Klaster.",
  "Sistematika va tillar (dialektlar) tasnifi.",
  "O'zbekistonda lingvistik geografiyaning rivojlantirilishi.",
  "Mahmud Koshg'ariy va areal lingvistika.",
  "Areal lingvistik tadqiqotlar tavsifi.",
];
const amaliy1 = [
  "\u201CAreal lingvistika\u201D tushunchalari talqinlari.",
  "Areal lingvistika va arealogiyaning umumiy va farqli muammolari.",
  "Iogann Shmidt nazariyasining mohiyati.",
  "Areal lingvistikaning paydo bo'lishida Mahmud Koshg'ariyning o'rni.",
  "Qiyosiy-tarixiy tilshunoslik va areal lingvistika.",
  "Areal lingvistika va dialektologiya.",
  "Areallar va ularning turlari.",
  "Areallarning tiplari va turlari munosabati.",
  "Izoglossalar nazariyasi talqinlari.",
  "Lingvistik kartalardagi izoglossalarni o'qish.",
  "Izoglossalarning turlarini kartalarda aks ettirish.",
  "Areal lingvistika va interferensiya.",
  "Taksonlar nazariyasi talqinlari.",
  "Umumiy va taksonomik areal lingvistikani amaliy tatbiq etish.",
  "Intensional taksonning xususiyatlarini tahlil qilish.",
].map((t) => [t, 2]);
const amaliy2 = [
  ["Til va uning ichki tuzilishiga xos xususiyatlarning innovatsion markazini aniqlash.", 2],
  ["O'zbek tili kontaktlari, ularning ijtimoiy talab tufayli yuz berishi.", 2],
  ["Til va dialektlarni zonalarga ajratish tamoyillari.", 2],
  ["Tillar oilasi va zonasi tushunchalarining farqli xususiyatlari.", 2],
  ["O'zbek tilining azonal hududlarini belgilash.", 2],
  ["Turkiy tillarda va o'zbek tili shevalarida dialektal kontinuumning amal qilishi.", 2],
  ["Lingvistik kartalarning turlari.", 2],
  ["Shevalar lingvistik kartalarini tuzish.", 2],
  ["Shevalar lingvistik atlasi xususiyatlari.", 2],
  ["Turkiy tillar kartalari tahlili (1-qism).", 2],
  ["Turkiy tillar kartalari tahlili (2-qism).", 2],
  ["Areal lingvistika bo'yicha test savollarini tuzish tamoyillari.", 2],
  ["Areal lingvistikadan test tuzishni mashq qilish.", 2],
  ["Areal lingvistika bo'yicha mavjud testlarni o'qish.", 4],
];

const mustaqil1 = [
  "Areal lingvistikaning o'rganilish tarixi bo'yicha kichik referat tayyorlash.",
  "Areal lingvistikaning o'rganish obyektlarini aniqlash.",
  "Areal lingvistika va til hududlari qiyosini ishlab chiqish.",
  "Areal lingvistikaning o'zbek tilshunosligidagi muammolarini belgilash.",
  "Areal lingvistika va aloqador fanlar tizimini aniqlash.",
  "Mahmud Koshg'ariyning areal lingvistik qarashlari to'g'risidagi adabiyotlar tavsifini amalga oshirish.",
  "Izoglossalar tadqiqi tarixiga oid ma'lumotlarni to'plash.",
  "Dialektologik adabiyotlarda izoglossalarning yoritilishini o'rganib chiqish.",
  "Lingvistik areal talqinlarini tahlil qilish.",
  "Til oilalarining hududiy tarqalishini kartalardan o'rganish.",
  "Hududiy yaqin tillarning o'zaro ta'sirini tavsif qilish.",
  "N.Z. Hojiyeva (Gadjiyeva) va A. Jo'rayevlarning areal lingvistika metodlari bo'yicha qarashlarini qiyoslash.",
  "Taksonlar to'g'risida ilmiy adabiyotlardagi ma'lumotlar tahlilini amalga oshirish.",
  "Taksonlar va axborot tizimi ma'lumotlarini to'plash.",
  "Dunyo tillari kartasi ustida ishlash.",
].map((t) => [t, 4]);
const mustaqil2 = [
  "O'zbek tili unlilarining innovatsion markazini aniqlash.",
  "O'zbek tili fonetik qonunlarining innovatsion markazini aniqlash.",
  "O'zbek tili kontaktlari to'g'risida axborot tizimi materiallarini to'plash.",
  "Til massivi va dialektal zona farqini tavsif qilib chiqish.",
  "Jahon amaliyotida dialektal zonalarga ajratish muammosini tavsif qilish.",
  "Azonal hududlarni kartada ifodalash.",
  "V.V. Reshetov va Sh. Shoabdurahmonovlarning o'zbek shevalari lingvistik kartasini tuzish tajribasini tahlil qilish.",
  "Turkiy tillar lingvistik geografiyasini dunyo kartasi asosida o'rganish.",
  "Kontinuum turlari va zonalarining nazariy va amaliy ahamiyatini belgilash.",
  "O'zbek geografik kontinuumini kartada ifodalash.",
  "Turkiy va o'zbek tili bo'yicha tuzilgan lingvistik kartalar va ularning tahlili.",
  "Pidjin va kreol tillari farqlarini asoslash.",
  "Sistematikaning tillar va shevalar tasnifidagi o'rnini ko'rsatish.",
  "H. Hasanovning \u201CDunyo kartasi\u201D bo'yicha tadqiqotlari tavsifini bayon qilish.",
  "Mahmud Koshg'ariyning \u201CDunyo kartasi\u201D lingvistik merosi va areal lingvistik qarashlarini tavsif qilish.",
].map((t) => [t, 6]);
const sum = (a) => a.reduce((s, x) => s + (Array.isArray(x) ? x[1] : 2), 0);
const check = (name, got, want) => { if (got !== want) throw new Error(`${name}: ${got} != ${want}`); };
check("maruza1", maruza1.length * 2, 30); check("maruza2", maruza2.length * 2, 30);
check("amaliy1", sum(amaliy1), 30); check("amaliy2", sum(amaliy2), 30);
check("mustaqil1", sum(mustaqil1), 60); check("mustaqil2", sum(mustaqil2), 90);

const texnologiyalar = [
  "ma'ruza;",
  "amaliy ishlarni bajarish va xulosalash;",
  "\u201CFikrlar uyg'oqligi\u201D;",
  "guruhlarda ishlash;",
  "taqdimot qilish;",
  "\u201CMagistrant so'z so'raydi\u201D;",
  "hamkorlik pedagogikasi.",
];

const kreditTalab = [
  "O'zbekiston Respublikasi Vazirlar Mahkamasining 2020-yil 31-dekabrdagi 824-sonli qarori bilan tasdiqlangan \u201COTMlarda o'quv jarayoniga kredit-modul tizimini joriy etish tartibi to'g'risida Nizom\u201Dning 15- va 30-bandlariga asosan **\u201CAreal lingvistika\u201D** fanidan 1-semestrda 120 soat o'quv yuklamasini o'zlashtirgan, fan dasturi (sillabus)da belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga **4 kredit** beriladi. 2-semestrda 150 soat o'quv yuklamasini o'zlashtirgan, fan dasturida belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga **5 kredit** beriladi.",
  "Talaba belgilangan ta'lim olish natijalariga erisha olmagan taqdirda kreditlar berilmaydi.",
];

const baholash = [
  ["a) 5 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "fanning mohiyati va mazmunini to'liq yorita olsa;",
    "fandagi mavzularni bayon qilishda ilmiylik va mantiqiylik saqlanib, ilmiy xatolik va chalkashliklarga yo'l qo'ymasa;",
    "areal, izoglossa, takson, sistematika, kontinuum va boshqa tushunchalarni amaliyotga tatbiq etish bo'yicha mulohazalarini bildira olsa;",
    "areal lingvistika metodlarini qo'llab, lingvistik karta yarata olsa;",
    "fan doirasida mustaqil erkin fikrlash qobiliyatini namoyon eta olsa;",
    "berilgan savollarga aniq va lo'nda javob bera olsa;",
    "mustaqil topshiriqlarni to'liq va aniq bajargan bo'lsa;",
    "fanga tegishli mavzulardan biri bo'yicha ilmiy maqola chop ettirgan bo'lsa.",
  ]],
  ["b) 4 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "areal lingvistika masalalari bo'yicha mustaqil fikr yurita olsa;",
    "areal lingvistikaning yuzaga kelish davrlarini yaxshi bilsa;",
    "olgan bilimini amalda qo'llay bilsa;",
    "fanning mohiyatini tushunsa, ifodalay olsa, lekin ba'zan yordamga muhtoj bo'lsa;",
    "fan bo'yicha mustaqil topshiriqlarni bajargan bo'lsa.",
  ]],
  ["d) 3 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "fan bo'yicha olgan bilimini amalda qiynalib bo'lsa ham qo'llay olsa;",
    "fanning mohiyatini tushunsa, ifodalay olsa, lekin ba'zan xatoliklarga yo'l qo'ysa;",
    "fan bo'yicha to'liq tasavvurga ega bo'lmasa;",
    "fan bo'yicha savollarga mujmal va chalkash javoblar bersa.",
  ]],
  ["e) Quyidagi hollarda talabaning bilim darajasi qoniqarsiz 2 baho bilan baholanadi:", [
    "fan dasturini o'zlashtirmagan bo'lsa;",
    "fanning mohiyatini tushunmasa;",
    "fan bo'yicha tasavvurga ega bo'lmasa;",
    "fan bo'yicha matnlarni boshqalardan ko'chirib olganligi sezilib tursa;",
    "fanga doir berilgan savollarga javob bera olmasa.",
  ]],
];

const nazorat = [
  ["**Oraliq nazorat:** o'tilgan mavzular asosida yozma shaklda 2 marta o'tkaziladi. Oraliq nazorat yozma shaklda o'tkazilganda o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida savollar (topshiriq) varaqasi tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir varaqa 3 ta nazariy va amaliy topshiriqdan (dialektologik asarlar, ular mazmuni, dialektologlar faoliyati, ular ilgari surgan g'oyalarni tahlil qilish) iborat."],
  ["**Vaqt taqsimoti:** yozma javob uchun 30 daqiqa; 2 ta nazariy savolga 1,5 balldan, 1 ta savolga 2 ball beriladi."],
  ["**Yakuniy nazorat:** semestr davomida o'tilgan mavzular bo'yicha test shaklida o'tkaziladi. Yakuniy nazorat test shaklida o'tkazilganda o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida savollar (topshiriqlar) varaqasi tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir varaqa nazariy va amaliy masalalar (o'zbek shevalarining o'rganilishi) bo'yicha test savollaridan iborat."],
  ["**Vaqt taqsimoti:** tayyorgarlik ko'rish uchun 80 daqiqa beriladi, har bir variantda 45 tadan topshiriq bo'lib, har bir savolga 2 balldan beriladi."],
];
const testNamuna = [
  ["1. Areal lingvistika dialektologiya, lingvistik geografiya va arealogiyada qanday o'rin egallaydi?", [
    "A. U dialektologiya, lingvistik geografiya va arealogiyaning birgalikda va ketma-ketlikda rivojlanishi natijasini anglatadi.",
    "B. Dialektologiya fanining bevosita davomi.",
    "C. Arealogiyaning tarkibiga kiradi.",
    "D. Lingvistik geografiya bilan bir xil mazmunga ega bo'ladi.",
  ]],
  ["2. Areal lingvistika mustaqil fanmi?", [
    "A. Areal lingvistika – mustaqil fan. U tillar va dialektlarni o'z tizimi nuqtayi nazaridan tasnif qiladi.",
    "B. Areal lingvistika mustaqil fan emas, u dialektologiyaning bir qismi.",
    "C. U mustaqil fan, lekin arealogiyaga aloqador.",
    "D. U mustaqil fan emas, balki umumiy tilshunoslikka oid fikrlarni rivojlantiradi.",
  ]],
];

const asosiy = [
  "Ashirboyev S. Areal lingvistika: darslik. – Toshkent: Bookmany print, 2023. – 148 b.",
  "Murodova N., Yarasheva N. Areal lingvistika: darslik. – Toshkent: Faktor press, 2023.",
  "Ashirboyev S. O'zbek dialektologiyasi. – Toshkent: Navro'z, 2016. – 150 b.",
];
const qoshimcha = [
  "Шерматов А. Лингвистик география нима? – Тошкент: Ўқитувчи, 1972.",
  "Гаджиева Н.З. Проблемы тюркской ареальной лингвистики. – Москва: Наука, 1975. – 302 с.",
  "Джураев А.Б. Теоретические основы ареального исследования узбекоязычного массива. – Ташкент: Фан, 1991. – 220 с.",
  "Муродова Н. Ўзбек тили Навоий вилояти шеваларининг ареал тадқиқи. – Тошкент: Фан, 2006.",
  "Муродова Н., Раҳмонов Н. Ўзбек тили Навоий вилояти шеваларининг лингвоареал талқини (фонетик ва морфологик материаллари асосида). – Тошкент: Янги аср авлоди, 2017. – 166 б.",
  "Благова Г.Ф. Тюркское склонение в ареально-историческом освещении. – Москва: Наука, 1982. – 304 с.",
  "Дарвешов И. Ареал лингвистика: Жанубий-ғарбий Наманган шеваларининг фонетик-фонологик хусусиятлари. – Тошкент: Наврўз, 2019. – 110 б.",
  "Мирзаев М.М. Ўзбек тилининг Бухоро группа шевалари. – Тошкент: Фан, 1969.",
  "Olloyorov Q. Areal lingvistika fanini o'qitish asoslari. – Toshkent: Adabiyot uchqunlari, 2020. – 63 b.",
];
const axborot = [
  "https://www.ziyonet.uz",
  "https://www.researchgate.net",
  "https://unibook.upjs.sk",
  "https://bigenc.ru",
  "https://studfile.net",
];

// ===================== SAHIFALAR =====================
// --- 1-sahifa: titul ---
const tasdiq = new Table({
  width: { size: W, type: WidthType.DXA }, columnWidths: [4677, 4677],
  borders: { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE },
  rows: [row([
    cell("", { w: 4677, brd: noBorders }),
    cell([
      p("\u201CTASDIQLAYMAN\u201D", { bold: true, align: C, after: 120 }),
      p("Filologiya va san'at fakulteti dekani", { bold: true, align: C, after: 120 }),
      p("_________________D.Q.G'ayipov", { align: C, after: 120 }),
      p("2026-yil __-_________", { align: C }),
    ], { w: 4677, brd: noBorders }),
  ])],
});
const titul = [
  p("O'ZBEKISTON RESPUBLIKASI", { bold: true, align: C }),
  p("OLIY TA'LIM, FAN VA INNOVATSIYALAR VAZIRLIGI", { bold: true, align: C, after: 360 }),
  p("ABU RAYHON BERUNIY NOMIDAGI", { bold: true, align: C, size: 24 }),
  p("URGANCH DAVLAT UNIVERSITETI", { bold: true, align: C, size: 24, after: 480 }),
  tasdiq,
  p("AREAL LINGVISTIKA", { bold: true, align: C, before: 1800, after: 240 }),
  p("FANINING O'QUV DASTURI", { bold: true, align: C }),
  p("(Magistratura ta'limi uchun, kunduzgi ta'lim shakli)", { align: C, after: 2000 }),
  p("**Bilim sohasi:** 200 000 – San'at va gumanitar fanlar", { after: 160 }),
  p("**Ta'lim sohasi:** 230 000 – Tillar", { after: 160 }),
  p("**Magistratura mutaxassisligi:** 70230103 – Folklorshunoslik va dialektologiya"),
  p("Urganch – 2026", { bold: true, align: C, before: 3000 }),
  new Paragraph({ children: [new PageBreak()] }),
];

// --- 2-sahifa ---
const ind = { firstLine: 709 };
const ikkinchi = [
  p("Mazkur o'quv dastur Abu Rayhon Beruniy nomidagi Urganch davlat universiteti Kengashining 2026-yil ___-__________ dagi ____-sonli bayoni bilan ma'qullangan.", { align: J, indent: ind, after: 360 }),
  p("Mazkur o'quv dastur Abu Rayhon Beruniy nomidagi Urganch davlat universitetining O'zbek tilshunosligi kafedrasi tomonidan taqdim etilgan (kafedraning 2026-yil ___-_______dagi ___-sonli yig'ilish bayoni).", { align: J, indent: ind, after: 720 }),
  p("Tuzuvchi:", { bold: true, indent: ind, after: 240 }),
  p("Sh.Alimova – f.f.f.d. (PhD), prof. v.b., Abu Rayhon Beruniy nomidagi Urganch davlat universitetining O'zbek tilshunosligi kafedrasi dotsenti", { align: J, indent: ind, after: 480, line: 360 }),
  p("Taqrizchilar:", { bold: true, indent: ind, after: 240 }),
  p("Z.Do'simov – UrDU \u201CO'zbek tilshunosligi\u201D kafedrasi professori, f.f.d.", { align: J, indent: ind, after: 120, line: 360 }),
  p("R.Xudayberganov – Urganch innovatsion universiteti Jismoniy va yuridik shaxslarning murojaatlari, nazorat va monitoring bo'limi boshlig'i, filologiya fanlari nomzodi, dotsent.", { align: J, indent: ind, line: 360 }),
  new Paragraph({ children: [new PageBreak()] }),
];

// --- 1. Fan ma'lumotlari (9 ustunli to'r) ---
const cw = [1560, 950, 950, 950, 850, 850, 900, 1100, 1244]; // = 9354
const sp = (a, b) => cw.slice(a, b + 1).reduce((s, x) => s + x, 0);
const hd = (t, v, a, b) => cell([p(t, { bold: true, align: C, size: 22 }), p(v, { align: C, size: 22 })], { w: sp(a, b), span: b - a + 1, shade: GRAY });
const h = (t, i, o = {}) => cell(t, { w: cw[i], bold: true, align: C, size: 18, ...o });
const v = (t, i, o = {}) => cell(t, { w: cw[i], align: C, size: i === 0 ? 20 : 22, ...o });
const cont = (i) => cell("", { w: cw[i], vMerge: "continue" });
const t1 = table(cw, [
  row([cell("1.", { w: sp(0, 1), span: 2, bold: true, align: C }), cell("Fan ma'lumotlari", { w: sp(2, 8), span: 7, bold: true, align: C })]),
  row([hd("Fan/modul kodi", "AL1209", 0, 1), hd("O'quv yili", "2026-2027", 2, 3), hd("Kursi", "1", 4, 6), hd("Ta'lim shakli", "kunduzgi", 7, 8)]),
  row([hd("Fan/modul turi", "Majburiy", 0, 1), hd("Ta'lim tili", "O'zbek", 2, 3), hd("O'quv rejadagi tartib raqami", "70230103 – 1.04", 4, 6), hd("Haftadagi dars soatlari", "4", 7, 8)]),
  row([
    cell([p("Fanning nomi", { bold: true, align: C, size: 22 }), p(FAN, { align: C, size: 22 })], { w: cw[0], vMerge: "restart" }),
    h("Semestr", 1, { vMerge: "restart" }), h("ECTS - Kreditlar", 2, { vMerge: "restart" }),
    h("Jami yuklama (soat)", 3, { vMerge: "restart" }),
    cell("Auditoriya mashg'ulotlari (soat)", { w: sp(4, 6), span: 3, bold: true, align: C, size: 20 }),
    h("Mustaqil ta'lim (soat)", 7, { vMerge: "restart" }), h("Kurs ishi", 8, { vMerge: "restart" }),
  ]),
  row([cont(0), cont(1), cont(2), cont(3), h("Ma'ruza", 4), h("Amaliy", 5), h("Seminar", 6), cont(7), cont(8)]),
  row(["Areal lingvistika I", "1", "4", "120", "30", "30", "-", "60", "-"].map((t, i) => v(t, i))),
  row(["Areal lingvistika II", "2", "5", "150", "30", "30", "-", "90", "-"].map((t, i) => v(t, i))),
  row(["Jami", "", "9", "270", "60", "60", "-", "150", "-"].map((t, i) => v(t, i, { bold: true }))),
]);

// --- 2-4 ---
const nw = [700, W - 700];
const t2 = table(nw, [
  row([cell("2.", { w: nw[0], bold: true, align: C }), cell("Fan mazmuni", { w: nw[1], bold: true })]),
  row([cell(fanMazmuni.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 } })), { w: W, span: 2 })]),
]);
const t3 = table(nw, [
  row([cell("3.", { w: nw[0], bold: true, align: C }), cell("Fanni o'zlashtirish uchun zarur boshlang'ich bilimlar", { w: nw[1], bold: true })]),
  ...boshlangich.map((t, i) => row([cell(`${i + 1}.`, { w: nw[0], align: C }), cell(t, { w: nw[1] })])),
]);
const tw = [800, W - 800];
let tn = 0;
const tnRow = (t) => row([cell(`TN${++tn}`, { w: tw[0], bold: true, align: C }), cell(t, { w: tw[1], align: J })]);
const t4 = table(tw, [
  row([cell("4.", { w: tw[0], bold: true, align: C }), cell("Ta'lim natijalari (TN)", { w: tw[1], bold: true })]),
  row([cell("", { w: tw[0] }), cell("Kasbiy kompetensiyalar:", { w: tw[1], bold: true, italics: true })]),
  ...tnKasbiy.map(tnRow),
  row([cell("", { w: tw[0] }), cell("Ko'nikmalar:", { w: tw[1], bold: true, italics: true })]),
  ...tnKonikma.map(tnRow),
]);

// --- 5. Fan mazmuni va mashg'ulotlar shakli ---
const sw = [800, W - 800 - 750, 750];
const sRow = (k, t, hrs = 2) => row([cell(k, { w: sw[0], bold: true, align: C }), cell(t, { w: sw[1], align: J }), cell(String(hrs), { w: sw[2], align: C })]);
const semRow = (t) => row([cell("", { w: sw[0] }), cell(t, { w: sw[1], italics: true, align: C }), cell("", { w: sw[2] })]);
const headRow = (t, hrs) => row([cell("", { w: sw[0] }), cell(t, { w: sw[1], bold: true, align: C }), cell(String(hrs), { w: sw[2], bold: true, align: C })]);
const t5 = table(sw, [
  row([cell("5.", { w: sw[0], bold: true, align: C }), cell("Fan mazmuni va mashg'ulotlar shakli:", { w: sw[1], bold: true }), cell("Soat", { w: sw[2], bold: true, align: C })], { tableHeader: true }),
  headRow("Ma'ruza (M)", 60),
  semRow("1-semestr"), ...maruza1.map((t, i) => sRow(`M${i + 1}`, t)),
  semRow("2-semestr"), ...maruza2.map((t, i) => sRow(`M${i + 1}`, t)),
  headRow("Amaliy mashg'ulot (A)", 60),
  semRow("1-semestr"), ...amaliy1.map(([t, x], i) => sRow(`A${i + 1}`, t, x)),
  semRow("2-semestr"), ...amaliy2.map(([t, x], i) => sRow(`A${i + 1}`, t, x)),
]);

// --- 6. Mustaqil ta'lim ---
const mw = [700, W - 700 - 750, 750];
const mRows = (list) => list.map(([t, x], i) => row([
  cell(`${i + 1}.`, { w: mw[0], align: C, size: 22 }), cell(t, { w: mw[1], align: J, size: 22 }), cell(String(x), { w: mw[2], align: C, size: 22 }),
]));
const mSem = (t, x) => row([cell("", { w: mw[0] }), cell(t, { w: mw[1], italics: true, bold: true, align: C, size: 22 }), cell(String(x), { w: mw[2], bold: true, align: C, size: 22 })]);
const t6 = table(mw, [
  row([cell("6.", { w: mw[0], bold: true, align: C }), cell("Mustaqil ta'lim topshiriqlari", { w: mw[1], bold: true }), cell("150", { w: mw[2], bold: true, align: C })], { tableHeader: true }),
  mSem("1-semestr", 60), ...mRows(mustaqil1),
  mSem("2-semestr", 90), ...mRows(mustaqil2),
]);

// --- 7, 8 ---
const t7 = table(nw, [
  row([cell("7.", { w: nw[0], bold: true, align: C, keepNext: true }), cell("Ta'lim texnologiyalari va metodlari:", { w: nw[1], bold: true, keepNext: true })]),
  row([cell("", { w: nw[0] }), cell(texnologiyalar.map((t) => bullet(t)), { w: nw[1] })]),
  row([cell("8.", { w: nw[0], bold: true, align: C, keepNext: true }), cell("Talabalar tomonidan kreditlarni olish uchun talablar", { w: nw[1], bold: true, keepNext: true })]),
  row([cell("", { w: nw[0] }), cell(kreditTalab.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 }, line: 300 })), { w: nw[1] })], { cantSplit: false }),
]);

// --- 9. Baholash ---
const t9 = table(nw, [
  row([cell("9.", { w: nw[0], bold: true, align: C, keepNext: true }), cell("Talabalar bilimini baholash mezoni", { w: nw[1], bold: true, keepNext: true })]),
  ...baholash.map(([title, items]) => row([cell([
    p(title, { size: 22, bold: true, keepNext: true }),
    ...items.map((t) => bullet(t, { sym: "\u27A2", size: 22, align: J })),
  ], { w: W, span: 2 })], { cantSplit: false })),
  row([cell([
    p("Nazoratlarni amalga oshirish tartibi", { size: 22, bold: true, align: C, after: 60, keepNext: true }),
    ...nazorat.map(([t]) => p(t, { size: 22, align: J, indent: { firstLine: 567 }, after: 40 })),
  ], { w: W, span: 2 })], { cantSplit: false }),
  row([cell([
    p("Yakuniy nazorat test topshiriqlaridan namuna", { size: 22, bold: true, align: C, after: 60, keepNext: true }),
    ...testNamuna.flatMap(([q, opts]) => [
      p(q, { size: 22, bold: true, indent: { firstLine: 567 }, keepNext: true }),
      ...opts.map((o) => p(o, { size: 22, align: J, indent: { left: 567 } })),
    ]),
  ], { w: W, span: 2 })], { cantSplit: false }),
]);

// --- 10. Adabiyotlar ---
const aw = [700, W - 700];
const subHead = (t) => row([cell(t, { w: W, span: 2, bold: true, align: C })]);
const litRows = (list) => list.map((t, i) => row([cell(`${i + 1}.`, { w: aw[0], align: C }), cell(t, { w: aw[1], align: J })]));
const t10 = table(aw, [
  row([cell("10. Foydalanilgan adabiyotlar", { w: W, span: 2, bold: true, keepNext: true })]),
  subHead("Asosiy adabiyotlar"), ...litRows(asosiy),
  subHead("Qo'shimcha adabiyotlar"), ...litRows(qoshimcha),
  subHead("Axborot manbalari"), ...litRows(axborot),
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
    children: [
      ...titul, ...ikkinchi,
      t1, gap(), t2, gap(), t3, gap(), t4, gap(), t5, gap(), t6, gap(), t7, gap(), t9, gap(), t10,
    ],
  }],
});

const out = process.argv[2] || "Areal_lingvistika_oquv_dastur_UrDU.docx";
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("OK", out); });
