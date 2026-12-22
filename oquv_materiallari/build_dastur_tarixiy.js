// "Tarixiy dialektologiya" fanining o'quv dasturi – UrDU namunasi shaklida,
// mazmuni ToshDO'TAU magistratura fan dasturi asosida.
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
const FAN = "Tarixiy dialektologiya";
const fanMazmuni = [
  "**Fanni o'qitishdan maqsad** – magistrant-talabalarga o'zbek shevalarining tarixiy ildizlari, o'zbek tilining shakllanishi va uning tarixiy taraqqiyotida shevalarning tutgan o'rni, til tarixi manbalarida, jumladan, yozma yodgorliklarda, xalq kitoblari, folklor asarlarida shevaga xos xususiyatlarning aks etish holatlarini o'rganish, tahlil qilish va ilmiy xulosa chiqarish salohiyatini shakllantirishdan iborat.",
  "**Fanni o'qitishning vazifasi** tarixiy dialektologiyaning asosiy tushunchalari, ilmiy-nazariy masalalari haqidagi bilimlarni shakllantirish, turli davrlarda yaratilgan yozma manbalar tilida dialektal xususiyatlarning aks etishi holatlari, uning tahlili bo'yicha bilimlarga o'rgatish hamda shu yo'nalishda yetuk mutaxassislarni yetishtirishni nazarda tutadi.",
];
const boshlangich = ["O'zbek dialektologiyasi", "Hozirgi o'zbek adabiy tili", "O'zbek tili tarixi", "Tilshunoslik asoslari"];
const tnGuruh = [
  ["Tasavvur:", [
    "Qadimgi turkiy til, eski turkiy til va eski o'zbek tili yozma manbalarining dialektal asoslari haqida tasavvurga ega bo'lishi kerak;",
    "O'zbek tili tarkibidagi qarluq, qipchoq, o'g'uz lahjalarining turli tarixiy davrlardagi o'ziga xos xususiyatlari, ularning taraqqiyoti haqida tasavvurga ega bo'lishi kerak;",
    "O'zbek shevalarining fonetik tizimi, grammatik qurilishi, leksik tarkibidagi o'zgarishlarni tahlil qilish yuzasidan aniq tasavvurga ega bo'lishi kerak.",
  ]],
  ["Kasbiy kompetensiyalar:", [
    "O'zbek shevalarini qiyosiy-tarixiy usul asosida o'rganish, qardosh turkiy tillarga xos bo'lgan ayrim leksik-grammatik va fonetik jihatdan umumiylik va o'ziga xosliklarni o'rganishning ahamiyatini bilishi kerak;",
    "\u201CDevonu lug'otit turk\u201D asarining dialektologik manba sifatida o'zbek shevalarining o'rganilishida tutgan o'rnini bilishi lozim;",
    "XI–XIV asrlarda yaratilgan manbalar tilidagi dialektal xususiyatlar, tayanch dialekt muammolarini bilishi kerak;",
    "Alisher Navoiy, Z.M. Bobur, M. Solih, A. Bahodirxon kabi ijodkorlar asarlari tilining dialektal xususiyatlari, ularning hozirgi shevalarga munosabatini bilishi lozim;",
    "XIX asr oxiri va XX asr boshlaridagi o'zbek shevalari xususiyatlari, XX asrning 20-yillarida yaratilgan manbalarda sheva unsurlari va o'zbek shevalarining yangi davrdagi taraqqiyoti to'g'risida bilimlarga ega bo'lishi lozim.",
  ]],
  ["Ko'nikmalar:", [
    "O'zbek shevalarining tarixiy ildizlari, o'zbek tilining shakllanishi va uning tarixiy taraqqiyotida shevalarning tutgan o'rniga baho bera oladi;",
    "Til tarixi manbalarida, jumladan, yozma yodgorliklarda, xalq kitoblari, folklor asarlarida shevaga xos xususiyatlarni belgilay oladi, qadimgi turkiy til, eski turkiy til va eski o'zbek tili yozma manbalarining dialektal asoslarini ajrata biladi;",
    "O'zbek adabiy tilining rivojida qarluq, qipchoq, o'g'uz lahjalariga xos til faktlarini aniqlash, ularning o'ziga xos fonetik, morfologik, leksik xususiyatlarini tahlil qilish, xulosa chiqarish tajribalari asosida olgan nazariy bilimlarini amalda qo'llash ko'nikmalariga ega bo'ladi.",
  ]],
];
const maruza = [
  "O'zbek tili tarixiy dialektologiyasining predmeti, maqsadi va vazifalari.",
  "O'zbek tili tarixiy dialektologiyasining asosiy manbalari.",
  "O'zbek tilining turkiy tillar o'rtasida tutgan o'rni.",
  "O'zbek xalqi urug' va qabilalarining qisqacha tarixi.",
  "O'zbek tili dialektal fonetikasining tarixiy taraqqiyoti.",
  "O'zbek tili dialektal morfologiyasining tarixiy taraqqiyoti.",
  "O'zbek tili dialektal leksikasining tarixiy taraqqiyoti.",
  "Qadimgi turkiy matnlarning dialektal asoslari.",
  "XI–XIV asr adabiy tilidagi dialektal xususiyatlar.",
  "XV asr adabiy tilining dialektal asoslari.",
  "XVI–XVII asrlar manbalari tilining dialektal asoslari.",
  "XVII–XIX asrlar manbalari tilining dialektal asoslari.",
  "XIX asr oxiri va XX asr boshlaridagi o'zbek shevalari xususiyatlari.",
  "XX asrning 20-yillarida yaratilgan manbalarda sheva unsurlari.",
  "O'zbek shevalarining yangi davrdagi taraqqiyoti.",
];
const amaliy = [
  "O'zbek shevalarining tarixiy ildizlari.",
  "Qadimgi turkiy matnlarning dialektal xususiyatlari.",
  "O'zbek shevalarida unlilar taraqqiyoti, ular bilan bog'liq fonetik o'zgarishlar.",
  "Unlilar uyg'unligining tarixiy manbalarda aks etishi, ularning shevalarga munosabati.",
  "Undoshlar bilan bog'liq fonetik o'zgarishlar.",
  "O'zbek shevalarida otning ko'plik va egalik shakllari taraqqiyoti.",
  "O'zbek shevalarida kelishik shakllari taraqqiyoti.",
  "O'zbek shevalarida fe'lga xos grammatik shakllar taraqqiyoti.",
  "O'zbek tili dialektal leksikasining adabiy til rivojidagi o'rni.",
  "\u201CDevonu lug'otit turk\u201D asari – dialektologik manba.",
  "\u201CQutadg'u bilig\u201D, \u201CHibatul haqoyiq\u201D asarlarining til xususiyatlari va o'zbek shevalari.",
  "XI–XIV asr adabiy tilidagi dialektal xususiyatlarni tahlil qilish.",
  "Navoiy asarlari tilida dialektal xususiyatlar tahlili.",
  "XVII–XIX asrlarda yaratilgan asarlar tilida dialektal xususiyatlar tahlili.",
  "XIX asrning II yarmi va XX asr boshlarida yaratilgan asarlar tilida dialektal xususiyatlarni tahlil qilish.",
];
const mustaqil = [
  "O'zbek shevalari va turkiy lahjalar munosabatini mavjud adabiyotlar va Internet manbalari asosida o'rganish, ilmiy tahlil qilish.",
  "O'zbek shevalarining tarixiy taraqqiyotini ilmiy adabiyotlar asosida o'rganish va slaydlar tayyorlash.",
  "O'zbek tili dialektal fonetikasining tarixiy taraqqiyotini aniq bitta asar misolida tahlil qilish va xulosalarni taqdimot shaklida topshirish.",
  "Hozirgi o'zbek shevalari fonetik tizimining qadimgi turkiy tilga munosabati tahlili bo'yicha taqdimot tayyorlash.",
  "O'zbek tili dialektal morfologiyasining tarixiy taraqqiyotini ilmiy adabiyotlarga tayanib o'rganish. Mavzuga doir maqola yozish.",
  "O'zbek shevalari leksikasida lakunalar lug'atini tuzish.",
  "Tarixiy badiiy asarlarda dialektizmlarni tahlil qilish va lug'at tayyorlash.",
  "\u201CDevonu lug'otit turk\u201D asarida qaysi lahjalar tili o'rganilganligi va ularning bugungi o'zbek shevalariga munosabati.",
  "\u201CQutadg'u bilig\u201D tili va o'zbek shevalari munosabati, lug'at tayyorlash.",
  "\u201CHibatul haqoyiq\u201D asarining ayrim til xususiyatlari va o'zbek shevalari to'g'risida taqdimot tayyorlash.",
  "Nosiruddin Rabg'uziyning \u201CQissasi Rabg'uziy\u201D asarini o'qish, dialektal xususiyatlarini belgilash, hozirgi shevalarga munosabatini aniqlash.",
  "Alisher Navoiy asarlari tilida dialektal so'zlar va dialektal unsurlar, ularning bugungi shevalarga munosabati masalasi tahlili.",
  "Z.M. Bobur asarlari leksikasida qipchoq elementlari tahlili. Maqola tayyorlash.",
  "XX asrning 20-yillarida yaratilgan manbalarda sheva unsurlari, jadidlar faoliyatida tayanch dialekt masalasi to'g'risida ma'ruza tayyorlash.",
  "O'zbek shevalarining qadimgi, eski o'zbek va hozirgi davrdagi taraqqiyoti to'g'risida tahlil.",
].map((t) => [t, 6]);
const check = (name, got, want) => { if (got !== want) throw new Error(`${name}: ${got} != ${want}`); };
check("M", maruza.length * 2, 30); check("A", amaliy.length * 2, 30); check("MT", mustaqil.length * 6, 90);

const texnologiyalar = [
  "ma'ruza;", "amaliy ishlarni bajarish va xulosalash;", "\u201CAqliy hujum\u201D;", "muammoli vaziyat;",
  "blits so'rov;", "guruhlarda ishlash;", "taqdimot qilish;", "jamoa bilan ishlash va himoya qiluvchi loyihalar.",
];
const kreditTalab = [
  "O'zbekiston Respublikasi Vazirlar Mahkamasining 2020-yil 31-dekabrdagi 824-sonli qarori bilan tasdiqlangan \u201COTMlarda o'quv jarayoniga kredit-modul tizimini joriy etish tartibi to'g'risida Nizom\u201Dning 15- va 30-bandlariga asosan **\u201CTarixiy dialektologiya\u201D** fanidan 1-semestrda 150 soat o'quv yuklamasini o'zlashtirgan, o'quv dasturida belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga belgilangan **5 kredit** beriladi.",
  "Talaba belgilangan ta'lim olish natijalariga erisha olmagan taqdirda kreditlar berilmaydi.",
];
const baholash = [
  ["a) 5 baho olish uchun magistrant-talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "o'zbek tilining rivojida shevalarning tarixiy taraqqiyoti, ularning o'ziga xos xususiyatlari, yozma manbalarda aks etish holatlari haqida mustaqil mushohada yurita olsa;",
    "xulosa va qaror qabul qila olsa, ijodiy fikrlay olsa;",
    "tarixiy dialektologiyaning mohiyatini tushunsa hamda fan bo'yicha to'liq tasavvurga ega bo'lsa.",
  ]],
  ["b) 4 baho olish uchun magistrant-talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "o'zbek shevalarining tarixiy taraqqiyoti haqida mustaqil mushohada yurita olsa;",
    "olgan bilimini amalda qo'llay olsa;",
    "fanning mohiyatini tushunsa, bilsa, ifodalay olsa, aytib bera olsa hamda fan bo'yicha tasavvurga ega bo'lsa.",
  ]],
  ["d) 3 baho olish uchun magistrant-talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "o'zbek shevalarining tarixiy taraqqiyoti haqida olgan bilimini amalda qo'llay olsa;",
    "fanning mohiyatini tushunsa, ifodalay olsa, lekin bayonida xato va chalkashliklarga yo'l qo'ysa;",
    "fan bo'yicha umumiy tasavvurga ega bo'lsa.",
  ]],
  ["e) Quyidagi hollarda magistrant-talabaning bilim darajasi qoniqarsiz 2 baho bilan baholanadi:", [
    "fan dasturini o'zlashtirmagan bo'lsa;",
    "tarixiy dialektologiya fanining mohiyatini tushunmasa;",
    "fan bo'yicha tasavvurga ega bo'lmasa.",
  ]],
];
const nazorat = [
  "**Oraliq nazorat:** o'tilgan mavzular asosida og'zaki shaklda 2 marta o'tkaziladi. Oraliq nazorat uchun o'tilgan ma'ruza, amaliy hamda mustaqil ta'lim mavzulari asosida bilet savollari tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir bilet 2 ta nazariy savol va 1 ta amaliy topshiriqdan iborat bo'ladi. 2 ta nazariy savolga 1,5 balldan, amaliy topshiriq uchun 2 ball beriladi.",
  "Magistrant-talabani oraliq nazorat turi bo'yicha baholashda uning o'quv mashg'ulotlari davomida olgan baholari hamda mustaqil ta'lim topshiriqlarining bajarilishi ham inobatga olinadi. Oraliq nazorat uchun har bir magistrantga 8–10 daqiqa ajratiladi.",
  "**Yakuniy nazorat:** semestr davomida o'tilgan mavzular bo'yicha og'zaki shaklda o'tkaziladi. Yakuniy nazorat uchun o'tilgan ma'ruza, amaliy hamda mustaqil ta'lim mavzulari asosida bilet savollari tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir bilet 2 ta nazariy savol va 1 ta amaliy topshiriq (transkripsiyada o'qish, transkripsiyada yozish, transliteratsiya qilish, tahlil qilish)dan iborat. Tayyorgarlik ko'rish uchun 10 daqiqa beriladi. 2 ta nazariy savolga 30 balldan 60 ball, amaliy topshiriqqa 30 ball beriladi. Savollarni aniqlashtirish uchun talabalarga qo'shimcha savollar beriladi. Yakuniy nazorat uchun har bir magistrantga 10–12 daqiqa ajratiladi.",
];
// [sarlavha, [[variant, [savollar], [matn satrlari], manba]]]
const namunalar = [
  ["Oraliq nazorat biletlaridan namuna", [
    ["1-variant", [
      "b < m mosligi, uning til tarixi manbalari va o'zbek shevalarida aks etishi.",
      "O'zbek shevalarida fe'lning vazifadosh shakllari taraqqiyoti.",
      "Matndagi dialektal xususiyatlarni fonetik, leksik, grammatik jihatdan tahlil qiling.",
    ], ["Sajdïn čïxtï beš atlïq, be:šäläsi bir zatlïq.", "Bir zatlïyïŋ i:čindä meniŋ ja:rïm sïmbatlïq."], "(Qarnoq)"],
    ["2-variant", [
      "M. Koshg'ariyning \u201CDevon\u201Dida keltirilgan dialektlarga xos fonetik xususiyatlar.",
      "Lablangan unli tovushlarda tarixiy o'zgarishlar.",
      "Matndagi dialektal xususiyatlarni fonetik, leksik, grammatik jihatdan tahlil qiling.",
    ], ["Xušta:r ja:rïmïŋ ö:jini,", "Heš körsätmäjdi bo:jïnï,", "Xuš kelär maŋa o:jïnï,", "Qačan qïlamïs to:jïnï?"], ""],
  ]],
  ["Yakuniy nazorat biletlaridan namuna", [
    ["1-variant", [
      "O'zbek xalqi va tilining tarixiy ildizlari.",
      "O'zbek tili tarixiy dialektologiyasining predmeti, manbalari, o'rganilishi.",
      "Berilgan matnning dialektal xususiyatlarini tahlil qiling va an'anaviy transkripsiyaga transliteratsiya qiling.",
    ], ["Mäni män istägän kiši öz suhbätigä arǯumand etmäs,", "Meni istär kišiniŋ suhbätin köŋlüm pisänd etmäs."], "(Navoiy)"],
    ["2-variant", [
      "b < m mosligi, uning til tarixi manbalari va o'zbek shevalarida aks etishi.",
      "XIX asr oxiri va XX asr boshlaridagi o'zbek shevalari xususiyatlari.",
      "Berilgan matnning dialektal xususiyatlarini tahlil qiling va an'anaviy transkripsiyaga transliteratsiya qiling.",
    ], ["Buxaranïŋ ajlanasï misli kül,", "Jeylaj-jeylaj jaqalarïm boldï höl,", "Pärzäntlikniŋ üjin körsäŋ mislï gül,", "Pärzäntsizniŋ üjin körsäŋ mislï čöl."], "(Prof. Ye.D. Polivanov)"],
  ]],
];

const asosiy = [
  "Abdurahmonov G'., Shukurov Sh., Mahmudov Q. O'zbek tilining tarixiy grammatikasi: darslik. – Toshkent: O'zbekiston faylasuflari milliy jamiyati, 2008.",
  "Abdushukurov B. O'zbek tili tarixi: darslik. – Toshkent: Nodirabegim, 2021.",
  "Ashirboyev S. O'zbek dialektologiyasi: darslik. – Toshkent: Nodirabegim, 2021. – 176 b.",
];
const qoshimcha = [
  "Абдуллаев Ф. Ўзбек тилининг ўғуз лаҳжаси. – Тошкент: Фан, 1978. – 144 б.",
  "Абдураҳмонов Ғ. Қадимги туркий тил: дарслик. – Тошкент: Ўқитувчи, 1982. – 166 б.",
  "Аширбоев С. Ўзбек тили грамматик қурилишининг ўрганилиш тарихидан. – Тошкент: Nodirabegim, 2020. – 126 б.",
  "Дадабоев Ҳ., Ҳамидов З., Холмонова З. Ўзбек адабий тили лексикаси тарихи. – Тошкент: Фан, 2007. – 157 б.",
  "Дониёров Х. Ўзбек халқининг шажара ва шевалари. – Тошкент: Фан, 1968. – 99 б.",
  "Дониёров Х. Эски ўзбек адабий тили ва қипчоқ диалектлари: маърузалар матни. – Тошкент, 1976. – 140 б.",
  "Enazarov T. Dialektologiya metodologiyasi: qo'llanma. – Toshkent: Innovatsiya-Ziyo, 2020. – 152 b.",
  "Маҳмудов Қ. Ўзбек тилининг тарихий фонетикаси: қўлланма. – Тошкент: Ижод, 2006.",
  "Неъматов Ҳ. Ўзбек тили тарихий фонетикаси: қўлланма. – Тошкент: Фан, 1992. – 281 б.",
  "Решетов В.В. Основы фонетики и грамматики узбекского языка: учебник. – Ташкент: Учитель, 1965. – 244 с.",
  "Содиқов Қ. Эски ўзбек ёзма адабий тили: қўлланма. – Тошкент: Академнашр, 2020. – 592 б.",
  "Содиқов Қ. Туркий ёзма ёдгорликлар тили: Адабий тилнинг юзага келиши ва тикланиши: қўлланма. – Тошкент: ТДШИ, 2009. – 208 б.",
  "Sodiqov Q. Turkiy til tarixi: qo'llanma. – Toshkent: TDSHI, 2009. – 369 b.",
  "Турсунов У., Ўринбоев Б., Алиев А. Ўзбек адабий тили тарихи: дарслик. – Тошкент: Ўқитувчи, 1995.",
  "Xolmonova Z., Nasriyeva D. O'zbek shevalaridagi lakunar birliklar lug'ati.",
  "Тўйчибоев Б. Ўзбек тилининг тараққиёт босқичлари: қўлланма. – Тошкент: Ўқитувчи, 1996.",
  "Ўзбек халқ шевалари морфологияси. – Тошкент: Фан, 1984. – 281 б.",
  "Мирзаев М.М. Ўзбек тилининг Бухоро группа шевалари. – Тошкент: Фан, 1969. – 155 б.",
  "Ўзбек халқ шевалари луғати. – Тошкент: Фан, 1984. – 281 б.",
  "Шаабдурахманов Ш. Карлукское наречие узбекского языка. – Ташкент: Фан, 1983. – 193 с.",
  "Шоабдураҳмонов Ш. Ўзбек адабий тили ва ўзбек халқ шевалари. – Тошкент: Фан, 1962. – 392 б.",
  "Шониёзов К. Қарлуқ давлати ва қарлуқлар: илмий-оммабоп асар. – Тошкент: Шарқ, 1999. – 192 б.",
];
const axborot = ["https://www.ziyonet.uz", "https://www.natlib.uz", "http://nodir.natlib.uz", "https://www.researchgate.net"];

// ===================== SAHIFALAR =====================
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
  p("TARIXIY DIALEKTOLOGIYA", { bold: true, align: C, before: 1800, after: 240 }),
  p("FANINING O'QUV DASTURI", { bold: true, align: C }),
  p("(Magistratura ta'limi uchun, kunduzgi ta'lim shakli)", { align: C, after: 2000 }),
  p("**Bilim sohasi:** 200 000 – San'at va gumanitar fanlar", { after: 160 }),
  p("**Ta'lim sohasi:** 230 000 – Tillar", { after: 160 }),
  p("**Magistratura mutaxassisligi:** 70230103 – Folklorshunoslik va dialektologiya"),
  p("Urganch – 2026", { bold: true, align: C, before: 3000 }),
  new Paragraph({ children: [new PageBreak()] }),
];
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

// --- 1. Fan ma'lumotlari ---
const cw = [1560, 950, 950, 950, 850, 850, 900, 1100, 1244]; // = 9354
const sp = (a, b) => cw.slice(a, b + 1).reduce((s, x) => s + x, 0);
const hd = (t, v, a, b) => cell([p(t, { bold: true, align: C, size: 22 }), p(v, { align: C, size: 22 })], { w: sp(a, b), span: b - a + 1, shade: GRAY });
const h = (t, i, o = {}) => cell(t, { w: cw[i], bold: true, align: C, size: 18, ...o });
const v = (t, i, o = {}) => cell(t, { w: cw[i], align: C, size: i === 0 ? 20 : 22, ...o });
const cont = (i) => cell("", { w: cw[i], vMerge: "continue" });
const t1 = table(cw, [
  row([cell("1.", { w: sp(0, 1), span: 2, bold: true, align: C }), cell("Fan ma'lumotlari", { w: sp(2, 8), span: 7, bold: true, align: C })]),
  row([hd("Fan/modul kodi", "TD2105", 0, 1), hd("O'quv yili", "2026-2027", 2, 3), hd("Kursi", "1", 4, 6), hd("Ta'lim shakli", "kunduzgi", 7, 8)]),
  row([hd("Fan/modul turi", "Tanlov", 0, 1), hd("Ta'lim tili", "O'zbek", 2, 3), hd("O'quv rejadagi tartib raqami", "70230103 – 2.2", 4, 6), hd("Haftadagi dars soatlari", "4", 7, 8)]),
  row([
    cell([p("Fanning nomi", { bold: true, align: C, size: 22 }), p(FAN, { align: C, size: 20 })], { w: cw[0], vMerge: "restart" }),
    h("Semestr", 1, { vMerge: "restart" }), h("ECTS - Kreditlar", 2, { vMerge: "restart" }),
    h("Jami yuklama (soat)", 3, { vMerge: "restart" }),
    cell("Auditoriya mashg'ulotlari (soat)", { w: sp(4, 6), span: 3, bold: true, align: C, size: 20 }),
    h("Mustaqil ta'lim (soat)", 7, { vMerge: "restart" }), h("Kurs ishi", 8, { vMerge: "restart" }),
  ]),
  row([cont(0), cont(1), cont(2), cont(3), h("Ma'ruza", 4), h("Amaliy", 5), h("Seminar", 6), cont(7), cont(8)]),
  row([FAN, "1", "5", "150", "30", "30", "-", "90", "-"].map((t, i) => v(t, i))),
]);

// --- 2-4 ---
const nw = [700, W - 700];
const hdr = (n, t) => row([cell(n, { w: nw[0], bold: true, align: C, keepNext: true }), cell(t, { w: nw[1], bold: true, keepNext: true })]);
const t2 = table(nw, [
  hdr("2.", "Fan mazmuni"),
  row([cell(fanMazmuni.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 } })), { w: W, span: 2 })], { cantSplit: false }),
]);
const t3 = table(nw, [
  hdr("3.", "Fanni o'zlashtirish uchun zarur boshlang'ich bilimlar"),
  ...boshlangich.map((t, i) => row([cell(`${i + 1}.`, { w: nw[0], align: C }), cell(t, { w: nw[1] })])),
]);
const tw = [800, W - 800];
let tn = 0;
const t4 = table(tw, [
  row([cell("4.", { w: tw[0], bold: true, align: C, keepNext: true }), cell("Ta'lim natijalari (TN)", { w: tw[1], bold: true, keepNext: true })]),
  ...tnGuruh.flatMap(([g, list]) => [
    row([cell("", { w: tw[0], keepNext: true }), cell(g, { w: tw[1], bold: true, italics: true, keepNext: true })]),
    ...list.map((t) => row([cell(`TN${++tn}`, { w: tw[0], bold: true, align: C }), cell(t, { w: tw[1], align: J })])),
  ]),
]);

// --- 5 ---
const sw = [800, W - 800 - 750, 750];
const sRow = (k, t) => row([cell(k, { w: sw[0], bold: true, align: C }), cell(t, { w: sw[1], align: J }), cell("2", { w: sw[2], align: C })]);
const semRow = (t) => row([cell("", { w: sw[0], keepNext: true }), cell(t, { w: sw[1], italics: true, bold: true, align: C, keepNext: true }), cell("", { w: sw[2], keepNext: true })]);
const headRow = (t, hrs) => row([cell("", { w: sw[0], keepNext: true }), cell(t, { w: sw[1], bold: true, align: C, keepNext: true }), cell(String(hrs), { w: sw[2], bold: true, align: C, keepNext: true })]);
const block = (title, k, list) => [headRow(title, 30), ...list.map((t, i) => sRow(`${k}${i + 1}`, t))];
const t5 = table(sw, [
  row([cell("5.", { w: sw[0], bold: true, align: C }), cell("Fan mazmuni va mashg'ulotlar shakli:", { w: sw[1], bold: true }), cell("Soat", { w: sw[2], bold: true, align: C })], { tableHeader: true }),
  semRow("1-semestr"),
  ...block("Ma'ruza (M)", "M", maruza), ...block("Amaliy mashg'ulot (A)", "A", amaliy),
]);

// --- 6 ---
const mw = [700, W - 700 - 750, 750];
const mRows = (list) => list.map(([t, x], i) => row([
  cell(`${i + 1}.`, { w: mw[0], align: C, size: 22 }), cell(t, { w: mw[1], align: J, size: 22 }), cell(String(x), { w: mw[2], align: C, size: 22 }),
]));
const mSem = (t, x) => row([cell("", { w: mw[0], keepNext: true }), cell(t, { w: mw[1], italics: true, bold: true, align: C, size: 22, keepNext: true }), cell(String(x), { w: mw[2], bold: true, align: C, size: 22, keepNext: true })]);
const t6 = table(mw, [
  row([cell("6.", { w: mw[0], bold: true, align: C }), cell("Mustaqil ta'lim topshiriqlari", { w: mw[1], bold: true }), cell("90", { w: mw[2], bold: true, align: C })], { tableHeader: true }),
  mSem("1-semestr", 90), ...mRows(mustaqil),
]);

// --- 7, 8 ---
const t7 = table(nw, [
  hdr("7.", "Ta'lim texnologiyalari va metodlari:"),
  row([cell("", { w: nw[0] }), cell(texnologiyalar.map((t) => bullet(t)), { w: nw[1] })]),
  hdr("8.", "Talabalar tomonidan kreditlarni olish uchun talablar"),
  row([cell("", { w: nw[0] }), cell(kreditTalab.map((t) => p(t, { size: 24, align: J, indent: { firstLine: 567 }, line: 300 })), { w: nw[1] })], { cantSplit: false }),
]);

// --- 9 ---
const t9 = table(nw, [
  hdr("9.", "Talabalar bilimini baholash mezoni"),
  ...baholash.map(([title, items]) => row([cell([
    p(title, { size: 22, bold: true, keepNext: true }),
    ...items.map((t) => bullet(t, { sym: "\u27A2", size: 22, align: J })),
  ], { w: W, span: 2 })], { cantSplit: false })),
  row([cell([
    p("Nazoratlarni amalga oshirish tartibi", { size: 22, bold: true, align: C, after: 60, keepNext: true }),
    ...nazorat.map((t) => p(t, { size: 22, align: J, indent: { firstLine: 567 }, after: 40 })),
  ], { w: W, span: 2 })], { cantSplit: false }),
  ...namunalar.map(([title, vars]) => row([cell([
    p(title, { size: 22, bold: true, align: C, after: 60, keepNext: true }),
    ...vars.flatMap(([name, qs, lines, src]) => [
      p(name, { size: 22, bold: true, align: C, before: 80, keepNext: true }),
      ...qs.map((q, i) => p(`${i + 1}. ${q}`, { size: 22, align: J, indent: { firstLine: 567 }, keepNext: true })),
      ...lines.map((l) => p(l, { size: 22, italics: true, indent: { left: 1134 }, keepNext: true })),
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
    children: [...titul, ...ikkinchi, t1, gap(), t2, gap(), t3, gap(), t4, gap(), t5, gap(), t6, gap(), t7, gap(), t9, gap(), t10],
  }],
});
const out = process.argv[2] || "Tarixiy_dialektologiya_oquv_dastur_UrDU.docx";
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("OK", out); });
