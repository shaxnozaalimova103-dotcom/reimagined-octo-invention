// "O'zbek shevalari tadqiqotlari tarixi" fanining o'quv dasturi – UrDU namunasi shaklida,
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
const FAN = "O'zbek shevalari tadqiqotlari tarixi";
const fanMazmuni = [
  "**Fanning maqsadi** talabalarni \u201CO'zbek shevalari tadqiqotlari tarixi\u201D fanining zaruriy ma'lumotlari majmuasi (tushunchalar, nazariyalar va ularning isboti, sohaning amaliy masalalarini yechish usullari va boshqalar) bilan tanishtirishdir. Ma'lumki, o'zbek shevashunosligi dastlab turkiy, so'ng o'zbek tilshunosligi negizida shakllandi va uzoq tarixiy yo'lni bosib o'tdi. Buning natijasi o'laroq \u201CO'zbek dialektologiyasi\u201D fani o'z maqomiga ega bo'ldi. Bu tarixni o'zbek dialektologlari bilishi talab qilinadi. \u201CO'zbek shevalari tadqiqotlari tarixi\u201D fani talabalarni shu sohada mantiqiy fikrlashga, ilmiy xulosa chiqarishga, shevalarning o'rganilishidagi murakkab jarayonlarni anglashga tayyorlash maqsadini ko'zlaydi.",
  "**Fanni o'qitishning vazifasi** – talabalarga \u201CO'zbek shevalari tadqiqotlari tarixi\u201D nazariyasi hamda amaliyotiga oid bilimlarni shakllantirish, shevalarning o'rganilish davrlari, bu boradagi munozaralar bilan tanishtirish va olgan nazariy bilimlarini amaliyotda qo'llay olish va shevalarni mustaqil o'rgana olish, sheva xususiyatlarini to'g'ri yozib ola bilish ko'nikmalarini shakllantirishdir.",
];
const boshlangich = [
  "O'zbek dialektologiyasi",
  "Hozirgi o'zbek adabiy tili",
  "O'zbek tili tarixi",
  "Tilshunoslik asoslari",
];
const tnGuruh = [
  ["Tasavvur:", [
    "Dunyo tillari va shevalarining amalda bo'lish qonuniyatlari, shevalarning taqdiri, turkiy tillardagi shevalarning xususiyatlari, ularning adabiy tilda tutgan o'rni, tayanch dialekt, ijtimoiy va mahalliy dialekt munosabati, lahja va til varianti bo'yicha tasavvurga ega bo'lishi lozim.",
  ]],
  ["Kasbiy kompetensiyalar:", [
    "Qadimgi turkiy urug' va qabilalar hamda ular shevalarining o'rganilishi, bunda xorijiy va turkiy til vakillari tadqiqotlarining ilmiy ahamiyati, ularga tanqidiy qarash masalasini bilishi kerak;",
    "\u201CDevonu lug'otit turk\u201D, \u201CAttuhfa\u201D asarlarining dastlabki dialektologik asar ekanligi, XI asr turkiy shevalari tadqiqoti sifatida uning hozirgi shevashunoslikda tutgan o'rnini bilishi lozim;",
    "Qoraxoniylar davrida yaratilgan badiiy yodgorliklarda va XIII–XIV asr adabiy tilida sheva xususiyatlaridan foydalanish tamoyillarini bilishi kerak;",
    "Alisher Navoiy asarlari tilining dialektal xususiyatlari, \u201CMuhokamatul lug'atayn\u201D va undan keyin yaratilgan yodgorliklarning o'zbek shevalarini o'rganishdagi ahamiyatini bilishi lozim;",
    "XIX asrning II yarmida faoliyat olib borgan turkologlar asarlarida o'zbek shevalarining tavsif qilinishi, mahalliy mualliflar asarlarida shevaga bo'lgan munosabatlarni bilishi kerak;",
    "O'tgan asrning 20- va 50-yillari hamda mustaqillik yillari shevashunosligi to'g'risida bilimga ega bo'lishi lozim.",
  ]],
  ["Ko'nikmalar:", [
    "O'zbek shevalarining o'rganilishini davrlashtirish, har bir davrning o'ziga xos xususiyatlarini tavsif qila olish, o'zbek shevalarining tasnif qilinishi tajribalari asosida o'z shevasining, shuningdek, muayyan shevalarning turli tasniflardagi o'rnini belgilay oladi;",
    "O'zbek shevalarida qo'llangan kirill alifbosi asosidagi va amaldagi transkripsiyaning mohiyatini anglaydi va ularning matnda qo'llanishini tahlil qila oladi;",
    "Dialektologlar faoliyatiga baho bera olish ko'nikmasiga ega bo'ladi.",
  ]],
];

const s2 = {
  M: [
    "\u201CO'zbek shevalari tadqiqotlari tarixi\u201D fanining mazmun paradigmasi.",
    "O'zbek shevalari tadqiqotlari tarixini davrlashtirish.",
    "O'zbek shevalarini o'rganishning ilk davri.",
    "\u201CDevonu lug'otit turk\u201D – dastlabki dialektologik asar, uning hozirgi o'zbek shevalariga munosabati.",
    "\u201CDevonu lug'otit turk\u201D va o'zbek shevalari leksikasi.",
    "\u201CAttuhfatuz zakiyatu fil lug'atit turkiya\u201D asari va qipchoq lahjasi shevalari.",
    "O'rta asrlar o'zbek shevalarining o'rganilishi. Alisher Navoiy – o'zbek shevalari tadqiqotchisi.",
    "XV asr o'zbek adabiy tilining tayanch dialektini aniqlash masalasi.",
    "XIX asrning oxiri va XX asrning boshlarida o'zbek shevalarining o'rganilishi.",
    "XX asrning 20- va 30-yillarida o'zbek tili vaziyati va o'zbek shevalarining o'rganilishi.",
    "Ye.D. Polivanovning dialektologik faoliyati.",
    "Ye.D. Polivanovning \u201CO'zbek dialektologiyasi va o'zbek adabiy tili\u201D asari tahlili.",
    "K.K. Yudaxinning dialektologik faoliyati.",
    "G'.O. Yunusning dialektologik faoliyati.",
    "G'.O. Yunusning \u201CO'zbek lahjalarini tasnifda bir tajriba\u201D asari tahlili.",
  ],
  A: [
    "O'zbek dialektologiyasining rivojlanish bosqichlari.",
    "O'zbek shevalarining tasnif qilinishi.",
    "Mahmud Koshg'ariyning \u201CDevonu lug'otit turk\u201D asari leksikasi va hozirgi o'zbek shevalari.",
    "Mahmud Koshg'ariyning \u201CDevonu lug'otit turk\u201D asari va o'zbek shevalari morfologik xususiyatlari.",
    "Mahmud Koshg'ariyning \u201CDevonu lug'otit turk\u201D asari va o'zbek shevalari fonetikasi.",
    "\u201CAttuhfatuz zakiyatu fil lug'atit turkiya\u201D asari va qipchoq shevalari.",
    "Alisher Navoiy asarlari tili va Andijon shevasi.",
    "Alisher Navoiyning \u201CMuhokamatul lug'atayn\u201D asari va 100 fe'l.",
    "XIX asrda o'zbek shevalarining o'rganilishi.",
    "20-yillar vaqtli matbuotida o'zbek shevalari xususiyatlarining munozara qilinishi.",
    "Ye.D. Polivanovning tayanch dialekt talqini.",
    "Ye.D. Polivanov shimoliy o'zbek shevalari to'g'risida.",
    "K.K. Yudaxin yozib olgan dialektal matnlar tahlili.",
    "G'.O. Yunusning \u201CO'zbek tilining tovushlari\u201D maqolasi muhokamasi.",
    "G'.O. Yunus yozib olgan dialektal matnlar tahlili.",
  ],
};
const s3 = {
  M: [
    "XX asrning 50-yillari va undan keyingi davrda o'zbek dialektologiyasining rivojlantirilishi. Dialektologik tadqiqotlar yo'nalishlari.",
    "Qarluq lahjasi shevalarining tadqiq etilishi.",
    "O'g'uz lahjasi shevalari tadqiqotlari.",
    "Qipchoq shevalari tadqiqotlari.",
    "V.V. Reshetovning dialektologik faoliyati.",
    "Sh. Shoabdurahmonovning dialektologik faoliyati.",
    "M. Mirzayev, S. Ibrohimov, X. Doniyorovlarning dialektologik faoliyati.",
    "O'zbek shevalari fonetikasining o'rganilishi.",
    "O'zbek shevalari grammatik qurilishiga bag'ishlangan tadqiqotlar.",
    "O'zbek shevalari leksikasining o'rganilishi.",
    "Badiiy asarlardagi dialektizmlarning o'rganilishi.",
    "O'zbek shevalari lug'atchiligi.",
    "O'zbek shevalarini yozib olishda qo'llanadigan transkripsiya tizimi tarixi. Xalqaro turkologik transkripsiya.",
    "Mustaqillik davrida yaratilgan dialektologik tadqiqotlar tavsifi.",
    "Dialektologik tadqiqotlar metod va metodologiyasi.",
  ],
  A: [
    "Andijon viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Toshkent shahri shevalaridan yozib olingan matnlar tahlili.",
    "Toshkent viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Samarqand viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Jizzax viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Xorazm viloyati va Qoraqalpog'iston Respublikasi shevalaridan yozib olingan matnlar tahlili.",
    "Qashqadaryo viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Namangan viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Farg'ona viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Jizzax, Sirdaryo viloyatlari shevalaridan yozib olingan matnlar tahlili.",
    "Buxoro viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Surxondaryo viloyati shevalaridan yozib olingan matnlar tahlili.",
    "Dialektizm va uning turlari tahlili.",
    "Xorij o'zbek shevalaridan yozib olingan matnlar tahlili (1-qism).",
    "Xorij o'zbek shevalaridan yozib olingan matnlar tahlili (2-qism).",
  ],
  S: [
    "Dunyo amaliyotida dialektologiya fani mazmuni.",
    "O'zbek shevalari atlasi.",
    "Dialekt va koyne.",
    "Idiolekt va til.",
    "Jinslar shevasi.",
    "Lahja va idiom.",
    "Til va sheva munosabati.",
    "Til egasi va sheva egasi.",
    "Lahja va til varianti.",
    "O'zbek shevalaridagi singarmonizmning tabiati va taqdiri.",
    "Folklor dialektologiyasi va lingvofolkloristika.",
    "Mahalliy va ijtimoiy dialekt.",
    "Dialektal lingvomadaniyatshunoslik.",
    "O'zbek shevalari areallari va kontakt lingvistikasi.",
    "Dialektal atlas: muammo va yechimlar.",
  ],
};
const mustaqil2 = [
  "Dialektologiya va til tarixi. O'zbek shevalari o'zbek tili tarixining uzviy davomchisi ekanligini asoslash.",
  "O'zbek shevalari areallari. O'zbek shevalarining O'zbekiston Respublikasida va uning tashqarisida ham tarqalganligini kartalar vositasida o'rganib chiqish.",
  "O'zbek shevalarining an'anaviy va zamonaviy metodlarda o'rganilishini o'z shevasi misolida ko'rsatib bera olish.",
  "O'zbek shevalari morfologik tarkibi va uni morfonologik jihatdan o'rganishni o'z shevasi misolida ko'rsatib bera olish.",
  "Adabiy til, sheva va so'zlashuv tili, ularning nazariy va amaliy o'ziga xosligini adabiyotlardan o'rganib, munozaraga tayyorlash.",
  "O'zbek shevalari fonetik tarkibining o'rganilishi tarixini yoritib berish.",
  "O'zbek shevalari morfologik tarkibining o'rganilishi tarixini yoritib berish.",
  "Qipchoq lahjasi va qipchoq tizimidagi tillar munosabatini qiyoslab o'rganish.",
  "Qarluq lahjasi va uyg'ur tili munosabatini belgilash.",
  "O'g'uz lahjasi va o'g'uz tizimidagi tillar munosabati tarixini yoritib berish.",
  "XIX asrgacha bo'lgan davr badiiy adabiyotidagi dialektizmlarni bir badiiy asar misolida tahlil qilish.",
  "O'tgan asrning 20-yillarida singarmonizmga bo'lgan munosabatlar talqini masalasini munozaraga tayyorlash.",
  "O'tgan asrning 20-yillaridagi til va imlo konferensiyalarida o'zbek shevalari xususiyatlarining munozara qilinishiga tayyorlash.",
  "O'zbek shevalarining G'ozi Olim Yunus tomonidan o'rganilishini tavsif qilish.",
  "O'zbek shevalarining rus olimlari tomonidan o'rganilishini tavsif qilish.",
].map((t) => [t, 6]);
const mustaqil3 = [
  "O'zbek shevalaridagi grammatik son kategoriyasining o'rganilishini tavsif qilish va o'z shevasi misolida uning xususiyatlarini ko'rsatish.",
  "O'zbek shevalarida affikslarning ko'p variantlilik xususiyatlari va o'z shevasi misolida ularning xususiyatini ko'rsatish.",
  "O'zbek shevalarida yakka variantli affikslarning adabiyotlardagi talqinini izohlash.",
  "O'zbek shevalarining murakkab tarkibga ega bo'lishining tub sabablari bo'yicha adabiyotlar materiallarini talqin qilish.",
  "O'zbek shevalarida so'z yasalishining o'rganilishini kafedradagi dissertatsiyalar asosida tahlil qilish.",
  "Shahar shevalari taraqqiyoti va \u201Curban dialekt\u201D masalasi talqinini amalga oshirish.",
  "Shevalarning aralashuvi masalasi bo'yicha referat tayyorlash.",
  "Oraliq shevalar masalasini T. Qudratov tadqiqotlari misolida asoslash.",
  "O'zbek shevalarining xorijdagi tadqiqotlari bo'yicha referat tayyorlash.",
  "Dialektologik tadqiqotlar tajribalarini o'rganish (masalan, turkman shevalari tadqiqotlari misolida).",
  "O'zbek shevalari geteronomiyasi va avtonomiyasini O'zbekiston va Afg'oniston o'zbek shevalari misolida, ularning xususiyatlarini belgilash.",
  "O'zbek va tojik shevalari interferensiyasining Buxoro shevalari misolida o'rganilishini tahlil qilish.",
  "Shevalar taqdiri va uning tadqiq qilinishi (Turkmanistondagi o'zbek shevalarining o'rganilishi misolida).",
  "Kommunikativ dialektologiya to'g'risida referat tayyorlash.",
  "Dialektologik tadqiqotlarda til nazariyasiga oid qarashlarning rivojlantirilishini tahlil qilish.",
].map((t) => [t, 6]);
const check = (name, got, want) => { if (got !== want) throw new Error(`${name}: ${got} != ${want}`); };
for (const [k, s] of [["2", s2], ["3", s3]]) for (const [t, a] of Object.entries(s)) check(`${t}${k}`, a.length * 2, 30);
check("MT2", mustaqil2.length * 6, 90); check("MT3", mustaqil3.length * 6, 90);

const texnologiyalar = [
  "ma'ruza;", "amaliy ishlarni bajarish va xulosalash;", "\u201CFikrlar uyg'oqligi\u201D;", "guruhlarda ishlash;",
  "taqdimot qilish;", "\u201CMagistrant so'z so'raydi\u201D;", "hamkorlik pedagogikasi.",
];
const kreditTalab = [
  "O'zbekiston Respublikasi Vazirlar Mahkamasining 2020-yil 31-dekabrdagi 824-sonli qarori bilan tasdiqlangan \u201COTMlarda o'quv jarayoniga kredit-modul tizimini joriy etish tartibi to'g'risida Nizom\u201Dning 15- va 30-bandlariga asosan **\u201CO'zbek shevalari tadqiqotlari tarixi\u201D** fanidan 2-semestrda 150 soat o'quv yuklamasini o'zlashtirgan, fan dasturi (sillabus)da belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga **5 kredit** beriladi. 3-semestrda 180 soat o'quv yuklamasini o'zlashtirgan, fan dasturi (sillabus)da belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga **6 kredit** beriladi.",
  "Talaba belgilangan ta'lim olish natijalariga erisha olmagan taqdirda kreditlar berilmaydi.",
];
const baholash = [
  ["a) 5 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "o'zbek shevalari tadqiqotlari tarixining davrlarini keng tavsiflay olsa;",
    "shevalarning xususiyatlari va ular haqida fikr bildirishda mustaqil xulosa va qaror qabul qila olsa, ijodiy fikrlay olsa;",
    "dialektolog faoliyatiga to'g'ri baho bera olsa, uning kamchiliklariga munosabat bildira olsa;",
    "har ikkala transkripsiya tamoyillarini tushuntirib bera olsa, transkripsiya haqida olgan bilimini amalda qo'llay olsa;",
    "transkripsiya belgilarini talaffuz qilib bera olsa hamda fan bo'yicha umumiy tasavvurga ega bo'lsa.",
  ]],
  ["b) 4 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "o'zbek shevalari haqida mustaqil fikr yurita olsa;",
    "shevalarning o'rganilishi tarixiga munosabat bildirish qobiliyatiga ega bo'lsa;",
    "transkripsiya haqida olgan bilimini amalda qo'llay bilsa;",
    "fanning mohiyatini tushunsa, bilsa, ifodalay olsa, lekin ba'zan yordamga muhtoj bo'lsa hamda fan bo'yicha tasavvurga ega bo'lsa.",
  ]],
  ["d) 3 baho olish uchun talabaning bilim darajasi quyidagilarga javob berishi lozim:", [
    "shevalar haqida olgan bilimini amalda qiynalib bo'lsa ham qo'llay olsa;",
    "fanning mohiyatini tushunsa, bilsa, ifodalay olsa, lekin ba'zan xatoliklarga yo'l qo'ysa;",
    "fan bo'yicha to'liq tasavvurga ega bo'lmasa.",
  ]],
  ["e) Quyidagi hollarda talabaning bilim darajasi qoniqarsiz 2 baho bilan baholanadi:", [
    "fan dasturini o'zlashtirmagan bo'lsa;",
    "o'zbek dialektologiyasi fanining mohiyatini tushunmasa;",
    "fan bo'yicha tasavvurga ega bo'lmasa.",
  ]],
];
const nazorat = [
  "**Oraliq nazorat:** o'tilgan mavzular asosida yozma shaklda 2 marta o'tkaziladi. Oraliq nazorat yozma shaklda o'tkazilganda o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida savollar (topshiriq) varaqasi tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir varaqa 3 ta nazariy va amaliy topshiriqdan (dialektologik asarlar, ular mazmuni, dialektologlar faoliyati, ular ilgari surgan g'oyalarni tahlil qilish) iborat.",
  "**Vaqt taqsimoti:** yozma javob uchun 30 daqiqa; 2 ta nazariy savolga 1,5 balldan, 1 ta savolga 2 ball beriladi.",
  "**Yakuniy nazorat:** semestr davomida o'tilgan mavzular bo'yicha test shaklida o'tkaziladi. Yakuniy nazorat test shaklida o'tkazilganda o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida savollar (topshiriqlar) varaqasi tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir varaqa nazariy va amaliy masalalar (o'zbek shevalarining o'rganilishi) bo'yicha 45 ta savoldan iborat.",
  "**Vaqt taqsimoti:** tayyorgarlik ko'rish uchun 30 daqiqa beriladi; test olinganida har bir variantda 45 tadan topshiriq, jami 180 savol bo'ladi; har bir savol 2 balldan baholanadi.",
];
const testNamuna = [
  ["1. \u201CDevonu lug'otit turk\u201D asari kim tomonidan o'zbek tiliga tarjima qilingan?", [
    "A. E. Fozilov", "B. M. Qutbiddinov", "C. S. Mutallibov", "D. G'. Abdurahmonov"]],
  ["2. XX asrning 20-yillarida o'zbek shevalarining o'rganilish maqsadi to'g'ri ko'rsatilgan qatorni toping.", [
    "A. O'zbek shevalarini rejali o'rganish maqsadida",
    "B. Adabiy tilning tayanch shevasini aniqlash maqsadida",
    "C. Boshqa turkiy tillardan ko'ra ko'p shevali ekanligini asoslash maqsadida",
    "D. O'zbek tilining dialektal tarkibini belgilash maqsadida"]],
  ["3. Alisher Navoiy davridagi adabiy til qaysi fonetik qonunga amal qilgan?", [
    "A. Faqat palatal singarmonizmga",
    "B. Ham palatal, ham labial singarmonizmga",
    "C. Palatal singarmonizmga, qisman labial singarmonizmga",
    "D. Labial singarmonizmga amal qilinmagan"]],
];
const asosiy = [
  "Ashirboyev S. O'zbek dialektologiyasi: darslik. – Toshkent: Nodirabegim, 2021.",
  "Ashirboyev S. Areal lingvistika: darslik. – Toshkent: Bookmany print, 2023.",
  "Murodova N. O'zbek dialektologiyasi: darslik. – Toshkent: Barkamol fayz media, 2019.",
  "Xidraliyeva Z. O'zbek dialektologiyasi: darslik. – Toshkent: Nodirabegim, 2021.",
  "Xolmonova Z. Tilshunoslik nazariyasi: darslik. – Toshkent: Nodirabegim, 2020.",
];
const qoshimcha = [
  "Abdullayev F. Xorazm shevalari. – Toshkent: Fan, 1960.",
  "Abdullayev F.A. O'zbek tilining o'g'uz lahjasi. – Toshkent: Fan, 1978.",
  "Jo'rayev B. O'zbek adabiy tili va dialektlari. – Toshkent: Fan, 1963.",
  "Begaliyev M.Q. O'zbek tilining Qorabuloq shevasi leksikasi. – Toshkent: Iqtisod-Moliya, 2007.",
  "Ishayev A. O'zbek dialektal leksikografiyasi. – Toshkent: Fan, 1990.",
  "Rajabov N. O'zbek shevashunosligi: o'quv qo'llanma. – Toshkent: O'qituvchi, 1996.",
  "Reshetov V.V., Shoabdurahmonov Sh. O'zbek dialektologiyasi: darslik. – Toshkent: O'qituvchi, 1962; 1978.",
  "Shermatov A. Quyi Qashqadaryo o'zbek shevalari. – Toshkent: Fan, 1972.",
  "Shoabdurahmonov Sh.Sh. O'zbek adabiy tili va o'zbek xalq shevalari. – Toshkent: Fan, 1962.",
  "Shermatov A. Qashqadaryo oblastidagi o'zbek xalq shevalari atlasi. – Toshkent: Fan, 1979.",
  "O'zbek shevalari leksikasi: to'plam. – Toshkent: Fan, 1991.",
  "O'zbek xalq shevalari lug'ati. – Toshkent: Fan, 1971.",
  "Murodova N., Rahmonov N. O'zbek tili Navoiy viloyati shevalarining lingvoareal talqini (fonetik va morfologik materiallar asosida). – Toshkent: Yangi asr avlodi, 2017.",
  "Darveshov I. Areal lingvistika: Janubiy-g'arbiy Namangan shevalarining fonetik-fonologik xususiyatlari. – Toshkent: Navro'z, 2019.",
];
const axborot = ["https://www.ziyonet.uz", "https://www.researchgate.net", "https://unibook.upjs.sk", "https://bigenc.ru", "https://studfile.net"];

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
  p("O'ZBEK SHEVALARI TADQIQOTLARI TARIXI", { bold: true, align: C, before: 1800, after: 240 }),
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
  row([hd("Fan/modul kodi", "O'SHTT2311", 0, 1), hd("O'quv yili", "2026-2027", 2, 3), hd("Kursi", "1, 2", 4, 6), hd("Ta'lim shakli", "kunduzgi", 7, 8)]),
  row([hd("Fan/modul turi", "Majburiy", 0, 1), hd("Ta'lim tili", "O'zbek", 2, 3), hd("O'quv rejadagi tartib raqami", "70230103 – 1.06", 4, 6), hd("Haftadagi dars soatlari", "4 / 6", 7, 8)]),
  row([
    cell([p("Fanning nomi", { bold: true, align: C, size: 22 }), p(FAN, { align: C, size: 20 })], { w: cw[0], vMerge: "restart" }),
    h("Semestr", 1, { vMerge: "restart" }), h("ECTS - Kreditlar", 2, { vMerge: "restart" }),
    h("Jami yuklama (soat)", 3, { vMerge: "restart" }),
    cell("Auditoriya mashg'ulotlari (soat)", { w: sp(4, 6), span: 3, bold: true, align: C, size: 20 }),
    h("Mustaqil ta'lim (soat)", 7, { vMerge: "restart" }), h("Kurs ishi", 8, { vMerge: "restart" }),
  ]),
  row([cont(0), cont(1), cont(2), cont(3), h("Ma'ruza", 4), h("Amaliy", 5), h("Seminar", 6), cont(7), cont(8)]),
  row(["O'ShTT I", "2", "5", "150", "30", "30", "-", "90", "-"].map((t, i) => v(t, i))),
  row(["O'ShTT II", "3", "6", "180", "30", "30", "30", "90", "-"].map((t, i) => v(t, i))),
  row(["Jami", "", "11", "330", "60", "60", "30", "180", "-"].map((t, i) => v(t, i, { bold: true }))),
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
  semRow("2-semestr"),
  ...block("Ma'ruza (M)", "M", s2.M), ...block("Amaliy mashg'ulot (A)", "A", s2.A),
  semRow("3-semestr"),
  ...block("Ma'ruza (M)", "M", s3.M), ...block("Amaliy mashg'ulot (A)", "A", s3.A), ...block("Seminar mashg'uloti (S)", "S", s3.S),
]);

// --- 6 ---
const mw = [700, W - 700 - 750, 750];
const mRows = (list) => list.map(([t, x], i) => row([
  cell(`${i + 1}.`, { w: mw[0], align: C, size: 22 }), cell(t, { w: mw[1], align: J, size: 22 }), cell(String(x), { w: mw[2], align: C, size: 22 }),
]));
const mSem = (t, x) => row([cell("", { w: mw[0], keepNext: true }), cell(t, { w: mw[1], italics: true, bold: true, align: C, size: 22, keepNext: true }), cell(String(x), { w: mw[2], bold: true, align: C, size: 22, keepNext: true })]);
const t6 = table(mw, [
  row([cell("6.", { w: mw[0], bold: true, align: C }), cell("Mustaqil ta'lim topshiriqlari", { w: mw[1], bold: true }), cell("180", { w: mw[2], bold: true, align: C })], { tableHeader: true }),
  mSem("2-semestr", 90), ...mRows(mustaqil2),
  mSem("3-semestr", 90), ...mRows(mustaqil3),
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
  row([cell([
    p("Yakuniy nazorat test topshiriqlaridan namuna", { size: 22, bold: true, align: C, after: 60, keepNext: true }),
    ...testNamuna.flatMap(([q, opts]) => [
      p(q, { size: 22, bold: true, indent: { firstLine: 567 }, keepNext: true }),
      ...opts.map((o) => p(o, { size: 22, align: J, indent: { left: 567 } })),
    ]),
  ], { w: W, span: 2 })], { cantSplit: false }),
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
const out = process.argv[2] || "Ozbek_shevalari_tadqiqotlari_tarixi_oquv_dastur_UrDU.docx";
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("OK", out); });
