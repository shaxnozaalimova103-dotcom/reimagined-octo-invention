const U = require("./umumiy");
const FAN = "Ilmiy tadqiqot metodologiyasi";
const yozma = (tur, vaqt) => `**${tur}:** ${vaqt} yozma shaklda o'tkaziladi. Nazorat uchun o'tilgan ma'ruza, amaliy hamda mustaqil ta'lim mavzulari asosida bilet savollari tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir bilet 2 ta nazariy savol va 1 ta amaliy topshiriqdan iborat. Tayyorgarlik ko'rish va javob yozish uchun 80 daqiqa beriladi. Javoblar fan dasturida belgilangan baholash mezonlari asosida 5 baholik tizimda baholanadi.`;
module.exports = {
  fan: FAN, fayl: "Ilmiy_tadqiqot_metodologiyasi_oquv_dastur_UrDU.docx",
  kod: "ITM105", kurs: "1", turi: "Majburiy", tartib: "70230103 – ___", haftalik: "4",
  semestrlar: [[FAN, 1, 5, 150, 30, 30, "-", 90, "-"]],
  fanMazmuni: [
    "**Fanni o'qitishdan maqsad** – \u201CIlmiy tadqiqot metodologiyasi\u201D fani 1-kurs magistrantlariga 1-semestr davomida o'qitiladi. Mazkur fan filologik ta'limda tadqiqot metodlari va metodologiyasini o'zlashtirishga qaratilgan. Fanni o'qish davomida magistrantlar ilmiy tadqiqot yo'nalishlari va metodlarini o'rganadilar. Shu bilan birga nazariy tadqiqotlarning amaliyotga tadbiq etish yo'llari bo'yicha bilimga ega bo'ladilar. Kursda tadqiqot yaratishning xalqaro standartlari, ilmiy tadqiqot metodlari, tadqiqotda gipoteza va uning ahamiyati, tadqiqotda muammo qo'yish, adabiyotlar bilan ishlash, material yig'ish, materiallarni tahlil qilish kabi masalalar ham o'rganiladi.",
    "Fanni o'qitishdan asosiy maqsad – magistrantlarni hozirgi zamon filologiyasidagi ilmiy tadqiqot metodlari bilan qurollantirish, tadqiqotchilarning muammoni qo'ya olishi, ma'lumotlarni yig'ishga yondashuvi, ilmiy tadqiqot uchun asosnoma tayyorlash, xalqaro ma'lumotlar bazasida indekslangan jurnallarga maqolalarni shakllantirish, milliy va xalqaro dasturlarga loyihalar tayyorlash kabi ko'nikmalarini shakllantirishdan iborat.",
  ],
  boshlangich: ["Pedagogika", "Ilmiy-tadqiqot ishi asoslari", "Ma'naviy-ma'rifiy bilimlar", "Tashkiliy-boshqaruv bilimlari"],
  tnGuruh: [
    ["Kasbiy kompetensiyalar", [
      "Mazkur o'quv predmetining nazariy asoslarini, folklorshunoslik va dialektologik materiallarni ilmiy tushunish, ularni ilmiy tadqiqot metodlari asosida tadqiq qilish, ilmshunoslik (naukovedenie) tamoyillarini qo'llashni bilishi;",
      "tadqiqot jarayoniga qo'shimcha ilmiy adabiyotlarni, axborot-tahlil texnologiyalari va ilmmetriya metodlarini qo'llay olishi, mutaxassislik fanlariga oid umumiy va xususiy metodlar va tahlil usullari mavjudligini bilishi va ularga tadqiqot jarayonida alohida e'tibor berishi;",
      "har bir tadqiqot obyektining o'ziga xos qator ichki va tashqi omillarga bog'liqligini bilishi va ular haqida tasavvurga, ilmiy-nazariy xulosa chiqarish uchun yetarli darajada ma'lumotga ega bo'lishi;",
      "OAK va xalqaro jurnallarga, xalqaro konferensiyalarga ilmiy maqolalar tayyorlash tartiblari, ilmiy maqolalar bazasi haqidagi bilimga ega bo'lishi lozim.",
    ]],
    ["Ko'nikmalar", [
      "Folklorshunoslik va dialektologik materiallarni tadqiq qilish uchun mazkur fanning mohiyatini anglashi, ilmiy tadqiq usul va metodlarini o'zlashtirishi;",
      "tadqiqot materiallarining mavjudligiga va ularning mazmuniga qarab turli tadqiqot usul va metodlarini tanlay olishi va qo'llay olishni bilishi va ulardan foydalana olishi;",
      "mazkur fan doirasida o'rgatilgan metodlarni qo'llagan holda folklorshunoslik va dialektologik materiallarni mustaqil ilmiy tadqiq qila olish, turli ilmiy anjuman va tadbirlarda o'z ilmiy salohiyatini namoyon qilish ko'nikmalariga ega bo'lishi lozim.",
    ]],
  ],
  mashgulot: [{ sem: "1-semestr", bloklar: [
    ["Ma'ruza (M)", "M", [
      ["Ilmiy tadqiqotlarning umumiy tavsifi, mazmun-mundarijasi va nazariy asoslari", 4],
      ["Tadqiqotda muammoning qo'yilishi. Ilmiy tadqiqot yaratishning xalqaro standartlari, ilmshunoslik tamoyillari", 4],
      ["Ilmiy tadqiqot mavzusini tanlash va dolzarbligini asoslash", 4],
      ["Ilmiy tadqiq va uning tarkibiy qismlari. Ilmiy tadqiq jarayonlari, ilmmetriya usullari", 4],
      ["Ilmiy tadqiqotda qisqartma, havola va bibliografik ma'lumotlarni berish", 4],
      ["Ilmiy tadqiqot metodologiyasi. Ilmiy tadqiqot faoliyatini tashkil etish", 4],
      ["Tadqiqotda ma'lumot yig'ishga bo'lgan yondashuvlar. Tadqiqotlarni turlarga ajratish prinsiplari", 2],
      ["Ilmiy adabiyotlar, manbalar va xalqaro qidiruv bazalar (Scopus, ResearchGate, Google Scholar), sun'iy intellekt ma'lumotlari bilan ishlash masalalari", 4],
    ]],
    ["Amaliy mashg'ulot (A)", "A", [
      ["Tadqiqot yaratishda ilmiy adabiyotlar bilan ishlash. Adabiyotlar bilan ishlash bosqichlari", 4],
      ["Ilmiy muammoni qo'yish va uni tavsiflash, yoritish hamda xulosalash", 4],
      ["Ilmiy maqola yozish va tadqiqot matnini tahrir qilish", 4],
      ["Tadqiqot turlari. Taqriz, maqola, tezisga xos xususiyatlar", 4],
      ["Ilmiy ishlarning turlari, xususiyatlari, strukturasi, ilmiy ishga bo'lgan talablar", 4],
      ["Ma'ruza tezisini yaratish texnologiyasi. Tayanch tushunchalar, xulosa, adabiyotlar va havolalarni shakllantirish", 4],
      ["Filologik tadqiqotda xalqaro standartlar. Xalqaro ma'lumotlar bazasiga kiritilgan jurnallarga maqolalar tayyorlash bosqichlari, ilmiy ishlanmalarda sun'iy intellektdan unumli foydalanish", 2],
      ["Ilmiy tadqiqot yaratish va uni baholash mezonlari. Tadqiqot asosnomasini tayyorlash", 4],
    ]],
  ] }],
  mustaqil: [{ sem: "1-semestr", items: [
    ["Ilmiy maqolalarni o'qib-o'rganish.", 6],
    ["Ma'ruza tezislarini o'qib-o'rganish.", 6],
    ["Kalit so'zlarni tahlil qilish va tahrirlash.", 6],
    ["Annotatsiyalarni tahlil qilish va tahrirlash.", 6],
    ["Foydalanilgan adabiyotlarni tahlil va tahrir qilish.", 6],
    ["Maqola yozish qoidalarini o'rganish.", 6],
    ["Maqola tezisini yaratish va tahrirlash.", 6],
    ["Ilmiy tadqiqot ishlari bilan tanishish.", 6],
    ["Annotatsiya yaratish qoidalari va talablari.", 6],
    ["Folklorshunoslik muammolari yuzasidan ilmiy tahlil olib borish.", 6],
    ["Foydalanilgan adabiyotlar ro'yxatini tuzish. Tadqiqot talablariga moslashtirish qoidalarini o'rganish.", 4],
    ["Ilmiy adabiyotlar bilan ishlash masalalarini o'rganish.", 4],
    ["O'z tadqiqot mavzusi bo'yicha zaruriy manbalar to'plash va sun'iy intellektdan foydalanish texnikasi.", 6],
    ["Dialektologiya mavzulari asosida ilmiy maqola va tezis yozish usullari.", 4],
    ["Iqtiboslar olish, tadqiqotga kiritish va joylashtirish.", 4],
    ["Ilmiy ishga annotatsiya yozish va uni tarjima qilish.", 4],
    ["Ilmiy ishni rejalash va tartiblash.", 4],
  ] }],
  texnologiyalar: ["ma'ruzalar;", "ilmiy tadqiqot usullari;", "aqliy hujum;", "muammoli vaziyat;", "interfaol keys-stadi;", "blits so'rov;", "taqdimot qilish;", "\u201CYosh tadqiqotchi loyihasi\u201D."],
  kreditTalab: U.kredit(FAN, 1, 150, 5),
  baholash: U.baholash("ilmiy tadqiqot metodologiyasi bo'yicha"),
  nazorat: [yozma("Oraliq nazorat", "o'tilgan mavzular asosida 2 marta"), yozma("Yakuniy nazorat", "semestr davomida o'tilgan mavzular bo'yicha")],
  biletlar: [
    ["Oraliq nazorat biletlaridan namuna", [
      ["1-variant", ["Ilmiy tadqiqotlarning umumiy tavsifi, mazmun-mundarijasi va nazariy asoslari.", "Ilmiy tadqiqot mavzusini tanlash va dolzarbligini asoslash.", "O'z tadqiqot mavzungiz bo'yicha 5 ta kalit so'z va qisqa annotatsiya tuzing."]],
      ["2-variant", ["Tadqiqot yaratishda ilmiy adabiyotlar bilan ishlash. Adabiyotlar bilan ishlash bosqichlari.", "Ilmiy muammoni qo'yish va uni tavsiflash, yoritish hamda xulosalash.", "Tadqiqotda ma'lumot yig'ishga bo'lgan yondashuvlar. Tadqiqotlarni turlarga ajratish prinsiplari tahlili."]],
    ]],
    ["Yakuniy nazorat biletlaridan namuna", [
      ["1-variant", ["Tadqiqot yaratishda ilmiy adabiyotlar bilan ishlash. Adabiyotlar bilan ishlash bosqichlari.", "Ilmiy ishlarning turlari, xususiyatlari, strukturasi, ilmiy ishga bo'lgan talablar.", "Ilmiy maqola (tezis) yozish va tadqiqot matnini tahrir qilish."]],
      ["2-variant", ["Ma'ruza tezisini yaratish texnologiyasi. Tayanch tushunchalar, xulosa, adabiyotlar va havolalarni shakllantirish.", "Tadqiqot turlari. Taqriz, maqola, tezisga xos xususiyatlar.", "Tadqiqotda ma'lumot yig'ishga bo'lgan yondashuvlar. Tadqiqotlarni turlarga ajratish prinsiplari."]],
    ]],
  ],
  asosiy: [
    "Nurmonov A. Lingvistik tadqiqot metodologiyasi va metodlari: o'quv-uslubiy qo'llanma. – Toshkent: Akademnashr, 2010. – 112 b.",
    "Shermuhammedova N. Ilmiy tadqiqot metodologiyasi: darslik. – Toshkent: Fan va texnologiya, 2014. – 512 b.",
  ],
  qoshimcha: [
    "Mengliyev B., Gulyamova Sh. Dissertatsiya yozish metodikasi: o'quv qo'llanma. – Toshkent: Sahfa books, 2025. – 358 b.",
    "Karimov B. Adabiyotshunoslik metodologiyasi (filolog-magistrlar uchun qo'llanma). – Toshkent: Muharrir, 2011.",
    "Nurmurodova B. Folklorga oid maqolalar bibliografiyasi: ilmiy nashr. – Toshkent: Fan, 2008. – 92 b.",
  ],
  axborot: ["https://www.scopus.com", "https://scholar.google.com", "https://www.researchgate.net", "https://www.ziyonet.uz", "https://oak.uz"],
};
