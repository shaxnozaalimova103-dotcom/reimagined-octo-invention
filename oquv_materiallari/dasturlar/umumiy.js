// Barcha fanlar uchun umumiy matnlar
const kredit = (fan, sem, soat, kr) => [
  `O'zbekiston Respublikasi Vazirlar Mahkamasining 2020-yil 31-dekabrdagi 824-sonli qarori bilan tasdiqlangan \u201COTMlarda o'quv jarayoniga kredit-modul tizimini joriy etish tartibi to'g'risida Nizom\u201Dning 15- va 30-bandlariga asosan **\u201C${fan}\u201D** fanidan ${sem}-semestrda ${soat} soat o'quv yuklamasini o'zlashtirgan, fan dasturida belgilangan baholash tartibiga ko'ra ijobiy baholanib, kasbiy kompetensiyalarni yetarli darajada egallagan talabaga **${kr} kredit** beriladi.`,
  "Talaba belgilangan ta'lim olish natijalariga erisha olmagan taqdirda kreditlar berilmaydi.",
];
const texnologiyalar = [
  "ma'ruza;", "amaliy ishlarni bajarish va xulosalash;", "\u201CFikrlar uyg'oqligi\u201D;", "guruhlarda ishlash;",
  "taqdimot qilish;", "\u201CMagistrant so'z so'raydi\u201D;", "hamkorlik pedagogikasi.",
];
// soha – "xalq og'zaki ijodi poetikasi bo'yicha" kabi ibora
const baholash = (soha) => [
  ["a) 5 baho olish uchun magistrantning bilim darajasi quyidagilarga javob berishi lozim:", [
    `${soha} mustaqil xulosa va qaror qabul qila olsa, ijodiy fikrlay olsa;`,
    "mustaqil mushohada yurita olsa, olgan bilimini amalda qo'llay olsa;",
    "fanning mohiyatini tushunsa, bilsa, ifodalay olsa, aytib bera olsa hamda fan bo'yicha to'liq tasavvurga ega bo'lsa.",
  ]],
  ["b) 4 baho olish uchun magistrantning bilim darajasi quyidagilarga javob berishi lozim:", [
    `${soha} mustaqil mushohada yurita olsa;`,
    "olgan bilimini amalda qo'llay olsa;",
    "fanning mohiyatini tushunsa, bilsa, ifodalay olsa, aytib bera olsa hamda fan bo'yicha tasavvurga ega bo'lsa.",
  ]],
  ["d) 3 baho olish uchun magistrantning bilim darajasi quyidagilarga javob berishi lozim:", [
    `${soha} olgan bilimini amalda qo'llay olsa;`,
    "fanning mohiyatini tushunsa, ifodalay olsa, lekin ba'zan xatoliklarga yo'l qo'ysa;",
    "fan bo'yicha umumiy tasavvurga ega bo'lsa.",
  ]],
  ["e) Quyidagi hollarda magistrantning bilim darajasi qoniqarsiz 2 baho bilan baholanadi:", [
    "fan dasturini o'zlashtirmagan bo'lsa;",
    "fanning mohiyatini tushunmasa;",
    "fan bo'yicha tasavvurga ega bo'lmasa.",
  ]],
];
// og'zaki nazorat (5/4/3 baho, 3 savol) – ToshDO'TAU dasturlaridagi umumiy matn
const ogzakiNazorat = (oraliqDaq = "8–10", yakuniyDaq = "12–15") => [
  "**Oraliq nazorat:** o'tilgan mavzular asosida og'zaki shaklda 2 marta o'tkaziladi. Agar talaba oraliq imtihonida berilgan 3 ta savolning barchasiga to'g'ri va batafsil javob bersa 5 baho, 3 ta savoldan 2 tasiga to'g'ri javob bersa 4 baho, 3 ta savoldan 1 tasiga to'g'ri javob bersa yoki 3 ta savolning barchasiga to'liq emas, qisman javob bersa 3 baho qo'yiladi. Oraliq nazorat mustaqil ta'lim topshiriqlarini ham qamrab oladi.",
  `**Vaqt taqsimoti:** og'zaki imtihon uchun har bir talabaga ${oraliqDaq} daqiqa; yozma imtihon uchun (1 patok yoki guruhga) 80 daqiqa; har bir test savoliga 2 daqiqa ajratiladi.`,
  "**Yakuniy nazorat:** semestr davomida o'tilgan mavzular bo'yicha og'zaki shaklda o'tkaziladi. Yakuniy nazorat imtihonida agar talaba berilgan 3 ta savolning barchasiga to'g'ri va batafsil javob bersa 5 baho, 3 ta savoldan 2 tasiga to'g'ri javob bersa 4 baho, 3 ta savoldan 1 tasiga to'g'ri javob bersa yoki 3 ta savolning barchasiga to'liq emas, qisman javob bersa 3 baho qo'yiladi.",
  `**Vaqt taqsimoti:** og'zaki imtihon uchun har bir talabaga ${yakuniyDaq} daqiqa; yozma imtihon uchun (1 patok yoki guruhga) 80 daqiqa; har bir test savoliga 2 daqiqa ajratiladi.`,
];
// og'zaki nazorat, tayyorlanish vaqti bilan
const ogzaki = (oraliqDaq, yakuniyDaq, mazmun) => [
  `**Oraliq nazorat:** o'tilgan mavzular asosida og'zaki shaklda 2 marta o'tkaziladi. Nazorat uchun o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida savollar (topshiriqlar) varaqasi tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir variant 3 ta nazariy va amaliy topshiriqdan (${mazmun}) iborat. Agar talaba 3 ta savolning barchasiga to'g'ri va batafsil javob bersa 5 baho, 2 tasiga to'g'ri javob bersa 4 baho, 1 tasiga to'g'ri javob bersa yoki barchasiga qisman javob bersa 3 baho qo'yiladi.`,
  `**Vaqt taqsimoti:** og'zaki javob uchun har bir talabaga ${oraliqDaq} daqiqa ajratiladi.`,
  "**Yakuniy nazorat:** semestr davomida o'tilgan mavzular bo'yicha og'zaki shaklda o'tkaziladi. Savollar (topshiriqlar) varaqasi o'tilgan ma'ruza, amaliy (seminar) hamda mustaqil ta'lim mavzulari asosida tayyorlanadi va o'quv yili boshida kafedraning 1-sonli yig'ilishida tasdiqlanadi. Har bir variant 3 ta nazariy va amaliy topshiriqdan iborat bo'lib, javoblar oraliq nazoratdagi kabi 5 baholik tizimda baholanadi.",
  `**Vaqt taqsimoti:** tayyorgarlik ko'rish uchun 5 daqiqa, og'zaki javob uchun ${yakuniyDaq} daqiqa ajratiladi.`,
];
module.exports = { kredit, texnologiyalar, baholash, ogzakiNazorat, ogzaki };
