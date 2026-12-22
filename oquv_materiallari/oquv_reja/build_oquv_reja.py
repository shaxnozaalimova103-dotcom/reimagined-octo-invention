# UrDU uchun 70230103 – Folklorshunoslik va dialektologiya magistratura o'quv rejasi (Excel)
import re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter as L

SKIP = re.compile(r"://|www\.|\.(uz|ru|com)\b|^GPA$", re.I)
def yw(w):
    if SKIP.search(w): return w
    for a, b in [("O'", "Ō"), ("o'", "ō"), ("G'", "Ğ"), ("g'", "ğ"), ("SH", "Ş"), ("Sh", "Ş"), ("sh", "ş"), ("CH", "Ç"), ("Ch", "Ç"), ("ch", "ç")]:
        w = w.replace(a, b)
    return w.replace("'", "\u2019")
def Y(s): return s if not isinstance(s, str) else "".join(yw(t) for t in re.split(r"(\s+)", s))

thin = Side(style="thin", color="000000")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
GRAY = PatternFill("solid", fgColor="D9D9D9")
F = "Times New Roman"
def put(ws, ref, v, size=10, bold=False, italic=False, h="center", v_="center", wrap=True, border=True, fill=None, rot=0):
    c = ws[ref]; c.value = Y(v)
    c.font = Font(name=F, size=size, bold=bold, italic=italic)
    c.alignment = Alignment(horizontal=h, vertical=v_, wrap_text=wrap, text_rotation=rot)
    if border: c.border = BOX
    if fill: c.fill = fill
    return c
def merge(ws, rng, v, **k):
    ws.merge_cells(rng)
    if k.get("border", True):
        for row in ws[rng]:
            for c in row:
                c.border = BOX
                if k.get("fill"): c.fill = k["fill"]
    return put(ws, rng.split(":")[0], v, **k)

wb = Workbook()
# ================= 1-varaq: O'quv jarayoni jadvali =================
ws = wb.active; ws.title = Y("O'quv jarayoni jadvali")
NC = 1 + 52 + 9
ws.column_dimensions["A"].width = 6
for i in range(2, 54): ws.column_dimensions[L(i)].width = 3.6
for i in range(54, NC + 1): ws.column_dimensions[L(i)].width = 6.5
def top(ws, last):
    merge(ws, f"A1:{last}1", "O'ZBEKISTON RESPUBLIKASI TA'LIM VA ILM-FAN VAZIRLIGI", size=12, bold=True, border=False)
    merge(ws, f"A2:{last}2", "ABU RAYHON BERUNIY NOMIDAGI URGANCH DAVLAT UNIVERSITETI", size=12, bold=True, border=False)
    merge(ws, f"A3:{last}3", "O'QUV REJA", size=14, bold=True, border=False)
top(ws, L(NC))
merge(ws, "A5:R5", "\u201CTASDIQLAYMAN\u201D", bold=True, size=11, border=False)
merge(ws, "A6:R6", "Abu Rayhon Beruniy nomidagi Urganch davlat universiteti rektori", size=10, border=False)
merge(ws, "A7:R7", "_______________ ______________", size=10, border=False)
merge(ws, "A8:R8", "2027-yil \u201C___\u201D ____________", size=10, border=False)
merge(ws, "T5:AR5", "Mutaxassislik:", size=11, bold=True, border=False)
merge(ws, "T6:AR6", "70230103 – Folklorshunoslik va dialektologiya", size=11, bold=True, border=False)
merge(ws, "T7:AR7", "2026/2027-o'quv yili", size=11, italic=True, border=False)
info = [("Akademik daraja", "MAGISTR"), ("O'qish shakli", "kredit-modul tizimi"), ("Ta'lim shakli", "kunduzgi"), ("O'qish muddati", "2 yil"), ("Ixtisoslik", "filolog, pedagog-tadqiqotchi")]
for i, (a, b) in enumerate(info):
    merge(ws, f"AT{5+i}:{L(NC)}{5+i}", f"{a} – {b}", size=10, h="left", border=False)
r0 = 11
merge(ws, f"A{r0}:{L(NC)}{r0}", "I. O'QUV JARAYONI JADVALI", size=12, bold=True, border=False)
h1, h2, h3 = r0 + 1, r0 + 2, r0 + 3
merge(ws, f"A{h1}:A{h3}", "Kurs", bold=True, rot=90)
merge(ws, f"B{h1}:BA{h1}", "Haftalar", bold=True)
months = [("Sentabr", 1, 4), ("Oktabr", 5, 9), ("Noyabr", 10, 13), ("Dekabr", 14, 16), ("Yanvar", 17, 22), ("Fevral", 23, 26),
          ("Mart", 27, 30), ("Aprel", 31, 35), ("May", 36, 39), ("Iyun", 40, 43), ("Iyul", 44, 48), ("Avgust", 49, 52)]
for m, a, b in months: merge(ws, f"{L(a+1)}{h2}:{L(b+1)}{h2}", m, bold=True, size=9)
for w in range(1, 53): put(ws, f"{L(w+1)}{h3}", w, size=8)
tc = 54  # yig'indi ustunlari boshlanishi
merge(ws, f"{L(tc)}{h1}:{L(tc+5)}{h1}", "O'quv jarayoni haftalari soni", bold=True, size=9)
heads = ["Jami", "Nazariy-amaliy ta'lim va ilmiy faoliyat", "Ilmiy amaliyot (tajriba orttirish)", "Ilmiy-tadqiqot ishi va magistrlik dissertatsiyasi",
         "Attestatsiyalar", "Fanlarni tanlash uchun ro'yxatdan o'tish", "Ta'til haftalari soni", "GPA ko'rsatkichini hisoblash", "Hammasi"]
for i, t in enumerate(heads):
    col = L(tc + i)
    rng = f"{col}{h2}:{col}{h3}" if i < 6 else f"{col}{h1}:{col}{h3}"
    merge(ws, rng, t, size=8, bold=True, rot=90)
ws.row_dimensions[h2].height = 150; ws.row_dimensions[h3].height = 16
# kurslar bo'yicha haftalar
g1 = {1: "FT", 17: "T", 18: "T", 19: "A", 20: "A", 21: "M", 22: "M", 23: "FT", 39: "A", 40: "A", 41: "M", 42: "M", 43: "M", 51: "G", 52: "T"}
g1.update({w: "T" for w in range(44, 51)})
g2 = {1: "FT", 17: "T", 18: "T", 19: "A", 20: "A"}
g2.update({w: "I" for w in range(21, 27)}); g2.update({w: "M" for w in range(27, 40)}); g2.update({w: "Y" for w in range(40, 44)}); g2.update({w: "T" for w in range(44, 49)})
g2_empty = set(range(49, 53))  # 2-kursda o'quv yili 48 haftada tugaydi
for k, (name, g, empty) in enumerate([("I", g1, set()), ("II", g2, g2_empty)]):
    rr = h3 + 1 + k
    put(ws, f"A{rr}", name, bold=True)
    for w in range(1, 53):
        put(ws, f"{L(w+1)}{rr}", g.get(w, "" ), size=8, fill=GRAY if w in empty else None)
    rngw = f"B{rr}:BA{rr}"
    nz = f'=COUNTBLANK({rngw})-{len(empty)}'
    vals = [None, nz, f'=COUNTIF({rngw},"I")', f'=COUNTIF({rngw},"M")', f'=COUNTIF({rngw},"A")+COUNTIF({rngw},"Y")',
            f'=COUNTIF({rngw},"FT")', f'=COUNTIF({rngw},"T")', f'=COUNTIF({rngw},"G")', None]
    vals[0] = f"={L(tc+1)}{rr}+{L(tc+2)}{rr}+{L(tc+3)}{rr}+{L(tc+4)}{rr}+{L(tc+5)}{rr}"
    vals[8] = f"={L(tc)}{rr}+{L(tc+6)}{rr}+{L(tc+7)}{rr}"
    for i, v in enumerate(vals): put(ws, f"{L(tc+i)}{rr}", v, size=9)
rj = h3 + 3
merge(ws, f"A{rj}:{L(tc-1)}{rj}", "Jami", bold=True, h="right")
for i in range(9): put(ws, f"{L(tc+i)}{rj}", f"=SUM({L(tc+i)}{rj-2}:{L(tc+i)}{rj-1})", bold=True, size=9)
# shartli belgilar
rl = rj + 2
merge(ws, f"A{rl}:{L(NC)}{rl}", "Shartli belgilar:", bold=True, h="left", border=False)
leg = [("", "Nazariy-amaliy ta'lim va ilmiy faoliyat"), ("Y", "Yakuniy davlat attestatsiyasi"), ("I", "Ilmiy amaliyot (tajriba orttirish)"),
       ("M", "Ilmiy-tadqiqot ishi va magistrlik dissertatsiyasini tayyorlash"), ("FT", "Fanlarni tanlash uchun ro'yxatdan o'tish"),
       ("G", "GPA ko'rsatkichini hisoblash"), ("A", "Attestatsiyalar"), ("T", "Ta'tillar / yozgi semestr")]
for i, (s, t) in enumerate(leg):
    rr = rl + 1 + i // 2; c0 = 2 + (i % 2) * 28
    put(ws, f"{L(c0)}{rr}", s, bold=True)
    merge(ws, f"{L(c0+1)}{rr}:{L(c0+24)}{rr}", t, size=10, h="left", border=False)
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.horizontalCentered = True

# ================= 2-varaq: O'quv reja =================
ws = wb.create_sheet(Y("O'quv reja"))
widths = [6, 13, 44, 8, 6, 7, 7, 7, 6, 7, 6, 8, 5, 5, 5, 5, 5, 5, 5, 5, 7]
for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
top(ws, "U")
merge(ws, "A5:U5", "II. O'QUV REJA", size=12, bold=True, border=False)
a, b, c, d, e = 6, 7, 8, 9, 10   # sarlavha qatorlari
merge(ws, f"A{a}:A{e+1}", "T/r", bold=True)
merge(ws, f"B{a}:B{e+1}", "Fanning malakaviy kodi", bold=True, size=9)
merge(ws, f"C{a}:C{e+1}", "O'quv fanlari va ilmiy faoliyat turlarining nomlari", bold=True)
merge(ws, f"D{a}:L{a}", "Talabaning o'quv yuklamasi, soatlarda", bold=True)
merge(ws, f"D{b}:E{e}", "Umumiy yuklamaning hajmi", bold=True, size=9)
put(ws, f"D{e+1}", "soat", bold=True, size=9); put(ws, f"E{e+1}", "%", bold=True, size=9)
merge(ws, f"F{b}:K{b}", "Auditoriya mashg'ulotlari, soatlarda", bold=True, size=9)
for col, t in zip("FGHIJK", ["Jami", "Ma'ruza", "Amaliy", "Laboratoriya", "Seminar", "Kurs ishi"]):
    merge(ws, f"{col}{c}:{col}{e+1}", t, bold=True, size=9, rot=90)
merge(ws, f"L{b}:L{e+1}", "Mustaqil ta'lim", bold=True, size=9, rot=90)
for c0, title, sub in [(13, "Soatlarning kurs, semestr va haftalar bo'yicha taqsimoti", "Semestrdagi auditoriya mashg'ulotlari haftalarining soni"),
                       (17, "Kreditlarning kurs, semestr va haftalar bo'yicha taqsimoti", "Kredit taqsimoti")]:
    merge(ws, f"{L(c0)}{a}:{L(c0+3)}{a}", title, bold=True, size=8)
    merge(ws, f"{L(c0)}{b}:{L(c0+1)}{b}", "1-kurs", bold=True, size=9); merge(ws, f"{L(c0+2)}{b}:{L(c0+3)}{b}", "2-kurs", bold=True, size=9)
    merge(ws, f"{L(c0)}{c}:{L(c0+3)}{c}", "Semestrlar (kursda 41 haftadan)", bold=True, size=8)
    for j in range(4): put(ws, f"{L(c0+j)}{d}", j + 1, bold=True, size=9)
    merge(ws, f"{L(c0)}{e}:{L(c0+3)}{e}", sub, bold=True, size=7)
    for j, v in enumerate([15, 15, 15, 16] if c0 == 13 else [30, 30, 30, 30]): put(ws, f"{L(c0+j)}{e+1}", v, size=9)
merge(ws, f"U{a}:U{e+1}", "Jami kredit", bold=True, size=9, rot=90)
for h_, ht in [(a, 28), (b, 28), (c, 22), (d, 16), (e, 30), (e + 1, 16)]: ws.row_dimensions[h_].height = ht
rn = e + 2
for i in range(21): put(ws, f"{L(i+1)}{rn}", i + 1, size=7, bold=True)

# ma'lumotlar: (tr, kod, nom, soat, jami, maruza, amaliy, lab, seminar, kurs, mustaqil, [soat s1..s4], [kredit s1..s4])
maj = [
    ("1.01", "ITM105", "Ilmiy-tadqiqot metodologiyasi", 150, 60, 30, 30, None, None, None, 90, [4, None, None, None], [5, None, None, None]),
    ("1.02", "XOIP105", "Xalq og'zaki ijodi poetikasi", 150, 60, 30, 30, None, None, None, 90, [4, None, None, None], [5, None, None, None]),
    ("1.03", "FN1,2 10", "Folklorshunoslik nazariyasi I", 150, 60, 30, 30, None, None, None, 90, [4, None, None, None], [5, None, None, None]),
    ("", "", "Folklorshunoslik nazariyasi II", 150, 60, 30, 30, None, None, None, 90, [None, 4, None, None], [None, 5, None, None]),
    ("1.04", "AL1,2 09", "Areal lingvistika I", 120, 60, 30, 30, None, None, None, 60, [4, None, None, None], [4, None, None, None]),
    ("", "", "Areal lingvistika II", 150, 60, 30, 30, None, None, None, 90, [None, 4, None, None], [None, 5, None, None]),
    ("1.05", "MFO'M204", "Maxsus fanlarni o'qitish metodikasi", 120, 60, 30, 30, None, None, None, 60, [None, 4, None, None], [None, 4, None, None]),
    ("1.06", "O'SHTT2,3 11", "O'zbek shevalari tadqiqotlari tarixi I", 150, 60, 30, 30, None, None, None, 90, [None, 4, None, None], [None, 5, None, None]),
    ("", "", "O'zbek shevalari tadqiqotlari tarixi II", 180, 90, 30, 30, None, 30, None, 90, [None, None, 6, None], [None, None, 6, None]),
    ("1.07", "O'M306", "O'zbek mifologiyasi", 180, 90, 30, 30, None, 30, None, 90, [None, None, 6, None], [None, None, 6, None]),
]
tan = [
    ("2.1.", "", "Tanlov fan – 1", 150, 60, 30, 30, None, None, None, 90, [4, None, None, None], [5, None, None, None]),
    ("2.2.", "", "Tanlov fan – 2", 150, 60, 30, 30, None, None, None, 90, [None, 4, None, None], [None, 5, None, None]),
]
ilm = [
    ("3.01", "", "Ilmiy-tadqiqot ishi va magistrlik dissertatsiyasini tayyorlash hamda himoya qilish", 1200, 540, None, None, None, None, None, 660, [2, 4, 10, 20], [2, 4, 12, 22]),
    ("3.02", "", "Ilmiy-pedagogik ish", 360, 150, None, None, None, None, None, 210, [4, 2, 4, None], [4, 2, 6, None]),
    ("3.03", "", "Ilmiy amaliyot (tajriba orttirish)", 240, 90, None, None, None, None, None, 150, [None, None, None, 6], [None, None, None, 8]),
]
NUMC = ["D", "F", "G", "H", "I", "J", "K", "L"] + [L(i) for i in range(13, 21)]
def data_row(r, rec, italic=False):
    tr, kod, nom, soat, jami, mar, am, lab, sem, kurs, mus, hs, ks = rec
    put(ws, f"A{r}", tr, size=9); put(ws, f"B{r}", kod, size=9); put(ws, f"C{r}", nom, size=10, h="left", italic=italic)
    for col, v in zip(["D", "F", "G", "H", "I", "J", "K", "L"], [soat, jami, mar, am, lab, sem, kurs, mus]): put(ws, f"{col}{r}", v, size=10, italic=italic)
    put(ws, f"E{r}", None)
    for j in range(4):
        put(ws, f"{L(13+j)}{r}", hs[j], size=10, italic=italic); put(ws, f"{L(17+j)}{r}", ks[j], size=10, italic=italic)
    put(ws, f"U{r}", f"=SUM(Q{r}:T{r})", size=10, bold=True)
def section(r, tr, title, recs, italic=False):
    hr = r
    put(ws, f"A{r}", tr, bold=True, fill=GRAY); put(ws, f"B{r}", "", fill=GRAY); put(ws, f"C{r}", title, bold=True, fill=GRAY)
    for i, rec in enumerate(recs): data_row(r + 1 + i, rec, italic)
    last = r + len(recs)
    for col in NUMC + ["U"]: put(ws, f"{col}{hr}", f"=SUM({col}{hr+1}:{col}{last})", bold=True, fill=GRAY)
    put(ws, f"E{hr}", None, bold=True, fill=GRAY)
    return hr, last + 1
r = rn + 1
s1, r = section(r, "1.00", "Majburiy fanlar", maj)
# tartib bo'yicha birlashtirish (I/II qismli fanlar)
for top_r in [s1 + 3, s1 + 5, s1 + 8]:
    ws.merge_cells(f"A{top_r}:A{top_r+1}"); ws.merge_cells(f"B{top_r}:B{top_r+1}")
s2, r = section(r, "2.00", "Tanlov fanlari", tan, italic=True)
rjami = r
merge(ws, f"A{r}:C{r}", "Jami", bold=True, h="right")
for col in NUMC + ["U"]: put(ws, f"{col}{r}", f"={col}{s1}+{col}{s2}", bold=True)
put(ws, f"E{r}", 1, bold=True); ws[f"E{r}"].number_format = "0%"
for s in (s1, s2): ws[f"E{s}"].value = f"=D{s}/D{rjami}"; ws[f"E{s}"].number_format = "0%"
r += 1
s3, r = section(r, "3.00", "Ilmiy faoliyat", ilm)
merge(ws, f"A{r}:C{r}", "HAMMASI", bold=True)
for col in ["D", "F", "L"] + [L(i) for i in range(13, 21)] + ["U"]: put(ws, f"{col}{r}", f"={col}{rjami}+{col}{s3}", bold=True)
for col in "EGHIJK": put(ws, f"{col}{r}", None)
for rr in range(rn + 1, r + 1):
    ws.row_dimensions[rr].height = 30 if rr in (s3 + 1,) else 16
rh = r
# tanlov fanlar ro'yxati
r += 2
merge(ws, f"A{r}:U{r}", "Tanlov fanlar (modullar) ro'yxati", bold=True, size=11, border=False)
r += 1
for col, t in zip(["B", "C", "D", "F", "H"], ["Fanning malakaviy kodi", "Tanlov fanlar (modullar) nomi", "Tavsiya etilayotgan semestr", "Tavsiya etilayotgan kurs", "Kredit"]):
    pass
hdr = r
put(ws, f"A{hdr}", "T/r", bold=True, size=9); put(ws, f"B{hdr}", "Fanning malakaviy kodi", bold=True, size=9)
put(ws, f"C{hdr}", "Tanlov fanlar (modullar) nomi", bold=True, size=9)
merge(ws, f"D{hdr}:E{hdr}", "Tavsiya etilayotgan semestr", bold=True, size=8); merge(ws, f"F{hdr}:G{hdr}", "Tavsiya etilayotgan kurs", bold=True, size=8)
put(ws, f"H{hdr}", "Kredit", bold=True, size=9); ws.row_dimensions[hdr].height = 30
lists = [("1-tanlov fan bo'yicha taklif etilayotgan fanlar ro'yxati", [("KDQ2105", "M.Koshg'ariyning dialektologik qarashlari"), ("TD2105", "Tarixiy dialektologiya"), ("", "")], "1-semestr"),
         ("2-tanlov fan bo'yicha taklif etilayotgan fanlar ro'yxati", [("O'XL2205", "O'zbek xalq lirikasi"), ("O'XE2205", "O'zbek xalq ertakshunosligi"), ("", "")], "2-semestr")]
r = hdr + 1
for title, items, sem in lists:
    merge(ws, f"A{r}:H{r}", title, bold=True, size=10, fill=GRAY); r += 1
    for i, (kod, nom) in enumerate(items):
        put(ws, f"A{r}", i + 1, size=9); put(ws, f"B{r}", kod, size=9); put(ws, f"C{r}", nom, size=10, h="left")
        merge(ws, f"D{r}:E{r}", sem, size=9); merge(ws, f"F{r}:G{r}", "1-kurs", size=9); put(ws, f"H{r}", 5, size=9); r += 1
r += 1
merge(ws, f"A{r}:H{r}", "YAKUNIY DAVLAT ATTESTATSIYASI:", bold=True); r += 1
merge(ws, f"A{r}:H{r}", "Magistrlik dissertatsiyasini himoya qilish"); r += 2
merge(ws, f"A{r}:U{r}", "Izoh:", bold=True, h="left", border=False); r += 1
izoh = [
    "1 kredit 30 akademik soatni tashkil qiladi.",
    "Ilmiy-tadqiqot ishi va magistrlik dissertatsiyasini tayyorlash hamda himoya qilish va Ilmiy-pedagogik ish faoliyat turlari 1–4-semestrlarda hamda Ilmiy amaliyot (stajirovka) faoliyat turi 3–4-semestrlarda o'quv rejada ko'rsatilgan soatlar hajmida olib boriladi.",
    "O'quv rejaga kiritilgan tanlov fanlar ro'yxatini navbatdagi o'quv yillarida universitet Kengashi qarori bilan o'zgartirish mumkin.",
    "O'quv rejaning o'quv jarayoni jadvaliga navbatdagi o'quv yillarida universitet Kengashi qarori bilan o'zgartirish kiritish mumkin.",
    "Yakuniy davlat attestatsiyasi muddatlari tarkibiga magistrlik dissertatsiyasini tayyorlash hamda himoya qilish kiradi.",
    "Ilmiy amaliyot va tajriba orttirish uchun oliy ta'lim, ilmiy-tadqiqot muassasalari hamda bazaviy tashkilot va korxonalarda o'tkaziladi.",
    "O'quv rejaga kiritilgan tanlov fanlardan faqat bittasi talabalar tanlovi asosida o'qitiladi.",
    "GPA ko'rsatkichi o'quv yili yakunida aniqlanadi, shuningdek, yozgi semestr tashkil etilganda avgust oyining uchinchi haftasida aniqlanadi.",
    "O'quv reja Abu Rayhon Beruniy nomidagi Urganch davlat universiteti Kengashining 2027-yil \u201C___\u201D ____________ dagi ___-sonli bayonnomasi bilan tasdiqlangan.",
]
for i, t in enumerate(izoh):
    merge(ws, f"A{r}:U{r}", f"{i+1}. {t}", size=10, h="left", border=False)
    ws.row_dimensions[r].height = 28 if len(t) > 140 else 15; r += 1
r += 1
for t in ["O'quv ishlari bo'yicha prorektor", "O'quv-uslubiy bo'lim boshlig'i", "O'zbek tilshunosligi kafedrasi mudiri"]:
    merge(ws, f"A{r}:C{r}", t, size=10, h="left", border=False)
    merge(ws, f"F{r}:L{r}", "_______________ ______________", size=10, border=False); r += 2
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.freeze_panes = f"D{rn+1}"
out = sys.argv[1] if len(sys.argv) > 1 else "Oquv_reja_70230103_UrDU.xlsx"
wb.save(out); print("OK", out)
