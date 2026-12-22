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
ws = wb.active; ws.title = Y("O'quv reja")
NC = 1 + 52 + 9
ws.column_dimensions["A"].width = 6
for i in range(2, 54): ws.column_dimensions[L(i)].width = 3.4
for i in range(54, NC + 1): ws.column_dimensions[L(i)].width = 5.2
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

# ================= II. O'QUV REJA (o'sha varaqda, PDFdagidek) =================
SP = [3, 5, 16, 3, 2, 2, 2, 2, 2, 2, 2, 3, 2, 2, 2, 2, 2, 2, 2, 2, 2]   # 21 ustun -> 62 ingichka ustun
assert sum(SP) == NC
ST = [1]
for x in SP[:-1]: ST.append(ST[-1] + x)
def cols(c1, c2=None):
    c2 = c1 if c2 is None else c2
    return L(ST[c1 - 1]), L(ST[c2 - 1] + SP[c2 - 1] - 1)
def pm(r1, c1, v, r2=None, c2=None, **k):
    s_, _ = cols(c1, c2); _, e_ = cols(c1, c2)
    rng = f"{s_}{r1}:{e_}{r2 or r1}"
    if rng.split(":")[0] == rng.split(":")[1]: return put(ws, s_ + str(r1), v, **k)
    return merge(ws, rng, v, **k)
r = rl + 6
merge(ws, f"A{r}:{L(NC)}{r}", "II. O'QUV REJA", size=12, bold=True, border=False)
a, b, c, d, e = r + 1, r + 2, r + 3, r + 4, r + 5
pm(a, 1, "T/r", e + 1, bold=True)
pm(a, 2, "Fanning malakaviy kodi", e + 1, bold=True, size=9)
pm(a, 3, "O'quv fanlari va ilmiy faoliyat turlarining nomlari", e + 1, bold=True)
pm(a, 4, "Talabaning o'quv yuklamasi, soatlarda", c2=12, bold=True)
pm(b, 4, "Umumiy yuklamaning hajmi", e, c2=5, bold=True, size=9)
pm(e + 1, 4, "soat", bold=True, size=9); pm(e + 1, 5, "%", bold=True, size=9)
pm(b, 6, "Auditoriya mashg'ulotlari, soatlarda", c2=11, bold=True, size=9)
for ci, t in zip(range(6, 12), ["Jami", "Ma'ruza", "Amaliy", "Laboratoriya", "Seminar", "Kurs ishi"]):
    pm(c, ci, t, e + 1, bold=True, size=9, rot=90)
pm(b, 12, "Mustaqil ta'lim", e + 1, bold=True, size=9, rot=90)
for c0, title, sub, vals in [(13, "Soatlarning kurs, semestr va haftalar bo'yicha taqsimoti", "Semestrdagi auditoriya mashg'ulotlari haftalarining soni", [15, 15, 15, 16]),
                             (17, "Kreditlarning kurs, semestr va haftalar bo'yicha taqsimoti", "Kredit taqsimoti", [30, 30, 30, 30])]:
    pm(a, c0, title, c2=c0 + 3, bold=True, size=8)
    pm(b, c0, "1-kurs", c2=c0 + 1, bold=True, size=9); pm(b, c0 + 2, "2-kurs", c2=c0 + 3, bold=True, size=9)
    pm(c, c0, "Semestrlar (kursda 41 haftadan)", c2=c0 + 3, bold=True, size=8)
    for j in range(4): pm(d, c0 + j, j + 1, bold=True, size=9)
    pm(e, c0, sub, c2=c0 + 3, bold=True, size=7)
    for j, v in enumerate(vals): pm(e + 1, c0 + j, v, size=9)
pm(a, 21, "Jami kredit", e + 1, bold=True, size=9, rot=90)
for h_, ht in [(a, 30), (b, 28), (c, 22), (d, 16), (e, 32), (e + 1, 16)]: ws.row_dimensions[h_].height = ht
rn = e + 2
for i in range(21): pm(rn, i + 1, i + 1, size=7, bold=True)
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
NUM = [4, 6, 7, 8, 9, 10, 11, 12] + list(range(13, 21))
A_ = lambda ci: cols(ci)[0]   # formulalar uchun ustunning chap katagi
def data_row(r, rec, italic=False):
    tr, kod, nom, soat, jami, mar, am, lab, sem, kurs, mus, hs, ks = rec
    pm(r, 1, tr, size=9); pm(r, 2, kod, size=9); pm(r, 3, nom, size=10, h="left", italic=italic)
    for ci, v in zip([4, 6, 7, 8, 9, 10, 11, 12], [soat, jami, mar, am, lab, sem, kurs, mus]): pm(r, ci, v, size=10, italic=italic)
    pm(r, 5, None)
    for j in range(4):
        pm(r, 13 + j, hs[j], size=10, italic=italic); pm(r, 17 + j, ks[j], size=10, italic=italic)
    pm(r, 21, f"=SUM({A_(17)}{r}:{A_(20)}{r})", size=10, bold=True)
def section(r, tr, title, recs, italic=False):
    pm(r, 1, tr, bold=True, fill=GRAY); pm(r, 2, "", fill=GRAY); pm(r, 3, title, bold=True, fill=GRAY)
    for i, rec in enumerate(recs): data_row(r + 1 + i, rec, italic)
    last = r + len(recs)
    for ci in NUM + [21]: pm(r, ci, f"=SUM({A_(ci)}{r+1}:{A_(ci)}{last})", bold=True, fill=GRAY)
    pm(r, 5, None, bold=True, fill=GRAY)
    return r, last + 1
r = rn + 1
s1, r = section(r, "1.00", "Majburiy fanlar", maj)
for t_ in [s1 + 3, s1 + 5, s1 + 8]:
    for ci in (1, 2):
        s_, e_ = cols(ci)
        # qismli fanlar uchun T/r va kod kataklarini vertikal birlashtirish
        for rr in (t_, t_ + 1):
            if f"{s_}{rr}:{e_}{rr}" in [str(m) for m in ws.merged_cells.ranges]: ws.unmerge_cells(f"{s_}{rr}:{e_}{rr}")
        v = ws[f"{s_}{t_}"].value
        merge(ws, f"{s_}{t_}:{e_}{t_+1}", v, size=9)
s2, r = section(r, "2.00", "Tanlov fanlari", tan, italic=True)
rjami = r
pm(r, 1, "Jami", c2=3, bold=True, h="right")
for ci in NUM + [21]: pm(r, ci, f"={A_(ci)}{s1}+{A_(ci)}{s2}", bold=True)
pm(r, 5, 1, bold=True); ws[f"{A_(5)}{r}"].number_format = "0%"
for s_r in (s1, s2): ws[f"{A_(5)}{s_r}"].value = f"={A_(4)}{s_r}/{A_(4)}{rjami}"; ws[f"{A_(5)}{s_r}"].number_format = "0%"
r += 1
s3, r = section(r, "3.00", "Ilmiy faoliyat", ilm)
pm(r, 1, "HAMMASI", c2=3, bold=True)
for ci in [4, 6, 12] + list(range(13, 21)) + [21]: pm(r, ci, f"={A_(ci)}{rjami}+{A_(ci)}{s3}", bold=True)
for ci in [5, 7, 8, 9, 10, 11]: pm(r, ci, None)
for rr in range(rn + 1, r + 1): ws.row_dimensions[rr].height = 30 if rr == s3 + 1 else 16
# tanlov fanlar ro'yxati – PDFdagidek ikki jadval yonma-yon
r += 2
def tanlov(c0, title, items, sem, r):
    # c0 – ingichka ustun raqami; kenglik: kod 5, nom 14, semestr 4, kurs 4, kredit 3 = 30
    w = [5, 14, 4, 4, 3]; st = [c0]
    for x in w[:-1]: st.append(st[-1] + x)
    rg = lambda i, rr: f"{L(st[i])}{rr}:{L(st[i]+w[i]-1)}{rr}"
    for i, t in enumerate(["Fanning malakaviy kodi", "Tanlov fanlar (modullar) nomi", "Tavsiya etilayotgan semestr", "Tavsiya etilayotgan kurs", "Kredit"]):
        merge(ws, rg(i, r), t, bold=True, size=8)
    merge(ws, f"{L(c0)}{r+1}:{L(c0+29)}{r+1}", title, bold=True, size=9, fill=GRAY)
    for k, (kod, nom) in enumerate(items):
        rr = r + 2 + k
        for i, v in enumerate([kod, nom, sem, "1-kurs", 5]): merge(ws, rg(i, rr), v, size=9)
r_t = r
tanlov(1, "1-tanlov fan bo'yicha taklif etilayotgan fanlar ro'yxati", [("KDQ2105", "M.Koshg'ariyning dialektologik qarashlari"), ("TD2105", "Tarixiy dialektologiya"), ("", "")], "1-semestr", r_t)
tanlov(33, "2-tanlov fan bo'yicha taklif etilayotgan fanlar ro'yxati", [("O'XL2205", "O'zbek xalq lirikasi"), ("O'XE2205", "O'zbek xalq ertakshunosligi"), ("", "")], "2-semestr", r_t)
ws.row_dimensions[r_t].height = 30
r = r_t + 6
r_yda = r
merge(ws, f"H{r}:BD{r}", "YAKUNIY DAVLAT ATTESTATSIYASI:", bold=True); r += 1
merge(ws, f"H{r}:BD{r}", "Magistrlik dissertatsiyasini himoya qilish"); r += 2
merge(ws, f"A{r}:{L(NC)}{r}", "Izoh:", bold=True, h="left", border=False); r += 1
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
    merge(ws, f"A{r}:{L(NC)}{r}", f"{i+1}. {t}", size=10, h="left", border=False)
    ws.row_dimensions[r].height = 15; r += 1
r += 1
for t in ["O'quv ishlari bo'yicha prorektor", "O'quv-uslubiy bo'lim boshlig'i", "O'zbek tilshunosligi kafedrasi mudiri"]:
    merge(ws, f"A{r}:V{r}", t, size=10, h="left", border=False)
    merge(ws, f"Z{r}:AT{r}", "_______________ ______________", size=10, border=False); r += 2
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.horizontalCentered = True
brk = rl + 5
from openpyxl.worksheet.pagebreak import Break
ws.row_breaks.append(Break(id=s1 + 2)); ws.row_breaks.append(Break(id=r_yda - 1))
out = sys.argv[1] if len(sys.argv) > 1 else "Oquv_reja_70230103_UrDU.xlsx"
wb.save(out); print("OK", out)
