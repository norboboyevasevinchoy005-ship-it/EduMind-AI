import ast
import io
import json
import os
import random
import re
import threading
import urllib.request
from fractions import Fraction

from flask import Flask, abort, jsonify, render_template, request, send_file

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml import parse_xml
    from pptx.util import Inches, Pt
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RESULTS_FILE = os.path.join(BASE_DIR, "results.json")
LOCK = threading.Lock()

# ---------------------------------------------------------------- alifbo
def to_new_latin(s):
    s = re.sub(r"([oOgG])['‘ʻ’]", lambda m: {"o": "ö", "O": "Ö", "g": "ğ", "G": "Ğ"}[m.group(1)], s)
    s = s.replace("sh", "ş").replace("Sh", "Ş").replace("SH", "Ş")
    return s.replace("ch", "ç").replace("Ch", "Ç").replace("CH", "Ç")


_CYR = dict(zip("öğşçabdfghijklmnopqrstuvxyz",
                "ўғшчабдфгҳижклмнопқрстувхйз"))
_LET = re.compile(r"[A-Za-zÖöĞğŞşÇç]")


def to_cyr(text):
    s, out, i = to_new_latin(text), [], 0
    while i < len(s):
        c = s[i]; lo = c.lower(); up = c != lo
        n = s[i + 1] if i + 1 < len(s) else ""
        prev = s[i - 1] if i else ""
        if lo == "y" and n.lower() in "oua" + "e" and n:
            m = {"o": "ё", "u": "ю", "a": "я", "e": "е"}[n.lower()]
            out.append(m.upper() if up else m); i += 2; continue
        if lo == "e":
            e = "е" if _LET.match(prev or " ") else "э"
            out.append(e.upper() if up else e); i += 1; continue
        if c in "'’ʻ‘" and _LET.match(prev or " ") and _LET.match(n or " "):
            out.append("ъ"); i += 1; continue
        r = _CYR.get(lo)
        out.append((r.upper() if up else r) if r else c); i += 1
    return "".join(out)


def convert(text, mode):
    if mode == "cyr":
        return to_cyr(text)
    if mode == "lat":
        return to_new_latin(text)
    return text

# ---------------------------------------------------------------- nazariya
THEORY_LESSONS = [
    {"id": 1, "grade": "5-6", "program": "PISA & TIMSS", "topic": "Kasrlar va foizlar",
     "title": "Kasr, ulush va foiz munosabati",
     "rule": "Butun miqdor 100% (yoki 1 butun) deb qabul qilinadi. Sonning p% qismini topish uchun sonni p/100 ga ko‘paytiring; qismiga ko‘ra butunni topish uchun qismni (p/100) ga bo‘ling.",
     "formula": "Qism = Butun × (p / 100)   |   Butun = Qism / (p / 100)",
     "tip": "Ketma-ket foiz o‘zgarishida ikkinchi foiz avvalgi natijadan emas, balki yangi qolgan miqdordan hisoblanadi."},
    {"id": 2, "grade": "5-6", "program": "PISA & TIMSS", "topic": "O‘lchov va geometriya",
     "title": "Perimetr, yuza va murakkab konturlar",
     "rule": "Murakkab shakllarni sodda to‘g‘ri to‘rtburchak yoki kvadratlarga ajrating yoki tashqi shakldan ichki bo‘shliqni ayirib tashlang.",
     "formula": "S = a × b   |   P = 2(a + b)",
     "tip": "Yo‘lakcha yoki hoshiya kengligi ikki tomondan qisqartirishini unutmang: yangi uzunlik = a - 2k."},
    {"id": 3, "grade": "7-8", "program": "PISA & TIMSS", "topic": "Algebra va tenglamalar",
     "title": "Chiziqli model, tenglama va harakat",
     "rule": "Noma’lum kattalikni x bilan belgilab, matndagi bog‘lanishni tenglama ko‘rinishiga keltiring. Bir xil o‘lchov birliklarida ishlang.",
     "formula": "S = v × t   |   To‘lov = Boshlang‘ich + (Tarif × Miqdor)",
     "tip": "Topilgan x qiymatini masala shartiga qo‘yib, mantiqan to‘g‘riligini tekshiring."},
    {"id": 4, "grade": "9-11", "program": "PISA & TIMSS", "topic": "Funksiyalar va modellashtirish",
     "title": "Chiziqli bog‘lanish va grafik tahlil",
     "rule": "y = kx + b ko‘rinishdagi bog‘lanishda b — boshlang‘ich qiymat (t = 0 da), k esa birlik vaqt yoki birlik o‘zgarishdagi o‘sish tezligidir.",
     "formula": "y(t) = b + k·t   |   k = (y₂ - y₁) / (t₂ - t₁)",
     "tip": "Grafik yoki jadvaldan qiymat o‘qiyotganda o‘qlar bo‘yicha shkala qadamiga e’tibor bering."},
    {"id": 5, "grade": "9-11", "program": "PISA & TIMSS", "topic": "Ehtimollik va statistika",
     "title": "Ehtimollik va ketma-ket tanlash",
     "rule": "Barcha teng imkoniyatli holatlar soni N va qulay holatlar soni m bo‘lsa, hodisa ehtimoli P(A) = m / N ga teng. Qaytarilmas tanlashda umumiy son har safar 1 taga kamayadi.",
     "formula": "P(A) = m / N   |   0 ≤ P(A) ≤ 1",
     "tip": "«Ikkalasi ham yaroqli» kabi ketma-ket holatlarda har bir bosqich ehtimolini ko‘paytiring."},
]

# 5–8-sinf mavzulari (taqdimot va videodarslar uchun): har bir mavzuda 8 ta bo‘lim
TOPIC_DECKS = json.loads(r'''[{"id": "s1", "grade": 5, "title": "5-sinf: Natural sonlar va amallar", "topic": "Natural sonlar va amallar", "file": "01_5-sinf_Natural_sonlar_va_amallar", "slides": [["Tushuncha", "Natural sonlar — sanoqda ishlatiladigan 1, 2, 3, … sonlaridir.", "Eng kichik natural son 1, eng kattasi yo‘q."], ["Asosiy qoida", "Qo‘shishda o‘rin almashtirish: a + b = b + a. Ko‘paytirishda ham: a · b = b · a.", "Guruhlash qonuni: (a + b) + c = a + (b + c)."], ["Muhim xossa", 
"Taqsimot qonuni: a · (b + c) = a · b + a · c.", "Bu qonun hisoblashni ancha yengillashtiradi."], ["Misol", "Hisoblang: 25 · 12 = 25 · (10 + 2) = 250 + 50 = 300.", "Ko‘paytuvchini qulay qismlarga ajratdik."], ["Ko‘p uchraydigan xato", "Hisoblash tartibini buzish: 3 + 4 · 5 ni (3 + 4) · 5 deb olish.", "To‘g‘ri tartib: avval ko‘paytirish, keyin qo‘shish: 3 + 20 = 23."], ["Hayotda qo‘llanishi", "Do‘konda bir xil narxdagi 12 ta daftarning narxini 10 ta va 2 ta daftarga ajratib hisoblash qulay.", 
"Bu taqsimot qonunining kundalik ko‘rinishi."], ["Mashqlar", "1) Hisoblang: 4 · 37 · 25.\n2) Hisoblang: 8 · 103.\n3) Hisoblang: 125 · 8 · 7.", "Javoblar: 1) 4 · 25 = 100, 100 · 37 = 3 700; 2) 824; 3) 7 000."], ["Eslab qoling", "Natural sonlar — sanoqda ishlatiladigan 1, 2, 3, … sonlaridir.", "Qo‘shishda o‘rin almashtirish: a + b = b + a. Ko‘paytirishda ham: a · b = b · a."]]}, {"id": "s2", "grade": 5, "title": "5-sinf: Bo‘linish belgilari", "topic": "Bo‘linish belgilari", "file": 
"02_5-sinf_Bolinish_belgilari", "slides": [["Tushuncha", "Son boshqa songa qoldiqsiz bo‘linsa, u shu songa bo‘linadi deyiladi.", "Masalan, 18 soni 3 ga bo‘linadi: 18 = 3 · 6."], ["Asosiy qoida", "2 ga bo‘linish: oxirgi raqam juft. 5 ga: oxirgi raqam 0 yoki 5. 10 ga: oxirgi raqam 0.", "Masalan, 340 soni 2, 5 va 10 ga bo‘linadi."], ["Muhim xossa", "3 ga bo‘linish: raqamlar yig‘indisi 3 ga bo‘linadi. 9 ga: raqamlar yig‘indisi 9 ga bo‘linadi.", "Raqamlar yig‘indisi 3 ga bo‘linsa, sonning o‘zi ham 3 
ga bo‘linadi."], ["Misol", "918 soni 9 ga bo‘linadimi? 9 + 1 + 8 = 18, 18 esa 9 ga bo‘linadi.", "Demak, 918 : 9 = 102."], ["Ko‘p uchraydigan xato", "918 soni 9 ga bo‘linadi, lekin 3 ga bo‘linmaydi deb o‘ylash.", "9 ga bo‘linadigan har qanday son 3 ga ham bo‘linadi, chunki 9 soni 3 ga bo‘linadi."], ["Hayotda qo‘llanishi", "36 ta o‘quvchini teng guruhlarga bo‘lish uchun 36 ning bo‘luvchilarini bilish kerak.", "Guruhlar soni 2, 3, 4, 6, 9, 12 yoki 18 bo‘lishi mumkin."], ["Mashqlar", "1) 4 520 
sonining 2, 3 va 5 ga bo‘linishini tekshiring.\n2) 135 soni 5 ga va 9 ga bo‘linadimi?\n3) 1*8 soni 9 ga bo‘linishi uchun * o‘rniga qaysi raqam kerak?", "Javoblar: 1) 2 ga va 5 ga bo‘linadi; 4 + 5 + 2 + 0 = 11, shuning uchun 3 ga bo‘linmaydi; 2) Ha: oxirgi raqam 5, 1 + 3 + 5 = 9; 3) 0 yoki 9: 108 va 198."], ["Eslab qoling", "Son boshqa songa qoldiqsiz bo‘linsa, u shu songa bo‘linadi deyiladi.", "2 ga bo‘linish: oxirgi raqam juft. 5 ga: oxirgi raqam 0 yoki 5. 10 ga: oxirgi raqam 0."]]}, {"id": 
"s3", "grade": 5, "title": "5-sinf: Oddiy kasrlar", "topic": "Oddiy kasrlar", "file": "03_5-sinf_Oddiy_kasrlar", "slides": [["Tushuncha", "Kasr butunning teng bo‘laklaridan bir nechtasini bildiradi va a/b ko‘rinishida yoziladi.", "Surat — olingan bo‘laklar, maxraj — butun nechta bo‘lakka bo‘lingani."], ["Asosiy qoida", "Maxrajlari bir xil kasrlar qo‘shilganda suratlar qo‘shiladi, maxraj o‘zgarmaydi: a/c + b/c = (a + b)/c.", "Ayirishda ham shunday."], ["Muhim xossa", "Kasr surat va maxrajini bir 
xil songa ko‘paytirsak yoki bo‘lsak, qiymati o‘zgarmaydi.", "Shu xossa kasrni qisqartirishda va umumiy maxrajga keltirishda ishlatiladi."], ["Misol", "Hisoblang: 3/8 + 1/4. Umumiy maxraj 8: 3/8 + 2/8 = 5/8.", "1/4 ni 2 ga kengaytirib, 2/8 oldik."], ["Ko‘p uchraydigan xato", "Kasrlarni qo‘shishda suratlarni ham, maxrajlarni ham qo‘shish: 1/2 + 1/3 = 2/5.", "To‘g‘risi: umumiy maxraj 6 ga keltiramiz, 3/6 + 2/6 = 5/6."], ["Hayotda qo‘llanishi", "Pirog 8 bo‘lakka bo‘linib, 3 bo‘lagi yeyilsa, 3/8 
qismi yeyilgan bo‘ladi.", "Qolgan qismi 5/8."], ["Mashqlar", "1) Hisoblang: 7/9 − 2/9.\n2) 5/12 + 1/12 ni hisoblang.\n3) 1/2 − 1/6 ni hisoblang.", "Javoblar: 1) 5/9; 2) 1/2; 3) 1/3."], ["Eslab qoling", "Kasr butunning teng bo‘laklaridan bir nechtasini bildiradi va a/b ko‘rinishida yoziladi.", "Maxrajlari bir xil kasrlar qo‘shilganda suratlar qo‘shiladi, maxraj o‘zgarmaydi: a/c + b/c = (a + b)/c."]]}, {"id": "s4", "grade": 5, "title": "5-sinf: O‘nli kasrlar", "topic": "O‘nli kasrlar", "file": 
"04_5-sinf_Onli_kasrlar", "slides": [["Tushuncha", "Maxraji 10, 100, 1 000 bo‘lgan kasr o‘nli kasr ko‘rinishida yoziladi: 3/10 = 0,3.", "Verguldan keyingi birinchi xona — o‘ndan bir, ikkinchisi — yuzdan bir."], ["Asosiy qoida", "Qo‘shish va ayirishda vergullar bir ustunga yoziladi.", "Masalan, 2,5 + 0,75 = 3,25."], ["Muhim xossa", "Ko‘paytirishda vergulga qaramay ko‘paytiramiz, keyin xonalar sonini sanab vergul qo‘yamiz.", "0,2 · 0,3: 2 · 3 = 6, ikki xona — 0,06."], ["Misol", "Hisoblang: 1,2 · 
0,5. 12 · 5 = 60, jami ikki xona bor.", "Javob: 0,60 = 0,6."], ["Ko‘p uchraydigan xato", "Ko‘paytirishda vergulni noto‘g‘ri qo‘yish: 0,2 · 0,3 = 0,6.", "To‘g‘risi 0,06: ko‘paytuvchilarda jami ikkita xona bor."], ["Hayotda qo‘llanishi", "Uzunlik va og‘irlik o‘lchovlari o‘nli kasrda yoziladi: 2,5 kg, 1,75 m.", "Masalan, 1,75 m = 175 sm."], ["Mashqlar", "1) Hisoblang: 4,8 : 0,2.\n2) 3,6 + 2,45 ni hisoblang.\n3) 2,5 · 0,4 ni hisoblang.", "Javoblar: 1) 48 : 2 = 24; 2) 6,05; 3) 1."], ["Eslab qoling", 
"Maxraji 10, 100, 1 000 bo‘lgan kasr o‘nli kasr ko‘rinishida yoziladi: 3/10 = 0,3.", "Qo‘shish va ayirishda vergullar bir ustunga yoziladi."]]}, {"id": "s5", "grade": 5, "title": "5-sinf: Foiz", "topic": "Foiz", "file": "05_5-sinf_Foiz", "slides": [["Tushuncha", "Foiz — sonning yuzdan bir ulushi. 1% = 1/100 = 0,01.", "25% = 25/100 = 1/4."], ["Asosiy qoida", "Sonning p foizini topish: son · p / 100.", "Masalan, 80 ning 15 foizi: 80 · 15 / 100 = 12."], ["Muhim xossa", "Foiz bo‘yicha sonni topish: 
qism · 100 / p.", "Agar 30% i 45 bo‘lsa, butun 45 · 100 / 30 = 150."], ["Misol", "Narxi 12 000 so‘m bo‘lgan mahsulotga 10% chegirma berildi.", "Chegirma 1 200 so‘m, yangi narx 10 800 so‘m."], ["Ko‘p uchraydigan xato", "Ketma-ket ikki chegirmani qo‘shib yuborish: 10% va yana 10% — jami 20%.", "Ikkinchi chegirma yangi narxdan olinadi: 100 → 90 → 81, jami 19%."], ["Hayotda qo‘llanishi", "Do‘konlardagi chegirmalar va bank foizlari foiz hisobiga asoslanadi.", "50 000 so‘mlik buyumga 20% chegirma — 
10 000 so‘m."], ["Mashqlar", "1) Sinfdagi 40 o‘quvchining 35% i a’lochi. Nechtasi a’lochi?\n2) 200 ning 15% ini toping.\n3) Qaysi sonning 20% i 60 ga teng?", "Javoblar: 1) 40 · 35 / 100 = 14 ta; 2) 30; 3) 300."], ["Eslab qoling", "Foiz — sonning yuzdan bir ulushi. 1% = 1/100 = 0,01.", "Sonning p foizini topish: son · p / 100."]]}, {"id": "s6", "grade": 5, "title": "5-sinf: Perimetr va yuza", "topic": "Perimetr va yuza", "file": "06_5-sinf_Perimetr_va_yuza", "slides": [["Tushuncha", "Perimetr — 
shakl barcha tomonlari uzunliklarining yig‘indisi. Yuza esa shakl egallagan sirt kattaligi.", "Perimetr sm da, yuza kvadrat sm da o‘lchanadi."], ["Asosiy qoida", "To‘g‘ri to‘rtburchak: P = 2(a + b), S = a · b. Kvadrat: P = 4a, S = a · a.", "a va b — qo‘shni tomonlar."], ["Muhim xossa", "Uchburchak yuzi: S = a · h / 2, bunda h — a tomonga tushirilgan balandlik.", "Ko‘pburchak yuzini bo‘laklarga bo‘lib ham topish mumkin."], ["Misol", "Tomonlari 8 sm va 5 sm bo‘lgan to‘g‘ri to‘rtburchak.", "P = 2 
· 13 = 26 sm, S = 40 sm²."], ["Ko‘p uchraydigan xato", "Perimetr bilan yuzani aralashtirish, perimetrni sm² da yozish.", "Perimetr uzunlik (sm), yuza esa kvadrat birlik (sm²) bilan o‘lchanadi."], ["Hayotda qo‘llanishi", "Xonaga gilam solish uchun yuza, devor bo‘ylab plintus uchun perimetr kerak.", "4 m × 3 m xonada yuza 12 m², perimetr 14 m."], ["Mashqlar", "1) Asosi 10 sm, balandligi 6 sm bo‘lgan uchburchak yuzini toping.\n2) Tomoni 7 sm bo‘lgan kvadratning perimetri va yuzini toping.\n3) Yuzi 
48 sm², bir tomoni 6 sm bo‘lgan to‘g‘ri to‘rtburchakning ikkinchi tomonini toping.", "Javoblar: 1) 10 · 6 / 2 = 30 sm²; 2) P = 28 sm, S = 49 sm²; 3) 8 sm."], ["Eslab qoling", "Perimetr — shakl barcha tomonlari uzunliklarining yig‘indisi. Yuza esa shakl egallagan sirt kattaligi.", "To‘g‘ri to‘rtburchak: P = 2(a + b), S = a · b. Kvadrat: P = 4a, S = a · a."]]}, {"id": "s7", "grade": 6, "title": "6-sinf: EKUB va EKUK", "topic": "EKUB va EKUK", "file": "07_6-sinf_EKUB_va_EKUK", "slides": 
[["Tushuncha", "Songa qoldiqsiz bo‘linadigan son uning bo‘luvchisi, shu songa qoldiqsiz bo‘linadigan son esa karralisi deyiladi.", "12 ning bo‘luvchilari: 1, 2, 3, 4, 6, 12."], ["Asosiy qoida", "EKUB — ikki sonning eng katta umumiy bo‘luvchisi. EKUK — eng kichik umumiy karralisi.", "Ikkalasini topishda sonlar tub ko‘paytuvchilarga ajratiladi."], ["Muhim xossa", "Muhim bog‘lanish: EKUB(a; b) · EKUK(a; b) = a · b.", "Bu tenglik tekshirish uchun qulay."], ["Misol", "12 = 2² · 3 va 18 = 2 · 3². 
EKUB = 2 · 3 = 6, EKUK = 2² · 3² = 36.", "Tekshiruv: 6 · 36 = 216 = 12 · 18."], ["Ko‘p uchraydigan xato", "EKUB berilgan sonlardan katta bo‘lishi mumkin deb o‘ylash.", "EKUB berilgan sonlardan katta bo‘lmaydi, EKUK esa ulardan kichik bo‘lmaydi."], ["Hayotda qo‘llanishi", "Ikki avtobus 12 va 18 daqiqada qaytsa, ular yana birga chiqishi uchun 36 daqiqa kerak.", "Bu EKUK ning amaliy qo‘llanishi."], ["Mashqlar", "1) 8 va 20 sonlarining EKUB va EKUK ini toping.\n2) 15 va 25 ning EKUB va EKUK ini 
toping.\n3) 24 va 36 ning EKUB ini toping.", "Javoblar: 1) EKUB = 4, EKUK = 40; 2) EKUB = 5, EKUK = 75; 3) 12."], ["Eslab qoling", "Songa qoldiqsiz bo‘linadigan son uning bo‘luvchisi, shu songa qoldiqsiz bo‘linadigan son esa karralisi deyiladi.", "EKUB — ikki sonning eng katta umumiy bo‘luvchisi. EKUK — eng kichik umumiy karralisi."]]}, {"id": "s8", "grade": 6, "title": "6-sinf: Nisbat va proporsiya", "topic": "Nisbat va proporsiya", "file": "08_6-sinf_Nisbat_va_proporsiya", "slides": 
[["Tushuncha", "Ikki sonning nisbati — ularning bo‘linmasi: a : b = a/b.", "Nisbatning ikkala hadini bir xil songa ko‘paytirish yoki bo‘lish mumkin."], ["Asosiy qoida", "Ikki nisbatning tengligi proporsiya deyiladi: a : b = c : d.", "a va d — chetki hadlar, b va c — o‘rta hadlar."], ["Muhim xossa", "Asosiy xossa: a · d = b · c.", "Noma’lum hadni shu xossa bilan topamiz."], ["Misol", "3 kg olma 12 000 so‘m tursa, 5 kg olma necha so‘m? 3 : 12 000 = 5 : x.", "x = 12 000 · 5 / 3 = 20 000 so‘m."], 
["Ko‘p uchraydigan xato", "To‘g‘ri proporsionallikni teskari proporsionallik bilan aralashtirish.", "Kilogramm ko‘paysa, narx ham ko‘payadi — bu to‘g‘ri proporsionallik."], ["Hayotda qo‘llanishi", "Retseptdagi masalliqlar mehmonlar soniga qarab proporsiya bilan o‘zgartiriladi.", "4 kishiga 200 g un kerak bo‘lsa, 6 kishiga 300 g kerak."], ["Mashqlar", "1) x : 4 = 9 : 6 proporsiyada x ni toping.\n2) 2 : 5 = x : 20 da x ni toping.\n3) 36 ni 1 : 2 nisbatda bo‘ling.", "Javoblar: 1) x = 4 · 9 / 6 = 
6; 2) 8; 3) 12 va 24."], ["Eslab qoling", "Ikki sonning nisbati — ularning bo‘linmasi: a : b = a/b.", "Ikki nisbatning tengligi proporsiya deyiladi: a : b = c : d."]]}, {"id": "s9", "grade": 6, "title": "6-sinf: Butun sonlar", "topic": "Butun sonlar", "file": "09_6-sinf_Butun_sonlar", "slides": [["Tushuncha", "Natural sonlar, ularga qarama-qarshi sonlar va nol butun sonlarni tashkil qiladi.", "Son o‘qida musbat sonlar o‘ngda, manfiylar chapda joylashadi."], ["Asosiy qoida", "Sonning moduli — 
uning noldan masofasi: |−5| = 5, |5| = 5.", "Qarama-qarshi sonlarning moduli teng."], ["Muhim xossa", "Ishorasi bir xil sonlar qo‘shilsa, modullar qo‘shiladi va umumiy ishora yoziladi. Ishorasi har xil bo‘lsa, katta moduldan kichigi ayiriladi.", "Ayirish — qarama-qarshi sonni qo‘shish: a − b = a + (−b)."], ["Misol", "Hisoblang: −7 + 3. Modullar 7 va 3, farqi 4, katta modul manfiy.", "Javob: −4."], ["Ko‘p uchraydigan xato", "Ikki manfiy sonni qo‘shganda natijani musbat deb olish: −3 + (−4) = 
7.", "To‘g‘risi −7: ishorasi bir xil sonlarning modullari qo‘shiladi, ishora saqlanadi."], ["Hayotda qo‘llanishi", "Nol dan past harorat, qarz va balans hisobida manfiy sonlar ishlatiladi.", "−5 °C dan 8 °C ga isish 13 daraja o‘zgarishdir."], ["Mashqlar", "1) Hisoblang: −2 − 5.\n2) −6 + 10 ni hisoblang.\n3) 3 − 9 ni hisoblang.", "Javoblar: 1) −2 + (−5) = −7; 2) 4; 3) −6."], ["Eslab qoling", "Natural sonlar, ularga qarama-qarshi sonlar va nol butun sonlarni tashkil qiladi.", "Sonning moduli — 
uning noldan masofasi: |−5| = 5, |5| = 5."]]}, {"id": "s10", "grade": 6, "title": "6-sinf: Ratsional sonlar", "topic": "Ratsional sonlar", "file": "10_6-sinf_Ratsional_sonlar", "slides": [["Tushuncha", "Ratsional son — m/n ko‘rinishida yozish mumkin bo‘lgan son (m butun, n natural).", "Butun sonlar, kasrlar va o‘nli kasrlar ratsional sonlardir."], ["Asosiy qoida", "Qo‘shish va ayirishda kasrlar umumiy maxrajga keltiriladi. Ko‘paytirishda suratlar va maxrajlar ko‘paytiriladi.", "Bo‘lishda 
ikkinchi kasr teskarisiga almashtirilib ko‘paytiriladi."], ["Muhim xossa", "Ko‘paytma ishorasi: bir xil ishorali ko‘paytuvchilar — musbat, har xil ishorali — manfiy.", "Bo‘lishda ham shunday."], ["Misol", "Hisoblang: (−2/3) · (3/4) = −6/12 = −1/2.", "Avval ishora, keyin qisqartirish."], ["Ko‘p uchraydigan xato", "Kasrlarni bo‘lishda ikkinchi kasrni teskarilamaslik.", "1/2 : 1/4 = 1/2 · 4/1 = 2."], ["Hayotda qo‘llanishi", "Retsept va o‘lchamlarda kasrli miqdorlarni qo‘shish va bo‘lishga to‘g‘ri 
keladi.", "3/4 litr sutni 1/4 litrlik stakanlarga quysak, 3 ta stakan bo‘ladi."], ["Mashqlar", "1) Hisoblang: (1/2) : (−1/4).\n2) (−1/2) + 3/4 ni hisoblang.\n3) (−3/5) · (−10/9) ni hisoblang.", "Javoblar: 1) (1/2) · (−4) = −2; 2) 1/4; 3) 2/3."], ["Eslab qoling", "Ratsional son — m/n ko‘rinishida yozish mumkin bo‘lgan son (m butun, n natural).", "Qo‘shish va ayirishda kasrlar umumiy maxrajga keltiriladi. Ko‘paytirishda suratlar va maxrajlar ko‘paytiriladi."]]}, {"id": "s11", "grade": 6, "title": 
"6-sinf: Koordinatalar tekisligi", "topic": "Koordinatalar tekisligi", "file": "11_6-sinf_Koordinatalar_tekisligi", "slides": [["Tushuncha", "Ikki o‘zaro perpendikulyar son o‘qi koordinatalar tekisligini hosil qiladi: gorizontal — abssissa (x), vertikal — ordinata (y) o‘qi.", "Kesishish nuqtasi — koordinata boshi O(0; 0)."], ["Asosiy qoida", "Nuqta ikki son bilan beriladi: A(x; y). Avval x, keyin y yoziladi.", "x bo‘yicha o‘ngga yoki chapga, y bo‘yicha yuqoriga yoki pastga siljiladi."], ["Muhim 
xossa", "Tekislik to‘rt chorakka bo‘linadi. I chorakda x > 0, y > 0; II da x < 0, y > 0.", "III da x < 0, y < 0; IV da x > 0, y < 0."], ["Misol", "A(−3; 2) nuqta II chorakda yotadi, chunki x manfiy, y musbat.", "Chizish: 3 qadam chapga, 2 qadam yuqoriga."], ["Ko‘p uchraydigan xato", "A(x; y) da koordinatalar tartibini almashtirish: (2; 5) o‘rniga (5; 2).", "Avval x (gorizontal), keyin y (vertikal) yoziladi."], ["Hayotda qo‘llanishi", "Xarita, shaxmat va kompyuter o‘yinlarida joy ikki koordinata 
bilan beriladi.", "Shaxmatdagi \"e4\" ham ikki koordinata."], ["Mashqlar", "1) B(4; −1) nuqta qaysi chorakda?\n2) C(−2; −5) nuqta qaysi chorakda?\n3) x o‘qida yotuvchi nuqtaning ordinatasi nimaga teng?", "Javoblar: 1) IV chorakda; 2) III chorakda; 3) 0."], ["Eslab qoling", "Ikki o‘zaro perpendikulyar son o‘qi koordinatalar tekisligini hosil qiladi: gorizontal — abssissa (x), vertikal — ordinata (y) o‘qi.", "Nuqta ikki son bilan beriladi: A(x; y). Avval x, keyin y yoziladi."]]}, {"id": "s12", 
"grade": 6, "title": "6-sinf: Aylana va doira", "topic": "Aylana va doira", "file": "12_6-sinf_Aylana_va_doira", "slides": [["Tushuncha", "Aylana — markazdan teng uzoqlikdagi nuqtalar to‘plami. Doira esa aylana bilan chegaralangan yuza.", "Radius r — markazdan aylanagacha masofa, diametr d = 2r."], ["Asosiy qoida", "Aylana uzunligi: C = 2πr. Doira yuzi: S = πr².", "Hisoblashda π ≈ 3,14 olinadi."], ["Muhim xossa", "Aylana uzunligining diametriga nisbati barcha aylanalar uchun bir xil va π ga 
teng.", "C / d = π."], ["Misol", "Radiusi 5 sm bo‘lgan aylana uzunligi: C = 2 · 3,14 · 5 = 31,4 sm.", "Shu doiraning yuzi: S = 3,14 · 25 = 78,5 sm²."], ["Ko‘p uchraydigan xato", "Radius bilan diametrni adashtirish: yuzni π · d² deb hisoblash.", "To‘g‘risi S = π · r², bunda r = d / 2."], ["Hayotda qo‘llanishi", "G‘ildirak bir marta aylanganda bosib o‘tadigan yo‘l aylana uzunligiga teng.", "Radiusi 30 sm g‘ildirak uchun C = 2 · 3,14 · 30 = 188,4 sm."], ["Mashqlar", "1) Diametri 20 sm bo‘lgan 
doira yuzini toping.\n2) Radiusi 3 sm bo‘lgan doira yuzini toping.\n3) Aylana uzunligi 62,8 sm. Radiusini toping.", "Javoblar: 1) r = 10, S = 3,14 · 100 = 314 sm²; 2) 28,26 sm²; 3) 10 sm."], ["Eslab qoling", "Aylana — markazdan teng uzoqlikdagi nuqtalar to‘plami. Doira esa aylana bilan chegaralangan yuza.", "Aylana uzunligi: C = 2πr. Doira yuzi: S = πr²."]]}, {"id": "s13", "grade": 7, "title": "7-sinf: Daraja", "topic": "Daraja", "file": "13_7-sinf_Daraja", "slides": [["Tushuncha", "Natural 
ko‘rsatkichli daraja: a^n = a · a · … · a (n ta ko‘paytuvchi). a — asos, n — ko‘rsatkich.", "Masalan, 2^4 = 16."], ["Asosiy qoida", "Ko‘paytirishda ko‘rsatkichlar qo‘shiladi: a^m · a^n = a^(m+n). Bo‘lishda ayiriladi: a^m : a^n = a^(m−n).", "Asoslar bir xil bo‘lishi shart."], ["Muhim xossa", "Darajani darajaga ko‘tarishda ko‘rsatkichlar ko‘paytiriladi: (a^m)^n = a^(mn).", "a^0 = 1 (a ≠ 0)."], ["Misol", "Hisoblang: 3^2 · 3^3 = 3^5 = 243.", "Ko‘rsatkichlar qo‘shildi: 2 + 3 = 5."], ["Ko‘p 
uchraydigan xato", "Ko‘paytirishda ko‘rsatkichlarni ko‘paytirish: 2^3 · 2^2 = 2^6.", "To‘g‘risi: ko‘rsatkichlar qo‘shiladi, 2^5 = 32."], ["Hayotda qo‘llanishi", "Katta sonlar darajalar bilan qisqa yoziladi: 10^6 = 1 000 000.", "Kvadrat yuzi tomonning ikkinchi darajasi, kub hajmi uchinchi darajasi."], ["Mashqlar", "1) Soddalashtiring: (2^3)^2 : 2^4.\n2) 5^2 · 5 ni hisoblang.\n3) (3^2)^3 : 3^4 ni hisoblang.", "Javoblar: 1) 2^6 : 2^4 = 2^2 = 4; 2) 125; 3) 9."], ["Eslab qoling", "Natural 
ko‘rsatkichli daraja: a^n = a · a · … · a (n ta ko‘paytuvchi). a — asos, n — ko‘rsatkich.", "Ko‘paytirishda ko‘rsatkichlar qo‘shiladi: a^m · a^n = a^(m+n). Bo‘lishda ayiriladi: a^m : a^n = a^(m−n)."]]}, {"id": "s14", "grade": 7, "title": "7-sinf: Ko‘phadlar", "topic": "Ko‘phadlar", "file": "14_7-sinf_Kophadlar", "slides": [["Tushuncha", "Birhad — son va o‘zgaruvchilar ko‘paytmasi (masalan, 3x²y). Ko‘phad — birhadlar yig‘indisi.", "Hadlari o‘xshash bo‘lsa, ularni ixchamlash mumkin."], ["Asosiy 
qoida", "O‘xshash hadlar faqat koeffitsiyenti bilan farq qiladi. Ularni qo‘shishda koeffitsiyentlar qo‘shiladi.", "5x² + 2x² = 7x²."], ["Muhim xossa", "Ko‘phadni ko‘phadga ko‘paytirishda har bir hadni har bir hadga ko‘paytirib, o‘xshashlarini ixchamlaymiz.", "(a + b)(c + d) = ac + ad + bc + bd."], ["Misol", "(x + 2)(x + 3) = x² + 3x + 2x + 6 = x² + 5x + 6.", "3x va 2x o‘xshash hadlar sifatida qo‘shildi."], ["Ko‘p uchraydigan xato", "O‘xshash bo‘lmagan hadlarni qo‘shish: 2x + 3x² = 5x³.", "Faqat 
o‘xshash hadlar ixchamlanadi."], ["Hayotda qo‘llanishi", "To‘g‘ri to‘rtburchak yuzini ifodalashda (x + 3)(x + 2) kabi ko‘paytmalar uchraydi.", "Tomonlari x + 3 va x + 2 bo‘lsa, yuz x² + 5x + 6."], ["Mashqlar", "1) (2x − 1)(x + 4) ni ko‘paytiring.\n2) 3x + 5x − 2x ni ixchamlang.\n3) (x − 3)(x + 3) ni ko‘paytiring.", "Javoblar: 1) 2x² + 8x − x − 4 = 2x² + 7x − 4; 2) 6x; 3) x² − 9."], ["Eslab qoling", "Birhad — son va o‘zgaruvchilar ko‘paytmasi (masalan, 3x²y). Ko‘phad — birhadlar yig‘indisi.", 
"O‘xshash hadlar faqat koeffitsiyenti bilan farq qiladi. Ularni qo‘shishda koeffitsiyentlar qo‘shiladi."]]}, {"id": "s15", "grade": 7, "title": "7-sinf: Qisqa ko‘paytirish formulalari", "topic": "Qisqa ko‘paytirish formulalari", "file": "15_7-sinf_Qisqa_kopaytirish_formulalari", "slides": [["Tushuncha", "Ba’zi ko‘paytmalar uchun tayyor formulalar bor, ular hisoblashni tezlashtiradi.", "Formulalarni yodlab olish kifoya."], ["Asosiy qoida", "(a + b)² = a² + 2ab + b². (a − b)² = a² − 2ab + b².", 
"O‘rtadagi had — ikkilangan ko‘paytma."], ["Muhim xossa", "a² − b² = (a − b)(a + b) — kvadratlar ayirmasi.", "Ko‘paytuvchilarga ajratishda ko‘p ishlatiladi."], ["Misol", "Hisoblang: 51² = (50 + 1)² = 2 500 + 100 + 1 = 2 601.", "Qulay songa ajratdik."], ["Ko‘p uchraydigan xato", "(a + b)² ni a² + b² deb yozish.", "O‘rtadagi 2ab hadini tushirib qoldirmang: (a + b)² = a² + 2ab + b²."], ["Hayotda qo‘llanishi", "Katta sonlarni tez kvadratga ko‘tarish mumkin: 49² = (50 − 1)².", "49² = 2 500 − 100 + 1 
= 2 401."], ["Mashqlar", "1) Hisoblang: 99 · 101.\n2) (x + 4)² ni yoying.\n3) 103 · 97 ni hisoblang.", "Javoblar: 1) (100 − 1)(100 + 1) = 10 000 − 1 = 9 999; 2) x² + 8x + 16; 3) 9 991."], ["Eslab qoling", "Ba’zi ko‘paytmalar uchun tayyor formulalar bor, ular hisoblashni tezlashtiradi.", "(a + b)² = a² + 2ab + b². (a − b)² = a² − 2ab + b²."]]}, {"id": "s16", "grade": 7, "title": "7-sinf: Chiziqli tenglama", "topic": "Chiziqli tenglama", "file": "16_7-sinf_Chiziqli_tenglama", "slides": 
[["Tushuncha", "ax + b = c ko‘rinishidagi tenglama chiziqli tenglama deyiladi. Yechish — noma’lumning tenglikni to‘g‘ri qiladigan qiymatini topish.", "Bu qiymat tenglama ildizi deyiladi."], ["Asosiy qoida", "Tenglikning ikki tomoniga bir xil son qo‘shsak yoki ayirsak, tenglik buzilmaydi. Noldan farqli songa ko‘paytirish yoki bo‘lish ham mumkin.", "Hadni ishorasini almashtirib, narigi tomonga o‘tkazamiz."], ["Muhim xossa", "Noma’lumli hadlarni bir tomonga, sonlarni ikkinchi tomonga o‘tkazamiz, 
so‘ng x oldidagi koeffitsiyentga bo‘lamiz.", "Oxirida tekshirib ko‘ramiz."], ["Misol", "3x + 5 = 20. 3x = 15, x = 5.", "Tekshiruv: 3 · 5 + 5 = 20."], ["Ko‘p uchraydigan xato", "Hadni narigi tomonga o‘tkazganda ishorasini o‘zgartirmaslik.", "x + 5 = 12 dan x = 12 − 5 = 7."], ["Hayotda qo‘llanishi", "Taksi yoki tarif narxi doimiy va o‘zgaruvchan qismdan iborat: 5 + 2x.", "Jami 25 bo‘lsa, 5 + 2x = 25 dan x = 10."], ["Mashqlar", "1) 7x − 4 = 2x + 11 tenglamani yeching.\n2) 2x + 7 = 19 tenglamani 
yeching.\n3) 5(x − 1) = 20 tenglamani yeching.", "Javoblar: 1) 5x = 15, x = 3; 2) 6; 3) 5."], ["Eslab qoling", "ax + b = c ko‘rinishidagi tenglama chiziqli tenglama deyiladi. Yechish — noma’lumning tenglikni to‘g‘ri qiladigan qiymatini topish.", "Tenglikning ikki tomoniga bir xil son qo‘shsak yoki ayirsak, tenglik buzilmaydi. Noldan farqli songa ko‘paytirish yoki bo‘lish ham mumkin."]]}, {"id": "s17", "grade": 7, "title": "7-sinf: Chiziqli funksiya", "topic": "Chiziqli funksiya", "file": 
"17_7-sinf_Chiziqli_funksiya", "slides": [["Tushuncha", "y = kx + b ko‘rinishidagi funksiya chiziqli funksiya deyiladi. Uning grafigi — to‘g‘ri chiziq.", "k — burchak koeffitsiyenti, b — y o‘qini kesish ordinatasi."], ["Asosiy qoida", "k > 0 bo‘lsa, funksiya o‘sadi; k < 0 bo‘lsa, kamayadi.", "k = 0 bo‘lsa, grafik x o‘qiga parallel."], ["Muhim xossa", "Grafikni chizish uchun ikkita nuqta yetarli. Masalan, koordinata o‘qlari bilan kesishish nuqtalari.", "x = 0 va y = 0 deb qo‘yib topamiz."], 
["Misol", "y = 2x − 4: x = 0 da y = −4; y = 0 da x = 2.", "Grafik (0; −4) va (2; 0) nuqtalardan o‘tadi."], ["Ko‘p uchraydigan xato", "b ni burchak koeffitsiyenti deb o‘ylash.", "y = kx + b da k — og‘ishni, b — y o‘qini kesish nuqtasini bildiradi."], ["Hayotda qo‘llanishi", "Tezlik doimiy bo‘lsa, yo‘l va vaqt orasidagi bog‘lanish chiziqli: s = vt.", "v = 60 km/soat bo‘lsa, s = 60t."], ["Mashqlar", "1) y = −x + 3 funksiya o‘suvchimi yoki kamayuvchimi?\n2) y = 3x − 2 da x = 4 bo‘lsa, y ni 
toping.\n3) y = 2x + 1 grafigi y o‘qini qayerda kesadi?", "Javoblar: 1) k = −1 < 0, demak kamayuvchi; 2) 10; 3) (0; 1) nuqtada."], ["Eslab qoling", "y = kx + b ko‘rinishidagi funksiya chiziqli funksiya deyiladi. Uning grafigi — to‘g‘ri chiziq.", "k > 0 bo‘lsa, funksiya o‘sadi; k < 0 bo‘lsa, kamayadi."]]}, {"id": "s18", "grade": 7, "title": "7-sinf: Tenglamalar sistemasi", "topic": "Tenglamalar sistemasi", "file": "18_7-sinf_Tenglamalar_sistemasi", "slides": [["Tushuncha", "Ikki noma’lumli 
ikkita tenglamaning birgalikdagi yechimi tenglamalar sistemasi deyiladi.", "Yechim — ikkala tenglamani ham to‘g‘ri qiladigan (x; y) juftlik."], ["Asosiy qoida", "O‘rniga qo‘yish usuli: bir noma’lumni ikkinchisi orqali ifodalab, boshqa tenglamaga qo‘yamiz.", "Qo‘shish usuli: tenglamalarni qo‘shib yoki ayirib, bitta noma’lumni yo‘qotamiz."], ["Muhim xossa", "Ba’zan tenglamani biror songa ko‘paytirib, koeffitsiyentlarni tenglashtirish kerak bo‘ladi.", "Shundan keyin qo‘shish usuli qo‘llanadi."], 
["Misol", "x + y = 7 va x − y = 3. Qo‘shsak 2x = 10, x = 5, y = 2.", "Tekshiruv: 5 + 2 = 7, 5 − 2 = 3."], ["Ko‘p uchraydigan xato", "Tenglamalarni qo‘shganda faqat bir tomonini qo‘shib, ikkinchisini unutish.", "Ikkala tomon ham birgalikda qo‘shiladi."], ["Hayotda qo‘llanishi", "Narxlarni topishda: 2 daftar + 1 qalam = 7, 1 daftar + 1 qalam = 5 (ming so‘m).", "Ayirsak, daftar 2, qalam 3 ming so‘m bo‘ladi."], ["Mashqlar", "1) x + 2y = 8 va x − y = 2 sistemani yeching.\n2) x + y = 10, x − y = 4 ni 
yeching.\n3) 2x + y = 11, x + y = 7 ni yeching.", "Javoblar: 1) ayirsak 3y = 6, y = 2, x = 4; 2) x = 7, y = 3; 3) x = 4, y = 3."], ["Eslab qoling", "Ikki noma’lumli ikkita tenglamaning birgalikdagi yechimi tenglamalar sistemasi deyiladi.", "O‘rniga qo‘yish usuli: bir noma’lumni ikkinchisi orqali ifodalab, boshqa tenglamaga qo‘yamiz."]]}, {"id": "s19", "grade": 8, "title": "8-sinf: Kvadrat ildiz", "topic": "Kvadrat ildiz", "file": "19_8-sinf_Kvadrat_ildiz", "slides": [["Tushuncha", "Kvadrati a 
ga teng bo‘lgan manfiy bo‘lmagan son a ning arifmetik kvadrat ildizi deyiladi: √a.", "√49 = 7, chunki 7² = 49."], ["Asosiy qoida", "Ildiz faqat a ≥ 0 uchun mavjud. √(a²) = |a|.", "Masalan, √((−3)²) = 3."], ["Muhim xossa", "√(ab) = √a · √b va √(a/b) = √a / √b (a ≥ 0, b > 0).", "Yig‘indining ildizi ildizlar yig‘indisiga teng emas."], ["Misol", "√72 = √(36 · 2) = 6√2.", "Kvadrat bo‘lgan ko‘paytuvchi ildiz ostidan chiqarildi."], ["Ko‘p uchraydigan xato", "√(9 + 16) ni √9 + √16 = 7 deb hisoblash.", 
"√25 = 5. Yig‘indining ildizi ildizlar yig‘indisiga teng emas."], ["Hayotda qo‘llanishi", "Kvadrat maydonning tomonini topish: yuzi 81 m² bo‘lsa, tomoni √81 = 9 m.", "Pifagor teoremasida ham kvadrat ildiz ishlatiladi."], ["Mashqlar", "1) Hisoblang: √(16 · 25).\n2) √(49 · 4) ni hisoblang.\n3) √50 ni soddalashtiring.", "Javoblar: 1) 4 · 5 = 20; 2) 14; 3) 5√2."], ["Eslab qoling", "Kvadrati a ga teng bo‘lgan manfiy bo‘lmagan son a ning arifmetik kvadrat ildizi deyiladi: √a.", "Ildiz faqat a ≥ 0 
uchun mavjud. √(a²) = |a|."]]}, {"id": "s20", "grade": 8, "title": "8-sinf: Kvadrat tenglama", "topic": "Kvadrat tenglama", "file": "20_8-sinf_Kvadrat_tenglama", "slides": [["Tushuncha", "ax² + bx + c = 0 (a ≠ 0) ko‘rinishidagi tenglama kvadrat tenglama deyiladi.", "Ildizlar soni diskriminantga bog‘liq."], ["Asosiy qoida", "Diskriminant D = b² − 4ac. D > 0 bo‘lsa, ikkita ildiz; D = 0 bo‘lsa, bitta; D < 0 bo‘lsa, ildiz yo‘q.", "Ildizlar: x = (−b ± √D) / (2a)."], ["Muhim xossa", "Viyet teoremasi: 
x1 + x2 = −b/a, x1 · x2 = c/a.", "Ildizlarni tez tekshirishga yordam beradi."], ["Misol", "x² − 5x + 6 = 0: D = 25 − 24 = 1, x = (5 ± 1)/2, ildizlar 3 va 2.", "Tekshiruv: 3 + 2 = 5, 3 · 2 = 6."], ["Ko‘p uchraydigan xato", "Diskriminantda ishoralarni adashtirish: (−3)² ni −9 deb olish.", "Manfiy sonning kvadrati musbat: (−3)² = 9."], ["Hayotda qo‘llanishi", "Maydon va harakat masalalari ko‘pincha kvadrat tenglamaga keladi.", "Tomonlari x va x + 2 bo‘lgan to‘g‘ri to‘rtburchak yuzi 15 bo‘lsa, x² + 
2x − 15 = 0 va x = 3."], ["Mashqlar", "1) x² + 2x − 8 = 0 tenglamani yeching.\n2) x² − 9 = 0 tenglamani yeching.\n3) x² − 6x + 9 = 0 tenglamani yeching.", "Javoblar: 1) D = 36, x = 2 va x = −4; 2) x = 3 va x = −3; 3) D = 0, x = 3."], ["Eslab qoling", "ax² + bx + c = 0 (a ≠ 0) ko‘rinishidagi tenglama kvadrat tenglama deyiladi.", "Diskriminant D = b² − 4ac. D > 0 bo‘lsa, ikkita ildiz; D = 0 bo‘lsa, bitta; D < 0 bo‘lsa, ildiz yo‘q."]]}, {"id": "s21", "grade": 8, "title": "8-sinf: Pifagor 
teoremasi", "topic": "Pifagor teoremasi", "file": "21_8-sinf_Pifagor_teoremasi", "slides": [["Tushuncha", "To‘g‘ri burchakli uchburchakda to‘g‘ri burchak qarshisidagi tomon gipotenuza, qolganlari katetlar deyiladi.", "Gipotenuza eng katta tomon."], ["Asosiy qoida", "Pifagor teoremasi: c² = a² + b², bunda c — gipotenuza.", "Katetni topish: a = √(c² − b²)."], ["Muhim xossa", "Teskari teorema: tomonlar a² + b² = c² ni qanoatlantirsa, uchburchak to‘g‘ri burchakli.", "Pifagor uchliklari: 3, 4, 5; 5, 
12, 13; 8, 15, 17."], ["Misol", "Katetlari 6 va 8 bo‘lsa, c² = 36 + 64 = 100, c = 10.", "Bu 3, 4, 5 uchligining ikki baravar kattasi."], ["Ko‘p uchraydigan xato", "Gipotenuzani katetlar yig‘indisi deb olish: c = a + b.", "To‘g‘risi c² = a² + b²."], ["Hayotda qo‘llanishi", "Narvonni devorga tayashda yoki televizor diagonalini topishda ishlatiladi.", "Devorga tayalgan 5 m narvonning tagi devordan 3 m uzoqda bo‘lsa, u 4 m balandlikka yetadi."], ["Mashqlar", "1) Gipotenuza 13, bir katet 5 bo‘lsa, 
ikkinchi katetni toping.\n2) Katetlari 9 va 12 bo‘lsa, gipotenuzani toping.\n3) Gipotenuza 10, bir katet 6. Ikkinchi katetni toping.", "Javoblar: 1) √(169 − 25) = 12; 2) 15; 3) 8."], ["Eslab qoling", "To‘g‘ri burchakli uchburchakda to‘g‘ri burchak qarshisidagi tomon gipotenuza, qolganlari katetlar deyiladi.", "Pifagor teoremasi: c² = a² + b², bunda c — gipotenuza."]]}, {"id": "s22", "grade": 8, "title": "8-sinf: O‘xshash uchburchaklar", "topic": "O‘xshash uchburchaklar", "file": 
"22_8-sinf_Oxshash_uchburchaklar", "slides": [["Tushuncha", "Burchaklari mos ravishda teng, mos tomonlari proporsional bo‘lgan uchburchaklar o‘xshash deyiladi.", "Belgisi: ABC ∼ A1B1C1."], ["Asosiy qoida", "O‘xshashlik koeffitsiyenti k — mos tomonlar nisbati. Perimetrlar nisbati k ga, yuzlar nisbati k² ga teng.", "Bu ikki nisbatni adashtirmaslik muhim."], ["Muhim xossa", "O‘xshashlik belgilari: ikki burchak bo‘yicha; ikki tomon va ular orasidagi burchak bo‘yicha; uch tomon bo‘yicha.", 
"Ko‘pincha birinchi belgi qulay."], ["Misol", "k = 2 bo‘lsa va kichik uchburchak yuzi 5 sm² bo‘lsa, kattasiniki 5 · 4 = 20 sm².", "Yuz k² marta ortadi."], ["Ko‘p uchraydigan xato", "Yuzlar nisbatini o‘xshashlik koeffitsiyentiga teng deb olish.", "Yuzlar nisbati k² ga teng."], ["Hayotda qo‘llanishi", "Xarita va maketlar o‘xshashlik asosida chiziladi, masalan, masshtab 1 : 100.", "Xaritada 2 sm bo‘lsa, haqiqatda 200 sm = 2 m."], ["Mashqlar", "1) Mos tomonlar 3 sm va 9 sm. Kichik uchburchak 
perimetri 10 sm. Kattasini toping.\n2) k = 3, kichik uchburchak yuzi 4 sm². Kattasining yuzi?\n3) Mos tomonlar 4 va 6, kichik perimetr 12. Katta perimetr?", "Javoblar: 1) k = 3, perimetr 30 sm; 2) 36 sm²; 3) 18."], ["Eslab qoling", "Burchaklari mos ravishda teng, mos tomonlari proporsional bo‘lgan uchburchaklar o‘xshash deyiladi.", "O‘xshashlik koeffitsiyenti k — mos tomonlar nisbati. Perimetrlar nisbati k ga, yuzlar nisbati k² ga teng."]]}, {"id": "s23", "grade": 8, "title": "8-sinf: 
Statistika", "topic": "Statistika", "file": "23_8-sinf_Statistika", "slides": [["Tushuncha", "Statistika ma’lumotlarni yig‘ish, tartiblash va tahlil qilish bilan shug‘ullanadi.", "Ma’lumotlar jadval va diagrammada beriladi."], ["Asosiy qoida", "O‘rta arifmetik — barcha qiymatlar yig‘indisining ularning soniga nisbati. Moda — eng ko‘p uchraydigan qiymat.", "Bu uchala ko‘rsatkich ma’lumotni turlicha tavsiflaydi."], ["Muhim xossa", "Mediana — tartiblangan qatorning o‘rtasidagi son. Juft sondagi 
qiymatda ikki o‘rtadagi sonning o‘rtachasi olinadi.", "Qator avval o‘sish tartibida yoziladi."], ["Misol", "3, 5, 5, 7, 10 ma’lumotlari: o‘rtacha 30/5 = 6, moda 5, mediana 5.", "Uchalasi har doim ham teng bo‘lmaydi."], ["Ko‘p uchraydigan xato", "Medianani qatorni tartiblamasdan topish.", "Avval qiymatlar o‘sish tartibida yoziladi."], ["Hayotda qo‘llanishi", "Sinfdagi baholarning o‘rtachasi o‘quv natijasini baholashga yordam beradi.", "Do‘kon eng ko‘p sotiladigan o‘lchamni (modani) hisobga olib 
buyurtma beradi."], ["Mashqlar", "1) 2, 4, 4, 6 qatorining o‘rtachasi, modasi va medianasini toping.\n2) 1, 3, 3, 5, 8 qatorning o‘rtachasini toping.\n3) 2, 9, 4, 7 qatorning medianasini toping.", "Javoblar: 1) 4; 4; 4; 2) 4; 3) 5,5."], ["Eslab qoling", "Statistika ma’lumotlarni yig‘ish, tartiblash va tahlil qilish bilan shug‘ullanadi.", "O‘rta arifmetik — barcha qiymatlar yig‘indisining ularning soniga nisbati. Moda — eng ko‘p uchraydigan qiymat."]]}, {"id": "s24", "grade": 8, "title": 
"8-sinf: Ehtimollik", "topic": "Ehtimollik", "file": "24_8-sinf_Ehtimollik", "slides": [["Tushuncha", "Tasodifiy hodisa tajriba natijasida bo‘lishi ham, bo‘lmasligi ham mumkin. Ehtimollik 0 dan 1 gacha bo‘ladi.", "Mumkin bo‘lmagan hodisa ehtimoli 0, muqarrar hodisaniki 1."], ["Asosiy qoida", "Klassik ta’rif: P = m / n, bunda m — qulay holatlar, n — barcha teng imkoniyatli holatlar soni.", "Holatlar teng imkoniyatli bo‘lishi shart."], ["Muhim xossa", "Qarama-qarshi hodisalar ehtimollari 
yig‘indisi 1: P(A) + P(A emas) = 1.", "Ba’zan \"bo‘lmaydi\" hodisasini hisoblash osonroq."], ["Misol", "Qutida 3 ta qizil va 5 ta ko‘k shar bor. Qizil shar chiqish ehtimoli 3/8.", "Hammasi bo‘lib 8 ta natija bor."], ["Ko‘p uchraydigan xato", "Ehtimollikni 1 dan katta deb olish: \"5 tadan 3 tasi\" ni 5/3 deb yozish.", "To‘g‘risi 3/5: qulay holatlar suratda, barcha holatlar maxrajda."], ["Hayotda qo‘llanishi", "Ob-havo bashorati va o‘yinlarda ehtimollik ishlatiladi.", "Tanga tashlanganda gerb 
tushish ehtimoli 1/2."], ["Mashqlar", "1) O‘yin soqqasi tashlanganda juft son tushish ehtimolini toping.\n2) Qutida 2 ta oq va 8 ta qora shar bor. Oq shar chiqish ehtimoli?\n3) O‘yin soqqasida 4 dan katta son tushish ehtimoli?", "Javoblar: 1) 3/6 = 1/2; 2) 1/5; 3) 1/3."], ["Eslab qoling", "Tasodifiy hodisa tajriba natijasida bo‘lishi ham, bo‘lmasligi ham mumkin. Ehtimollik 0 dan 1 gacha bo‘ladi.", "Klassik ta’rif: P = m / n, bunda m — qulay holatlar, n — barcha teng imkoniyatli holatlar 
soni."]]}, {"id": "s25", "grade": 8, "title": "8-sinf: Tengsizliklar", "topic": "Tengsizliklar", "file": "25_8-sinf_Tengsizliklar", "slides": [["Tushuncha", "Tengsizlik <, >, ≤, ≥ belgilari bilan yoziladi. Yechish — uni to‘g‘ri qiladigan barcha qiymatlarni topish.", "Yechim odatda oraliq bo‘ladi."], ["Asosiy qoida", "Ikkala tomonga bir xil son qo‘shish yoki ayirish tengsizlik belgisini o‘zgartirmaydi. Musbat songa ko‘paytirishda ham o‘zgarmaydi.", "Belgi faqat manfiy songa ko‘paytirganda 
o‘zgaradi."], ["Muhim xossa", "Manfiy songa ko‘paytirsak yoki bo‘lsak, tengsizlik belgisi teskarisiga almashadi.", "Masalan, −2x > 6 dan x < −3."], ["Misol", "2x − 3 > 7: 2x > 10, x > 5. Yechim: (5; +∞).", "Son o‘qida 5 dan o‘ng tomon."], ["Ko‘p uchraydigan xato", "Manfiy songa bo‘lganda tengsizlik belgisini o‘zgartirmaslik.", "−2x < 6 dan x > −3 chiqadi."], ["Hayotda qo‘llanishi", "Byudjet va chegaralar tengsizlik bilan yoziladi.", "2 000x ≤ 15 000 dan x ≤ 7,5, demak ko‘pi bilan 7 ta."], 
["Mashqlar", "1) −3x ≤ 12 tengsizlikni yeching.\n2) x + 4 < 9 tengsizlikni yeching.\n3) −2x ≥ 8 tengsizlikni yeching.", "Javoblar: 1) x ≥ −4; 2) x < 5; 3) x ≤ −4."], ["Eslab qoling", "Tengsizlik <, >, ≤, ≥ belgilari bilan yoziladi. Yechish — uni to‘g‘ri qiladigan barcha qiymatlarni topish.", "Ikkala tomonga bir xil son qo‘shish yoki ayirish tengsizlik belgisini o‘zgartirmaydi. Musbat songa ko‘paytirishda ham o‘zgarmaydi."]]}]''')


def group(grade):
    g = int(grade)
    return "5-6" if g <= 6 else ("7-8" if g <= 8 else "9-11")


for _i, _d in enumerate(TOPIC_DECKS, start=1):
    s = _d["slides"]
    THEORY_LESSONS.append({
        "id": 100 + _i, "grade": group(_d["grade"]), "program": "PISA & TIMSS", "topic": _d["topic"],
        "title": _d["topic"], "rule": s[0][1] + " " + s[1][1], "formula": s[2][1],
        "tip": s[4][1] + " " + s[4][2]})

PRESENTATIONS = [{
    "id": d["id"], "grade": group(d["grade"]), "topic": d["topic"], "title": d["title"],
    "slides": ["%s\n%s\n%s" % (sec[0], sec[1], sec[2]) for sec in d["slides"]],
} for d in TOPIC_DECKS]

_DIRECT = {"Oddiy kasrlar": ("https://www.youtube.com/watch?v=78aRNx0E7is", "All for education"),
           "Nisbat va proporsiya": ("https://www.youtube.com/watch?v=i7WQR1b5DbY", "All for education"),
           "Tenglamalar sistemasi": ("https://www.youtube.com/watch?v=uuPCtggzOtM", "All for education"),
           "Perimetr va yuza": ("https://www.youtube.com/watch?v=l5go51k8v1o", "1-IDUM")}
VIDEOS = []
for _d in TOPIC_DECKS:
    if _d["topic"] in _DIRECT:
        url = _DIRECT[_d["topic"]][0]
    else:
        url = "https://www.youtube.com/results?search_query=" + urllib.request.quote(
            "%s %s-sinf matematika darsi" % (_d["topic"], _d["grade"]))
    VIDEOS.append({"id": _d["id"], "grade": group(_d["grade"]), "topic": _d["topic"], "title": _d["topic"],
                   "desc": _d["slides"][0][1], "url": url})

# ---------------------------------------------------------------- masalalar
BASE_PROBLEMS = [
    {"grade": "5-6", "program": "TIMSS", "topic": "Kasrlar va foizlar", "title": "Kitob o‘qish rejasi",
     "question": "Dilnoza 240 betlik kitobning birinchi kuni 25% ini, ikkinchi kuni qolgan qismining 1/3 qismini o‘qidi. U yana necha bet o‘qishi kerak?",
     "options": ["100 bet", "120 bet", "140 bet", "60 bet"], "answer": "120 bet",
     "solution": "1-kun: 240 * 0.25 = 60 bet. Qoldi: 180 bet. 2-kun: 180 / 3 = 60 bet. Yana 120 bet qoldi."},
    {"grade": "5-6", "program": "PISA", "topic": "O‘lchov va geometriya", "title": "Bog‘ yo‘lakchasi",
     "question": "To‘rtburchak maydonning o‘lchamlari 30 m va 20 m. Ichki tomondan kengligi 2 m bo‘lgan yo‘lakcha o‘tkazildi. Yo‘lakchaning yuzasi necha m²?",
     "options": ["184 m²", "200 m²", "96 m²", "176 m²"], "answer": "184 m²",
     "solution": "Katta yuza: 600 m². Ichki o‘lchamlar: 26 m va 16 m, yuzasi: 416 m². Yo‘lakcha: 600 - 416 = 184 m²."},
    {"grade": "7-8", "program": "PISA", "topic": "Algebra va tenglamalar", "title": "Elektr energiyasi tejamkorligi",
     "question": "Oila kuniga o‘rtacha 12 kVt·soat elektr ishlatadi. Tarif 450 so‘m/kVt·soat. 30 kunlik oyda sarf 15% kamaytirilsa, oylik to‘lov qancha bo‘ladi?",
     "options": ["137 700 so‘m", "162 000 so‘m", "145 800 so‘m", "129 600 so‘m"], "answer": "137 700 so‘m",
     "solution": "30 kunda: 360 kVt·soat. 15% kamaygach: 306 kVt·soat. To‘lov: 306 * 450 = 137 700 so‘m."},
    {"grade": "7-8", "program": "TIMSS", "topic": "Algebra va tenglamalar", "title": "Taksi to‘lovi modeli",
     "question": "Boshlang‘ich to‘lov 8 000 so‘m va har 1 km uchun 2 500 so‘m. Yo‘lovchi 28 000 so‘m to‘lagan bo‘lsa, u necha km yo‘l bosgan?",
     "options": ["8 km", "11 km", "6 km", "10 km"], "answer": "8 km",
     "solution": "8000 + 2500 * x = 28000 => 2500 * x = 20000 => x = 8 km."},
    {"grade": "9-11", "program": "PISA", "topic": "Ehtimollik va statistika", "title": "Sifat nazorati",
     "question": "Qutida 20 ta detal bor, 4 tasi yaroqsiz. Tasodifiy olingan 2 ta detalning ikkalasi ham yaroqli bo‘lish ehtimoli qanday?",
     "options": ["12/19", "16/25", "4/5", "3/10"], "answer": "12/19",
     "solution": "Yaroqli detallar 16 ta. P = (16/20) * (15/19) = 12/19."},
    {"grade": "9-11", "program": "TIMSS", "topic": "Funksiyalar va modellashtirish", "title": "Harorat grafigi",
     "question": "Suv harorati T(t) = 18 + 3.5t formula bo‘yicha o‘zgaradi (t — daqiqa). Qanday vaqtda harorat 53°C ga yetadi?",
     "options": ["10 daqiqa", "15 daqiqa", "12 daqiqa", "8 daqiqa"], "answer": "10 daqiqa",
     "solution": "18 + 3.5t = 53 => 3.5t = 35 => t = 10 daqiqa."},
]


def pack(answer, wrongs, rnd):
    """To‘g‘ri javob + 3 ta takrorlanmas noto‘g‘ri variant, aralashtirilgan holda."""
    opts = [answer]
    for w in wrongs:
        if w not in opts:
            opts.append(w)
        if len(opts) == 4:
            break
    k = 1
    while len(opts) < 4:                       # zaxira: raqamli variantlar
        m = re.match(r"^(-?\d+)(.*)$", answer)
        cand = ("%d%s" % (int(m.group(1)) + 7 * k, m.group(2))) if m else "%s (%d)" % (answer, k)
        if cand not in opts:
            opts.append(cand)
        k += 1
    rnd.shuffle(opts)
    return opts


def build_100_problems():
    items = []
    for idx, bp in enumerate(BASE_PROBLEMS, start=1):
        row = dict(bp)
        row["id"] = idx
        row["title"] = "#%d. %s" % (idx, bp["title"])
        rnd = random.Random(idx)
        rnd.shuffle(row["options"])
        items.append(row)
    grades = ["5-6", "7-8", "9-11"]
    programs = ["PISA", "TIMSS"]
    for i in range(len(items) + 1, 101):
        rnd = random.Random(i)
        g = grades[(i - 1) % 3]
        prog = programs[i % 2]
        if g == "5-6":
            total = 120 + (i % 8) * 20           # 20 ga karrali — foiz butun son chiqadi
            pct = 20 + (i % 4) * 5
            read = total * pct // 100
            ans_val = total - read
            ans = "%d bet" % ans_val
            opts = pack(ans, ["%d bet" % (ans_val + 15), "%d bet" % (ans_val - 10), "%d bet" % read], rnd)
            q = "Kutubxonadagi %d betlik qo‘llanmaning %d%% qismi o‘qib chiqildi. Yana necha bet o‘qilmagan qoldi?" % (total, pct)
            sol = "O‘qilgan qism: %d * %d%% = %d bet. Qolgani: %d - %d = %d bet." % (total, pct, read, total, read, ans_val)
            topic, title = "Kasrlar va foizlar", "#%d. O‘quv rejasi tahlili (%s)" % (i, prog)
        elif g == "7-8":
            speed = 45 + (i % 5) * 5
            hours = 2 + (i % 4)
            extra = 15 + (i % 3) * 10
            dist = speed * hours + extra
            ans = "%d km" % dist
            opts = pack(ans, ["%d km" % (dist + 10), "%d km" % (speed * hours), "%d km" % (dist - 10)], rnd)
            q = "Avtobus %d km/soat tezlik bilan %d soat yurdi va keyin yana %d km yo‘l bosdi. Jami bosilgan masofani toping." % (speed, hours, extra)
            sol = "Asosiy masofa: %d * %d = %d km. Jami: %d + %d = %d km." % (speed, hours, speed * hours, speed * hours, extra, dist)
            topic, title = "Algebra va tenglamalar", "#%d. Transport logistikasi (%s)" % (i, prog)
        else:
            k = 2 + (i % 4)
            b0 = 10 + (i % 5) * 2
            t_val = 4 + (i % 5)
            y = b0 + k * t_val
            ans = str(y)
            opts = pack(ans, [str(y + k), str(y - k), str(b0 * t_val), str(k * t_val)], rnd)
            q = "Tajribada jarayon ko‘rsatkichi y(t) = %d + %dt chiziqli qonuniyat bilan o‘zgaradi. t = %d bo‘lganda y(t) qiymatini toping." % (b0, k, t_val)
            sol = "t = %d ni formulaga qo‘yamiz: y(%d) = %d + %d * %d = %d." % (t_val, t_val, b0, k, t_val, y)
            topic, title = "Funksiyalar va modellashtirish", "#%d. Eksperiment modeli (%s)" % (i, prog)
        items.append({"id": i, "grade": g, "program": prog, "topic": topic, "title": title,
                      "question": q, "options": opts, "answer": ans, "solution": sol})
    return items


def build_100_tests():
    tests = []
    grades = ["5-6", "7-8", "9-11"]
    for i in range(1, 101):
        rnd = random.Random(5000 + i)
        g = grades[(i - 1) % 3]
        kind = ((i - 1) // 3) % 3
        if g == "5-6":
            if kind == 0:
                a, b = 15 + (i % 9) * 5, 4 + (i % 5)
                ans = str(a * b)
                opts = pack(ans, [str(a * b + 10), str(a * b - 5), str(a + b), str(2 * (a + b))], rnd)
                q = "To‘g‘ri to‘rtburchakning bo‘yi %d sm, eni %d sm. Uning yuzasini (sm²) toping." % (a, b)
                exp = "S = a * b = %d * %d = %s sm²." % (a, b, ans)
                topic = "O‘lchov va geometriya"
            elif kind == 1:
                a, b = 6 + (i % 7), 3 + (i % 5)
                ans = str(2 * (a + b))
                opts = pack(ans, [str(a * b), str(a + b), str(2 * a + b), str(a + 2 * b)], rnd)
                q = "To‘g‘ri to‘rtburchakning tomonlari %d sm va %d sm. Perimetrini (sm) toping." % (a, b)
                exp = "P = 2(a + b) = 2 * (%d + %d) = %s sm." % (a, b, ans)
                topic = "O‘lchov va geometriya"
            else:
                tot, p = 20 * (4 + i % 9), 5 * (2 + i % 5)
                v = tot * p // 100
                ans = str(v)
                opts = pack(ans, [str(tot - v), str(v + 5), str(v - 3), str(p)], rnd)
                q = "%d sonining %d%% ini toping." % (tot, p)
                exp = "%d * %d / 100 = %s." % (tot, p, ans)
                topic = "Kasrlar va foizlar"
        elif g == "7-8":
            if kind == 0:
                x, k, c = 3 + (i % 8), 2 + (i % 4), 5 + (i % 7)
                rhs = k * x + c
                ans = str(x)
                opts = pack(ans, [str(x + 1), str(x - 1), str(rhs - c), str(x + 2)], rnd)
                q = "%dx + %d = %d tenglamani yeching." % (k, c, rhs)
                exp = "%dx = %d - %d = %d, x = %d." % (k, rhs, c, rhs - c, x)
                topic = "Algebra va tenglamalar"
            elif kind == 1:
                m = 6 + (i % 9)
                nums = [m - 2, m + 1, m + 5, m - 4]            # yig‘indisi 4m
                nums = [n + 0 for n in nums]
                ans = str(m)
                opts = pack(ans, [str(m + 1), str(m - 1), str(m + 2)], rnd)
                q = "%s sonlarining o‘rta arifmetigini toping." % ", ".join(map(str, nums))
                exp = "Yig‘indi = %d, soni 4 ta: %d / 4 = %d." % (sum(nums), sum(nums), m)
                topic = "Statistika"
            else:
                a, b, c = random.Random(i).choice([(3, 4, 5), (5, 12, 13), (8, 15, 17), (6, 8, 10), (9, 12, 15), (7, 24, 25)])
                ans = str(c)
                opts = pack(ans, [str(a + b), str(b - a), str(a * b // 2)], rnd)
                q = "To‘g‘ri burchakli uchburchakning katetlari %d va %d. Gipotenuzasini toping." % (a, b)
                exp = "c² = %d² + %d² = %d, c = %d." % (a, b, a * a + b * b, c)
                topic = "Pifagor teoremasi"
        else:
            if kind == 0:
                k, b0, t = 2 + (i % 5), 3 + (i % 6), 2 + (i % 6)
                y = k * t + b0
                ans = str(y)
                opts = pack(ans, [str(y + k), str(y - k), str(k + b0 + t), str(k * (t + b0))], rnd)
                q = "y = %dx + %d funksiyada x = %d bo‘lganda y ni toping." % (k, b0, t)
                exp = "y = %d * %d + %d = %d." % (k, t, b0, y)
                topic = "Funksiyalar"
            elif kind == 1:
                p, qq = 1 + (i % 6), 7 + (i % 5)
                ans = str(qq)
                opts = pack(ans, [str(p), str(p + qq), str(-qq)], rnd)
                q = "x² - %dx + %d = 0 tenglamaning katta ildizini toping." % (p + qq, p * qq)
                exp = "Viyet teoremasi: ildizlar %d va %d yig‘indisi %d, ko‘paytmasi %d. Katta ildiz: %d." % (p, qq, p + qq, p * qq, qq)
                topic = "Kvadrat tenglama"
            else:
                n = 10 + (i % 6) * 2
                r = 2 + (i % 4)
                fr = Fraction(r, n)
                ans = "%d/%d" % (fr.numerator, fr.denominator)
                wr = ["%d/%d" % (Fraction(n - r, n).numerator, Fraction(n - r, n).denominator),
                      "%d/%d" % (Fraction(r, n + r).numerator, Fraction(r, n + r).denominator),
                      "%d/%d" % (Fraction(r + 1, n).numerator, Fraction(r + 1, n).denominator),
                      "1/2"]
                opts = pack(ans, wr, rnd)
                q = "Qutida %d ta shar bor, ulardan %d tasi qizil. Tasodifiy olingan shar qizil bo‘lish ehtimoli qanday?" % (n, r)
                exp = "P = %d / %d = %s." % (r, n, ans)
                topic = "Ehtimollik"
        tests.append({"id": 1000 + i, "grade": g, "topic": topic, "question": "[Test #%d] %s" % (i, q),
                      "options": opts, "answer": ans, "explanation": exp})
    return tests


PROBLEMS = build_100_problems()
TESTS = build_100_tests()
PROBLEM_MAP = {p["id"]: p for p in PROBLEMS}
TEST_MAP = {t["id"]: t for t in TESTS}

# ---------------------------------------------------------------- natijalar
def load_results():
    try:
        with open(RESULTS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except Exception:
        return []


def save_result(row):
    with LOCK:
        data = load_results()
        data.append(row)
        data = data[-2000:]
        try:
            with open(RESULTS_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False)
        except Exception:
            pass          # Render bepul tarifida yozish vaqtincha bo‘lishi mumkin
        return data


def student_rows(student, data=None, limit=30):
    data = load_results() if data is None else data
    rows = [r for r in data if r.get("student") == student]
    return list(reversed(rows))[:limit]

# ---------------------------------------------------------------- AI repetitor
def fmt(x):
    x = Fraction(x).limit_denominator(10000)
    if x.denominator == 1:
        return str(x.numerator)
    return "%s (%s)" % (("%.4f" % float(x)).rstrip("0").rstrip("."), "%d/%d" % (x.numerator, x.denominator))


def safe_eval(expr):
    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return Fraction(str(n.value))
        if isinstance(n, ast.BinOp) and isinstance(n.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            a, b = ev(n.left), ev(n.right)
            return {ast.Add: a + b, ast.Sub: a - b, ast.Mult: a * b}.get(type(n.op)) if not isinstance(n.op, ast.Div) else a / b
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.UAdd, ast.USub)):
            v = ev(n.operand)
            return -v if isinstance(n.op, ast.USub) else v
        raise ValueError("ruxsat etilmagan ifoda")
    return ev(ast.parse(expr, mode="eval"))


def rule_tutor(prompt):
    s = prompt.lower().replace(",", ".").replace("−", "-").strip()
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:ning|sonining)?\s*(\d+(?:\.\d+)?)\s*%", s)
    if m:
        a, p = Fraction(m.group(1)), Fraction(m.group(2))
        return "Sonning p%% qismi = son × p / 100.\n%s × %s / 100 = %s" % (fmt(a), fmt(p), fmt(a * p / 100))
    m = re.search(r"([+-]?\s*\d*)\s*\*?\s*x\s*([+-]\s*\d+)?\s*=\s*([+-]?\s*\d+)", s)
    if m:
        co = m.group(1).replace(" ", "")
        a = Fraction(-1 if co == "-" else (1 if co in ("", "+") else co))
        b = Fraction((m.group(2) or "0").replace(" ", ""))
        c = Fraction(m.group(3).replace(" ", ""))
        if a != 0:
            x = (c - b) / a
            return ("Tenglama: %sx %s %s = %s\n1) Sonni narigi tomonga o‘tkazamiz: %sx = %s - (%s) = %s\n2) x = %s / %s = %s"
                    % (fmt(a), "+" if b >= 0 else "-", fmt(abs(b)), fmt(c), fmt(a), fmt(c), fmt(b), fmt(c - b), fmt(c - b), fmt(a), fmt(x)))
    if re.fullmatch(r"[\d\s+\-*/().]+", s) and re.search(r"\d", s):
        try:
            return "Hisoblash tartibi: avval qavs, keyin ko‘paytirish/bo‘lish, so‘ng qo‘shish/ayirish.\nNatija: %s" % fmt(safe_eval(s))
        except Exception:
            pass
    return ("Masalani qadamlarga bo‘lamiz:\n1) Berilganlarni yozing.\n2) Noma’lumni x bilan belgilang.\n"
            "3) Tenglama tuzing va yeching.\n4) Javobni shartga qo‘yib tekshiring.\n"
            "Misol: «300 ning 20%» yoki «2x + 4 = 12» deb yozib ko‘ring.")


def ai_tutor(prompt):
    key = os.environ.get("GEMINI_API_KEY")
    if key:
        try:
            model = os.environ.get("GEMINI_MODEL", "gemini-2.0-flash")
            url = "https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent?key=%s" % (model, key)
            body = json.dumps({"contents": [{"parts": [{"text":
                "Sen matematika repetitorisan. O‘zbek tilida, 5–11-sinf o‘quvchisiga qisqa va bosqichma-bosqich tushuntir. Savol: " + prompt}]}]}).encode("utf-8")
            req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=20) as r:
                data = json.loads(r.read().decode("utf-8"))
            return data["candidates"][0]["content"]["parts"][0]["text"]
        except Exception:
            pass
    return rule_tutor(prompt)

# ---------------------------------------------------------------- PPTX
NAVY, AMBER, SOFT, INK = RGBColor(0x14, 0x28, 0x3F), RGBColor(0xE9, 0xA2, 0x3B), RGBColor(0xEE, 0xF2, 0xF7), RGBColor(0x1F, 0x29, 0x37)
_TR = '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:fade/></p:transition>'


def _effect(i, spid, delay):
    return ('<p:par><p:cTn id="%d" fill="hold"><p:stCondLst><p:cond delay="%d"/></p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="%d" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
            '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="%d" dur="600"/><p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr></p:animEffect>'
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>') % (i, delay, i + 1, i + 2, spid, i + 3, spid)


def _timing(spids):
    body = "".join(_effect(5 + 4 * k, sp, 0 if k == 0 else 600) for k, sp in enumerate(spids))
    return ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' + body +
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
            '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')


def _text(slide, x, y, w, h, lines, size, color, bold=False, fill=None, anchor=MSO_ANCHOR.TOP, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    if fill is not None:
        tb.fill.solid()
        tb.fill.fore_color.rgb = fill
        tf.margin_left = tf.margin_right = Inches(0.2)
        tf.margin_top = tf.margin_bottom = Inches(0.1)
    for k, line in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.line_spacing = 1.5
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def build_pptx(deck, mode="lat"):
    cv = lambda t: convert(t, mode)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    secs = deck["slides"]
    slides = [prs.slides.add_slide(blank) for _ in range(2 + len(secs))]
    # 1 — sarlavha
    s = slides[0]
    s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
    _text(s, 0.9, 2.0, 11.5, 0.6, [cv("%d-SINF · MATEMATIKA" % deck["grade"])], 20, AMBER, True)
    _text(s, 0.9, 2.7, 11.5, 1.6, [cv(deck["topic"])], 44, RGBColor(255, 255, 255), True)
    _text(s, 0.9, 4.5, 11.5, 0.7, [cv("Nazariy qism, misollar va mashqlar")], 20, RGBColor(0xC9, 0xD3, 0xE0))
    # 2 — reja (har bir band tegishli bo‘limga havola)
    s = slides[1]
    _text(s, 0.7, 0.4, 10, 0.9, [cv("Reja")], 34, NAVY, True)
    for i, sec in enumerate(secs):
        tb = _text(s, 0.9, 1.5 + i * 0.62, 10, 0.55, ["%d. %s" % (i + 1, cv(sec[0]))], 20, NAVY, name="Reja bandi %d" % (i + 1))
        tb.click_action.target_slide = slides[2 + i]
    # 3.. — bo‘limlar
    for i, sec in enumerate(secs):
        s = slides[2 + i]
        _text(s, 0.7, 0.4, 10.8, 0.9, ["%d. %s" % (i + 1, cv(sec[0]))], 30, NAVY, True)
        home = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.0), Inches(0.45), Inches(0.7), Inches(0.7))
        home.name = "Reja tugmasi"
        home.fill.solid(); home.fill.fore_color.rgb = AMBER
        home.line.fill.background()
        home.text_frame.text = "⌂"
        pr = home.text_frame.paragraphs[0]
        pr.alignment = PP_ALIGN.CENTER
        pr.runs[0].font.size = Pt(26); pr.runs[0].font.color.rgb = NAVY
        home.click_action.target_slide = slides[1]
        body = _text(s, 0.7, 1.6, 11.9, 2.6, cv(sec[1]).split("\n"), 20, INK, name="Matn")
        note = _text(s, 0.7, 4.4, 11.9, 2.4, cv(sec[2]).split("\n"), 20, NAVY, fill=SOFT, anchor=MSO_ANCHOR.MIDDLE, name="Izoh")
        s._element.append(parse_xml(_TR))
        s._element.append(parse_xml(_timing([body.shape_id, note.shape_id])))
    for s in slides[:2]:
        s._element.append(parse_xml(_TR))
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf

# ---------------------------------------------------------------- marshrutlar
@app.route("/")
def index():
    return render_template("index.html", theory=THEORY_LESSONS, problems=PROBLEMS, tests=TESTS,
                           presentations=PRESENTATIONS, videos=VIDEOS, results=[])


@app.route("/api/submit", methods=["POST"])
def api_submit():
    d = request.get_json(silent=True) or {}
    kind, selected = d.get("kind"), d.get("selected")
    try:
        item_id = int(d.get("item_id"))
    except (TypeError, ValueError):
        return jsonify(error="item_id noto‘g‘ri"), 400
    item = (PROBLEM_MAP if kind == "problem" else TEST_MAP).get(item_id)
    if not item:
        return jsonify(error="topilmadi"), 404
    student = (str(d.get("student") or "O‘quvchi").strip() or "O‘quvchi")[:60]
    correct = selected == item["answer"]
    title = item.get("title") or "Test #%d" % (item_id - 1000)
    data = save_result({"student": student, "grade": item["grade"], "title": title,
                        "selected": selected, "correct": correct, "kind": kind, "item_id": item_id})
    return jsonify(correct=correct, answer=item["answer"],
                   explanation=item.get("solution") or item.get("explanation", ""),
                   results=student_rows(student, data))


@app.route("/api/results")
def api_results():
    student = (request.args.get("student") or "").strip()
    return jsonify(results=student_rows(student) if student else [])


@app.route("/api/tutor", methods=["POST"])
def api_tutor():
    prompt = str((request.get_json(silent=True) or {}).get("prompt", "")).strip()[:1000]
    if not prompt:
        return jsonify(reply="Savol yoki masalani yozing.")
    return jsonify(reply=ai_tutor(prompt))


@app.route("/api/pptx/<deck_id>")
def api_pptx(deck_id):
    if not HAS_PPTX:
        return jsonify(error="python-pptx o‘rnatilmagan (requirements.txt ga qo‘shing)"), 500
    deck = next((d for d in TOPIC_DECKS if d["id"] == deck_id), None)
    if not deck:
        abort(404)
    mode = request.args.get("a", "lat")
    mode = mode if mode in ("lat", "old", "cyr") else "lat"
    return send_file(build_pptx(deck, mode), as_attachment=True, download_name=deck["file"] + ".pptx",
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
