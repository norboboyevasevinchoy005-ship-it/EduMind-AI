import io
import json
import os
import re
from flask import Flask, render_template, request, jsonify, send_file

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False

app = Flask(__name__)
RESULTS_FILE = "results.json"

THEORY_LESSONS = [
    {
        "id": 1,
        "grade": "5-6",
        "program": "PISA & TIMSS",
        "topic": "Kasrlar va foizlar",
        "title": "Kasr, ulush va foiz munosabati",
        "rule": "Butun miqdor 100% (yoki 1 butun) deb qabul qilinadi. Sonning p% qismini topish uchun sonni p/100 ga ko‘paytiring; qismiga ko‘ra butunni topish uchun qismni (p/100) ga bo‘ling.",
        "formula": "Qism = Butun × (p / 100)   |   Butun = Qism / (p / 100)",
        "tip": "Ketma-ket foiz o‘zgarishida ikkinchi foiz avvalgi natijadan emas, balki yangi qolgan miqdordan hisoblanadi."
    },
    {
        "id": 2,
        "grade": "5-6",
        "program": "PISA & TIMSS",
        "topic": "O‘lchov va geometriya",
        "title": "Perimetr, yuza va murakkab konturlar",
        "rule": "Murakkab shakllarni sodda to‘g‘ri to‘rtburchak yoki kvadratlarga ajrating yoki tashqi shakldan ichki bo‘shliqni ayirib tashlang.",
        "formula": "S_to‘g‘ri to‘rtburchak = a × b   |   P = 2(a + b)",
        "tip": "Yo‘lakcha yoki hoshiya kengligi ikki tomondan qisqartirishini unutmang: yangi uzunlik = a - 2k."
    },
    {
        "id": 3,
        "grade": "7-8",
        "program": "PISA & TIMSS",
        "topic": "Algebra va tenglamalar",
        "title": "Chiziqli model, tenglama va harakat",
        "rule": "Noma’lum kattalikni x bilan belgilab, matndagi bog‘lanishni tenglama ko‘rinishiga keltiring. Bir xil o‘lchov birliklarida ishlang.",
        "formula": "S = v × t   |   To‘lov = Boshlang‘ich + (Tarif × Miqdor)",
        "tip": "Topilgan x qiymatini masala shartiga qo‘yib, mantiqan to‘g‘riligini tekshiring."
    },
    {
        "id": 4,
        "grade": "9-11",
        "program": "PISA & TIMSS",
        "topic": "Funksiyalar va modellashtirish",
        "title": "Chiziqli bog‘lanish va grafik tahlil",
        "rule": "y = kx + b ko‘rinishdagi bog‘lanishda b — boshlang‘ich qiymat (t = 0 da), k esa birlik vaqt yoki birlik o‘zgarishdagi o‘sish tezligidir.",
        "formula": "y(t) = b + k·t   |   k = (y₂ - y₁) / (t₂ - t₁)",
        "tip": "Grafik yoki jadvaldan qiymat o‘qiyotganda o‘qlar bo‘yicha shkala qadamiga e’tibor bering."
    },
    {
        "id": 5,
        "grade": "9-11",
        "program": "PISA & TIMSS",
        "topic": "Ehtimollik va statistika",
        "title": "Ehtimollik va ketma-ket tanlash",
        "rule": "Barcha teng imkoniyatli holatlar soni N va qulay holatlar soni m bo‘lsa, hodisa ehtimoli P(A) = m / N ga teng. Qaytarilmas tanlashda umumiy son har safar 1 taga kamayadi.",
        "formula": "P(A) = m / N   |   0 ≤ P(A) ≤ 1",
        "tip": "«Ikkalasi ham yaroqli» kabi ketma-ket holatlarda har bir bosqich ehtimolini ko‘paytiring."
    }
]

BASE_PROBLEMS = [
    {
        "grade": "5-6",
        "program": "TIMSS",
        "topic": "Kasrlar va foizlar",
        "title": "Kitob o‘qish rejasi",
        "question": "Dilnoza 240 betlik kitobning birinchi kuni 25% ini, ikkinchi kuni qolgan qismining 1/3 qismini o‘qidi. U yana necha bet o‘qishi kerak?",
        "options": ["100 bet", "120 bet", "140 bet", "60 bet"],
        "answer": "120 bet",
        "solution": "1-kun: 240 * 0.25 = 60 bet. Qoldi: 180 bet. 2-kun: 180 / 3 = 60 bet. Yana 120 bet qoldi."
    },
    {
        "grade": "5-6",
        "program": "PISA",
        "topic": "O‘lchov va geometriya",
        "title": "Bog‘ yo‘lakchasi",
        "question": "To‘rtburchak maydonning o‘lchamlari 30 m va 20 m. Ichki tomondan kengligi 2 m bo‘lgan yo‘lakcha o‘tkazildi. Yo‘lakchaning yuzasi necha m²?",
        "options": ["184 m²", "200 m²", "96 m²", "176 m²"],
        "answer": "184 m²",
        "solution": "Katta yuza: 600 m². Ichki o‘lchamlar: 26 m va 16 m, yuzasi: 416 m². Yo‘lakcha: 600 - 416 = 184 m²."
    },
    {
        "grade": "7-8",
        "program": "PISA",
        "topic": "Algebra va tenglamalar",
        "title": "Elektr energiyasi tejamkorligi",
        "question": "Oila kuniga o‘rtacha 12 kVt·soat elektr ishlatadi. Tarif 450 so‘m/kVt·soat. 30 kunlik oyda sarf 15% kamaytirilsa, oylik to‘lov qancha bo‘ladi?",
        "options": ["137 700 so‘m", "162 000 so‘m", "145 800 so‘m", "129 600 so‘m"],
        "answer": "137 700 so‘m",
        "solution": "30 kunda: 360 kVt·soat. 15% kamaygach: 306 kVt·soat. To‘lov: 306 * 450 = 137 700 so‘m."
    },
    {
        "grade": "7-8",
        "program": "TIMSS",
        "topic": "Algebra va tenglamalar",
        "title": "Taksi to‘lovi modeli",
        "question": "Boshlang‘ich to‘lov 8 000 so‘m va har 1 km uchun 2 500 so‘m. Yo‘lovchi 28 000 so‘m to‘lagan bo‘lsa, u necha km yo‘l bosgan?",
        "options": ["8 km", "11 km", "6 km", "10 km"],
        "answer": "8 km",
        "solution": "8000 + 2500 * x = 28000 => 2500 * x = 20000 => x = 8 km."
    },
    {
        "grade": "9-11",
        "program": "PISA",
        "topic": "Ehtimollik va statistika",
        "title": "Sifat nazorati",
        "question": "Qutida 20 ta detal bor, 4 tasi yaroqsiz. Tasodifiy olingan 2 ta detalning ikkalasi ham yaroqli bo‘lish ehtimoli qanday?",
        "options": ["12/19", "16/25", "4/5", "3/10"],
        "answer": "12/19",
        "solution": "Yaroqli detallar 16 ta. P = (16/20) * (15/19) = 12/19."
    },
    {
        "grade": "9-11",
        "program": "TIMSS",
        "topic": "Funksiyalar va modellashtirish",
        "title": "Harorat grafigi",
        "question": "Suv harorati T(t) = 18 + 3.5t formula bo‘yicha o‘zgaradi (t — daqiqa). Qanday vaqtda harorat 53°C ga yetadi?",
        "options": ["10 daqiqa", "15 daqiqa", "12 daqiqa", "8 daqiqa"],
        "answer": "10 daqiqa",
        "solution": "18 + 3.5t = 53 => 3.5t = 35 => t = 10 daqiqa."
    }
]


def build_100_problems():
    items = []
    for idx, bp in enumerate(BASE_PROBLEMS, start=1):
        row = dict(bp)
        row["id"] = idx
        row["title"] = f"#{idx}. {bp['title']}"
        items.append(row)

    grades = ["5-6", "7-8", "9-11"]
    programs = ["PISA", "TIMSS"]

    for i in range(len(items) + 1, 101):
        g = grades[(i - 1) % 3]
        prog = programs[i % 2]
        if g == "5-6":
            total = 120 + (i % 8) * 30
            pct = 20 + (i % 4) * 5
            ans_val = total - (total * pct // 100)
            ans = f"{ans_val} bet"
            opts = [f"{ans_val} bet", f"{ans_val + 15} bet", f"{ans_val - 10} bet", f"{total * pct // 100} bet"]
            q = f"Kutubxonadagi {total} betlik qo‘llanmaning {pct}% qismi o‘qib chiqildi. Yana necha bet o‘qilmagan qoldi?"
            sol = f"O‘qilgan qism: {total} * {pct}% = {total * pct // 100} bet. Qolgani: {total} - {total * pct // 100} = {ans_val} bet."
            topic = "Kasrlar va foizlar"
            title = f"#{i}. O‘quv rejasi tahlili ({prog})"
        elif g == "7-8":
            speed = 45 + (i % 5) * 5
            hours = 2 + (i % 4)
            extra = 15 + (i % 3) * 10
            dist = speed * hours + extra
            ans = f"{dist} km"
            opts = [f"{dist} km", f"{dist - 15} km", f"{dist + 20} km", f"{speed * hours} km"]
            q = f"Avtobus {speed} km/soat tezlik bilan {hours} soat yurdi va keyin yana {extra} km yo‘l bosdi. Jami bosilgan masofani toping."
            sol = f"Asosiy masofa: {speed} * {hours} = {speed * hours} km. Jami: {speed * hours} + {extra} = {dist} km."
            topic = "Algebra va tenglamalar"
            title = f"#{i}. Transport logistikasi ({prog})"
        else:
            good = 12 + (i % 6)
            bad = 3 + (i % 3)
            total_p = good + bad
            k = 2 + (i % 4)
            b0 = 10 + (i % 5) * 2
            t_val = 4 + (i % 5)
            res_y = b0 + k * t_val
            ans = f"{res_y}"
            opts = [f"{res_y}", f"{res_y + k}", f"{res_y - k}", f"{b0 * t_val}"]
            q = f"Tajribada jarayon ko‘rsatkichi y(t) = {b0} + {k}t chiziqli qonuniyat bilan o‘zgaradi (jami {total_p} ta o‘lchov ichida {good} tasi me’yorda). t = {t_val} bo‘lganda y(t) qiymatini toping."
            sol = f"t = {t_val} ni formulaga qo‘yamiz: y({t_val}) = {b0} + {k} * {t_val} = {res_y}."
            topic = "Funksiyalar va modellashtirish"
            title = f"#{i}. Eksperiment modeli ({prog})"

        items.append({
            "id": i,
            "grade": g,
            "program": prog,
            "topic": topic,
            "title": title,
            "question": q,
            "options": opts,
            "answer": ans,
            "solution": sol
        })
    return items


def build_100_tests():
    tests = []
    grades = ["5-6", "7-8", "9-11"]
    for i in range(1, 101):
        g = grades[(i - 1) % 3]
        tid = 1000 + i
        if g == "5-6":
            a = 15 + (i % 9) * 5
            b = 4 + (i % 5)
            ans = str(a * b)
            opts = [ans, str(a * b + 10), str(a * b - 5), str(a + b)]
            q = f"[Test #{i}] To‘g‘ri to‘rtburchakning bo‘yi {a} sm, eni {b} sm. Uning yuzasini (sm²) toping."
            exp = f"S = a * b = {a} * {b} = {ans} sm²."
            topic = "O‘lchov va geometriya"
        elif g == "7-8":
            x_val = 3 + (i % 8)
            k = 2 + (i % 4)
            c = 5 + (i % 7)
            rhs = k * x_val + c
            ans = str(x_val)
            opts = [ans, str(x_val + 1), str(x_val - 1), str(rhs)]
            q = f"[Test #{i}] {k}x + {c} = {rhs} tenglamaning ildizini toping."
            exp = f"{k}x = {rhs} - {c} = {k * x_val} => x = {x_val}."
            topic = "Algebra va tenglamalar"
        else:
            p_num = 1 + (i % 4)
            p_den = 5 + (i % 5)
            ans = f"{p_num}/{p_den}"
            opts = [ans, f"{p_den - p_num}/{p_den}", f"1/{p_den}", f"{p_num}/{p_den + 1}"]
            q = f"[Test #{i}] {p_den} ta bir xil kartochkadan {p_num} tasi yutuqli. Tasodifiy olingan 1 ta kartochkaning yutuqli chiqish ehtimoli qanday?"
            exp = f"P = {p_num} / {p_den}."
            topic = "Ehtimollik va statistika"

        tests.append({
            "id": tid,
            "grade": g,
            "topic": topic,
            "question": q,
            "options": opts,
            "answer": ans,
            "explanation": exp
        })
    return tests


def build_25_videos():
    topics_by_grade = {
        "5-6": [
            ("Natural sonlar va amallar", "natural+sonlar+masalalar+matematika"),
            ("Oddiy kasrlar ustida amallar", "oddiy+kasrlar+masalalar+matematika"),
            ("O‘nli kasrlar va yaxlitlash", "onli+kasrlar+matematika+dars"),
            ("Foizlarga oid matnli masalalar", "foiz+va+kasr+masalalar+matematika"),
            ("To‘g‘ri to‘rtburchak yuzi va perimetri", "yuz+va+perimetr+masalalar+matematika"),
            ("Hajm va o‘lchov birliklari", "hajm+va+olchov+birliklari+matematika"),
            ("Harakatga doir sodda masalalar", "harakatga+doir+masalalar+matematika"),
            ("Diagramma va jadvallar tahlili", "diagramma+va+jadvallar+matematika"),
            ("TIMSS 5–6-sinf mantiqiy masalalar", "TIMSS+matematika+masalalar+5+sinf")
        ],
        "7-8": [
            ("Chiziqli tenglamalar va sistemalar", "chiziqli+tenglamalar+sistemasi+matematika"),
            ("Foiz o‘zgarishi va moliyaviy savodxonlik", "PISA+moliyaviy+savodxonlik+foizlar"),
            ("Chiziqli funksiya va uning grafigi", "chiziqli+funksiya+grafigi+matematika"),
            ("Uchburchaklar va burchaklar xossalari", "uchburchaklar+geometriya+masalalar"),
            ("Pifagor teoremasi va amaliy masalalar", "Pifagor+teoremasi+masalalar+geometriya"),
            ("Statistika: o‘rta arifmetik va mediana", "statistika+mediana+moda+matematika"),
            ("Proporsiya va masshtab (PISA)", "proporsiya+va+masshtab+masalalar"),
            ("Kvadrat ildiz va kvadrat tenglamalar", "kvadrat+tenglamalar+yechish+matematika")
        ],
        "9-11": [
            ("Ehtimollik nazariyasi asoslari", "ehtimollik+nazariyasi+masalalar+matematika"),
            ("Kombinatorika elementlari", "kombinatorika+masalalar+yechish+matematika"),
            ("Kvadratik va darajali funksiyalar", "kvadratik+funksiya+grafigi+matematika"),
            ("Arifmetik va geometrik progressiya", "progressiya+masalalar+yechish+matematika"),
            ("Trigonometriya amaliy masalalarda", "trigonometriya+masalalar+matematika"),
            ("Ko‘pyoqlar va aylanish jismlari hajmi", "stereometriya+hajm+masalalar+geometriya"),
            ("PISA murakkab modellashtirish masalalari", "PISA+matematika+masalalar+yechish"),
            ("TIMSS yuqori sinf tahliliy topshiriqlari", "TIMSS+matematika+masalalar")
        ]
    }
    videos = []
    grades = ["5-6", "7-8", "9-11"]
    idx_map = {"5-6": 0, "7-8": 0, "9-11": 0}
    for i in range(1, 26):
        g = grades[(i - 1) % 3]
        lst = topics_by_grade[g]
        topic_name, query = lst[idx_map[g] % len(lst)]
        idx_map[g] += 1
        videos.append({
            "id": i,
            "grade": g,
            "topic": topic_name,
            "title": f"#{i}. {topic_name}",
            "desc": f"{g}-sinf o‘quvchilari uchun «{topic_name}» mavzusida tushuntirish va namunaviy masalalar tahlili.",
            "url": f"https://www.youtube.com/results?search_query={query}"
        })
    return videos


def build_25_presentations():
    themes = [
        ("5-6", "Kasrlar va foizlar", "Kasr tushunchasi, ulush topish va kundalik hayotdagi misollar"),
        ("7-8", "Algebra va tenglamalar", "Chegirma, ustama va tenglama orqali modellashtirish"),
        ("9-11", "Ehtimollik va statistika", "Tasodifiy hodisalar ehtimoli va statistik xulosa chiqarish"),
        ("5-6", "O‘lchov va geometriya", "Murakkab shakllarni bo‘laklarga ajratib yuzasini hisoblash"),
        ("7-8", "Algebra va tenglamalar", "Tariflar, harakat grafiklari va tenglama tuzish"),
        ("9-11", "Funksiyalar va modellashtirish", "Amaliy jarayonlarni funksiya yordamida tahlil qilish"),
        ("5-6", "O‘lchov va geometriya", "Xarita va chizmalarda masofani aniq hisoblash"),
        ("7-8", "Algebra va tenglamalar", "Ustunli va doiraviy diagrammalardan ma’lumot o‘qish"),
        ("9-11", "Funksiyalar va modellashtirish", "Ketma-ketliklar va iqtisodiy o‘sish masalalari")
    ]
    presentations = []
    for i in range(1, 26):
        g, topic, desc = themes[(i - 1) % len(themes)]
        presentations.append({
            "id": i,
            "grade": g,
            "topic": topic,
            "title": f"#{i}. {g}-sinf taqdimoti: {topic}",
            "slides": [
                f"1-slayd ({g}-sinf): {topic} — mavzu maqsadi va hayotiy muammoli vaziyat",
                f"2-slayd: Asosiy tushuncha — {desc}",
                f"3-slayd: PISA/TIMSS formatidagi namunaviy masala va bosqichma-bosqich yechim",
                f"4-slayd: Mustahkamlash savollari va o‘quvchilar uchun amaliy topshiriq"
            ]
        })
    return presentations


PROBLEMS = build_100_problems()
TOPIC_TESTS = build_100_tests()
VIDEO_LESSONS = build_25_videos()
PRESENTATIONS = build_25_presentations()


def load_results():
    if not os.path.exists(RESULTS_FILE):
        return []
    try:
        with open(RESULTS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except Exception:
        return []


def save_results(data):
    with open(RESULTS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def build_pptx_bytes(pres):
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for s_text in pres.get("slides", []):
        slide = prs.slides.add_slide(blank)
        title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.5), Inches(8.6), Inches(0.8))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p0 = tf_title.paragraphs[0]
        p0.text = f"EduMind AI — {pres['title']}"
        p0.font.size = Pt(16)
        p0.font.bold = True

        body_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(4.2))
        tf_body = body_box.text_frame
        tf_body.word_wrap = True
        p1 = tf_body.paragraphs[0]
        p1.text = s_text
        p1.font.size = Pt(24)
        p1.font.bold = True

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


@app.route("/api/pptx/<int:pres_id>")
def download_pptx(pres_id):
    pres = next((x for x in PRESENTATIONS if x["id"] == pres_id), None)
    if not pres:
        return jsonify({"error": "Taqdimot topilmadi"}), 404
    if not HAS_PPTX:
        return jsonify({"error": "python-pptx o‘rnatilmagan. requirements.txt ga python-pptx qo‘shing."}), 500
    buf = build_pptx_bytes(pres)
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"EduMind_AI_Taqdimot_{pres_id}.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )


@app.route("/")
def index():
    return render_template(
        "index.html",
        theory=THEORY_LESSONS,
        problems=PROBLEMS,
        tests=TOPIC_TESTS,
        videos=VIDEO_LESSONS,
        presentations=PRESENTATIONS,
        results=load_results()
    )


@app.route("/api/submit", methods=["POST"])
def submit_answer():
    payload = request.get_json(silent=True) or {}
    student = (payload.get("student") or "O‘quvchi").strip()
    kind = payload.get("kind", "problem")
    item_id = payload.get("item_id")
    selected = payload.get("selected", "")

    source = TOPIC_TESTS if kind == "test" else PROBLEMS
    item = next((x for x in source if x["id"] == item_id), None)
    if not item:
        return jsonify({"error": "Topilmadi"}), 404

    is_correct = selected == item["answer"]
    explanation = item.get("solution") or item.get("explanation") or ""
    record = {
        "student": student,
        "grade": item["grade"],
        "title": item.get("title") or item["topic"],
        "selected": selected,
        "correct": is_correct
    }
    results = load_results()
    results.insert(0, record)
    save_results(results[:50])

    return jsonify({
        "correct": is_correct,
        "answer": item["answer"],
        "explanation": explanation,
        "results": results[:50]
    })


def solve_tutor_prompt(text):
    low = text.lower().strip()
    if not low:
        return "Masala matnini yoki matematik ifodani yozing (masalan: '240 ning 15%i', '2x + 6 = 18', '120 / 4 + 15'). Bosqichma-bosqich hisoblab beraman."

    # 1. "A ning B%i"
    m_pct = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:ning|dan)?\s*(\d+(?:[.,]\d+)?)\s*%", low)
    if m_pct:
        base = float(m_pct.group(1).replace(",", "."))
        pct = float(m_pct.group(2).replace(",", "."))
        val = base * pct / 100.0
        val_str = f"{val:g}"
        return f"1) {base:g} ning {pct:g}% ini topish uchun {base:g} × ({pct:g} / 100) qilamiz.\n2) Hisob: {val_str}.\nJavob: {val_str}."

    # 2. Chiziqli tenglama ax + b = c yoki ax - b = c
    m_eq = re.search(r"([+-]?\d*(?:[.,]\d+)?)\s*\*?\s*x\s*([+-]\s*\d+(?:[.,]\d+)?)?\s*=\s*([+-]?\d+(?:[.,]\d+)?)", low)
    if m_eq:
        a_raw = m_eq.group(1)
        a = 1.0 if a_raw in ("", "+") else (-1.0 if a_raw == "-" else float(a_raw.replace(",", ".")))
        b_raw = (m_eq.group(2) or "0").replace(" ", "").replace(",", ".")
        b = float(b_raw)
        c = float(m_eq.group(3).replace(",", "."))
        if a != 0:
            x_val = (c - b) / a
            return f"1) Tenglama: {a:g}x + ({b:g}) = {c:g}\n2) {a:g}x = {c - b:g}\n3) x = {x_val:g}\nJavob: x = {x_val:g}."

    # 3. Sof arifmetik ifoda
    cleaned = low.replace("×", "*").replace("÷", "/").replace(":", "/").replace(",", ".")
    if re.fullmatch(r"[0-9+\-*/().\s]+", cleaned) and re.search(r"\d", cleaned):
        try:
            ans_num = eval(cleaned, {"__builtins__": None}, {})
            return f"1) Ifoda: {text.strip()}\n2) Hisoblash natijasi: {ans_num:g}\nJavob: {ans_num:g}."
        except Exception:
            pass

    if "foiz" in low or "%" in low:
        return "Foiz masalasi bo‘yicha:\n1) Butun miqdor 100% deb olinadi.\n2) p% ulushni topish uchun miqdorni p/100 ga ko‘paytiring.\n3) Qolgan qismni topish uchun umumiy miqdordan sarflangan qismni ayiring."
    if "ehtimol" in low:
        return "Ehtimollik bo‘yicha:\n1) Qulay holatlar soni (m) va barcha holatlar soni (N) ni aniqlang.\n2) P(A) = m / N formula bilan hisoblang.\n3) Ketma-ket tanlashda ehtimollarni ko‘paytiring."
    if "tezlik" in low or "masofa" in low or "vaqt" in low:
        return "Harakat masalasi bo‘yicha:\n1) Masofa S = v × t, tezlik v = S / t, vaqt t = S / v.\n2) Barcha qiymatlarni bir xil birlikka (km va soat, yoki m va sekund) keltiring.\n3) Formulaga qo‘yib hisoblang."

    return f"«{text.strip()}» masalasini yechish tartibi:\n1) Berilgan sonlar va so‘ralayotgan kattalikni yozib oling.\n2) Bog‘lanish formula yoki tenglamasini tuzing.\n3) Oraliq hisobni tekshirib, yakuniy javobni o‘lchov birligi bilan yozing."


@app.route("/api/tutor", methods=["POST"])
def tutor():
    payload = request.get_json(silent=True) or {}
    text = (payload.get("prompt") or "").strip()
    return jsonify({"reply": solve_tutor_prompt(text)})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
