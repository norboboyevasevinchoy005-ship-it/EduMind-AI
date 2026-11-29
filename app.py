import json
import os
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)
RESULTS_FILE = "results.json"

PROBLEMS = [
    {
        "id": 1,
        "grade": "5-6",
        "program": "TIMSS",
        "topic": "Kasrlar va foizlar",
        "title": "Kitob o‘qish rejasi",
        "question": "Dilnoza 240 betlik kitobning birinchi kuni 25% ini, ikkinchi kuni qolgan qismining 1/3 qismini o‘qidi. U yana necha bet o‘qishi kerak?",
        "options": ["100 bet", "120 bet", "140 bet", "60 bet"],
        "answer": "120 bet",
        "solution": "1-kun: 240 ning 25% = 60 bet. Qoldi: 180 bet. 2-kun: 180 / 3 = 60 bet. Jami 120 bet o‘qildi, yana 120 bet qoldi."
    },
    {
        "id": 2,
        "grade": "5-6",
        "program": "PISA",
        "topic": "O‘lchov va geometriya",
        "title": "Bog‘ yo‘lakchasi",
        "question": "To‘rtburchak maydonning o‘lchamlari 30 m va 20 m. Ichki tomondan kengligi 2 m bo‘lgan yo‘lakcha o‘tkazildi. Yo‘lakchaning yuzasi necha m²?",
        "options": ["184 m²", "200 m²", "96 m²", "176 m²"],
        "answer": "184 m²",
        "solution": "Katta yuza: 30 * 20 = 600 m². Ichki o‘lchamlar: 26 m va 16 m, yuzasi: 26 * 16 = 416 m². Yo‘lakcha: 600 - 416 = 184 m²."
    },
    {
        "id": 3,
        "grade": "7-8",
        "program": "PISA",
        "topic": "Ma’lumotlar va foizlar",
        "title": "Elektr energiyasi tejamkorligi",
        "question": "Oila kuniga o‘rtacha 12 kVt·soat elektr ishlatadi. Tarif 450 so‘m/kVt·soat. 30 kunlik oyda sarf 15% kamaytirilsa, oylik to‘lov qancha bo‘ladi?",
        "options": ["137 700 so‘m", "162 000 so‘m", "145 800 so‘m", "129 600 so‘m"],
        "answer": "137 700 so‘m",
        "solution": "30 kunda: 12 * 30 = 360 kVt·soat. 15% kamaygach: 360 * 0.85 = 306 kVt·soat. To‘lov: 306 * 450 = 137 700 so‘m."
    },
    {
        "id": 4,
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
        "id": 5,
        "grade": "9-11",
        "program": "PISA",
        "topic": "Ehtimollik va statistika",
        "title": "Sifat nazorati",
        "question": "Qutida 20 ta detal bor, 4 tasi yaroqsiz. Tasodifiy olingan 2 ta detalning ikkalasi ham yaroqli bo‘lish ehtimoli qanday?",
        "options": ["12/19", "16/25", "4/5", "3/10"],
        "answer": "12/19",
        "solution": "Yaroqli detallar 16 ta. P = (16/20) * (15/19) = 60/95 = 12/19."
    },
    {
        "id": 6,
        "grade": "9-11",
        "program": "TIMSS",
        "topic": "Funksiyalar va grafiklar",
        "title": "Harorat grafigi",
        "question": "Suv harorati T(t) = 18 + 3.5t formula bo‘yicha o‘zgaradi (t — daqiqa). Qanday vaqtda harorat 53°C ga yetadi?",
        "options": ["10 daqiqa", "15 daqiqa", "12 daqiqa", "8 daqiqa"],
        "answer": "10 daqiqa",
        "solution": "18 + 3.5t = 53 => 3.5t = 35 => t = 10 daqiqa."
    }
]

TOPIC_TESTS = [
    {
        "id": 101,
        "grade": "5-6",
        "topic": "Kasrlar va foizlar",
        "question": "Sonning 20% i 30 ga teng bo‘lsa, shu sonni toping.",
        "options": ["120", "150", "180", "90"],
        "answer": "150",
        "explanation": "0.20 * x = 30 => x = 30 / 0.20 = 150."
    },
    {
        "id": 102,
        "grade": "7-8",
        "topic": "Algebra va tenglamalar",
        "question": "3(x - 4) = 15 tenglamaning ildizini toping.",
        "options": ["9", "7", "5", "1"],
        "answer": "9",
        "explanation": "x - 4 = 5 => x = 9."
    },
    {
        "id": 103,
        "grade": "9-11",
        "topic": "Ehtimollik va statistika",
        "question": "Tangani 1 marta tashlaganda gerb tushish ehtimoli nechaga teng?",
        "options": ["1/2", "1/3", "1/4", "1"],
        "answer": "1/2",
        "explanation": "Qulay holat 1 ta, jami holat 2 ta => 1/2."
    }
]

VIDEO_LESSONS = [
    {
        "grade": "5-6",
        "topic": "Kasrlar va foizlar",
        "title": "Foiz va kasrga oid masalalarni yechish",
        "desc": "Matnli masalalarni qisqa va aniq tahlil qilish bo‘yicha videodars.",
        "url": "https://www.youtube.com/results?search_query=foiz+va+kasr+masalalar+matematika"
    },
    {
        "grade": "7-8",
        "topic": "Algebra va PISA",
        "title": "PISA va TIMSS amaliy masalalari",
        "desc": "Jadval, foiz va tenglama tuzish usullari.",
        "url": "https://www.youtube.com/results?search_query=PISA+matematika+masalalar+yechish"
    },
    {
        "grade": "9-11",
        "topic": "Funksiyalar va ehtimollik",
        "title": "Yuqori sinf uchun TIMSS va ehtimollik",
        "desc": "Funksiyalar va ehtimollik masalalarini tahlil qilish.",
        "url": "https://www.youtube.com/results?search_query=TIMSS+matematika+masalalar"
    }
]

PRESENTATIONS = [
    {
        "grade": "5-6",
        "topic": "Kasrlar va geometriya",
        "title": "5–6-sinf taqdimoti: Kasr, foiz va yuza",
        "slides": [
            "1-slayd: Mavzu maqsadi va hayotiy bog‘lanish",
            "2-slayd: Foiz va kasrni o‘zaro bog‘lash qoidalari",
            "3-slayd: Murakkab shakllar yuzasini topish namunasi"
        ]
    },
    {
        "grade": "7-8",
        "topic": "Algebra va ma’lumotlar",
        "title": "7–8-sinf taqdimoti: Chiziqli bog‘lanish va foizlar",
        "slides": [
            "1-slayd: Hayotiy vaziyatdan matematik modelga",
            "2-slayd: Tarif va foiz o‘zgarishlarini hisoblash",
            "3-slayd: Mustahkamlash savollari"
        ]
    },
    {
        "grade": "9-11",
        "topic": "Ehtimollik va funksiyalar",
        "title": "9–11-sinf taqdimoti: Ehtimollik va funksiyalar",
        "slides": [
            "1-slayd: Ehtimollik tushunchasi va hisoblash usullari",
            "2-slayd: Chiziqli funksiya grafigi va amaliy qo‘llanishi",
            "3-slayd: Xalqaro baholash topshiriqlarini tahlil qilish"
        ]
    }
]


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


@app.route("/")
def index():
    return render_template(
        "index.html",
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


@app.route("/api/tutor", methods=["POST"])
def tutor():
    payload = request.get_json(silent=True) or {}
    text = (payload.get("prompt") or "").strip()
    low = text.lower()
    if not text:
        reply = "Savol yoki masala matnini kiriting, bosqichma-bosqich tushuntirib beraman."
    elif "foiz" in low or "%" in low:
        reply = "Foiz masalalarida: 1) Butun miqdor 100% deb olinadi. 2) p% ni topish uchun sonni p/100 ga ko‘paytiring."
    elif "ehtimol" in low:
        reply = "Ehtimollik: Qulay holatlar sonini barcha mumkin bo‘lgan holatlar soniga bo‘ling."
    else:
        reply = f"«{text}» bo‘yicha: 1) Berilganlarni yozing. 2) Formula yoki tenglama tuzing. 3) Javobni tekshiring."
    return jsonify({"reply": reply})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
