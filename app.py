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
        "title": "Kitob o‘qish rejasi (TIMSS)",
        "question": "Dilnoza 240 betlik kitobning birinchi kuni 25% ini, ikkinchi kuni qolgan qismining 1/3 qismini o‘qidi. U yana necha bet o‘qishi kerak?",
        "options": ["100 bet", "120 bet", "140 bet", "60 bet"],
        "answer": "120 bet",
        "solution": "1-kun: 240 ning 25% = 60 bet. Qoldi: 240 - 60 = 180 bet. 2-kun: 180 / 3 = 60 bet. Jami o‘qildi: 120 bet. Qoldi: 240 - 120 = 120 bet."
    },
    {
        "id": 2,
        "grade": "5-6",
        "program": "PISA",
        "topic": "O‘lchov va geometriya",
        "title": "Bog‘ yo‘lakchasi (PISA)",
        "question": "To‘rtburchak shaklidagi maydonning o‘lchamlari 30 m va 20 m. Ichki tomondan kengligi 2 m bo‘lgan yo‘lakcha o‘tkazildi. Yo‘lakchaning yuzasi necha m²?",
        "options": ["184 m²", "200 m²", "96 m²", "176 m²"],
        "answer": "184 m²",
        "solution": "Katta yuza: 30 * 20 = 600 m². Ichki qism o‘lchamlari: (30 - 4) = 26 m va (20 - 4) = 16 m. Ichki yuza: 26 * 16 = 416 m². Yo‘lakcha yuzasi: 600 - 416 = 184 m²."
    },
    {
        "id": 3,
        "grade": "7-8",
        "program": "PISA",
        "topic": "Ma’lumotlar va diagrammalar",
        "title": "Elektr energiyasi sarfi (PISA)",
        "question": "Oilada o‘rtacha kunlik elektr sarfi 12 kVt·soat. Agar tarif 450 so‘m/kVt·soat bo‘lsa va 30 kunlik oyda sarf 15% kamaytirilsa, oylik to‘lov qancha bo‘ladi?",
        "options": ["137 700 so‘m", "162 000 so‘m", "145 800 so‘m", "129 600 so‘m"],
        "answer": "137 700 so‘m",
        "solution": "Dastlabki 30 kunlik sarf: 12 * 30 = 360 kVt·soat. 15% kamaygach: 360 * 0.85 = 306 kVt·soat. To‘lov: 306 * 450 = 137 700 so‘m."
    },
    {
        "id": 4,
        "grade": "7-8",
        "program": "TIMSS",
        "topic": "Algebra va tenglamalar",
        "title": "Chiziqli bog‘lanish (TIMSS)",
        "question": "Taksi xizmati uchun boshlang‘ich to‘lov 8 000 so‘m va har 1 km yo‘l uchun 2 500 so‘m. Agar yo‘lovchi 28 000 so‘m to‘lagan bo‘lsa, u necha km yo‘l bosgan?",
        "options": ["8 km", "11 km", "6 km", "10 km"],
        "answer": "8 km",
        "solution": "8000 + 2500 * x = 28000 => 2500 * x = 20000 => x = 8 km."
    },
    {
        "id": 5,
        "grade": "9-11",
        "program": "PISA",
        "topic": "Ehtimollik va statistika",
        "title": "Sifat nazorati (PISA)",
        "question": "Qutida 20 ta detal bor, ulardan 4 tasi yaroqsiz. Tasodifiy olingan 2 ta detalning ikkalasi ham yaroqli bo‘lish ehtimoli qanday?",
        "options": ["12/19", "16/25", "4/5", "3/10"],
        "answer": "12/19",
        "solution": "Yaroqli detallar 16 ta. P = (16/20) * (15/19) = (4/5) * (15/19) = 60/95 = 12/19."
    },
    {
        "id": 6,
        "grade": "9-11",
        "program": "TIMSS",
        "topic": "Funksiyalar va grafiklar",
        "title": "Harorat o‘zgarishi (TIMSS)",
        "question": "Suvning harorati t vaqt (daqiqa) o‘tishi bilan T(t) = 18 + 3.5t formula bo‘yicha o‘zgaradi. Qanday vaqtda harorat 53°C ga yetadi?",
        "options": ["10 daqiqa", "15 daqiqa", "12 daqiqa", "8 daqiqa"],
        "answer": "10 daqiqa",
        "solution": "18 + 3.5t = 53 => 3.5t = 35 => t = 10 daqiqa."
    }
]

VIDEO_LESSONS = [
    {
        "grade": "5-6",
        "program": "TIMSS",
        "title": "Kasrlar va foizlarga oid matnli masalalar",
        "desc": "Foiz va qism topish masalalarini qisqa usulda yechish.",
        "url": "https://www.youtube.com/results?search_query=foiz+va+kasr+masalalar+matematika"
    },
    {
        "grade": "7-8",
        "program": "PISA",
        "title": "PISA matematik savodxonlik: jadvallar va foizlar",
        "desc": "Amaliy hayotiy vaziyatlardagi hisob-kitob va tahlil.",
        "url": "https://www.youtube.com/results?search_query=PISA+matematika+masalalar+yechish"
    },
    {
        "grade": "9-11",
        "program": "TIMSS",
        "title": "TIMSS funksiyalar, grafiklar va ehtimollik",
        "desc": "Yuqori sinf o‘quvchilari uchun murakkab tahliliy masalalar.",
        "url": "https://www.youtube.com/results?search_query=TIMSS+matematika+masalalar"
    }
]

PRESENTATIONS = [
    {
        "grade": "5-6",
        "program": "PISA & TIMSS",
        "title": "5–6-sinflarda kasr, yuza va foiz savodxonligi",
        "summary": "Amaliy masalalar tuzish, chizma orqali tahlil qilish va xatolarning oldini olish.",
        "slides": [
            "1-slayd: PISA va TIMSS formatida 5–6-sinf o‘quvchilari uchun asosiy ko‘nikmalar",
            "2-slayd: Qoldiqdan qism topish — bosqichma-bosqich algoritm",
            "3-slayd: Geometrik shakllar yuzasini hisoblashda murakkab konturlar"
        ]
    },
    {
        "grade": "7-8",
        "program": "PISA",
        "title": "7–8-sinflarda ma’lumotlar tahlili va chiziqli bog‘lanish",
        "summary": "Tarif, jadval, grafik va foiz o‘zgarishlarini real hayot bilan bog‘lash.",
        "slides": [
            "1-slayd: Hayotiy vaziyatni matematik modelga o‘tkazish",
            "2-slayd: Foizga oshirish va kamaytirishda tipik xatolar",
            "3-slayd: Chiziqli funksiyalar yordamida prognoz qilish"
        ]
    },
    {
        "grade": "9-11",
        "program": "TIMSS & PISA",
        "title": "9–11-sinflarda ehtimollik, funksiyalar va mantiqiy tahlil",
        "summary": "Imtihon va xalqaro baholash talablariga mos tahliliy yondashuvlar.",
        "slides": [
            "1-slayd: Ketma-ket tanlashda ehtimollikni hisoblash qoidalari",
            "2-slayd: Funksiya grafigi va formulasini amaliy masalada qo‘llash",
            "3-slayd: Javobni mantiqiy tekshirish va vaqtni to‘g‘ri taqsimlash"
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


def ai_tutor_reply(prompt):
    text = (prompt or "").strip()
    low = text.lower()
    if not text:
        return "Savol yoki masala matnini kiriting, bosqichma-bosqich tushuntirib beraman."
    if "foiz" in low or "%" in low:
        return (
            "Foiz masalalarida asosiy qoida:\n"
            "1) Butun miqdor 100% deb olinadi.\n"
            "2) p% ni topish uchun sonni p/100 ga ko‘paytiring.\n"
            "3) Kamayganda (100 - p)%, oshganda (100 + p)% ga ko‘paytiring."
        )
    if "ehtimol" in low:
        return (
            "Ehtimollik masalasida:\n"
            "1) Qulay holatlar sonini barcha mumkin bo‘lgan holatlar soniga bo‘ling.\n"
            "2) Agar ketma-ket tanlash bo‘lsa va qaytarilmasa, umumiy son har safar 1 taga kamayadi."
        )
    if "tenglama" in low or "x" in low:
        return (
            "Tenglamani yechish tartibi:\n"
            "1) Noma’lum (x) qatnashgan hadlarni bir tomonga, sonlarni ikkinchi tomonga o‘tkazing.\n"
            "2) Ishora o‘zgarishiga e’tibor bering va x oldidagi koeffitsiyentga bo‘ling."
        )
    return (
        f"«{text}» bo‘yicha yo‘riqnoma:\n"
        "1) Masalada nima berilgan va nima so‘ralayotganini yozib oling.\n"
        "2) O‘lchov birliklarini bir xil ko‘rinishga keltiring.\n"
        "3) Oraliq natijani mantiqan tekshirib, yakuniy javobni chiqaring."
    )


@app.route("/")
def index():
    return render_template(
        "index.html",
        problems=PROBLEMS,
        videos=VIDEO_LESSONS,
        presentations=PRESENTATIONS,
        results=load_results()
    )


@app.route("/api/submit", methods=["POST"])
def submit_answer():
    payload = request.get_json(silent=True) or {}
    student = (payload.get("student") or "O‘quvchi").strip()
    prob_id = payload.get("problem_id")
    selected = payload.get("selected", "")

    problem = next((p for p in PROBLEMS if p["id"] == prob_id), None)
    if not problem:
        return jsonify({"error": "Masala topilmadi"}), 404

    is_correct = selected == problem["answer"]
    record = {
        "student": student,
        "grade": problem["grade"],
        "program": problem["program"],
        "problem_id": problem["id"],
        "title": problem["title"],
        "selected": selected,
        "correct": is_correct
    }
    results = load_results()
    results.insert(0, record)
    save_results(results[:50])

    return jsonify({
        "correct": is_correct,
        "answer": problem["answer"],
        "solution": problem["solution"],
        "results": results[:50]
    })


@app.route("/api/tutor", methods=["POST"])
def tutor():
    payload = request.get_json(silent=True) or {}
    prompt = payload.get("prompt", "")
    return jsonify({"reply": ai_tutor_reply(prompt)})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
