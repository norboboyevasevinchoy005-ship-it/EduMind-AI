import os
import json
from datetime import datetime
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)
DATA_FILE = "results.json"

QUESTIONS = [
    {
        "id": 1,
        "type": "PISA",
        "topic": "Algebra va nisbatlar",
        "question": "Sinfdagi 30 nafar o‘quvchining 60 foizi olimpiadada qatnashdi. Ularning 1/3 qismi g‘olib bo‘ldi. Necha nafar o‘quvchi g‘olib bo‘lgan?",
        "options": ["4", "6", "10", "18"],
        "answer": "6",
        "explanation": "1) 30 ning 60% i = 30 * 0.6 = 18 nafar qatnashchi. 2) 18 ning 1/3 qismi = 18 / 3 = 6 nafar g‘olib."
    },
    {
        "id": 2,
        "type": "TIMSS",
        "topic": "Geometriya va o‘lchovlar",
        "question": "To‘g‘ri to‘rtburchak shaklidagi bog‘ning bo‘yi 24 m, eni esa bo‘yidan 2 marta qisqa. Bog‘ning perimetrini toping.",
        "options": ["36 m", "48 m", "72 m", "288 m"],
        "answer": "72 m",
        "explanation": "1) Eni = 24 / 2 = 12 m. 2) Perimetr P = 2 * (24 + 12) = 2 * 36 = 72 m."
    },
    {
        "id": 3,
        "type": "PISA",
        "topic": "Ma’lumotlar va ehtimollik",
        "question": "Qutida 5 ta ko‘k, 3 ta qizil va 2 ta yashil shar bor. Tasodifiy olingan bitta sharning qizil bo‘lish ehtimoli necha foiz?",
        "options": ["20%", "30%", "50%", "3%"],
        "answer": "30%",
        "explanation": "Jami sharlar: 5 + 3 + 2 = 10 ta. Qizil sharlar 3 ta bo‘lgani uchun ehtimollik: (3 / 10) * 100% = 30%."
    }
]

def load_results():
    if not os.path.exists(DATA_FILE):
        return []
    with open(DATA_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

def save_result(entry):
    results = load_results()
    results.append(entry)
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)

@app.route("/")
def index():
    return render_template("index.html", questions=QUESTIONS)

@app.route("/submit", methods=["POST"])
def submit():
    data = request.json
    student_name = data.get("student_name", "Noma'lum o‘quvchi").strip() or "Noma'lum o‘quvchi"
    answers = data.get("answers", {})
    score = 0
    details = []

    for q in QUESTIONS:
        qid = str(q["id"])
        user_ans = answers.get(qid, "")
        is_correct = (user_ans == q["answer"])
        if is_correct:
            score += 1
        details.append({
            "id": q["id"],
            "topic": q["topic"],
            "correct": is_correct,
            "correct_answer": q["answer"],
            "explanation": q["explanation"]
        })

    percent = round((score / len(QUESTIONS)) * 100, 1)
    entry = {
        "student_name": student_name,
        "score": score,
        "total": len(QUESTIONS),
        "percent": percent,
        "details": details,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M")
    }
    save_result(entry)
    return jsonify(entry)

@app.route("/results", methods=["GET"])
def get_results():
    return jsonify(load_results())

@app.route("/ask", methods=["POST"])
def ask():
    data = request.json
    question = data.get("question", "").strip()
    if not question:
        return jsonify({"reply": "Iltimos, savolingizni yozing."})

    reply = (
        f"Savol qabul qilindi: «{question}».\n\n"
        "PISA/TIMSS yondashuvi bo‘yicha yechim bosqichlari:\n"
        "1. Berilgan ma’lumotlarni ajratib oling.\n"
        "2. Kattaliklar orasidagi bog‘liqlikni (formula yoki nisbat) tuzing.\n"
        "3. Hisoblashni bajaring va javobni masala shartiga solishtirib tekshiring."
    )
    return jsonify({"reply": reply})

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
