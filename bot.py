import os
import json
import random
import string
import asyncio
from datetime import datetime

from dotenv import load_dotenv
import aiosqlite
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from aiogram import Bot, Dispatcher, Router, F
from aiogram.types import (
    Message, CallbackQuery,
    InlineKeyboardMarkup, InlineKeyboardButton,
    ReplyKeyboardMarkup, KeyboardButton,
    FSInputFile
)
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup


load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN")

DB_PATH = "quiz_bot.db"

router = Router()


# -------------------- Utils --------------------
def now_str() -> str:
    # Excelda ko‘rishga qulay format
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# -------------------- DB --------------------c
async def init_db():
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("""
        CREATE TABLE IF NOT EXISTS quizzes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            teacher_id INTEGER NOT NULL,
            code TEXT NOT NULL UNIQUE,
            subject TEXT NOT NULL,
            num_questions INTEGER NOT NULL,
            num_options INTEGER NOT NULL,
            created_at TEXT NOT NULL
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS questions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            quiz_id INTEGER NOT NULL,
            q_index INTEGER NOT NULL,
            q_text TEXT NOT NULL,
            options_json TEXT NOT NULL,
            correct_index INTEGER NOT NULL,
            FOREIGN KEY (quiz_id) REFERENCES quizzes(id)
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS attempts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            quiz_id INTEGER NOT NULL,
            student_tg_id INTEGER NOT NULL,
            student_first TEXT NOT NULL,
            student_last TEXT NOT NULL,
            correct INTEGER NOT NULL,
            wrong INTEGER NOT NULL,
            started_at TEXT NOT NULL,
            finished_at TEXT,
            FOREIGN KEY (quiz_id) REFERENCES quizzes(id)
        )
        """)
        await db.execute("""
        CREATE TABLE IF NOT EXISTS answers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            attempt_id INTEGER NOT NULL,
            question_id INTEGER NOT NULL,
            chosen_index INTEGER NOT NULL,
            is_correct INTEGER NOT NULL,
            FOREIGN KEY (attempt_id) REFERENCES attempts(id),
            FOREIGN KEY (question_id) REFERENCES questions(id)
        )
        """)
        await db.commit()


async def gen_unique_code(db) -> str:
    # 5 xonali random kod (00000..99999), UNIQUE bo‘lishi shart
    for _ in range(50):
        code = "".join(random.choices(string.digits, k=5))
        cur = await db.execute("SELECT 1 FROM quizzes WHERE code = ?", (code,))
        row = await cur.fetchone()
        if not row:
            return code
    return "".join(random.choices(string.digits, k=5))


async def create_quiz(teacher_id: int, subject: str, num_q: int, num_opt: int) -> tuple[int, str]:
    async with aiosqlite.connect(DB_PATH) as db:
        code = await gen_unique_code(db)
        cur = await db.execute(
            "INSERT INTO quizzes (teacher_id, code, subject, num_questions, num_options, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (teacher_id, code, subject, num_q, num_opt, now_str())
        )
        await db.commit()
        return cur.lastrowid, code


async def add_question(quiz_id: int, q_index: int, q_text: str, options: list[str], correct_index: int):
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "INSERT INTO questions (quiz_id, q_index, q_text, options_json, correct_index) VALUES (?, ?, ?, ?, ?)",
            (quiz_id, q_index, q_text, json.dumps(options, ensure_ascii=False), correct_index)
        )
        await db.commit()


async def get_quiz_by_code(code: str):
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT id, teacher_id, subject, num_questions, num_options FROM quizzes WHERE code = ?",
            (code,)
        )
        return await cur.fetchone()


async def get_questions(quiz_id: int):
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT id, q_index, q_text, options_json, correct_index FROM questions WHERE quiz_id = ? ORDER BY q_index ASC",
            (quiz_id,)
        )
        rows = await cur.fetchall()
        out = []
        for r in rows:
            out.append({
                "id": r[0],
                "q_index": r[1],
                "text": r[2],
                "options": json.loads(r[3]),
                "correct": r[4],
            })
        return out


async def create_attempt(quiz_id: int, student_tg_id: int, first: str, last: str) -> int:
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "INSERT INTO attempts (quiz_id, student_tg_id, student_first, student_last, correct, wrong, started_at) VALUES (?, ?, ?, ?, 0, 0, ?)",
            (quiz_id, student_tg_id, first, last, now_str())
        )
        await db.commit()
        return cur.lastrowid


async def save_answer(attempt_id: int, question_id: int, chosen_index: int, is_correct: int):
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "INSERT INTO answers (attempt_id, question_id, chosen_index, is_correct) VALUES (?, ?, ?, ?)",
            (attempt_id, question_id, chosen_index, is_correct)
        )
        if is_correct:
            await db.execute("UPDATE attempts SET correct = correct + 1 WHERE id = ?", (attempt_id,))
        else:
            await db.execute("UPDATE attempts SET wrong = wrong + 1 WHERE id = ?", (attempt_id,))
        await db.commit()


async def finish_attempt(attempt_id: int):
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("UPDATE attempts SET finished_at = ? WHERE id = ?", (now_str(), attempt_id))
        await db.commit()


async def get_teacher_quizzes(teacher_id: int):
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT id, code, subject, num_questions, created_at FROM quizzes WHERE teacher_id = ? ORDER BY id DESC",
            (teacher_id,)
        )
        return await cur.fetchall()


async def get_attempts_for_quiz(quiz_id: int):
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT student_tg_id, student_first, student_last, correct, wrong, started_at, finished_at "
            "FROM attempts WHERE quiz_id = ? ORDER BY finished_at DESC, started_at DESC",
            (quiz_id,)
        )
        return await cur.fetchall()


# -------------------- Keyboards --------------------
def kb_main_bottom():
    # Pastdagi universal tugmalar
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="👨‍🏫 O‘qituvchi"), KeyboardButton(text="👨‍🎓 Talaba")],
            [KeyboardButton(text="👨‍💻 Dasturchi")]
        ],
        resize_keyboard=True,
        one_time_keyboard=False
    )


def kb_options_count():
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="1", callback_data="optcnt:1"),
            InlineKeyboardButton(text="2", callback_data="optcnt:2"),
            InlineKeyboardButton(text="3", callback_data="optcnt:3"),
            InlineKeyboardButton(text="4", callback_data="optcnt:4"),
        ]
    ])


def kb_answers(options: list[str], qid: int):
    rows = []
    for i, opt in enumerate(options, start=1):
        rows.append([InlineKeyboardButton(text=f"{i}) {opt}", callback_data=f"ans:{qid}:{i}")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def kb_teacher_menu():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🧾 Test yaratish", callback_data="tmenu:create")],
        [InlineKeyboardButton(text="📊 Natijalar / Excel", callback_data="tmenu:results")]
    ])


# -------------------- FSM States --------------------
class TeacherCreate(StatesGroup):
    subject = State()
    num_questions = State()
    num_options = State()
    q_text = State()
    opt_text = State()
    correct = State()


class StudentFlow(StatesGroup):
    code = State()
    first = State()
    last = State()
    in_quiz = State()


# -------------------- Start + Bottom buttons --------------------
@router.message(CommandStart())
async def start(m: Message, state: FSMContext):
    await state.clear()
    await m.answer(
        "Assalomu alaykum!\n\n"
        "Bu Test/Quiz bot.\n"
        "Pastdagi tugmalardan birini tanlang:",
        reply_markup=kb_main_bottom()
    )


@router.message(F.text == "👨‍💻 Dasturchi")
async def dev_btn(m: Message):
    await m.answer("👨‍💻 Dasturchi: https://t.me/LOGO_55")


@router.message(F.text == "👨‍🏫 O‘qituvchi")
async def teacher_btn(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("👨‍🏫 O‘qituvchi menyusi:", reply_markup=kb_teacher_menu())


@router.message(F.text == "👨‍🎓 Talaba")
async def student_btn(m: Message, state: FSMContext):
    await state.clear()
    await state.set_state(StudentFlow.code)
    await m.answer("👨‍🎓 Talaba bo‘limi.\n\n5 xonali test kodini kiriting (masalan: 01234):")


# -------------------- Teacher Menu --------------------
@router.callback_query(F.data == "tmenu:create")
async def t_create(c: CallbackQuery, state: FSMContext):
    await state.clear()
    await state.set_state(TeacherCreate.subject)
    await c.message.answer("Fan nomini yozing (masalan: Matematika):")
    await c.answer()


@router.callback_query(F.data == "tmenu:results")
async def t_results(c: CallbackQuery):
    quizzes = await get_teacher_quizzes(c.from_user.id)
    if not quizzes:
        await c.message.answer("Sizda hali test yo‘q. Avval test yarating.")
        await c.answer()
        return

    kb = []
    for q in quizzes[:20]:
        quiz_id, code, subject, numq, created_at = q
        kb.append([InlineKeyboardButton(
            text=f"{subject} | {code} | {numq} ta",
            callback_data=f"respick:{quiz_id}"
        )])

    await c.message.answer(
        "Qaysi test natijalarini olamiz? Tanlang:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=kb)
    )
    await c.answer()


@router.callback_query(F.data.startswith("respick:"))
async def t_results_pick(c: CallbackQuery):
    quiz_id = int(c.data.split(":")[1])
    attempts = await get_attempts_for_quiz(quiz_id)

    if not attempts:
        await c.message.answer("Bu testdan hali hech kim ishlamagan.")
        await c.answer()
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Natijalar"

    headers = ["#", "Talaba TG ID", "Ism", "Familya", "To‘g‘ri", "Noto‘g‘ri", "Boshlagan", "Tugatgan"]
    ws.append(headers)

    for idx, a in enumerate(attempts, start=1):
        tg_id, first, last, correct, wrong, started, finished = a
        ws.append([idx, tg_id, first, last, correct, wrong, started, finished or "—"])

    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 18

    filename = f"natijalar_{quiz_id}.xlsx"
    wb.save(filename)

    top5 = attempts[:5]
    summary_lines = []
    for a in top5:
        tg_id, first, last, correct, wrong, started, finished = a
        summary_lines.append(f"- {first} {last} ({tg_id}) — ✅ {correct} / ❌ {wrong} | 🏁 {finished or '—'}")

    await c.message.answer("📊 Natijalar (top 5):\n" + "\n".join(summary_lines) + "\n\nExcel faylni yuboryapman…")
    await c.message.answer_document(FSInputFile(filename))
    await c.answer()

    try:
        os.remove(filename)
    except:
        pass


# -------------------- Teacher Create Flow --------------------
@router.message(TeacherCreate.subject)
async def t_subject(m: Message, state: FSMContext):
    subject = (m.text or "").strip()
    if not subject:
        await m.answer("Fan nomi bo‘sh bo‘lmasin. Qayta yozing:")
        return
    await state.update_data(subject=subject)
    await state.set_state(TeacherCreate.num_questions)
    await m.answer("Test nechta savoldan iborat bo‘lsin? (masalan: 20)")


@router.message(TeacherCreate.num_questions)
async def t_numq(m: Message, state: FSMContext):
    try:
        num_q = int((m.text or "").strip())
        if not (1 <= num_q <= 200):
            raise ValueError
    except:
        await m.answer("Son noto‘g‘ri. 1..200 oralig‘ida kiriting (masalan: 20):")
        return

    await state.update_data(num_questions=num_q)
    await state.set_state(TeacherCreate.num_options)
    await m.answer("Variantlar nechta bo‘lsin? 1..4 dan tanlang:", reply_markup=kb_options_count())


@router.callback_query(TeacherCreate.num_options, F.data.startswith("optcnt:"))
async def t_numopt(c: CallbackQuery, state: FSMContext):
    num_opt = int(c.data.split(":")[1])
    await state.update_data(num_options=num_opt)

    data = await state.get_data()
    quiz_id, code = await create_quiz(
        teacher_id=c.from_user.id,
        subject=data["subject"],
        num_q=data["num_questions"],
        num_opt=num_opt
    )
    await state.update_data(quiz_id=quiz_id, code=code, q_index=1)

    await state.set_state(TeacherCreate.q_text)
    await c.message.answer(
        f"✅ Test yaratildi!\n"
        f"Fan: {data['subject']}\n"
        f"Savollar: {data['num_questions']} ta\n"
        f"Variantlar: {num_opt} ta\n\n"
        f"Endi 1-savol matnini yozing:"
    )
    await c.answer()


@router.message(TeacherCreate.q_text)
async def t_qtext(m: Message, state: FSMContext):
    q_text = (m.text or "").strip()
    if not q_text:
        await m.answer("Savol bo‘sh bo‘lmasin. Qayta yozing:")
        return

    data = await state.get_data()
    await state.update_data(current_q_text=q_text, options=[], opt_i=1)
    await state.set_state(TeacherCreate.opt_text)
    await m.answer("1-variant matnini kiriting:")


@router.message(TeacherCreate.opt_text)
async def t_opttext(m: Message, state: FSMContext):
    opt = (m.text or "").strip()
    if not opt:
        await m.answer("Variant bo‘sh bo‘lmasin. Qayta kiriting:")
        return

    data = await state.get_data()
    options = data.get("options", [])
    options.append(opt)

    num_opt = data["num_options"]
    await state.update_data(options=options)

    if len(options) < num_opt:
        await m.answer(f"{len(options)+1}-variant matnini kiriting:")
        return

    await state.set_state(TeacherCreate.correct)
    await m.answer(f"Qaysi variant to‘g‘ri? 1..{num_opt} sonini yozing:")


@router.message(TeacherCreate.correct)
async def t_correct(m: Message, state: FSMContext):
    data = await state.get_data()
    num_opt = data["num_options"]

    try:
        correct = int((m.text or "").strip())
        if not (1 <= correct <= num_opt):
            raise ValueError
    except:
        await m.answer(f"Noto‘g‘ri. 1..{num_opt} oralig‘ida kiriting:")
        return

    quiz_id = data["quiz_id"]
    q_index = data["q_index"]
    q_text = data["current_q_text"]
    options = data["options"]

    await add_question(quiz_id, q_index, q_text, options, correct)

    if q_index >= data["num_questions"]:
        code = data["code"]
        await state.clear()
        await m.answer(
            f"🎉 Test tuzish yakunlandi!\n\n"
            f"✅ Talabalarga beriladigan 5 xonali kod: **{code}**\n\n"
            f"O‘qituvchi menyusi:",
            reply_markup=kb_teacher_menu(),
            parse_mode="Markdown"
        )
        return

    q_index += 1
    await state.update_data(q_index=q_index)
    await state.set_state(TeacherCreate.q_text)
    await m.answer(f"{q_index}-savol matnini yozing:")


# -------------------- Student Flow --------------------
@router.message(StudentFlow.code)
async def s_code(m: Message, state: FSMContext):
    code = (m.text or "").strip()
    if not (code.isdigit() and len(code) == 5):
        await m.answer("Kod 5 xonali son bo‘lishi kerak. Qayta kiriting (masalan: 01234):")
        return

    quiz = await get_quiz_by_code(code)
    if not quiz:
        await m.answer("Bunday kod topilmadi. Qayta tekshirib kiriting:")
        return

    quiz_id, teacher_id, subject, numq, numopt = quiz
    await state.update_data(code=code, quiz_id=quiz_id, subject=subject)
    await state.set_state(StudentFlow.first)
    await m.answer(f"✅ Test topildi: {subject}\n\nIsmingizni kiriting:")


@router.message(StudentFlow.first)
async def s_first(m: Message, state: FSMContext):
    first = (m.text or "").strip()
    if not first:
        await m.answer("Ism bo‘sh bo‘lmasin. Qayta kiriting:")
        return
    await state.update_data(first=first)
    await state.set_state(StudentFlow.last)
    await m.answer("Familyangizni kiriting:")


@router.message(StudentFlow.last)
async def s_last(m: Message, state: FSMContext):
    last = (m.text or "").strip()
    if not last:
        await m.answer("Familya bo‘sh bo‘lmasin. Qayta kiriting:")
        return

    data = await state.get_data()
    quiz_id = data["quiz_id"]

    attempt_id = await create_attempt(
        quiz_id=quiz_id,
        student_tg_id=m.from_user.id,
        first=data["first"],
        last=last
    )

    questions = await get_questions(quiz_id)
    if not questions:
        await state.clear()
        await m.answer("Test hali to‘liq tuzilmagan. O‘qituvchidan so‘rang.")
        return

    await state.update_data(last=last, attempt_id=attempt_id, questions=questions, pos=0)
    await state.set_state(StudentFlow.in_quiz)

    # 1-savolni yuboramiz
    q = questions[0]
    text = f"📝 Savol 1/{len(questions)}:\n{q['text']}"
    await m.answer(text, reply_markup=kb_answers(q["options"], q["id"]))


@router.callback_query(StudentFlow.in_quiz, F.data.startswith("ans:"))
async def s_answer(c: CallbackQuery, state: FSMContext):
    _, qid_str, choice_str = c.data.split(":")
    qid = int(qid_str)
    choice = int(choice_str)

    data = await state.get_data()
    questions = data["questions"]
    pos = data["pos"]
    attempt_id = data["attempt_id"]

    current = questions[pos]
    if current["id"] != qid:
        await c.answer("Bu eski savol tugmasi 🙂", show_alert=True)
        return

    is_correct = 1 if choice == current["correct"] else 0
    await save_answer(attempt_id, qid, choice, is_correct)

    # Keyingi savolga o‘tamiz
    pos += 1

    # ✅ Eng muhim: talabada savol+variantlar bitta xabarda update bo‘ladi
    if pos >= len(questions):
        await finish_attempt(attempt_id)

        async with aiosqlite.connect(DB_PATH) as db:
            cur = await db.execute("SELECT correct, wrong, started_at, finished_at FROM attempts WHERE id = ?", (attempt_id,))
            correct, wrong, started_at, finished_at = await cur.fetchone()

        await state.clear()

        try:
            await c.message.edit_text(
                f"✅ Test yakunlandi!\n\n"
                f"To‘g‘ri: {correct}\n"
                f"Noto‘g‘ri: {wrong}\n\n"
                f"Boshlagan: {started_at}\n"
                f"Tugatgan: {finished_at}\n\n"
                f"Pastdagi tugmalar orqali yana davom etishingiz mumkin."
            )
        except:
            await c.message.answer(
                f"✅ Test yakunlandi!\n\n"
                f"To‘g‘ri: {correct}\n"
                f"Noto‘g‘ri: {wrong}\n\n"
                f"Boshlagan: {started_at}\n"
                f"Tugatgan: {finished_at}"
            )

        await c.answer()
        return

    await state.update_data(pos=pos)

    next_q = questions[pos]
    text = f"📝 Savol {pos+1}/{len(questions)}:\n{next_q['text']}"

    # shu xabarni o‘zini yangilaymiz (oldingi tugmalar avtomatik ketadi)
    await c.message.edit_text(text, reply_markup=kb_answers(next_q["options"], next_q["id"]))
    await c.answer()


# -------------------- Extra commands --------------------
@router.message(Command("teacher"))
async def cmd_teacher(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("👨‍🏫 O‘qituvchi menyusi:", reply_markup=kb_teacher_menu())


@router.message(Command("student"))
async def cmd_student(m: Message, state: FSMContext):
    await state.clear()
    await state.set_state(StudentFlow.code)
    await m.answer("👨‍🎓 Talaba bo‘limi.\n5 xonali kodni kiriting:")


# -------------------- Main --------------------
async def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN topilmadi. .env ichiga BOT_TOKEN yozing.")

    await init_db()

    bot = Bot(BOT_TOKEN)
    dp = Dispatcher()
    dp.include_router(router)

    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
