import streamlit as st
import pandas as pd
import random
import json
import asyncio
import io
import os
import tempfile
import urllib.parse
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import edge_tts
from google import genai
from google.genai import types

# ==============================================================================
# 1. БЕТ БАПТАУЛАРЫ ЖӘНЕ ДИЗАЙН (UI/UX & ҚОЛЖЕТІМДІЛІК)
# ==============================================================================
st.set_page_config(
    page_title="EBBQ AI — Инклюзивті Информатика Платформасы",
    page_icon="🤖",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Сессия күйін (Session State) бастапқы баптау
if "students_df" not in st.session_state:
    st.session_state.students_df = pd.DataFrame({
        "ID": [1, 2, 3, 4],
        "Оқушы": ["Нартайұлы Сұлтан", "Асан", "Айша", "Арафат"],
        "Сынып": ["2-сынып", "3-сынып", "6-сынып", "9-сынып"],
        "Қолдау деңгейі": ["2-деңгей (Ішінара қолдау)", "1-деңгей (Тұрақты қолдау)", "2-деңгей (Ішінара қолдау)", "3-деңгей (Өздігінен)"],
        "Ерекшелігі": ["Визуалды тірек + аудио қажет", "Қысқа қадамдық нұсқау + аудио", "Сәйкестендіру + ірі қаріп", "Алгоритмдік талдау + кеңейтілген"]
    })

if "history" not in st.session_state:
    st.session_state.history = []

if "current_package" not in st.session_state:
    st.session_state.current_package = None

if "analysis_result" not in st.session_state:
    st.session_state.analysis_result = ""

if "quiz_answers" not in st.session_state:
    st.session_state.quiz_answers = {}

if "shuffled_options" not in st.session_state:
    st.session_state.shuffled_options = {}

if "step_checks" not in st.session_state:
    st.session_state.step_checks = {}

# ==============================================================================
# 2. ҚР ИНФОРМАТИКА БАҒДАРЛАМАСЫНЫҢ БАЗАСЫ (1-9 СЫНЫПТАР)
# ==============================================================================
CURRICULUM_DB = {
    "1-сынып": [
        ("1.1.1.1 — Компьютердің негізгі құрылғылары", "Компьютердің негізгі құрылғыларын (монитор, жүйелік блок, пернетақта, тінтуір) тану"),
        ("1.2.1.1 — Фигуралар салу (Paint)", "Қарапайым графикалық редакторда фигураларды салу және бояу")
    ],
    "2-сынып": [
        ("2.2.4.1 — Дыбысты жазу, өңдеу және ойнату", "2.2.4.1. дыбысты жазу, өңдеу және ойнату"),
        ("2.1.2.1 — Пернетақтамен жұмыс", "2.1.2.1. пернетақтадағы арнайы пернелердің қызметін білу"),
        ("2.3.1.1 — Алгоритм ұғымы", "2.3.1.1. тармақталу және цикл ұғымдарын түсіну")
    ],
    "3-сынып": [
        ("3.2.1.1 — Мәтіндік редакторда жұмыс", "3.2.1.1. мәтінді теру, редакциялау және пішімдеу"),
        ("3.3.2.1 — Scratch ойын ортасы", "3.3.2.1. кейіпкерлердің қозғалысын бағдарламалау")
    ],
    "4-сынып": [
        ("4.2.3.1 — Презентация құру", "4.2.3.1. слайдтарға мәтін мен сурет кірістіру"),
        ("4.4.1.1 — Интернеттегі қауіпсіздік", "4.4.1.1. желідегі қауіпсіздік ережелерін сақтау")
    ],
    "5-сынып": [
        ("5.1.1.1 — Ақпараттың түрлері мен қасиеттері", "5.1.1.1. әртүрлі ақпарат түрлерін атау және көрсету"),
        ("5.3.2.2 — Scratch-тегі шартты операторлар", "5.3.2.2. алгоритмді сөз түрінде және блок-сызба түрінде ұсыну")
    ],
    "6-сынып": [
        ("6.3.1.1 — 3D модельдеу негіздері", "6.3.1.1. 3D-редактордың құралдарын қолдану"),
        ("6.3.2.1 — Python тілімен танысу", "6.3.2.1. Python тілінде сызықтық алгоритмдерді жазу")
    ],
    "7-сынып": [
        ("7.1.1.1 — Ақпаратты өлшеу бірліктері", "7.1.1.1. ақпараттың өлшем бірліктерін (бит, байт, КБ, МБ) ауыстыру"),
        ("7.3.3.1 — Python-да тармақталу операторлары", "7.3.3.1. Python программалау тілінде тармақталған алгоритмдерді жазу")
    ],
    "8-сынып": [
        ("8.2.2.1 — Excel-дегі формулалар мен диаграммалар", "8.2.2.1. электрондық кестеде есептеулер жүргізу"),
        ("8.3.3.2 — Python-да цикл операторлары (for, while)", "8.3.3.2. while және for цикл операторларын қолдану")
    ],
    "9-сынып": [
        ("9.2.1.1 — Деректер қоры және сұрыптау", "9.2.1.1. деректер қорында іздеу және сұрыптау әдістерін қолдану"),
        ("9.3.3.1 — Python-да бірөлшемді массивтер (тізімдер)", "9.3.3.1. бірөлшемді массивтерді пайдаланып программа құру")
    ]
}

# ==============================================================================
# 3. ТОЛЫҚ ДЕМО-РЕЖИМ ДЕРЕКТЕРІ (API КІЛТСІЗ 100% ЖҰМЫС ІСТЕЙДІ)
# ==============================================================================
DEMO_PACKAGES = {
    "2.2.4.1 — Дыбысты жазу, өңдеу және ойнату": {
        "topic": "Дыбысты жазу, өңдеу және ойнату",
        "goal": "2.2.4.1. дыбысты жазу, өңдеу және ойнату",
        "class_task": {
            "summary": "Сынып оқушылары дыбыс жазу бағдарламасында (Sound Recorder / Audacity) 10 секундтық сәлемдесу жазып, артық үзіндісін қиып (өңдеп), MP3 форматында сақтайды.",
            "questions": [
                {"q": "Дыбысты өңдеу бағдарламасында 'Кесу' (Trim) құралы не үшін қажет?", "options": ["Жазбаның басындағы немесе соңындағы артық шуды алып тастау үшін", "Дыбысты суретке айналдыру үшін", "Компьютерді өшіру үшін"], "answer": "Жазбаның басындағы немесе соңындағы артық шуды алып тастау үшін"},
                {"q": "Қай файл кеңейтімі дыбыстық файлға жатады?", "options": [".mp3", ".docx", ".jpg"], "answer": ".mp3"}
            ]
        },
        "ebq_task": {
            "greeting": "Сәлем, {student}! Бүгін біз компьютерде дыбысты жазуды, өңдеуді және ойнатуды үйренеміз.",
            "audio_script": "Сәлем, {student}! Саған компьютерде дыбыспен жұмыс істеу ұнай ма? Бүгінгі сабақта дыбысты жазу, оны өңдеу және ойнату туралы білеміз. Кәне, тапсырмаларды бірге орындайық!",
            "teacher_tip": "Жарайсың, {student}! Қиналған сәтте микрофон дыбысты жазатынын, ал дыбыс зорайтқыш оны шығаратынын есіңе түсір.",
            "infographic_pairs": [
                ["🎤 Микрофон", "Дауысты компьютерге жазады"],
                ["🔊 Дыбыс зорайтқыш", "Дыбысты дауыстап шығарады"],
                ["🔴 Қызыл дөңгелек (●)", "Жазуды бастау батырмасы"],
                ["▶️ Жасыл үшбұрыш (▶)", "Дыбысты ойнату (тыңдау)"],
                ["◼ Төртбұрыш (◼)", "Дыбысты тоқтату батырмасы"]
            ],
            "interactive_quiz": [
                {"q": "🎤 1. Компьютерге өз дауысыңды жазу үшін қай құрылғы қажет?", "options": ["Микрофон", "Пернетақта", "Тінтуір"], "answer": "Микрофон"},
                {"q": "🔊 2. Жазылған дыбысты дауыстап тыңдау үшін не қолданылады?", "options": ["Дыбыс зорайтқыш", "Принтер", "Сканер"], "answer": "Дыбыс зорайтқыш"},
                {"q": "▶️ 3. Дыбысты ойнату (тыңдау) батырмасының белгісі қандай?", "options": ["Үшбұрыш (▶)", "Төртбұрыш (◼)", "Екі сызық (⏸)"], "answer": "Үшбұрыш (▶)"},
                {"q": "⏹️ 4. Дыбысты тоқтату үшін қай батырманы басамыз?", "options": ["Төртбұрыш (◼)", "Үшбұрыш (▶)", "Дөңгелек (●)"], "answer": "Төртбұрыш (◼)"},
                {"q": "🔴 5. Дыбысты жазуды бастау үшін көбіне қай белгі қолданылады?", "options": ["Қызыл дөңгелек (●)", "Жасыл үшбұрыш (▶)", "Ақ төртбұрыш (◼)"], "answer": "Қызыл дөңгелек (●)"},
                {"q": "✂️ 6. Дыбысты өңдеу дегеніміз не?", "options": ["Дыбысты қию немесе өзгерту", "Сурет салып бояу", "Әріптерді теру"], "answer": "Дыбысты қию немесе өзгерту"}
            ],
            "practical_steps": [
                {"step": "1-қадам: Компьютерден 'Дыбыс жазу' (Запись голоса) бағдарламасын аш.", "hint": "Іздеу жолағына микрофон белгісін бас."},
                {"step": "2-қадам: Қызыл дөңгелек (●) батырмасын басып, 'Сәлем, мен информатиканы жақсы көремін!' деп айт.", "hint": "Микрофонға жақынырақ сөйле."},
                {"step": "3-қадам: Төртбұрыш (◼) батырмасын басып тоқтат, сосын Үшбұрыш (▶) арқылы өз дауысыңды тыңда.", "hint": "Дыбыс зорайтқыш қосулы тұрғанын тексер."}
            ],
            "wordwall_template": "Дыбыс құрылғылары мен батырмаларды сәйкестендіру:\nМикрофон - Дауысты жазу\nДыбыс зорайтқыш - Дыбысты шығару\nҚызыл дөңгелек (●) - Жазуды бастау\nҮшбұрыш (▶) - Ойнату\nТөртбұрыш (◼) - Тоқтату"
        }
    },
    "DEFAULT": {
        "topic": "Алгоритм және орындаушылар",
        "goal": "Информатика оқу мақсаты бойынша базалық және бейімделген дағдылар",
        "class_task": {
            "summary": "Сынып оқушылары берілген тақырып бойынша блок-сызба құрастырып, практикалық тапсырманы компьютерде орындайды.",
            "questions": [
                {"q": "Алгоритм дегеніміз не?", "options": ["Белгілі бір нәтижеге жету үшін орындалатын әрекеттер тізбегі", "Компьютердің экраны", "Сурет салу құралы"], "answer": "Белгілі бір нәтижеге жету үшін орындалатын әрекеттер тізбегі"},
                {"q": "Алгоритмді орындаушы кім немесе не бола алады?", "options": ["Адам, робот және компьютер", "Тек қана кітап", "Тек қана пернетақта"], "answer": "Адам, робот және компьютер"}
            ]
        },
        "ebq_task": {
            "greeting": "Сәлем, {student}! Бүгінгі сабақта біз қадамдап әрекет жасауды үйренеміз.",
            "audio_script": "Сәлем, {student}! Бүгін біз тақырыпты қысқа әрі оңай қадамдармен меңгереміз. Суреттерге мұқият қарап, сұрақтарға жауап бер!",
            "teacher_tip": "Мұғалімге кеңес: {student} үшін әр қадамды бөлек көрсетіп, дұрыс орындаған сайын мадақтау сөздерін қолданыңыз.",
            "infographic_pairs": [
                ["1️⃣ 1-қадам", "Бағдарламаны ашу"],
                ["2️⃣ 2-қадам", "Нұсқау бойынша әрекет жасау"],
                ["3️⃣ 3-қадам", "Нәтижені тексеру және сақтау"],
                ["✅ Қорытынды", "Тапсырма сәтті орындалды"]
            ],
            "interactive_quiz": [
                {"q": "1. Іс-әрекеттердің ретімен орындалуы қалай аталады?", "options": ["Алгоритм", "Монитор", "Қате"], "answer": "Алгоритм"},
                {"q": "2. Алгоритмнің әрбір бөлек әрекеті не деп аталады?", "options": ["Қадам (команда)", "Сурет", "Әуен"], "answer": "Қадам (команда)"},
                {"q": "3. Компьютер командаларды қалай орындайды?", "options": ["Ретімен, қадамдап", "Кездейсоқ", "Орындамайды"], "answer": "Ретімен, қадамдап"},
                {"q": "4. Тапсырманы бастамас бұрын не істеу керек?", "options": ["Нұсқаулықты мұқият оқу немесе тыңдау", "Компьютерді өшіру", "Пернетақтаны жинау"], "answer": "Нұсқаулықты мұқият оқу немесе тыңдау"}
            ],
            "practical_steps": [
                {"step": "1-қадам: Мұғалім көрсеткен бағдарламаны жұмыс үстелінен тауып аш.", "hint": "Тінтуірдің сол жақ батырмасын екі рет бас."},
                {"step": "2-қадам: Үлгіге қарап, негізгі элементті экранға орналастыр.", "hint": "Тірек сызбаға қара."},
                {"step": "3-қадам: Жұмысыңды сақтап, мұғалімге көрсет.", "hint": "Сақтау белгішесін бас."}
            ],
            "wordwall_template": "Негізгі ұғымдарды сәйкестендіру:\nАлгоритм - Әрекеттер тізбегі\nОрындаушы - Команданы орындаушы\nҚадам - Бір жеке команда\nНәтиже - Соңғы қорытынды"
        }
    }
}

# ==============================================================================
# 4. КӨМЕКШІ ФУНКЦИЯЛАР (АУДИО, ИНФОГРАФИКА, WORD DOCX, GEMINI AI)
# ==============================================================================
async def _generate_tts_async(text: str, output_path: str):
    communicate = edge_tts.Communicate(text, "kk-KZ-AigulNeural")
    await communicate.save(output_path)

def text_to_speech_kk(text: str) -> bytes:
    """Қазақша мәтінді MP3 аудиоға айналдыру (API кілтсіз жұмыс істейді)"""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as tmp:
            tmp_path = tmp.name
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        loop.run_until_complete(_generate_tts_async(text, tmp_path))
        with open(tmp_path, "rb") as f:
            audio_bytes = f.read()
        os.remove(tmp_path)
        return audio_bytes
    except Exception:
        return b""

def create_infographic_image(pairs: list, title: str) -> bytes:
    """Визуалды тірек-инфографика суретін генерациялау"""
    width = 900
    row_height = 85
    header_height = 100
    height = header_height + len(pairs) * row_height + 40

    img = Image.new("RGB", (width, height), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)

    # Тақырып жолағы
    draw.rectangle([0, 0, width, header_height], fill=(30, 58, 138))
    
    # Шрифт жүктеу (жүйелік шрифт болмаса әдепкі шрифт)
    try:
        font_title = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 26)
        font_bold = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 20)
        font_reg = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 19)
    except Exception:
        font_title = ImageFont.load_default()
        font_bold = font_title
        font_reg = font_title

    draw.text((30, 32), f"📌 ТІРЕК СЫЗБА: {title[:42]}", fill=(255, 255, 255), font=font_title)

    colors = [(219, 234, 254), (220, 252, 231), (254, 243, 199), (243, 232, 255), (255, 228, 230)]
    border_colors = [(59, 130, 246), (34, 197, 94), (245, 158, 11), (168, 85, 247), (244, 63, 94)]

    for idx, pair in enumerate(pairs):
        y = header_height + 20 + idx * row_height
        bg = colors[idx % len(colors)]
        brd = border_colors[idx % len(border_colors)]
        left_txt = str(pair[0]) if len(pair) > 0 else ""
        right_txt = str(pair[1]) if len(pair) > 1 else ""

        # Сол жақ карточка
        draw.rounded_rectangle([30, y, 360, y + 65], radius=12, fill=bg, outline=brd, width=2)
        draw.text((48, y + 20), left_txt[:26], fill=(15, 23, 42), font=font_bold)

        # Бағыттауыш сызық
        draw.line([370, y + 32, 415, y + 32], fill=brd, width=4)
        draw.polygon([(415, y + 25), (430, y + 32), (415, y + 39)], fill=brd)

        # Оң жақ карточка
        draw.rounded_rectangle([440, y, width - 30, y + 65], radius=12, fill=(255, 255, 255), outline=brd, width=2)
        draw.text((460, y + 20), right_txt[:42], fill=(30, 41, 59), font=font_reg)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()

def generate_word_worksheet(pkg: dict, student_name: str, grade: str) -> bytes:
    """Сынып + ЕББҚ оқушыға арналған дайын Word (.docx) жұмыс парағы"""
    doc = Document()

    # Негізгі тақырып
    h = doc.add_heading(f"ИНФОРМАТИКА • {grade.upper()} • САРАЛАНҒАН ЖҰМЫС ПАРАҒЫ", level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_meta = doc.add_paragraph()
    p_meta.add_run(f"Сабақ тақырыбы: ").bold = True
    p_meta.add_run(f"{pkg['topic']}\n")
    p_meta.add_run(f"Оқу мақсаты: ").bold = True
    p_meta.add_run(f"{pkg['goal']}\n")
    p_meta.add_run(f"Күні: ").bold = True
    p_meta.add_run(datetime.now().strftime("%d.%m.%Y"))

    # 1-БӨЛІМ: НЕГІЗГІ СЫНЫПҚА АРНАЛҒАН ТАПСЫРМА
    doc.add_heading("1-БӨЛІМ. НЕГІЗГІ СЫНЫПҚА АРНАЛҒАН ТАПСЫРМА", level=2)
    doc.add_paragraph(pkg["class_task"]["summary"])
    for i, q in enumerate(pkg["class_task"]["questions"], 1):
        qp = doc.add_paragraph()
        qp.add_run(f"{i}. {q['q']}").bold = True
        for opt in q["options"]:
            doc.add_paragraph(f"   ○  {opt}")

    doc.add_page_break()

    # 2-БӨЛІМ: ЕББҚ ОҚУШЫҒА АРНАЛҒАН ЖЕКЕ БЕЙІМДЕЛГЕН ПАРАҚ
    h2 = doc.add_heading(f"2-БӨЛІМ. ЖЕКЕ БЕЙІМДЕЛГЕН ЖҰМЫС ПАРАҒЫ ({student_name})", level=2)
    p_greet = doc.add_paragraph(pkg["ebq_task"]["greeting"].format(student=student_name))
    for run in p_greet.runs:
        run.font.size = Pt(14)

    doc.add_heading("📌 Тірек кесте (Есте сақта!)", level=3)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Ұғым / Құрылғы"
    hdr_cells[1].text = "Қызметі"
    for left, right in pkg["ebq_task"]["infographic_pairs"]:
        row_cells = table.add_row().cells
        row_cells[0].text = left
        row_cells[1].text = right

    doc.add_heading("📝 Сұрақтар (Дұрыс жауапты қорша)", level=3)
    for q in pkg["ebq_task"]["interactive_quiz"]:
        qp = doc.add_paragraph()
        r = qp.add_run(q["q"])
        r.bold = True
        r.font.size = Pt(13)
        for opt in q["options"]:
            op = doc.add_paragraph(f"   [   ]  {opt}")
            for run in op.runs:
                run.font.size = Pt(13)

    doc.add_heading("💻 Практикалық қадамдар", level=3)
    for stp in pkg["ebq_task"]["practical_steps"]:
        sp = doc.add_paragraph(f"☐  {stp['step']}")
        for run in sp.runs:
            run.font.size = Pt(13)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def analyze_activity_with_gemini(api_key: str, student_name: str, grade: str, photo_bytes, video_bytes, video_mime: str) -> str:
    """Фото + Видео арқылы оқу әрекетін талдау"""
    client = genai.Client(api_key=api_key)
    contents = []

    if photo_bytes:
        contents.append(types.Part.from_bytes(data=photo_bytes, mime_type="image/jpeg"))

    if video_bytes:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".mp4") as tmp_v:
            tmp_v.write(video_bytes)
            v_path = tmp_v.name
        uploaded_video = client.files.upload(file=v_path)
        import time
        while uploaded_video.state.name == "PROCESSING":
            time.sleep(2)
            uploaded_video = client.files.get(name=uploaded_video.name)
        contents.append(uploaded_video)
        os.remove(v_path)

    prompt = f"""
    Сен Информатика пәні бойынша инклюзивті білім беру AI көмекшісісің.
    Оқушы: {student_name} ({grade}).
    Берілген фото/видеодағы оқушының компьютермен немесе тапсырмамен жұмыс істеу әрекетін талда.
    Медициналық диагноз қойма! Тек көрінетін оқу әрекетіне сүйен.
    Мына форматта қазақ тілінде нақты жауап бер:
    - Оқушы әрекеті (тінтуір/пернетақта/экранмен жұмысы):
    - Өздігінен орындау деңгейі (1-деңгей тұрақты көмек, 2-деңгей ішінара, 3-деңгей өздігінен):
    - Сәтті орындалған әрекеттер:
    - Қолдау қажет тұстар:
    - Келесі тапсырманы бейімдеу ұсынысы:
    """
    contents.append(prompt)
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=contents
    )
    return response.text

def generate_adaptive_package_gemini(api_key: str, student_name: str, grade: str, topic: str, goal: str, student_profile: str, analysis_text: str, textbook_image_bytes=None) -> dict:
    """1 API сұраныспен Бүкіл сынып + ЕББҚ толық пакетін JSON ретінде алу"""
    client = genai.Client(api_key=api_key)
    contents = []
    if textbook_image_bytes:
        contents.append(types.Part.from_bytes(data=textbook_image_bytes, mime_type="image/jpeg"))

    prompt = f"""
    Сен ҚР мектептеріне арналған Информатика пәнінің инклюзивті AI әдіскерісің.
    Сынып: {grade}
    Тақырып: {topic}
    Оқу мақсаты: {goal}
    ЕББҚ оқушы: {student_name} (Ерекшелігі: {student_profile})
    Алдыңғы әрекет талдауы: {analysis_text if analysis_text else "Базалық деңгей (2-деңгей)"}
    {"Жүктелген оқулық/тапсырма суретіндегі мәтінді негізге ал!" if textbook_image_bytes else ""}

    Бір сабақ тақырыбына ЕКІ форматтағы тапсырманы тек таза JSON форматында қайтар:
    1) class_task: Негізгі сыныпқа арналған қысқа практикалық тапсырма және 2 тест сұрағы.
    2) ebq_task: ЕББҚ оқушыға арналған жеке бейімделген пакет (жылы амандасу, аудио дыбыстау мәтіні, мұғалімге кеңес, 4-5 жұптан тұратын инфографика тірек-кестесі, 6 қысқа тест сұрағы, 3 қадамдық практикалық алгоритм және Wordwall/Umaigra ойынына арналған дайын мәтін).

    JSON құрылымы дәл мынадай болсын (басқа артық мәтін жазба):
    {{
      "topic": "{topic}",
      "goal": "{goal}",
      "class_task": {{
        "summary": "...",
        "questions": [
          {{"q": "...", "options": ["дұрыс жауап", "қате 1", "қате 2"], "answer": "дұрыс жауап"}}
        ]
      }},
      "ebq_task": {{
        "greeting": "Сәлем, {{student}}! ...",
        "audio_script": "Сәлем, {{student}}! ...",
        "teacher_tip": "...",
        "infographic_pairs": [
          ["Ұғым 1", "Түсіндірме 1"],
          ["Ұғым 2", "Түсіндірме 2"],
          ["Ұғым 3", "Түсіндірме 3"],
          ["Ұғым 4", "Түсіндірме 4"]
        ],
        "interactive_quiz": [
          {{"q": "1. ...", "options": ["дұрыс жауап", "қате 1", "қате 2"], "answer": "дұрыс жауап"}}
        ],
        "practical_steps": [
          {{"step": "1-қадам: ...", "hint": "..."}},
          {{"step": "2-қадам: ...", "hint": "..."}},
          {{"step": "3-қадам: ...", "hint": "..."}}
        ],
        "wordwall_template": "Ұғым1 - Анықтама1\nҰғым2 - Анықтама2"
      }}
    }}
    """
    contents.append(prompt)
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=contents,
        config=types.GenerateContentConfig(response_mime_type="application/json")
    )
    return json.loads(response.text)

# ==============================================================================
# 5. БҮЙІРЛІК МӘЗІР (SIDEBAR): API КІЛТ, ҚОЛЖЕТІМДІЛІК ЖӘНЕ ОҚУШЫ БАЗАСЫ
# ==============================================================================
with st.sidebar:
    st.markdown("## 🤖 EBBQ AI • Информатика")
    st.caption("Инклюзивті және сараланған оқыту платформасы (1–9 сыныптар)")
    st.divider()

    # API кілт (Әр мұғалім өз кілтін енгізеді, енгізбесе Демо-режим толық жұмыс істейді)
    st.subheader("🔑 Gemini API Баптауы")
    api_key = st.text_input(
        "Өз API-кілтіңізді енгізіңіз:",
        type="password",
        placeholder="AIzaSy... (бос қалса Демо-режим істейді)",
        help="Лимитті үнемдеу үшін әр мұғалім Google AI Studio-дан алған тегін кілтін қолданады."
    )
    if api_key:
        st.success("✅ Жеке API кілт қосылды (AI режимі белсенді)")
    else:
        st.info("ℹ️ Кілт енгізілмеген: **Толық Демо-режим** белсенді (барлық функциялар тегін істейді)")
        st.markdown("[👉 Тегін API-кілтті 30 секундта алу (Google AI Studio)](https://aistudio.google.com/app/apikey)")

    st.divider()

    # Қолжетімділік баптаулары (ЕББҚ оқушылар үшін)
    st.subheader("👁️ Қолжетімділік режимі")
    large_font = st.toggle("🔤 Ірі қаріп режимі (Оқушыға)", value=False)
    focus_mode = st.toggle("🎯 Фокус режимі (1 сұрақтан көрсету)", value=False)

    st.divider()

    # Оқушы таңдау және жаңа оқушы қосу
    st.subheader("👤 ЕББҚ Оқушы профилі")
    selected_student_name = st.selectbox(
        "Оқушыны таңдаңыз:",
        st.session_state.students_df["Оқушы"].tolist()
    )
    student_row = st.session_state.students_df[st.session_state.students_df["Оқушы"] == selected_student_name].iloc[0]
    st.caption(f"🏫 **Сыныбы:** {student_row['Сынып']}")
    st.caption(f"📊 **Деңгейі:** {student_row['Қолдау деңгейі']}")
    st.caption(f"🧩 **Ерекшелігі:** {student_row['Ерекшелігі']}")

    with st.expander("➕ Жаңа оқушы қосу"):
        new_name = st.text_input("Аты-жөні")
        new_grade = st.selectbox("Сыныбы", list(CURRICULUM_DB.keys()), key="new_st_grade")
        new_lvl = st.selectbox("Бастапқы деңгейі", ["1-деңгей (Тұрақты қолдау)", "2-деңгей (Ішінара қолдау)", "3-деңгей (Өздігінен)"])
        new_note = st.text_input("Қолдау ерекшелігі", value="Визуалды тірек + аудио")
        if st.button("Базаға қосу", use_container_width=True):
            if new_name.strip():
                new_id = len(st.session_state.students_df) + 1
                new_row = pd.DataFrame([{
                    "ID": new_id, "Оқушы": new_name.strip(), "Сынып": new_grade,
                    "Қолдау деңгейі": new_lvl, "Ерекшелігі": new_note
                }])
                st.session_state.students_df = pd.concat([st.session_state.students_df, new_row], ignore_index=True)
                st.success(f"{new_name} қосылды!")
                st.rerun()

# Ірі қаріп CSS стилі
if large_font:
    st.markdown("""
        <style>
        html, body, [class*="css"] { font-size: 20px !important; }
        .stRadio label { font-size: 21px !important; padding: 8px 0px; }
        </style>
    """, unsafe_allow_html=True)

# ==============================================================================
# 6. НЕГІЗГІ ЭКРАН: 4 ҚАДАМДЫҚ ИНТЕРАКТИВТІ ЦИКЛ
# ==============================================================================
st.title("💻 EBBQ AI — Информатика пәнінің инклюзивті платформасы")
st.markdown("**Оқу әрекеті → AI талдау → Сынып + ЕББҚ тапсырма → Мультимодальды орындау → Нәтиже → Ата-анаға кері байланыс**")

tab1, tab2, tab3, tab4 = st.tabs([
    "1️⃣ Әрекетті талдау (Фото/Видео)",
    "2️⃣ Тапсырма құрастыру (Сынып + ЕББҚ)",
    "3️⃣ Оқушы орындайды (Аудио • Ойын • Қадамдар)",
    "4️⃣ Нәтиже • Педагогикалық қадам • Ата-ана"
])

# ------------------------------------------------------------------------------
# TAB 1: ОҚУ ӘРЕКЕТІН ФОТО ЖӘНЕ ВИДЕО АРҚЫЛЫ ТАЛДАУ
# ------------------------------------------------------------------------------
with tab1:
    st.subheader(f"📷 🎥 Оқушы әрекетін талдау: {selected_student_name} ({student_row['Сынып']})")
    st.info("AI медициналық диагноз қоймайды — тек оқушының компьютермен және тапсырмамен жұмыс істеу әрекетін талдап, қолдау деңгейін анықтайды.")

    col_up1, col_up2 = st.columns(2)
    with col_up1:
        photo_file = st.file_uploader("📷 Сабақ барысындағы ФОТО жүктеу", type=["jpg", "jpeg", "png"])
        if photo_file:
            st.image(photo_file, caption="Жүктелген фото", use_container_width=True)
    with col_up2:
        video_file = st.file_uploader("🎥 Орындау әрекетінің ВИДЕОСЫН жүктеу (қысқа)", type=["mp4", "mov", "avi"])
        if video_file:
            st.video(video_file)

    if st.button("🤖 AI арқылы оқу әрекетін талдау", type="primary"):
        if api_key and (photo_file or video_file):
            with st.spinner("Gemini мультимодальды талдау жүргізуде..."):
                try:
                    p_bytes = photo_file.getvalue() if photo_file else None
                    v_bytes = video_file.getvalue() if video_file else None
                    v_mime = video_file.type if video_file else "video/mp4"
                    res = analyze_activity_with_gemini(api_key, selected_student_name, student_row["Сынып"], p_bytes, v_bytes, v_mime)
                    st.session_state.analysis_result = res
                except Exception as e:
                    st.error(f"Қате орын алды: {e}")
        else:
            # Демо-режим талдауы
            st.session_state.analysis_result = f"""
### 📊 AI Әрекетті талдау қорытындысы ({selected_student_name})
* **Оқушы әрекеті:** Тапсырманы орындауға қызығушылық танытады, тінтуірмен негізгі батырмаларды таба алады, бірақ ұзақ мәтіндік нұсқаулықтарда зейіні шашырайды.
* **Өздігінен орындау деңгейі:** **2-деңгей** — тапсырманың бір бөлігін өздігінен орындайды, келесі қадамға өту үшін визуалды немесе дыбыстық бағыт қажет.
* **Сәтті орындалған әрекеттер:** Негізгі белгішелерді (иконкаларды) тану, қысқа командаларды орындау.
* **Қолдау қажет тұстар:** Көп қадамды нұсқауларды ретімен орындау.
* **Келесі тапсырмаға ұсыныс:** Аудио сүйемелдеу, түрлі-түсті тірек инфографика және 3 қадамдық қысқа алгоритм қолдану.
            """

    if st.session_state.analysis_result:
        st.success("✅ Талдау дайын! Енді 2-бөлімге өтіп, осы талдауға сүйеніп тапсырма құрастырыңыз.")
        st.markdown(st.session_state.analysis_result)

# ------------------------------------------------------------------------------
# TAB 2: БІР ТАҚЫРЫП → СЫНЫП + ЕББҚ ТАПСЫРМА ПАКЕТІ
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("📚 Сабақ тақырыбы мен оқу мақсатын таңдау (1–9 сынып Информатика)")

    c1, c2 = st.columns([1, 2])
    with c1:
        grade_choice = st.selectbox(
            "🏫 Сыныпты таңдаңыз:",
            list(CURRICULUM_DB.keys()),
            index=list(CURRICULUM_DB.keys()).index(student_row["Сынып"]) if student_row["Сынып"] in CURRICULUM_DB else 1
        )
    with c2:
        topic_options = [item[0] for item in CURRICULUM_DB[grade_choice]] + ["✍️ Басқа тақырыпты қолмен енгізу..."]
        selected_topic_opt = st.selectbox("📖 Бағдарлама бойынша тақырып:", topic_options)

    if selected_topic_opt == "✍️ Басқа тақырыпты қолмен енгізу...":
        topic_input = st.text_input("Сабақтың тақырыбы:", value="Дыбысты жазу, өңдеу және ойнату")
        goal_input = st.text_input("Оқу мақсаты:", value="2.2.4.1. дыбысты жазу, өңдеу және ойнату")
    else:
        matched = [item for item in CURRICULUM_DB[grade_choice] if item[0] == selected_topic_opt][0]
        topic_input = st.text_input("Сабақтың тақырыбы:", value=matched[0].split("— ")[-1])
        goal_input = st.text_input("Оқу мақсаты:", value=matched[1])

    snap_image = st.file_uploader(
        "📸 Қосымша: Оқулықтағы немесе дәптердегі тапсырманы суретке түсіріп жүктеу (Snap & Adapt)",
        type=["jpg", "jpeg", "png"]
    )

    if st.button("✨ Сыныпқа + ЕББҚ оқушыға тапсырма пакетін жасау", type="primary", use_container_width=True):
        with st.spinner("AI сынып тапсырмасын және ЕББҚ оқушыға арналған аудио, инфографика, ойын пакетін дайындауда..."):
            if api_key:
                try:
                    snap_bytes = snap_image.getvalue() if snap_image else None
                    pkg = generate_adaptive_package_gemini(
                        api_key, selected_student_name, grade_choice, topic_input, goal_input,
                        student_row["Ерекшелігі"], st.session_state.analysis_result, snap_bytes
                    )
                except Exception as e:
                    st.error(f"API қатесі: {e}. Демо-пакет жүктелді.")
                    pkg = DEMO_PACKAGES.get(selected_topic_opt, DEMO_PACKAGES["DEFAULT"])
            else:
                pkg = DEMO_PACKAGES.get(selected_topic_opt, DEMO_PACKAGES["DEFAULT"]).copy()
                if selected_topic_opt == "✍️ Басқа тақырыпты қолмен енгізу...":
                    pkg["topic"] = topic_input
                    pkg["goal"] = goal_input

            st.session_state.current_package = pkg
            st.session_state.quiz_answers = {}
            st.session_state.step_checks = {}
            # Жауап нұсқаларын кездейсоқ араластыру (бала тек 1-ші жауапты баса бермеуі үшін)
            shuffled = {}
            for idx, q in enumerate(pkg["ebq_task"]["interactive_quiz"]):
                opts = q["options"].copy()
                random.shuffle(opts)
                shuffled[idx] = opts
            st.session_state.shuffled_options = shuffled
            st.success("✅ Пакет дайын! Төмендегі нәтижені қараңыз немесе 3-бөлімге өтіңіз.")

    # Дайын пакетті көрсету (Сынып + ЕББҚ + Word жүктеу + Wordwall)
    if st.session_state.current_package:
        pkg = st.session_state.current_package
        st.divider()
        col_cls, col_ebq = st.columns(2)

        with col_cls:
            st.markdown("### 🏫 Негізгі сыныпқа арналған тапсырма")
            st.info(pkg["class_task"]["summary"])
            for i, q in enumerate(pkg["class_task"]["questions"], 1):
                st.markdown(f"**{i}. {q['q']}**")
                for o in q["options"]:
                    st.markdown(f"- {o}")

        with col_ebq:
            st.markdown(f"### 👤 ЕББҚ оқушыға бейімделген пакет ({selected_student_name})")
            st.success(pkg["ebq_task"]["greeting"].format(student=selected_student_name))
            st.warning(f"💡 **Мұғалімге қолдау:** {pkg['ebq_task']['teacher_tip'].format(student=selected_student_name)}")

            # Wordwall / Umaigra дайын шаблоны
            with st.expander("🎮 Wordwall / Umaigra / LearningApps дайын мәтіні (Көшіріп алу)"):
                st.caption("Осы мәтінді көшіріп, Wordwall немесе Umaigra сайтына қойсаңыз, 10 секундта дайын ойын шығады:")
                st.code(pkg["ebq_task"]["wordwall_template"], language="text")

        # Дайын Word (.docx) жұмыс парағын жүктеу
        docx_bytes = generate_word_worksheet(pkg, selected_student_name, grade_choice)
        st.download_button(
            label="📥 Дайын Жұмыс Парағын (Word .DOCX — Сынып + ЕББҚ) жүктеп алу",
            data=docx_bytes,
            file_name=f"Informatika_{grade_choice}_{selected_student_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

# ------------------------------------------------------------------------------
# TAB 3: ОҚУШЫ ТАПСЫРМАНЫ ОРЫНДАЙДЫ (АУДИО • ИНФОГРАФИКА • ОЙЫН • ҚАДАМДАР)
# ------------------------------------------------------------------------------
with tab3:
    if not st.session_state.current_package:
        st.warning("⚠️ Алдымен 2-бөлімде сабақ тақырыбын таңдап, тапсырманы құрастырыңыз.")
    else:
        pkg = st.session_state.current_package
        ebq = pkg["ebq_task"]

        st.subheader(f"🎮 Оқушы тапсырманы орындайды • 👤 {selected_student_name} • 🏫 {grade_choice}")
        st.markdown(f"### 📌 {pkg['topic']}")

        # 1. ҚАЗАҚША АУДИО ТЫҢДАЛЫМ
        st.markdown("#### 🔊 1. Аудио-нұсқаулықты тыңда:")
        audio_text = ebq["audio_script"].format(student=selected_student_name)
        st.info(audio_text)
        audio_data = text_to_speech_kk(audio_text)
        if audio_data:
            st.audio(audio_data, format="audio/mp3")

        # 2. ИНФОГРАФИКА / ВИЗУАЛДЫ ТІРЕК СЫЗБА
        st.markdown("#### 🖼️ 2. Тірек сызбаға (Инфографикаға) мұқият қара:")
        info_img = create_infographic_image(ebq["infographic_pairs"], pkg["topic"])
        st.image(info_img, use_container_width=True)

        st.divider()

        # 3. ИНТЕРАКТИВТІ СӘЙКЕСТЕНДІРУ ЖӘНЕ ТЕСТ ОЙЫНЫ
        st.markdown("#### 🧩 3. Интерактивті сұрақтарды орында:")
        quiz_list = ebq["interactive_quiz"]

        if focus_mode:
            q_idx = st.selectbox("Сұрақ нөмірін таңда:", range(len(quiz_list)), format_func=lambda x: f"{x+1}-сұрақ ({len(quiz_list)} ішінен)")
            display_indices = [q_idx]
        else:
            display_indices = range(len(quiz_list))

        for idx in display_indices:
            q_item = quiz_list[idx]
            opts = st.session_state.shuffled_options.get(idx, q_item["options"])
            st.markdown(f"**{q_item['q']}**")
            choice = st.radio(
                label=f"Жауапты таңда ({idx+1}):",
                options=opts,
                key=f"quiz_q_{idx}",
                index=None,
                label_visibility="collapsed"
            )
            if choice is not None:
                st.session_state.quiz_answers[idx] = choice
                if choice == q_item["answer"]:
                    st.success("✅ Дұрыс! Жарайсың!")
                else:
                    st.error("🔄 Қайта ойланып, жоғарыдағы тірек сызбаға қарап көрші!")

        st.divider()

        # 4. ПРАКТИКАЛЫҚ ҚАДАМДЫҚ АЛГОРИТМ (ЧЕК-ЛИСТ)
        st.markdown("#### 💻 4. Практикалық бөлім (Қадамдап орында):")
        steps_list = ebq["practical_steps"]
        for s_idx, stp in enumerate(steps_list):
            col_chk, col_hnt = st.columns([3, 1])
            with col_chk:
                checked = st.checkbox(stp["step"], key=f"step_chk_{s_idx}")
                st.session_state.step_checks[s_idx] = checked
            with col_hnt:
                with st.popover("💡 Көмек"):
                    st.write(stp["hint"])

        if st.button("🏁 Тапсырманы аяқтау және Нәтижені көру", type="primary", use_container_width=True):
            st.balloons()
            st.success("🎉 Жарайсың! Енді жоғарыдағы **4️⃣ Нәтиже** бөліміне өтіңіз.")

# ------------------------------------------------------------------------------
# TAB 4: НӘТИЖЕ • ПЕДАГОГИКАЛЫҚ ҚАДАМ • ЕББҚ АТА-АНАСЫНА КЕРІ БАЙЛАНЫС
# ------------------------------------------------------------------------------
with tab4:
    if not st.session_state.current_package:
        st.warning("⚠️ Алдымен тапсырма құрастырып, оны орындаңыз.")
    else:
        pkg = st.session_state.current_package
        ebq = pkg["ebq_task"]
        quiz_list = ebq["interactive_quiz"]
        steps_list = ebq["practical_steps"]

        # Ұпай есептеу
        correct_q = sum(1 for i, q in enumerate(quiz_list) if st.session_state.quiz_answers.get(i) == q["answer"])
        total_q = len(quiz_list)
        done_steps = sum(1 for i in range(len(steps_list)) if st.session_state.step_checks.get(i))
        total_steps = len(steps_list)

        total_score = correct_q + done_steps
        max_score = total_q + total_steps
        percent = round((total_score / max_score) * 100) if max_score > 0 else 0

        st.subheader(f"📊 Сабақ нәтижесі: {selected_student_name} ({grade_choice})")

        m1, m2, m3 = st.columns(3)
        m1.metric("🧩 Интерактивті сұрақтар", f"{correct_q} / {total_q}")
        m2.metric("💻 Практикалық қадамдар", f"{done_steps} / {total_steps}")
        m3.metric("🎯 Жалпы нәтиже", f"{percent}%")

        st.divider()

        # Келесі педагогикалық қадамды автоматты анықтау
        if percent >= 80:
            status_title = "🌟 Толық меңгерді (3-деңгейге өтуге дайын)"
            next_step = "Келесі сабақта визуалды тіректерді азайтып, өздігінен орындайтын шығармашылық тапсырма ұсыну."
            support_tags = "өздігінен жұмыс • логикалық тапсырма • мадақтау"
        elif percent >= 50:
            status_title = "🌳 Ішінара меңгерді (2-деңгей)"
            next_step = "Сәйкестендіру ойыны + қысқа қадамдық тапсырма арқылы тақырыпты бекіту."
            support_tags = "визуалды үлгі • қысқа қадамдық нұсқау • аудио • қайталау"
        else:
            status_title = "🌱 Қосымша қолдау қажет (1-деңгей)"
            next_step = "Мұғаліммен бірге тірек инфографиканы қайталап, тапсырманы 2 шағын бөлікке бөліп орындау."
            support_tags = "тұрақты қолдау • аудио-дыбыстау • ірі қаріп • ойын форматы"

        st.markdown(f"### {status_title}")
        st.info(f"💡 **Келесі педагогикалық қадам:** {next_step}")
        st.markdown(f"🎯 **Ұсынылатын қолдау:** `{support_tags}`")

        # Тарихқа сақтау батырмасы
        if st.button("💾 Нәтижені оқушы тарихына сақтау"):
            st.session_state.history.append({
                "Күні": datetime.now().strftime("%d.%m.%Y %H:%M"),
                "Оқушы": selected_student_name,
                "Сынып": grade_choice,
                "Тақырып": pkg["topic"],
                "Нәтиже": f"{percent}%",
                "Мәртебе": status_title
            })
            st.success("✅ Нәтиже тарихқа сақталды!")

        st.divider()

        # ТЕК ЕББҚ ОҚУШЫНЫҢ АТА-АНАСЫНА АРНАЛҒАН КЕРІ БАЙЛАНЫС (WHATSAPP)
        st.markdown("### 📲 ЕББҚ оқушының ата-анасына кері байланыс")
        st.caption("Бұл есеп тек жеке қолдауды қажет ететін оқушының ата-анасына арналып автоматты құрастырылады.")

        parent_msg = (
            f"Сәлеметсіз бе! Бүгін {selected_student_name} Информатика сабағында «{pkg['topic']}» тақырыбы бойынша "
            f"жеке бейімделген тапсырмаларды орындап, {percent}% нәтиже көрсетті ({status_title}). "
            f"Сабақ барысында белсенділік танытты. Үйде бірге қайталау үшін бүгінгі тірек сызбаны қарап шығуға болады. "
            f"Ізгі ниетпен, Информатика пәні мұғалімі."
        )
        edited_parent_msg = st.text_area("Ата-анаға жіберілетін хабарлама мәтіні (қажет болса өңдеңіз):", value=parent_msg, height=120)
        wa_url = f"https://wa.me/?text={urllib.parse.quote(edited_parent_msg)}"
        st.link_button("📲 WhatsApp арқылы ата-анаға жіберу", wa_url, type="primary")

        if st.session_state.history:
            st.divider()
            st.markdown("### 📚 Нәтижелер тарихы")
            st.dataframe(pd.DataFrame(st.session_state.history), use_container_width=True)
