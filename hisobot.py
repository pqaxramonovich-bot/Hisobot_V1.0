import asyncio
import io
import logging
import os
import re
from datetime import datetime, timedelta, timezone
from aiohttp import web
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt

from aiogram import Bot, Dispatcher, F, types
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    BufferedInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    ReplyKeyboardRemove,
)

# Logging
logging.basicConfig(level=logging.INFO)

# Muhit o'zgaruvchisi (Environment Variable) yoki zaxira (default) token
BOT_TOKEN = os.getenv("BOT_TOKEN", "8848999149:AAHhF-9l0K9R_8UouN6PZ88ZY9LrIN6q6rY")
PORT = int(os.getenv("PORT", 8080))

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher(storage=MemoryStorage())

# O'zbekiston vaqti (UTC+5)
UZ_TZ = timezone(timedelta(hours=5))

# Vaqtinchalik albom (media_group) xabarlarini yig'ish uchun
media_groups: dict[str, dict] = {}


# FSM Holatlari
class ReportState(StatesGroup):
    waiting_for_title = State()
    collecting_posts = State()


# Postning asl sanasini olish funksiyasi (DD.MM.YYYY)
def extract_post_date(message: types.Message) -> str:
    dt = None
    origin = getattr(message, "forward_origin", None)

    if origin is not None:
        origin_date = getattr(origin, "date", None)
        if origin_date is not None:
            dt = origin_date

    if dt is None and getattr(message, "forward_date", None) is not None:
        dt = message.forward_date

    if dt is None:
        dt = message.date

    if dt is None:
        return datetime.now(UZ_TZ).strftime("%d.%m.%Y")

    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)

    return dt.astimezone(UZ_TZ).strftime("%d.%m.%Y")


# Matnni tozalash funksiyasi
def clean_caption(text: str) -> str:
    if not text:
        return "Izoh mavjud emas."

    # 1. Belgilangan ijtimoiy tarmoq shablon qatorlarini o'chirish
    social_patterns = [
        r".*𝐁𝐢𝐳𝐧𝐢\s+𝐢𝐣𝐭𝐢𝐦𝐨𝐢𝐲\s+𝐭𝐚𝐫𝐦𝐨𝐪𝐥𝐚𝐫𝐝𝐚\s+𝐤𝐮𝐳𝐚𝐭𝐢𝐛\s+𝐛𝐨𝐫𝐢𝐧𝐠.*",
        r".*Bizni\s+ijtimoiy\s+tarmoqlarda\s+kuzatib\s+boring.*",
        r".*Telegram\s*\|\s*.*Instagram\s*\|\s*.*institut\s+sayti\s*\|\s*.*Facebook.*",
    ]
    for pattern in social_patterns:
        text = re.sub(pattern, "", text, flags=re.IGNORECASE)

    # 2. '#' belgisi bilan boshlangan so'zlarni (heshteglarni) o'chirish
    text = re.sub(r"(?:^|\s)#\S+", "", text)

    # 3. Har qanday stiker/emoji belgilarni o'chirish
    emoji_pattern = re.compile(
        "["
        "\U0001F600-\U0001F64F"  # emoticons
        "\U0001F300-\U0001F5FF"  # symbols & pictographs
        "\U0001F680-\U0001F6FF"  # transport & map symbols
        "\U0001F1E0-\U0001F1FF"  # flags (iOS)
        "\U00002700-\U000027BF"  # dingbats
        "\U000024C2-\U0001F251"  # enclosed characters
        "\U0001F900-\U0001F9FF"  # supplemental symbols & pictographs
        "\U0001FA00-\U0001FA6F"  # chess symbols
        "\U0001FA70-\U0001FAFF"  # symbols & pictographs extended-A
        "\U00002600-\U000026FF"  # miscellaneous symbols
        "\U00002300-\U000023FF"  # miscellaneous technical
        "\U00002B00-\U00002BFF"  # miscellaneous symbols and arrows
        "\U0000200D"             # zero width joiner
        "\U0000FE0F"             # variation selector-16
        "]+",
        flags=re.UNICODE,
    )
    text = emoji_pattern.sub("", text)

    # Ortiqcha bo'sh qatorlar va bo'shliqlarni tartiblash
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
    cleaned = "\n".join(line for line in lines if line)

    return cleaned if cleaned else "Izoh mavjud emas."


# Klaviaturalar
def get_main_keyboard():
    kb = [[KeyboardButton(text="📝 Yangi hisobot boshlash")]]
    return ReplyKeyboardMarkup(keyboard=kb, resize_keyboard=True)


def get_collect_keyboard():
    kb = [
        [KeyboardButton(text="📄 Hisobotni shakllantirish")],
        [KeyboardButton(text="❌ Bekor qilish")],
    ]
    return ReplyKeyboardMarkup(keyboard=kb, resize_keyboard=True)


def get_photo_select_keyboard(group_id: str, count: int):
    buttons = [
        InlineKeyboardButton(text=f"{i + 1}-rasm", callback_data=f"sel_photo:{group_id}:{i}")
        for i in range(count)
    ]
    # Har qatorda maksimal 4 ta tugma
    rows = [buttons[i:i + 4] for i in range(0, len(buttons), 4)]
    return InlineKeyboardMarkup(inline_keyboard=rows)


# Command: /start
@dp.message(CommandStart())
async def cmd_start(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Assalomu alaykum! \n\n"
        "Men Ismoilova Salimabonu uchun hisobot yaratuvchi botman.\n\n"
        "Telegram kanalingizdagi rasmli postlarni forward qilsangiz, "
        "ularni asl sanasi bilan birga jadvalga joylab Word (`.docx`) hujjatini tayyorlab beraman.",
        reply_markup=get_main_keyboard(),
    )


# Yangi hisobot boshlash
@dp.message(F.text == "📝 Yangi hisobot boshlash")
async def start_new_report(message: types.Message, state: FSMContext):
    await state.set_state(ReportState.waiting_for_title)
    await message.answer(
        "Hisobot sarlavhasini kiriting.\n\n"
        "Masalan:\n"
        "ISMOILOVA SALIMABONU RASULJON QIZINING SENTABR-DEKABR OYLARIDAGI"
        " FAOLIYATI YUZASIDAN HISOBOTI",
        reply_markup=ReplyKeyboardRemove(),
    )


# Sarlavhani qabul qilish
@dp.message(ReportState.waiting_for_title)
async def process_title(message: types.Message, state: FSMContext):
    await state.update_data(title=message.text, posts=[], pending_groups={})
    await state.set_state(ReportState.collecting_posts)

    await message.answer(
        "Sarlavha saqlandi! ✅\n\n"
        "Endi kanaldagi rasmli postlarni **forward (uzatish)** qiling "
        "yoki rasmli xabar yuboring.\n"
        "Postning kanalga joylangan asl sanasi avtomatik saqlanadi.\n"
        "Agar postda bir nechta rasm bo'lsa, qaysi rasmni qo'shishni tanlashingiz mumkin.\n\n"
        "Yakunlash uchun **'📄 Hisobotni shakllantirish'** tugmasini bosing.",
        reply_markup=get_collect_keyboard(),
        parse_mode="Markdown",
    )


# Bir nechta rasmli post (albom) kelganda barcha rasmlarni yig'ib, tanlash tugmasini chiqarish
async def finalize_media_group(group_key: str, chat_id: int, state: FSMContext):
    await asyncio.sleep(1.2)
    group = media_groups.pop(group_key, None)
    if not group:
        return

    # Xabarlarni tartib raqami bo'yicha saralash
    messages = sorted(group["messages"], key=lambda m: m.message_id)
    raw_caption = next((m.caption for m in messages if m.caption), "")
    cleaned_text = clean_caption(raw_caption)
    post_date = extract_post_date(messages[0])

    photo_ids = [m.photo[-1].file_id for m in messages]
    short_id = str(messages[0].message_id)

    data = await state.get_data()
    pending_groups = data.get("pending_groups", {})
    pending_groups[short_id] = {
        "photo_ids": photo_ids,
        "caption": cleaned_text,
        "date": post_date,
    }
    await state.update_data(pending_groups=pending_groups)

    await bot.send_message(
        chat_id=chat_id,
        text=f"🖼 Postda **{len(photo_ids)} ta rasm** aniqlandi (Sana: **{post_date}**).\n"
             f"Hisobotga qo'shish uchun kerakli rasm raqamini tanlang:",
        reply_markup=get_photo_select_keyboard(short_id, len(photo_ids)),
        parse_mode="Markdown",
    )


# Postlarni qabul qilish (bitta rasm yoki albom)
@dp.message(ReportState.collecting_posts, F.photo)
async def process_post(message: types.Message, state: FSMContext):
    # Agar post bir nechta rasmdan iborat albom (media_group) bo'lsa
    if message.media_group_id:
        group_key = f"{message.chat.id}_{message.media_group_id}"
        if group_key not in media_groups:
            media_groups[group_key] = {"messages": [message]}
            asyncio.create_task(finalize_media_group(group_key, message.chat.id, state))
        else:
            media_groups[group_key]["messages"].append(message)
        return

    # Agar post bitta rasmdan iborat bo'lsa
    data = await state.get_data()
    posts = data.get("posts", [])

    cleaned_caption = clean_caption(message.caption or "")
    post_date = extract_post_date(message)

    photo = message.photo[-1]
    photo_bytes = io.BytesIO()
    await bot.download(photo.file_id, destination=photo_bytes)
    photo_bytes.seek(0)

    posts.append({
        "photo": photo_bytes.getvalue(),
        "caption": cleaned_caption,
        "date": post_date,
    })
    await state.update_data(posts=posts)

    await message.answer(
        f"✅ **{len(posts)}-tadbir** qabul qilindi! (Sana: **{post_date}**)\n"
        "Yana post yuborishingiz mumkin yoki hisobotni shakllantiring.",
        parse_mode="Markdown",
    )


# Albom ichidan tanlangan rasmni saqlash
@dp.callback_query(ReportState.collecting_posts, F.data.startswith("sel_photo:"))
async def select_album_photo(callback: types.CallbackQuery, state: FSMContext):
    _, short_id, idx_str = callback.data.split(":")
    idx = int(idx_str)

    data = await state.get_data()
    pending_groups = data.get("pending_groups", {})
    group_info = pending_groups.pop(short_id, None)

    if not group_info or idx >= len(group_info["photo_ids"]):
        await callback.answer("Bu post allaqachon tanlangan yoki eskirgan.", show_alert=True)
        return

    photo_id = group_info["photo_ids"][idx]
    photo_bytes = io.BytesIO()
    await bot.download(photo_id, destination=photo_bytes)
    photo_bytes.seek(0)

    posts = data.get("posts", [])
    posts.append({
        "photo": photo_bytes.getvalue(),
        "caption": group_info["caption"],
        "date": group_info["date"],
    })

    await state.update_data(posts=posts, pending_groups=pending_groups)

    await callback.message.edit_text(
        f"✅ **{len(posts)}-tadbir** ({idx + 1}-rasm, sana: **{group_info['date']}**) qabul qilindi!\n"
        "Yana post yuborishingiz mumkin yoki hisobotni shakllantiring.",
        parse_mode="Markdown",
    )
    await callback.answer(f"{idx + 1}-rasm tanlandi!")


# Bekor qilish
@dp.message(ReportState.collecting_posts, F.text == "❌ Bekor qilish")
async def cancel_report(message: types.Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Hisobot tuzish bekor qilindi.", reply_markup=get_main_keyboard()
    )


# Hisobotni shakllantirish
@dp.message(
    ReportState.collecting_posts, F.text == "📄 Hisobotni shakllantirish"
)
async def generate_report(message: types.Message, state: FSMContext):
    data = await state.get_data()
    posts = data.get("posts", [])
    title_text = data.get("title", "HISOBOT")

    if not posts:
        await message.answer(
            "Siz hali birorta ham rasmli post yubormadingiz! "
            "Iltimos, kamida bitta post forward qiling."
        )
        return

    msg = await message.answer(
        "⏳ Hisobot shakllantirilmoqda, iltimos kuting..."
    )

    doc = Document()

    # Sahifa chegaralari (Margin: 0.5 inch / ~1.27 cm - maksimal kenglik berish uchun)
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    # Sarlavha
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_title = p_title.add_run(title_text.upper())
    run_title.bold = True
    run_title.font.name = "Times New Roman"
    run_title.font.size = Pt(12)
    p_title.paragraph_format.space_after = Pt(12)

    # Jadval yaratish
    table = doc.add_table(rows=1 + len(posts), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # USTUN KENGLIKLARI:
    col_widths = [Inches(0.3), Inches(4.4), Inches(2.2)]

    # Sarlavha qatori (Header)
    headers = ["T/r", "RASM", "IZOH"]
    hdr_cells = table.rows[0].cells
    for i, header_text in enumerate(headers):
        hdr_cells[i].width = col_widths[i]
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header_text)
        run.bold = True
        run.font.name = "Times New Roman"
        run.font.size = Pt(10)

        # Katak fonini kulrang qilish
        shading_elm = parse_xml(r'<w:shd {} w:fill="F0F0F0"/>'.format(nsdecls('w')))
        hdr_cells[i]._tc.get_or_add_tcPr().append(shading_elm)

    # Ma'lumotlar qatorlari
    for idx, post in enumerate(posts, start=1):
        row_cells = table.rows[idx].cells

        for i in range(3):
            row_cells[i].width = col_widths[i]
            row_cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        # 1. T/r ustuni
        p0 = row_cells[0].paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(str(idx))
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(10)

        # 2. RASM ustuni
        p1 = row_cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_stream = io.BytesIO(post["photo"])
        p1.add_run().add_picture(img_stream, width=Inches(4.4))

        # 3. IZOH ustuni (Sana + matn)
        p2 = row_cells[2].paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.LEFT

        r_date = p2.add_run(f"Sana: {post['date']}\n")
        r_date.bold = True
        r_date.font.name = "Times New Roman"
        r_date.font.size = Pt(9.5)

        r2 = p2.add_run(post["caption"])
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(9.5)

    # Jadval ramkalari (Borders)
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        r'<w:tblBorders {} >'
        r'<w:top w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'<w:left w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'<w:right w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="AUTO"/>'
        r'</w:tblBorders>'.format(nsdecls('w'))
    )
    tblPr.append(borders)

    # Word faylini saqlash va yuborish
    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)

    file = BufferedInputFile(doc_io.getvalue(), filename="Hisobot.docx")
    await message.answer_document(
        document=file,
        caption="📄 Hisobotingiz @ISRhisobotbot orqali tayyorlandi!\n\n"
        "👨‍💻 Developer: @Pakhlavon_21",
        reply_markup=get_main_keyboard(),
    )
    await msg.delete()
    await state.clear()


# Oddiy HTTP health-check endpoint (UptimeRobot va Render port tekshiruvi uchun)
async def health_check(request: web.Request) -> web.Response:
    return web.Response(text="Bot is running!", status=200)


async def start_web_server() -> web.AppRunner:
    app = web.Application()
    app.router.add_get("/", health_check)
    app.router.add_get("/health", health_check)

    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, host="0.0.0.0", port=PORT)
    await site.start()
    logging.info(f"HTTP server ishga tushdi: http://0.0.0.0:{PORT}")
    return runner


# Bot va web-serverni bir vaqtda ishga tushirish
async def main():
    runner = await start_web_server()
    try:
        await dp.start_polling(bot)
    finally:
        await runner.cleanup()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
