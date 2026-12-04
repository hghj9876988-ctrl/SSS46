import os
from datetime import datetime, time, timedelta, timezone
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from telegram import Update, BotCommand, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# ================= الإعدادات =================
TOKEN = os.getenv("BOT_TOKEN") or "9212598764:AAF8yyPtxvbtaTNqxKxC33UwExhymrRsgLA"
ADMIN_ID = int(os.getenv("ADMIN_ID") or "1068487293")
EXCEL_FILE = "students_ideas.xlsx"
RANGE_EXPORT_FILE = "filtered_reports.xlsx"
TIMEZONE = timezone(timedelta(hours=3))  # توقيت اليمن (+03:00)

MAIN_SHEET_NAME = "الأفكار والتقارير"
DAILY_SHEET_NAME = "السجل اليومي"

# حالات المحادثة
ASK_NAME, ASK_IDEA = range(2)

# أنماط التنسيق لملف الإكسل
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=11, bold=False, color="111111")
ZEBRA_FILL = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
MISSING_FILL = PatternFill(start_color="FFF7E6", end_color="FFF7E6", fill_type="solid")
THIN_SIDE = Side(style="thin", color="CCCCCC")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ================= دوال التاريخ والمنطق الزمني =================
def get_now():
    return datetime.now(TIMEZONE)


def get_report_day(dt=None):
    """
    إذا كان الوقت قبل 12:00 ظهراً، يُعتبر التقرير تابعاً لليوم السابق.
    إذا كان 12:00 ظهراً أو بعده، يُعتبر تابعاً لليوم الحالي.
    """
    current = dt or get_now()
    if current.hour < 12:
        effective_date = (current - timedelta(days=1)).date()
    else:
        effective_date = current.date()
    return effective_date.strftime("%Y-%m-%d")


# ================= لوحة اختصارات الأدمن =================
def get_admin_keyboard():
    today_rep = get_report_day()
    week_ago = (datetime.strptime(today_rep, "%Y-%m-%d").date() - timedelta(days=6)).strftime("%Y-%m-%d")
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("📊 الملف الكامل", callback_data="admin_full_excel"),
            InlineKeyboardButton("📅 تقارير اليوم", callback_data=f"admin_range:{today_rep}:{today_rep}"),
        ],
        [
            InlineKeyboardButton("🗓️ آخر 7 أيام", callback_data=f"admin_range:{week_ago}:{today_rep}"),
            InlineKeyboardButton("📖 شرح الاختصارات", callback_data="admin_help"),
        ],
    ])


# ================= دوال تنسيق أوراق الإكسل =================
def style_main_sheet(ws):
    ws.sheet_view.rightToLeft = True
    ws.title = MAIN_SHEET_NAME
    ws.row_dimensions[1].height = 28

    column_widths = {
        "A": 16,
        "B": 26,
        "C": 46,
        "D": 16,
        "E": 22,
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    for col in range(1, 6):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_daily_sheet(ws):
    ws.sheet_view.rightToLeft = True
    ws.title = DAILY_SHEET_NAME
    ws.row_dimensions[1].height = 28

    column_widths = {
        "A": 16,
        "B": 16,
        "C": 26,
        "D": 46,
        "E": 22,
    }
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

    for col in range(1, 6):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def ensure_sheets(wb):
    if MAIN_SHEET_NAME not in wb.sheetnames:
        ws_main = wb.active
        ws_main.title = MAIN_SHEET_NAME
        ws_main.append([
            "User ID",
            "اسم الطالب",
            "الفكرة / التقرير",
            "تاريخ التقرير",
            "وقت الإرسال الفعلي",
        ])
    else:
        ws_main = wb[MAIN_SHEET_NAME]
    style_main_sheet(ws_main)

    if DAILY_SHEET_NAME not in wb.sheetnames:
        ws_daily = wb.create_sheet(title=DAILY_SHEET_NAME)
        ws_daily.append([
            "تاريخ التقرير",
            "User ID",
            "اسم الطالب",
            "تقرير اليوم",
            "وقت الإرسال الفعلي",
        ])
    else:
        ws_daily = wb[DAILY_SHEET_NAME]
    style_daily_sheet(ws_daily)

    return ws_main, ws_daily


def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ensure_sheets(wb)
        wb.save(EXCEL_FILE)


def get_student_name(user_id):
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws_main, ws_daily = ensure_sheets(wb)

    for row in ws_main.iter_rows(min_row=2, values_only=True):
        if row and row[0] == user_id and row[1]:
            return row[1]

    for row in ws_daily.iter_rows(min_row=2, values_only=True):
        if row and row[1] == user_id and row[2]:
            return row[2]

    return None


def get_all_registered_users():
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws_main, ws_daily = ensure_sheets(wb)

    users = []
    seen = set()

    for row in ws_main.iter_rows(min_row=2, values_only=True):
        if row and row[0] and row[0] not in seen:
            seen.add(row[0])
            users.append((row[0], row[1] or ""))

    for row in ws_daily.iter_rows(min_row=2, values_only=True):
        if row and row[1] and row[1] not in seen:
            seen.add(row[1])
            users.append((row[1], row[2] or ""))

    return users


def sync_daily_placeholders_for_day(ws_daily, report_day, users):
    """
    يضمن وجود صف في ورقة (السجل اليومي) لكل مشترك في تاريخ التقرير المحدد.
    إذا لم يرسل المشترك بعد، يظل عمود (تقرير اليوم) فارغاً بجانب اسمه.
    """
    existing_map = {}
    for idx in range(2, ws_daily.max_row + 1):
        day_val = ws_daily.cell(row=idx, column=1).value
        uid_val = ws_daily.cell(row=idx, column=2).value
        if day_val == report_day and uid_val is not None:
            existing_map[uid_val] = idx

    for user_id, name in users:
        if user_id not in existing_map:
            ws_daily.append([report_day, user_id, name, None, None])
            r_idx = ws_daily.max_row
            ws_daily.row_dimensions[r_idx].height = 24
            for col in range(1, 6):
                cell = ws_daily.cell(row=r_idx, column=col)
                cell.font = BODY_FONT
                cell.fill = MISSING_FILL
                cell.border = CELL_BORDER
                if col in (1, 2, 5):
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)


def register_student_if_new(user_id, name):
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    _, ws_daily = ensure_sheets(wb)

    users = get_all_registered_users()
    if not any(uid == user_id for uid, _ in users):
        users.append((user_id, name))

    report_day = get_report_day()
    sync_daily_placeholders_for_day(ws_daily, report_day, users)
    wb.save(EXCEL_FILE)


def prepare_daily_board_for_day(report_day):
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    _, ws_daily = ensure_sheets(wb)
    users = get_all_registered_users()
    sync_daily_placeholders_for_day(ws_daily, report_day, users)
    wb.save(EXCEL_FILE)


def save_idea(user_id, name, idea):
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws_main, ws_daily = ensure_sheets(wb)

    now = get_now()
    report_day = get_report_day(now)
    actual_timestamp = now.strftime("%Y-%m-%d %H:%M:%S")

    ws_main.append([user_id, name, idea, report_day, actual_timestamp])
    main_row = ws_main.max_row
    main_fill = ZEBRA_FILL if main_row % 2 == 1 else WHITE_FILL
    estimated_lines = max(1, (len(str(idea)) // 36) + str(idea).count("\n") + 1)
    ws_main.row_dimensions[main_row].height = max(24, estimated_lines * 20)

    for col in range(1, 6):
        cell = ws_main.cell(row=main_row, column=col)
        cell.font = BODY_FONT
        cell.fill = main_fill
        cell.border = CELL_BORDER
        if col in (1, 4, 5):
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    users = get_all_registered_users()
    if not any(uid == user_id for uid, _ in users):
        users.append((user_id, name))
    sync_daily_placeholders_for_day(ws_daily, report_day, users)

    target_daily_row = None
    for idx in range(2, ws_daily.max_row + 1):
        if ws_daily.cell(row=idx, column=1).value == report_day and ws_daily.cell(row=idx, column=2).value == user_id:
            current_report_text = ws_daily.cell(row=idx, column=4).value
            if current_report_text is None or str(current_report_text).strip() == "":
                target_daily_row = idx
                break

    if target_daily_row is None:
        ws_daily.append([report_day, user_id, name, idea, actual_timestamp])
        target_daily_row = ws_daily.max_row
    else:
        ws_daily.cell(row=target_daily_row, column=3).value = name
        ws_daily.cell(row=target_daily_row, column=4).value = idea
        ws_daily.cell(row=target_daily_row, column=5).value = actual_timestamp

    daily_fill = ZEBRA_FILL if target_daily_row % 2 == 1 else WHITE_FILL
    ws_daily.row_dimensions[target_daily_row].height = max(24, estimated_lines * 20)

    for col in range(1, 6):
        cell = ws_daily.cell(row=target_daily_row, column=col)
        cell.font = BODY_FONT
        cell.fill = daily_fill
        cell.border = CELL_BORDER
        if col in (1, 2, 5):
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    wb.save(EXCEL_FILE)
    return report_day


def build_date_range_workbook(start_date_str, end_date_str):
    init_excel()
    src_wb = openpyxl.load_workbook(EXCEL_FILE)
    ws_main, _ = ensure_sheets(src_wb)

    out_wb = openpyxl.Workbook()
    ws_out = out_wb.active
    ws_out.append([
        "User ID",
        "اسم الطالب",
        "الفكرة / التقرير",
        "تاريخ التقرير",
        "وقت الإرسال الفعلي",
    ])
    style_main_sheet(ws_out)

    matched_count = 0
    for row in ws_main.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        rep_day = str(row[3] or "").strip()
        if start_date_str <= rep_day <= end_date_str:
            ws_out.append([row[0], row[1], row[2], rep_day, row[4]])
            r_idx = ws_out.max_row
            matched_count += 1
            r_fill = ZEBRA_FILL if r_idx % 2 == 1 else WHITE_FILL
            idea_text = str(row[2] or "")
            lines = max(1, (len(idea_text) // 36) + idea_text.count("\n") + 1)
            ws_out.row_dimensions[r_idx].height = max(24, lines * 20)

            for col in range(1, 6):
                cell = ws_out.cell(row=r_idx, column=col)
                cell.font = BODY_FONT
                cell.fill = r_fill
                cell.border = CELL_BORDER
                if col in (1, 4, 5):
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    out_wb.save(RANGE_EXPORT_FILE)
    return matched_count


# ================= دوال إرسال الملفات والاختصارات =================
async def send_full_excel_to_chat(chat_id, context: ContextTypes.DEFAULT_TYPE):
    init_excel()
    with open(EXCEL_FILE, "rb") as file_obj:
        await context.bot.send_document(
            chat_id=chat_id,
            document=file_obj,
            filename="أفكار_وتقارير_الطلاب.xlsx",
            caption="إليك ملف الإكسل الكامل المحدث (التقارير + السجل اليومي) 📊",
            reply_markup=get_admin_keyboard(),
        )


async def send_range_excel_to_chat(chat_id, start_str, end_str, context: ContextTypes.DEFAULT_TYPE):
    count = build_date_range_workbook(start_str, end_str)
    with open(RANGE_EXPORT_FILE, "rb") as file_obj:
        await context.bot.send_document(
            chat_id=chat_id,
            document=file_obj,
            filename=f"تقارير_{start_str}_الى_{end_str}.xlsx",
            caption=f"تقارير الفترة من {start_str} إلى {end_str} (عدد السجلات: {count}) 📅",
            reply_markup=get_admin_keyboard(),
        )


def get_shortcuts_help_text():
    return (
        "📌 قائمة اختصارات البوت:\n\n"
        "• /start — بدء الاستخدام أو إرسال فكرة/تقرير جديد.\n"
        "• /help — عرض هذه القائمة واختصارات المشرف.\n"
        "• /excel — تحميل ملف الإكسل الكامل مع أزرار سريعة (للمشرف).\n"
        "• /range YYYY-MM-DD YYYY-MM-DD — استعادة التقارير من تاريخ إلى تاريخ (للمشرف).\n\n"
        "مثال:\n"
        "/range 2026-11-20 2026-11-27"
    )


# ================= المهمة اليومية الساعة 12 ظهراً =================
async def daily_noon_reminder(context: ContextTypes.DEFAULT_TYPE):
    now = get_now()
    today_str = now.strftime("%Y-%m-%d")
    report_day = get_report_day(now)

    prepare_daily_board_for_day(report_day)

    registered_users = get_all_registered_users()
    for user_id, name in registered_users:
        try:
            await context.bot.send_message(
                chat_id=user_id,
                text=(
                    f"أهلاً يا {name} 🕛\n"
                    f"حان الآن وقت الساعة 12:00 ظهراً ليوم ({today_str}).\n"
                    "يرجى إدخال فكرتك أو تقريرك الجديد هنا:"
                ),
            )
        except Exception as e:
            print(f"تعذر إرسال التذكير اليومي للمستخدم {user_id}: {e}")


# ================= أوامر البوت والأزرار =================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    student_name = get_student_name(user_id)
    report_day = get_report_day()

    if student_name:
        context.user_data["name"] = student_name
        prepare_daily_board_for_day(report_day)
        reply_markup = get_admin_keyboard() if user_id == ADMIN_ID else None
        await update.message.reply_text(
            f"أهلاً بعودتك يا {student_name}! 👋\n"
            f"اكتب فكرتك أو تقريرك مباشرة وسأقوم بحفظه ضمن يوم ({report_day}):",
            reply_markup=reply_markup,
        )
        return ASK_IDEA
    else:
        await update.message.reply_text(
            "أهلاً بك! 👋\n"
            "بما أنها زيارتك الأولى، يرجى كتابة اسمك الكامل (سيتم حفظه ولن يُطلب منك مرة أخرى):"
        )
        return ASK_NAME


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    reply_markup = get_admin_keyboard() if user_id == ADMIN_ID else None
    await update.message.reply_text(get_shortcuts_help_text(), reply_markup=reply_markup)


async def receive_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    name = update.message.text.strip()
    if not name:
        await update.message.reply_text("يرجى كتابة اسم صحيح:")
        return ASK_NAME

    context.user_data["name"] = name
    register_student_if_new(user_id, name)

    await update.message.reply_text(
        f"تشرفنا بك يا {name} ✅\n"
        "الآن اكتب فكرتك أو تقريرك الذي تريد إرساله:"
    )
    return ASK_IDEA


async def receive_idea(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    idea = update.message.text.strip()

    if not idea:
        await update.message.reply_text("يرجى كتابة فكرة أو تقرير نصي:")
        return ASK_IDEA

    name = context.user_data.get("name") or get_student_name(user_id)

    if not name:
        await update.message.reply_text("يرجى كتابة اسمك أولاً:")
        return ASK_NAME

    assigned_day = save_idea(user_id, name, idea)
    note_before_noon = ""
    if get_now().hour < 12:
        note_before_noon = "\n(ملاحظة: لأن الإرسال تم قبل 12:00 ظهراً، تم احتسابه ضمن تقرير اليوم السابق)."

    reply_markup = get_admin_keyboard() if user_id == ADMIN_ID else None
    await update.message.reply_text(
        f"تم حفظ فكرتك/تقريرك بنجاح! 🎉\n"
        f"التاريخ المعتمد للتقرير: {assigned_day}{note_before_noon}\n"
        "يمكنك إرسال فكرة أخرى مباشرة في أي وقت بدون إعادة كتابة اسمك.",
        reply_markup=reply_markup,
    )
    return ASK_IDEA


async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id != ADMIN_ID:
        await update.message.reply_text("عذراً، هذا الأمر مخصص للمشرف فقط.")
        return

    await send_full_excel_to_chat(update.effective_chat.id, context)


async def export_date_range(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id != ADMIN_ID:
        await update.message.reply_text("عذراً، هذا الأمر مخصص للمشرف فقط.")
        return

    if len(context.args) != 2:
        await update.message.reply_text(
            "يرجى إدخال التاريخين بالشكل الصحيح:\n"
            "/range YYYY-MM-DD YYYY-MM-DD\n"
            "مثال:\n"
            "/range 2026-11-20 2026-11-27",
            reply_markup=get_admin_keyboard(),
        )
        return

    start_str, end_str = context.args[0].strip(), context.args[1].strip()

    try:
        start_dt = datetime.strptime(start_str, "%Y-%m-%d").date()
        end_dt = datetime.strptime(end_str, "%Y-%m-%d").date()
    except ValueError:
        await update.message.reply_text(
            "صيغة التاريخ غير صحيحة. استخدم السنة-الشهر-اليوم مثل: 2026-11-27",
            reply_markup=get_admin_keyboard(),
        )
        return

    if start_dt > end_dt:
        await update.message.reply_text(
            "تاريخ البداية يجب أن يكون أقدم من أو مساوياً لتاريخ النهاية.",
            reply_markup=get_admin_keyboard(),
        )
        return

    await send_range_excel_to_chat(
        update.effective_chat.id,
        start_dt.strftime("%Y-%m-%d"),
        end_dt.strftime("%Y-%m-%d"),
        context,
    )


async def admin_button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    user_id = query.from_user.id
    await query.answer()

    if user_id != ADMIN_ID:
        await query.message.reply_text("عذراً، هذا الزر مخصص للمشرف فقط.")
        return

    data = query.data
    if data == "admin_full_excel":
        await send_full_excel_to_chat(query.message.chat_id, context)
    elif data.startswith("admin_range:"):
        _, start_str, end_str = data.split(":", 2)
        await send_range_excel_to_chat(query.message.chat_id, start_str, end_str, context)
    elif data == "admin_help":
        await query.message.reply_text(get_shortcuts_help_text(), reply_markup=get_admin_keyboard())


async def post_init(application: Application):
    """تسجيل قائمة الاختصارات التلقائية في تليجرام عند تشغيل البوت"""
    await application.bot.set_my_commands([
        BotCommand("start", "بدء البوت أو إرسال فكرة/تقرير"),
        BotCommand("help", "عرض قائمة الاختصارات"),
        BotCommand("excel", "تحميل ملف الإكسل الكامل (أدمن)"),
        BotCommand("range", "استعادة تقارير من تاريخ إلى تاريخ (أدمن)"),
    ])


def main():
    init_excel()
    app = Application.builder().token(TOKEN).post_init(post_init).build()

    if app.job_queue is not None:
        app.job_queue.run_daily(
            daily_noon_reminder,
            time=time(hour=12, minute=0, second=0, tzinfo=TIMEZONE),
        )
    else:
        print("تنبيه: JobQueue غير مفعّل؛ ثبّت المكتبة بالأمر: pip install \"python-telegram-bot[job-queue]\"")

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            ASK_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_name)],
            ASK_IDEA: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_idea)],
        },
        fallbacks=[CommandHandler("start", start)],
    )

    app.add_handler(conv_handler)
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("excel", export_excel))
    app.add_handler(CommandHandler("range", export_date_range))
    app.add_handler(CallbackQueryHandler(admin_button_callback))

    print("البوت يعمل الآن...")
    app.run_polling()


if __name__ == "__main__":
    main()
