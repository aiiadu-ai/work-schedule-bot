"""Telegram-бот, який нагадує про робочі зміни з Excel-графіка.

Запуск:  .venv/bin/python bot.py              (polling + щоденне о 20:00 Kyiv)
Тест:    .venv/bin/python bot.py --send-now   (разова відправка "про завтра" і вихід)
"""
import argparse
import asyncio
import logging
import os
import secrets
from datetime import datetime, time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from telegram import Bot, InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup, Update
from telegram.ext import (Application, CallbackQueryHandler, CommandHandler, ContextTypes,
                          MessageHandler, filters)

import config
import newmonth
import phrases
import schedule

KYIV = ZoneInfo("Europe/Kyiv")
BTN_TODAY, BTN_TOMORROW, BTN_WEEK, BTN_SHIFT = "Сегодня", "Завтра", "След. неделя", "След. смена"
BTN_NEW = "Новый месяц"
RU_MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль",
             "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]
KEYBOARD = ReplyKeyboardMarkup([[BTN_TODAY, BTN_TOMORROW], [BTN_WEEK, BTN_SHIFT], [BTN_NEW]],
                               resize_keyboard=True, is_persistent=True)
SENDNOW_TEXTS = {"відправ зараз", "отправь сейчас"}

log = logging.getLogger("work-schedule-bot")

load_dotenv(Path(__file__).resolve().parent / ".env")
TOKEN = os.environ["BOT_TOKEN"]
RECIPIENT_ID = int(os.environ["RECIPIENT_ID"])
OWNER_ID = int(os.environ.get("OWNER_ID") or "0")


class _Redact(logging.Filter):
    """Страховка: токен ніколи не потрапляє в логи."""
    def filter(self, record):
        msg = record.getMessage()
        if TOKEN in msg:
            record.msg, record.args = msg.replace(TOKEN, "***"), None
        return True


def _setup_logging():
    logging.basicConfig(level=logging.INFO,
                        format="%(asctime)s %(name)s %(levelname)s %(message)s")
    for h in logging.getLogger().handlers:
        h.addFilter(_Redact())
    # httpx на INFO друкує URL запиту, а в ньому токен
    for name in ("httpx", "httpcore", "telegram", "apscheduler"):
        logging.getLogger(name).setLevel(logging.WARNING)


def today_kyiv():
    return datetime.now(KYIV).date()


def build_text(button: str) -> str:
    """Синхронна (rclone + openpyxl), викликати через to_thread."""
    try:
        sched = schedule.load()
        today = today_kyiv()
        if button == BTN_TODAY:
            return phrases.day_text("today", sched.day(today))
        if button == BTN_TOMORROW:
            return phrases.day_text("tomorrow", sched.day(today + timedelta(days=1)))
        if button == BTN_WEEK:
            return phrases.week_text(sched.next_week(today))
        if button == BTN_SHIFT:
            d, k = sched.next_shift(today)
            return phrases.next_shift_text(d, k, today)
    except Exception as e:  # будь-який збій читання -> м'яка відповідь, а не мовчання
        log.error("не вдалося зібрати відповідь для %r: %s", button, type(e).__name__)
        return phrases.error_text()
    return phrases.error_text()


async def _reply(update: Update, text: str):
    await update.effective_message.reply_text(text, reply_markup=KEYBOARD)


async def on_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await _reply(update, phrases.welcome_text())


async def on_button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await _reply(update, await asyncio.to_thread(build_text, update.effective_message.text))


async def on_send_now(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await _reply(update, await asyncio.to_thread(build_text, BTN_TOMORROW))


async def on_new_month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        _, year, month = await asyncio.to_thread(newmonth.propose)
    except newmonth.NewMonthError as e:
        await _reply(update, str(e))
        return
    except Exception as e:
        log.error("новий місяць, перевірка: %s", type(e).__name__)
        await _reply(update, "Не получилось прочитать таблицу. Ничего не изменено.")
        return
    token = secrets.token_hex(8)
    # лише останній запит чинний
    context.bot_data["new_month"] = (token, year, month)
    buttons = InlineKeyboardMarkup([[
        InlineKeyboardButton("Да", callback_data=f"nm:yes:{token}"),
        InlineKeyboardButton("Нет", callback_data=f"nm:no:{token}")]])
    await update.effective_message.reply_text(
        f"Создать график на {RU_MONTHS[month - 1]} {year}?", reply_markup=buttons)


async def on_new_month_answer(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    allowed = {RECIPIENT_ID, OWNER_ID}
    if query.from_user.id not in allowed or update.effective_chat.id not in allowed:
        return
    await query.answer()
    _, answer, token = query.data.split(":")
    pending = context.bot_data.get("new_month")
    if not pending or pending[0] != token:
        await query.edit_message_text("Эта кнопка уже не действует. Нажми «Новый месяц» ещё раз.")
        return
    del context.bot_data["new_month"]  # до першого await далі: друге «Да» не спрацює
    if answer != "yes":
        await query.edit_message_text("Отменено, ничего не изменено.")
        return
    await query.edit_message_text("Создаю...")
    try:
        await asyncio.to_thread(newmonth.create, pending[1], pending[2])
        text = f"Готово: график на {RU_MONTHS[pending[2] - 1]} {pending[1]} создан."
    except newmonth.NewMonthError as e:
        text = str(e)
    except Exception as e:
        log.error("новий місяць, створення: %s", type(e).__name__)
        text = f"Что-то сломалось. Проверь таблицу, копии лежат в {config.BACKUP_LABEL}."
    await query.edit_message_text(text)


async def daily_job(context: ContextTypes.DEFAULT_TYPE):
    text = await asyncio.to_thread(build_text, BTN_TOMORROW)
    await context.bot.send_message(RECIPIENT_ID, text, reply_markup=KEYBOARD)
    log.info("щоденне повідомлення відправлено")


async def on_error(update, context: ContextTypes.DEFAULT_TYPE):
    # тільки тип помилки: тексти мережевих винятків можуть містити URL з токеном
    log.error("помилка в обробнику: %s", type(context.error).__name__)


def build_app() -> Application:
    app = Application.builder().token(TOKEN).build()
    allowed = [RECIPIENT_ID, OWNER_ID]
    mine = filters.Chat(chat_id=allowed) & filters.User(user_id=allowed)
    buttons = filters.Text([BTN_TODAY, BTN_TOMORROW, BTN_WEEK, BTN_SHIFT])
    sendnow = filters.Regex(r"(?i)^\s*(відправ зараз|отправь сейчас)\s*$")
    app.add_handler(CommandHandler("start", on_start, filters=mine))
    app.add_handler(CommandHandler("sendnow", on_send_now, filters=mine))
    app.add_handler(MessageHandler(mine & sendnow, on_send_now))
    app.add_handler(MessageHandler(mine & buttons, on_button))
    app.add_handler(MessageHandler(mine & filters.Text([BTN_NEW]), on_new_month))
    app.add_handler(CallbackQueryHandler(on_new_month_answer, pattern=r"^nm:(yes|no):"))
    # решту (чужі чати, інший текст) ніхто не обробляє = ігнор
    app.add_error_handler(on_error)
    app.job_queue.run_daily(daily_job, time=time(20, 0, tzinfo=KYIV), name="daily-20-00")
    return app


async def send_now_cli():
    text = await asyncio.to_thread(build_text, BTN_TOMORROW)
    async with Bot(TOKEN) as bot:
        await bot.send_message(RECIPIENT_ID, text, reply_markup=KEYBOARD)
    print("Відправлено на RECIPIENT_ID. Текст:\n" + text)


def main():
    _setup_logging()
    ap = argparse.ArgumentParser()
    ap.add_argument("--send-now", action="store_true", help="разово відправити 'про завтра' і вийти")
    args = ap.parse_args()
    if args.send_now:
        asyncio.run(send_now_cli())
        return
    log.info("бот стартує, щоденна відправка о 20:00 Europe/Kyiv")
    build_app().run_polling(allowed_updates=[Update.MESSAGE, Update.CALLBACK_QUERY], drop_pending_updates=True)


if __name__ == "__main__":
    main()
