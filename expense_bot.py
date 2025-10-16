import os
import re
import logging
from datetime import datetime
import openpyxl
from dotenv import load_dotenv
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

# --- ЛОГИРОВАНИЕ ---
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

# --- НАСТРОЙКИ ---
load_dotenv() # Загружаем переменные из .env файла
# --- НАСТРОЙКИ ---
# Вставь сюда свой токен, который ты получил от BotFather
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
# Имя твоего Excel-файла
EXCEL_FILE_NAME = os.getenv("EXCEL_FILE_NAME", "расходы.xlsx")
# --- КОНЕЦ НАСТРОЕК ---

# Функция для добавления записи в Excel
def add_expense_to_excel(item: str, amount: float):
    """Добавляет запись о расходе в Excel-файл."""
    # Проверяем, существует ли файл. Если нет - создаем его с заголовками.
    if not os.path.exists(EXCEL_FILE_NAME):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Расходы"
        # Создаем "шапку" таблицы
        sheet.append(["Дата", "Статья расхода", "Сумма"])
        logger.info(f"Файл {EXCEL_FILE_NAME} не найден, создан новый.")
    else:
        workbook = openpyxl.load_workbook(EXCEL_FILE_NAME)
        sheet = workbook.active

    # Добавляем новую строку с данными
    current_date = datetime.now()
    sheet.append([current_date, item, amount])

    # Сохраняем изменения
    workbook.save(EXCEL_FILE_NAME)
    logger.info(f"Добавлена запись: {item} - {amount}")

# Обработчик входящих сообщений
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Анализирует сообщение и, если оно подходит, добавляет расход."""
    message_text = update.message.text
    
    # Используем регулярное выражение для поиска шаблона "текст - число"
    # (.*?) - любая строка (название товара)
    # \s*-\s* - дефис, окруженный пробелами (или без них)
    # (\d+([.,]\d+)?) - число (целое или с точкой/запятой)
    match = re.match(r'^(.*?) - (\d+([.,]\d+)?)$', message_text.strip())

    if match:
        # Если шаблон найден, извлекаем данные
        item = match.group(1).strip()
        # Заменяем запятую на точку для корректного преобразования в float
        amount_str = match.group(2).replace(',', '.')
        amount = float(amount_str)
        
        try:
            add_expense_to_excel(item, amount)
            # Отправляем подтверждение пользователю
            response_text = f"✅ Запись добавлена:\n'{item}' на сумму {amount} руб."
            await update.message.reply_text(response_text)
        except (IOError, openpyxl.utils.exceptions.InvalidFileException) as e:
            logger.error(f"Ошибка при записи в Excel: {e}", exc_info=True)
            await update.message.reply_text(f"❌ Произошла ошибка при записи в файл: {e}")
    # Если сообщение не соответствует формату, бот его просто проигнорирует.

# Обработчик команды /start
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Отправляет приветственное сообщение."""
    await update.message.reply_text(
        "Привет! Я бот для учета расходов.\n"
        "Отправь мне сообщение в формате:\n\n"
        " `Продукты - 500`\n\n"
        "И я добавлю эту запись в Excel-файл."
    )

def main():
    """Основная функция для запуска бота."""
    if not TELEGRAM_BOT_TOKEN:
        logger.critical("Токен TELEGRAM_BOT_TOKEN не найден! Проверьте .env файл.")
        return

    logger.info("Бот запускается...")
    
    # Создаем приложение и передаем ему токен
    application = Application.builder().token(TELEGRAM_BOT_TOKEN).build()

    # Добавляем обработчики
    application.add_handler(CommandHandler("start", start))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    # Запускаем бота (он будет работать, пока не остановишь его вручную)
    logger.info("Бот запущен и готов к работе.")
    application.run_polling()

if __name__ == "__main__":
    main()
