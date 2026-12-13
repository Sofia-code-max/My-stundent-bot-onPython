import os
import telebot
from telebot import types
from dotenv import load_dotenv
import datetime
import random
import urllib.request
from html.parser import HTMLParser
import xml.etree.ElementTree as ET
import sqlite3
from pathlib import Path
from openpyxl import Workbook, load_workbook
import time
from datetime import datetime

DATE_FORMAT = '%d.%m.%Y'

class UserInputError(Exception):
    '''Error was caused by the wrong insert of the user'''
    pass


load_dotenv()
TOKEN = os.getenv("BOT_TOKEN")
DB_PATH = "notes.sqlite3"
CBR_URL = "https://www.cbr-xml-daily.ru/daily.xml"
TASKS_FILE = Path('tasks.xlsx')
ADMIN_IDS = {int(value)
            for value in os.getenv('ADMIN_IDS', '').split(',')
             if value.strip().isdigit()
             }

SUBSCRIBES = set()
QUOTES_URL = 'http://quotes.toscrape.com/'

class QuoteParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.quotes = []
        self.current_text = ''
        self.reading_text = False
        self.reading_author = False


    def handle_starttag(self, tag, attrs):
        attributes = dict(attrs)
        if tag == 'span' and attributes.get('class') == 'text':
            self.reading_text = True
        elif tag == 'small' and attributes.get('class') == 'author':
            self.reading_author = True

    def handle_data(self, data):
        clean_data = data.strip()
        if not clean_data:
            return
        if self.reading_text:
            self.current_text = clean_data
        elif self.reading_author and self.current_text:
            self.quotes.append(f"{self.current_text}\n— {clean_data}")
            self.current_text = ""

    def handle_endtag(self, tag):
        if tag == "span":
            self.reading_text = False
        elif tag == "small":
            self.reading_author = False

def load_quotes(limit=5):
    request = urllib.request.Request(
        QUOTES_URL,
        headers={"User-Agent": "school-telegram-bot/1.0"},
    )
    with urllib.request.urlopen(request, timeout=10) as response:
        html_text = response.read().decode("utf-8")

    parser = QuoteParser()
    parser.feed(html_text)
    return parser.quotes[:limit]


def is_admin(user_id):
    return user_id in ADMIN_IDS



def days_until(date_text, event_name):
    target_date = datetime.strptime(date_text, DATE_FORMAT).date()
    today = datetime.now().date()
    days = (target_date - today).days

    if days < 0:
        return f"The event «{event_name}» has already passed ."
    if days == 0:
        return f"The event «{event_name}» is today!"

    day_word = 'day' if days == 1 else 'days'
    return f"There are {days} {day_word} left until '{event_name}'."

def handle_countdown_command(text):
   command = text.strip()
   if not command.lower().startswith("to "):
       return "Please write: to 31.12.2026 New Year"

   parts = command[3:].split(maxsplit=1)

   if len(parts) != 2:
       return "After the command, please specify the date and the event name."

   date_text, event_name = parts
   return days_until(date_text, event_name)

def ensure_tasks_file():
    if TASKS_FILE.exists():
        return


    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'tasks'
    sheet.append(['topic', 'task'])
    sheet.append(['Cycle', 'Write the numbers from 1 to 10 with the cycle for'])
    sheet.append(['List', 'Find the sum elements of the list']) # Исправил опечатку if -> of
    sheet.append(['Function', 'Find the function that brings back the maximum of 2 numbers'])
    workbook.save(TASKS_FILE)




def get_random_task():
    try:
        workbook = load_workbook(TASKS_FILE)
        sheet = workbook.active
        rows = list(sheet.iter_rows(min_row=2, values_only=True))
    except FileNotFoundError:
        return 'File tasks.xlsx not found.'
    except Exception as error:
        return f'Could not read excel: {error}'


    if not rows:
        return 'in table there no tasks yet'

    try:
        topic, task = random.choice(rows)
    except ValueError:
        return 'In table there is a damaged row: check task '

    return f'{topic}: {task}'


def demo_zero_division():
    try:
        result = 10 / 2
    except ZeroDivisionError:
        return "Поймали ZeroDivisionError: на ноль делить нельзя, но бот жив 🛡️"
    else:
        return f"Результат: {result}"
    finally:
        # выполнится всегда — удобно для логов
        print("[demo] команда /divide выполнена")

def init_db():
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            'CREATE TABLE IF NOT EXISTS notes (id INTEGER PRIMARY KEY, user_id INTEGER, text TEXT)'
        )




def add_note(user_id, text):
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            'INSERT INTO notes (user_id, text) VALUES (?, ?)',
            (user_id, text)
        )




def list_notes(user_id):
    with sqlite3.connect(DB_PATH) as connection:
        rows = connection.execute(
            "SELECT id, text FROM notes WHERE user_id = ? ORDER BY id DESC LIMIT 5",
            (user_id,)
        ).fetchall()


    if not rows:
        return "Заметок пока нет."


    return "\n".join(
        f"#{row[0]} — {row[1]}" for row in rows
    )




def delete_note(user_id, note_id):
    with sqlite3.connect(DB_PATH) as connection:
        cursor = connection.execute(
            "DELETE FROM notes WHERE id = ? AND user_id = ?",
            (note_id, user_id)
        )
        deleted = cursor.rowcount


    if deleted == 0:
        return f"Note #{note_id} not found."
    return f"Note #{note_id} deleted."




if not TOKEN:
    raise RuntimeError("Заполните BOT_TOKEN в файле .env")




bot = telebot.TeleBot(TOKEN)




QUESTIONS = [
    ('What animal is known as the king of the jungle?', 'lion'),
    ('Which animal has the longest neck?', 'giraffe'),
    ('Which animal carries its house on its back?', 'turtle'),
    ('Which animal has a long trunk?', 'elephant'),
    ('Which bird cannot fly but swims well in Antarctica?', 'penguin')
]


GAMES = {}
AWAITING = {}




def start_game(user_id):
    GAMES[user_id] = {'step': 0, 'score': 0}
    return QUESTIONS[0][0]




def answer_quiz(user_id, text):
    game = GAMES.get(user_id)
    if game is None:
        return "Write: quiz"


    question, right_answer = QUESTIONS[game["step"]]


    if text.strip().lower() == right_answer.lower():
        game["score"] += 1


    game["step"] += 1


    if game["step"] >= len(QUESTIONS):
        score = game["score"]
        del GAMES[user_id]
        return f"The game is finished. Score: {score}/{len(QUESTIONS)}"


    return QUESTIONS[game["step"]][0]




def load_rates():
    with urllib.request.urlopen(CBR_URL, timeout=10) as response:
        xml_data = response.read()


    root = ET.fromstring(xml_data)
    rates = {}


    for valute in root.findall("Valute"):
        code = valute.findtext("CharCode")
        name = valute.findtext("Name")
        nominal = valute.findtext("Nominal")
        value = valute.findtext("Value")
        rates[code] = f"{nominal} {name}: {value} руб."


    return rates




def normalize(text):
    return " ".join(text.lower().strip().split())




def answer_help():
    commands = [
        "/start — Hi",
        "/help — command list",
        "/who — who am I?",
        "/time — current time",
        "/fact — random fact",
        "/date — date today",
        "/rates — rates now USD, EUR, CNY",
        "/day — today's day",
    ]
    return "Available commands:\n" + "\n".join(commands)




def current_time():
    now = datetime.datetime.now()
    return f"now is {now:%H:%M}"




def current_date():
    now = datetime.datetime.now()
    return f"today is {now:%Y-%m-%d}"




def current_day():
    now = datetime.datetime.now()
    return f"today is {now:%A}"




def random_fact():
    facts = [
        "Octopuses have three hearts.",
        "Honey never spoils.",
        "Bananas are berries, but raspberries are not.",
        "A snail has about 25,000 teeth.",
        "A blue whale's heart is the size of a small car.",
        "Venus is the only planet that rotates clockwise.",
    ]
    return "Did you know that? " + random.choice(facts)




COMMANDS = {
    "hi": "Hi",
    "start": "I am a school bot",
    "help": answer_help,
    "who": "Я учебный бот",
    "time": current_time,
    "randomfact": random_fact,
    "fact": random_fact,
    "date": current_date,
    "day": current_day,
    'devide': demo_zero_division,
}




def make_keyboard():
    keyboard = types.ReplyKeyboardMarkup(resize_keyboard=True)
    keyboard.row(
        types.KeyboardButton("❓ Help"),
        types.KeyboardButton("🕐 Time"),
    )
    keyboard.row(
        types.KeyboardButton("🎲 Fact"),
        types.KeyboardButton("👤 Who"),
    )
    keyboard.row(
        types.KeyboardButton('Date'),
        types.KeyboardButton('Day')
    )
    keyboard.row(
        types.KeyboardButton("Rates")
    )
    keyboard.row(
        types.KeyboardButton("Quiz")
    )
    keyboard.row(
        types.KeyboardButton('Add Note'),
        types.KeyboardButton('My Notes')
    )
    keyboard.row(
        types.KeyboardButton('Delete Note')
    )
    keyboard.row(
        types.KeyboardButton('Tasks from EXCEL')
    )
    keyboard.row(
        types.KeyboardButton('Subscribe'),
        types.KeyboardButton('Mailing')
    )
    keyboard.row(
        types.KeyboardButton('Devide')
    )
    keyboard.row(
        types.KeyboardButton('Quotes')
    )
    keyboard.row(
        types.KeyboardButton('Countdown')
    )
    return keyboard




def get_command(text):
    text = normalize(text)
    if text.startswith("/"):
        text = text[1:]
    text = "".join(ch for ch in text if ch.isalnum() or ch.isspace())
    return text.strip()




def send_message(chat_id, text, keyboard=None):
    bot.send_message(chat_id, text, reply_markup=keyboard)




@bot.message_handler(commands=["start"])
def start_message(message):
    send_message(
        message.chat.id,
        "Hi!I am a learning bot.Choose your actions.",
        make_keyboard(),
    )




@bot.message_handler(content_types=["text"])
def text_message(message):
    user_id = message.from_user.id
    chat_id = message.chat.id
    text = message.text
    text_stripped = text.strip()

    if text_stripped.lower().startswith("to "):
        answer = handle_countdown_command(text_stripped)
        send_message(chat_id, answer, make_keyboard())
        return
    if normalize(text) == "countdown":
        answer = "To count days until an event, write:\nto 31.12.2026 New Year"
        send_message(chat_id, answer, make_keyboard())
        return

    mode = AWAITING.get(user_id)

    if mode in ("add", "delete", "broadcast") and normalize(text) in ("отмена", "cancel"):
        del AWAITING[user_id]
        send_message(chat_id, "Cancelled.", make_keyboard())
        return

    if mode == "add":
        del AWAITING[user_id]
        if not text_stripped:
            send_message(chat_id, "Empty note is not saved.", make_keyboard())
            return
        add_note(user_id, text_stripped)
        send_message(chat_id, "Note saved.", make_keyboard())
        return

    if mode == "delete":
        del AWAITING[user_id]
        if not text_stripped.isdigit():
            send_message(chat_id, "Numeric ID required, e.g. 3", make_keyboard())
            return
        answer = delete_note(user_id, int(text_stripped))
        send_message(chat_id, answer, make_keyboard())
        return

    if mode == "broadcast":
        del AWAITING[user_id]
        if not text_stripped:
            send_message(chat_id, "Empty text has been cancelled.", make_keyboard())
            return

        sent_count = 0
        for subscriber_chat_id in SUBSCRIBES:
            try:
                send_message(subscriber_chat_id, "News: " + text_stripped)
                sent_count += 1
            except Exception as e:
                print(f"Ошибка для {subscriber_chat_id}: {e}")
            time.sleep(0.05)

        send_message(chat_id, f"Sending is done. sent: {sent_count}", make_keyboard())
        return

    if user_id in GAMES:
        if normalize(text) in ("stop", "exit", "quit"):
            del GAMES[user_id]
            send_message(chat_id, "Quiz stopped. You can choose another action.", make_keyboard())
            return
        answer = answer_quiz(user_id, text)
        send_message(chat_id, answer, make_keyboard())
        return

    norm = normalize(text)
    norm_clean = norm.lstrip("/")

    if norm_clean in ("подписаться", "subscribe", "📨 подписаться"):
        SUBSCRIBES.add(chat_id)
        send_message(chat_id, "Вы подписались на учебную рассылку.", make_keyboard())
        return

    if norm_clean in ("📢 рассылка", "рассылка", "mailing", "broadcast"):
        if not is_admin(user_id):
            send_message(chat_id, "Недостаточно прав.", make_keyboard())
            return
        AWAITING[user_id] = "broadcast"
        send_message(chat_id, "Введите текст для рассылки (или напишите 'отмена'):", make_keyboard())
        return

    if norm_clean.startswith("mailing ") or norm_clean.startswith("broadcast ") or norm_clean.startswith("рассылка "):
        if not is_admin(user_id):
            send_message(chat_id, "Недостаточно прав.", make_keyboard())
            return

        parts = text_stripped.split(maxsplit=1)
        announcement = parts[1].strip() if len(parts) > 1 else ""

        if not announcement:
            send_message(chat_id, "Текст рассылки пуст.", make_keyboard())
            return

        sent_count = 0
        for subscriber_chat_id in SUBSCRIBES:
            try:
                send_message(subscriber_chat_id, "News: " + announcement)
                sent_count += 1
            except Exception as e:
                print(f"Ошибка для {subscriber_chat_id}: {e}")
            time.sleep(0.05)

        send_message(chat_id, f"Sent: {sent_count}", make_keyboard())
        return



    if norm in ("задание", "tasks from excel"):
        answer = get_random_task()
        send_message(chat_id, answer, make_keyboard())
        return

    if norm in ("add note", "добавить заметку"):
        AWAITING[user_id] = "add"
        send_message(chat_id, "Send the note text in one message.", make_keyboard())
        return

    if norm in ("my notes", "мои заметки"):
        send_message(chat_id, list_notes(user_id), make_keyboard())
        return


    if norm in ("delete note", "удалить заметку"):
        AWAITING[user_id] = "delete"
        send_message(
            chat_id,
            "Enter the note ID to delete (e.g. 3).\n"
            "The ID is shown in the 'My notes' list.", make_keyboard()
        )
        return

    if norm in ("quotes"):
        try:
            quotes = load_quotes()
            answer = "\n\n".join(quotes) or "No quotes found on the page."
        except Exception as error:
            answer = f"Failed to read the site: {error}"

        send_message(chat_id, answer, make_keyboard())
        return


    command = get_command(text)

    if command in ("quiz", "start_quiz"):
        answer = start_game(user_id)
        send_message(chat_id, answer, make_keyboard())
        return

    if command in ("rates", "usd", "eur", "cny"):
        try:
            rates = load_rates()
            if command == "rates":
                answer = "\n".join([rates["USD"], rates["EUR"], rates["CNY"]])
            else:
                answer = rates[command.upper()]
        except Exception as error:
            answer = f"Failed to get rates: {error}"
    else:
        handler = COMMANDS.get(command)
        if handler is None:
            answer = "I do not know this command, write /help"
        elif callable(handler):
            answer = handler()
        else:
            answer = handler

    send_message(chat_id, answer, make_keyboard())



if __name__ == "__main__":
    init_db()
    ensure_tasks_file()
    print("Бот запущен")
    bot.polling(none_stop=True)



