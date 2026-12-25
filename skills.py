# -*- coding: utf-8 -*-
"""Навыки помощника: таймеры, напоминания, заметки, погода, справки и т.д."""

import ast
import ctypes
import json
import logging
import operator
import os
import random
import re
import shutil
import sys
import time
import winreg
import winsound
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

import psutil
import pyautogui
import win32api
import win32clipboard
import win32con

log = logging.getLogger("jarvis")

# В .exe файлы пользователя лежат рядом с программой, а не во временной папке
FROZEN = getattr(sys, "frozen", False)
BASE_DIR = Path(sys.executable if FROZEN else __file__).resolve().parent
REMINDERS = BASE_DIR / "reminders.json"
NOTES = BASE_DIR / "notes.txt"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"

HELP = """таймер на 5 минут
напомни через час позвонить / напомни в 18:30 …
какие напоминания / отмени напоминания
запиши заметку … / прочитай заметки / очисти заметки
погода / погода в Казани завтра
курс доллара / курс евро
что такое … / кто такой …
сколько будет 25 умножить на 4
печатай / печатай в блокноте / печатай в ворде (стоп — закончить)
напиши … / напечатай … / скопируй, вставь, выдели всё
закрой окно / сверни окно / новая вкладка / закрой вкладку
следующий трек / предыдущий трек / пауза
заряд батареи / состояние системы / свободное место
открой корзину / очисти корзину / спящий режим
добавь в автозагрузку / убери из автозагрузки
покажись / скройся
подбрось монетку / случайное число / расскажи анекдот
открой папку… / запусти… / найди… / выключи компьютер"""

JOKES = [
    "Программист ставит на ночь два стакана: с водой, если захочет пить, и пустой, если не захочет.",
    "Есть десять типов людей: те, кто понимает двоичную систему, и те, кто нет.",
    "Почему программисты путают Хэллоуин и Рождество? Потому что 31 OCT равно 25 DEC.",
]


# ───────── Числа словами → цифры (Vosk возвращает слова) ─────────

def _number_words():
    table = {}
    groups = (
        ("один два три четыре пять шесть семь восемь девять", 1, 1, 1, 1),
        ("десять одиннадцать двенадцать тринадцать четырнадцать пятнадцать "
         "шестнадцать семнадцать восемнадцать девятнадцать", 10, 1, 2, 1),
        ("двадцать тридцать сорок пятьдесят шестьдесят семьдесят восемьдесят "
         "девяносто", 20, 10, 2, 2),
        ("сто двести триста четыреста пятьсот шестьсот семьсот восемьсот "
         "девятьсот", 100, 100, 3, 3),
    )
    for words, start, step, rank, after in groups:
        for i, word in enumerate(words.split()):
            table[word] = (start + i * step, rank, after)
    table.update({"одну": (1, 1, 1), "одна": (1, 1, 1), "две": (2, 1, 1), "ноль": (0, 1, 1)})
    return table


NUMBERS = _number_words()


def words_to_numbers(text):
    result, total, current, last = [], 0, None, 9

    def flush():
        nonlocal total, current, last
        if current is not None or total:
            result.append(str(total + (current or 0)))
        total, current, last = 0, None, 9

    for word in text.split():
        if word in NUMBERS:
            value, rank, after = NUMBERS[word]
            if rank >= last:  # «восемнадцать тридцать» — это два числа
                flush()
            current, last = (current or 0) + value, after
        elif re.fullmatch(r"тысяч[аиу]?", word):
            total, current, last = total + (current or 1) * 1000, None, 9
        else:
            flush()
            result.append(word)
    flush()
    return " ".join(result)


# ───────── Безопасный калькулятор (без eval) ─────────

OPERATORS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
             ast.Div: operator.truediv, ast.Pow: operator.pow, ast.USub: operator.neg}


def calculate(expression):
    expression = f" {expression} "
    for pattern, sign in ((r"плюс", "+"), (r"минус", "-"),
                          (r"(умножить|помножить|умноженное) на| [xх×] ", " * "),
                          (r"(раз|по)?делить на|деленное на|÷", "/"),
                          (r"в квадрате", "**2"), (r"в степени", "**"),
                          (r"(процент\w*|%) от", "/100*"), (r",", ".")):
        expression = re.sub(pattern, sign, expression)

    def walk(node):
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return node.value
        if isinstance(node, ast.UnaryOp) and type(node.op) in OPERATORS:
            return OPERATORS[type(node.op)](walk(node.operand))
        if isinstance(node, ast.BinOp) and type(node.op) in OPERATORS:
            left, right = walk(node.left), walk(node.right)
            # защита от чисел, на вычислении которых программа зависнет
            if isinstance(node.op, ast.Pow) and (abs(right) > 100 or abs(left) > 1e6):
                raise ValueError("слишком большая степень")
            return OPERATORS[type(node.op)](left, right)
        raise ValueError("это не пример")

    return walk(ast.parse(expression.strip(), mode="eval").body)


# ───────── Время ─────────

def parse_duration(text):
    """Возвращает (секунды, текст без указания длительности)."""
    text = re.sub(r"пол ?часа", "30 минут", text)
    text = re.sub(r"полтора часа", "90 минут", text)
    text = re.sub(r"полторы минуты", "90 секунд", text)
    pattern = r"\b(?:(\d+) )?(секунд[уы]?|минут[уы]?|часа|часов|час)\b"
    seconds = 0
    for number, unit in re.findall(pattern, text):
        factor = 1 if unit.startswith("с") else 60 if unit.startswith("м") else 3600
        seconds += int(number or 1) * factor
    return seconds, " ".join(re.sub(pattern, " ", text).split())


def fetch_json(url, params=None):
    if params:
        url += "?" + urlencode(params)
    request = Request(url, headers={"User-Agent": "JarvisAssistant/2.0"})
    with urlopen(request, timeout=8) as response:
        return json.load(response)


def press_combo(*keys):
    """Горячие клавиши через коды VK: работают и при русской раскладке."""
    codes = {"ctrl": win32con.VK_CONTROL, "alt": win32con.VK_MENU,
             "win": win32con.VK_LWIN, "f4": win32con.VK_F4, "down": win32con.VK_DOWN}
    vks = [codes.get(k) or ord(k.upper()) for k in keys]
    for vk in vks:
        win32api.keybd_event(vk, 0, 0, 0)
    for vk in reversed(vks):
        win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)


INPUT_KEYBOARD, KEYEVENTF_UNICODE, KEYEVENTF_KEYUP = 1, 0x0004, 0x0002


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = (("wVk", ctypes.c_ushort), ("wScan", ctypes.c_ushort),
                ("dwFlags", ctypes.c_ulong), ("time", ctypes.c_ulong),
                ("dwExtraInfo", ctypes.c_void_p))


class _MOUSEINPUT(ctypes.Structure):  # нужна только для правильного размера объединения
    _fields_ = (("dx", ctypes.c_long), ("dy", ctypes.c_long),
                ("mouseData", ctypes.c_ulong), ("dwFlags", ctypes.c_ulong),
                ("time", ctypes.c_ulong), ("dwExtraInfo", ctypes.c_void_p))


class _INPUTUNION(ctypes.Union):
    _fields_ = (("ki", _KEYBDINPUT), ("mi", _MOUSEINPUT))


class _INPUT(ctypes.Structure):
    _fields_ = (("type", ctypes.c_ulong), ("u", _INPUTUNION))


def type_text(text):
    """Печатает текст в активное окно: Word, Блокнот, браузер.

    pyautogui не умеет кириллицу, поэтому отправляем Unicode-символы
    через SendInput так же, как это делает экранная клавиатура.
    """
    events = []  # (виртуальная клавиша, скан-код, флаги)
    for char in text:
        if char == "\r":
            continue
        if char == "\n":
            events += [(0x0D, 0, 0), (0x0D, 0, KEYEVENTF_KEYUP)]
            continue
        encoded = char.encode("utf-16-le")
        for i in range(0, len(encoded), 2):  # символы вне BMP идут суррогатными парами
            unit = int.from_bytes(encoded[i:i + 2], "little")
            events += [(0, unit, KEYEVENTF_UNICODE),
                       (0, unit, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP)]
    send = ctypes.windll.user32.SendInput
    send.argtypes = (ctypes.c_uint, ctypes.POINTER(_INPUT), ctypes.c_int)
    send.restype = ctypes.c_uint
    for start in range(0, len(events), 80):  # порциями, чтобы окна не захлёбывались
        part = events[start:start + 80]
        array = (_INPUT * len(part))()
        for index, (vk, scan, flags) in enumerate(part):
            array[index].type = INPUT_KEYBOARD
            array[index].u.ki = _KEYBDINPUT(vk, scan, flags, 0, None)
        send(len(part), array, ctypes.sizeof(_INPUT))
        time.sleep(0.01)


class Skills:
    def __init__(self, executor):
        self.ex = executor
        try:
            self.reminders = json.loads(REMINDERS.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            self.reminders = []

    def save(self):
        REMINDERS.write_text(json.dumps(self.reminders, ensure_ascii=False), encoding="utf-8")

    def tick(self):
        """Вызывается потоком команд примерно дважды в секунду."""
        now = time.time()
        due = [r for r in self.reminders if r["time"] <= now]
        if not due:
            return
        self.reminders = [r for r in self.reminders if r["time"] > now]
        self.save()
        for item in due:
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
            self.ex.ui.put(("show", 20))
            self.ex.reply(f"Напоминаю: {item['text']}")

    def add_reminder(self, when, text):
        self.reminders.append({"time": when, "text": text})
        self.save()

    def handle(self, cmd):
        """True — команда выполнена этим модулем."""
        if re.match(r"найди|поищи|загугли", cmd):
            return False
        say = self.ex.reply

        def has(pattern):
            return re.search(pattern, cmd)

        if has(r"^(что ты умеешь|помощь|список команд|команды)$"):
            self.ex.ui.put(("show", 30))
            self.ex.ui.put(("log", "Команды", "\n" + HELP))
            say("Я ставлю таймеры и напоминания, веду заметки, сообщаю погоду и курс валют, "
                "считаю и управляю компьютером. Полный список в окне.")
        elif m := re.match(r"(?:запиши|добавь|сделай|создай) (?:заметку|в заметки) (.+)|заметка (.+)", cmd):
            note = m.group(1) or m.group(2)
            with NOTES.open("a", encoding="utf-8") as file:
                file.write(f"{datetime.now():%d.%m %H:%M}  {note}\n")
            say("Записал.")
        elif has(r"(прочитай|покажи|мои) заметки"):
            lines = NOTES.read_text(encoding="utf-8").splitlines() if NOTES.exists() else []
            say("Последние заметки: " + ". ".join(l[13:] for l in lines[-5:])
                if lines else "Заметок нет.")
        elif has(r"(очисти|удали)( все)? заметки"):
            if NOTES.exists():
                shutil.move(NOTES, NOTES.with_suffix(".bak"))
            say("Заметки очищены. Копия сохранена в файле notes точка bak.")
        elif has(r"(отмени|удали|выключи|останови)( все)? (таймер|напоминани)"):
            kind = "таймер" in cmd
            self.reminders = [r for r in self.reminders
                              if r["text"].startswith("таймер") != kind]
            self.save()
            say("Таймеры отменены." if kind else "Напоминания отменены.")
        elif has(r"(какие|покажи|мои) (напоминания|таймеры)"):
            items = [f"{datetime.fromtimestamp(r['time']):%H:%M} — {r['text']}"
                     for r in sorted(self.reminders, key=lambda r: r["time"])]
            say("; ".join(items) if items else "Ничего не запланировано.")
        elif has(r"^(поставь |запусти |включи )?таймер"):
            seconds, _ = parse_duration(cmd)
            if seconds:
                self.add_reminder(time.time() + seconds, "таймер завершен")
                say(f"Таймер поставлен, сработает в "
                    f"{datetime.now() + timedelta(seconds=seconds):%H:%M:%S}.")
            else:
                say("На какое время? Например: таймер на 5 минут.")
        elif cmd.startswith("напомни"):
            self.remind(cmd)
        elif m := re.match(r"(?:напечатай|напиши) (.+)", cmd):
            type_text(m.group(1)[:400])
        elif m := re.match(r"(?:сколько будет|посчитай|вычисли) (.+)", cmd):
            try:
                say(f"Получается {round(calculate(m.group(1)), 4):g}.")
            except (ValueError, SyntaxError, ZeroDivisionError, OverflowError):
                say("Не могу это посчитать.")
        elif has(r"погод"):
            self.weather(cmd)
        elif has(r"курс (доллара|евро|юаня)|курс валют"):
            self.currency(cmd)
        elif m := re.match(r"(?:что такое|кто такой|кто такая|расскажи про|расскажи о) (.+)", cmd):
            self.wiki(m.group(1))
        elif has(r"^(скопируй|вставь|выдели все|новая вкладка|открой новую вкладку|"
                 r"закрой вкладку|закрой окно|сверни окно|сверни все|сверни окна|"
                 r"покажи рабочий стол)$"):
            combo = (("c",) if "скопируй" in cmd else ("v",) if "вставь" in cmd
                     else ("a",) if "выдели" in cmd else None)
            if combo:
                press_combo("ctrl", *combo)
            elif "закрой вкладку" == cmd:
                press_combo("ctrl", "w")
            elif "вкладк" in cmd:
                press_combo("ctrl", "t")
            elif cmd == "закрой окно":
                press_combo("alt", "f4")
            elif cmd == "сверни окно":
                press_combo("win", "down")
            else:
                press_combo("win", "d")
        elif has(r"следующ\w+ (трек|песн)"):
            pyautogui.press("nexttrack")
        elif has(r"предыдущ\w+ (трек|песн)"):
            pyautogui.press("prevtrack")
        elif has(r"^(выключи|останови|включи) (музыку|песню)$"):
            pyautogui.press("playpause")
        elif has(r"громкость на максимум|максимальная громкость"):
            pyautogui.press("volumeup", presses=50)
        elif has(r"заряд|батаре"):
            battery = psutil.sensors_battery()
            say(f"Заряд {battery.percent:.0f} процентов." if battery
                else "Батарея не обнаружена.")
        elif has(r"состояние системы|загрузка (системы|процессора|памяти)"):
            say(f"Процессор загружен на {psutil.cpu_percent(1):.0f} процентов, "
                f"память на {psutil.virtual_memory().percent:.0f}.")
        elif has(r"свободн\w+ мест|места на диске"):
            drive = os.getenv("SystemDrive", "C:")
            free = shutil.disk_usage(drive + "\\").free / 1024 ** 3
            say(f"На системном диске свободно {free:.0f} гигабайт.")
        elif has(r"открой корзину"):
            os.startfile("shell:RecycleBinFolder")
        elif has(r"очисти корзину"):
            self.ex.ask_confirm("trash", "Безвозвратно очистить корзину?")
        elif has(r"спящий режим|усыпи компьютер"):
            self.ex.ask_confirm("sleep", "Перевести компьютер в сон?")
        elif has(r"(добавь в|включи) (автозагрузку|автозапуск)"):
            self.autostart(True)
        elif has(r"(убери из|выключи|отключи) (автозагрузк|автозапуск)"):
            self.autostart(False)
        elif has(r"^(покажись|покажи себя|покажи окно)$"):
            self.ex.ui.put(("show", 30))
        elif has(r"^(скройся|спрячься)$"):
            self.ex.ui.put(("hide", 60))
        elif has(r"монетк"):
            say(random.choice(("Орёл.", "Решка.")))
        elif has(r"случайное число"):
            say(f"Выпало {random.randint(1, 100)}.")
        elif has(r"анекдот|пошути"):
            say(random.choice(JOKES))
        elif has(r"^(привет|здравствуй|доброе утро|добрый (день|вечер))$"):
            say("Здравствуйте. Чем помочь?")
        elif has(r"^как дела$"):
            say("Всё работает. Готов помогать.")
        elif has(r"^спасибо"):
            say("Всегда пожалуйста.")
        elif has(r"^повтори$"):
            say(self.ex.last_reply or "Мне пока нечего повторить.")
        else:
            return False
        return True

    def remind(self, cmd):
        text = re.sub(r"^напомни( мне)?", "", cmd).strip()
        now = datetime.now()
        clock = re.search(r"\bв (\d{1,2})(?:[: ](\d{2}))?(?: час(?:а|ов)?)?"
                          r"(?: (\d{1,2}) минут\w*)?( утра| дня| вечера| ночи)?\b", text)
        if "через " in text:
            seconds, text = parse_duration(text)
            text = text.replace("через", "").strip()
            when = time.time() + seconds if seconds else None
        elif clock:
            hour, minute = int(clock[1]), int(clock[2] or clock[3] or 0)
            if clock[4] and clock[4].strip() in ("дня", "вечера") and hour < 12:
                hour += 12
            if hour > 23 or minute > 59:
                return self.ex.reply("Не понял время.")
            target = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
            text = (text[:clock.start()] + text[clock.end():]).strip()
            if "завтра" in text:
                target += timedelta(days=1)
                text = text.replace("завтра", "").strip()
            elif target <= now:
                target += timedelta(days=1)
            when = target.timestamp()
        else:
            when = None
        if not when:
            return self.ex.reply("Когда напомнить? Например: напомни через 10 минут.")
        self.add_reminder(when, " ".join(text.split()) or "пора")
        self.ex.reply(f"Напомню {datetime.fromtimestamp(when):%d.%m в %H:%M}. "
                      "Ассистент должен быть запущен.")

    def weather(self, cmd):
        match = re.search(r"\bв (?:городе )?([a-zа-я ]+?)(?: сегодня| завтра| сейчас)?$", cmd)
        name = match[1] if match else self.ex.config["city"]
        # «в Москве» → «Москва», «в Казани» → «Казань», «в Омске» → «Омск»
        variants = [name]
        if match and name.endswith("е"):
            variants = [name[:-1] + "а", name[:-1], name]
        elif match and name.endswith("и"):
            variants = [name[:-1] + "ь", name]
        try:
            for variant in variants:
                found = fetch_json("https://geocoding-api.open-meteo.com/v1/search",
                                   {"name": variant, "count": 1, "language": "ru"}).get("results")
                if found:
                    break
            else:
                return self.ex.reply(f"Не нашёл город {name}.")
            city = found[0]
            data = fetch_json("https://api.open-meteo.com/v1/forecast", {
                "latitude": city["latitude"], "longitude": city["longitude"],
                "current": "temperature_2m,apparent_temperature,wind_speed_10m,precipitation",
                "daily": "temperature_2m_max,temperature_2m_min,precipitation_probability_max",
                "wind_speed_unit": "ms", "timezone": "auto", "forecast_days": 2})
            if "завтра" in cmd:
                day = data["daily"]
                self.ex.reply(
                    f"{city['name']}, завтра от {day['temperature_2m_min'][1]:.0f} до "
                    f"{day['temperature_2m_max'][1]:.0f} градусов, вероятность осадков "
                    f"{day['precipitation_probability_max'][1] or 0} процентов.")
            else:
                cur = data["current"]
                rain = "идут осадки" if cur["precipitation"] > 0 else "без осадков"
                self.ex.reply(
                    f"{city['name']}: {cur['temperature_2m']:.0f} градусов, ощущается как "
                    f"{cur['apparent_temperature']:.0f}, ветер {cur['wind_speed_10m']:.0f} "
                    f"метров в секунду, {rain}.")
        except (OSError, ValueError, KeyError) as exc:
            log.warning("Погода: %s", exc)
            self.ex.reply("Не удалось получить погоду. Проверьте интернет.")

    def currency(self, cmd):
        try:
            rates = fetch_json("https://www.cbr-xml-daily.ru/daily_json.js")["Valute"]
            codes = {"доллар": "USD", "евро": "EUR", "юан": "CNY"}
            wanted = {w: c for w, c in codes.items() if w in cmd} or codes
            self.ex.reply("Курс ЦБ: " + ", ".join(
                f"{rates[c]['Name']} — {rates[c]['Value'] / rates[c]['Nominal']:.2f} руб."
                for c in wanted.values()))
        except (OSError, ValueError, KeyError) as exc:
            log.warning("Курс: %s", exc)
            self.ex.reply("Не удалось получить курс.")

    def wiki(self, query):
        try:
            found = fetch_json("https://ru.wikipedia.org/w/api.php", {
                "action": "query", "list": "search", "srsearch": query,
                "srlimit": 1, "format": "json"})["query"]["search"]
            if not found:
                return self.ex.reply("Ничего не нашёл.")
            title = quote(found[0]["title"].replace(" ", "_"), safe="")
            page = fetch_json(f"https://ru.wikipedia.org/api/rest_v1/page/summary/{title}")
            sentences = re.split(r"(?<=[.!?]) (?=[А-ЯA-Z])", page["extract"])
            self.ex.reply(" ".join(sentences[:2])[:500])
        except (OSError, ValueError, KeyError) as exc:
            log.warning("Википедия: %s", exc)
            self.ex.reply("Не удалось обратиться к Википедии.")

    def autostart(self, enabled):
        if FROZEN:
            command = f'"{sys.executable}"'
        else:
            pythonw = Path(sys.executable).with_name("pythonw.exe")
            command = f'"{pythonw}" "{BASE_DIR / "assistant.py"}"'
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
            if enabled:
                winreg.SetValueEx(key, "JarvisAssistant", 0, winreg.REG_SZ, command)
            else:
                try:
                    winreg.DeleteValue(key, "JarvisAssistant")
                except FileNotFoundError:
                    pass
        self.ex.reply("Добавил в автозагрузку." if enabled else "Убрал из автозагрузки.")


def confirmed_action(action):
    """Действия помощника, выполняемые после «да»."""
    if action == "sleep":
        ctypes.windll.powrprof.SetSuspendState(0, 0, 0)
    elif action == "trash":
        # флаги: без повторного вопроса, прогресса и звука
        ctypes.windll.shell32.SHEmptyRecycleBinW(None, None, 7)
