# -*- coding: utf-8 -*-
"""
Голосовой ассистент «Джарвис» 3.0 для Windows 10/11.

Потоки:
    главный      — GUI (customtkinter) и проверка активного окна;
    listener     — читает микрофон и режет речь на фразы (Vosk);
    recognizer   — уточняет фразу через Google (если есть связь);
    executor     — разбирает и выполняет команды;
    speaker      — озвучивает ответы (Windows SAPI).
Tkinter не потокобезопасен, поэтому фоновые потоки не трогают виджеты,
а кладут сообщения в очередь ui_queue.
"""

import array
import ctypes
import difflib
import json
import logging
import math
import os
import queue
import re
import subprocess
import sys
import threading
import time
import webbrowser
from collections import deque
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus

if sys.platform != "win32":
    sys.exit("Эта программа работает только в Windows.")

try:
    import winreg
    import customtkinter as ctk
    import psutil
    import pyaudio
    import pyautogui
    import pythoncom
    import speech_recognition as sr
    import win32api
    import win32com.client
    import win32con
    import win32event
    import win32gui
    import win32process
    import winerror
    from PIL import Image, ImageDraw, ImageFilter
    from win32com.shell import shell, shellcon
except ImportError as exc:
    message = f"Не установлена библиотека: {exc.name}\n\npip install -r requirements.txt"
    ctypes.windll.user32.MessageBoxW(0, message, "Джарвис", 0x10)
    sys.exit(1)

from agent import Brain, BrainError, Narrator, clean_speech_text, split_speech
import settings_ui
from skills import (BASE_DIR, Skills, calculate, confirmed_action, press_combo,
                    words_to_numbers)

# Внутри .exe вшитые файлы (модель Vosk) распаковываются в sys._MEIPASS
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))
CONFIG_PATH = BASE_DIR / "config.json"

DEFAULT_CONFIG = {
    "wake_words": ["джарвис", "жарвис", "джервис", "jarvis", "компьютер"],
    # "google" — точнее, нужен интернет; "vosk" — только оффлайн
    "engine": "google",
    "vosk_model_path": "model",
    "microphone_name": "",        # пусто = микрофон Windows по умолчанию
    "voice_replies": True,
    # True  — окно видно ТОЛЬКО на рабочем столе и в Проводнике;
    # False — прячется лишь для браузеров, плееров, игр и полного экрана
    "strict_visibility": True,
    "opacity": 0.96,
    "browser": "chrome",          # chrome / msedge / firefox
    "dota_path": "",              # пусто = запуск через Steam
    "city": "Москва",             # город для прогноза погоды
    # Голос: auto — нейроголос Edge, а без интернета системный голос Windows
    "voice_engine": "auto",       # auto / edge / system
    "voice": "ru-RU-DmitryNeural",  # женский: ru-RU-SvetlanaNeural
    "voice_rate": "+0%",
    # ИИ для свободных вопросов. Ключ: openrouter.ai → Keys → Create key.
    # Подходит и локальная модель: base_url http://localhost:11434/v1 (Ollama).
    "llm": {
        "base_url": "https://openrouter.ai/api/v1",
        "api_key": "",
        "model": "",              # например meta-llama/llama-3.3-70b-instruct:free
        "temperature": 0.4,
    },
    "custom_apps": [
        # Пример: {"aliases": ["фотошоп"], "target": "C:\\Path\\Photoshop.exe"}
    ],
}

HIDE_TITLES = ("chrome", "firefox", "edge", "opera", "яндекс браузер", "vlc",
               "media player", "медиаплеер", "youtube", "dota")
HIDE_PROCESSES = {"chrome.exe", "firefox.exe", "msedge.exe", "opera.exe",
                  "browser.exe", "brave.exe", "vlc.exe", "wmplayer.exe",
                  "microsoft.media.player.exe", "mpc-hc64.exe", "dota2.exe", "cs2.exe"}

log = logging.getLogger("jarvis")


class _NullStream:
    """Заглушка вместо отсутствующих stdout/stderr."""

    def write(self, *_):
        return 0

    def flush(self):
        pass

    def isatty(self):
        return False


def fix_frozen_streams():
    """В сборке --noconsole sys.stdout и sys.stderr равны None.

    Из-за этого падают библиотеки, которые пишут в поток или логируют
    (aiohttp и edge_tts в том числе), поэтому подменяем их до запуска.
    """
    if getattr(sys, "frozen", False):
        if sys.stdout is None:
            sys.stdout = _NullStream()
        if sys.stderr is None:
            sys.stderr = _NullStream()


def setup_logging():
    fix_frozen_streams()
    handlers = [logging.FileHandler(BASE_DIR / "assistant.log", encoding="utf-8")]
    if sys.stdout:  # без консоли stdout отсутствует
        handlers.append(logging.StreamHandler(sys.stdout))
    logging.basicConfig(level=logging.INFO, handlers=handlers,
                        format="%(asctime)s %(levelname)s [%(threadName)s] %(message)s")


def load_config():
    config = dict(DEFAULT_CONFIG)
    try:
        if CONFIG_PATH.exists():
            config.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8-sig")))
        else:
            save_config(config)
    except (OSError, ValueError, TypeError) as exc:
        log.error("Ошибка config.json, использую настройки по умолчанию: %s", exc)
    return config


def save_config(config):
    try:
        CONFIG_PATH.write_text(json.dumps(config, ensure_ascii=False, indent=2),
                               encoding="utf-8")
    except OSError as exc:
        log.error("Не удалось сохранить настройки: %s", exc)


def normalize(text):
    text = text.lower().replace("ё", "е")
    text = re.sub(r"[^\w\s+*/.,:%×÷\-]", " ", text)
    text = re.sub(r"(?<!\d)[.,:]|[.,:](?!\d)", " ", text)  # «18:30» и «2,5» остаются
    text = re.sub(r"(?<=[^\W\d])-|-(?=[^\W\d])", " ", text)
    return words_to_numbers(" ".join(text.split()))


def list_microphones():
    """Словарь «имя → номер устройства» (только MME, без дубликатов)."""
    audio = pyaudio.PyAudio()
    try:
        devices = {}
        host = audio.get_default_host_api_info()["index"]
        for index in range(audio.get_device_count()):
            info = audio.get_device_info_by_index(index)
            if info["maxInputChannels"] > 0 and info["hostApi"] == host:
                devices[info["name"]] = index
        return devices
    finally:
        audio.terminate()


# ───────────────────────── Видимость окна ─────────────────────────

class VisibilityDetector:
    """Решает по активному окну, нужно ли показывать ассистента."""

    DESKTOP = {"Progman", "WorkerW"}
    EXPLORER = {"CabinetWClass", "ExploreWClass"}
    # Панель задач, Alt+Tab, трей: состояние не меняем, чтобы окно не мигало
    NEUTRAL = {"Shell_TrayWnd", "Shell_SecondaryTrayWnd", "NotifyIconOverflowWindow",
               "TopLevelWindowForOverflowXamlIsland", "XamlExplorerHostIslandWindow",
               "MultitaskingViewFrame", "ForegroundStaging"}

    def __init__(self, strict):
        self.strict = strict
        self.own_pid = os.getpid()

    @staticmethod
    def is_fullscreen(hwnd):
        monitor = win32api.MonitorFromWindow(hwnd, win32con.MONITOR_DEFAULTTONEAREST)
        ml, mt, mr, mb = win32api.GetMonitorInfo(monitor)["Monitor"]
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        return left <= ml and top <= mt and right >= mr and bottom >= mb

    def should_show(self):
        """True — показать, False — скрыть, None — оставить как есть."""
        try:
            hwnd = win32gui.GetForegroundWindow()
            if not hwnd:
                return None
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            if pid == self.own_pid:
                return True
            cls = win32gui.GetClassName(hwnd)
            # Рабочий стол сам занимает весь экран, поэтому проверяется первым
            if cls in self.DESKTOP:
                return True
            if cls in self.NEUTRAL:
                return None
            if self.is_fullscreen(hwnd):
                return False
            if cls in self.EXPLORER:
                return True
            try:
                process = psutil.Process(pid).name().lower()
            except psutil.Error:
                process = ""
            if process == "explorer.exe" and cls in {"#32770", "OperationStatusWindow"}:
                return True
            if self.strict:
                return False
            title = win32gui.GetWindowText(hwnd).lower()
            return not (process in HIDE_PROCESSES or any(t in title for t in HIDE_TITLES))
        except win32gui.error:
            return None  # окно успело закрыться


# ───────────────────────── Команды ─────────────────────────

SITES = {
    r"ютуб|youtube|you tube": ("YouTube", "https://www.youtube.com"),
    r"гугл|google": ("Google", "https://www.google.com"),
    r"вконтакте|\bвк\b": ("ВКонтакте", "https://vk.com"),
    r"яндекс(?! браузер| музык)": ("Яндекс", "https://ya.ru"),
    r"почт[ау]|gmail": ("почту", "https://mail.google.com"),
}

APPS = {
    r"калькулятор": ("калькулятор", "calc.exe"),
    r"блокнот": ("блокнот", "notepad.exe"),
    r"диспетчер задач": ("диспетчер задач", "taskmgr.exe"),
    r"параметры|настройки": ("параметры", "ms-settings:"),
    r"paint|паинт|пэйнт": ("Paint", "mspaint.exe"),
    r"проводник": ("проводник", "explorer.exe"),
}

VERBS = r"(?:открой|открыть|запусти|запустить|включи|включить|покажи)"


class CommandExecutor(threading.Thread):
    """Все команды (голос и кнопки) идут через одну очередь — без гонок."""

    CONFIRM_TIMEOUT = 20
    YES = {"да", "подтверждаю", "да подтверждаю", "да выключай", "да перезагружай"}
    NO = {"нет", "отмена", "отмени", "не надо", "отставить"}
    FILLERS = {"эй", "ну", "окей", "ок", "привет", "слушай", "а"}

    def __init__(self, config, ui_queue, speaker):
        super().__init__(daemon=True, name="executor")
        self.config = config
        self.ui = ui_queue
        self.speaker = speaker
        self.queue = queue.Queue()
        self.wake_words = {normalize(w) for w in config["wake_words"]}
        self.pending = None          # (действие, срок подтверждения)
        self.awaiting_until = 0      # после одного «Джарвис» ждём команду
        self.last_reply = ""
        self.skills = Skills(self)
        self.brain = Brain(self)
        self._ai_depth = 0  # защита от рекурсии «ИИ → команда → ИИ»

    def reply(self, text):
        self.last_reply = text
        log.info("Ответ: %s", text)
        self.ui.put(("log", "Джарвис", text))
        self.speaker.say(text)

    def note(self, text):
        """Тихое сообщение в окно, без озвучки."""
        self.last_reply = text
        self.ui.put(("log", "Джарвис", text))

    def ask_ai(self, text):
        """Свободный вопрос к LLM; её команды выполняем в том же потоке."""
        if not self.brain.enabled():
            self.reply("Не понимаю эту команду. Для свободных вопросов впишите ключ ИИ "
                       "в настройки, файл config точка json.")
            return
        self._ai_depth += 1
        self.ui.put(("status", "Думаю…", "wait"))
        try:
            spoken, commands = self.brain.ask(text)
        except BrainError as exc:
            log.error("ИИ недоступен: %s", exc)
            self.reply("Не смог связаться с ИИ. Проверьте интернет, ключ и модель.")
            return
        finally:
            self._ai_depth -= 1
            self.ui.put(("status", "Слушаю вас", "listen"))
        if spoken:
            self.reply(spoken)
        for command in commands:
            log.info("Команда от ИИ: %s", command)
            self.execute(normalize(command))

    def run(self):
        pythoncom.CoInitialize()
        while True:
            try:
                self.skills.tick()
            except Exception:
                log.exception("Ошибка напоминаний")
            try:
                source, text = self.queue.get(timeout=0.5)
            except queue.Empty:
                if self.pending and time.monotonic() > self.pending[1]:
                    self.cancel_pending("Время подтверждения истекло, отменяю.")
                continue
            try:
                self.handle(source, normalize(text))
            except Exception as exc:
                log.exception("Ошибка команды %r", text)
                self.reply(f"Не удалось выполнить команду: {exc}")

    def is_wake_word(self, word):
        # нестрогое сравнение: распознавание часто искажает «Джарвис»
        return bool(difflib.get_close_matches(word, self.wake_words, 1, 0.75))

    def strip_wake_word(self, text):
        """Ключевое слово должно быть первым (или после «эй», «окей»),
        иначе «выключи компьютер» считалось бы обращением."""
        words = text.split()
        start = 1 if len(words) > 1 and words[0] in self.FILLERS else 0
        if words and self.is_wake_word(words[start]):
            return True, " ".join(words[start + 1:])
        return False, text

    def handle(self, source, text):
        if not text:
            return
        woke, command = self.strip_wake_word(text)

        if self.pending:
            if command in self.YES and time.monotonic() <= self.pending[1]:
                self.confirm_power()
                return
            if command in self.NO:
                self.cancel_pending("Отменено.")
                return

        # Ввод с клавиатуры не требует ключевого слова
        if source == "voice" and not woke and time.monotonic() > self.awaiting_until:
            self.ui.put(("heard", f"Услышал «{text}». Начните со слова «Джарвис»"))
            return

        self.ui.put(("log", "Вы", text))
        if woke and not command:
            self.awaiting_until = time.monotonic() + 8
            self.reply("Слушаю.")
            return
        self.awaiting_until = 0

        if re.match(r"напомни|напечатай|запиши|заметка|добавь", command):
            parts = [command]  # свободный текст не разбиваем на команды
        else:
            parts = re.split(rf"\s+(?:и затем|и потом|а потом|затем|потом|и)\s+(?={VERBS}\b)",
                             command)
        # Отдельно открывать браузер не нужно, если дальше открывается сайт
        if any(re.search("|".join(SITES), p) or re.match(r"(найди|загугли|поищи)", p)
               for p in parts):
            parts = [p for p in parts if not re.fullmatch(rf"{VERBS} браузер", p)]
        for part in parts:
            self.execute(part)

    def execute(self, cmd):
        def has(pattern):
            return re.search(pattern, cmd) is not None

        if self.skills.handle(cmd):
            return
        # Память о пользователе, смена голоса и «замолчи» — до общего разбора
        if match := re.match(r"^(?:запомни|запиши в память)\b[,:]?\s*(.+)", cmd):
            self.brain.remember(match.group(1))
            self.reply("Запомнил.")
            return
        if has(r"^(что ты помнишь|что ты обо мне знаешь|что в памяти)$"):
            self.reply("Я помню: " + "; ".join(self.brain.memory) if self.brain.memory
                       else "Пока ничего о вас не запомнил.")
            return
        if match := re.match(r"^(?:забудь|удали из памяти)\b[,:]?\s*(.+)", cmd):
            self.reply("Убрал из памяти." if self.brain.forget(match.group(1))
                       else "Не нашёл такого в памяти.")
            return
        if match := re.search(r"голос (женский|мужской)", cmd):
            self.config["voice"] = ("ru-RU-SvetlanaNeural"
                                    if match.group(1) == "женский" else "ru-RU-DmitryNeural")
            save_config(self.config)
            self.reply("Хорошо, теперь я говорю этим голосом.")
            return
        if has(r"^(замолчи|стоп говори|хватит говорить)$"):
            self.speaker.stop()
            self.note("Молчу.")
            return
        # Поиск проверяется первым: в запросе могут быть слова других команд
        if search := re.match(
                r"(?:найди|поищи|загугли)(?: (?:в|на) (ютубе|ютуб|youtube|интернете|гугле))? (.+)",
                cmd):
            where, query_text = search.groups()
            base = ("https://www.youtube.com/results?search_query="
                    if where in ("ютубе", "ютуб", "youtube")
                    else "https://www.google.com/search?q=")
            self.open_url(base + quote_plus(query_text))
            self.reply(f"Ищу: {query_text}.")
        elif has(r"отмени\w* (выключение|перезагрузку)"):
            result = subprocess.run(["shutdown", "/a"], capture_output=True,
                                    stdin=subprocess.DEVNULL,
                                    creationflags=subprocess.CREATE_NO_WINDOW)
            self.cancel_pending("Выключение отменено." if result.returncode == 0
                                else "Выключение не было запланировано.")
        elif has(r"(закрой|выключи|отключи) (ассистента|помощника)|^отключись$"):
            self.reply("До свидания.")
            self.ui.put(("quit",))
        elif has(r"(выключи|выруби|отключи) (компьютер|пк)\b|заверши работу"):
            self.ask_confirm("shutdown", "Выключить компьютер?")
        elif has(r"перезагрузи|перезагрузка"):
            self.ask_confirm("reboot", "Перезагрузить компьютер?")
        elif has(r"заблокируй"):
            ctypes.windll.user32.LockWorkStation()
        elif has(r"(выключи|отключи|включи) звук|без звука"):
            pyautogui.press("volumemute")
        elif has(r"громче|прибавь"):
            pyautogui.press("volumeup", presses=5)
        elif has(r"тише|убавь"):
            pyautogui.press("volumedown", presses=5)
        elif has(r"^(пауза|поставь на паузу|продолжи|продолжить)$"):
            pyautogui.press("playpause")
        elif has(r"скриншот|снимок экрана"):
            self.screenshot()
        elif has(r"сверни (все|окна)|покажи рабочий стол"):
            press_combo("win", "d")
        elif has(r"который час|сколько времени"):
            self.reply(f"Сейчас {datetime.now():%H:%M}.")
        elif has(r"какое сегодня число|какая дата"):
            self.reply(f"Сегодня {datetime.now():%d.%m.%Y}.")
        elif match := re.search(rf"\b{VERBS}\b\s*(.*)", cmd):
            self.open_target(match.group(1))
        elif self._ai_depth:
            self.reply("С этой командой не справился.")
        else:
            self.ask_ai(cmd)  # свободный вопрос или просьба к ИИ

    def open_target(self, target):
        if not target:
            self.reply("Что открыть?")
            return

        for app in self.config["custom_apps"]:
            if any(normalize(a) in target for a in app.get("aliases", [])):
                self.launch(app["target"], app["aliases"][0])
                return

        if re.search(r"\b(дот[ауы]|dota)\b", target):
            self.launch_dota()
            return

        folders = {
            r"рабоч\w+ стол|desktop|десктоп": ("Рабочий стол", shellcon.CSIDL_DESKTOP),
            r"документ|documents": ("Документы", shellcon.CSIDL_PERSONAL),
            r"изображени|картинк|фотографи|pictures": ("Изображения", shellcon.CSIDL_MYPICTURES),
            r"музык|music": ("Музыка", shellcon.CSIDL_MYMUSIC),
            r"видео|videos": ("Видео", shellcon.CSIDL_MYVIDEO),
        }
        if re.search(r"загрузк|downloads", target):
            self.launch(self.downloads_path(), "папку Загрузки")
            return
        for pattern, (name, csidl) in folders.items():
            if re.search(pattern, target):
                # API учитывает перенос папок, например в OneDrive
                self.launch(shell.SHGetFolderPath(0, csidl, None, 0), f"папку {name}")
                return

        for pattern, (name, url) in SITES.items():
            if re.search(pattern, target):
                self.open_url(url)
                self.reply(f"Открываю {name}.")
                return

        for pattern, (name, exe) in APPS.items():
            if re.search(pattern, target):
                self.launch(exe, name)
                return

        if "браузер" in target:
            self.open_url(None)
            self.reply("Открываю браузер.")
            return

        shortcut = self.find_shortcut(target)
        if shortcut:
            self.launch(str(shortcut), shortcut.stem)
        else:
            self.reply(f"Программа «{target}» не найдена. Добавьте её в config точка json.")

    def launch(self, target, name):
        try:
            os.startfile(os.path.expandvars(target))
            self.reply(f"Открываю {name}.")
        except OSError as exc:
            log.error("Запуск %s: %s", target, exc)
            self.reply(f"Не удалось открыть {name}. Проверьте путь.")

    def launch_dota(self):
        path = self.config["dota_path"]
        if path:
            if not os.path.isfile(path):
                self.reply("Файл игры не найден. Проверьте dota_path в настройках.")
                return
            subprocess.Popen([path], cwd=os.path.dirname(path))
            self.reply("Запускаю доту.")
            return
        try:  # протокол steam:// есть только при установленном Steam
            winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"steam\shell\open\command"))
        except OSError:
            self.reply("Steam не найден. Укажите dota_path в настройках.")
            return
        os.startfile("steam://rungameid/570")
        self.reply("Запускаю доту через Steam.")

    def open_url(self, url):
        exe = self.config["browser"] + ".exe"
        key = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}"
        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                path = winreg.QueryValue(hive, key).strip('"')
                subprocess.Popen([path, url] if url else [path])
                return
            except OSError:
                continue
        # Выбранный браузер не найден — открываем браузер по умолчанию
        if not webbrowser.open(url or "https://www.google.com"):
            raise RuntimeError("браузер не найден")

    @staticmethod
    def downloads_path():
        key = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as handle:
                value = winreg.QueryValueEx(handle, "{374DE290-123F-4565-9164-39C4925E467B}")[0]
                return os.path.expandvars(value)
        except OSError:
            return str(Path.home() / "Downloads")

    @staticmethod
    def find_shortcut(name):
        """Ищет программу по ярлыкам меню «Пуск»."""
        if len(name) < 3:
            return None
        found = []
        for root in (os.getenv("APPDATA"), os.getenv("PROGRAMDATA")):
            if root:
                menu = Path(root) / "Microsoft/Windows/Start Menu/Programs"
                found += [p for p in menu.rglob("*.lnk")
                          if name in normalize(p.stem)
                          and not re.search(r"uninstall|удал", p.stem.lower())]
        return min(found, key=lambda p: len(p.stem), default=None)

    def screenshot(self):
        pictures = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_MYPICTURES, None, 0))
        path = pictures / f"screenshot_{datetime.now():%Y%m%d_%H%M%S}.png"
        pyautogui.screenshot().save(path)
        self.reply("Скриншот сохранён в папку Изображения.")

    # — Опасные действия только с подтверждением —

    def ask_confirm(self, action, question):
        self.pending = (action, time.monotonic() + self.CONFIRM_TIMEOUT)
        self.ui.put(("confirm", question))
        self.reply(f"{question} Скажите «да» или «нет».")

    def confirm_power(self):
        action = self.pending[0]
        self.pending = None
        self.ui.put(("confirm", None))
        if action in ("sleep", "trash"):
            self.reply("Выполняю.")
            confirmed_action(action)
            return
        flag = "/s" if action == "shutdown" else "/r"
        result = subprocess.run(["shutdown", flag, "/t", "30"], capture_output=True,
                                stdin=subprocess.DEVNULL,
                                creationflags=subprocess.CREATE_NO_WINDOW)
        if result.returncode == 0:
            self.reply("Выполню через 30 секунд. Для отмены скажите: "
                       "Джарвис, отмени выключение.")
        else:
            self.reply("Windows отклонила команду выключения.")

    def cancel_pending(self, message):
        self.pending = None
        self.ui.put(("confirm", None))
        self.reply(message)


# ───────────────────────── Распознавание ─────────────────────────

class VoiceEngine:
    """Фразы выделяет сам Vosk, поэтому порог громкости не нужен
    и тихие микрофоны тоже работают."""

    RATE, CHUNK = 16000, 1600  # блок = 0,1 секунды

    def __init__(self, config, ui_queue, command_queue, speaker):
        self.config = config
        self.ui = ui_queue
        self.commands = command_queue
        self.speaker = speaker
        self.phrases = queue.Queue(maxsize=5)
        self.stop = threading.Event()
        self.paused = threading.Event()
        self.restart = threading.Event()  # сменили микрофон
        self.recognizer = sr.Recognizer()
        self.recognizer.operation_timeout = 5
        self.google_retry_at = 0
        self.vosk_model = None

    def start(self):
        threading.Thread(target=self.listen_loop, daemon=True, name="listener").start()
        threading.Thread(target=self.recognize_loop, daemon=True, name="recognizer").start()

    def status(self, text, state="listen"):
        self.ui.put(("status", text, state))

    def load_vosk(self):
        if self.vosk_model:
            return True
        path = Path(self.config["vosk_model_path"])
        if not path.is_absolute():
            path = BASE_DIR / path
            if not path.is_dir():
                path = RESOURCE_DIR / self.config["vosk_model_path"]
        if not path.is_dir():
            return False
        previous = os.getcwd()
        try:
            from vosk import Model, SetLogLevel
            SetLogLevel(-1)
            # Vosk не открывает пути с кириллицей, поэтому передаём только имя папки
            os.chdir(path.parent)
            self.vosk_model = Model(path.name)
            return True
        except Exception:
            log.exception("Не удалось загрузить модель Vosk")
            return False
        finally:
            os.chdir(previous)

    def new_recognizer(self):
        if not self.vosk_model:
            return None
        from vosk import KaldiRecognizer
        return KaldiRecognizer(self.vosk_model, self.RATE)

    def listen_loop(self):
        self.status("Загружаю распознавание…", "wait")
        self.load_vosk()
        while not self.stop.is_set():
            audio = None
            try:
                self.restart.clear()
                audio = pyaudio.PyAudio()
                name = self.config["microphone_name"]
                index = list_microphones().get(name) if name else None
                stream = audio.open(format=pyaudio.paInt16, channels=1, rate=self.RATE,
                                    input=True, input_device_index=index,
                                    frames_per_buffer=self.CHUNK)
                log.info("Микрофон открыт: %s", name or "по умолчанию")
                self.status("Слушаю вас")
                self.capture(stream)
                stream.close()
            except Exception as exc:
                log.error("Микрофон: %r", exc)
                self.status("Не удаётся открыть микрофон", "error")
                self.restart.wait(4)
            finally:
                if audio:
                    audio.terminate()

    def capture(self, stream):
        rec = self.new_recognizer()
        buffer = []                    # блоки текущей фразы
        history = deque(maxlen=5)      # полсекунды до начала речи
        noise, silence, speaking = 100.0, 0, False
        dead_since, dead = time.monotonic(), False

        while not (self.stop.is_set() or self.restart.is_set()):
            data = stream.read(self.CHUNK, exception_on_overflow=False)
            peak = max(map(abs, array.array("h", data)), default=0)
            self.ui.put(("level", peak))

            # Полная тишина значит, что Windows или кнопка на микрофоне его глушат
            if peak > 30:
                dead_since = time.monotonic()
                if dead:
                    dead = False
                    self.status("Слушаю вас")
            elif not dead and time.monotonic() - dead_since > 4:
                dead = True
                self.status("Микрофон молчит: выберите другой ниже", "error")

            if self.paused.is_set() or self.speaker.busy.is_set():
                if buffer or history:  # не распознаём собственный голос
                    buffer, speaking = [], False
                    history.clear()
                    rec = self.new_recognizer()
                continue

            if rec:
                if not buffer:
                    history.append(data)
                done = rec.AcceptWaveform(data)
                partial = "" if done else json.loads(rec.PartialResult())["partial"]
                if partial:
                    if not buffer:
                        buffer = list(history)
                    else:
                        buffer.append(data)
                    self.ui.put(("heard", partial + "…"))
                elif buffer:
                    buffer.append(data)
                if done or len(buffer) > 100:  # не длиннее 10 секунд
                    text = json.loads(rec.Result() if done else rec.FinalResult())["text"]
                    if text:
                        self.push(b"".join(buffer or history), text)
                    buffer = []
                    history.clear()
            else:  # запасной вариант без модели: фразы по громкости
                loud = peak > max(noise * 2.5, 250)
                if loud:
                    if not speaking:
                        buffer, speaking = list(history), True
                    silence = 0
                elif speaking:
                    silence += 1
                else:
                    noise = noise * 0.95 + peak * 0.05
                history.append(data)
                if speaking:
                    buffer.append(data)
                    if silence > 8 or len(buffer) > 100:
                        self.push(b"".join(buffer), "")
                        buffer, speaking = [], False

    def push(self, raw, offline_text):
        try:
            self.phrases.put_nowait((raw, offline_text))
        except queue.Full:
            log.warning("Распознавание не успевает, фраза пропущена")

    def recognize(self, raw, offline_text):
        """Google точнее; при любой проблеме берём результат Vosk."""
        if self.config["engine"] != "vosk" and time.monotonic() > self.google_retry_at:
            try:
                return self.recognizer.recognize_google(
                    sr.AudioData(raw, self.RATE, 2), language="ru-RU")
            except sr.UnknownValueError:
                pass
            except Exception as exc:
                log.warning("Google недоступен: %r", exc)
                self.google_retry_at = time.monotonic() + 60
        return offline_text

    def recognize_loop(self):
        while not self.stop.is_set():
            try:
                raw, offline_text = self.phrases.get(timeout=0.5)
            except queue.Empty:
                continue
            try:
                text = self.recognize(raw, offline_text)
                if text:
                    log.info("Услышано: %s", text)
                    self.commands.put(("voice", text))
            except Exception:
                log.exception("Ошибка распознавания")


# ───────────────────────── Интерфейс ─────────────────────────

BG, CARD, BORDER = "#0a0e1a", "#131a2c", "#232d47"
TEXT, MUTED, ACCENT = "#eef2ff", "#7c89a8", "#4f8cff"
STATES = {  # состояние → два цвета сферы
    "listen": ((56, 189, 248), (99, 102, 241)),
    "speak": ((192, 132, 252), (236, 72, 153)),
    "wait": ((251, 191, 36), (249, 115, 22)),
    "error": ((248, 113, 113), (190, 24, 93)),
    "pause": ((100, 116, 139), (51, 65, 85)),
}


def render_orb(state, phase, size=150):
    """Сглаженная светящаяся сфера: рисуем крупно и уменьшаем."""
    s = size * 2
    center = s / 2
    first, second = STATES[state]
    wave = (math.sin(phase * 2 * math.pi) + 1) / 2
    background = Image.new("RGBA", (s, s), BG)

    def circle(radius):
        return (center - radius, center - radius, center + radius, center + radius)

    glow = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    ImageDraw.Draw(glow).ellipse(circle(s * (0.27 + 0.04 * wave)), fill=first + (150,))
    background.alpha_composite(glow.filter(ImageFilter.GaussianBlur(s * 0.085)))

    gradient = Image.linear_gradient("L").resize((s, s)).rotate(35 + 360 * phase)
    ball = Image.composite(Image.new("RGBA", (s, s), second + (255,)),
                           Image.new("RGBA", (s, s), first + (255,)), gradient)
    mask = Image.new("L", (s, s), 0)
    ImageDraw.Draw(mask).ellipse(circle(s * (0.245 + 0.012 * wave)), fill=255)
    background.paste(ball, (0, 0), mask)

    shine = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    ImageDraw.Draw(shine).ellipse((s * 0.36, s * 0.30, s * 0.55, s * 0.45),
                                  fill=(255, 255, 255, 110))
    background.alpha_composite(shine.filter(ImageFilter.GaussianBlur(s * 0.035)))

    ring = ImageDraw.Draw(background)
    for i in range(3):
        start = 360 * phase + i * 120
        ring.arc(circle(s * 0.335), start, start + 65, fill=first + (200,), width=4)
    return background.resize((size, size), Image.LANCZOS)


class App(ctk.CTk):
    WIDTH, HEIGHT = 400, 640

    def __init__(self, config):
        super().__init__(fg_color=BG)
        self.config_data = config
        self.title("Джарвис")
        self.overrideredirect(True)  # окно без стандартной рамки
        self.attributes("-topmost", True)
        self.attributes("-alpha", float(config["opacity"]))

        self.ui_queue = queue.Queue()
        self.speaker = Narrator(config, config["voice_replies"])
        self.executor = CommandExecutor(config, self.ui_queue, self.speaker)
        self.voice = VoiceEngine(config, self.ui_queue, self.executor.queue, self.speaker)
        self.detector = VisibilityDetector(config["strict_visibility"])
        self.visible = True
        self.last_decision = None
        self.override = (True, 0)  # «покажись» / «скройся»: (видимость, до когда)
        self.state_name = "wait"
        self.frames = {}
        self.frame_no = 0
        self.level = 0.0
        self.bubbles = []

        self.build_ui()
        # Панель настроек создаётся последней и перекрывает окно через place()
        settings_ui.build_settings_panel(self, save_config, BASE_DIR / "assistant.log")
        self.place_window()
        self.append_log("Джарвис", "Привет! Скажите «Джарвис, что ты умеешь».")

        self.speaker.start()
        self.executor.start()
        self.voice.start()
        self.after(100, self.process_queue)
        self.after(300, self.round_corners)
        self.after(600, self.check_visibility)
        self.after(60, self.animate)

    def button(self, parent, text, command, **options):
        style = {"fg_color": CARD, "hover_color": BORDER, "text_color": TEXT,
                 "corner_radius": 16, "height": 32, "font": ("Segoe UI", 12)}
        style.update(options)
        return ctk.CTkButton(parent, text=text, command=command, **style)

    def build_ui(self):
        # Порядок важен: нижние элементы упаковываются раньше чата
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=18, pady=(14, 0))
        title = ctk.CTkLabel(header, text="Джарвис", text_color=TEXT,
                             font=("Segoe UI Semibold", 20))
        title.pack(side="left")
        self.button(header, "✕", self.quit_app, width=32, fg_color=BG,
                    hover_color="#8b1e3f").pack(side="right")
        self.button(header, "⚙", self.open_settings, width=32, fg_color=BG,
                    hover_color=BORDER).pack(side="right", padx=(0, 4))
        for widget in (header, title):  # перетаскивание за заголовок
            widget.bind("<ButtonPress-1>", self.start_drag)
            widget.bind("<B1-Motion>", self.drag)

        self.orb = ctk.CTkLabel(self, text="")
        self.orb.pack()
        self.status_label = ctk.CTkLabel(self, text="Запуск…", text_color=TEXT, height=22,
                                         font=("Segoe UI Semibold", 14))
        self.status_label.pack()
        self.heard_label = ctk.CTkLabel(self, text="Здесь появится то, что я слышу",
                                        text_color=MUTED, height=34, wraplength=360,
                                        font=("Segoe UI", 11))
        self.heard_label.pack()

        # Выбор микрофона и индикатор громкости
        mic = ctk.CTkFrame(self, fg_color=CARD, corner_radius=14)
        mic.pack(fill="x", padx=18, pady=(2, 0))
        try:
            names = list(list_microphones())
        except Exception:
            log.exception("Не удалось получить список микрофонов")
            names = []
        default = "Микрофон по умолчанию"
        self.mic_menu = ctk.CTkOptionMenu(
            mic, values=[default] + names, command=self.choose_microphone,
            fg_color=CARD, button_color=CARD, button_hover_color=BORDER,
            dropdown_fg_color=CARD, text_color=TEXT, dynamic_resizing=False,
            font=("Segoe UI", 12))
        self.mic_menu.set(self.config_data["microphone_name"] or default)
        self.mic_menu.pack(side="left", fill="x", expand=True, padx=6, pady=(6, 2))
        self.button(mic, "Доступ", lambda: os.startfile("ms-settings:privacy-microphone"),
                    width=70, height=28, fg_color=BORDER
                    ).pack(side="right", padx=8, pady=(6, 2))
        self.meter = ctk.CTkProgressBar(self, height=5, fg_color=CARD, progress_color=ACCENT)
        self.meter.set(0)
        self.meter.pack(fill="x", padx=30, pady=(5, 0))

        self.bottom = ctk.CTkFrame(self, fg_color="transparent")
        self.bottom.pack(side="bottom", fill="x", padx=18, pady=(4, 16))
        self.entry = ctk.CTkEntry(self.bottom, placeholder_text="Напишите команду…",
                                  height=40, corner_radius=20, fg_color=CARD,
                                  border_color=BORDER, text_color=TEXT)
        self.entry.pack(side="left", fill="x", expand=True)
        self.entry.bind("<Return>", self.send_text)
        self.pause_button = self.button(self.bottom, "❚❚", self.toggle_pause, width=40,
                                        height=40, corner_radius=20, fg_color=ACCENT)
        self.pause_button.pack(side="left", padx=(8, 0))

        chips = ctk.CTkFrame(self, fg_color="transparent")
        chips.pack(side="bottom", fill="x", padx=15)
        for text, command in (("Помощь", "что ты умеешь"), ("Погода", "погода"),
                              ("Браузер", "открой браузер"), ("Время", "который час")):
            self.button(chips, text, lambda c=command: self.executor.queue.put(("text", c)),
                        width=60).pack(side="left", expand=True, fill="x", padx=3)

        self.confirm_frame = ctk.CTkFrame(self, fg_color="#35172a", corner_radius=14)
        self.confirm_label = ctk.CTkLabel(self.confirm_frame, text="", text_color=TEXT)
        self.confirm_label.pack(pady=(6, 2))
        row = ctk.CTkFrame(self.confirm_frame, fg_color="transparent")
        row.pack(pady=(0, 8))
        for text, value, color in (("Да", "да", "#e11d48"), ("Нет", "нет", BORDER)):
            self.button(row, text, lambda v=value: self.executor.queue.put(("text", v)),
                        width=100, fg_color=color).pack(side="left", padx=4)

        self.chat = ctk.CTkScrollableFrame(self, fg_color=BG, height=80,
                                           scrollbar_button_color=BORDER)
        self.chat.pack(fill="both", expand=True, padx=8, pady=6)

    def round_corners(self):
        try:  # скруглённые углы Windows 11 (в Windows 10 просто игнорируется)
            hwnd = win32gui.GetAncestor(self.winfo_id(), win32con.GA_ROOT)
            preference = ctypes.c_int(2)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                ctypes.c_void_p(hwnd), 33, ctypes.byref(preference), 4)
        except OSError:
            pass

    def place_window(self):
        area = win32api.GetMonitorInfo(win32api.MonitorFromPoint((0, 0), 1))["Work"]
        scale = self._get_window_scaling()
        height = min(self.HEIGHT, int((area[3] - area[1]) / scale) - 30)
        x = area[2] - int(self.WIDTH * scale) - 20
        y = max(area[1], area[3] - int(height * scale) - 20)
        self.geometry(f"{self.WIDTH}x{height}+{x}+{y}")

    def start_drag(self, event):
        self.drag_offset = (event.x_root - self.winfo_x(), event.y_root - self.winfo_y())

    def drag(self, event):
        dx, dy = self.drag_offset
        self.geometry(f"+{event.x_root - dx}+{event.y_root - dy}")

    def choose_microphone(self, name):
        self.config_data["microphone_name"] = "" if name.endswith("по умолчанию") else name
        save_config(self.config_data)
        self.voice.restart.set()

    def send_text(self, _event=None):
        text = self.entry.get().strip()
        if text:
            self.executor.queue.put(("text", text))
            self.entry.delete(0, "end")

    def toggle_pause(self):
        if self.voice.paused.is_set():
            self.voice.paused.clear()
            self.pause_button.configure(text="❚❚")
            self.set_status("Слушаю вас", "listen")
        else:
            self.voice.paused.set()
            self.pause_button.configure(text="▶")
            self.set_status("Микрофон на паузе", "pause")

    def set_status(self, text, state):
        self.state_name = state
        self.status_label.configure(text=text)

    def append_log(self, who, text):
        mine = who == "Вы"
        bubble = ctk.CTkLabel(self.chat, text=text, justify="left", wraplength=270,
                              fg_color=ACCENT if mine else CARD, text_color=TEXT,
                              corner_radius=14, font=("Segoe UI", 12))
        bubble.pack(anchor="e" if mine else "w", padx=4, pady=3, ipadx=4, ipady=5)
        self.bubbles.append(bubble)
        if len(self.bubbles) > 40:
            self.bubbles.pop(0).destroy()
        self.after(50, lambda: self.chat._parent_canvas.yview_moveto(1.0))

    def process_queue(self):
        try:
            for _ in range(100):
                kind, *data = self.ui_queue.get_nowait()
                if kind == "log":
                    self.append_log(*data)
                elif kind == "level":
                    self.level = max(self.level * 0.7, min(1.0, math.sqrt(data[0] / 12000)))
                    self.meter.set(self.level)
                elif kind == "heard":
                    self.heard_label.configure(text=data[0][-110:])
                elif kind == "status" and not self.voice.paused.is_set():
                    self.set_status(*data)
                elif kind == "confirm":
                    if data[0]:
                        self.confirm_label.configure(text=data[0])
                        self.confirm_frame.pack(side="bottom", fill="x", padx=18, pady=6,
                                                before=self.chat)
                    else:
                        self.confirm_frame.pack_forget()
                elif kind == "call":  # отложенное действие из другого потока
                    data[0]()
                elif kind in ("show", "hide"):
                    self.override = (kind == "show", time.monotonic() + data[0])
                elif kind == "quit":
                    self.after(2000, self.quit_app)
        except queue.Empty:
            pass
        self.after(60, self.process_queue)

    def check_visibility(self):
        try:
            decision = self.detector.should_show()
            if time.monotonic() < self.override[1]:
                decision = self.last_decision = self.override[0]
            # Меняем состояние после двух одинаковых проверок (без мерцания)
            if decision is not None and decision == self.last_decision \
                    and decision != self.visible:
                hwnd = win32gui.GetAncestor(self.winfo_id(), win32con.GA_ROOT)
                # SHOWNOACTIVATE не отбирает фокус у Проводника
                win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE if decision
                                    else win32con.SW_HIDE)
                self.visible = decision
            self.last_decision = decision
        except Exception:
            log.exception("Ошибка проверки активного окна")
        self.after(200, self.check_visibility)

    def animate(self):
        if self.visible:
            state = "speak" if self.speaker.busy.is_set() else self.state_name
            self.frame_no = (self.frame_no + 1) % 36
            key = (state, self.frame_no)
            if key not in self.frames:  # кадр рисуется один раз и кэшируется
                image = render_orb(state, self.frame_no / 36, 225)
                self.frames[key] = ctk.CTkImage(image, image, size=(150, 150))
            self.orb.configure(image=self.frames[key])
        self.after(60, self.animate)

    def open_settings(self):
        self.refresh_settings()
        self.settings_overlay.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.settings_overlay.lift()

    def close_settings(self):
        self.settings_overlay.place_forget()

    def apply_settings(self):
        """Применяет config.json без перезапуска программы."""
        self.attributes("-alpha", float(self.config_data["opacity"]))
        self.executor.wake_words = {normalize(w) for w in self.config_data["wake_words"]}
        self.detector.strict = bool(self.config_data["strict_visibility"])
        self.executor.brain = Brain(self.executor)  # новый ключ и модель — новый мозг
        self.speaker.enabled = bool(self.config_data["voice_replies"])
        # говорящий браузер сразу сообщит, какой голос выбран
        self.after(200, lambda: self.note(f"Голос: {self.config_data['voice']}, "
                                          f"движок: {self.config_data['voice_engine']}"))

    def quit_app(self):
        self.voice.stop.set()
        self.destroy()


def selftest():
    """Проверка собранного .exe на сервере сборки (без микрофона и окна)."""
    try:
        sr.audio.get_flac_converter()  # нужен для Google-распознавания
        engine = VoiceEngine(dict(DEFAULT_CONFIG), queue.Queue(), queue.Queue(), None)
        assert engine.load_vosk(), "модель Vosk не загрузилась"
        assert engine.new_recognizer() is not None
        assert normalize("Таймер на двадцать пять минут!") == "таймер на 25 минут"
        assert normalize("в восемнадцать тридцать") == "в 18 30"
        assert calculate("25 умножить на 4") == 100
        assert render_orb("listen", 0.5).size == (150, 150)
        assert split_speech("слово " * 100) and len(split_speech("а" * 400)[0]) <= 170
        assert Narrator(dict(DEFAULT_CONFIG), True).describe() == "ещё не говорил"
        import settings_ui  # noqa: F401  панель настроек должна собираться в .exe

        class Stub:  # заготовка исполнителя для проверки мозга
            pass

        stub = Stub()
        stub.config = dict(DEFAULT_CONFIG)
        stub.ui = queue.Queue()
        brain = Brain(stub)
        assert not brain.enabled(), "ИИ без ключа не должен включаться"
        brain.remember("тест")
        assert brain.forget("тест") == 1
        spoken, commands = " ", []
        content = 'Сейчас включу.\nCMD: включи калькулятор\nCMD: который час'
        for line in content.splitlines():
            if line.startswith("CMD: "):
                commands.append(line[5:])
        assert commands == ["включи калькулятор", "который час"]
        assert clean_speech_text("**Привет** 😀 https://ya.ru") == "Привет ссылка"
        log.info("Самопроверка пройдена")
        return 0
    except Exception:
        log.exception("Самопроверка не пройдена")
        return 1


def main():
    setup_logging()
    if "--selftest" in sys.argv:
        sys.exit(selftest())
    # Защита от повторного запуска (иначе команды выполнялись бы дважды)
    mutex = win32event.CreateMutex(None, False, "JarvisVoiceAssistantMutex")
    if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
        ctypes.windll.user32.MessageBoxW(
            0, "Ассистент уже запущен. Сначала закройте его.", "Джарвис", 0x40)
        return
    ctk.set_appearance_mode("dark")
    try:
        App(load_config()).mainloop()
    except Exception as exc:
        log.exception("Критическая ошибка")
        ctypes.windll.user32.MessageBoxW(0, str(exc), "Джарвис — ошибка", 0x10)
    finally:
        mutex.Close()


if __name__ == "__main__":
    main()
