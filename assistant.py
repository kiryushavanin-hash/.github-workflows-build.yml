# -*- coding: utf-8 -*-
"""
Голосовой ассистент «Джарвис» для Windows 10/11.

Потоки:
    главный      — GUI (customtkinter) и проверка активного окна;
    listener     — непрерывно пишет фразы с микрофона;
    recognizer   — переводит аудио в текст (Google или Vosk);
    executor     — разбирает и выполняет команды;
    speaker      — озвучивает ответы (Windows SAPI).
Tkinter не потокобезопасен, поэтому фоновые потоки не трогают виджеты,
а кладут сообщения в очередь ui_queue.
"""

import ctypes
import json
import logging
import os
import queue
import re
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus

if sys.platform != "win32":
    sys.exit("Эта программа работает только в Windows.")

try:
    import winreg
    import customtkinter as ctk
    import psutil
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
    from win32com.shell import shell, shellcon
except ImportError as exc:
    message = f"Не установлена библиотека: {exc.name}\n\npip install -r requirements.txt"
    ctypes.windll.user32.MessageBoxW(0, message, "Джарвис", 0x10)
    sys.exit(1)

from skills import (BASE_DIR, Skills, calculate, confirmed_action, press_combo,
                    words_to_numbers)

# Внутри .exe вшитые файлы (модель Vosk) распаковываются в sys._MEIPASS
RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))
CONFIG_PATH = BASE_DIR / "config.json"

DEFAULT_CONFIG = {
    "wake_words": ["джарвис", "жарвис", "джервис", "jarvis", "компьютер"],
    # "google" — точнее, нужен интернет; "vosk" — оффлайн, нужна папка модели
    "engine": "google",
    "vosk_model_path": "model",
    "microphone_index": None,
    "voice_replies": True,
    # True  — окно видно ТОЛЬКО на рабочем столе и в Проводнике;
    # False — прячется лишь для браузеров, плееров, игр и полного экрана
    "strict_visibility": True,
    "opacity": 0.92,
    "browser": "chrome",          # chrome / msedge / firefox
    "dota_path": "",              # пусто = запуск через Steam
    "city": "Москва",             # город для прогноза погоды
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


def setup_logging():
    handlers = [logging.FileHandler(BASE_DIR / "assistant.log", encoding="utf-8")]
    if sys.stdout:  # при запуске через pythonw.exe консоли нет
        handlers.append(logging.StreamHandler(sys.stdout))
    logging.basicConfig(level=logging.INFO, handlers=handlers,
                        format="%(asctime)s %(levelname)s [%(threadName)s] %(message)s")


def load_config():
    config = dict(DEFAULT_CONFIG)
    try:
        if CONFIG_PATH.exists():
            config.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8-sig")))
        else:
            CONFIG_PATH.write_text(json.dumps(config, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
    except (OSError, ValueError, TypeError) as exc:
        log.error("Ошибка config.json, использую настройки по умолчанию: %s", exc)
    return config


def normalize(text):
    text = text.lower().replace("ё", "е")
    text = re.sub(r"[^\w\s+*/.,:%×÷\-]", " ", text)
    text = re.sub(r"(?<!\d)[.,:]|[.,:](?!\d)", " ", text)  # «18:30» и «2,5» остаются
    text = re.sub(r"(?<=[^\W\d])-|-(?=[^\W\d])", " ", text)
    return words_to_numbers(" ".join(text.split()))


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
        """Окно перекрывает весь монитор, включая область панели задач."""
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
            # Диалоги копирования, свойств файла и т.п.
            if process == "explorer.exe" and cls in {"#32770", "OperationStatusWindow"}:
                return True
            if self.strict:
                return False
            title = win32gui.GetWindowText(hwnd).lower()
            return not (process in HIDE_PROCESSES or any(t in title for t in HIDE_TITLES))
        except win32gui.error:
            return None  # окно успело закрыться


# ───────────────────────── Озвучка ─────────────────────────

class Speaker(threading.Thread):
    def __init__(self, enabled):
        super().__init__(daemon=True, name="speaker")
        self.enabled = enabled
        self.queue = queue.Queue()
        self.busy = threading.Event()
        self.finished_at = 0.0

    def say(self, text):
        if self.enabled:
            self.busy.set()
            self.queue.put(text)

    def run(self):
        pythoncom.CoInitialize()  # COM нужно инициализировать в каждом потоке
        try:
            voice = win32com.client.Dispatch("SAPI.SpVoice")
            for token in voice.GetVoices():
                if "russian" in token.GetDescription().lower():
                    voice.Voice = token
                    break
        except Exception:
            log.exception("Синтез речи недоступен")
            self.enabled = False
            self.busy.clear()
            return
        while True:
            text = self.queue.get()
            try:
                voice.Speak(text)
            except Exception:
                log.exception("Ошибка озвучки")
            if self.queue.empty():
                self.finished_at = time.monotonic()
                self.busy.clear()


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

    def reply(self, text):
        self.last_reply = text
        log.info("Ответ: %s", text)
        self.ui.put(("log", "Джарвис", text))
        self.speaker.say(text)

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

    def strip_wake_word(self, text):
        """Ключевое слово ищем только в начале фразы: иначе «выключи компьютер»
        само по себе считалось бы обращением к ассистенту."""
        words = text.split()
        for i, word in enumerate(words[:2]):
            if word in self.wake_words:
                return True, " ".join(words[i + 1:])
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
            return

        self.ui.put(("log", "Вы", text))
        if woke and not command:
            self.awaiting_until = time.monotonic() + 8
            self.reply("Слушаю.")
            return
        self.awaiting_until = 0

        # «включи браузер и открой ютуб» → две части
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
        else:
            self.reply("Не понимаю эту команду.")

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

        # Папки проверяются до сайтов и программ: «открой папку Google»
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
    """Два потока: запись не останавливается, пока идёт распознавание."""

    def __init__(self, config, ui_queue, command_queue, speaker):
        self.config = config
        self.ui = ui_queue
        self.commands = command_queue
        self.speaker = speaker
        self.audio = queue.Queue(maxsize=5)
        self.stop = threading.Event()
        self.paused = threading.Event()
        self.recognizer = sr.Recognizer()
        self.recognizer.pause_threshold = 0.7
        self.recognizer.operation_timeout = 10
        self.vosk_model = None

    def start(self):
        threading.Thread(target=self.listen_loop, daemon=True, name="listener").start()
        threading.Thread(target=self.recognize_loop, daemon=True, name="recognizer").start()

    def status(self, text, color="#22d3ee"):
        self.ui.put(("status", text, color))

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
            # Vosk не открывает пути с кириллицей (имя пользователя в %TEMP%),
            # поэтому переходим в папку и передаём только имя модели
            os.chdir(path.parent)
            self.vosk_model = Model(path.name)
            return True
        except Exception:
            log.exception("Не удалось загрузить модель Vosk")
            return False
        finally:
            os.chdir(previous)

    def listen_loop(self):
        while not self.stop.is_set():
            try:
                with sr.Microphone(device_index=self.config["microphone_index"]) as source:
                    self.status("Калибровка микрофона…", "#fbbf24")
                    self.recognizer.adjust_for_ambient_noise(source, duration=1)
                    self.status("Слушаю…")
                    while not self.stop.is_set():
                        if self.paused.is_set() or self.speaker.busy.is_set():
                            # вычитываем поток, чтобы не накопился старый звук
                            source.stream.read(source.CHUNK)
                            continue
                        started = time.monotonic()
                        try:
                            audio = self.recognizer.listen(source, timeout=1,
                                                           phrase_time_limit=8)
                        except sr.WaitTimeoutError:
                            continue
                        # Не распознаём собственный голос ассистента
                        if (self.speaker.busy.is_set() or self.speaker.finished_at > started
                                or self.paused.is_set()):
                            continue
                        try:
                            self.audio.put_nowait(audio)
                        except queue.Full:
                            log.warning("Распознавание не успевает, фраза пропущена")
            except Exception as exc:
                # Нет микрофона, он отключён, занят или не установлен PyAudio
                log.error("Микрофон: %r", exc)
                self.status("Микрофон не найден. Повтор через 5 с", "#f87171")
                self.stop.wait(5)

    def recognize(self, audio):
        if self.config["engine"] == "vosk":
            if self.load_vosk():
                return self.recognize_vosk(audio)
            self.status("Нет модели Vosk — использую Google", "#fbbf24")
        try:
            return self.recognizer.recognize_google(audio, language="ru-RU")
        except (sr.RequestError, TimeoutError, OSError) as exc:
            log.warning("Google недоступен: %s", exc)
            if self.load_vosk():
                return self.recognize_vosk(audio)
            self.status("Нет связи с сервисом распознавания", "#f87171")
            return ""

    def recognize_vosk(self, audio):
        from vosk import KaldiRecognizer
        rec = KaldiRecognizer(self.vosk_model, 16000)
        rec.AcceptWaveform(audio.get_raw_data(convert_rate=16000, convert_width=2))
        return json.loads(rec.FinalResult()).get("text", "")

    def recognize_loop(self):
        while not self.stop.is_set():
            try:
                audio = self.audio.get(timeout=0.5)
            except queue.Empty:
                continue
            try:
                text = self.recognize(audio)
                if text:
                    self.status("Слушаю…")
                    self.commands.put(("voice", text))
            except sr.UnknownValueError:
                pass  # шум или неразборчивая речь
            except Exception:
                log.exception("Ошибка распознавания")


# ───────────────────────── Интерфейс ─────────────────────────

class App(ctk.CTk):
    WIDTH, HEIGHT = 370, 520
    BG, CARD, ACCENT = "#0b1020", "#141b31", "#22d3ee"

    def __init__(self, config):
        super().__init__(fg_color=self.BG)
        self.title("Джарвис")
        self.overrideredirect(True)  # окно без стандартной рамки
        self.attributes("-topmost", True)
        self.attributes("-alpha", float(config["opacity"]))

        self.ui_queue = queue.Queue()
        self.speaker = Speaker(config["voice_replies"])
        self.executor = CommandExecutor(config, self.ui_queue, self.speaker)
        self.voice = VoiceEngine(config, self.ui_queue, self.executor.queue, self.speaker)
        self.detector = VisibilityDetector(config["strict_visibility"])
        self.visible = True
        self.last_decision = None
        self.override = (True, 0)  # «покажись» / «скройся»: (видимость, до когда)
        self.status_color = self.ACCENT
        self.pulse = 0

        self.build_ui(config)
        self.place_window()

        self.speaker.start()
        self.executor.start()
        self.voice.start()
        self.after(100, self.process_queue)
        self.after(600, self.check_visibility)
        self.after(50, self.animate)

    def build_ui(self, config):
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=16, pady=(12, 0))
        title = ctk.CTkLabel(header, text="J A R V I S", text_color=self.ACCENT,
                             font=("Segoe UI", 18, "bold"))
        title.pack(side="left")
        ctk.CTkButton(header, text="✕", width=30, height=30, fg_color="transparent",
                      hover_color="#7f1d1d", command=self.quit_app).pack(side="right")
        for widget in (header, title):  # перетаскивание за заголовок
            widget.bind("<ButtonPress-1>", self.start_drag)
            widget.bind("<B1-Motion>", self.drag)

        self.canvas = ctk.CTkCanvas(self, width=150, height=110, bg=self.BG,
                                    highlightthickness=0)
        self.canvas.pack()
        self.status_label = ctk.CTkLabel(self, text="Запуск…", text_color="#94a3b8")
        self.status_label.pack()
        ctk.CTkLabel(self, text=f"Скажите «{config['wake_words'][0].title()}, открой калькулятор»",
                     text_color="#64748b", font=("Segoe UI", 11)).pack()

        self.log_box = ctk.CTkTextbox(self, fg_color=self.CARD, corner_radius=12,
                                      wrap="word", font=("Segoe UI", 12))
        self.log_box.pack(fill="both", expand=True, padx=16, pady=8)
        self.log_box.configure(state="disabled")

        self.confirm_frame = ctk.CTkFrame(self, fg_color="#3b1d24", corner_radius=12)
        self.confirm_label = ctk.CTkLabel(self.confirm_frame, text="")
        self.confirm_label.pack(pady=(6, 2))
        buttons = ctk.CTkFrame(self.confirm_frame, fg_color="transparent")
        buttons.pack(pady=(0, 8))
        for text, value, color in (("Да", "да", "#dc2626"), ("Нет", "нет", "#334155")):
            ctk.CTkButton(buttons, text=text, width=90, fg_color=color,
                          command=lambda v=value: self.executor.queue.put(("text", v))
                          ).pack(side="left", padx=4)

        self.bottom = ctk.CTkFrame(self, fg_color="transparent")
        self.bottom.pack(fill="x", padx=16, pady=(0, 14))
        self.entry = ctk.CTkEntry(self.bottom, placeholder_text="Команда текстом…")
        self.entry.pack(side="left", fill="x", expand=True)
        self.entry.bind("<Return>", self.send_text)
        self.pause_button = ctk.CTkButton(self.bottom, text="Пауза", width=80,
                                          command=self.toggle_pause)
        self.pause_button.pack(side="left", padx=(8, 0))

    def place_window(self):
        area = win32api.GetMonitorInfo(win32api.MonitorFromPoint((0, 0), 1))["Work"]
        scale = self._get_window_scaling()
        x = area[2] - int(self.WIDTH * scale) - 20
        y = max(area[1], area[3] - int(self.HEIGHT * scale) - 20)
        self.geometry(f"{self.WIDTH}x{self.HEIGHT}+{x}+{y}")

    def start_drag(self, event):
        self.drag_offset = (event.x_root - self.winfo_x(), event.y_root - self.winfo_y())

    def drag(self, event):
        dx, dy = self.drag_offset
        self.geometry(f"+{event.x_root - dx}+{event.y_root - dy}")

    def send_text(self, _event=None):
        text = self.entry.get().strip()
        if text:
            self.executor.queue.put(("text", text))
            self.entry.delete(0, "end")

    def toggle_pause(self):
        if self.voice.paused.is_set():
            self.voice.paused.clear()
            self.pause_button.configure(text="Пауза")
            self.set_status("Слушаю…", self.ACCENT)
        else:
            self.voice.paused.set()
            self.pause_button.configure(text="Слушать")
            self.set_status("Микрофон на паузе", "#64748b")

    def set_status(self, text, color):
        self.status_color = color
        self.status_label.configure(text=text)

    def append_log(self, who, text):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"{who}: {text}\n\n")
        # храним только последние строки, чтобы журнал не рос бесконечно
        if int(self.log_box.index("end-1c").split(".")[0]) > 200:
            self.log_box.delete("1.0", "50.0")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def process_queue(self):
        try:
            while True:
                kind, *data = self.ui_queue.get_nowait()
                if kind == "log":
                    self.append_log(*data)
                elif kind == "status" and not self.voice.paused.is_set():
                    self.set_status(*data)
                elif kind == "confirm":
                    if data[0]:
                        self.confirm_label.configure(text=data[0])
                        self.confirm_frame.pack(fill="x", padx=16, pady=(0, 8),
                                                before=self.bottom)
                    else:
                        self.confirm_frame.pack_forget()
                elif kind in ("show", "hide"):
                    self.override = (kind == "show", time.monotonic() + data[0])
                elif kind == "quit":
                    self.after(2000, self.quit_app)
        except queue.Empty:
            pass
        self.after(100, self.process_queue)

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
            self.pulse = (self.pulse + 1) % 40
            wave = abs(self.pulse - 20) / 20
            self.canvas.delete("all")
            for radius, width in ((34 + 14 * wave, 1), (30 + 6 * wave, 2)):
                self.canvas.create_oval(75 - radius, 55 - radius, 75 + radius, 55 + radius,
                                        outline=self.status_color, width=width)
            self.canvas.create_oval(55, 35, 95, 75, fill=self.status_color, outline="")
        self.after(50, self.animate)

    def quit_app(self):
        self.voice.stop.set()
        self.destroy()


def selftest():
    """Проверка собранного .exe на сервере сборки (без микрофона и окна)."""
    try:
        sr.audio.get_flac_converter()  # нужен для Google-распознавания
        engine = VoiceEngine(dict(DEFAULT_CONFIG), queue.Queue(), queue.Queue(), None)
        assert engine.load_vosk(), "модель Vosk не загрузилась"
        assert normalize("Таймер на двадцать пять минут!") == "таймер на 25 минут"
        assert normalize("в восемнадцать тридцать") == "в 18 30"
        assert calculate("25 умножить на 4") == 100
        import pyaudio  # noqa: F401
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
        ctypes.windll.user32.MessageBoxW(0, "Ассистент уже запущен.", "Джарвис", 0x40)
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
