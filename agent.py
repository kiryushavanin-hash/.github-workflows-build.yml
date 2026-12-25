# -*- coding: utf-8 -*-
"""Голос и ИИ-мозг Джарвиса.

Narrator — озвучка в порядке приоритета:
    edge   — нейроголоса Microsoft Edge (Дмитрий / Светлана);
    polly  — нейроголоса Amazon Polly через StreamElements (Максим / Татьяна);
    google — запасной голос Google;
    system — системный голос Windows (SAPI) с выбором по полу.
Первый сработавший движок и озвучивает фразу, остальные — резерв.
Brain    — свободные вопросы через OpenAI-совместимый API и долгая память.
"""

import asyncio
import ctypes
import json
import logging
import os
import queue
import re
import tempfile
import threading
import time
from collections import deque
from datetime import datetime
from urllib.error import HTTPError, URLError
from urllib.parse import quote
from urllib.request import Request, urlopen

import pythoncom
import win32com.client

from skills import BASE_DIR, HELP

log = logging.getLogger("jarvis")

MEMORY_PATH = BASE_DIR / "memory.json"
MCI_ALIAS = "jarvis_tts"
PLAYBACK = threading.Lock()     # MCI работает с одним файлом за раз
COOLDOWN = 120                  # секунд: сколько не пробуем упавший движок

GOOGLE_TTS = "https://translate.google.com/translate_tts?ie=UTF-8&client=tw-ob&tl=ru&q="
POLLY_TTS = "https://api.streamelements.com/kappa/v2/speech?voice={voice}&text={text}"
BROWSER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                 "(KHTML, like Gecko) Chrome/125.0 Safari/537.36")
EDGE_VOICES = {"male": "ru-RU-DmitryNeural", "female": "ru-RU-SvetlanaNeural"}
POLLY_VOICES = {"male": "Maxim", "female": "Tatyana"}
BASE_ORDER = {"auto": ("edge", "polly", "google", "system"),
              "edge": ("edge", "system"), "polly": ("polly", "system"),
              "google": ("google", "system"), "system": ("system",)}
ENGINES = ("edge", "polly", "google", "system")


def _mci(command):
    return ctypes.windll.winmm.mciSendStringW(command, None, 0, None)


def clean_speech_text(text):
    """Убираем markdown, ссылки и эмодзи, чтобы голос не читал их вслух."""
    text = re.sub(r"https?://\S+", "ссылка", text)
    text = re.sub(r"[*#`_>|~]", "", text)
    text = re.sub("[\U0001F000-\U0001FAFF\u2600-\u27BF\uFE0F]", "", text)
    return " ".join(text.split())[:600]


def split_speech(text, limit=170):
    """Режем длинную фразу на куски по словам (ограничение онлайн-голосов)."""
    chunks, current = [], ""
    for word in text.split():
        if len(current) + len(word) + 1 > limit:
            chunks.append(current)
            current = word
        else:
            current = f"{current} {word}".strip()
    if current:
        chunks.append(current)
    return chunks or [text]


def list_sapi_voices():
    """Описания установленных голосов Windows для списка в настройках."""
    names = []
    try:
        pythoncom.CoInitialize()
        tokens = win32com.client.Dispatch("SAPI.SpVoice").GetVoices()
        for index in range(tokens.Count):
            token = tokens.Item(index)
            try:
                gender = str(token.GetAttribute("Gender") or "")
            except Exception:
                gender = ""
            names.append(f"{token.GetDescription()} — {gender or 'пол неизвестен'}")
    except Exception:
        log.exception("Не удалось получить список голосов SAPI")
    return names


class Narrator(threading.Thread):
    """Озвучка в отдельном потоке, чтобы не задерживать интерфейс."""

    def __init__(self, config, enabled):
        super().__init__(daemon=True, name="speaker")
        self.config = config
        self.enabled = enabled
        self.queue = queue.Queue()
        self.busy = threading.Event()
        self.finished_at = 0.0
        self.last_error = ""
        self.engine_used = ""
        self._failed = {}          # движок → время, до которого не пробуем
        self._sapi = None
        self._sapi_key = None
        self._path = os.path.join(tempfile.gettempdir(), f"jarvis_tts_{os.getpid()}.mp3")

    # — Очередь фраз —

    def say(self, text):
        text = (text or "").strip()
        if self.enabled and text:
            self.busy.set()
            self.queue.put(text)

    def stop(self):
        """Замолчать: очистить очередь и оборвать текущую фразу."""
        while not self.queue.empty():
            try:
                self.queue.get_nowait()
            except queue.Empty:
                break
        if PLAYBACK.acquire(timeout=0.05):
            try:
                _mci(f"stop {MCI_ALIAS}")
                _mci(f"close {MCI_ALIAS}")
            finally:
                PLAYBACK.release()
        if self._sapi is not None:
            try:
                self._sapi.Speak("", 3)  # асинхронно + очистить очередь SAPI
            except Exception:
                log.exception("Не удалось остановить системный голос")
        self.finished_at = time.monotonic()
        self.busy.clear()

    def reset_failures(self):
        self._failed.clear()

    def run(self):
        pythoncom.CoInitialize()  # COM нужно инициализировать в каждом потоке
        self._sapi = self._init_sapi()
        while True:
            text = self.queue.get()
            try:
                self.speak(text)
            except Exception:
                log.exception("Ошибка озвучки")
            if self.queue.empty():
                self.finished_at = time.monotonic()
                self.busy.clear()

    # — Системный голос (запасной) —

    @staticmethod
    def _init_sapi():
        try:
            voice = win32com.client.Dispatch("SAPI.SpVoice")
            voice.Rate = 1
            voice.Volume = 100
            return voice
        except Exception:
            log.exception("Системный голос недоступен")
            return None

    def _gender(self):
        value = str(self.config.get("voice_gender", "male")).lower()
        return "female" if value.startswith("fem") or value == "женский" else "male"

    def _select_sapi_voice(self):
        """Берём голос из настроек, иначе русский нужного пола."""
        key = (self.config.get("sapi_voice", ""), self._gender())
        if key == self._sapi_key or self._sapi is None:
            return
        wanted, gender = key
        tokens = self._sapi.GetVoices()
        items = []
        try:
            for index in range(tokens.Count):
                token = tokens.Item(index)
                try:
                    voice_gender = str(token.GetAttribute("Gender") or "").lower()
                except Exception:
                    voice_gender = ""
                try:
                    language = str(token.GetAttribute("Language") or "").lower()
                except Exception:
                    language = ""
                items.append((token, token.GetDescription(), voice_gender, language))
        except Exception:
            log.exception("Не удалось прочитать голоса SAPI")
        chosen = next((token for token, desc, *_ in items if desc == wanted), None)
        if chosen is None and items:
            russian = [item for item in items if "russian" in item[1].lower()
                       or "804" in item[3] or "419" in item[3] or "ru" in item[1].lower()]
            pool = russian or items
            chosen = next((item[0] for item in pool if item[2] == gender), pool[0][0])
        if chosen is not None:
            try:
                self._sapi.Voice = chosen
            except Exception:
                log.exception("Не удалось выбрать голос SAPI")
        self._sapi_key = key
        log.info("Системный голос: %s", chosen.GetDescription() if chosen is not None else "?")

    def _speak_system(self, text):
        if self._sapi is None:
            self._sapi = self._init_sapi()
        if self._sapi is None:
            raise RuntimeError("в Windows не найден голос SAPI")
        self._select_sapi_voice()
        self._sapi.Speak(text)

    # — Онлайн-голоса —

    def _candidates(self):
        mode = str(self.config.get("voice_engine", "auto")).lower()
        order = BASE_ORDER.get(mode, BASE_ORDER["auto"])
        # у голоса Google нет мужского варианта: в режиме «авто» не подставляем
        # его вместо выбранного мужского, а идём к системному голосу
        if mode == "auto" and self._gender() == "male":
            order = tuple(engine for engine in order if engine != "google")
        now = time.monotonic()
        return [engine for engine in order
                if engine == "system" or now >= self._failed.get(engine, 0)]

    def _note_failure(self, engine, exc):
        self.last_error = f"{engine}: {exc!r}"
        self._failed[engine] = time.monotonic() + COOLDOWN
        log.warning("Голос «%s» недоступен: %r", engine, exc)

    def speak(self, text):
        for engine in self._candidates():
            try:
                getattr(self, f"_speak_{engine}")(text)
                self.engine_used = engine
                log.info("Озвучено через %s: %.60s", engine, text)
                return
            except Exception as exc:
                self._note_failure(engine, exc)
        log.error("Ни один голос не сработал. %s", self.last_error)

    def _speak_edge(self, text):
        import edge_tts  # импорт здесь: без библиотеки программа всё равно работает

        async def save():
            talk = edge_tts.Communicate(clean_speech_text(text),
                                        EDGE_VOICES[self._gender()],
                                        rate=str(self.config.get("voice_rate", "+0%")))
            await asyncio.wait_for(talk.save(self._path), 15)

        policy = getattr(asyncio, "WindowsSelectorEventLoopPolicy", None)
        if policy:
            asyncio.set_event_loop_policy(policy())  # надёжнее для aiohttp
        asyncio.run(save())
        if os.path.getsize(self._path) < 1000:
            raise RuntimeError("сервис вернул пустой звук")
        self._play_mp3(self._path)

    def _speak_polly(self, text):
        for chunk in split_speech(clean_speech_text(text)):
            url = POLLY_TTS.format(voice=POLLY_VOICES[self._gender()], text=quote(chunk))
            request = Request(url, headers={"User-Agent": BROWSER_AGENT})
            with urlopen(request, timeout=12) as response:
                data = response.read()
            if len(data) < 1000 or data[:1] not in (b"ID3", b"\xff"):
                raise RuntimeError("сервис вернул не аудио")
            with open(self._path, "wb") as file:
                file.write(data)
            self._play_mp3(self._path)

    def _speak_google(self, text):
        for chunk in split_speech(clean_speech_text(text)):
            request = Request(GOOGLE_TTS + quote(chunk), headers={"User-Agent": BROWSER_AGENT})
            with urlopen(request, timeout=10) as response:
                data = response.read()
            if len(data) < 1000:
                raise RuntimeError("сервис вернул пустой звук")
            with open(self._path, "wb") as file:
                file.write(data)
            self._play_mp3(self._path)

    def _play_mp3(self, path):
        with PLAYBACK:
            _mci(f"close {MCI_ALIAS}")
            error = _mci(f'open "{path}" type mpegvideo alias {MCI_ALIAS}')
            if error:
                raise RuntimeError(f"проигрыватель Windows не открыл файл (код {error})")
            try:
                _mci(f"play {MCI_ALIAS} wait")
            finally:
                _mci(f"close {MCI_ALIAS}")

    # — Проверка из окна настроек —

    def test(self, engine, done):
        """Пробует движок в отдельном потоке: done(успех, сообщение)."""
        def run():
            started = time.monotonic()
            self._failed.pop(engine, None)
            try:
                getattr(self, f"_speak_{engine}")("Проверка голоса. Джарвис на связи.")
                done(True, f"«{engine}» работает, {time.monotonic() - started:.1f} с")
            except Exception as exc:
                self._note_failure(engine, exc)
                done(False, f"«{engine}»: ошибка — {exc}")  # текст ошибки виден в окне
        threading.Thread(target=run, daemon=True, name="voice-test").start()

    def describe(self):
        names = {"edge": "нейроголос Edge", "polly": "голос Polly",
                 "google": "голос Google", "system": "системный голос Windows",
                 "": "ещё не говорил"}
        return names.get(self.engine_used, self.engine_used)


class Brain:
    """Свободные вопросы к LLM и память о пользователе.

    Работает с любым OpenAI-совместимым API: OpenRouter, OpenAI, локальный Ollama.
    Модель может сама вызвать команду ассистента строкой «CMD: …».
    """

    MAX_STEPS = 3

    def __init__(self, executor):
        self.ex = executor
        config = executor.config.get("llm") or {}
        self.base_url = str(config.get("base_url", "")).rstrip("/")
        self.api_key = str(config.get("api_key", "")).strip()
        self.model = str(config.get("model", "")).strip()
        self.temperature = float(config.get("temperature", 0.4))
        self.history = deque(maxlen=12)
        self.memory = self._load()

    def enabled(self):
        return bool(self.base_url and self.api_key and self.model)

    # — Долгая память: список фактов в memory.json —

    @staticmethod
    def _load():
        try:
            facts = json.loads(MEMORY_PATH.read_text(encoding="utf-8"))
            return [str(f) for f in facts][-50:]
        except (OSError, ValueError, TypeError):
            return []

    def _save(self):
        try:
            MEMORY_PATH.write_text(json.dumps(self.memory, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
        except OSError as exc:
            log.error("Не удалось сохранить память: %s", exc)

    def remember(self, fact):
        fact = fact.strip()
        if fact and fact not in self.memory:
            self.memory.append(fact)
            self.memory = self.memory[-50:]
            self._save()

    def forget(self, part):
        part = part.strip()
        found = [f for f in self.memory if part in f]
        self.memory = [f for f in self.memory if f not in found]
        if found:
            self._save()
        return len(found)

    # — Запрос к модели —

    def system_prompt(self):
        facts = "\n".join(f"- {fact}" for fact in self.memory) or "- пока ничего"
        return (
            "Ты — Джарвис, голосовой помощник в Windows. Отвечай по-русски, кратко и по "
            "делу: одно-три предложения, без markdown, списков и эмодзи, потому что ответ "
            "будет произнесён вслух.\n"
            f"Сейчас {datetime.now():%d.%m.%Y %H:%M}.\n"
            "Ты можешь сам выполнить действие на этом компьютере: напиши отдельной строкой "
            "«CMD: команда» обычными словами, как её сказал бы пользователь. "
            f"Не больше {self.MAX_STEPS} таких строк за ответ, затем короткое пояснение.\n"
            "Доступные команды:\n" + HELP + "\n"
            "Если данных не хватает, скажи об этом, не выдумывай факты о пользователе.\n"
            "Что ты помнишь о пользователе:\n" + facts
        )

    def ask(self, text):
        """Возвращает (что сказать вслух, список команд для выполнения)."""
        messages = [{"role": "system", "content": self.system_prompt()}]
        messages += list(self.history)
        messages.append({"role": "user", "content": text})
        content = self._request(messages)
        self.history.append({"role": "user", "content": text})
        self.history.append({"role": "assistant", "content": content})

        commands, spoken = [], []
        for line in content.splitlines():
            match = re.match(r"\s*(?:cmd|команда)\s*:\s*(.+)", line, re.IGNORECASE)
            if match:
                commands.append(match.group(1).strip())
            else:
                spoken.append(line)
        return " ".join(" ".join(spoken).split()), commands[:self.MAX_STEPS]

    def _request(self, messages):
        body = json.dumps({
            "model": self.model, "messages": messages,
            "temperature": self.temperature, "max_tokens": 500,
        }).encode("utf-8")
        request = Request(f"{self.base_url}/chat/completions", data=body, headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}",
            "X-Title": "Jarvis Assistant",
        })
        try:
            with urlopen(request, timeout=30) as response:
                data = json.load(response)
            return data["choices"][0]["message"]["content"].strip()
        except HTTPError as exc:
            detail = exc.read().decode("utf-8", "replace")[:200]
            raise BrainError(f"HTTP {exc.code}: {detail}") from exc
        except URLError as exc:
            raise BrainError(f"нет связи: {exc.reason}") from exc
        except (TimeoutError, ValueError, KeyError, IndexError, TypeError, OSError) as exc:
            raise BrainError(str(exc)) from exc


class BrainError(RuntimeError):
    """ИИ недоступен: нет связи, неверный ключ или модель."""
