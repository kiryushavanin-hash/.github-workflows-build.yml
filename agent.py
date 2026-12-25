# -*- coding: utf-8 -*-
"""Голос и ИИ-мозг Джарвиса.

Narrator — озвучка: нейроголоса Microsoft Edge (edge-tts) через интернет,
при неудаче — системный голос Windows (SAPI).
Brain    — свободные вопросы через OpenAI-совместимый API и долгая память.
"""

import asyncio
import ctypes
import json
import logging
import os
import queue
import re
import sys
import tempfile
import threading
import time
from collections import deque
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

import pythoncom
import win32com.client

from skills import BASE_DIR, HELP

log = logging.getLogger("jarvis")

MEMORY_PATH = BASE_DIR / "memory.json"
MCI_ALIAS = "jarvis_tts"
EDGE_RETRY_DELAY = 120  # секунд: после сбоя нейроголоса пробуем системный


class BrainError(RuntimeError):
    """ИИ недоступен: нет связи, неверный ключ или модель."""


def _mci(command):
    return ctypes.windll.winmm.mciSendStringW(command, None, 0, None)


def clean_speech_text(text):
    """Убираем markdown, ссылки и эмодзи, чтобы голос не читал их вслух."""
    text = re.sub(r"https?://\S+", "ссылка", text)
    text = re.sub(r"[*#`_>|~]", "", text)
    text = re.sub("[\U0001F000-\U0001FAFF\u2600-\u27BF\uFE0F]", "", text)
    return " ".join(text.split())[:600]


class Narrator(threading.Thread):
    """Озвучка в отдельном потоке, чтобы не задерживать интерфейс."""

    def __init__(self, config, enabled):
        super().__init__(daemon=True, name="speaker")
        self.enabled = enabled
        self.config = config
        self.queue = queue.Queue()
        self.busy = threading.Event()
        self.edge_retry_at = 0.0
        self._sapi = None
        self._path = os.path.join(tempfile.gettempdir(), f"jarvis_tts_{os.getpid()}.mp3")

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
        _mci(f"stop {MCI_ALIAS}")
        _mci(f"close {MCI_ALIAS}")
        if self._sapi is not None:
            try:
                self._sapi.Speak("", 3)  # асинхронно + очистить очередь SAPI
            except Exception:
                log.exception("Не удалось остановить системный голос")
        self.busy.clear()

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
                self.busy.clear()

    @staticmethod
    def _init_sapi():
        """Русский системный голос — запасной вариант без интернета."""
        try:
            voice = win32com.client.Dispatch("SAPI.SpVoice")
            russian = [t for t in voice.GetVoices()
                       if "russian" in t.GetDescription().lower()]
            if russian:
                voice.Voice = russian[0]
            voice.Rate = 1
            voice.Volume = 100
            return voice
        except Exception:
            log.exception("Системный голос недоступен")
            return None

    def speak(self, text):
        engine = str(self.config.get("voice_engine", "auto")).lower()
        if engine in ("auto", "edge") and time.monotonic() >= self.edge_retry_at:
            try:
                self._speak_edge(text)
                return
            except Exception as exc:
                log.warning("Нейроголос недоступен (%r), перехожу на системный", exc)
                self.edge_retry_at = time.monotonic() + EDGE_RETRY_DELAY
        if self._sapi is not None:
            self._sapi.Speak(text)
        else:
            log.error("Озвучка невозможна: нет ни нейроголоса, ни системного голоса")

    def _speak_edge(self, text):
        import edge_tts  # импорт здесь: без библиотеки программа всё равно работает

        async def save():
            talk = edge_tts.Communicate(clean_speech_text(text),
                                        self.config.get("voice", "ru-RU-DmitryNeural"),
                                        rate=str(self.config.get("voice_rate", "+0%")))
            await talk.save(self._path)

        asyncio.run(save())
        _mci(f"close {MCI_ALIAS}")
        error = _mci(f'open "{self._path}" type mpegvideo alias {MCI_ALIAS}')
        if error:
            raise OSError(f"проигрыватель Windows не открыл файл (код {error})")
        try:
            _mci(f"play {MCI_ALIAS} wait")  # блокирует поток до конца фразы
        finally:
            _mci(f"close {MCI_ALIAS}")


class Brain:
    """Свободные вопросы к LLM и память о пользователе.

    Работает с любым OpenAI-совместимым API: OpenRouter, OpenAI, локальный Ollama.
    Модель может сама вызвать команду ассистента строкой «CMD: …»; такие команды
    проходят тот же разбор, что и голос, а опасные всё равно требуют «да».
    """

    MAX_STEPS = 3

    def __init__(self, executor):
        self.ex = executor
        config = executor.config.get("llm") or {}
        self.base_url = str(config.get("base_url", "")).rstrip("/")
        self.api_key = str(config.get("api_key", "")).strip()
        self.model = str(config.get("model", "")).strip()
        self.temperature = float(config.get("temperature", 0.4))
        self.history = deque(maxlen=12)  # последние реплики диалога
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
