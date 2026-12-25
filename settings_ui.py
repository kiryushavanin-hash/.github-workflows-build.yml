# -*- coding: utf-8 -*-
"""Окно настроек Джарвиса поверх основного окна.

Голос и пол, скорость речи, таймаут диалога, окно, ИИ, город, слова обращения,
проверка каждого голосового движка и журнал с кнопкой копирования.
"""

import os
import customtkinter as ctk

BG, CARD, BORDER = "#0a0e1a", "#131a2c", "#232d47"
TEXT, MUTED, ACCENT = "#eef2ff", "#7c89a8", "#4f8cff"
DANGER, OK = "#f87171", "#4ade80"

ENGINES = {"Авто: нейроголос, затем запасные": "auto",
           "Нейроголос Edge": "edge", "Голос Polly": "polly",
           "Голос Google": "google", "Системный голос Windows": "system"}
GENDERS = {"Мужской": "male", "Женский": "female"}
TESTS = (("Нейроголос", "edge"), ("Polly", "polly"),
         ("Google", "google"), ("Системный", "system"))


def build_settings_panel(app, save_config, log_path, sapi_voices):
    """Создаёт панель настроек и вешает на app: settings_overlay, refresh_settings."""
    frame = ctk.CTkFrame(app, fg_color=BG, corner_radius=0)
    sapi_values = ["Авто по полу"] + list(sapi_voices)

    top = ctk.CTkFrame(frame, fg_color="transparent")
    top.pack(fill="x", padx=18, pady=(14, 4))
    ctk.CTkLabel(top, text="Настройки", text_color=TEXT,
                 font=("Segoe UI Semibold", 20)).pack(side="left")
    ctk.CTkButton(top, text="✓ Готово", width=92, height=32, corner_radius=16,
                  fg_color=ACCENT, hover_color="#3b7ae0", text_color="#06121f",
                  font=("Segoe UI Semibold", 12),
                  command=lambda: frame.place_forget()).pack(side="right")

    body = ctk.CTkScrollableFrame(frame, fg_color="transparent",
                                  scrollbar_button_color=BORDER)
    body.pack(fill="both", expand=True, padx=10, pady=(0, 8))

    def menu_style():
        # у CTkOptionMenu нет border_color, у CTkEntry — параметров списка
        return {"fg_color": CARD, "button_color": CARD, "button_hover_color": BORDER,
                "dropdown_fg_color": CARD, "text_color": TEXT, "font": ("Segoe UI", 12)}

    def card(title):
        block = ctk.CTkFrame(body, fg_color=CARD, corner_radius=14)
        block.pack(fill="x", padx=4, pady=6)
        ctk.CTkLabel(block, text=title, text_color=TEXT, anchor="w",
                     font=("Segoe UI Semibold", 13)).pack(fill="x", padx=14, pady=(10, 4))
        return block

    def hint(parent, text):
        ctk.CTkLabel(parent, text=text, text_color=MUTED, justify="left", wraplength=320,
                     font=("Segoe UI", 11)).pack(fill="x", padx=14, pady=(0, 8))

    def entry(parent, placeholder=""):
        widget = ctk.CTkEntry(parent, height=34, corner_radius=10, fg_color=CARD,
                              border_color=BORDER, text_color=TEXT, font=("Segoe UI", 12),
                              placeholder_text=placeholder)
        widget.pack(fill="x", padx=14, pady=(0, 8))
        return widget

    def small_button(parent, title, command, width=86):
        return ctk.CTkButton(parent, text=title, height=30, corner_radius=10, width=width,
                             fg_color=BORDER, hover_color="#2f3b5c", text_color=TEXT,
                             font=("Segoe UI", 11), command=command)

    # — Голос —
    block = card("Голос")
    engine_menu = ctk.CTkOptionMenu(block, values=list(ENGINES), **menu_style())
    engine_menu.pack(fill="x", padx=14, pady=(0, 8))
    gender_menu = ctk.CTkOptionMenu(block, values=list(GENDERS), **menu_style())
    gender_menu.pack(fill="x", padx=14, pady=(0, 8))
    sapi_menu = ctk.CTkOptionMenu(block, values=sapi_values, **menu_style())
    sapi_menu.pack(fill="x", padx=14, pady=(0, 6))
    hint(block, "Голос Windows пригодится, если интернета нет. Мужской голос Windows "
                "есть не во всех версиях: при необходимости добавьте русский язык "
                "в параметрах Windows.")
    rate_row = ctk.CTkFrame(block, fg_color="transparent")
    rate_row.pack(fill="x", padx=14, pady=(0, 6))
    ctk.CTkLabel(rate_row, text="Скорость речи", text_color=MUTED,
                 font=("Segoe UI", 11)).pack(side="left")
    rate_value = ctk.CTkLabel(rate_row, text="+0%", text_color=TEXT,
                              font=("Segoe UI Semibold", 11))
    rate_value.pack(side="right")

    def on_rate(value):
        rate_value.configure(text=f"{int(value):+d}%")

    rate_slider = ctk.CTkSlider(block, from_=-25, to=35, number_of_steps=12,
                                button_color=ACCENT, progress_color=ACCENT, fg_color=BORDER,
                                command=on_rate)
    rate_slider.pack(fill="x", padx=14, pady=(0, 8))
    replies_switch = ctk.CTkSwitch(block, text="Озвучивать ответы", text_color=TEXT,
                                   progress_color=ACCENT, font=("Segoe UI", 12))
    replies_switch.pack(anchor="w", padx=14, pady=(0, 8))

    test_row = ctk.CTkFrame(block, fg_color="transparent")
    test_row.pack(fill="x", padx=10, pady=(0, 4))
    result = ctk.CTkLabel(block, text="Проверка покажет, какой голос звучит и почему "
                                      "не работают остальные.", text_color=MUTED,
                          justify="left", wraplength=320, font=("Segoe UI", 11))
    result.pack(fill="x", padx=14, pady=(2, 10))

    def show_result(ok, text):
        # ответ приходит из потока проверки, поэтому идём через очередь окна
        app.ui_queue.put(("call", lambda: result.configure(
            text=text, text_color=OK if ok else DANGER)))

    def run_test(engine):
        result.configure(text=f"Проверяю «{engine}»…", text_color=MUTED)
        app.speaker.test(engine, show_result)

    for title, engine in TESTS:
        small_button(test_row, title, lambda e=engine: run_test(e)).pack(side="left", padx=3)

    # — Диалог и окно —
    block = card("Диалог и окно")
    dialog_row = ctk.CTkFrame(block, fg_color="transparent")
    dialog_row.pack(fill="x", padx=14, pady=(0, 6))
    ctk.CTkLabel(dialog_row, text="Ждать продолжение диалога", text_color=MUTED,
                 font=("Segoe UI", 11)).pack(side="left")
    dialog_value = ctk.CTkLabel(dialog_row, text="25 с", text_color=TEXT,
                                font=("Segoe UI Semibold", 11))
    dialog_value.pack(side="right")

    def on_dialog(value):
        dialog_value.configure(text=f"{int(value)} с")

    dialog_slider = ctk.CTkSlider(block, from_=10, to=60, number_of_steps=10,
                                  button_color=ACCENT, progress_color=ACCENT, fg_color=BORDER,
                                  command=on_dialog)
    dialog_slider.pack(fill="x", padx=14, pady=(0, 6))
    hint(block, "После слова «Джарвис» команды можно говорить без имени. Если ассистент "
                "не понял фразу и ИИ не подключён, он сам возвращается в ожидание.")
    strict_switch = ctk.CTkSwitch(block, text="Только на рабочем столе и в Проводнике",
                                  progress_color=ACCENT, text_color=TEXT,
                                  font=("Segoe UI", 12))
    strict_switch.pack(anchor="w", padx=14, pady=(0, 8))
    hint(block, "Выключите, чтобы окно оставалось поверх обычных программ "
                "и пряталось только в браузерах, играх и на полном экране.")
    alpha_row = ctk.CTkFrame(block, fg_color="transparent")
    alpha_row.pack(fill="x", padx=14, pady=(0, 6))
    ctk.CTkLabel(alpha_row, text="Прозрачность", text_color=MUTED,
                 font=("Segoe UI", 11)).pack(side="left")
    alpha_value = ctk.CTkLabel(alpha_row, text="96%", text_color=TEXT,
                               font=("Segoe UI Semibold", 11))
    alpha_value.pack(side="right")

    def on_alpha(value):
        alpha_value.configure(text=f"{int(value * 100)}%")

    alpha_slider = ctk.CTkSlider(block, from_=0.6, to=1.0, number_of_steps=8,
                                 button_color=ACCENT, progress_color=ACCENT,
                                 fg_color=BORDER, command=on_alpha)
    alpha_slider.pack(fill="x", padx=14, pady=(0, 10))

    # — Печать под диктовку —
    block = card("Печать под диктовку")
    hint(block, "Скажите «Джарвис, печатай в блокноте» или «печатай в ворде» — текст "
                "будет печататься в открытое окно. Знаки: «точка», «запятая», "
                "«вопросительный знак», «с новой строки». Закончить: «стоп».")
    hint(block, "Нужна оффлайн-модель распознавания: папка model рядом с программой.")

    # — ИИ —
    block = card("ИИ для свободных вопросов")
    key_entry = entry(block, "Ключ API: sk-or-v1-…")
    key_entry.configure(show="•")
    model_entry = entry(block, "Модель: meta-llama/llama-3.3-70b-instruct:free")
    base_entry = entry(block, "Адрес API: https://openrouter.ai/api/v1")
    hint(block, "Бесплатный ключ: openrouter.ai → Keys → Create key. "
                "Свой ИИ без интернета: Ollama, адрес http://localhost:11434/v1.")

    # — Прочее —
    block = card("Прочее")
    ctk.CTkLabel(block, text="Город для погоды", text_color=MUTED, anchor="w",
                 font=("Segoe UI", 11)).pack(fill="x", padx=14)
    city_entry = entry(block, "Москва")
    ctk.CTkLabel(block, text="Слова обращения через запятую", text_color=MUTED, anchor="w",
                 font=("Segoe UI", 11)).pack(fill="x", padx=14)
    wake_entry = entry(block, "джарвис, компьютер")

    # — Журнал и кнопки —
    block = card("Журнал и папка программы")
    log_box = ctk.CTkTextbox(block, height=150, fg_color=BG, text_color="#9fb0d0",
                             font=("Consolas", 10), wrap="word", corner_radius=10)
    log_box.pack(fill="x", padx=14, pady=(0, 8))

    def refresh_log():
        try:
            lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
        except OSError:
            lines = ["Журнал пока пуст."]
        log_box.configure(state="normal")
        log_box.delete("1.0", "end")
        log_box.insert("1.0", "\n".join(lines[-80:]))
        log_box.configure(state="disabled")

    def copy_log():
        app.clipboard_clear()
        app.clipboard_append(log_box.get("1.0", "end").strip())
        result.configure(text="Журнал скопирован в буфер обмена.", text_color=OK)

    tools = ctk.CTkFrame(block, fg_color="transparent")
    tools.pack(fill="x", padx=10, pady=(0, 10))
    for title, command in (("Обновить журнал", refresh_log),
                           ("Скопировать журнал", copy_log),
                           ("Открыть папку", lambda: os.startfile(str(log_path.parent)))):
        small_button(tools, title, command, width=100).pack(side="left", padx=3)

    save_row = ctk.CTkFrame(body, fg_color="transparent")
    save_row.pack(fill="x", padx=4, pady=(4, 14))
    save_button = ctk.CTkButton(save_row, text="Сохранить настройки", height=40,
                                corner_radius=20, fg_color=ACCENT, hover_color="#3b7ae0",
                                text_color="#06121f", font=("Segoe UI Semibold", 13))
    save_button.pack(fill="x")
    saved_label = ctk.CTkLabel(save_row, text="", text_color=OK, font=("Segoe UI", 11))
    saved_label.pack(pady=(4, 0))

    def refresh():
        """Переносит текущие значения из config.json в элементы окна."""
        config = app.config_data
        engine_menu.set(next((k for k, v in ENGINES.items()
                              if v == config.get("voice_engine", "auto")), list(ENGINES)[0]))
        gender_menu.set(next((k for k, v in GENDERS.items()
                              if v == config.get("voice_gender", "male")), list(GENDERS)[0]))
        current = config.get("sapi_voice", "")
        label = next((v for v in sapi_values if v == current or v.startswith(current + " — ")),
                     sapi_values[0]) if current else sapi_values[0]
        sapi_menu.set(label)
        rate_slider.set(int(str(config.get("voice_rate", "+0%")).rstrip("%") or 0))
        rate_value.configure(text=str(config.get("voice_rate", "+0%")))
        replies_switch.select() if config.get("voice_replies", True) else replies_switch.deselect()
        dialog_slider.set(int(float(config.get("dialog_timeout", 25))))
        dialog_value.configure(text=f"{int(float(config.get('dialog_timeout', 25)))} с")
        strict_switch.select() if config.get("strict_visibility", True) else strict_switch.deselect()
        alpha_slider.set(float(config.get("opacity", 0.96)))
        alpha_value.configure(text=f"{int(float(config.get('opacity', 0.96)) * 100)}%")

        def put(widget, value):
            widget.delete(0, "end")
            widget.insert(0, str(value))

        llm = config.get("llm") or {}
        put(key_entry, llm.get("api_key", ""))
        put(model_entry, llm.get("model", ""))
        put(base_entry, llm.get("base_url", "https://openrouter.ai/api/v1"))
        put(city_entry, config.get("city", "Москва"))
        put(wake_entry, ", ".join(config.get("wake_words", [])))
        saved_label.configure(text="")
        refresh_log()

    def save():
        config = app.config_data
        config["voice_engine"] = ENGINES.get(engine_menu.get(), "auto")
        config["voice_gender"] = GENDERS.get(gender_menu.get(), "male")
        label = sapi_menu.get()
        config["sapi_voice"] = "" if label == sapi_values[0] else label.split(" — ")[0]
        config["voice_rate"] = f"{int(rate_slider.get()):+d}%"
        config["voice_replies"] = bool(replies_switch.get())
        config["dialog_timeout"] = int(dialog_slider.get())
        config["opacity"] = round(float(alpha_slider.get()), 2)
        config["strict_visibility"] = bool(strict_switch.get())
        words = [w.strip().lower() for w in wake_entry.get().split(",") if w.strip()]
        config["wake_words"] = words or ["джарвис"]
        config["city"] = city_entry.get().strip() or "Москва"
        config["llm"] = dict(config.get("llm") or {}, api_key=key_entry.get().strip(),
                             model=model_entry.get().strip(),
                             base_url=base_entry.get().strip().rstrip("/"))
        save_config(config)
        app.apply_settings()
        saved_label.configure(text="Сохранено. Проверьте голос кнопками выше.")
        refresh_log()

    save_button.configure(command=save)
    app.settings_overlay = frame
    app.refresh_settings = refresh
    frame.place_forget()
