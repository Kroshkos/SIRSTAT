# -*- coding: utf-8 -*-
# =============================================================================
# SIRSTAT — анализ антибиотикорезистентности и эпидемиологии посевов
# Copyright (c) 2026 [Коршунов Константин Сергеевич / Kroshkos]
# Все права защищены.
# Это программное обеспечение является интеллектуальной собственностью автора.
# Использование регулируется Лицензионным соглашением SIRSTAT v1.0 (файл LICENSE).
# Коммерческое использование ЗАПРЕЩЕНО без письменного разрешения автора.
# По вопросам лицензирования: liot_public@mail.ru
# =============================================================================
"""
1.py — графический интерфейс SIRSTAT (исправленная версия).

Что исправлено относительно исходной версии:
  * Потокобезопасность: из фоновых потоков не вызывается ни один метод Tk
    (включая self.after). Всё общение идёт через очередь, которую разбирает
    главный поток (_poll_queue).
  * Единый busy-guard: Excel и PDF не могут выполняться одновременно.
  * Файл читается ОДИН раз; результат передаётся в run_pipeline /
    run_clinic_comparison / run_pdf_report как preloaded.
  * Смена исходного файла сбрасывает спецификации конструктора.
  * Смена дедупликации / окна дней / стандарта инвалидирует кэш.
  * Порог значимости пробрасывается и в PDF (раньше PDF жил со своими числами).
  * Добавлены элементы подтверждённой методики: дедупликация, окно дней,
    база процентов, стандарт breakpoints.
  * Разрез сравнения клиник выбирается чекбоксами, а не зашит в коде.
  * Корректные __init__ / __name__ == "__main__"; восстановлена лицензия.
  * Кнопка «Инструкция» слева от переключателя темы (help_window.py).
"""

from __future__ import annotations

import inspect
import os
import queue
import subprocess
import sys
import threading
import time
import traceback
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox

import customtkinter as ctk

from app_core import (
    ALL_CLINICS_LABEL,
    COMPARE_CLINICS_LABEL,
    COMPARE_CLINICS_KEY,
    DEFAULT_CLINIC_LABEL,
    CMP_MIN_SIGNIFICANT,
    CLSI_MIN_N,
    DEFAULT_MIN_SIGNIFICANT,
    count_rows_by_clinic,
    load_data,
    load_compare_preset,
    parse_min_significant,
    run_clinic_comparison,
    run_pipeline,
    run_pipeline_multi_clinic,
    save_compare_preset,
)
from app_core import run_pdf_report as core_run_pdf_report
from sheet_builder import SheetBuilderDialog

# --- параметры методики: мягкий импорт (совместимость со старым ядром) --------
try:
    from app_core import (DEFAULT_DEDUP_MODE, DEDUP_MODES,
                          BASIS_OPTIONS, DEFAULT_BASIS)
except ImportError:                                    # pragma: no cover
    DEFAULT_DEDUP_MODE = 'patient_species'
    DEDUP_MODES = {
        'off': 'Выключена (все изоляты)',
        'patient_species': 'Пациент + вид (WHONET, первый изолят)',
        'patient_species_material': 'Пациент + вид + материал',
        'patient_species_period': 'Пациент + вид + окно N дней',
    }
    BASIS_OPTIONS = {'S': 'S% — только чувствительные',
                     'SI': '(S+I)% — I по EUCAST = чувств. при увеличенной экспозиции'}
    DEFAULT_BASIS = 'S'


ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

ACCENT = "#2CC98F"
ACCENT_HOVER = "#25A878"
BLUE = "#3B82F6"
BLUE_HOVER = "#2F6AD0"
VIOLET = "#8B5CF6"
VIOLET_HOVER = "#7C3AED"
DANGER = "#E35D4A"
HINT = ("gray40", "gray65")
WARN = ("#B45309", "#F59E0B")


# --------------------------------------------------------------------------- #
#  Совместимость сигнатур и мелкие помощники
# --------------------------------------------------------------------------- #
def _filter_kwargs(func, kwargs: dict) -> dict:
    """Оставляет только те параметры, которые функция действительно принимает."""
    try:
        params = inspect.signature(func).parameters
    except (TypeError, ValueError):
        return dict(kwargs)
    if any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values()):
        return dict(kwargs)
    return {k: v for k, v in kwargs.items() if k in params}


def _clinics_from_data(data) -> list:
    """Клиники в порядке встречаемости, без служебной «общей выборки»."""
    out = []
    if data is None or 'clinic' not in getattr(data, 'columns', []):
        return out
    for c in data['clinic'].dropna().astype(str).str.strip():
        if c and c != DEFAULT_CLINIC_LABEL and c not in out:
            out.append(c)
    return out


class App(ctk.CTk):
    """Главное окно SIRSTAT."""

    def __init__(self):
        super().__init__()
        self.title("SIRSTAT — обработка микробиологических данных")
        self.geometry("1180x920")
        self.minsize(1040, 780)

        # ---- состояние ----
        self.input_file = ctk.StringVar()
        self.output_file = ctk.StringVar()
        self._q: queue.Queue = queue.Queue()
        self._busy = False
        self._scan_token = 0

        self._preloaded = None          # (df_main, ab_data, data, antibiotics, ab_indices)
        self._cache_key = None          # (path, mtime, dedup_mode, days, bp)
        self._sheet_specs: list = []
        self._antibiotics_cache: list = []
        self._clinics_cache: list = []
        self._clinic_vars: dict = {}
        self._clinic_checkboxes: dict = {}
        self._cmp_by_vars: dict = {}
        self._ab_vars: dict = {}
        self._ab_boxes: dict = {}
        self._builder_dlg = None
        self._prev_height = None
        self._closing = False

        self._dedup_labels = dict(DEDUP_MODES)
        self._dedup_keys = {v: k for k, v in DEDUP_MODES.items()}
        self._basis_labels = dict(BASIS_OPTIONS)
        self._basis_keys = {v: k for k, v in BASIS_OPTIONS.items()}

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(80, self._poll_queue)

    # ------------------------------------------------------------------ #
    #  Интерфейс
    # ------------------------------------------------------------------ #
    def _build_ui(self):
        header = ctk.CTkFrame(self, corner_radius=0, height=76,
                              fg_color=("gray86", "gray17"))
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(side="left", padx=24, pady=12)
        ctk.CTkLabel(title_box, text="SIRSTAT · Анализ антибиотикорезистентности",
                     font=ctk.CTkFont(size=20, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(title_box,
                     text="Знаменатель процентов: n = S + I + R · «НД» вынесен в «Охват%»",
                     font=ctk.CTkFont(size=12), text_color=HINT).pack(anchor="w")

        theme_box = ctk.CTkFrame(header, fg_color="transparent")
        theme_box.pack(side="right", padx=24)
        ctk.CTkLabel(theme_box, text="Тема:", font=ctk.CTkFont(size=13)).pack(
            side="left", padx=(0, 8))
        self.theme_menu = ctk.CTkOptionMenu(theme_box, values=["System", "Dark", "Light"],
                                            width=110, command=self._change_theme)
        self.theme_menu.pack(side="right")
        self.theme_menu.set("Dark")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=18, pady=(12, 6))

        self._build_files(body)
        self._build_clinic(body)
        self._build_options(body)
        self._build_actions(body)

        self.progress = ctk.CTkProgressBar(body, mode="indeterminate", height=8)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(0, 8))

        log_card = ctk.CTkFrame(body)
        log_card.pack(fill="both", expand=True)
        log_head = ctk.CTkFrame(log_card, fg_color="transparent")
        log_head.pack(fill="x", padx=16, pady=(10, 4))
        ctk.CTkLabel(log_head, text="Журнал обработки",
                     font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")
        ctk.CTkButton(log_head, text="Очистить", width=90, height=24,
                      fg_color="transparent", border_width=1,
                      font=ctk.CTkFont(size=11),
                      command=self._clear_log).pack(side="right")
        self.log_area = ctk.CTkTextbox(log_card, wrap="word", height=170,
                                       font=ctk.CTkFont(family="Consolas", size=12))
        self.log_area.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self.log_area.configure(state="disabled")

        self.status = ctk.CTkLabel(self, text="Готово к работе", anchor="w",
                                   font=ctk.CTkFont(size=12), text_color=HINT)
        self.status.pack(fill="x", padx=24, pady=(0, 8))

        # --- Инструкция: кнопка встаёт слева от переключателя темы ---
        try:
            from help_window import install_help_button
            install_help_button(self)
        except Exception as e:                          # noqa: BLE001
            self.log(f"Инструкция недоступна: {e}")

    # ------------------------------------------------------------------ #
    def _build_files(self, body):
        card = ctk.CTkFrame(body)
        card.pack(fill="x", pady=(0, 8))
        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(fill="x", padx=16, pady=12)
        inner.columnconfigure(1, weight=1)

        ctk.CTkLabel(inner, text="Исходный файл (Excel с результатами посевов)",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
        ctk.CTkEntry(inner, textvariable=self.input_file,
                     placeholder_text="Выберите .xls / .xlsx / .xlsm…").grid(
            row=1, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        ctk.CTkButton(inner, text="Обзор…", width=110,
                      command=self.select_input).grid(row=1, column=2, sticky="e")

        ctk.CTkLabel(inner, text="Результирующий файл",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(12, 6))
        ctk.CTkEntry(inner, textvariable=self.output_file,
                     placeholder_text="Куда сохранить отчёт .xlsx…").grid(
            row=3, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        ctk.CTkButton(inner, text="Сохранить как…", width=110,
                      command=self.select_output).grid(row=3, column=2, sticky="e")

    # ------------------------------------------------------------------ #
    def _build_clinic(self, body):
        card = ctk.CTkFrame(body)
        card.pack(fill="x", pady=(0, 8))
        cinner = ctk.CTkFrame(card, fg_color="transparent")
        cinner.pack(fill="x", padx=16, pady=12)
        cinner.columnconfigure(0, weight=1)

        top = ctk.CTkFrame(cinner, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(top, text="Клиника / режим:",
                     font=ctk.CTkFont(size=13, weight="bold")).pack(side="left", padx=(0, 8))
        self.clinic_menu = ctk.CTkOptionMenu(top, values=[ALL_CLINICS_LABEL], width=300,
                                             command=self._on_clinic_mode_changed)
        self.clinic_menu.pack(side="left")
        self.clinic_menu.set(ALL_CLINICS_LABEL)
        self.scan_info = ctk.CTkLabel(top, text="файл не выбран",
                                      font=ctk.CTkFont(size=12), text_color=HINT)
        self.scan_info.pack(side="left", padx=14)

        # ---- панель режима «Сравнение клиник» (скрыта по умолчанию) ----
        self.compare_frame = ctk.CTkFrame(cinner, fg_color="transparent")
        self.compare_frame.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self.compare_frame.grid_remove()
        cf = ctk.CTkFrame(self.compare_frame, fg_color="transparent")
        cf.pack(fill="x")
        cf.columnconfigure(1, weight=1)

        ctk.CTkLabel(cf, text="Антибиотики\n(пусто = все):",
                     font=ctk.CTkFont(size=12), justify="left").grid(
            row=0, column=0, sticky="nw", padx=(0, 10))
        ab_box = ctk.CTkFrame(cf, fg_color="transparent")
        ab_box.grid(row=0, column=1, sticky="ew")
        ab_box.columnconfigure(0, weight=1)

        ab_top = ctk.CTkFrame(ab_box, fg_color="transparent")
        ab_top.grid(row=0, column=0, sticky="ew")
        ab_top.columnconfigure(0, weight=1)
        self.cmp_search_var = ctk.StringVar()
        self.cmp_search_var.trace_add("write", lambda *_: self._filter_antibiotics())
        ctk.CTkEntry(ab_top, textvariable=self.cmp_search_var, height=28,
                     placeholder_text="Поиск препарата по названию…").grid(
            row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(ab_top, text="Выбрать все", width=100, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cmp_select_all).grid(row=0, column=1, padx=(0, 4))
        ctk.CTkButton(ab_top, text="Снять всё", width=90, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cmp_clear).grid(row=0, column=2)

        self.cmp_ab_frame = ctk.CTkScrollableFrame(ab_box, height=150)
        self.cmp_ab_frame.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.cmp_ab_hint = ctk.CTkLabel(ab_box, text="Список пуст — выберите файл.",
                                        font=ctk.CTkFont(size=11), text_color=HINT)
        self.cmp_ab_hint.grid(row=2, column=0, sticky="w", pady=(3, 0))

        ctk.CTkLabel(cf, text="Сравнивать по:",
                     font=ctk.CTkFont(size=12)).grid(row=1, column=0, sticky="nw",
                                                     pady=(10, 0), padx=(0, 10))
        by_box = ctk.CTkFrame(cf, fg_color="transparent")
        by_box.grid(row=1, column=1, sticky="w", pady=(10, 0))
        for i, (key, label) in enumerate((("organism", "Микроорганизм"),
                                          ("material_raw", "Материал / локализация"))):
            var = tk.BooleanVar(master=self, value=True)
            ctk.CTkCheckBox(by_box, text=label, variable=var,
                            font=ctk.CTkFont(size=12),
                            command=self._update_cmp_info).grid(
                row=0, column=i, padx=(0, 20), sticky="w")
            self._cmp_by_vars[key] = var

        ctk.CTkLabel(cf, text="Клиники\n(отметьте ≥ 2):",
                     font=ctk.CTkFont(size=12), justify="left").grid(
            row=2, column=0, sticky="nw", pady=(10, 0), padx=(0, 10))
        self.cmp_clinic_box = ctk.CTkFrame(cf, fg_color="transparent")
        self.cmp_clinic_box.grid(row=2, column=1, sticky="ew", pady=(10, 0))
        self._clinics_placeholder = ctk.CTkLabel(
            self.cmp_clinic_box, text="Клиники появятся после выбора файла.",
            font=ctk.CTkFont(size=12), text_color=HINT)
        self._clinics_placeholder.grid(row=0, column=0, sticky="w")

        presets = ctk.CTkFrame(cf, fg_color="transparent")
        presets.grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))
        ctk.CTkButton(presets, text="💾 Сохранить настройки сравнения…", width=250,
                      height=28, fg_color="transparent", border_width=1,
                      command=self._save_compare_settings).pack(side="left", padx=(0, 6))
        ctk.CTkButton(presets, text="📂 Загрузить настройки сравнения…", width=250,
                      height=28, fg_color="transparent", border_width=1,
                      command=self._load_compare_settings).pack(side="left")

        self.cmp_info = ctk.CTkLabel(cinner, text="", font=ctk.CTkFont(size=12),
                                     text_color=HINT, justify="left")
        self.cmp_info.grid(row=2, column=0, sticky="w", pady=(8, 0))

    # ------------------------------------------------------------------ #
    def _build_options(self, body):
        card = ctk.CTkFrame(body)
        card.pack(fill="x", pady=(0, 8))
        opt = ctk.CTkFrame(card, fg_color="transparent")
        opt.pack(fill="x", padx=16, pady=12)

        ctk.CTkLabel(opt, text="Порог значимости n≥",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=0, sticky="w")
        self.min_n_entry = ctk.CTkEntry(opt, width=64, height=28)
        self.min_n_entry.insert(0, str(DEFAULT_MIN_SIGNIFICANT))
        self.min_n_entry.grid(row=1, column=0, sticky="w")
        ctk.CTkLabel(opt, text="0 = без порога", font=ctk.CTkFont(size=11),
                     text_color=HINT).grid(row=2, column=0, sticky="w")

        ctk.CTkLabel(opt, text="Дедупликация изолятов",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=1, padx=14, sticky="w")
        self.dedup_menu = ctk.CTkOptionMenu(opt, values=list(self._dedup_labels.values()),
                                            width=310,
                                            command=lambda *_: self._on_load_params_changed())
        self.dedup_menu.grid(row=1, column=1, padx=14, sticky="w")
        self.dedup_menu.set(self._dedup_labels.get(DEFAULT_DEDUP_MODE,
                                                   list(self._dedup_labels.values())[0]))
        ctk.CTkLabel(opt, text="применяется к антибиотикограммам",
                     font=ctk.CTkFont(size=11), text_color=HINT).grid(
            row=2, column=1, padx=14, sticky="w")

        ctk.CTkLabel(opt, text="Окно, дней", font=ctk.CTkFont(size=12)).grid(
            row=0, column=2, padx=6, sticky="w")
        self.days_entry = ctk.CTkEntry(opt, width=64, height=28)
        self.days_entry.insert(0, "14")
        self.days_entry.grid(row=1, column=2, padx=6, sticky="w")
        self.days_entry.bind("<FocusOut>", lambda *_: self._on_load_params_changed())
        self.days_entry.bind("<Return>", lambda *_: self._on_load_params_changed())
        ctk.CTkLabel(opt, text="для режима «окно N дней»",
                     font=ctk.CTkFont(size=11), text_color=HINT).grid(
            row=2, column=2, padx=6, sticky="w")

        ctk.CTkLabel(opt, text="База процентов", font=ctk.CTkFont(size=12)).grid(
            row=0, column=3, padx=14, sticky="w")
        self.basis_menu = ctk.CTkOptionMenu(opt, values=list(self._basis_labels.values()),
                                            width=380)
        self.basis_menu.grid(row=1, column=3, padx=14, sticky="w")
        self.basis_menu.set(self._basis_labels.get(DEFAULT_BASIS,
                                                   list(self._basis_labels.values())[0]))
        ctk.CTkLabel(opt, text=f"n < {CLSI_MIN_N}: процент нестабилен (CLSI M39)",
                     font=ctk.CTkFont(size=11), text_color=HINT).grid(
            row=2, column=3, padx=14, sticky="w")

        ctk.CTkLabel(opt, text="Стандарт breakpoints (попадает в «Сводку» и PDF)",
                     font=ctk.CTkFont(size=12)).grid(row=3, column=0, columnspan=2,
                                                     pady=(10, 0), sticky="w")
        self.bp_entry = ctk.CTkEntry(opt, width=390, height=28)
        self.bp_entry.insert(0, "EUCAST 2026 (укажите фактический)")
        self.bp_entry.grid(row=4, column=0, columnspan=2, sticky="w")
        self.bp_entry.bind("<FocusOut>", lambda *_: self._on_load_params_changed())
        ctk.CTkLabel(opt, text="Без указания стандарта проценты резистентности\n"
                               "неинтерпретируемы и несравнимы между годами.",
                     font=ctk.CTkFont(size=11), text_color=WARN,
                     justify="left").grid(row=4, column=2, columnspan=2, padx=14, sticky="w")

        self.per_clinic_var = tk.BooleanVar(master=self, value=False)
        self.per_clinic_cb = ctk.CTkCheckBox(
            opt, text="Отдельный файл на каждую клинику (режим «Все клиники»)",
            variable=self.per_clinic_var, font=ctk.CTkFont(size=12))
        self.per_clinic_cb.grid(row=5, column=0, columnspan=3, pady=(10, 0), sticky="w")

    # ------------------------------------------------------------------ #
    def _build_actions(self, body):
        actions = ctk.CTkFrame(body, fg_color="transparent")
        actions.pack(fill="x", pady=(0, 8))

        self.builder_btn = ctk.CTkButton(actions, text="🧩 Конструктор листов…",
                                         width=200, height=40, corner_radius=10,
                                         fg_color=BLUE, hover_color=BLUE_HOVER,
                                         font=ctk.CTkFont(size=14, weight="bold"),
                                         command=self.open_sheet_builder)
        self.builder_btn.pack(side="left", padx=4)
        self.builder_info = ctk.CTkLabel(actions, text="доп. листов: 0",
                                         font=ctk.CTkFont(size=12), text_color=HINT)
        self.builder_info.pack(side="left", padx=(2, 12))

        self.styled_var = tk.BooleanVar(master=self, value=True)
        ctk.CTkSwitch(actions, text="Оформление Excel", variable=self.styled_var,
                      font=ctk.CTkFont(size=13)).pack(side="left", padx=6)

        self.run_btn = ctk.CTkButton(actions, text="▶  Запустить обработку",
                                     width=215, height=40, corner_radius=10,
                                     font=ctk.CTkFont(size=15, weight="bold"),
                                     fg_color=ACCENT, hover_color=ACCENT_HOVER,
                                     command=self.run_processing)
        self.run_btn.pack(side="right", padx=4)
        self.pdf_btn = ctk.CTkButton(actions, text="📄 PDF-отчёт", width=140, height=40,
                                     corner_radius=10,
                                     font=ctk.CTkFont(size=13, weight="bold"),
                                     fg_color=VIOLET, hover_color=VIOLET_HOVER,
                                     command=self.run_pdf)
        self.pdf_btn.pack(side="right", padx=4)
        ctk.CTkButton(actions, text="Открыть папку", width=140, height=40,
                      fg_color="transparent", border_width=1,
                      command=self.open_output_folder).pack(side="right", padx=8)

    # ------------------------------------------------------------------ #
    #  Очередь: единственный канал «поток → интерфейс»
    # ------------------------------------------------------------------ #
    def log(self, message):
        """Безопасно из любого потока."""
        self._q.put(("log", str(message)))

    def _ui(self, fn):
        self._q.put(("ui", fn))

    def _poll_queue(self):
        if self._closing:
            return
        try:
            while True:
                item = self._q.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._append_log(item[1])
                elif kind == "ui":
                    try:
                        item[1]()
                    except Exception as e:                # noqa: BLE001
                        self._append_log(f"ОШИБКА интерфейса: {e}")
                elif kind == "scan":
                    self._apply_scan(item[1], item[2])
                elif kind == "done":
                    self._finish_task(item[1], item[2])
        except queue.Empty:
            pass
        if not self._closing:
            self.after(80, self._poll_queue)

    def _append_log(self, msg: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        if msg.startswith("ОШИБКА") or msg.startswith("PDF: ОШИБКА"):
            line = f"[{stamp}] ⛔ {msg}\n"
        elif any(k in msg for k in ("✅", "завершена", "сохранён", "Готово")):
            line = f"[{stamp}] ✅ {msg}\n"
        elif msg.startswith("ВНИМАНИЕ"):
            line = f"[{stamp}] ⚠ {msg}\n"
        else:
            line = f"[{stamp}]  {msg}\n"
        self.log_area.configure(state="normal")
        self.log_area.insert("end", line)
        self.log_area.see("end")
        self.log_area.configure(state="disabled")
        self.status.configure(text=msg[:130])

    def _clear_log(self):
        self.log_area.configure(state="normal")
        self.log_area.delete("1.0", "end")
        self.log_area.configure(state="disabled")

    def _set_busy(self, status_text: str):
        self._busy = True
        self.run_btn.configure(state="disabled", text="Обработка…", fg_color="gray45")
        self.pdf_btn.configure(state="disabled", text="PDF…")
        self.progress.start()
        self.status.configure(text=status_text)

    def _finish_task(self, ok: bool, status_text: str):
        self._busy = False
        self.progress.stop()
        self.progress.set(0)
        self.run_btn.configure(state="normal", text="▶  Запустить обработку",
                               fg_color=ACCENT)
        self.pdf_btn.configure(state="normal", text="📄 PDF-отчёт")
        self.status.configure(text=status_text or ("Готово" if ok else "Ошибка"))
        if not ok:
            messagebox.showerror("Ошибка",
                                 "При обработке произошла ошибка.\n"
                                 "Подробности — в журнале.", parent=self)

    def _run_bg(self, worker, status_text):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.",
                                parent=self)
            return
        self._set_busy(status_text)

        def wrap():
            try:
                worker()
                self._q.put(("done", True, "Готово"))
            except Exception as e:                        # noqa: BLE001
                self.log(f"ОШИБКА: {e}")
                self.log(traceback.format_exc())
                self._q.put(("done", False, "Ошибка обработки"))
        threading.Thread(target=wrap, daemon=True).start()

    # ------------------------------------------------------------------ #
    #  Параметры расчёта
    # ------------------------------------------------------------------ #
    def _change_theme(self, choice):
        ctk.set_appearance_mode({"System": "system", "Dark": "dark",
                                 "Light": "light"}.get(choice, "dark"))

    def current_min_n(self) -> int:
        return parse_min_significant(self.min_n_entry.get(), DEFAULT_MIN_SIGNIFICANT)

    def current_dedup_mode(self) -> str:
        return self._dedup_keys.get(self.dedup_menu.get(), DEFAULT_DEDUP_MODE)

    def current_dedup_days(self) -> int:
        try:
            return max(1, min(int(self.days_entry.get().strip() or 14), 365))
        except (TypeError, ValueError):
            return 14

    def current_basis(self) -> str:
        return self._basis_keys.get(self.basis_menu.get(), DEFAULT_BASIS)

    def current_bp(self) -> str:
        return self.bp_entry.get().strip() or "не указана"

    def _load_params(self) -> dict:
        return dict(dedup_mode=self.current_dedup_mode(),
                    dedup_days=self.current_dedup_days(),
                    breakpoint_standard=self.current_bp())

    def _on_load_params_changed(self):
        """Дедупликация / окно / стандарт влияют на загрузку — кэш сбрасываем."""
        if self._closing:
            return
        self._preloaded = None
        self._cache_key = None
        if self.input_file.get().strip():
            self._start_scan()

    # ------------------------------------------------------------------ #
    #  Выбор файлов и фоновое чтение (ОДИН разбор файла)
    # ------------------------------------------------------------------ #
    def select_input(self):
        filename = filedialog.askopenfilename(
            parent=self, title="Выберите файл с данными",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Все файлы", "*.*")])
        if not filename:
            return
        self.input_file.set(filename)
        if not self.output_file.get():
            dirname = os.path.dirname(filename)
            name, _ = os.path.splitext(os.path.basename(filename))
            stamp = datetime.now().strftime("%Y%m%d_%H%M")
            self.output_file.set(os.path.join(dirname, f"{name}_обработанный_{stamp}.xlsx"))

        if self._sheet_specs:
            self.log(f"Список антибиотиков меняется — спецификации конструктора "
                     f"сброшены ({len(self._sheet_specs)} шт.). Соберите листы заново.")
        self._sheet_specs = []
        self._update_builder_info()
        self._preloaded = None
        self._cache_key = None
        self._antibiotics_cache = []
        self._clinics_cache = []
        self._populate_clinics([], {})
        self._fill_antibiotics()
        self._start_scan()

    def select_output(self):
        filename = filedialog.asksaveasfilename(
            parent=self, title="Сохранить результат как", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if filename:
            self.output_file.set(filename)

    def _start_scan(self):
        path = self.input_file.get().strip()
        if not path or not os.path.isfile(path):
            return
        self._scan_token += 1
        token = self._scan_token
        params = self._load_params()
        self.scan_info.configure(text="чтение файла…")
        threading.Thread(target=self._scan_worker, args=(path, token, params),
                         daemon=True).start()

    def _scan_worker(self, path, token, params):
        try:
            t0 = time.time()
            kw = _filter_kwargs(load_data, params)
            preloaded = load_data(path, log_func=None, **kw)
            df_main, ab_data, data, antibiotics, ab_indices = preloaded
            clinics = _clinics_from_data(data)
            counts = count_rows_by_clinic(data)
            n_samples = int(data['sample_id'].nunique()) if 'sample_id' in data.columns \
                else len(data)
            n_iso = int(data['is_positive'].sum())
            n_neg = int(data['record_type'].eq('no_growth').sum()) \
                if 'record_type' in data.columns else 0
            n_pat = int(data['patient_id'].nunique())
            key = (path, os.path.getmtime(path), params['dedup_mode'],
                   params['dedup_days'], params['breakpoint_standard'])
            self._q.put(("scan", token, dict(
                preloaded=preloaded, clinics=clinics, antibiotics=list(antibiotics),
                counts=counts, key=key)))
            self.log(f"Файл прочитан за {time.time() - t0:.1f} с: проб {n_samples}, "
                     f"изолятов {n_iso}, без роста {n_neg}, пациентов {n_pat}, "
                     f"антибиотиков {len(antibiotics)}, клиник {len(clinics)}.")
            untested = (getattr(data, 'attrs', {}) or {}).get('untested')
            if untested is not None and len(untested):
                self.log(f"Препаратов без определений: {len(untested)} — "
                         f"лист «Не тестировались».")
        except Exception as e:                            # noqa: BLE001
            self._q.put(("scan", token, dict(error=f"{type(e).__name__}: {e}")))
            self.log(f"ОШИБКА чтения файла: {type(e).__name__}: {e}")
            for line in traceback.format_exc().strip().splitlines():
                self.log("    " + line)

    def _apply_scan(self, token, payload):
        if token != self._scan_token or self._closing:
            return
        if payload.get("error"):
            self._preloaded = None
            self._cache_key = None
            self._antibiotics_cache = []
            self._clinics_cache = []
            self._populate_clinics([], {})
            self._fill_antibiotics()
            self.scan_info.configure(text="файл не прочитан")
            messagebox.showerror("Не удалось прочитать файл", payload["error"],
                                 parent=self)
            return
        self._preloaded = payload["preloaded"]
        self._cache_key = payload["key"]
        self._antibiotics_cache = payload["antibiotics"]
        self._clinics_cache = payload["clinics"]
        self._populate_clinics(payload["clinics"], payload["counts"])
        self._fill_antibiotics()
        self.scan_info.configure(
            text=f"клиник: {len(payload['clinics'])} · "
                 f"антибиотиков: {len(payload['antibiotics'])}")

    def _preloaded_for_run(self):
        path = self.input_file.get().strip()
        if not path or self._preloaded is None or self._cache_key is None:
            return None
        p = self._load_params()
        try:
            key = (path, os.path.getmtime(path), p['dedup_mode'],
                   p['dedup_days'], p['breakpoint_standard'])
        except OSError:
            return None
        return self._preloaded if key == self._cache_key else None

    # ------------------------------------------------------------------ #
    #  Клиники и режим сравнения
    # ------------------------------------------------------------------ #
    def _is_compare_mode(self):
        return self.clinic_menu.get() == COMPARE_CLINICS_LABEL

    def _on_clinic_mode_changed(self, choice):
        compare = choice == COMPARE_CLINICS_LABEL
        if compare:
            self.compare_frame.grid()
            self.builder_btn.configure(state="disabled")
            self.builder_info.configure(text="режим сравнения: листы 1–3 не создаются")
            self.per_clinic_cb.configure(state="disabled")
            self.per_clinic_var.set(False)
            if self._prev_height is None:
                self._prev_height = self.winfo_height()
                if self.winfo_height() < 1120:
                    self.geometry(f"{max(self.winfo_width(), 1180)}x1120")
        else:
            self.compare_frame.grid_remove()
            self.builder_btn.configure(state="normal")
            self.per_clinic_cb.configure(state="normal")
            self._update_builder_info()
            if self._prev_height:
                self.geometry(f"{self.winfo_width()}x{self._prev_height}")
                self._prev_height = None
        self._update_cmp_info()

    def _populate_clinics(self, clinics, counts=None):
        values = [ALL_CLINICS_LABEL] + list(clinics) + [COMPARE_CLINICS_LABEL]
        self.clinic_menu.configure(values=values)
        if self.clinic_menu.get() not in values:
            self.clinic_menu.set(ALL_CLINICS_LABEL)
            self._on_clinic_mode_changed(ALL_CLINICS_LABEL)

        for cb in self._clinic_checkboxes.values():
            try:
                cb.destroy()
            except Exception:                             # noqa: BLE001
                pass
        self._clinic_checkboxes.clear()
        self._clinic_vars.clear()

        if not clinics:
            self._clinics_placeholder.grid(row=0, column=0, sticky="w")
            self._update_cmp_info()
            return
        self._clinics_placeholder.grid_forget()
        counts = counts or {}
        for i, cl in enumerate(clinics):
            var = tk.BooleanVar(master=self, value=True)
            n = counts.get(cl)
            label = f"{cl} ({n} проб)" if n else cl
            cb = ctk.CTkCheckBox(self.cmp_clinic_box, text=label, variable=var,
                                 font=ctk.CTkFont(size=13), command=self._update_cmp_info)
            cb.grid(row=i // 3, column=i % 3, padx=(0, 18), pady=2, sticky="w")
            self._clinic_vars[cl] = var
            self._clinic_checkboxes[cl] = cb
        self._update_cmp_info()

    def selected_clinics(self):
        return [cl for cl, v in self._clinic_vars.items() if v.get()]

    # ---- список антибиотиков для сравнения ----
    def _fill_antibiotics(self):
        chosen = set(self.selected_compare_antibiotics())
        for w in self.cmp_ab_frame.winfo_children():
            try:
                w.destroy()
            except Exception:                             # noqa: BLE001
                pass
        self._ab_vars.clear()
        self._ab_boxes.clear()
        for ab in self._antibiotics_cache:
            var = tk.BooleanVar(master=self, value=ab in chosen)
            cb = ctk.CTkCheckBox(self.cmp_ab_frame, text=ab, variable=var,
                                 font=ctk.CTkFont(size=12),
                                 command=self._update_cmp_info)
            self._ab_vars[ab] = var
            self._ab_boxes[ab] = cb
        self._filter_antibiotics()

    def _filter_antibiotics(self):
        q = self.cmp_search_var.get().strip().lower()
        for ab, cb in self._ab_boxes.items():
            if not q or q in ab.lower():
                cb.pack(anchor="w", padx=6, pady=1)
            else:
                cb.pack_forget()
        self._update_cmp_info()

    def _visible_antibiotics(self):
        q = self.cmp_search_var.get().strip().lower()
        return [ab for ab in self._antibiotics_cache if not q or q in ab.lower()]

    def _cmp_select_all(self):
        for ab in self._visible_antibiotics():
            self._ab_vars[ab].set(True)
        self._update_cmp_info()

    def _cmp_clear(self):
        for ab in self._visible_antibiotics():
            self._ab_vars[ab].set(False)
        self._update_cmp_info()

    def selected_compare_antibiotics(self):
        return [ab for ab, v in self._ab_vars.items() if v.get()]

    def selected_compare_by(self):
        return [k for k, v in self._cmp_by_vars.items() if v.get()] or ["organism"]

    def _update_cmp_info(self):
        n_sel = len(self.selected_compare_antibiotics())
        n_all = len(self._antibiotics_cache)
        if n_sel:
            self.cmp_ab_hint.configure(text=f"Выбрано антибиотиков: {n_sel} из {n_all}.")
        elif n_all:
            self.cmp_ab_hint.configure(
                text=f"Ничего не отмечено — сравниваются ВСЕ препараты ({n_all}).")
        else:
            self.cmp_ab_hint.configure(text="Список пуст — выберите исходный файл.")

        if not self._is_compare_mode():
            self.cmp_info.configure(text="")
            return
        abs_txt = (f"антибиотики: все ({n_all})" if n_sel == 0
                   else f"антибиотики: {n_sel} из {n_all}")
        cl = self.selected_clinics()
        cl_txt = f"клиники: {', '.join(cl) if cl else 'не отмечены'}"
        by_txt = "разрез: " + " × ".join(
            "микроорганизм" if k == "organism" else "материал"
            for k in self.selected_compare_by())
        warn = "   ⚠ отметьте минимум две клиники" \
            if self._clinics_cache and len(cl) < 2 else ""
        self.cmp_info.configure(text=f"ℹ {abs_txt};  {cl_txt};  {by_txt}{warn}")

    # ---- пресеты сравнения ----
    def _build_compare_spec(self):
        return {
            "name": "Сравнение клиник",
            "mode": COMPARE_CLINICS_KEY,
            "clinics": self.selected_clinics(),
            "antibiotics": self.selected_compare_antibiotics(),
            "compare_by": self.selected_compare_by(),
            "filter": "positive_only",
            "min_n": self.current_min_n(),
            "basis": self.current_basis(),
            "dedup": self.current_dedup_mode(),
        }

    def _save_compare_settings(self):
        path = filedialog.asksaveasfilename(
            parent=self, title="Сохранить настройки сравнения",
            defaultextension=".json", filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            save_compare_preset(self._build_compare_spec(), path)
            self.log(f"Настройки сравнения сохранены: {path}")
        except Exception as e:                            # noqa: BLE001
            self._error(f"Не удалось сохранить настройки: {e}")

    def _load_compare_settings(self):
        path = filedialog.askopenfilename(parent=self,
                                          title="Загрузить настройки сравнения",
                                          filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            spec = load_compare_preset(path)
        except Exception as e:                            # noqa: BLE001
            self._error(f"Не удалось загрузить настройки: {e}")
            return
        wanted = set(spec.get("antibiotics") or [])
        for ab, var in self._ab_vars.items():
            var.set(ab in wanted)
        saved = spec.get("clinics") or []
        known = [c for c in saved if c in self._clinic_vars]
        if known:
            for cl, var in self._clinic_vars.items():
                var.set(cl in set(known))
        by = spec.get("compare_by") or ["organism"]
        for k, var in self._cmp_by_vars.items():
            var.set(k in by)
        if spec.get("min_n") is not None:
            self.min_n_entry.delete(0, "end")
            self.min_n_entry.insert(0, str(parse_min_significant(
                spec["min_n"], CMP_MIN_SIGNIFICANT)))
        if spec.get("basis") in self._basis_labels:
            self.basis_menu.set(self._basis_labels[spec["basis"]])
        if spec.get("dedup") in self._dedup_labels:
            self.dedup_menu.set(self._dedup_labels[spec["dedup"]])
        self._update_cmp_info()
        self.log(f"Настройки сравнения загружены: {os.path.basename(path)}"
                 + ("" if known else " (клиники пресета не найдены — взяты все клиники файла)"))

    # ------------------------------------------------------------------ #
    #  Конструктор листов
    # ------------------------------------------------------------------ #
    def _update_builder_info(self):
        if self._is_compare_mode():
            self.builder_info.configure(text="режим сравнения: листы 1–3 не создаются")
        else:
            self.builder_info.configure(text=f"доп. листов: {len(self._sheet_specs)}")

    def open_sheet_builder(self):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.",
                                parent=self)
            return
        if not self._antibiotics_cache:
            messagebox.showwarning(
                "Файл не загружен",
                "Сначала выберите исходный файл — конструктору нужен список антибиотиков.",
                parent=self)
            return
        try:
            params = inspect.signature(SheetBuilderDialog.__init__).parameters
        except (TypeError, ValueError):
            params = {}

        if "antibiotics_getter" in params:
            kw = dict(antibiotics_getter=lambda: self._antibiotics_cache,
                      clinics_getter=lambda: self._clinics_cache)
            if "initial_specs" in params:
                kw["initial_specs"] = self._sheet_specs
            dlg = SheetBuilderDialog(self, **kw)
            self._builder_dlg = dlg
            dlg.wait_window()
            self._builder_dlg = None
            if getattr(dlg, "specs", None) is not None:
                self._accept_specs(dlg.specs)
        else:
            dlg = SheetBuilderDialog(self, on_apply=self._accept_specs,
                                     antibiotics=self._antibiotics_cache,
                                     clinics=self._clinics_cache,
                                     specs=self._sheet_specs)
            self._builder_dlg = dlg
            dlg.wait_window()
            self._builder_dlg = None

    def _accept_specs(self, specs):
        self._sheet_specs = list(specs or [])
        self._update_builder_info()
        names = ", ".join(s.get("name", "?") for s in self._sheet_specs[:5])
        self.log(f"Конструктор: принято листов — {len(self._sheet_specs)} ({names})"
                 + ("…" if len(self._sheet_specs) > 5 else ""))

    # ------------------------------------------------------------------ #
    #  Запуск обработки Excel
    # ------------------------------------------------------------------ #
    def run_processing(self):
        if self._busy:
            return
        input_path = self.input_file.get().strip()
        output_path = self.output_file.get().strip()
        if not input_path or not os.path.isfile(input_path):
            self._error("Выберите существующий исходный файл.")
            return
        if not output_path:
            self._error("Укажите имя результирующего файла.")
            return

        styled = bool(self.styled_var.get())
        min_n = self.current_min_n()
        params = self._load_params()
        basis = self.current_basis()
        compare_mode = self._is_compare_mode()
        mode_txt = self.clinic_menu.get()
        per_clinic = bool(self.per_clinic_var.get()) and mode_txt == ALL_CLINICS_LABEL
        specs = [] if compare_mode else list(self._sheet_specs)
        spec = None
        if compare_mode:
            if len(self.selected_clinics()) < 2:
                self._error("В режиме «Сравнение клиник» отметьте минимум две клиники.")
                return
            spec = self._build_compare_spec()

        preloaded = self._preloaded_for_run()
        self._clear_log()
        self.log("Начало обработки…")
        self.log(f"Методика: знаменатель n = S+I+R; дедупликация — "
                 f"{self._dedup_labels.get(params['dedup_mode'], params['dedup_mode'])}; "
                 f"база процентов — {basis}; стандарт — {params['breakpoint_standard']}.")
        self.log("Порог значимости: "
                 + (f"n ≥ {min_n}." if min_n else "не применяется (0)."))
        if compare_mode:
            self.log(f"Режим: {COMPARE_CLINICS_LABEL}. Клиники: {', '.join(spec['clinics'])}. "
                     + ("Антибиотики: все." if not spec['antibiotics']
                        else f"Антибиотики: {len(spec['antibiotics'])} шт.")
                     + " Базовые листы 1–3 не создаются.")
        else:
            self.log(f"Клиника/режим: {mode_txt}"
                     + (" (отдельный файл на клинику)" if per_clinic else "") + ".")
            if specs:
                self.log(f"План: 3 базовых листа + {len(specs)} из конструктора: "
                         + ", ".join(s.get('name', '?') for s in specs))
        if preloaded is None and not per_clinic:
            self.log("Кэш не подходит к текущим параметрам — файл будет прочитан заново.")

        self._run_bg(lambda: self._excel_worker(
            input_path, output_path, styled, specs, mode_txt,
            compare_mode, spec, min_n, params, basis, per_clinic, preloaded),
            "Формирование отчёта…")

    def _excel_worker(self, input_path, output_path, styled, specs, mode_txt,
                      compare_mode, compare_spec, min_n, params, basis,
                      per_clinic, preloaded):
        if compare_mode:
            kw = _filter_kwargs(run_clinic_comparison,
                                dict(preloaded=preloaded,
                                     dedup_mode=params['dedup_mode'], basis=basis))
            built = run_clinic_comparison(input_path, output_path, compare_spec,
                                          styled=styled, log_func=self.log,
                                          global_min_n=min_n, **kw)
            self.log(f"Результат сохранён: {output_path} "
                     f"(листы: {', '.join(built.keys())})")
        elif per_clinic:
            kw = _filter_kwargs(run_pipeline_multi_clinic,
                                dict(params, basis=basis))
            results = run_pipeline_multi_clinic(input_path, output_path, styled=styled,
                                                log_func=self.log, extra_sheets=specs,
                                                global_min_n=min_n, **kw)
            listing = "; ".join(f"{cl}: {os.path.basename(p)}"
                                for cl, p in results.items())
            self.log(f"Создано файлов: {len(results)} — {listing}")
        else:
            clinic = None if mode_txt in (ALL_CLINICS_LABEL, DEFAULT_CLINIC_LABEL) \
                else mode_txt
            kw = _filter_kwargs(run_pipeline, dict(params, basis=basis,
                                                   preloaded=preloaded))
            res = run_pipeline(input_path, output_path, styled=styled,
                               log_func=self.log, extra_sheets=specs,
                               clinic=clinic, global_min_n=min_n, **kw)
            self.log(f"Результат сохранён: {output_path}")
            if isinstance(res, dict) and res.get("violations"):
                self.log(f"ВНИМАНИЕ: нарушений инвариантов — {res['violations']}. "
                         f"Откройте лист «Проверки».")

    # ------------------------------------------------------------------ #
    #  PDF (тот же busy-guard, что и у Excel)
    # ------------------------------------------------------------------ #
    def run_pdf(self):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.",
                                parent=self)
            return
        input_path = self.input_file.get().strip()
        if not input_path or not os.path.isfile(input_path):
            self._error("Сначала выберите исходный файл.")
            return
        dirname = os.path.dirname(input_path)
        basename = os.path.splitext(os.path.basename(input_path))[0]
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        output_path = os.path.join(dirname, f"{basename}_отчёт_{stamp}.pdf")
        mode = self.clinic_menu.get()
        clinic = None if mode in (ALL_CLINICS_LABEL, COMPARE_CLINICS_LABEL,
                                  DEFAULT_CLINIC_LABEL) else mode
        min_n = self.current_min_n()
        params = self._load_params()
        preloaded = self._preloaded_for_run()
        self.log(f"Запуск генерации PDF-отчёта (порог n ≥ {min_n})…")
        self._run_bg(lambda: self._pdf_worker(input_path, output_path, clinic,
                                              min_n, params, preloaded),
                     "Формирование PDF…")

    def _pdf_worker(self, input_path, output_path, clinic, min_n, params, preloaded):
        kw = _filter_kwargs(core_run_pdf_report,
                            dict(min_n=min_n,
                                 dedup_mode=params['dedup_mode'],
                                 breakpoint_standard=params['breakpoint_standard'],
                                 preloaded=preloaded))
        core_run_pdf_report(input_path, output_path, clinic=clinic,
                            log_func=self.log, **kw)
        self.log(f"PDF-отчёт сохранён: {output_path}")

    # ------------------------------------------------------------------ #
    #  Прочее
    # ------------------------------------------------------------------ #
    def open_output_folder(self):
        path = self.output_file.get().strip() or self.input_file.get().strip()
        folder = os.path.dirname(os.path.abspath(path)) if path else ""
        if not folder or not os.path.isdir(folder):
            self.log("Папка результата ещё не выбрана.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)                      # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
            self.log(f"Открыта папка: {folder}")
        except Exception as e:                            # noqa: BLE001
            self.log(f"Не удалось открыть папку: {e}")

    def _error(self, text):
        messagebox.showerror("Ошибка", text, parent=self)
        self.log(f"ОШИБКА: {text}")

    def _on_close(self):
        if self._busy:
            if not messagebox.askyesno(
                    "Идёт обработка",
                    "Отчёт ещё формируется. Прервать и выйти?", parent=self):
                return
        self._closing = True
        try:
            self.destroy()
        except Exception:                                 # noqa: BLE001
            pass


if __name__ == "__main__":
    app = App()
    app.mainloop()