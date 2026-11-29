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
  * Потокобезопасность: из фоновых потоков НЕ вызывается ни один метод Tk
    (в т.ч. self.after). Все обновления интерфейса идут через очередь,
    которую разбирает главный поток (_poll_queue).
  * Единый busy-guard: обработка Excel и генерация PDF не могут идти
    одновременно; общий флаг _busy и общий обработчик завершения.
  * Файл читается ОДИН раз: результат load_data кэшируется и передаётся
    в run_pipeline/run_clinic_comparison как preloaded.
  * Смена исходного файла сбрасывает спецификации конструктора (раньше
    оставались спеки с антибиотиками прошлого файла и молча пропадали).
  * Смена параметров дедупликации/стандарта инвалидирует кэш и перечитывает файл.
  * Добавлены элементы управления подтверждённой методикой: дедупликация,
    база процентов, стандарт breakpoints; знаменатель n = S+I+R — по умолчанию.
  * Корректные __init__ / __name__ == "__main__", восстановлена лицензионная шапка.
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

# --- Новые параметры ядра: импортируем мягко, чтобы GUI работал и со старым ядром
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

try:
    from app_core import CMP_MIN_SIGNIFICANT, CLSI_MIN_N
except ImportError:                                    # pragma: no cover
    CMP_MIN_SIGNIFICANT, CLSI_MIN_N = 5, 30


ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

ACCENT = "#2CC98F"
DANGER = "#E35D4A"
INFO_COLOR = ("gray40", "gray65")


# --------------------------------------------------------------------------- #
#  Совместимость сигнатур: передаём только те kwargs, которые функция принимает
# --------------------------------------------------------------------------- #
def _filter_kwargs(func, kwargs: dict) -> dict:
    """Отбрасывает параметры, которых нет в сигнатуре func (защита от TypeError)."""
    try:
        sig = inspect.signature(func)
    except (TypeError, ValueError):
        return dict(kwargs)
    params = sig.parameters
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
        self.geometry("1150x880")
        self.minsize(1020, 720)

        # --- состояние ---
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
        self._builder_dlg = None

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
        header = ctk.CTkFrame(self, corner_radius=0, height=74,
                              fg_color=("gray86", "gray17"))
        header.pack(fill="x", side="top")
        header.pack_propagate(False)
        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(side="left", padx=24, pady=12)
        ctk.CTkLabel(title_box, text="SIRSTAT · Анализ антибиотикорезистентности",
                     font=ctk.CTkFont(size=20, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(title_box,
                     text="Знаменатель процентов: n = S + I + R · «НД» выносится в «Охват%»",
                     font=ctk.CTkFont(size=12), text_color=INFO_COLOR).pack(anchor="w")
        theme_box = ctk.CTkFrame(header, fg_color="transparent")
        theme_box.pack(side="right", padx=24)
        # Кнопка инструкция (слева от выбора темы)
        self.inst_btn = ctk.CTkButton(theme_box, text="📘 Инструкция", width=100, height=26,
                                       font=ctk.CTkFont(size=12),
                                       fg_color="#6C757D", hover_color="#5a636b",
                                       corner_radius=8, command=self._on_instruction_click)
        self.inst_btn.pack(side="left", padx=(0, 8))
        
        ctk.CTkLabel(theme_box, text="Тема:", font=ctk.CTkFont(size=13)).pack(
            side="left", padx=(0, 8))
        self.theme_menu = ctk.CTkOptionMenu(theme_box, values=["System", "Dark", "Light"],
                                            width=110, command=self._change_theme)
        self.theme_menu.pack(side="right")
        self.theme_menu.set("Dark")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=18, pady=(12, 6))

        # ---------- файлы ----------
        files_card = ctk.CTkFrame(body)
        files_card.pack(fill="x", pady=(0, 8))
        inner = ctk.CTkFrame(files_card, fg_color="transparent")
        inner.pack(fill="x", padx=16, pady=12)
        inner.columnconfigure(1, weight=1)
        ctk.CTkLabel(inner, text="Исходный файл (Excel с результатами посевов)",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))
        ctk.CTkEntry(inner, textvariable=self.input_file,
                     placeholder_text="Выберите .xls / .xlsx с результатами посевов…").grid(
            row=1, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        ctk.CTkButton(inner, text="Обзор…", width=110, command=self.select_input).grid(
            row=1, column=2, sticky="e")
        ctk.CTkLabel(inner, text="Результирующий файл",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(12, 6))
        ctk.CTkEntry(inner, textvariable=self.output_file,
                     placeholder_text="Куда сохранить отчёт .xlsx…").grid(
            row=3, column=0, columnspan=2, sticky="ew", padx=(0, 8))
        ctk.CTkButton(inner, text="Сохранить как…", width=110,
                      command=self.select_output).grid(row=3, column=2, sticky="e")

        # ---------- клиника / режим ----------
        clinic_card = ctk.CTkFrame(body)
        clinic_card.pack(fill="x", pady=(0, 8))
        cinner = ctk.CTkFrame(clinic_card, fg_color="transparent")
        cinner.pack(fill="x", padx=16, pady=12)
        cinner.columnconfigure(0, weight=1)

        top_row = ctk.CTkFrame(cinner, fg_color="transparent")
        top_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ctk.CTkLabel(top_row, text="Клиника / режим:",
                     font=ctk.CTkFont(size=13, weight="bold")).pack(side="left", padx=(0, 8))
        self.clinic_menu = ctk.CTkOptionMenu(top_row, values=[ALL_CLINICS_LABEL],
                                             width=300,
                                             command=self._on_clinic_mode_changed)
        self.clinic_menu.pack(side="left")
        self.clinic_menu.set(ALL_CLINICS_LABEL)
        self.scan_info = ctk.CTkLabel(top_row, text="файл не выбран",
                                      font=ctk.CTkFont(size=12), text_color=INFO_COLOR)
        self.scan_info.pack(side="left", padx=14)

        # панель режима «Сравнение клиник»
        self.compare_frame = ctk.CTkFrame(cinner, fg_color="transparent")
        self.compare_frame.grid(row=1, column=0, sticky="ew")
        self.compare_frame.grid_remove()
        cf = ctk.CTkFrame(self.compare_frame, fg_color="transparent")
        cf.pack(fill="x")
        cf.columnconfigure(1, weight=1)

        ctk.CTkLabel(cf, text="Антибиотики для сравнения\n(ничего не отмечено = все):",
                     font=ctk.CTkFont(size=12), justify="left").grid(
            row=0, column=0, sticky="nw", padx=(0, 8))
        ab_box = ctk.CTkFrame(cf, fg_color="transparent")
        ab_box.grid(row=0, column=1, sticky="ew")
        ab_box.columnconfigure(0, weight=1)
        ab_top = ctk.CTkFrame(ab_box, fg_color="transparent")
        ab_top.grid(row=0, column=0, sticky="ew")
        ab_top.columnconfigure(0, weight=1)
        self.cmp_search_var = ctk.StringVar()
        self.cmp_search_var.trace_add("write", lambda *_: self._refilter_cmp_antibiotics())
        ctk.CTkEntry(ab_top, textvariable=self.cmp_search_var, height=28,
                     placeholder_text="Поиск антибиотика по названию…").grid(
            row=0, column=0, sticky="ew", padx=(0, 6))
        ab_btns = ctk.CTkFrame(ab_top, fg_color="transparent")
        ab_btns.grid(row=0, column=1)
        ctk.CTkButton(ab_btns, text="Выбрать все", width=92, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cmp_select_all_abs).pack(side="left", padx=(0, 4))
        ctk.CTkButton(ab_btns, text="Снять всё", width=92, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cmp_clear_abs).pack(side="left")
        self.cmp_ab_lb = tk.Listbox(ab_box, selectmode="extended", height=6,
                                    exportselection=False, activestyle="none",
                                    font=("Segoe UI", 11), bg="#2b2b2b", fg="#e5e5e5",
                                    selectbackground="#3B82F6", selectforeground="white",
                                    highlightthickness=1, highlightbackground="#555")
        self.cmp_ab_lb.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.cmp_ab_lb.bind("<<ListboxSelect>>", lambda *_: self._update_cmp_info())
        self.cmp_ab_hint = ctk.CTkLabel(ab_box, text="", font=ctk.CTkFont(size=11),
                                        text_color=INFO_COLOR)
        self.cmp_ab_hint.grid(row=2, column=0, sticky="w", pady=(3, 0))

        ctk.CTkLabel(cf, text="Сравнивать по:", font=ctk.CTkFont(size=12)).grid(
            row=1, column=0, sticky="nw", pady=(8, 0), padx=(0, 8))
        by_box = ctk.CTkFrame(cf, fg_color="transparent")
        by_box.grid(row=1, column=1, sticky="w", pady=(8, 0))
        for i, (key, label) in enumerate((("organism", "Микроорганизм"),
                                          ("material_raw", "Материал / локализация"))):
            var = tk.BooleanVar(master=self, value=True)
            ctk.CTkCheckBox(by_box, text=label, variable=var,
                            font=ctk.CTkFont(size=12),
                            command=self._update_cmp_info).grid(
                row=0, column=i, padx=(0, 18), sticky="w")
            self._cmp_by_vars[key] = var

        ctk.CTkLabel(cf, text="Клиники для сравнения\n(отметьте минимум две):",
                     font=ctk.CTkFont(size=12), justify="left").grid(
            row=2, column=0, sticky="nw", pady=(10, 0), padx=(0, 8))
        self.cmp_clinic_box = ctk.CTkFrame(cf, fg_color="transparent")
        self.cmp_clinic_box.grid(row=2, column=1, sticky="ew", pady=(10, 0))
        self._clinics_placeholder = ctk.CTkLabel(
            self.cmp_clinic_box,
            text="Клиники появятся здесь после выбора исходного файла.",
            font=ctk.CTkFont(size=12), text_color=INFO_COLOR)
        self._clinics_placeholder.grid(row=0, column=0, sticky="w")

        presets = ctk.CTkFrame(cf, fg_color="transparent")
        presets.grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))
        ctk.CTkButton(presets, text="💾 Сохранить настройки сравнения…", width=240,
                      height=28, fg_color="transparent", border_width=1,
                      command=self._save_compare_settings).pack(side="left", padx=(0, 6))
        ctk.CTkButton(presets, text="📂 Загрузить настройки сравнения…", width=240,
                      height=28, fg_color="transparent", border_width=1,
                      command=self._load_compare_settings).pack(side="left")
        self.cmp_info = ctk.CTkLabel(cinner, text="", font=ctk.CTkFont(size=12),
                                     text_color=INFO_COLOR, justify="left")
        self.cmp_info.grid(row=3, column=0, sticky="w", pady=(8, 0))

        # ---------- методика расчёта ----------
        opt_card = ctk.CTkFrame(body)
        opt_card.pack(fill="x", pady=(0, 8))
        opt = ctk.CTkFrame(opt_card, fg_color="transparent")
        opt.pack(fill="x", padx=16, pady=12)

        ctk.CTkLabel(opt, text="Порог значимости n≥",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=0, sticky="w")
        self.min_n_entry = ctk.CTkEntry(opt, width=60, height=28)
        self.min_n_entry.insert(0, "0")
        self.min_n_entry.grid(row=1, column=0, sticky="w")
        ctk.CTkLabel(opt, text="(0 = без порога)", font=ctk.CTkFont(size=11),
                     text_color=INFO_COLOR).grid(row=2, column=0, sticky="w")

        ctk.CTkLabel(opt, text="Дедупликация изолятов",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=1, padx=14, sticky="w")
        self.dedup_menu = ctk.CTkOptionMenu(opt, values=list(self._dedup_labels.values()),
                                            width=310,
                                            command=lambda *_: self._on_load_params_changed())
        self.dedup_menu.grid(row=1, column=1, padx=14, sticky="w")
        self.dedup_menu.set(self._dedup_labels.get(DEFAULT_DEDUP_MODE,
                                                   list(self._dedup_labels.values())[0]))
        ctk.CTkLabel(opt, text="применяется к антибиотикограммам",
                     font=ctk.CTkFont(size=11), text_color=INFO_COLOR).grid(
            row=2, column=1, padx=14, sticky="w")

        ctk.CTkLabel(opt, text="Окно, дней", font=ctk.CTkFont(size=12)).grid(
            row=0, column=2, padx=6, sticky="w")
        self.days_entry = ctk.CTkEntry(opt, width=60, height=28)
        self.days_entry.insert(0, "14")
        self.days_entry.grid(row=1, column=2, padx=6, sticky="w")
        self.days_entry.bind("<FocusOut>", lambda *_: self._on_load_params_changed())
        ctk.CTkLabel(opt, text="для режима «окно N дней»", font=ctk.CTkFont(size=11),
                     text_color=INFO_COLOR).grid(row=2, column=2, padx=6, sticky="w")

        ctk.CTkLabel(opt, text="База процентов", font=ctk.CTkFont(size=12)).grid(
            row=0, column=3, padx=14, sticky="w")
        self.basis_menu = ctk.CTkOptionMenu(opt, values=list(self._basis_labels.values()),
                                            width=360)
        self.basis_menu.grid(row=1, column=3, padx=14, sticky="w")
        self.basis_menu.set(self._basis_labels.get(DEFAULT_BASIS,
                                                   list(self._basis_labels.values())[0]))
        ctk.CTkLabel(opt, text=f"n < {CLSI_MIN_N}: процент нестабилен (CLSI M39)",
                     font=ctk.CTkFont(size=11), text_color=INFO_COLOR).grid(
            row=2, column=3, padx=14, sticky="w")

        ctk.CTkLabel(opt, text="Стандарт breakpoints (попадает в «Сводку»)",
                     font=ctk.CTkFont(size=12)).grid(row=3, column=0, columnspan=2,
                                                     pady=(10, 0), sticky="w")
        self.bp_entry = ctk.CTkEntry(opt, width=380, height=28)
        self.bp_entry.insert(0, "EUCAST 2026 (укажите фактический)")
        self.bp_entry.grid(row=4, column=0, columnspan=2, sticky="w")
        self.bp_entry.bind("<FocusOut>", lambda *_: self._on_load_params_changed())
        ctk.CTkLabel(opt, text="Без указания стандарта проценты резистентности "
                               "неинтерпретируемы и несравнимы между годами.",
                     font=ctk.CTkFont(size=11), text_color=("#B45309", "#F59E0B"),
                     justify="left").grid(row=4, column=2, columnspan=2, padx=14, sticky="w")

        # ---------- действия ----------
        actions = ctk.CTkFrame(body, fg_color="transparent")
        actions.pack(fill="x", pady=(0, 8))
        self.builder_btn = ctk.CTkButton(actions, text="🧩 Конструктор листов…",
                                         width=200, height=40, corner_radius=10,
                                         fg_color="#3B82F6", hover_color="#2f6ad0",
                                         font=ctk.CTkFont(size=14, weight="bold"),
                                         command=self.open_sheet_builder)
        self.builder_btn.pack(side="left", padx=4)
        self.builder_info = ctk.CTkLabel(actions, text="доп. листов: 0",
                                         font=ctk.CTkFont(size=12), text_color=INFO_COLOR)
        self.builder_info.pack(side="left", padx=(2, 10))

        self.styled_var = tk.BooleanVar(master=self, value=True)
        ctk.CTkSwitch(actions, text="Оформление Excel", variable=self.styled_var,
                      font=ctk.CTkFont(size=13)).pack(side="left", padx=6)

        self.run_btn = ctk.CTkButton(actions, text="▶  Запустить обработку",
                                     width=210, height=40, corner_radius=10,
                                     font=ctk.CTkFont(size=15, weight="bold"),
                                     fg_color=ACCENT, hover_color="#25a878",
                                     command=self.run_processing)
        self.run_btn.pack(side="right", padx=4)
        self.pdf_btn = ctk.CTkButton(actions, text="📄 PDF-отчёт", width=140, height=40,
                                     corner_radius=10, font=ctk.CTkFont(size=13, weight="bold"),
                                     fg_color="#8B5CF6", hover_color="#7C3AED",
                                     command=self.run_pdf)
        self.pdf_btn.pack(side="right", padx=4)
        ctk.CTkButton(actions, text="Открыть папку результата", width=180,
                      fg_color="transparent", border_width=1,
                      command=self.open_output_folder).pack(side="right", padx=8)

        self.progress = ctk.CTkProgressBar(body, mode="indeterminate", height=8)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(0, 8))

        log_card = ctk.CTkFrame(body)
        log_card.pack(fill="both", expand=True)
        ctk.CTkLabel(log_card, text="Журнал обработки",
                     font=ctk.CTkFont(size=13, weight="bold")).pack(
            anchor="w", padx=16, pady=(10, 4))
        self.log_area = ctk.CTkTextbox(log_card, wrap="word",
                                       font=ctk.CTkFont(family="Consolas", size=12))
        self.log_area.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self.log_area.configure(state="disabled")

        self.status = ctk.CTkLabel(self, text="Готово к работе", anchor="w",
                                   font=ctk.CTkFont(size=12), text_color=INFO_COLOR)
        self.status.pack(fill="x", padx=24, pady=(0, 8))

    # ------------------------------------------------------------------ #
    #  Очередь: единственный канал связи «поток → интерфейс»
    # ------------------------------------------------------------------ #
    def log(self, message):
        """Безопасно из любого потока."""
        self._q.put(("log", str(message)))

    def _ui(self, fn):
        self._q.put(("ui", fn))

    def _poll_queue(self):
        try:
            while True:
                item = self._q.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._append_log(item[1])
                elif kind == "ui":
                    try:
                        item[1]()
                    except Exception as e:                    # noqa: BLE001
                        self._append_log(f"ОШИБКА интерфейса: {e}")
                elif kind == "scan":
                    self._apply_scan(item[1], item[2])
                elif kind == "done":
                    self._finish_task(item[1], item[2])
        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    def _append_log(self, msg: str):
        stamp = datetime.now().strftime("%H:%M:%S")
        if msg.startswith("ОШИБКА"):
            line = f"[{stamp}] ⛔ {msg}\n"
        elif "✅" in msg or "завершена" in msg or "сохранён" in msg:
            line = f"[{stamp}] ✅ {msg}\n"
        else:
            line = f"[{stamp}]  {msg}\n"
        self.log_area.configure(state="normal")
        self.log_area.insert("end", line)
        self.log_area.see("end")
        self.log_area.configure(state="disabled")
        self.status.configure(text=msg[:120])

    def _clear_log(self):
        self.log_area.configure(state="normal")
        self.log_area.delete("1.0", "end")
        self.log_area.configure(state="disabled")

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
                                 "При обработке произошла ошибка.\nПодробности — в журнале.")

    def _set_busy(self, status_text: str):
        self._busy = True
        self.run_btn.configure(state="disabled", text="Обработка…", fg_color="gray45")
        self.pdf_btn.configure(state="disabled", text="PDF…")
        self.progress.start()
        self.status.configure(text=status_text)

    # ------------------------------------------------------------------ #
    #  Параметры расчёта
    # ------------------------------------------------------------------ #
    def _change_theme(self, choice):
        ctk.set_appearance_mode({"System": "system", "Dark": "dark",
                                 "Light": "light"}.get(choice, "dark"))

    def current_min_n(self) -> int:
        return parse_min_significant(self.min_n_entry.get())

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

    def _run_params(self) -> dict:
        p = self._load_params()
        p["basis"] = self.current_basis()
        return p

    def _on_load_params_changed(self):
        """Дедупликация/окно/стандарт влияют на загрузку — кэш сбрасываем."""
        self._preloaded = None
        self._cache_key = None
        if self.input_file.get().strip():
            self._start_scan()

    # ------------------------------------------------------------------ #
    #  Выбор файлов и фоновое чтение (ОДИН разбор файла)
    # ------------------------------------------------------------------ #
    def select_input(self):
        filename = filedialog.askopenfilename(
            title="Выберите файл с данными",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not filename:
            return
        self.input_file.set(filename)
        if not self.output_file.get():
            dirname = os.path.dirname(filename)
            name, _ = os.path.splitext(os.path.basename(filename))
            stamp = datetime.now().strftime("%Y%m%d_%H%M")
            self.output_file.set(os.path.join(dirname, f"{name}_обработанный_{stamp}.xlsx"))

        # сброс состояния прошлого файла
        if self._sheet_specs:
            self.log("Список антибиотиков меняется — спецификации конструктора сброшены "
                     f"({len(self._sheet_specs)} шт.). Соберите листы заново.")
        self._sheet_specs = []
        self._update_builder_info()
        self._preloaded = None
        self._cache_key = None
        self._antibiotics_cache = []
        self._clinics_cache = []
        self._populate_clinics([], {})
        self._refilter_cmp_antibiotics()
        self._start_scan()

    def select_output(self):
        filename = filedialog.asksaveasfilename(
            title="Сохранить результат как", defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")])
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
            key = (path, os.path.getmtime(path), params['dedup_mode'],
                   params['dedup_days'], params['breakpoint_standard'])
            self._q.put(("scan", token, dict(
                preloaded=preloaded, clinics=clinics, antibiotics=list(antibiotics),
                counts=counts, key=key, path=path)))
            self.log(f"Файл прочитан за {time.time() - t0:.1f} с: проб {n_samples}, "
                     f"изолятов {n_iso}, без роста {n_neg}, "
                     f"антибиотиков {len(antibiotics)}, клиник {len(clinics)}.")
            untested = (data.attrs or {}).get('untested')
            if untested is not None and len(untested):
                self.log(f"Препаратов без определений: {len(untested)} — "
                         f"они вынесены в лист «Не тестировались», а не потеряны.")
        except Exception as e:                                # noqa: BLE001
            import traceback
            tb = traceback.format_exc()
            self._q.put(("scan", token, dict(error=f"{type(e).__name__}: {e}")))
            self.log(f"ОШИБКА чтения файла: {type(e).__name__}: {e}")
            for line in tb.strip().splitlines():
                self.log("    " + line)

    def _apply_scan(self, token, payload):
        if token != self._scan_token:
            return                                   # пользователь уже сменил файл/параметры
        if payload.get("error"):
            self._preloaded = None
            self._cache_key = None
            self._antibiotics_cache = []
            self._clinics_cache = []
            self._populate_clinics([], {})
            self._refilter_cmp_antibiotics()
            self.scan_info.configure(text="файл не прочитан")
            messagebox.showerror("Не удалось прочитать файл", payload["error"])
            return
        self._preloaded = payload["preloaded"]
        self._cache_key = payload["key"]
        self._antibiotics_cache = payload["antibiotics"]
        self._clinics_cache = payload["clinics"]
        self._populate_clinics(payload["clinics"], payload["counts"])
        self._refilter_cmp_antibiotics()
        self.scan_info.configure(
            text=f"клиник: {len(payload['clinics'])} · антибиотиков: "
                 f"{len(payload['antibiotics'])}")

    def _preloaded_for_run(self):
        """Отдаёт кэш только если он соответствует текущему файлу и параметрам."""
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
    #  Клиники и режим «Сравнение клиник»
    # ------------------------------------------------------------------ #
    def _is_compare_mode(self):
        return self.clinic_menu.get() == COMPARE_CLINICS_LABEL

    def _on_clinic_mode_changed(self, choice):
        compare = choice == COMPARE_CLINICS_LABEL
        if compare:
            self.compare_frame.grid()
            self.builder_btn.configure(state="disabled")
            self.builder_info.configure(text="режим сравнения: базовые листы не создаются")
        else:
            self.compare_frame.grid_remove()
            self.builder_btn.configure(state="normal")
            self._update_builder_info()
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
            except Exception:                                 # noqa: BLE001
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

    def selected_compare_antibiotics(self):
        return [self.cmp_ab_lb.get(i) for i in self.cmp_ab_lb.curselection()]

    def selected_compare_by(self):
        return [k for k, v in self._cmp_by_vars.items() if v.get()] or ["organism"]

    def _refilter_cmp_antibiotics(self):
        chosen = set(self.selected_compare_antibiotics())
        query = self.cmp_search_var.get().strip().lower()
        self.cmp_ab_lb.delete(0, "end")
        shown = 0
        for ab in self._antibiotics_cache:
            if query and query not in ab.lower():
                continue
            self.cmp_ab_lb.insert("end", ab)
            if ab in chosen:
                self.cmp_ab_lb.selection_set(shown)
            shown += 1
        self._update_cmp_info()

    def _cmp_select_all_abs(self):
        self.cmp_ab_lb.selection_set(0, "end")
        self._update_cmp_info()

    def _cmp_clear_abs(self):
        self.cmp_ab_lb.selection_clear(0, "end")
        self._update_cmp_info()

    def _update_cmp_info(self):
        n_sel = len(self.selected_compare_antibiotics())
        n_all = len(self._antibiotics_cache)
        if n_sel:
            self.cmp_ab_hint.configure(text=f"Выбрано антибиотиков: {n_sel} из {n_all}.")
        elif n_all:
            self.cmp_ab_hint.configure(
                text=f"Ничего не отмечено — будут сравниваться ВСЕ антибиотики ({n_all}).")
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
        warn = "  ⚠️ отметьте минимум две клиники" if self._clinics_cache and len(cl) < 2 else ""
        self.cmp_info.configure(text=f"ℹ️ {abs_txt};  {cl_txt};  {by_txt}{warn}")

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
        path = filedialog.asksaveasfilename(title="Сохранить настройки сравнения",
                                            defaultextension=".json",
                                            filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            save_compare_preset(self._build_compare_spec(), path)
            self.log(f"Настройки сравнения сохранены: {path}")
        except Exception as e:                                # noqa: BLE001
            self._error(f"Не удалось сохранить настройки: {e}")

    def _load_compare_settings(self):
        path = filedialog.askopenfilename(title="Загрузить настройки сравнения",
                                          filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            spec = load_compare_preset(path)
        except Exception as e:                                # noqa: BLE001
            self._error(f"Не удалось загрузить настройки: {e}")
            return
        wanted = set(spec.get("antibiotics") or [])
        self.cmp_ab_lb.selection_clear(0, "end")
        for i, ab in enumerate(self.cmp_ab_lb.get(0, "end")):
            if ab in wanted:
                self.cmp_ab_lb.selection_set(i)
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
            self.min_n_entry.insert(0, str(parse_min_significant(spec["min_n"],
                                                                 CMP_MIN_SIGNIFICANT)))
        if spec.get("basis") in self._basis_labels:
            self.basis_menu.set(self._basis_labels[spec["basis"]])
        self._update_cmp_info()
        self.log(f"Настройки сравнения загружены: {os.path.basename(path)}"
                 + ("" if known else " (клиники пресета не найдены — будут взяты все клиники файла)"))

    # ------------------------------------------------------------------ #
    #  Конструктор листов
    # ------------------------------------------------------------------ #
    def _update_builder_info(self):
        if self._is_compare_mode():
            self.builder_info.configure(text="режим сравнения: базовые листы не создаются")
        else:
            self.builder_info.configure(text=f"доп. листов: {len(self._sheet_specs)}")

    def open_sheet_builder(self):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
            return
        if not self._antibiotics_cache:
            messagebox.showwarning(
                "Файл не загружен",
                "Сначала выберите исходный файл — конструктору нужен список антибиотиков.")
            return
        try:
            params = inspect.signature(SheetBuilderDialog.__init__).parameters
        except (TypeError, ValueError):
            params = {}
        if "antibiotics_getter" in params:
            dlg = SheetBuilderDialog(self,
                                     antibiotics_getter=lambda: self._antibiotics_cache,
                                     clinics_getter=lambda: self._clinics_cache)
            self._builder_dlg = dlg
            dlg.wait_window()
            self._builder_dlg = None
            if getattr(dlg, "specs", None) is not None:
                self._accept_specs(dlg.specs)
        else:
            # вариант конструктора с callback-интерфейсом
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
        params = self._run_params()
        compare_mode = self._is_compare_mode()
        mode_txt = self.clinic_menu.get()
        specs = [] if compare_mode else list(self._sheet_specs)
        spec = None
        if compare_mode:
            if len(self.selected_clinics()) < 2:
                self._error("В режиме «Сравнение клиник» отметьте минимум две клиники.")
                return
            spec = self._build_compare_spec()

        preloaded = self._preloaded_for_run()
        self._clear_log()
        self._set_busy("Формирование отчёта…")
        self.log("Начало обработки…")
        self.log(f"Методика: знаменатель n = S+I+R; дедупликация — "
                 f"{self._dedup_labels.get(params['dedup_mode'], params['dedup_mode'])}; "
                 f"база процентов — {params['basis']}; стандарт — {params['breakpoint_standard']}.")
        self.log(f"Порог значимости: " + (f"n ≥ {min_n}." if min_n else "не применяется (0)."))
        if compare_mode:
            self.log(f"Режим: {COMPARE_CLINICS_LABEL}. Клиники: {', '.join(spec['clinics'])}. "
                     f"Антибиотики: "
                     + (f"все ({len(self._antibiotics_cache)})" if not spec['antibiotics']
                        else ", ".join(spec['antibiotics']))
                     + ". Базовые листы 1–3 не создаются.")
        else:
            self.log(f"Клиника/режим: {mode_txt}.")
            if specs:
                self.log(f"План: 3 базовых листа + {len(specs)} из конструктора: "
                         + ", ".join(s.get('name', '?') for s in specs))
        if preloaded is None:
            self.log("Кэш не подходит к текущим параметрам — файл будет прочитан заново.")

        threading.Thread(target=self._excel_worker,
                         args=(input_path, output_path, styled, specs, mode_txt,
                               compare_mode, spec, min_n, params, preloaded),
                         daemon=True).start()

    def _excel_worker(self, input_path, output_path, styled, specs, mode_txt,
                      compare_mode, compare_spec, min_n, params, preloaded):
        try:
            if compare_mode:
                kw = _filter_kwargs(run_clinic_comparison,
                                    dict(preloaded=preloaded,
                                         dedup_mode=params['dedup_mode'],
                                         basis=params['basis']))
                built = run_clinic_comparison(input_path, output_path, compare_spec,
                                              styled=styled, log_func=self.log,
                                              global_min_n=min_n, **kw)
                self.log(f"Результат сохранён: {output_path} "
                         f"(листы: {', '.join(built.keys())})")
            elif mode_txt == ALL_CLINICS_LABEL:
                kw = _filter_kwargs(run_pipeline_multi_clinic, params)
                results = run_pipeline_multi_clinic(input_path, output_path,
                                                    styled=styled, log_func=self.log,
                                                    extra_sheets=specs,
                                                    global_min_n=min_n, **kw)
                listing = "; ".join(f"{cl}: {os.path.basename(p)}"
                                    for cl, p in results.items())
                self.log(f"Создано файлов: {len(results)} — {listing}")
            else:
                clinic = None if mode_txt in (ALL_CLINICS_LABEL, DEFAULT_CLINIC_LABEL) \
                    else mode_txt
                kw = _filter_kwargs(run_pipeline, dict(params, preloaded=preloaded))
                res = run_pipeline(input_path, output_path, styled=styled,
                                   log_func=self.log, extra_sheets=specs,
                                   clinic=clinic, global_min_n=min_n, **kw)
                self.log(f"Результат сохранён: {output_path}")
                if isinstance(res, dict) and res.get("violations"):
                    self.log(f"ВНИМАНИЕ: нарушений инвариантов — {res['violations']}. "
                             f"Откройте лист «Проверки».")
            self._q.put(("done", True, "Готово"))
        except Exception as e:                                # noqa: BLE001
            self.log(f"ОШИБКА: {e}")
            self.log(traceback.format_exc())
            self._q.put(("done", False, "Ошибка обработки"))

    # ------------------------------------------------------------------ #
    #  PDF (тот же busy-guard, что и у Excel)
    # ------------------------------------------------------------------ #
    def run_pdf(self):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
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
        min_n = self.current_min_n()  # ← получаем порог из GUI
        self._set_busy("Формирование PDF…")
        self.log("Запуск генерации PDF-отчёта…")
        threading.Thread(target=self._pdf_worker,
                        args=(input_path, output_path, clinic, min_n),
                        daemon=True).start()

    def _pdf_worker(self, input_path, output_path, clinic, min_n):
        try:
            from pdf_report import generate_pdf_report
            generate_pdf_report(input_path, output_path, clinic=clinic,
                            log_func=self.log, min_n=min_n)  # ← передаём
            self.log(f"PDF-отчёт сохранён: {output_path}")
            self._q.put(("done", True, "PDF готов"))
        except Exception as e:
            self.log(f"ОШИБКА PDF: {e}")
            self.log(traceback.format_exc())
            self._q.put(("done", False, "Ошибка PDF"))

    # ------------------------------------------------------------------ #
    #  Прочее
    # ------------------------------------------------------------------ #
    def open_output_folder(self):
        path = self.output_file.get().strip()
        folder = os.path.dirname(os.path.abspath(path)) if path else ""
        if not folder or not os.path.isdir(folder):
            self.log("Папка результата ещё не выбрана.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)                          # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
            self.log(f"Открыта папка: {folder}")
        except Exception as e:                                # noqa: BLE001
            self.log(f"Не удалось открыть папку: {e}")

    # ------------------------------------------------------------------ #
    #  Окно инструкции
    # ------------------------------------------------------------------ #
    def _on_instruction_click(self):
        """Открыть окно с инструкцией."""
        self._open_instruction_window()
    
    def _open_instruction_window(self):
        """Создаёт и показывает окно интерактивной инструкции."""
        # Создаём отдельное окно
        instr_win = tk.Toplevel(self)
        instr_win.title("Руководство пользователя SIRSTAT")
        instr_win.geometry("900x750")  # Размер окна
        instr_win.transient(self)       # Делаем модальным
        instr_win.grab_set()            # Блокируем основное окно
        
        # Сохраняем ссылку на главное окно для закрытия
        instr_win.master = self
        
        # Основной контейнер с рамкой и заголовком
        main_frame = tk.Frame(instr_win, bg="#1E1E1E", bd=0)
        main_frame.pack(fill="both", expand=True, padx=5, pady=5)
        main_frame.columnconfigure(1, weight=1)  # Контент расширяется
        
        # Заголовок окна
        title_frame = tk.Frame(main_frame, bg="#2D2D30")
        title_frame.pack(fill="x", side="top")
        
        title_label = tk.Label(
            title_frame, text="📘 Руководство пользователя SIRSTAT",
            font=("Segoe UI", 18, "bold"), bg="#2D2D30", fg="white",
            padx=15, pady=10
        )
        title_label.pack(anchor="w")
        
        # Кнопка "⬆ В начало" - круглая кнопка со стрелочкой вверх
        self._top_button_frame = tk.Frame(main_frame, bg="#2D2D30")
        self._top_button_frame.pack(fill="x", side="top", padx=15, pady=(0, 8))
        
        # Создаём круглую кнопку со стрелкой вверх
        top_btn = tk.Canvas(
            self._top_button_frame, width=42, height=42,
            bg="#3B82F6", highlightthickness=0,
            cursor="hand2"
        )
        top_btn.pack(side="left")
        
        # Рисуем стрелочку вверх (↑) внутри кнопки
        cx, cy = 21, 24  # центр круга
        top_btn.create_oval(0, 0, 42, 42, outline="#FFFFFF", width=2)
        # Верхушка стрелки
        top_btn.create_polygon(
            16, 5,
            26, 5,
            21, 28,
            fill="#FFFFFF", tags="arrow"
        )
        
        top_btn.bind("<Button-1>", lambda e: self._go_to_top())  # Клик при нажатии
    
        
        # Интерактивное оглавление слева
        toc_frame = tk.Frame(main_frame, bg="#252526", width=180)
        toc_frame.pack(side="left")
        toc_frame.configure(highlightthickness=1, highlightbackground="#3B82F6", highlightcolor="#3B82F6")
        toc_frame.pack_propagate(False)  # Фиксированная ширина
        
        # Заголовок оглавления
        toc_title = tk.Label(
            toc_frame, text="📑 Содержание",
            font=("Segoe UI", 12, "bold"), bg="#252526", fg="#CCCCCC",
            padx=10, pady=8, anchor="w"
        )
        toc_title.pack(fill="x")
        
        # Список разделов с кнопками
        self._toc_items = []
        sections = [
            ("2. Запуск программы", "§2_запуск"),
            ("3. Выбор исходного файла", "§3_1_исходный"),
            ("3.2. Настройка дедупликации", "§3_2_дедупликация"),
            ("3.3. Установка стандарта breakpoints", "§3_3_breakpoints"),
            ("3.4. Выбор базы процентов", "§3_4_проценты"),
            ("🖱 Навигация и скроллинг", "§0_навигация"),
            ("4. Порог значимости n≥", "§4_порог"),
            ("5. Запуск обработки", "§5_запуск"),
            ("6. Режим «Сравнение клиник»", "§6_сравнение"),
            ("7. Сохранение настроек сравнения", "§7_настройки"),
            ("8. Режим «Все клиники»", "§8_все_клиники"),
            ("9. Конструктор листов Excel", "§9_конструктор"),
            ("10. PDF-отчёт", "§10_pdf"),
            ("11. Журнал обработки", "§11_журнал"),
            ("12. Методические обоснования", "§12_методика"),
            ("13. Типичные ошибки", "§13_ошибки"),
            ("14. Советы по работе", "§14_советы"),
        ]
        
        # Создаём элементы оглавления
        for i, (title, anchor) in enumerate(sections):
            btn = tk.Button(
                toc_frame, text=title,
                font=("Segoe UI", 10), bg="#2D2D30",
                fg="#CCCCCC", activebackground="#3B82F6",
                activeforeground="white", relief="flat"
            )
            btn.pack(fill="x", padx=5, pady=2)
            btn.bind("<Button-1>", lambda e, a=anchor: self._scroll_to_section(a))
            self._toc_items.append((btn, anchor))
        
        # Контейнер для контента (где будет текст)
        content_frame = tk.Frame(main_frame, bg="#1E1E1E")
        content_frame.pack(side="left", fill="both", expand=True)
        self._content_canvas = tk.Canvas(content_frame, bg="#1E1E1E")
        self._content_canvas.pack(fill="both", expand=True)
        
        # Прокручиваем до самого низа при открытии (чтобы было видно конец)
        self._scroll_to_bottom()
        
        # Создаём текстовый виджет с инструкцией
        text_widget = tk.Text(
            self._content_canvas, bg="#1E1E1E", fg="#CCCCCC",
            font=("Segoe UI", 11), bd=0, highlightthickness=0,
            wrap="word"
        )
        text_widget.pack(fill="both", expand=True)
        self._text_widget = text_widget
        
        # Загружаем текст инструкции из файла
        try:
            with open("docs/руководство.txt", "r", encoding="utf-8") as f:
                content = f.read()
            
            # Разбиваем на разделы и создаём ссылки
            self._build_instruction_text(content)
            
            # Добавляем кнопки навигации
            nav_frame = tk.Frame(text_widget, bg="#1E1E1E")
            nav_frame.pack(fill="x", side="bottom")
            
            prev_btn = tk.Button(
                nav_frame, text="⬅ Назад в меню", font=("Segoe UI", 10),
                bg="#6C757D", fg="white", activebackground="#5a636b",
                activeforeground="white", cursor="left_ptr"
            )
            prev_btn.pack(side="left", padx=8, pady=4)
            prev_btn.bind("<Button-1>", lambda e: self._close_instruction_window())
            
            next_btn = tk.Button(
                nav_frame, text="Далее ➡", font=("Segoe UI", 10),
                bg="#3B82F6", fg="white", activebackground="#2c5be4",
                activeforeground="white", cursor="right_ptr"
            )
            next_btn.pack(side="right", padx=8, pady=4)
            next_btn.bind("<Button-1>", lambda e: self._scroll_down())
            
        except Exception as e:
            messagebox.showerror("Ошибка загрузки инструкции", str(e))
    
    def _build_instruction_text(self, content):
        """Преобразует текст инструкции и создаёт заголовки для навигации."""
        lines = content.split('\n')
        text_widget = self._text_widget
        
        # Создаём заголовки для каждого раздела (для поисковой навигации)
        section_titles = [
            ("🖱 НАВИГАЦИЯ И СКРОЛЛИНГ", "§0_навигация"),
            ("ЗАПУСК ПРОГРАММЫ", "§2_запуск"),
            ("ВЫБОР ИСХОДНОГО ФАЙЛА", "§3_1_исходный"),
            ("НАСТРОЙКА ДЕДУПЛИКАЦИИ ИЗОЛАТОВ", "§3_2_дедупликация"),
            ("УСТАНОВКА СТАНДАРТА BREAKPOINTES", "§3_3_breakpoints"),
            ("ВЫБОР БАЗЫ ПРОЦЕНТОВ", "§3_4_проценты"),
            ("ПОРОГ ЗНАЧИМОСТИ n≥", "§4_порог"),
            ("ЗАПУСК ОБРАБОТКИ", "§5_запуск"),
            ("РЕЖИМ «СРАВНЕНИЕ КЛИНИК»", "§6_сравнение"),
            ("СОХРАНЕНИЕ/ЗАГРУЗКА НАСТРОЕК СРАВНЕНИЯ", "§7_настройки"),
            ("РЕЖИМ «ВСЕ КЛИНИКИ»", "§8_все_клиники"),
            ("КОНСТРУКТОР ЛИСТОВ EXCEL", "§9_конструктор"),
            ("PDF-ОТЧЁТ", "§10_pdf"),
            ("ЖУРНАЛ ОБРАБОТКИ", "§11_журнал"),
            ("МЕТОДИЧЕСКИЕ ОБОСНОВАНИЯ", "§12_методика"),
            ("ТИПИЧНЫЕ ОШИБКИ", "§13_ошибки"),
            ("СОВЕТЫ ПО РАБОТЕ", "§14_советы"),
        ]
        
        # Разбиваем текст на разделы и добавляем заголовки
        current_section = None
        section_texts = {}  # храним тексты разделов
        current_text = []
        
        for line in lines:
            for title, anchor in section_titles:
                if title.lower() in line.lower():
                    current_section = (title, anchor)
                    if current_text:  # сохраняем предыдущий раздел
                        section_texts[current_section[1]] = "\n".join(current_text).strip()
                    current_text = [line]
                    break
            else:
                if line.strip():
                    current_text.append(line)
        
        # Добавляем последнюю секцию
        if current_text:
            section_texts[current_section[1]] = "\n".join(current_text).strip()
        
        # Вставляем текст по разделам
        for anchor, text in section_texts.items():
            self._text_widget.insert("end", f"=== {text}\n\n")
        
        text_widget.see("end")
        text_widget.configure(state="disabled")
        
    def _scroll_to_section(self, section_id):
        """Прокрутить к указанному разделу через поисковый алгоритм."""
        # Простой поиск раздела по тексту (создадим секции-заголовки)
        target = section_id.lower()
        
        # Простой скроллинг по разделам не нужен - используем текстовое содержание
== 🖱 НАВИГАЦИЯ И СКРОЛЛИНГ ==

🔹 **Круглая кнопка ⬆** — вверху слева. При нажатии перемещает в начало инструкции.
🔹 **Интерактивное оглавление слева** — каждый раздел можно выделить и открыть. Кнопки подсвечиваются синим при наведении.
🔹 **Кнопка «⬅ Назад в меню»** — закрывает окно инструкции и возвращает к основному интерфейсу.
🔹 **Кнопка «Далее ➡»** — плавная прокрутка вниз для последовательного чтения.

== 2. ЗАПУСК ПРОГРАММЫ ==

1. Откройте `SIRSTAT — копия` и запустите файл `1.py`.
2. В верхней части окна в разделе «Тема» выберите цветовую тему:
   - **System** — следование системным настройкам Windows.
   - **Dark** — тёмная тема (рекомендуется для долгой работы).
   - **Light** — светлая тема.

== 3. ВЫБОР ИСХОДНОГО ФАЙЛА ==

1. В поле **«Исходный файл»** нажмите кнопку **«Обзор…»**.
2. Выберите Excel-файл (`.xlsx`, `.xlsm`, `.xls`) с результатами бактериальных посевов.
3. Программа автоматически предложит сохранить результат обработки рядом с исходным файлом.

**Важно:** Файл должен содержать следующие обязательные колонки:
- `sample_id` — уникальный идентификатор пробы/пациента.
- `organism` — название микроорганизма (например, *E. coli*, *S. aureus*).
- `record_type` — тип записи: «positive», «negative» или «no_growth».
- `antibiotic` — название антибиотика.
- `result` — результат тестирования: «S», «I», «R» или «ND».
- `patient_id` — идентификатор пациента.
- `clinic` — название клиники (опционально).

=== 3.1. Оглавление и навигация ===

В окне инструкции:
- **Круглая кнопка ⬆ вверху слева** — при нажатии перемещает вас в начало инструкции.
- **Интерактивное оглавление слева** — каждый раздел можно выделить и открыть, нажав на него. Кнопки подсвечиваются синим при наведении.
- **Кнопка «⬅ Назад в меню»** — закрывает окно инструкции и возвращает к основному интерфейсу.
- **Кнопка «Далее ➡»** — плавная прокрутка вниз для последовательного чтения.

== 3.2. НАСТРОЙКА ДЕДУПЛИКАЦИИ ИЗОЛАТОВ ==

По умолчанию включена **дедупликация по пациенту + виду** (режим WHONET). Это позволяет избежать двойного учета одного и того же возбудителя у одного пациента в разных пробах.

**Режимы дедупликации:**
- **Выключена** — все изоляты учитываются без фильтрации.
- **Пациент + вид (WHONET)** — первый изолят каждого вида у каждого пациента (стандарт WHONET).
- **Пациент + вид + материал** — первый изоlaat по комбинации «пациент + вид + материал».
- **Пациент + вид + окно N дней** — первые изоляты в скользящем окне N дней.

== 3.3. УСТАНОВКА СТАНДАРТА BREAKPOINTES ==

В поле **«Стандарт breakpoints»** укажите:
- `EUCAST 2026` (рекомендуется)
- `CLSI 2025`

== 3.4. ВЫБОР БАЗЫ ПРОЦЕНТОВ ==

- **S%** — процент только чувствительных.
- **(S+I)%** — проценты по методике EUCAST (рекомендуется для сопоставимости с публикациями).

**Особое внимание:** При n < 30 изолятов процент считается нестабильным.

== 4. ПОРОГ ЗНАЧИМОСТИ n≥ ==

Укажите минимальное количество изолятов (n):
- `0` — без порога (все расчеты).
- Например, `10` — будут включены только клиники с ≥10 изолятами.

== 5. ЗАПУСК ОБРАБОТКИ ==

Нажмите кнопку **«▶ Запустить обработку»** и следите за журналом.

== 6. РЕЖИМ «СРАВНЕНИЕ КЛИНИК» ==

Выберите режим **«Сравнение клиник»» в разделе «Клиника / режим»».

== 7. СОХРАНЕНИЕ/ЗАГРУЗКА НАСТРОЕК СРАВНЕНИЯ ==

- **💾 Сохранить настройки сравнения** — сохраняет параметры в файл `.preset`.
- **📂 Загрузить настройки сравнения** — загружает сохранённые настройки.

== 8. РЕЖИМ «ВСЕ КЛИНИКИ» ==

Выберите **«Все клиники»** для обработки данных как единого массива.

== 9. КОНСТРУКТОР ЛИСТОВ EXCEL ==

Нажмите **«🧩 Конструктор листов…»** для настройки дополнительных листов.

== 10. PDF-ОТЧЁТ ==

Нажмите **«📄 PDF-отчёт»** для генерации PDF-файла со всеми результатами.

== 11. ЖУРНАЛ ОБРАБОТКИ ==

Журнал отображает:
- Временные метки каждого действия.
- Статус операций и ключевые метрики.
- Ошибки (красным цветом с символом ⛔).

== 12. МЕТОДИЧЕСКИЕ ОБОСНОВАНИЯ ==

### 12.1. Дедупликация изолятов

Один и тот же возбудитель у одного пациента может быть выделен несколько раз. Без дедупликации доли S/I/R искажаются.

**Методика:** «Пациент + вид» соответствует стандарту WHONET и рекомендациям ВОЗ GLASS.

### 12.2. Breakpoints (EUCAST/CLSI)

**EUCAST:** Использует увеличенную зону ингибии при S ≥ 1/4 MIC для гарантии бактерицидного эффекта в очаге инфекции.

**CLSI:** Традиционная интерпретация без учёта экспозиции.

### 12.3. Порог n≥ и стабильность процентов

При n < 30 проценты резистентности нестабильны (CLSI M39-A3). Рекомендуется фильтр n≥10–30.

== 13. ТИПИЧНЫЕ ОШИБКИ ==

### ⚠️ Ошибка чтения файла
Проверьте целостность файла и наличие обязательных колонок.

### ⚠️ Нет антибиотиков в списке
Проверьте содержимое исходного файла.

== 14. СОВЕТЫ ПО РАБОТЕ ==

- Сохраняйте настройки сравнения в `.preset` файл.
- Используйте дедупликацию по умолчанию (соответствует WHONET/GLASS).
- Проверяйте журнал обработки для диагностики проблем.
- Не игнорируйте нестабильные проценты при n < 30.

== 15. КОНТАКТЫ И ПОДДЕРЖКА ==

При возникновении проблем изучите журнал и проверьте соответствие файла требованиям.

*Документ подготовлен в соответствии с методическими рекомендациями ВОЗ (GLASS), CLSI и EUCAST.*".format(section_id=section_id)
            self._text_widget.insert("end", headers_text)
            self._text_widget.configure(state="disabled")
            self._text_widget._headers = True
        
        # Поиск раздела в тексте
        for idx, text in enumerate(self._text_widget.get("1.0", "end-1c").split("\n")):
            if section_id.lower() in text.lower():
                # Прокручиваем к найденному разделу
                line_number = int(idx) + 1
                self._text_widget.tag_add(f"{section_id}", f"{line_number}.0", f"{line_number}.end")
                self._text_widget.see(f"{line_number}.0")
                break
    
    def _on_close(self):
        if self._busy:
            if not messagebox.askyesno(
                    "Идёт обработка",
                    "Отчёт ещё формируется. Прервать и выйти?"):
                return
        self.destroy()


if __name__ == "__main__":
    app = App()
    app.mainloop()