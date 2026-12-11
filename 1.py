# coding: utf-8
"""
=============================================================================
SIRSTAT — анализ антибиотикорезистентности и эпидемиологии посевов
Copyright (c) 2026 [Коршунов Константин Сергеевич / Kroshkos]
Все права защищены.
Это программное обеспечение является интеллектуальной собственностью автора.
Использование регулируется Лицензионным соглашением SIRSTAT v1.0 (файл LICENSE).
Коммерческое использование ЗАПРЕЩЕНО без письменного разрешения автора.
По вопросам лицензирования: liot_public@mail.ru
=============================================================================

1.py — графический интерфейс SIRSTAT.

Принципы, сохранённые во всех версиях:
• Потокобезопасность: из фоновых потоков не вызывается ни один метод Tk.
• Единый busy-guard: Excel и PDF не могут выполняться одновременно.
• Файл читается ОДИН раз; результат передаётся в пайплайны как preloaded.
• Смена дедупликации / окна дней / категорий инвалидирует кэш.
• Кнопка «Инструкция» слева от переключателя темы (help_window.py).

Изменения v11:
Базовых листов четыре (добавлен лист «4» — АБГ по локализациям).
Заборы 1–5 поштучно; пробы 6+ отсекаются ядром при загрузке.
Кнопка «Распределение материалов по категориям» (category_editor.py).

Изменения v12:
Настройки сравнения клиник вынесены в модальное окно compare_editor.py.
Высота окна фиксирована; списки больше не выталкивают нижние блоки.

Изменения v14 (новый PDF):
• Кнопка «PDF-отчёт» открывает модальное окно pdf_settings.py: выбор клиники,
  обязательное число пациентов на лечении, уровень детализации, заборы 1–5,
  формат ячейки, топ-N микроорганизмов, порог изолятов, слияние препаратов,
  формат страницы A3/A4, путь сохранения, пресеты.
• В окне показывается точный состав будущего отчёта (страницы, локализации).
• Поддержан пакетный режим: файл на клинику или один PDF с разделами.
• Дедупликация к PDF больше не применяется; порог n≥ к PDF не применяется.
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
    categorize_material,
    count_rows_by_clinic,
    load_data,
    parse_min_significant,
    run_clinic_comparison,
    run_pipeline,
    run_pipeline_multi_clinic,
    _norm,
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

# --- константы ядра v11: мягкий импорт ---------------------------------------
try:
    from app_core import MAX_DRAW_INCLUDED, EXCLUDED_MARKER
except ImportError:                                    # pragma: no cover
    MAX_DRAW_INCLUDED = 5
    EXCLUDED_MARKER = 'EXCLUDED'

# --- модальные редакторы ------------------------------------------------------
try:
    from category_editor import open_category_editor
except ImportError:                                    # pragma: no cover
    open_category_editor = None

try:
    from compare_editor import open_compare_editor
except ImportError:                                    # pragma: no cover
    open_compare_editor = None

# --- новый PDF (v14): окно настройки и расчёт состава отчёта ------------------
try:
    from pdf_settings import open_pdf_settings
except ImportError:                                    # pragma: no cover
    open_pdf_settings = None

try:
    from pdf_report import preview as pdf_preview
except ImportError:                                    # pragma: no cover
    pdf_preview = None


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


# ---------------------------------------------------------------------------
# Совместимость сигнатур и мелкие помощники
# ---------------------------------------------------------------------------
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


def _materials_from_data(data) -> list:
    """Уникальные материалы (локации) из загруженного файла."""
    if data is None or 'material_raw' not in getattr(data, 'columns', []):
        return []
    vals = data['material_raw'].dropna().astype(str).str.strip()
    return sorted({v for v in vals if v}, key=str.lower)


def _mapping_fingerprint(mapping):
    """Стабильный отпечаток пользовательского распределения (для ключа кэша)."""
    if not mapping:
        return None
    return tuple(sorted((str(k), str(v)) for k, v in mapping.items()))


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
        self._cache_key = None          # (path, mtime, dedup_mode, days, mapping_fp)
        self._sheet_specs: list = []
        self._antibiotics_cache: list = []
        self._clinics_cache: list = []
        self._clinic_counts: dict = {}
        self._materials_cache: list = []
        self._custom_categories: dict | None = None
        self._compare_spec: dict | None = None
        self._builder_dlg = None
        self._closing = False

        # ---- состояние нового PDF (v14) ----
        self._pdf_last_settings: dict | None = None   # для кнопки «Как в прошлый раз»
        self._pdf_treated: int | None = None          # последнее введённое число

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
        ctk.CTkLabel(
            title_box,
            text=f"Знаменатель процентов: n = S + I + R · «НД» вынесен в «Охват%» · "
                 f"заборы 1–{MAX_DRAW_INCLUDED} поштучно, "
                 f"{MAX_DRAW_INCLUDED + 1}+ исключаются",
            font=ctk.CTkFont(size=12), text_color=HINT).pack(anchor="w")

        theme_box = ctk.CTkFrame(header, fg_color="transparent")
        theme_box.pack(side="right", padx=24)
        ctk.CTkLabel(theme_box, text="Тема:", font=ctk.CTkFont(size=13)).pack(
            side="left", padx=(0, 8))
        self.theme_menu = ctk.CTkOptionMenu(theme_box,
                                            values=["System", "Dark", "Light"],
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

        if open_pdf_settings is None or pdf_preview is None:
            self.log("ВНИМАНИЕ: новый PDF недоступен — нужны pdf_settings.py "
                     "и pdf_report.py рядом с 1.py.")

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
                     font=ctk.CTkFont(size=13, weight="bold")).pack(
            side="left", padx=(0, 8))
        self.clinic_menu = ctk.CTkOptionMenu(top, values=[ALL_CLINICS_LABEL],
                                             width=300,
                                             command=self._on_clinic_mode_changed)
        self.clinic_menu.pack(side="left")
        self.clinic_menu.set(ALL_CLINICS_LABEL)
        self.scan_info = ctk.CTkLabel(top, text="файл не выбран",
                                      font=ctk.CTkFont(size=12), text_color=HINT)
        self.scan_info.pack(side="left", padx=14)

        # ---- компактная строка режима «Сравнение клиник» ----
        self.compare_bar = ctk.CTkFrame(cinner, fg_color=("gray80", "gray25"),
                                        corner_radius=8)
        self.compare_bar.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self.compare_bar.grid_remove()

        cb_inner = ctk.CTkFrame(self.compare_bar, fg_color="transparent")
        cb_inner.pack(fill="x", padx=10, pady=8)
        self.cmp_btn = ctk.CTkButton(cb_inner, text="⚙  Настройки сравнения…",
                                     width=205, height=32, corner_radius=8,
                                     fg_color=BLUE, hover_color=BLUE_HOVER,
                                     font=ctk.CTkFont(size=13, weight="bold"),
                                     command=self._open_compare_editor)
        self.cmp_btn.pack(side="left")
        self.cmp_summary = ctk.CTkLabel(cb_inner, text="", justify="left",
                                        anchor="w", font=ctk.CTkFont(size=12),
                                        text_color=HINT)
        self.cmp_summary.pack(side="left", padx=12, fill="x", expand=True)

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
                     font=ctk.CTkFont(size=12)).grid(row=0, column=1, padx=14,
                                                     sticky="w")
        self.dedup_menu = ctk.CTkOptionMenu(
            opt, values=list(self._dedup_labels.values()), width=310,
            command=lambda *_: self._on_load_params_changed())
        self.dedup_menu.grid(row=1, column=1, padx=14, sticky="w")
        self.dedup_menu.set(self._dedup_labels.get(
            DEFAULT_DEDUP_MODE, list(self._dedup_labels.values())[0]))
        ctk.CTkLabel(opt, text="применяется к антибиотикограммам (не к PDF)",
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
        self.basis_menu = ctk.CTkOptionMenu(
            opt, values=list(self._basis_labels.values()), width=380,
            command=lambda *_: self._update_compare_summary())
        self.basis_menu.grid(row=1, column=3, padx=14, sticky="w")
        self.basis_menu.set(self._basis_labels.get(
            DEFAULT_BASIS, list(self._basis_labels.values())[0]))
        ctk.CTkLabel(opt, text=f"n < {CLSI_MIN_N}: процент нестабилен (CLSI M39)",
                     font=ctk.CTkFont(size=11), text_color=HINT).grid(
            row=2, column=3, padx=14, sticky="w")

        # --- Распределение материалов по категориям ---
        self.cat_btn = ctk.CTkButton(
            opt, text="📂 Распределение материалов по категориям",
            width=380, height=30, fg_color="transparent", border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_category_editor)
        self.cat_btn.grid(row=3, column=3, padx=14, pady=(12, 0), sticky="w")
        self.cat_info = ctk.CTkLabel(opt, text="используется распределение по умолчанию",
                                     font=ctk.CTkFont(size=11), text_color=HINT,
                                     justify="left", wraplength=380)
        self.cat_info.grid(row=4, column=3, padx=14, sticky="w")

        self.per_clinic_var = tk.BooleanVar(master=self, value=False)
        self.per_clinic_cb = ctk.CTkCheckBox(
            opt, text="Отдельный файл на каждую клинику (режим «Все клиники»)",
            variable=self.per_clinic_var, font=ctk.CTkFont(size=12))
        self.per_clinic_cb.grid(row=5, column=0, columnspan=3, pady=(10, 0),
                                sticky="w")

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

        self.pdf_btn = ctk.CTkButton(actions, text="📄 PDF-отчёт", width=140,
                                     height=40, corner_radius=10,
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
        elif msg.startswith("ВНИМАНИЕ") or "ВНИМАНИЕ" in msg[:20]:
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
        for btn in ("cat_btn", "cmp_btn"):
            if hasattr(self, btn):
                getattr(self, btn).configure(state="disabled")
        self.progress.start()
        self.status.configure(text=status_text)

    def _finish_task(self, ok: bool, status_text: str):
        self._busy = False
        self.progress.stop()
        self.progress.set(0)
        self.run_btn.configure(state="normal", text="▶  Запустить обработку",
                               fg_color=ACCENT)
        self.pdf_btn.configure(state="normal", text="📄 PDF-отчёт")
        for btn in ("cat_btn", "cmp_btn"):
            if hasattr(self, btn):
                getattr(self, btn).configure(state="normal")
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

    def _load_params(self) -> dict:
        """Параметры, влияющие на загрузку файла (кэш)."""
        return dict(dedup_mode=self.current_dedup_mode(),
                    dedup_days=self.current_dedup_days(),
                    custom_mapping=self._custom_categories)

    def _on_load_params_changed(self):
        """Дедупликация / окно / категории влияют на загрузку — кэш сбрасываем."""
        if self._closing:
            return
        self._preloaded = None
        self._cache_key = None
        if self.input_file.get().strip():
            self._start_scan()

    # ------------------------------------------------------------------ #
    #  Распределение материалов по категориям
    # ------------------------------------------------------------------ #
    def _update_cat_info(self):
        if not hasattr(self, "cat_info"):
            return
        n_mat = len(self._materials_cache)
        if self._custom_categories:
            cats = {v for v in self._custom_categories.values() if v != EXCLUDED_MARKER}
            n_excl = sum(1 for v in self._custom_categories.values()
                         if v == EXCLUDED_MARKER)
            self.cat_info.configure(
                text=f"пользовательское · категорий: {len(cats)} · "
                     f"исключено материалов: {n_excl}",
                text_color=ACCENT)
        else:
            txt = "используется распределение по умолчанию"
            if n_mat:
                txt += f" · материалов в файле: {n_mat}"
            self.cat_info.configure(text=txt, text_color=HINT)

    def _is_default_mapping(self, mapping: dict) -> bool:
        if not mapping:
            return True
        for m in self._materials_cache:
            default_cat = categorize_material(m)[0]
            if mapping.get(_norm(m), default_cat) != default_cat:
                return False
        known = {_norm(m) for m in self._materials_cache}
        return all(k in known for k in mapping)

    def _open_category_editor(self):
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.",
                                parent=self)
            return
        if open_category_editor is None:
            messagebox.showerror(
                "Модуль не найден",
                "Не найден файл category_editor.py.\n"
                "Положите его рядом с 1.py и перезапустите программу.",
                parent=self)
            return
        if not self._materials_cache:
            messagebox.showwarning(
                "Файл не загружен",
                "Сначала выберите исходный файл — программе нужен список "
                "материалов (локализаций) из выгрузки.", parent=self)
            return
        result = open_category_editor(self, self._materials_cache,
                                      self._custom_categories)
        if result is None:
            self.log("Распределение материалов: изменения отменены.")
            return
        if self._is_default_mapping(result):
            self._custom_categories = None
            self.log("Распределение материалов возвращено к значениям по умолчанию.")
        else:
            self._custom_categories = dict(result)
            cats = {v for v in result.values() if v != EXCLUDED_MARKER}
            n_excl = sum(1 for v in result.values() if v == EXCLUDED_MARKER)
            self.log(f"Распределение материалов обновлено: категорий {len(cats)}, "
                     f"исключено материалов {n_excl}.")
        self._update_cat_info()
        self._preloaded = None
        self._cache_key = None
        if self.input_file.get().strip():
            self.log("Перечитывание файла с новым распределением материалов…")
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
            self.output_file.set(os.path.join(dirname,
                                              f"{name}_обработанный_{stamp}.xlsx"))
        if self._sheet_specs:
            self.log(f"Список антибиотиков меняется — спецификации конструктора "
                     f"сброшены ({len(self._sheet_specs)} шт.). Соберите листы заново.")
        self._sheet_specs = []
        self._update_builder_info()
        self._preloaded = None
        self._cache_key = None
        self._antibiotics_cache = []
        self._clinics_cache = []
        self._clinic_counts = {}
        self._materials_cache = []
        self._populate_clinics([], {})
        if self._custom_categories:
            self.log("Пользовательское распределение материалов сохранено "
                     "и будет применено к новому файлу.")
        if self._compare_spec:
            self.log("Настройки сравнения сохранены; клиники и препараты будут "
                     "сопоставлены с новым файлом.")
        self._update_cat_info()
        self._update_compare_summary()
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
            materials = _materials_from_data(data)
            counts = count_rows_by_clinic(data)
            n_samples = (int(data['sample_id'].nunique())
                         if 'sample_id' in data.columns else len(data))
            n_iso = int(data['is_positive'].sum())
            n_neg = (int(data['record_type'].eq('no_growth').sum())
                     if 'record_type' in data.columns else 0)
            n_pat = int(data['patient_id'].nunique())
            key = (path, os.path.getmtime(path), params['dedup_mode'],
                   params['dedup_days'],
                   _mapping_fingerprint(params.get('custom_mapping')))
            self._q.put(("scan", token, dict(
                preloaded=preloaded, clinics=clinics, antibiotics=list(antibiotics),
                materials=materials, counts=counts, key=key)))
            self.log(f"Файл прочитан за {time.time() - t0:.1f} с: проб {n_samples}, "
                     f"изолятов {n_iso}, без роста {n_neg}, пациентов {n_pat}, "
                     f"антибиотиков {len(antibiotics)}, клиник {len(clinics)}, "
                     f"материалов {len(materials)}.")
            meta = (getattr(data, 'attrs', {}) or {}).get('meta', {})
            n_excl_draw = int(meta.get('excluded_draw_samples', 0) or 0)
            if n_excl_draw:
                self.log(f"Заборы {MAX_DRAW_INCLUDED + 1}+ исключены: {n_excl_draw} проб "
                         f"(учитываются заборы 1–{MAX_DRAW_INCLUDED} поштучно).")
            excl_mats = meta.get('excluded_materials') or []
            if excl_mats:
                self.log("Материалы исключены по настройке пользователя: "
                         + ", ".join(map(str, excl_mats)) + ".")
            untested = (getattr(data, 'attrs', {}) or {}).get('untested')
            if untested is not None and len(untested):
                self.log(f"Препаратов без определений: {len(untested)} — "
                         f"лист «Не тестировались».")
            if str(meta.get('patient_key', '')).startswith('номер строки'):
                self.log("ВНИМАНИЕ: идентификатор пациента не найден — каждый isolate "
                         "считается отдельным пациентом; карточка «пациентов» в PDF "
                         "будет недостоверной.")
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
            self._clinic_counts = {}
            self._materials_cache = []
            self._populate_clinics([], {})
            self._update_cat_info()
            self._update_compare_summary()
            self.scan_info.configure(text="файл не прочитан")
            messagebox.showerror("Не удалось прочитать файл", payload["error"],
                                 parent=self)
            return
        self._preloaded = payload["preloaded"]
        self._cache_key = payload["key"]
        self._antibiotics_cache = payload["antibiotics"]
        self._clinics_cache = payload["clinics"]
        self._materials_cache = payload.get("materials", [])
        self._populate_clinics(payload["clinics"], payload["counts"])
        self._update_cat_info()
        self._update_compare_summary()
        self.scan_info.configure(
            text=f"клиник: {len(payload['clinics'])} · "
                 f"антибиотиков: {len(payload['antibiotics'])} · "
                 f"материалов: {len(self._materials_cache)}")

    def _preloaded_for_run(self):
        path = self.input_file.get().strip()
        if not path or self._preloaded is None or self._cache_key is None:
            return None
        p = self._load_params()
        try:
            key = (path, os.path.getmtime(path), p['dedup_mode'],
                   p['dedup_days'], _mapping_fingerprint(p.get('custom_mapping')))
        except OSError:
            return None
        return self._preloaded if key == self._cache_key else None

    # ------------------------------------------------------------------ #
    #  Клиники и режим сравнения
    # ------------------------------------------------------------------ #
    def _is_compare_mode(self):
        return self.clinic_menu.get() == COMPARE_CLINICS_LABEL

    def _on_clinic_mode_changed(self, choice, auto_open=True):
        compare = choice == COMPARE_CLINICS_LABEL
        if compare:
            self.compare_bar.grid()
            self.builder_btn.configure(state="disabled")
            self.builder_info.configure(text="режим сравнения: листы 1–4 не создаются")
            self.per_clinic_cb.configure(state="disabled")
            self.per_clinic_var.set(False)
        else:
            self.compare_bar.grid_remove()
            self.builder_btn.configure(state="normal")
            self.per_clinic_cb.configure(state="normal")
            self._update_builder_info()
        self._update_compare_summary()
        if compare and auto_open and not self._closing:
            self.after(120, self._open_compare_editor)

    def _populate_clinics(self, clinics, counts=None):
        self._clinic_counts = dict(counts or {})
        values = [ALL_CLINICS_LABEL] + list(clinics) + [COMPARE_CLINICS_LABEL]
        self.clinic_menu.configure(values=values)
        if self.clinic_menu.get() not in values:
            self.clinic_menu.set(ALL_CLINICS_LABEL)
            self._on_clinic_mode_changed(ALL_CLINICS_LABEL, auto_open=False)
        self._update_compare_summary()

    # ---- настройки сравнения (модальное окно) ----
    def _effective_clinics(self) -> list:
        known = list(self._clinics_cache)
        if not self._compare_spec:
            return known
        saved = [c for c in (self._compare_spec.get("clinics") or []) if c in known]
        return saved or known

    def _build_compare_spec(self) -> dict:
        s = dict(self._compare_spec or {})
        known_cl = list(self._clinics_cache)
        known_ab = set(self._antibiotics_cache)
        clinics = [c for c in (s.get("clinics") or []) if c in known_cl] or known_cl
        antibiotics = [a for a in (s.get("antibiotics") or []) if a in known_ab]
        by = [g for g in (s.get("compare_by") or ["organism", "material_raw"])
              if g in ("organism", "material_raw")] or ["organism"]
        return {
            "name": str(s.get("name") or "Сравнение клиник"),
            "mode": COMPARE_CLINICS_KEY,
            "clinics": clinics,
            "antibiotics": antibiotics,
            "compare_by": by,
            "filter": str(s.get("filter") or "positive_only"),
            "min_n": parse_min_significant(s.get("min_n"), CMP_MIN_SIGNIFICANT),
            "basis": s.get("basis") or self.current_basis(),
            "dedup": self.current_dedup_mode(),
            "metrics": ["ab"],
        }

    def _update_compare_summary(self):
        if not hasattr(self, "cmp_summary") or not self._is_compare_mode():
            return
        n_all = len(self._antibiotics_cache)
        if not self._antibiotics_cache and not self._clinics_cache:
            self.cmp_summary.configure(
                text="Выберите исходный файл — затем настройте сравнение.",
                text_color=HINT)
            return
        if len(self._clinics_cache) < 2:
            self.cmp_summary.configure(
                text="⛔ В файле меньше двух клиник — сравнение невозможно.",
                text_color=DANGER)
            return
        spec = self._build_compare_spec()
        cl = spec["clinics"]
        if len(cl) < 2:
            self.cmp_summary.configure(
                text="⚠ Отметьте минимум две клиники в «Настройках сравнения».",
                text_color=WARN)
            return
        n_ab = len(spec["antibiotics"])
        ab_txt = (f"препараты: все ({n_all})" if not n_ab
                  else f"препараты: {n_ab} из {n_all}")
        cl_txt = f"клиники: {len(cl)} из {len(self._clinics_cache)}"
        by_txt = " × ".join("микроорганизм" if k == "organism" else "материал"
                            for k in spec["compare_by"])
        basis_txt = "S%" if spec["basis"] == "S" else "(S+I)%"
        self.cmp_summary.configure(
            text=f"{ab_txt} · {cl_txt} · разрез: {by_txt} · "
                 f"n ≥ {spec['min_n']} · база {basis_txt}",
            text_color=HINT)

    def _open_compare_editor(self):
        if self._closing:
            return
        if self._busy:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.",
                                parent=self)
            return
        if open_compare_editor is None:
            messagebox.showerror(
                "Модуль не найден",
                "Не найден файл compare_editor.py.\n"
                "Положите его рядом с 1.py и перезапустите программу.",
                parent=self)
            return
        if not self._antibiotics_cache:
            messagebox.showwarning(
                "Файл не загружен",
                "Сначала выберите исходный файл — для сравнения нужны "
                "списки антибиотиков и клиник.", parent=self)
            return
        if len(self._clinics_cache) < 2:
            messagebox.showwarning(
                "Мало клиник",
                "В исходном файле найдено меньше двух клиник.\n"
                "Режим сравнения недоступен — используйте «Все клиники».",
                parent=self)
            return
        result = open_compare_editor(
            self, self._antibiotics_cache, self._clinics_cache,
            counts=self._clinic_counts,
            current=self._build_compare_spec(),
            defaults=dict(basis=self.current_basis(),
                          dedup=self.current_dedup_mode(),
                          min_n=self.current_min_n() or CMP_MIN_SIGNIFICANT))
        if result is None:
            self.log("Настройки сравнения: изменения отменены.")
            self._update_compare_summary()
            return
        self._compare_spec = dict(result)
        self._update_compare_summary()
        self.log(f"Сравнение настроено: клиник {len(result['clinics'])}, "
                 f"препаратов {len(result['antibiotics']) or 'все'}, "
                 f"разрез {' × '.join(result['compare_by'])}, "
                 f"порог n ≥ {result['min_n']}, база {result['basis']}.")
        new_dedup = result.get("dedup")
        if new_dedup in self._dedup_labels and new_dedup != self.current_dedup_mode():
            self.dedup_menu.set(self._dedup_labels[new_dedup])
            self.log("Режим дедупликации изменён — файл перечитывается.")
            self._on_load_params_changed()

    # ------------------------------------------------------------------ #
    #  Конструктор листов
    # ------------------------------------------------------------------ #
    def _update_builder_info(self):
        if self._is_compare_mode():
            self.builder_info.configure(text="режим сравнения: листы 1–4 не создаются")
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
        params = self._load_params()
        compare_mode = self._is_compare_mode()
        mode_txt = self.clinic_menu.get()
        per_clinic = bool(self.per_clinic_var.get()) and mode_txt == ALL_CLINICS_LABEL
        specs = [] if compare_mode else list(self._sheet_specs)
        spec = None
        if compare_mode:
            if len(self._clinics_cache) < 2:
                self._error("В файле меньше двух клиник — сравнение невозможно.")
                return
            spec = self._build_compare_spec()
            if len(spec["clinics"]) < 2:
                self._error("В режиме «Сравнение клиник» отметьте минимум две клиники "
                            "в окне «Настройки сравнения».")
                return
            min_n = spec["min_n"]
            basis = spec["basis"]
        else:
            min_n = self.current_min_n()
            basis = self.current_basis()
        preloaded = self._preloaded_for_run()

        self._clear_log()
        self.log("Начало обработки…")
        self.log(f"Методика: знаменатель n = S+I+R; дедупликация — "
                 f"{self._dedup_labels.get(params['dedup_mode'], params['dedup_mode'])}; "
                 f"база процентов — {basis}.")
        self.log(f"Заборы: учитываются 1–{MAX_DRAW_INCLUDED} поштучно; "
                 f"{MAX_DRAW_INCLUDED + 1}+ отсекаются и не участвуют в расчётах.")
        if self._custom_categories:
            n_excl = sum(1 for v in self._custom_categories.values()
                         if v == EXCLUDED_MARKER)
            self.log(f"Распределение материалов: пользовательское "
                     f"(исключено материалов: {n_excl}).")
        else:
            self.log("Распределение материалов: по умолчанию.")
        self.log("Порог значимости: "
                 + (f"n ≥ {min_n}." if min_n else "не применяется (0)."))
        if compare_mode:
            self.log(f"Режим: {COMPARE_CLINICS_LABEL}. Лист «{spec['name']}». "
                     f"Клиники: {', '.join(spec['clinics'])}. "
                     + ("Антибиотики: все." if not spec['antibiotics']
                        else f"Антибиотики: {len(spec['antibiotics'])} шт.")
                     + f" Разрез: {' × '.join(spec['compare_by'])}."
                     + " Базовые листы 1–4 не создаются.")
        else:
            self.log(f"Клиника/режим: {mode_txt}"
                     + (" (отдельный файл на клинику)" if per_clinic else "") + ".")
            self.log("Базовые листы: 1 — посевы; 2 — микроорганизмы по заборам; "
                     "3 — АБГ по микроорганизмам; 4 — АБГ по локализациям.")
            if specs:
                self.log(f"План: 4 базовых листа + {len(specs)} из конструктора: "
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
        custom_mapping = params.get('custom_mapping')
        if compare_mode:
            kw = _filter_kwargs(run_clinic_comparison,
                                dict(preloaded=preloaded,
                                     dedup_mode=params['dedup_mode'],
                                     basis=basis,
                                     custom_mapping=custom_mapping))
            built = run_clinic_comparison(input_path, output_path, compare_spec,
                                          styled=styled, log_func=self.log,
                                          global_min_n=min_n, **kw)
            self.log(f"Результат сохранён: {output_path} "
                     f"(листы: {', '.join(built.keys())})")
        elif per_clinic:
            kw = _filter_kwargs(run_pipeline_multi_clinic,
                                dict(params, basis=basis,
                                     custom_mapping=custom_mapping))
            results = run_pipeline_multi_clinic(input_path, output_path,
                                                styled=styled, log_func=self.log,
                                                extra_sheets=specs,
                                                global_min_n=min_n, **kw)
            listing = "; ".join(f"{cl}: {os.path.basename(p)}"
                                for cl, p in results.items())
            self.log(f"Создано файлов: {len(results)} — {listing}")
        else:
            clinic = (None if mode_txt in (ALL_CLINICS_LABEL, DEFAULT_CLINIC_LABEL)
                      else mode_txt)
            kw = _filter_kwargs(run_pipeline,
                                dict(params, basis=basis, preloaded=preloaded,
                                     custom_mapping=custom_mapping))
            res = run_pipeline(input_path, output_path, styled=styled,
                               log_func=self.log, extra_sheets=specs,
                               clinic=clinic, global_min_n=min_n, **kw)
            self.log(f"Результат сохранён: {output_path}")
            if isinstance(res, dict) and res.get("violations"):
                self.log(f"ВНИМАНИЕ: нарушений инвариантов — {res['violations']}. "
                         f"Откройте лист «Проверки».")

    # ------------------------------------------------------------------ #
    #  PDF v14 (тот же busy-guard, что и у Excel)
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
        if open_pdf_settings is None or pdf_preview is None:
            messagebox.showerror(
                "Модуль не найден",
                "Для нового PDF-отчёта нужны файлы pdf_settings.py и pdf_report.py.\n"
                "Положите их рядом с 1.py и перезапустите программу.",
                parent=self)
            return
        preloaded = self._preloaded_for_run()
        if preloaded is None:
            self.log("PDF: файл ещё не прочитан (или параметры изменились) — "
                     "запущено чтение. Повторите нажатие после его завершения.")
            messagebox.showinfo(
                "Чтение файла",
                "Дождитесь сообщения «Файл прочитан…» в журнале "
                "и нажмите «PDF-отчёт» снова.", parent=self)
            self._start_scan()
            return

        data, antibiotics = preloaded[2], preloaded[3]
        cmap = self._custom_categories
        basename = os.path.splitext(os.path.basename(input_path))[0]
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        default_path = os.path.join(os.path.dirname(input_path),
                                    f"{basename}_отчёт_{stamp}.pdf")

        def _preview(opts):
            return pdf_preview(data, antibiotics, options=opts,
                               custom_mapping=cmap, clinic=opts.get('clinic'))

        settings = open_pdf_settings(
            self, clinics=list(self._clinics_cache), preview_getter=_preview,
            last_settings=self._pdf_last_settings, default_path=default_path,
            treated_default=self._pdf_treated)
        if settings is None:
            self.log("PDF: настройка отчёта отменена пользователем.")
            return

        settings = dict(settings)
        self._pdf_last_settings = {k: v for k, v in settings.items()
                                   if k not in ('treated_patients', 'treated_by_clinic')}
        if settings.get('treated_patients'):
            self._pdf_treated = int(settings['treated_patients'])

        output_path = settings.pop('output_path')
        open_after = bool(settings.pop('open_after', False))
        treated = settings.pop('treated_patients', None)

        self.log(f"PDF: {settings.get('page_format', 'A3')} альбомный · детализация "
                 f"{settings.get('detail_level')} · заборы {settings.get('draws_mode')} · "
                 f"слияние препаратов "
                 f"{'вкл' if settings.get('merge_ab') else 'выкл'} · "
                 f"режим {settings.get('batch_mode')}.")
        self.log(f"PDF: дедупликация отключена; заборы 1–{MAX_DRAW_INCLUDED}, "
                 f"{MAX_DRAW_INCLUDED + 1}+ исключены; порог n≥ не применяется.")
        if self._custom_categories:
            self.log("PDF: применяется пользовательское распределение материалов.")
        self._run_bg(lambda: self._pdf_worker(input_path, output_path, settings,
                                              preloaded, treated, open_after),
                     "Формирование PDF…")

    def _pdf_worker(self, input_path, output_path, settings, preloaded,
                    treated, open_after):
        params = self._load_params()
        wanted = dict(dedup_mode=params['dedup_mode'],
                      custom_mapping=params.get('custom_mapping'),
                      preloaded=preloaded,
                      treated_patients=treated,
                      options=settings)
        kw = _filter_kwargs(core_run_pdf_report, wanted)
        missing = [k for k in ('treated_patients', 'options') if k not in kw]
        if missing:
            self.log("ВНИМАНИЕ: app_core.py устарел — не принимает "
                     + ", ".join(missing)
                     + ". Обновите app_core.py, иначе PDF будет старого формата.")
        made = core_run_pdf_report(input_path, output_path,
                                   clinic=settings.get('clinic'),
                                   log_func=self.log, **kw)
        made = list(made) if isinstance(made, (list, tuple)) else [made]
        self.log(f"PDF-отчётов создано: {len(made)}")
        for p in made:
            self.log(f"PDF-отчёт сохранён: {p}")
        if open_after and made:
            self._ui(lambda: self._open_file(made[0]))

    def _open_file(self, path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)                        # noqa: S606
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
            self.log(f"Открыт файл: {os.path.basename(path)}")
        except Exception as e:                            # noqa: BLE001
            self.log(f"Не удалось открыть PDF: {e}")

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