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
sheet_builder.py — конструктор дополнительных листов отчёта (исправленная версия).

Используется как модальное окно из основного приложения (1.py):
    dlg = SheetBuilderDialog(parent, antibiotics_getter=lambda: [...],
                             clinics_getter=lambda: [...])
    dlg.wait_window()
    if dlg.specs is not None:      # None = окно закрыли без применения
        specs = dlg.specs

Что исправлено относительно исходной версии:
  * «Отмена» больше не стирает настройки: self.specs = None до нажатия «Применить».
  * MultiSelectFrame: невалидная опция Tk `fgcolor` → `fg`; класс реально используется
    (список антибиотиков с поиском, счётчиком и прокруткой).
  * Пресеты: выбор антибиотиков восстанавливается и для матричных режимов,
    а также matrix_rows / dedup / basis / include_variants / clinics / min_n.
  * Строки матрицы больше не игнорируются: выбранные поля уходят в spec['matrix_rows'].
  * Режим «Сравнение клиник»: недоступные поля группировки блокируются,
    а не молча игнорируются ядром.
  * Переключение режима не теряет выбранные метрики и группировки (бэкап/восстановление).
  * Проверка имён: санитизация, зарезервированные имена, дубликаты после обрезки до 31.
  * Корректная модальность (wait_visibility → grab_set), Escape/крестик = отмена.
  * Добавлены элементы подтверждённой методики: дедупликация, база процентов,
    включение вариантов препаратов в «Все антибиотики».
  * Корректные __init__ / __name__ == "__main__", восстановлена лицензионная шапка.
"""

from __future__ import annotations

import json
import os
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from app_core import (
    GROUP_FIELDS, METRIC_OPTIONS, FILTER_OPTIONS, validate_spec,
    save_sheet_specs, load_sheet_specs, SHEET_TEMPLATES, TOTAL_GROUP_KEY,
    AB_ALL_KEY, AB_ALL_LABEL, COMPARE_CLINICS_KEY, parse_min_significant,
    MATRIX_AB_ORG_KEY, MATRIX_AB_ONLY_KEY, MATRIX_AB_ORG_LABEL,
    MATRIX_AB_ONLY_LABEL,
)

# --- Новые параметры ядра: импортируем мягко (совместимость со старым ядром) ---
try:
    from app_core import (DEDUP_MODES, BASIS_OPTIONS, DEFAULT_DEDUP_MODE,
                          DEFAULT_BASIS, DEFAULT_MIN_SIGNIFICANT,
                          RESERVED_SHEETS, sanitize_sheet_name)
except ImportError:                                    # pragma: no cover
    DEDUP_MODES = {
        'off': 'Выключена (все изоляты)',
        'patient_species': 'Пациент + вид (WHONET, первый изолят)',
        'patient_species_material': 'Пациент + вид + материал',
        'patient_species_period': 'Пациент + вид + окно N дней',
    }
    BASIS_OPTIONS = {'S': 'S% — только чувствительные',
                     'SI': '(S+I)% — I по EUCAST = чувств. при увеличенной экспозиции'}
    DEFAULT_DEDUP_MODE = 'patient_species'
    DEFAULT_BASIS = 'S'
    DEFAULT_MIN_SIGNIFICANT = 0
    RESERVED_SHEETS = {'1', '2', '3', '4','Сводка', 'Данные', 'RSI',
                       'Исключено', 'Не тестировались', 'Проверки'}

    def sanitize_sheet_name(name, used=None):
        bad = set(':\\/?*[]')
        s = ''.join(c for c in str(name or 'Лист') if c not in bad).strip() or 'Лист'
        return s[:31]

try:
    from app_core import CLSI_MIN_N
except ImportError:                                    # pragma: no cover
    CLSI_MIN_N = 30


ACCENT = "#2CC98F"
DANGER = "#E35D4A"
BLUE = "#3B82F6"
HINT_COLOR = ("gray40", "gray65")
WARN_COLOR = ("#B45309", "#F59E0B")

MODE_NORMAL_LABEL = "Обычный лист (группировка и метрики)"
MODE_COMPARE_LABEL = "⚖️ Сравнение клиник (АБГ по разным клиникам)"

_MODE_LABELS = {
    MODE_NORMAL_LABEL: "",
    MODE_COMPARE_LABEL: COMPARE_CLINICS_KEY,
    MATRIX_AB_ORG_LABEL: MATRIX_AB_ORG_KEY,
    MATRIX_AB_ONLY_LABEL: MATRIX_AB_ONLY_KEY,
}
_MODE_BY_KEY = {v: k for k, v in _MODE_LABELS.items() if v}
_MATRIX_KEYS = (MATRIX_AB_ORG_KEY, MATRIX_AB_ONLY_KEY)
_GROUP_ORDER = [k for k, _ in GROUP_FIELDS]
_GROUP_LABELS = dict(GROUP_FIELDS)
_COMPARE_GROUPS = ("organism", "material_raw")


def _is_matrix_mode(mode_key) -> bool:
    return mode_key in _MATRIX_KEYS


def _lb_colors() -> dict:
    """Цвета tk.Listbox под текущую тему CustomTkinter."""
    light = ctk.get_appearance_mode() == "Light"
    return dict(bg="#ebeef3" if light else "#2b2b2b",
                fg="#111318" if light else "#e5e5e5",
                selectbackground=BLUE, selectforeground="white",
                highlightthickness=1,
                highlightbackground="#c3c8d0" if light else "#555555")


class MultiSelectFrame(ctk.CTkFrame):
    """Список множественного выбора с поиском, счётчиком и прокруткой.

    В исходной версии класс падал при создании (опция Tk `fgcolor` не существует)
    и нигде не использовался. Здесь он исправлен и применён для выбора антибиотиков.
    """

    def __init__(self, master, values=None, height=150, on_change=None,
                 search=True, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self._all: list[str] = list(values or [])
        self._on_change = on_change
        self._selected: set[str] = set()

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", pady=(0, 4))
        top.columnconfigure(0, weight=1)
        self.search_var = ctk.StringVar()
        if search:
            e = ctk.CTkEntry(top, textvariable=self.search_var, height=26,
                             placeholder_text="Поиск по названию…")
            e.grid(row=0, column=0, sticky="ew", padx=(0, 6))
            self.search_var.trace_add("write", lambda *_: self._refilter())
        btns = ctk.CTkFrame(top, fg_color="transparent")
        btns.grid(row=0, column=1, sticky="e")
        ctk.CTkButton(btns, text="Все", width=52, height=26,
                      fg_color="transparent", border_width=1,
                      command=self.select_all).pack(side="left", padx=(0, 4))
        ctk.CTkButton(btns, text="Снять", width=58, height=26,
                      fg_color="transparent", border_width=1,
                      command=self.clear_selection).pack(side="left")

        box = ctk.CTkFrame(self, fg_color="transparent")
        box.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(box, selectmode="extended",
                                  height=max(3, height // 22),
                                  exportselection=False, activestyle="none",
                                  font=("Segoe UI", 11), relief="flat",
                                  **_lb_colors())
        sb = ctk.CTkScrollbar(box, command=self.listbox.yview, width=14)
        self.listbox.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.listbox.pack(side="left", fill="both", expand=True)
        self.listbox.bind("<<ListboxSelect>>", lambda *_: self._remember())

        self.counter = ctk.CTkLabel(self, text="", font=ctk.CTkFont(size=11),
                                    text_color=HINT_COLOR)
        self.counter.pack(anchor="w", pady=(3, 0))
        self.set_values(self._all)

    # ------------------------------------------------------------------ #
    def _remember(self):
        """Запоминает выбор с учётом фильтра: скрытые элементы не теряются."""
        visible = set(self.listbox.get(0, "end"))
        chosen = {self.listbox.get(i) for i in self.listbox.curselection()}
        self._selected = (self._selected - visible) | chosen
        self._update_counter()
        if self._on_change:
            try:
                self._on_change()
            except Exception:
                pass

    def _update_counter(self):
        n, total = len(self._selected), len(self._all)
        if not total:
            text = "Список пуст — выберите исходный файл на главном окне."
        elif n:
            text = f"Выбрано: {n} из {total}."
        else:
            text = f"Ничего не выбрано (всего в файле: {total})."
        self.counter.configure(text=text)

    def _refilter(self):
        q = self.search_var.get().strip().lower()
        self.listbox.delete(0, "end")
        for v in self._all:
            if q and q not in str(v).lower():
                continue
            self.listbox.insert("end", v)
            if v in self._selected:
                self.listbox.selection_set(self.listbox.size() - 1)
        self._update_counter()

    def set_values(self, values):
        self._all = [str(v) for v in (values or [])]
        self._selected &= set(self._all)
        self._refilter()

    def get_selected(self) -> list[str]:
        self._remember()
        return [v for v in self._all if v in self._selected]

    def set_selected(self, items):
        self._selected = {str(i) for i in (items or [])} & set(self._all)
        self._refilter()

    def select_all(self):
        q = self.search_var.get().strip().lower()
        for v in self._all:
            if not q or q in str(v).lower():
                self._selected.add(v)
        self._refilter()
        if self._on_change:
            try:
                self._on_change()
            except Exception:
                pass

    def clear_selection(self):
        q = self.search_var.get().strip().lower()
        if q:
            for v in list(self._selected):
                if q in str(v).lower():
                    self._selected.discard(v)
        else:
            self._selected.clear()
        self._refilter()
        if self._on_change:
            try:
                self._on_change()
            except Exception:
                pass

    def refresh_theme(self):
        self.listbox.configure(**_lb_colors())


class SheetCard(ctk.CTkFrame):
    """Карточка одного дополнительного листа."""

    def __init__(self, master, index, spec=None, antibiotics_getter=None,
                 clinics_getter=None, on_delete=None, on_duplicate=None):
        super().__init__(master, fg_color=("gray84", "gray22"), corner_radius=10)
        self.index = index
        self._on_delete = on_delete
        self._on_duplicate = on_duplicate
        self._antibiotics_getter = antibiotics_getter or (lambda: [])
        self._clinics_getter = clinics_getter or (lambda: [])
        self._suppress = False
        self._ab_key: dict[str, str] = {}
        self._pending_ab = None
        self._clinic_vars: dict[str, tk.BooleanVar] = {}
        self._clinic_widgets: list = []
        self._clinics_user_choice: set[str] | None = None

        spec = dict(spec or {})
        mode_key = spec.get("mode") or spec.get("matrix_mode") or ""
        if mode_key not in _MODE_BY_KEY:
            mode_key = ""

        # состояние выборов (переживает переключение режимов)
        self._group_state: dict[str, bool] = {}
        self._metric_state: dict[str, bool] = {}
        default_groups = spec.get("matrix_rows") or spec.get("groups") or []
        if mode_key == COMPARE_CLINICS_KEY:
            default_groups = spec.get("compare_by") or ["organism"]
        if not default_groups:
            default_groups = (["organism", "material_raw"]
                              if mode_key == MATRIX_AB_ORG_KEY else ["organism"])
        for k in _GROUP_ORDER:
            self._group_state[k] = k in default_groups
        default_metrics = spec.get("metrics") or ["total", "positive", "pct_positive"]
        for k, _ in METRIC_OPTIONS:
            self._metric_state[k] = k in default_metrics

        self._build(spec, mode_key)
        self.refresh_antibiotics()
        self.set_clinics(self._clinics_getter(), checked=spec.get("clinics"))
        self._apply_mode_layout()
        self.apply_spec(spec, initial=True)

    # ------------------------------------------------------------------ #
    #  Построение интерфейса
    # ------------------------------------------------------------------ #
    def _build(self, spec: dict, mode_key: str):
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(10, 2))
        self.title_label = ctk.CTkLabel(head, text=f"🧩  Лист {self.index + 1}",
                                        font=ctk.CTkFont(size=13, weight="bold"))
        self.title_label.pack(side="left")
        ctk.CTkButton(head, text="✕", width=30, height=24, corner_radius=8,
                      fg_color=DANGER, hover_color="#c14a3a",
                      command=self._delete).pack(side="right")
        ctk.CTkButton(head, text="⧉ Дублировать", width=110, height=24,
                      corner_radius=8, fg_color="transparent", border_width=1,
                      command=self._duplicate).pack(side="right", padx=(0, 6))
        self.tpl_var = ctk.StringVar(value="Шаблон…")
        ctk.CTkOptionMenu(head, values=["Шаблон…"] + [n for n, s in SHEET_TEMPLATES if s],
                          variable=self.tpl_var, width=250, height=24,
                          command=self._apply_template).pack(side="right", padx=(0, 6))

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="x", padx=12, pady=(2, 12))
        body.columnconfigure(0, weight=1)
        self._body = body

        # --- row 0: режим + название ---
        r0 = ctk.CTkFrame(body, fg_color="transparent")
        r0.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        r0.columnconfigure(1, weight=1)
        self.mode_menu = ctk.CTkOptionMenu(r0, values=list(_MODE_LABELS.keys()),
                                           width=360, command=self._on_mode_changed)
        self.mode_menu.grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.mode_menu.set(_MODE_BY_KEY.get(mode_key, MODE_NORMAL_LABEL))
        ctk.CTkLabel(r0, text="Название:", font=ctk.CTkFont(size=12)).grid(
            row=0, column=1, sticky="e", padx=(0, 6))
        self.name_var = ctk.StringVar(value=spec.get("name", f"Лист {self.index + 1}"))
        ctk.CTkEntry(r0, textvariable=self.name_var).grid(row=0, column=2, sticky="ew")
        r0.columnconfigure(2, weight=1)

        # --- row 1: группировка / строки матрицы / разрез сравнения ---
        self.grp_section = ctk.CTkFrame(body, fg_color="transparent")
        self.grp_section.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        self.grp_label = ctk.CTkLabel(self.grp_section, text="Группировать по:",
                                      font=ctk.CTkFont(size=12), justify="left")
        self.grp_label.pack(anchor="w")
        grp_grid = ctk.CTkFrame(self.grp_section, fg_color="transparent")
        grp_grid.pack(fill="x", pady=(2, 0))
        self.group_vars: dict[str, tk.BooleanVar] = {}
        self.group_cbs: dict[str, ctk.CTkCheckBox] = {}
        for i, (key, label) in enumerate(GROUP_FIELDS):
            var = tk.BooleanVar(master=self, value=self._group_state.get(key, False))
            cb = ctk.CTkCheckBox(grp_grid, text=label, variable=var,
                                 font=ctk.CTkFont(size=12),
                                 command=self._on_group_toggled)
            cb.grid(row=i // 3, column=i % 3, sticky="w", padx=(0, 16), pady=2)
            self.group_vars[key] = var
            self.group_cbs[key] = cb
        self.group_hint = ctk.CTkLabel(self.grp_section, text="",
                                       font=ctk.CTkFont(size=11),
                                       text_color=HINT_COLOR, justify="left")
        self.group_hint.pack(anchor="w", pady=(3, 0))

        # --- row 2: метрики ---
        self.met_section = ctk.CTkFrame(body, fg_color="transparent")
        self.met_section.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        ctk.CTkLabel(self.met_section, text="Метрики:",
                     font=ctk.CTkFont(size=12)).pack(anchor="w")
        met_grid = ctk.CTkFrame(self.met_section, fg_color="transparent")
        met_grid.pack(fill="x", pady=(2, 0))
        self.metric_vars: dict[str, tk.BooleanVar] = {}
        self.metric_cbs: dict[str, ctk.CTkCheckBox] = {}
        for i, (key, label) in enumerate(METRIC_OPTIONS):
            var = tk.BooleanVar(master=self, value=self._metric_state.get(key, False))
            cb = ctk.CTkCheckBox(met_grid, text=label, variable=var,
                                 font=ctk.CTkFont(size=12),
                                 command=self._on_metric_toggled)
            cb.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 16), pady=2)
            self.metric_vars[key] = var
            self.metric_cbs[key] = cb
        self.ab_var = tk.BooleanVar(master=self, value="ab" in (spec.get("metrics") or []))
        self.ab_cb = ctk.CTkCheckBox(met_grid, text="Антибиотикограмма (S/I/R/НД)",
                                     variable=self.ab_var, font=ctk.CTkFont(size=12),
                                     command=self._refresh_enabled)
        self.ab_cb.grid(row=(len(METRIC_OPTIONS) + 1) // 2, column=0,
                        columnspan=2, sticky="w", pady=2)

        # --- row 3: препарат + фильтр ---
        self.ab_row = ctk.CTkFrame(body, fg_color="transparent")
        self.ab_row.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        self.ab_row.columnconfigure(1, weight=1)
        self.ab_row.columnconfigure(3, weight=1)
        ctk.CTkLabel(self.ab_row, text="Антибиотик:",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.antibiotic_menu = ctk.CTkOptionMenu(self.ab_row, values=["—"], width=260)
        self.antibiotic_menu.grid(row=0, column=1, sticky="ew", padx=(0, 18))
        ctk.CTkLabel(self.ab_row, text="Фильтр:",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.filter_menu = ctk.CTkOptionMenu(self.ab_row,
                                             values=[lbl for _, lbl in FILTER_OPTIONS])
        self.filter_menu.grid(row=0, column=3, sticky="ew")

        # --- row 4: антибиотики для матрицы / сравнения ---
        self.abs_section = ctk.CTkFrame(body, fg_color="transparent")
        self.abs_section.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        self.abs_title = ctk.CTkLabel(self.abs_section, text="Антибиотики:",
                                      font=ctk.CTkFont(size=12), justify="left")
        self.abs_title.pack(anchor="w")
        self.ab_multi = MultiSelectFrame(self.abs_section, values=[], height=140,
                                         on_change=self._update_hint)
        self.ab_multi.pack(fill="x", pady=(2, 0))

        # --- row 5: клиники ---
        self.clinic_section = ctk.CTkFrame(body, fg_color="transparent")
        self.clinic_section.grid(row=5, column=0, sticky="ew", pady=(8, 0))
        ctk.CTkLabel(self.clinic_section, text="Клиники для сравнения (отметьте ≥ 2):",
                     font=ctk.CTkFont(size=12)).pack(anchor="w")
        self.clinic_frame = ctk.CTkFrame(self.clinic_section, fg_color="transparent")
        self.clinic_frame.pack(fill="x", pady=(2, 0))

        # --- row 6: методика ---
        opt = ctk.CTkFrame(body, fg_color="transparent")
        opt.grid(row=6, column=0, sticky="ew", pady=(10, 0))
        ctk.CTkLabel(opt, text="Порог n≥", font=ctk.CTkFont(size=12)).grid(
            row=0, column=0, sticky="w")
        self.min_n_var = ctk.StringVar(value=str(parse_min_significant(spec.get("min_n", 0))))
        ctk.CTkEntry(opt, textvariable=self.min_n_var, width=60, height=26).grid(
            row=0, column=1, sticky="w", padx=(6, 4))
        ctk.CTkLabel(opt, text="(0 = общий порог с главного окна)",
                     font=ctk.CTkFont(size=11), text_color=HINT_COLOR).grid(
            row=0, column=2, sticky="w", padx=(0, 16))

        ctk.CTkLabel(opt, text="Дедупликация", font=ctk.CTkFont(size=12)).grid(
            row=1, column=0, sticky="w", pady=(6, 0))
        self._dedup_labels = {v: k for k, v in DEDUP_MODES.items()}
        self.dedup_menu = ctk.CTkOptionMenu(opt, values=list(DEDUP_MODES.values()), width=300)
        self.dedup_menu.grid(row=1, column=1, columnspan=2, sticky="w",
                             padx=(6, 16), pady=(6, 0))
        self.dedup_menu.set(DEDUP_MODES.get(spec.get("dedup", DEFAULT_DEDUP_MODE),
                                            DEDUP_MODES[DEFAULT_DEDUP_MODE]))

        ctk.CTkLabel(opt, text="База процентов", font=ctk.CTkFont(size=12)).grid(
            row=2, column=0, sticky="w", pady=(6, 0))
        self._basis_labels = {v: k for k, v in BASIS_OPTIONS.items()}
        self.basis_menu = ctk.CTkOptionMenu(opt, values=list(BASIS_OPTIONS.values()), width=380)
        self.basis_menu.grid(row=2, column=1, columnspan=2, sticky="w",
                             padx=(6, 16), pady=(6, 0))
        self.basis_menu.set(BASIS_OPTIONS.get(spec.get("basis", DEFAULT_BASIS),
                                              BASIS_OPTIONS[DEFAULT_BASIS]))

        self.variants_var = tk.BooleanVar(master=self,
                                          value=bool(spec.get("include_variants")))
        self.variants_cb = ctk.CTkCheckBox(
            opt, text="Включать варианты препаратов (…2, …5, …10) в «Все антибиотики»",
            variable=self.variants_var, font=ctk.CTkFont(size=12))
        self.variants_cb.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))

        # --- row 7: подсказка/предупреждение ---
        self.hint = ctk.CTkLabel(body, text="", font=ctk.CTkFont(size=11),
                                 text_color=HINT_COLOR, justify="left", wraplength=980)
        self.hint.grid(row=7, column=0, sticky="w", pady=(8, 0))

    # ------------------------------------------------------------------ #
    #  Режимы и доступность полей
    # ------------------------------------------------------------------ #
    def set_index(self, index: int):
        self.index = index
        self.title_label.configure(text=f"🧩  Лист {index + 1}")

    def _mode_key(self) -> str:
        return _MODE_LABELS.get(self.mode_menu.get(), "")

    def _is_compare(self) -> bool:
        return self._mode_key() == COMPARE_CLINICS_KEY

    def _is_matrix(self) -> bool:
        return _is_matrix_mode(self._mode_key())

    def _allowed_groups(self) -> set:
        if self._is_compare():
            return set(_COMPARE_GROUPS)
        if self._is_matrix():
            return set(_GROUP_ORDER) - {TOTAL_GROUP_KEY}
        return set(_GROUP_ORDER)

    def _on_mode_changed(self, _choice=None):
        self._apply_mode_layout()
        self._update_hint()

    def _apply_mode_layout(self):
        mode = self._mode_key()
        special = self._is_compare() or self._is_matrix()
        allowed = self._allowed_groups()

        self._suppress = True
        try:
            for k, var in self.group_vars.items():
                if k in allowed:
                    var.set(bool(self._group_state.get(k, False)))
                    self.group_cbs[k].configure(state="normal")
                else:
                    var.set(False)
                    self.group_cbs[k].configure(state="disabled")
            for k, var in self.metric_vars.items():
                if special:
                    var.set(False)
                    self.metric_cbs[k].configure(state="disabled")
                else:
                    var.set(bool(self._metric_state.get(k, False)))
                    self.metric_cbs[k].configure(state="normal")
            if special:
                self.ab_var.set(True)
                self.ab_cb.configure(state="disabled")
            else:
                self.ab_cb.configure(state="normal")
        finally:
            self._suppress = False

        self.grp_label.configure(text=(
            "Сравнивать по (доступны микроорганизм и материал):" if self._is_compare()
            else "Строки матрицы:" if self._is_matrix()
            else "Группировать по (можно несколько):"))
        self.abs_title.configure(text=(
            "Колонки-антибиотики (выберите хотя бы один):" if self._is_matrix()
            else "Антибиотики для сравнения (пусто = все из файла):"))

        if special:
            self.met_section.grid_remove()
            self.ab_row.grid_remove()
            self.abs_section.grid()
        else:
            self.met_section.grid()
            self.ab_row.grid()
            self.abs_section.grid_remove()
        if self._is_compare():
            self.clinic_section.grid()
        else:
            self.clinic_section.grid_remove()

        self._update_group_hint()
        self._refresh_enabled()

    def _refresh_enabled(self):
        """Доступность меню препарата и переключателя вариантов."""
        normal = not (self._is_compare() or self._is_matrix())
        self.antibiotic_menu.configure(
            state="normal" if normal and self.ab_var.get() else "disabled")
        uses_all = (normal and self.ab_var.get()
                    and self._selected_antibiotic() == AB_ALL_KEY)
        self.variants_cb.configure(state="normal" if uses_all else "disabled")
        self._update_hint()

    def _on_group_toggled(self):
        if self._suppress:
            return
        allowed = self._allowed_groups()
        # «Всё вместе» — эксклюзивный режим обычного листа
        if not (self._is_compare() or self._is_matrix()):
            total_var = self.group_vars.get(TOTAL_GROUP_KEY)
            if total_var is not None and total_var.get():
                self._suppress = True
                try:
                    for k, v in self.group_vars.items():
                        if k != TOTAL_GROUP_KEY and v.get():
                            v.set(False)
                finally:
                    self._suppress = False
            else:
                others = [k for k, v in self.group_vars.items()
                          if k != TOTAL_GROUP_KEY and v.get()]
                if others and total_var is not None and total_var.get():
                    total_var.set(False)
        for k, v in self.group_vars.items():
            if k in allowed:
                self._group_state[k] = bool(v.get())
        self._update_group_hint()
        self._update_hint()

    def _on_metric_toggled(self):
        if self._suppress:
            return
        for k, v in self.metric_vars.items():
            self._metric_state[k] = bool(v.get())
        self._update_hint()

    def _chosen_groups(self) -> list:
        allowed = self._allowed_groups()
        return [k for k in _GROUP_ORDER if k in allowed and self.group_vars[k].get()]

    def _update_group_hint(self):
        chosen = self._chosen_groups()
        if self._is_compare():
            txt = ("⚖️ Разрез: " + " × ".join(_GROUP_LABELS[k] for k in chosen)
                   if chosen else "ℹ️ Разрез не выбран — будет «Микроорганизм».")
        elif self._is_matrix():
            txt = ("📊 Строки матрицы: " + " × ".join(_GROUP_LABELS[k] for k in chosen)
                   if chosen else "ℹ️ Строки не выбраны — будет «Микроорганизм».")
        elif not chosen:
            txt = "ℹ️ Группировка не выбрана — лист будет построен как «всё вместе» (итог)."
        elif TOTAL_GROUP_KEY in chosen:
            txt = "📊 Режим «всё вместе»: одна итоговая строка по всей выборке."
        else:
            txt = "➡️ Схема: " + " × ".join(_GROUP_LABELS[k] for k in chosen)
        self.group_hint.configure(text=txt)

    def _update_hint(self):
        mode = self._mode_key()
        parts = []
        if self._is_matrix():
            n = len(self.ab_multi.get_selected())
            if not n:
                parts.append("⚠️ Выберите хотя бы один антибиотик — иначе лист не построится.")
            parts.append("Знаменатель ячейки: n = S+I+R; «НД» не входит. "
                         "Значение и n показываются в ячейке.")
        elif self._is_compare():
            n = len(self.selected_clinics())
            if n < 2:
                parts.append("⚠️ Отметьте минимум две клиники.")
            if not self.ab_multi.get_selected():
                parts.append("Антибиотики не выбраны — будут сравниваться все препараты файла.")
        else:
            if self.ab_var.get() and not self._selected_antibiotic():
                parts.append("⚠️ Выберите антибиотик для метрики «Антибиотикограмма».")
            if not any(v.get() for v in self.metric_vars.values()) and not self.ab_var.get():
                parts.append("ℹ️ Метрики не выбраны — применится набор по умолчанию.")
        parts.append(f"Проценты нестабильны при n < {CLSI_MIN_N} (CLSI M39).")
        self.hint.configure(text="  ".join(parts),
                            text_color=WARN_COLOR if any("⚠️" in p for p in parts)
                            else HINT_COLOR)

    # ------------------------------------------------------------------ #
    #  Антибиотики и клиники
    # ------------------------------------------------------------------ #
    def refresh_antibiotics(self):
        try:
            abs_list = [str(a) for a in self._antibiotics_getter() if a]
        except Exception:
            abs_list = []
        self.ab_multi.set_values([a for a in abs_list if a != AB_ALL_KEY])

        all_disp = f"⭐ {AB_ALL_LABEL}"
        self._ab_key = {all_disp: AB_ALL_KEY}
        values = [all_disp]
        for a in abs_list:
            if a == AB_ALL_KEY:
                continue
            disp = a
            k = 2
            while disp in self._ab_key:
                disp = f"{a} ({k})"
                k += 1
            self._ab_key[disp] = a
            values.append(disp)
        self.antibiotic_menu.configure(values=values)

        want = self._pending_ab
        if want is None:
            want = self._ab_key.get(self.antibiotic_menu.get(), AB_ALL_KEY)
        disp = next((d for d, k in self._ab_key.items() if k == want), None)
        if disp is None:
            disp = values[1] if len(values) > 1 else all_disp
        self.antibiotic_menu.set(disp)
        self._pending_ab = None
        self._refresh_enabled()

    def _selected_antibiotic(self) -> str:
        return self._ab_key.get(self.antibiotic_menu.get(), "")

    def set_clinics(self, clinics, checked=None):
        clinics = [str(c) for c in (clinics or [])]
        for w in self._clinic_widgets:
            try:
                w.destroy()
            except Exception:
                pass
        self._clinic_widgets.clear()
        self._clinic_vars.clear()

        if checked is not None:
            chosen = {str(c) for c in checked}
            self._clinics_user_choice = chosen
        elif self._clinics_user_choice is not None:
            chosen = self._clinics_user_choice & set(clinics)
        else:
            chosen = set(clinics)

        if not clinics:
            lbl = ctk.CTkLabel(self.clinic_frame,
                               text="Клиники не определены — выберите исходный файл "
                                    "и нажмите «Обновить списки».",
                               font=ctk.CTkFont(size=11), text_color=WARN_COLOR)
            lbl.grid(row=0, column=0, sticky="w")
            self._clinic_widgets.append(lbl)
            self._update_hint()
            return

        for i, cl in enumerate(clinics):
            var = tk.BooleanVar(master=self, value=cl in chosen)
            cb = ctk.CTkCheckBox(self.clinic_frame, text=cl, variable=var,
                                 font=ctk.CTkFont(size=12),
                                 command=self._on_clinic_toggled)
            cb.grid(row=i // 3, column=i % 3, sticky="w", padx=(0, 18), pady=2)
            self._clinic_vars[cl] = var
            self._clinic_widgets.append(cb)
        self._update_hint()

    def _on_clinic_toggled(self):
        self._clinics_user_choice = set(self.selected_clinics())
        self._update_hint()

    def selected_clinics(self) -> list:
        return [k for k, v in self._clinic_vars.items() if v.get()]

    # ------------------------------------------------------------------ #
    #  Спецификация
    # ------------------------------------------------------------------ #
    def get_spec(self) -> dict:
        mode = self._mode_key()
        filter_key = "none"
        sel_label = self.filter_menu.get()
        for key, label in FILTER_OPTIONS:
            if label == sel_label:
                filter_key = key
                break
        base = {
            "name": self.name_var.get().strip(),
            "filter": filter_key,
            "min_n": parse_min_significant(self.min_n_var.get()),
            "dedup": self._dedup_labels.get(self.dedup_menu.get(), DEFAULT_DEDUP_MODE),
            "basis": self._basis_labels.get(self.basis_menu.get(), DEFAULT_BASIS),
            "include_variants": bool(self.variants_var.get()),
        }
        if self._is_compare():
            return dict(base, mode=COMPARE_CLINICS_KEY, groups=[],
                        compare_by=self._chosen_groups() or ["organism"],
                        metrics=["ab"], antibiotic=self._selected_antibiotic(),
                        antibiotics=self.ab_multi.get_selected(),
                        clinics=self.selected_clinics())
        if self._is_matrix():
            rows = self._chosen_groups() or (
                ["organism"] if mode == MATRIX_AB_ONLY_KEY
                else ["organism", "material_raw"])
            return dict(base, mode=mode, matrix_mode=mode, groups=rows,
                        matrix_rows=rows, metrics=["ab"],
                        antibiotics=self.ab_multi.get_selected())
        metrics = [k for k, v in self.metric_vars.items() if v.get()]
        if self.ab_var.get():
            metrics.append("ab")
        return dict(base, mode="", groups=self._chosen_groups(), metrics=metrics,
                    antibiotic=self._selected_antibiotic() if self.ab_var.get() else "")

    def apply_spec(self, spec: dict, initial: bool = False):
        spec = dict(spec or {})
        if not spec:
            return
        mode_key = spec.get("mode") or spec.get("matrix_mode") or ""
        if mode_key not in _MODE_BY_KEY:
            mode_key = ""
        self.mode_menu.set(_MODE_BY_KEY.get(mode_key, MODE_NORMAL_LABEL))

        self._suppress = True
        try:
            if "name" in spec:
                self.name_var.set(str(spec["name"]))
            groups = (spec.get("compare_by") if mode_key == COMPARE_CLINICS_KEY
                      else (spec.get("matrix_rows") or spec.get("groups")))
            if groups is not None:
                for k in _GROUP_ORDER:
                    self._group_state[k] = k in groups
            metrics = spec.get("metrics")
            if metrics is not None and not _is_matrix_mode(mode_key) \
                    and mode_key != COMPARE_CLINICS_KEY:
                for k, _ in METRIC_OPTIONS:
                    self._metric_state[k] = k in metrics
                self.ab_var.set("ab" in metrics)
            if "min_n" in spec:
                self.min_n_var.set(str(parse_min_significant(spec["min_n"])))
            if spec.get("dedup") in DEDUP_MODES:
                self.dedup_menu.set(DEDUP_MODES[spec["dedup"]])
            if spec.get("basis") in BASIS_OPTIONS:
                self.basis_menu.set(BASIS_OPTIONS[spec["basis"]])
            if "include_variants" in spec:
                self.variants_var.set(bool(spec["include_variants"]))
            fkey = spec.get("filter", "none")
            for key, label in FILTER_OPTIONS:
                if key == fkey:
                    self.filter_menu.set(label)
                    break
        finally:
            self._suppress = False

        if spec.get("antibiotic"):
            ab = spec["antibiotic"]
            self._pending_ab = AB_ALL_KEY if ab == AB_ALL_LABEL else ab
        self.refresh_antibiotics()
        # восстановление выбора антибиотиков — и для сравнения, И для матрицы
        self.ab_multi.set_selected(spec.get("antibiotics") or [])
        if "clinics" in spec:
            self.set_clinics(self._clinics_getter(), checked=spec.get("clinics"))
        self._apply_mode_layout()
        self._update_hint()

    def _apply_template(self, title):
        spec = next((s for n, s in SHEET_TEMPLATES if n == title and s), None)
        self.tpl_var.set("Шаблон…")
        if spec:
            self.apply_spec(dict(spec))

    def _delete(self):
        if self._on_delete:
            self._on_delete(self)

    def _duplicate(self):
        if self._on_duplicate:
            self._on_duplicate(self)

    def refresh_theme(self):
        self.ab_multi.refresh_theme()


class SheetBuilderDialog(ctk.CTkToplevel):
    """Модальное окно конструктора дополнительных листов."""

    def __init__(self, master, antibiotics_getter=None, clinics_getter=None,
                 initial_specs=None):
        super().__init__(master)
        self.title("🧩 Конструктор листов отчёта")
        self.geometry("1180x760")
        self.minsize(1000, 560)
        self.transient(master)

        # None = окно закрыли без применения (раньше [] стирал настройки в 1.py)
        self.specs = None
        self._antibiotics_getter = antibiotics_getter or (lambda: [])
        self._clinics_getter = clinics_getter or (lambda: [])
        self._cards: list[SheetCard] = []

        if initial_specs is None:
            initial_specs = getattr(master, "_sheet_specs", None)

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Escape>", lambda *_: self._cancel())
        self.bind("<Control-s>", lambda *_: self._save_preset())

        for s in (initial_specs or []):
            self._add_card(spec=s)
        if not self._cards:
            self._add_card()

        self.after(50, self._make_modal)

    def _make_modal(self):
        try:
            self.wait_visibility()
            self.grab_set()
            self.focus_set()
        except Exception:
            pass

    # ------------------------------------------------------------------ #
    def _build_ui(self):
        head = ctk.CTkFrame(self, fg_color=("gray86", "gray17"), corner_radius=0)
        head.pack(fill="x")
        box = ctk.CTkFrame(head, fg_color="transparent")
        box.pack(fill="x", padx=18, pady=10)
        ctk.CTkLabel(box, text="Конструктор дополнительных листов",
                     font=ctk.CTkFont(size=17, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(box, text="Первые 4 листа формируются всегда. Здесь добавляются "
                               "листы с любой группировкой, матрицы и сравнение клиник.",
                     font=ctk.CTkFont(size=12), text_color=HINT_COLOR).pack(anchor="w")

        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=18, pady=(8, 0))
        row_a = ctk.CTkFrame(bar, fg_color="transparent")
        row_a.pack(fill="x")
        row_b = ctk.CTkFrame(bar, fg_color="transparent")
        row_b.pack(fill="x", pady=(6, 0))

        ctk.CTkButton(row_a, text="＋ Добавить лист", width=150, height=30,
                      fg_color=ACCENT, hover_color="#25a878",
                      command=lambda: self._add_card()).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(row_a, text="Шаблон →", font=ctk.CTkFont(size=12),
                     text_color=HINT_COLOR).pack(side="left", padx=(0, 4))
        self.template_menu = ctk.CTkOptionMenu(
            row_a, values=[n for n, _ in SHEET_TEMPLATES], width=330,
            command=self._apply_template)
        self.template_menu.pack(side="left", padx=(0, 8))
        ctk.CTkLabel(row_a, text="(применяется к последнему листу)",
                     font=ctk.CTkFont(size=11), text_color=HINT_COLOR).pack(side="left")

        ctk.CTkButton(row_b, text="💾 Сохранить пресет…", width=170, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._save_preset).pack(side="left", padx=(0, 8))
        ctk.CTkButton(row_b, text="📂 Загрузить пресет…", width=170, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._load_preset).pack(side="left", padx=(0, 8))
        ctk.CTkButton(row_b, text="🔄 Обновить списки (антибиотики / клиники)",
                      width=290, height=30, fg_color="transparent", border_width=1,
                      command=self._refresh_all_antibiotics).pack(side="left")

        self.scroll = ctk.CTkScrollableFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=14, pady=8)

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=18, pady=(0, 12))
        self.summary = ctk.CTkLabel(bottom, text="", font=ctk.CTkFont(size=11),
                                    text_color=HINT_COLOR)
        self.summary.pack(side="left")
        ctk.CTkButton(bottom, text="Отмена", width=100, height=34,
                      fg_color="transparent", border_width=1,
                      command=self._cancel).pack(side="right", padx=(8, 0))
        ctk.CTkButton(bottom, text="✔ Применить", width=140, height=34,
                      fg_color=ACCENT, hover_color="#25a878",
                      font=ctk.CTkFont(size=13, weight="bold"),
                      command=self._apply).pack(side="right")

    # ------------------------------------------------------------------ #
    #  Карточки
    # ------------------------------------------------------------------ #
    def _add_card(self, spec=None):
        try:
            card = SheetCard(self.scroll, len(self._cards), spec=spec,
                             antibiotics_getter=self._antibiotics_getter,
                             clinics_getter=self._clinics_getter,
                             on_delete=self._remove_card,
                             on_duplicate=self._duplicate_card)
            card.pack(fill="x", pady=6)
            self._cards.append(card)
            self._update_summary()
        except Exception as e:                              # noqa: BLE001
            messagebox.showerror("Ошибка", f"Не удалось создать карточку листа:\n{e}",
                                 parent=self)

    def _remove_card(self, card):
        if card in self._cards:
            self._cards.remove(card)
        try:
            card.destroy()
        except Exception:
            pass
        for i, c in enumerate(self._cards):
            c.set_index(i)
        self._update_summary()

    def _duplicate_card(self, card):
        spec = card.get_spec()
        spec["name"] = f"{spec['name']} (копия)"[:31]
        self._add_card(spec=spec)

    def _update_summary(self):
        self.summary.configure(text=f"Листов в конструкторе: {len(self._cards)}")

    def _refresh_all_antibiotics(self):
        try:
            clinics = list(self._clinics_getter())
        except Exception:
            clinics = []
        try:
            abs_list = list(self._antibiotics_getter())
        except Exception:
            abs_list = []
        for c in self._cards:
            try:
                c.refresh_antibiotics()
                c.set_clinics(clinics)
                c.refresh_theme()
            except Exception:
                pass
        if abs_list:
            messagebox.showinfo(
                "Списки обновлены",
                f"Антибиотиков: {len(abs_list)}\nКлиник: {len(clinics)}\n"
                f"Обновлено карточек: {len(self._cards)}", parent=self)
        else:
            messagebox.showwarning(
                "Списки пусты",
                "Сначала выберите исходный файл на главном окне — "
                "конструктору нужны названия антибиотиков и клиник.", parent=self)

    def _apply_template(self, template_name):
        spec = next((s for n, s in SHEET_TEMPLATES if n == template_name and s), None)
        if spec is None:
            self.template_menu.set(SHEET_TEMPLATES[0][0])
            return
        if not self._cards:
            self._add_card()
        try:
            self._cards[-1].apply_spec(dict(spec))
        finally:
            self.template_menu.set(SHEET_TEMPLATES[0][0])

    # ------------------------------------------------------------------ #
    #  Применение / отмена
    # ------------------------------------------------------------------ #
    def _collect(self) -> list:
        return [c.get_spec() for c in self._cards]

    def _validate(self, specs) -> list:
        try:
            abs_list = list(self._antibiotics_getter())
        except Exception:
            abs_list = []
        errors, seen = [], {}
        reserved = {str(s).lower() for s in RESERVED_SHEETS}
        for i, s in enumerate(specs, start=1):
            label = s.get("name") or "без имени"
            for e in validate_spec(s, available_antibiotics=abs_list or None):
                errors.append(f"Лист {i} «{label}»: {e}")
            raw = str(s.get("name", "")).strip()
            if not raw:
                errors.append(f"Лист {i}: не задано название.")
                continue
            nm = sanitize_sheet_name(raw)
            low = nm.lower()
            if low in reserved:
                errors.append(f"Лист {i} «{nm}»: это имя зарезервировано системой.")
            if low in seen:
                errors.append(f"Лист {i} «{nm}»: дублирует название листа {seen[low]}.")
            else:
                seen[low] = i
        return errors

    def _apply(self):
        specs = self._collect()
        errors = self._validate(specs)
        if errors:
            messagebox.showwarning("Проверьте настройки",
                                   "\n".join(errors[:10])
                                   + ("\n…" if len(errors) > 10 else ""), parent=self)
            return
        self.specs = specs
        self._close()

    def _cancel(self):
        self.specs = None
        self._close()

    def _close(self):
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    # ------------------------------------------------------------------ #
    #  Пресеты
    # ------------------------------------------------------------------ #
    def _save_preset(self):
        path = filedialog.asksaveasfilename(
            parent=self, title="Сохранить пресет листов",
            defaultextension=".json", filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            save_sheet_specs(self._collect(), path)
            messagebox.showinfo("Пресет сохранён", f"Файл: {os.path.basename(path)}",
                                parent=self)
        except Exception as e:                              # noqa: BLE001
            messagebox.showerror("Ошибка", str(e), parent=self)

    def _load_preset(self):
        path = filedialog.askopenfilename(
            parent=self, title="Загрузить пресет листов",
            filetypes=[("JSON", "*.json"), ("All files", "*.*")])
        if not path:
            return
        try:
            specs = load_sheet_specs(path)
        except (json.JSONDecodeError, OSError, ValueError) as e:
            messagebox.showerror("Ошибка загрузки пресета", str(e), parent=self)
            return
        for c in list(self._cards):
            self._remove_card(c)
        for s in specs:
            self._add_card(spec=s)
        if not self._cards:
            self._add_card()
        self._update_summary()


if __name__ == "__main__":
    root = ctk.CTk()
    root.withdraw()
    dlg = SheetBuilderDialog(root,
                             antibiotics_getter=lambda: ["Ампициллин", "Цефтриаксон"],
                             clinics_getter=lambda: ["ВМХ", "ВПХ"])
    dlg.wait_window()
    print(json.dumps(dlg.specs, ensure_ascii=False, indent=2))