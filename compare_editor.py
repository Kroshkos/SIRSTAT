# -*- coding: utf-8 -*-
# =============================================================================
# SIRSTAT — анализ антибиотикорезистентности и эпидемиологии посевов
# Copyright (c) 2026 [Коршунов Константин Сергеевич / Kroshkos]
# Все права защищены.
#
# Это программное обеспечение является интеллектуальной собственностью автора.
# Использование регулируется Лицензионным соглашением SIRSTAT v1.0 (файл LICENSE).
# Коммерческое использование ЗАПРЕЩЕНО без письменного разрешения автора.
# По вопросам лицензирования: liot_public@mail.ru
# =============================================================================
"""
compare_editor.py — модальное окно настроек режима «Сравнение клиник».

Списки антибиотиков и клиник прокручиваются внутри окна, поэтому главное окно
не растягивается и нижние блоки (настройки, кнопки, журнал) остаются на экране.

Добавлено: полноэкранный режим — кнопка «⛶ На весь экран» в шапке, клавиша F11,
Esc сначала выходит из полного экрана и только затем закрывает окно.
Режим запоминается: следующее открытие окна сразу разворачивается на весь экран.
В полноэкранном режиме списки антибиотиков и клиник растягиваются по высоте.
"""
from __future__ import annotations

import os
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from app_core import (
    COMPARE_CLINICS_KEY, CMP_MIN_SIGNIFICANT, CLSI_MIN_N,
    FILTER_OPTIONS, parse_min_significant, sanitize_sheet_name,
    save_compare_preset, load_compare_preset, RESERVED_SHEETS,
)

try:
    from app_core import (BASIS_OPTIONS, DEFAULT_BASIS,
                          DEDUP_MODES, DEFAULT_DEDUP_MODE)
except ImportError:                                    # pragma: no cover
    BASIS_OPTIONS = {'S': 'S% — только чувствительные',
                     'SI': '(S+I)% — I по EUCAST = чувств. при увеличенной экспозиции'}
    DEFAULT_BASIS = 'S'
    DEDUP_MODES = {
        'off': 'Выключена (все изоляты)',
        'patient_species': 'Пациент + вид (WHONET, первый изолят)',
        'patient_species_material': 'Пациент + вид + материал',
        'patient_species_period': 'Пациент + вид + окно N дней',
    }
    DEFAULT_DEDUP_MODE = 'patient_species'

ACCENT = "#2CC98F"
ACCENT_HOVER = "#25A878"
BLUE = "#3B82F6"
BLUE_HOVER = "#2F6AD0"
DANGER = "#E35D4A"
HINT = ("gray40", "gray65")
WARN = ("#B45309", "#F59E0B")

_ALLOWED_FILTERS = ('positive_only', 'none', 'diagnostic_only', 'wounds_only',
                    'urine_only', 'sputum_only', 'blood_cat_only', 'csf_only',
                    'sterile_only', 'git_only', 'other_materials')

_LAST_FULLSCREEN = False        # запоминаем режим между открытиями окна


class CompareEditorDialog(ctk.CTkToplevel):
    """Модальное окно настройки сравнения клиник."""

    def __init__(self, master, antibiotics, clinics, counts=None,
                 current=None, defaults=None):
        super().__init__(master)
        self.title("Настройки сравнения клиник")
        self.geometry("1040x780")
        self.minsize(940, 640)
        self.transient(master)

        self._antibiotics = [str(a) for a in (antibiotics or [])]
        self._clinics = [str(c) for c in (clinics or [])]
        self._counts = dict(counts or {})
        self._defaults = dict(defaults or {})

        self.result_spec: dict | None = None

        self._ab_vars: dict[str, tk.BooleanVar] = {}
        self._ab_boxes: dict[str, ctk.CTkCheckBox] = {}
        self._cl_vars: dict[str, tk.BooleanVar] = {}
        self._by_vars: dict[str, tk.BooleanVar] = {}

        self._basis_labels = dict(BASIS_OPTIONS)
        self._basis_keys = {v: k for k, v in BASIS_OPTIONS.items()}
        self._dedup_labels = dict(DEDUP_MODES)
        self._dedup_keys = {v: k for k, v in DEDUP_MODES.items()}
        self._filter_items = [(k, lbl) for k, lbl in FILTER_OPTIONS
                              if k in _ALLOWED_FILTERS] or [('positive_only',
                                                            'Только пробы с ростом')]
        self._filter_labels = dict(self._filter_items)
        self._filter_keys = {lbl: k for k, lbl in self._filter_items}

        self._fs = False
        self._fs_geom = None
        self._ready = False

        self._build_ui()
        self._ready = True
        self._fill_antibiotics()
        self._fill_clinics()
        self._apply_current(current)
        self._refresh_state()

        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Escape>", lambda *_: self._on_escape())
        self.bind("<F11>", lambda *_: self._toggle_fs())
        self.after(50, self._make_modal)
        if _LAST_FULLSCREEN:
            self.after(180, lambda: self._set_fs(True))

    # ------------------------------------------------------------------ #
    def _make_modal(self):
        try:
            self.wait_visibility()
            self.grab_set()
            self.focus_set()
        except Exception:
            pass

    # ------------------------------------------------------------------ #
    #  Полный экран
    # ------------------------------------------------------------------ #
    def _toggle_fs(self):
        self._set_fs(not self._fs)
        return "break"

    def _set_fs(self, flag: bool):
        global _LAST_FULLSCREEN
        flag = bool(flag)
        if flag == self._fs:
            return
        if flag:
            self._fs_geom = self.geometry()
            done = False
            try:
                self.attributes("-fullscreen", True)
                done = True
            except Exception:
                try:
                    self.state("zoomed")
                    done = True
                except Exception:
                    pass
            if not done:
                self.geometry(f"{self.winfo_screenwidth()}x"
                              f"{self.winfo_screenheight()}+0+0")
            self._fs = True
            self._fs_btn.configure(text="🗗 В окно")
        else:
            try:
                self.attributes("-fullscreen", False)
            except Exception:
                pass
            try:
                self.state("normal")
            except Exception:
                pass
            if self._fs_geom:
                try:
                    self.geometry(self._fs_geom)
                except Exception:
                    pass
            self._fs = False
            self._fs_btn.configure(text="⛶ На весь экран")
        _LAST_FULLSCREEN = self._fs

    def _on_escape(self):
        if self._fs:
            self._set_fs(False)
        else:
            self._cancel()
        return "break"

    # ------------------------------------------------------------------ #
    #  Интерфейс
    # ------------------------------------------------------------------ #
    def _build_ui(self):
        head = ctk.CTkFrame(self, fg_color=("gray86", "gray17"), corner_radius=0)
        head.pack(fill="x")
        hbox = ctk.CTkFrame(head, fg_color="transparent")
        hbox.pack(fill="x", padx=18, pady=10)

        titles = ctk.CTkFrame(hbox, fg_color="transparent")
        titles.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(titles, text="⚖️  Настройки сравнения клиник",
                     font=ctk.CTkFont(size=17, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(titles,
                     text="Клиники, препараты, разрез и методика. Пустой список "
                          "антибиотиков = все препараты файла. F11 — на весь экран.",
                     font=ctk.CTkFont(size=12), text_color=HINT).pack(anchor="w")

        tools = ctk.CTkFrame(hbox, fg_color="transparent")
        tools.pack(side="right")
        self._fs_btn = ctk.CTkButton(tools, text="⛶ На весь экран", width=150,
                                     height=32, fg_color="transparent",
                                     border_width=1, command=self._toggle_fs)
        self._fs_btn.pack(side="right")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=14, pady=(10, 4))
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=2)
        body.rowconfigure(0, weight=1)

        self._build_left(body)
        self._build_right(body)
        self._build_bottom()

    # ---- левая колонка: антибиотики ----
    def _build_left(self, body):
        left = ctk.CTkFrame(body)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left.columnconfigure(0, weight=1)
        left.rowconfigure(2, weight=1)

        ctk.CTkLabel(left, text="Антибиотики для сравнения",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 6))

        bar = ctk.CTkFrame(left, fg_color="transparent")
        bar.grid(row=1, column=0, sticky="ew", padx=12)
        bar.columnconfigure(0, weight=1)
        self._ab_search = ctk.StringVar()
        self._ab_search.trace_add("write", lambda *_: self._refilter_ab())
        ctk.CTkEntry(bar, textvariable=self._ab_search, height=30,
                     placeholder_text="Поиск препарата по названию…").grid(
            row=0, column=0, sticky="ew", padx=(0, 6))
        ctk.CTkButton(bar, text="Выбрать все", width=104, height=28,
                      fg_color="transparent", border_width=1,
                      command=self._ab_select_all).grid(row=0, column=1, padx=(0, 4))
        ctk.CTkButton(bar, text="Снять всё", width=90, height=28,
                      fg_color="transparent", border_width=1,
                      command=self._ab_clear).grid(row=0, column=2)

        self._ab_scroll = ctk.CTkScrollableFrame(left, height=300)
        self._ab_scroll.grid(row=2, column=0, sticky="nsew", padx=12, pady=(8, 4))

        self._ab_hint = ctk.CTkLabel(left, text="", font=ctk.CTkFont(size=11),
                                     text_color=HINT, justify="left", wraplength=520)
        self._ab_hint.grid(row=3, column=0, sticky="w", padx=12, pady=(0, 12))

    # ---- правая колонка: клиники, разрез, методика ----
    def _build_right(self, body):
        right = ctk.CTkFrame(body)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(2, weight=1)      # список клиник тянется на весь экран

        ctk.CTkLabel(right, text="Клиники (отметьте минимум две)",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 6))

        cbar = ctk.CTkFrame(right, fg_color="transparent")
        cbar.grid(row=1, column=0, sticky="ew", padx=12)
        ctk.CTkButton(cbar, text="Все клиники", width=110, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cl_select_all).pack(side="left", padx=(0, 4))
        ctk.CTkButton(cbar, text="Снять", width=70, height=26,
                      fg_color="transparent", border_width=1,
                      command=self._cl_clear).pack(side="left")
        self._cl_hint = ctk.CTkLabel(cbar, text="", font=ctk.CTkFont(size=11),
                                     text_color=HINT)
        self._cl_hint.pack(side="left", padx=10)

        self._cl_scroll = ctk.CTkScrollableFrame(right, height=150)
        self._cl_scroll.grid(row=2, column=0, sticky="nsew", padx=12, pady=(6, 10))

        ctk.CTkLabel(right, text="Разрез сравнения",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=3, column=0, sticky="w", padx=12, pady=(2, 4))
        bybox = ctk.CTkFrame(right, fg_color="transparent")
        bybox.grid(row=4, column=0, sticky="w", padx=12)
        for i, (key, label) in enumerate((("organism", "Микроорганизм"),
                                          ("material_raw", "Материал / локализация"))):
            var = tk.BooleanVar(master=self, value=True)
            ctk.CTkCheckBox(bybox, text=label, variable=var,
                            font=ctk.CTkFont(size=12),
                            command=self._refresh_state).grid(
                row=i, column=0, sticky="w", pady=2)
            self._by_vars[key] = var

        ctk.CTkLabel(right, text="Методика расчёта",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=5, column=0, sticky="w", padx=12, pady=(12, 4))

        m = ctk.CTkFrame(right, fg_color="transparent")
        m.grid(row=6, column=0, sticky="ew", padx=12)
        m.columnconfigure(1, weight=1)

        ctk.CTkLabel(m, text="Порог n≥", font=ctk.CTkFont(size=12)).grid(
            row=0, column=0, sticky="w", pady=3)
        self._min_n_var = ctk.StringVar(value=str(CMP_MIN_SIGNIFICANT))
        self._min_n_var.trace_add("write", lambda *_: self._refresh_state())
        ctk.CTkEntry(m, textvariable=self._min_n_var, width=70, height=28).grid(
            row=0, column=1, sticky="w", padx=(8, 0), pady=3)
        ctk.CTkLabel(m, text=f"для сравнения рекомендуется ≥ {CMP_MIN_SIGNIFICANT}; "
                             f"n < {CLSI_MIN_N} — нестабильно",
                     font=ctk.CTkFont(size=10), text_color=HINT).grid(
            row=1, column=0, columnspan=2, sticky="w")

        ctk.CTkLabel(m, text="База процентов", font=ctk.CTkFont(size=12)).grid(
            row=2, column=0, sticky="w", pady=(8, 3))
        self._basis_menu = ctk.CTkOptionMenu(m, values=list(self._basis_labels.values()),
                                             width=250,
                                             command=lambda *_: self._refresh_state())
        self._basis_menu.grid(row=2, column=1, sticky="w", padx=(8, 0), pady=(8, 3))
        self._basis_menu.set(self._basis_labels.get(DEFAULT_BASIS,
                                                    list(self._basis_labels.values())[0]))

        ctk.CTkLabel(m, text="Фильтр", font=ctk.CTkFont(size=12)).grid(
            row=3, column=0, sticky="w", pady=3)
        self._filter_menu = ctk.CTkOptionMenu(
            m, values=[lbl for _, lbl in self._filter_items], width=250,
            command=lambda *_: self._refresh_state())
        self._filter_menu.grid(row=3, column=1, sticky="w", padx=(8, 0), pady=3)
        self._filter_menu.set(self._filter_labels.get('positive_only',
                                                      self._filter_items[0][1]))

        ctk.CTkLabel(m, text="Дедупликация", font=ctk.CTkFont(size=12)).grid(
            row=4, column=0, sticky="w", pady=3)
        self._dedup_menu = ctk.CTkOptionMenu(m, values=list(self._dedup_labels.values()),
                                             width=250)
        self._dedup_menu.grid(row=4, column=1, sticky="w", padx=(8, 0), pady=3)
        self._dedup_menu.set(self._dedup_labels.get(DEFAULT_DEDUP_MODE,
                                                    list(self._dedup_labels.values())[0]))
        ctk.CTkLabel(m, text="влияет на загрузку файла — применится ко всему отчёту",
                     font=ctk.CTkFont(size=10), text_color=WARN).grid(
            row=5, column=0, columnspan=2, sticky="w")

        ctk.CTkLabel(right, text="Название листа", font=ctk.CTkFont(size=12)).grid(
            row=7, column=0, sticky="w", padx=12, pady=(12, 2))
        self._name_var = ctk.StringVar(value="Сравнение клиник")
        ctk.CTkEntry(right, textvariable=self._name_var, height=28).grid(
            row=8, column=0, sticky="ew", padx=12, pady=(0, 12))

    # ---- нижняя панель ----
    def _build_bottom(self):
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=14, pady=(0, 6))
        ctk.CTkButton(bar, text="💾 Сохранить пресет…", width=170, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._save_preset).pack(side="left", padx=(0, 6))
        ctk.CTkButton(bar, text="📂 Загрузить пресет…", width=170, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._load_preset).pack(side="left", padx=(0, 6))
        ctk.CTkButton(bar, text="↺ Сбросить", width=110, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._reset).pack(side="left")

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=14, pady=(0, 12))
        self._status = ctk.CTkLabel(bottom, text="", font=ctk.CTkFont(size=11),
                                    text_color=HINT, justify="left", anchor="w")
        self._status.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(bottom, text="Отмена", width=100, height=34,
                      fg_color="transparent", border_width=1,
                      command=self._cancel).pack(side="right", padx=(8, 0))
        self._apply_btn = ctk.CTkButton(bottom, text="✔ Применить", width=150, height=34,
                                        fg_color=ACCENT, hover_color=ACCENT_HOVER,
                                        font=ctk.CTkFont(size=13, weight="bold"),
                                        command=self._apply)
        self._apply_btn.pack(side="right")

    # ------------------------------------------------------------------ #
    #  Списки
    # ------------------------------------------------------------------ #
    def _fill_antibiotics(self):
        for w in self._ab_scroll.winfo_children():
            try:
                w.destroy()
            except Exception:
                pass
        self._ab_vars.clear()
        self._ab_boxes.clear()
        for ab in self._antibiotics:
            var = tk.BooleanVar(master=self, value=False)
            cb = ctk.CTkCheckBox(self._ab_scroll, text=ab, variable=var,
                                 font=ctk.CTkFont(size=12),
                                 command=self._refresh_state)
            self._ab_vars[ab] = var
            self._ab_boxes[ab] = cb
        if not self._antibiotics:
            ctk.CTkLabel(self._ab_scroll,
                         text="В файле нет антибиотиков с результатами S/I/R.",
                         font=ctk.CTkFont(size=12), text_color=WARN).pack(
                anchor="w", padx=6, pady=6)
        self._refilter_ab()

    def _refilter_ab(self):
        q = self._ab_search.get().strip().lower()
        for ab, cb in self._ab_boxes.items():
            if not q or q in ab.lower():
                cb.pack(anchor="w", padx=6, pady=1)
            else:
                cb.pack_forget()
        self._refresh_state()

    def _visible_ab(self):
        q = self._ab_search.get().strip().lower()
        return [a for a in self._antibiotics if not q or q in a.lower()]

    def _ab_select_all(self):
        for ab in self._visible_ab():
            self._ab_vars[ab].set(True)
        self._refresh_state()

    def _ab_clear(self):
        for ab in self._visible_ab():
            self._ab_vars[ab].set(False)
        self._refresh_state()

    def _fill_clinics(self):
        for w in self._cl_scroll.winfo_children():
            try:
                w.destroy()
            except Exception:
                pass
        self._cl_vars.clear()
        if not self._clinics:
            ctk.CTkLabel(self._cl_scroll,
                         text="Клиники не определены в исходном файле.",
                         font=ctk.CTkFont(size=12), text_color=WARN).pack(
                anchor="w", padx=6, pady=6)
            return
        for cl in self._clinics:
            var = tk.BooleanVar(master=self, value=True)
            n = self._counts.get(cl)
            label = f"{cl}  ·  {n} проб" if n else cl
            ctk.CTkCheckBox(self._cl_scroll, text=label, variable=var,
                            font=ctk.CTkFont(size=12),
                            command=self._refresh_state).pack(
                anchor="w", padx=6, pady=2)
            self._cl_vars[cl] = var

    def _cl_select_all(self):
        for v in self._cl_vars.values():
            v.set(True)
        self._refresh_state()

    def _cl_clear(self):
        for v in self._cl_vars.values():
            v.set(False)
        self._refresh_state()

    # ------------------------------------------------------------------ #
    #  Значения
    # ------------------------------------------------------------------ #
    def _apply_current(self, spec):
        spec = dict(spec or {})
        d = self._defaults
        wanted_ab = set(spec.get("antibiotics") or [])
        for ab, var in self._ab_vars.items():
            var.set(ab in wanted_ab)

        saved_cl = spec.get("clinics")
        chosen_cl = set(saved_cl) if saved_cl else set(self._clinics)
        for cl, var in self._cl_vars.items():
            var.set(cl in chosen_cl)

        by = spec.get("compare_by") or ["organism", "material_raw"]
        for k, var in self._by_vars.items():
            var.set(k in by)

        self._min_n_var.set(str(parse_min_significant(
            spec.get("min_n", d.get("min_n", CMP_MIN_SIGNIFICANT)),
            CMP_MIN_SIGNIFICANT)))
        basis = spec.get("basis") or d.get("basis") or DEFAULT_BASIS
        if basis in self._basis_labels:
            self._basis_menu.set(self._basis_labels[basis])
        dedup = spec.get("dedup") or d.get("dedup") or DEFAULT_DEDUP_MODE
        if dedup in self._dedup_labels:
            self._dedup_menu.set(self._dedup_labels[dedup])
        fkey = spec.get("filter") or "positive_only"
        if fkey in self._filter_labels:
            self._filter_menu.set(self._filter_labels[fkey])
        if spec.get("name"):
            self._name_var.set(str(spec["name"]))

    def _reset(self):
        if not messagebox.askyesno("Сброс",
                                   "Вернуть настройки сравнения к значениям по умолчанию?",
                                   parent=self):
            return
        for v in self._ab_vars.values():
            v.set(False)
        for v in self._cl_vars.values():
            v.set(True)
        for v in self._by_vars.values():
            v.set(True)
        self._ab_search.set("")
        self._min_n_var.set(str(CMP_MIN_SIGNIFICANT))
        self._basis_menu.set(self._basis_labels.get(DEFAULT_BASIS,
                                                    list(self._basis_labels.values())[0]))
        self._dedup_menu.set(self._dedup_labels.get(DEFAULT_DEDUP_MODE,
                                                    list(self._dedup_labels.values())[0]))
        self._filter_menu.set(self._filter_labels.get("positive_only",
                                                      self._filter_items[0][1]))
        self._name_var.set("Сравнение клиник")
        self._refresh_state()
        self._status.configure(text="Настройки сброшены к значениям по умолчанию.",
                               text_color=HINT)

    # ------------------------------------------------------------------ #
    #  Состояние
    # ------------------------------------------------------------------ #
    def _selected_clinics(self):
        return [c for c in self._clinics if self._cl_vars.get(c) and self._cl_vars[c].get()]

    def _selected_antibiotics(self):
        return [a for a in self._antibiotics if self._ab_vars[a].get()]

    def _selected_by(self):
        return [k for k in ("organism", "material_raw")
                if self._by_vars.get(k) is not None and self._by_vars[k].get()] or ["organism"]

    def _refresh_state(self):
        if not self._ready:
            return
        n_ab = len(self._selected_antibiotics())
        n_all = len(self._antibiotics)
        if n_ab:
            self._ab_hint.configure(
                text=f"Выбрано препаратов: {n_ab} из {n_all}. Поиск не сбрасывает выбор.",
                text_color=HINT)
        elif n_all:
            self._ab_hint.configure(
                text=f"Ничего не отмечено — будут сравниваться ВСЕ препараты ({n_all}).",
                text_color=HINT)
        else:
            self._ab_hint.configure(text="Список антибиотиков пуст.", text_color=WARN)

        cl = self._selected_clinics()
        self._cl_hint.configure(text=f"отмечено: {len(cl)} из {len(self._clinics)}")

        ok = len(cl) >= 2
        self._apply_btn.configure(state="normal" if ok else "disabled",
                                  fg_color=ACCENT if ok else "gray45")
        if not self._clinics:
            txt, col = "⛔ В файле не найдено клиник — сравнение невозможно.", DANGER
        elif len(self._clinics) < 2:
            txt, col = "⛔ В файле меньше двух клиник — сравнение невозможно.", DANGER
        elif not ok:
            txt, col = "⚠ Отметьте минимум две клиники, чтобы применить настройки.", WARN
        else:
            ab_txt = f"препараты: {n_ab}" if n_ab else f"препараты: все ({n_all})"
            by_txt = " × ".join("микроорганизм" if k == "organism" else "материал"
                                for k in self._selected_by())
            mn = parse_min_significant(self._min_n_var.get(), CMP_MIN_SIGNIFICANT)
            txt = (f"✔ Готово к применению · клиники: {len(cl)} · {ab_txt} · "
                   f"разрез: {by_txt} · n ≥ {mn}")
            col = ACCENT
        self._status.configure(text=txt, text_color=col)

    # ------------------------------------------------------------------ #
    #  Спецификация и пресеты
    # ------------------------------------------------------------------ #
    def _collect(self) -> dict:
        name = sanitize_sheet_name(self._name_var.get().strip() or "Сравнение клиник")
        return {
            "name": name,
            "mode": COMPARE_CLINICS_KEY,
            "clinics": self._selected_clinics(),
            "antibiotics": self._selected_antibiotics(),
            "compare_by": self._selected_by(),
            "filter": self._filter_keys.get(self._filter_menu.get(), "positive_only"),
            "min_n": parse_min_significant(self._min_n_var.get(), CMP_MIN_SIGNIFICANT),
            "basis": self._basis_keys.get(self._basis_menu.get(), DEFAULT_BASIS),
            "dedup": self._dedup_keys.get(self._dedup_menu.get(), DEFAULT_DEDUP_MODE),
            "metrics": ["ab"],
        }

    def _save_preset(self):
        path = filedialog.asksaveasfilename(
            parent=self, title="Сохранить настройки сравнения",
            defaultextension=".json", filetypes=[("JSON", "*.json")],
            initialfile="сравнение_клиник.json")
        if not path:
            return
        try:
            save_compare_preset(self._collect(), path)
            self._status.configure(text=f"Пресет сохранён: {os.path.basename(path)}",
                                   text_color=ACCENT)
        except Exception as e:                            # noqa: BLE001
            messagebox.showerror("Ошибка", f"Не удалось сохранить пресет:\n{e}",
                                 parent=self)

    def _load_preset(self):
        path = filedialog.askopenfilename(
            parent=self, title="Загрузить настройки сравнения",
            filetypes=[("JSON", "*.json"), ("Все файлы", "*.*")])
        if not path:
            return
        try:
            spec = load_compare_preset(path)
        except Exception as e:                            # noqa: BLE001
            messagebox.showerror("Ошибка", f"Не удалось загрузить пресет:\n{e}",
                                 parent=self)
            return
        known_cl = [c for c in (spec.get("clinics") or []) if c in self._cl_vars]
        if not known_cl:
            spec["clinics"] = list(self._clinics)
        self._apply_current(spec)
        self._refresh_state()
        note = "" if known_cl else " (клиники пресета не найдены — взяты все клиники файла)"
        self._status.configure(
            text=f"Пресет загружен: {os.path.basename(path)}{note}", text_color=ACCENT)

    # ------------------------------------------------------------------ #
    def _apply(self):
        spec = self._collect()
        if len(spec["clinics"]) < 2:
            messagebox.showwarning("Проверьте настройки",
                                   "Отметьте минимум две клиники.", parent=self)
            return
        if spec["name"] in RESERVED_SHEETS:
            messagebox.showwarning("Название листа",
                                   f"Название «{spec['name']}» зарезервировано системой.\n"
                                   f"Выберите другое.", parent=self)
            return
        self.result_spec = spec
        self._close()

    def _cancel(self):
        self.result_spec = None
        self._close()

    def _close(self):
        global _LAST_FULLSCREEN
        _LAST_FULLSCREEN = self._fs
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


def open_compare_editor(master, antibiotics, clinics, counts=None,
                        current=None, defaults=None) -> dict | None:
    """Открыть настройки сравнения. Возвращает spec или None (отмена)."""
    dlg = CompareEditorDialog(master, antibiotics, clinics, counts=counts,
                              current=current, defaults=defaults)
    dlg.wait_window()
    return dlg.result_spec