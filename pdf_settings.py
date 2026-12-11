# -*- coding: utf-8 -*-
# =============================================================================
# SIRSTAT — анализ антибиотикорезистентности и эпидемиологии посевов
# Copyright (c) 2026 [Коршунов Константин Сергеевич / Kroshkos]
# Все права защищены.
# =============================================================================
"""
pdf_settings.py — модальное окно настройки PDF-отчёта, v14.4.
Изменения v14.4:
• Из вкладки «Таблицы» удалены:
  - «Порог изолятов для детальной страницы» (дублирует thresholds['locations'])
  - «Помечать малые выборки (*) при n <» и associated small_n
  (всё это теперь на вкладке «Пороги n»)
• Пороги на вкладке «Пороги n» работают как ФИЛЬТРЫ ИСКЛЮЧЕНИЯ,
  а не как пометки звёздочкой.
"""
from __future__ import annotations
import json
import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk

ALL_LABEL = 'Общая выборка (все клиники)'
ACCENT, ACCENT_HOVER = '#2CC98F', '#25A878'
HINT = ('gray40', 'gray65')
WARN = ('#B45309', '#F59E0B')
DANGER = '#E35D4A'

BATCH = {'Один PDF': 'single',
         'Отдельный PDF на каждую клинику': 'per_clinic_files',
         'Один PDF с разделами по клиникам': 'sections'}
DETAIL = {'Категории материала': 'category', 'Конкретные материалы': 'material'}
CELL = {'12': 'count', '12 из 15': 'count_n', '12 (80%)': 'count_pct'}
DRAWSM = {'Профиль в одной колонке': 'profile',
          'Отдельные столбцы 1–5': 'columns',
          'Только отдельная страница': 'page'}
CATSORT = {'По положительным пробам': 'pos', 'По изолятам': 'iso',
           'По алфавиту': 'alpha'}
ABSORT = {'По алфавиту': 'alpha', 'По частоте тестирования': 'tested',
          'По убыванию S+I': 'si'}
FMT = {'A3 альбомный': 'A3', 'A4 альбомный': 'A4'}

# Разделы отчёта с описаниями для UI
REPORT_SECTIONS = {
    'summary': 'Сводка ключевых показателей',
    'locations': 'Структура посевов по локализациям',
    'matrix': 'Локализации × микроорганизмы',
    'draws': 'Распределение по заборам',
    'draws_org': 'Заборы × микроорганизмы',
    'detail': 'Детальные страницы локализаций',
}

def _rev(d, key, default):
    for k, v in d.items():
        if v == key:
            return k
    return default


class PdfSettingsDialog(ctk.CTkToplevel):
    def __init__(self, master, clinics=None, preview_getter=None,
                 last_settings=None, default_path='', treated_default=None):
        super().__init__(master)
        self.title('Настройка PDF-отчёта')
        self.geometry('1020x850')
        self.minsize(960, 720)
        self.transient(master)
        self.result = None
        self._clinics = list(clinics or [])
        self._preview_getter = preview_getter or (lambda o: {})
        self._last = dict(last_settings or {})
        self._q: queue.Queue = queue.Queue()
        self._token = 0
        self._job = None
        self._loc_vars: dict[str, tk.BooleanVar] = {}
        self._treat_vars: dict[str, ctk.StringVar] = {}
        self._threshold_vars: dict[str, ctk.StringVar] = {}
        self._closing = False
        self._digits = (self.register(lambda P: P.isdigit() or P == ''), '%P')
        self._build(default_path, treated_default)
        self.protocol('WM_DELETE_WINDOW', self._cancel)
        self.bind('<Escape>', lambda *_: self._cancel())
        self.after(60, self._modal)
        self.after(120, self._poll)
        self._on_scope()

    # ------------------------------------------------------------------ #
    def _build(self, default_path, treated_default):
        head = ctk.CTkFrame(self, corner_radius=0, height=62,
                            fg_color=('gray86', 'gray17'))
        head.pack(fill='x')
        head.pack_propagate(False)
        ctk.CTkLabel(head, text='📄 Настройка PDF-отчёта',
                     font=ctk.CTkFont(size=18, weight='bold')).pack(
            anchor='w', padx=18, pady=(9, 0))
        ctk.CTkLabel(head, text='Дедупликация отключена · заборы 1–5 · '
                                'изоляты считаются поштучно',
                     font=ctk.CTkFont(size=11), text_color=HINT).pack(
            anchor='w', padx=18)

        tabs = ctk.CTkTabview(self, height=400)
        tabs.pack(fill='both', expand=True, padx=14, pady=(8, 0))
        for name in ('Основные', 'Таблицы', 'Пороги n', 'Локализации', 'Файл и пресет'):
            tabs.add(name)
        self._tab_main(tabs.tab('Основные'))
        self._tab_tables(tabs.tab('Таблицы'))
        self._tab_thresholds(tabs.tab('Пороги n'))
        self._tab_locs(tabs.tab('Локализации'))
        self._tab_file(tabs.tab('Файл и пресет'), default_path)

        prev = ctk.CTkFrame(self, corner_radius=8)
        prev.pack(fill='x', padx=14, pady=(8, 0))
        self.preview_label = ctk.CTkLabel(prev, text='Расчёт состава отчёта…',
                                          justify='left', anchor='w',
                                          font=ctk.CTkFont(size=12),
                                          text_color=HINT)
        self.preview_label.pack(fill='x', padx=12, pady=8)

        bottom = ctk.CTkFrame(self, fg_color='transparent')
        bottom.pack(fill='x', padx=18, pady=10)
        self.counter = ctk.CTkLabel(bottom, text='', font=ctk.CTkFont(size=12),
                                    text_color=WARN)
        self.counter.pack(side='left')
        self.ok_btn = ctk.CTkButton(bottom, text='Сформировать PDF', width=180,
                                    height=36, fg_color=ACCENT,
                                    hover_color=ACCENT_HOVER,
                                    font=ctk.CTkFont(size=13, weight='bold'),
                                    command=self._ok, state='disabled')
        self.ok_btn.pack(side='right')
        ctk.CTkButton(bottom, text='Отмена', width=110, height=36,
                      fg_color='transparent', border_width=1,
                      command=self._cancel).pack(side='right', padx=(0, 8))

        if treated_default:
            self.treated_var.set(str(int(treated_default)))

    # ---------------- «Основные» ---------------- #
    def _tab_main(self, f):
        f.columnconfigure(1, weight=1)
        rows = [
            ('Клиника / выборка:', 'clinic_menu', [ALL_LABEL] + self._clinics,
             ALL_LABEL, self._on_scope),
            ('Режим выпуска:', 'batch_menu', list(BATCH), 'Один PDF', self._on_scope),
            ('Уровень детализации стр. 4+:', 'detail_menu', list(DETAIL),
             'Категории материала', lambda *_: self._schedule_preview()),
            ('Формат страницы:', 'fmt_menu', list(FMT), 'A3 альбомный',
             lambda *_: self._schedule_preview()),
        ]
        for i, (lbl, attr, vals, dflt, cmd) in enumerate(rows):
            ctk.CTkLabel(f, text=lbl,
                         font=ctk.CTkFont(size=13, weight='bold') if i == 0
                         else ctk.CTkFont(size=12)).grid(
                row=i, column=0, sticky='w', pady=6)
            m = ctk.CTkOptionMenu(f, values=vals, width=360, command=cmd)
            m.set(dflt)
            m.grid(row=i, column=1, sticky='w')
            setattr(self, attr, m)

        ctk.CTkLabel(f, text='Учреждение (титульный лист):').grid(
            row=4, column=0, sticky='w', pady=6)
        self.org_var = ctk.StringVar()
        ctk.CTkEntry(f, textvariable=self.org_var, width=440,
                     placeholder_text='например, ГБУЗ «Городская больница №1»').grid(
            row=4, column=1, sticky='w')

        self.single_box = ctk.CTkFrame(f, fg_color='transparent')
        self.single_box.grid(row=5, column=0, columnspan=2, sticky='ew', pady=(12, 0))
        ctk.CTkLabel(self.single_box,
                     text='Количество пациентов, находящихся на лечении в период *',
                     font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w')
        self.treated_var = ctk.StringVar()
        self.treated_entry = ctk.CTkEntry(self.single_box,
                                          textvariable=self.treated_var,
                                          width=180, height=32, validate='key',
                                          validatecommand=self._digits,
                                          placeholder_text='например, 420')
        self.treated_entry.pack(anchor='w', pady=(4, 2))
        self.treated_entry.bind('<Return>', lambda *_: self._ok())
        self.treated_var.trace_add('write', lambda *_: self._validate())
        ctk.CTkLabel(self.single_box,
                     text='* Обязательное поле, целое число > 0. Значение не '
                          'проверяется по файлу и выводится на первой странице.',
                     font=ctk.CTkFont(size=11), text_color=WARN).pack(anchor='w')

        self.batch_box = ctk.CTkFrame(f, fg_color='transparent')
        self.batch_box.grid(row=6, column=0, columnspan=2, sticky='ew', pady=(12, 0))
        ctk.CTkLabel(self.batch_box, text='Пациентов на лечении — по каждой клинике *',
                     font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w')
        self.batch_scroll = ctk.CTkScrollableFrame(self.batch_box, height=150)
        self.batch_scroll.pack(fill='x', pady=(4, 0))
        self.batch_box.grid_remove()

    # ---------------- «Таблицы» (БЕЗ ПОРОГОВ — они на отдельной вкладке) ---------------- #
    def _tab_tables(self, f):
        f.columnconfigure(1, weight=1)
        rows = [
            ('Формат ячейки антибиотика:', 'cell_menu', list(CELL), '12'),
            ('Сортировка локализаций:', 'cat_menu', list(CATSORT),
             'По положительным пробам'),
            ('Сортировка антибиотиков:', 'ab_menu', list(ABSORT), 'По алфавиту'),
            ('Заборы 1–5:', 'draws_menu', list(DRAWSM), 'Профиль в одной колонке'),
        ]
        for i, (lbl, attr, vals, dflt) in enumerate(rows):
            ctk.CTkLabel(f, text=lbl).grid(row=i, column=0, sticky='w', pady=6)
            m = ctk.CTkOptionMenu(f, values=vals, width=320,
                                  command=lambda *_: self._schedule_preview())
            m.set(dflt)
            m.grid(row=i, column=1, sticky='w')
            setattr(self, attr, m)

        r = len(rows)
        # Оставили только топ-N микроорганизмов — пороги вынесены на вкладку «Пороги n»
        ctk.CTkLabel(f, text='Топ-N микроорганизмов (0 = все):').grid(
            row=r, column=0, sticky='w', pady=6)
        self.top_var = ctk.StringVar(value='12')
        ctk.CTkEntry(f, textvariable=self.top_var, width=80, validate='key',
                     validatecommand=self._digits).grid(row=r, column=1, sticky='w')
        self.top_var.trace_add('write', lambda *_: self._schedule_preview())
        r += 1

        self.heat_var = tk.BooleanVar(master=self, value=False)
        ctk.CTkCheckBox(f, text='Раскрашивать ячейки по доле S+I (зелёный → красный)',
                        variable=self.heat_var,
                        command=self._schedule_preview).grid(
            row=r, column=0, columnspan=2, sticky='w', pady=6)
        r += 1

        self.merge_var = tk.BooleanVar(master=self, value=True)
        ctk.CTkCheckBox(f, text='Объединять препараты одного вещества '
                                '(Гентамицин высокого уровня → Гентамицин)',
                        variable=self.merge_var,
                        command=self._schedule_preview).grid(
            row=r, column=0, columnspan=2, sticky='w')
        r += 1

        ctk.CTkLabel(f, text='⚠ «Высокого уровня» — тест на синергизм с другими '
                             'breakpoints. Слияние консервативное: R > I > S. '
                             'Факт слияния попадёт в журнал и в отчёт.\n'
                             '⚠ Пороги исключения настраиваются на вкладке «Пороги n».',
                     font=ctk.CTkFont(size=11), text_color=WARN,
                     wraplength=900, justify='left').grid(
            row=r, column=0, columnspan=2, sticky='w', pady=(2, 0))

    # ---------------- «Пороги n» (ФИЛЬТРЫ ИСКЛЮЧЕНИЯ) ---------------- #
    def _tab_thresholds(self, f):
        """Настройка порогов n для каждого раздела отчёта.
        Значения ниже порога ИСКЛЮЧАЮТСЯ из отображения (не помечаются)."""
        f.columnconfigure(1, weight=1)

        ctk.CTkLabel(f, text='Пороги исключения n для каждого раздела отчёта',
                     font=ctk.CTkFont(size=14, weight='bold')).grid(
            row=0, column=0, columnspan=3, sticky='w', pady=(6, 4))

        ctk.CTkLabel(f, text='Раздел отчёта',
                     font=ctk.CTkFont(size=12, weight='bold')).grid(
            row=1, column=0, sticky='w', padx=(0, 10), pady=4)
        ctk.CTkLabel(f, text='Порог n ≥',
                     font=ctk.CTkFont(size=12, weight='bold')).grid(
            row=1, column=1, sticky='w', padx=(0, 10), pady=4)
        ctk.CTkLabel(f, text='Что исключается при n < порога',
                     font=ctk.CTkFont(size=12, weight='bold')).grid(
            row=1, column=2, sticky='w', padx=(0, 10), pady=4)

        descriptions = {
            'summary': 'Карточки сводки со значениями ниже порога скрываются',
            'locations': 'Локализации с числом изолятов ниже порога не получают детальных страниц',
            'matrix': 'Ячейки матрицы с n < порога показываются как «—» (исключаются)',
            'draws': 'Строки локализаций с общим n < порога исключаются из таблицы',
            'draws_org': 'Строки микроорганизмов с общим n < порога исключаются из таблицы',
            'detail': 'Микроорганизмы с isolates < порога не показываются; '
                      'антибиотики с n < порога показываются как «—»',
        }

        default_thresholds = {
            'summary': 0,
            'locations': 0,
            'matrix': 5,
            'draws': 5,
            'draws_org': 5,
            'detail': 5,
        }

        for i, (section_key, section_name) in enumerate(REPORT_SECTIONS.items(), start=2):
            ctk.CTkLabel(f, text=section_name,
                         font=ctk.CTkFont(size=12)).grid(
                row=i, column=0, sticky='w', padx=(0, 10), pady=4)

            var = ctk.StringVar(value=str(default_thresholds.get(section_key, 0)))
            var.trace_add('write', lambda *_: self._schedule_preview())
            ctk.CTkEntry(f, textvariable=var, width=80, validate='key',
                         validatecommand=self._digits).grid(
                row=i, column=1, sticky='w', padx=(0, 10), pady=4)
            self._threshold_vars[section_key] = var

            ctk.CTkLabel(f, text=descriptions.get(section_key, ''),
                         font=ctk.CTkFont(size=11), text_color=HINT,
                         justify='left', wraplength=500).grid(
                row=i, column=2, sticky='w', padx=(0, 10), pady=4)

        ctk.CTkLabel(f, text='⚠ Порог 0 означает, что исключение не применяется. '
                             'Данные со значениями ниже порога ИСКЛЮЧАЮТСЯ '
                             'из соответствующего раздела (не помечаются звёздочкой).',
                     font=ctk.CTkFont(size=11), text_color=WARN,
                     justify='left', wraplength=900).grid(
            row=len(REPORT_SECTIONS) + 2, column=0, columnspan=3, sticky='w', pady=(10, 0))

    # ---------------- «Локализации» ---------------- #
    def _tab_locs(self, f):
        top = ctk.CTkFrame(f, fg_color='transparent')
        top.pack(fill='x')
        ctk.CTkLabel(top, text='Какие локализации включить в отчёт:',
                     font=ctk.CTkFont(size=13, weight='bold')).pack(side='left')
        ctk.CTkButton(top, text='Все', width=70, height=26, fg_color='transparent',
                      border_width=1,
                      command=lambda: self._set_all_locs(True)).pack(side='right', padx=4)
        ctk.CTkButton(top, text='Снять', width=70, height=26, fg_color='transparent',
                      border_width=1,
                      command=lambda: self._set_all_locs(False)).pack(side='right')

        self.loc_scroll = ctk.CTkScrollableFrame(f)
        self.loc_scroll.pack(fill='both', expand=True, pady=(6, 0))

        ctk.CTkLabel(f, text='Отбор влияет на все страницы, включая сводку. '
                             'Порог изолятов (вкладка «Пороги n») влияет только '
                             'на детальные страницы.',
                     font=ctk.CTkFont(size=11), text_color=HINT).pack(
            anchor='w', pady=(4, 0))

    # ---------------- «Файл и пресет» ---------------- #
    def _tab_file(self, f, default_path):
        f.columnconfigure(1, weight=1)
        ctk.CTkLabel(f, text='Куда сохранить PDF:',
                     font=ctk.CTkFont(size=13, weight='bold')).grid(
            row=0, column=0, columnspan=3, sticky='w', pady=(6, 4))
        self.path_var = ctk.StringVar(value=default_path)
        ctk.CTkEntry(f, textvariable=self.path_var).grid(
            row=1, column=0, columnspan=2, sticky='ew', padx=(0, 8))
        ctk.CTkButton(f, text='Обзор…', width=110, command=self._pick_path).grid(
            row=1, column=2)
        self.path_var.trace_add('write', lambda *_: self._validate())

        self.open_var = tk.BooleanVar(master=self, value=True)
        ctk.CTkCheckBox(f, text='Открыть PDF после формирования',
                        variable=self.open_var).grid(
            row=2, column=0, columnspan=3, sticky='w', pady=10)

        bar = ctk.CTkFrame(f, fg_color='transparent')
        bar.grid(row=3, column=0, columnspan=3, sticky='w', pady=(16, 0))
        ctk.CTkButton(bar, text='💾 Сохранить пресет…', width=180,
                      fg_color='transparent', border_width=1,
                      command=self._save_preset).pack(side='left', padx=(0, 8))
        ctk.CTkButton(bar, text='📂 Загрузить пресет…', width=180,
                      fg_color='transparent', border_width=1,
                      command=self._load_preset).pack(side='left', padx=(0, 8))
        ctk.CTkButton(bar, text='↺ Как в прошлый раз', width=170,
                      fg_color='transparent', border_width=1,
                      command=self._apply_last).pack(side='left')

        ctk.CTkLabel(f, text='Пресет — JSON со всеми настройками окна. '
                             'Число пациентов на лечении в пресет не сохраняется.',
                     font=ctk.CTkFont(size=11), text_color=HINT).grid(
            row=4, column=0, columnspan=3, sticky='w', pady=(10, 0))

    # ------------------------------------------------------------------ #
    def _modal(self):
        try:
            self.lift()
            self.wait_visibility()
            self.grab_set()
            self.focus_set()
            self.treated_entry.focus_set()
        except Exception:
            pass

    def _batch(self):
        return BATCH[self.batch_menu.get()]

    def _scope_clinics(self):
        if self._batch() == 'single':
            c = self.clinic_menu.get()
            return [] if c == ALL_LABEL else [c]
        return list(self._clinics)

    def _on_scope(self, *_):
        batch = self._batch() != 'single'
        self.clinic_menu.configure(state='disabled' if batch else 'normal')
        if batch:
            self.single_box.grid_remove()
            self.batch_box.grid()
            self._build_batch_entries()
        else:
            self.batch_box.grid_remove()
            self.single_box.grid()
        self._validate()
        self._schedule_preview()

    def _build_batch_entries(self):
        for w in self.batch_scroll.winfo_children():
            w.destroy()
        keep = {k: v.get() for k, v in self._treat_vars.items()}
        self._treat_vars.clear()
        for i, cl in enumerate(self._scope_clinics()):
            ctk.CTkLabel(self.batch_scroll, text=cl,
                         font=ctk.CTkFont(size=12)).grid(
                row=i, column=0, sticky='w', padx=(4, 12), pady=3)
            var = ctk.StringVar(value=keep.get(cl, ''))
            var.trace_add('write', lambda *_: self._validate())
            ctk.CTkEntry(self.batch_scroll, textvariable=var, width=120, height=28,
                         validate='key', validatecommand=self._digits).grid(
                row=i, column=1, sticky='w')
            self._treat_vars[cl] = var

    @staticmethod
    def _ok_int(v):
        s = str(v).strip()
        return s.isdigit() and int(s) > 0

    def _validate(self):
        if self._closing:
            return
        need = []
        if self._batch() == 'single':
            if not self._ok_int(self.treated_var.get()):
                need.append('число пациентов на лечении')
        else:
            bad = [c for c, v in self._treat_vars.items() if not self._ok_int(v.get())]
            if not self._treat_vars:
                need.append('клиники не определены')
            elif bad:
                need.append(f'пациенты для клиник: {len(bad)}')
        if not self.path_var.get().strip():
            need.append('путь к файлу')
        if need:
            self.ok_btn.configure(state='disabled', fg_color='gray45')
            self.counter.configure(text='Осталось ввести: ' + ', '.join(need),
                                   text_color=WARN)
        else:
            self.ok_btn.configure(state='normal', fg_color=ACCENT)
            self.counter.configure(text='Все обязательные поля заполнены ✓',
                                   text_color=ACCENT)

    # ---------------- превью ---------------- #
    def _get_options(self):
        labels = list(self._loc_vars)
        chosen = [k for k, v in self._loc_vars.items() if v.get()]

        # Собираем пороги по разделам
        thresholds = {}
        for section_key, var in self._threshold_vars.items():
            try:
                thresholds[section_key] = max(0, int(var.get() or 0))
            except (TypeError, ValueError):
                thresholds[section_key] = 0

        return dict(
            batch_mode=self._batch(),
            clinic=None if self.clinic_menu.get() == ALL_LABEL else self.clinic_menu.get(),
            clinics=self._scope_clinics() or None,
            detail_level=DETAIL[self.detail_menu.get()],
            locations=chosen if labels and len(chosen) != len(labels) else None,
            top_orgs=int(self.top_var.get() or 0),
            cell_mode=CELL[self.cell_menu.get()],
            heat=bool(self.heat_var.get()),
            ab_sort=ABSORT[self.ab_menu.get()],
            cat_sort=CATSORT[self.cat_menu.get()],
            draws_mode=DRAWSM[self.draws_menu.get()],
            merge_ab=bool(self.merge_var.get()),
            page_format=FMT[self.fmt_menu.get()],
            thresholds=thresholds,
        )

    def _schedule_preview(self, *_):
        if self._closing:
            return
        if self._job:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
        self._job = self.after(350, self._start_preview)

    def _start_preview(self):
        self._token += 1
        token, opts = self._token, self._get_options()
        self.preview_label.configure(text='Расчёт состава отчёта…', text_color=HINT)
        threading.Thread(target=self._preview_worker, args=(token, opts),
                         daemon=True).start()

    def _preview_worker(self, token, opts):
        try:
            res = self._preview_getter(opts)
        except Exception as e:
            res = {'error': f'{type(e).__name__}: {e}'}
        self._q.put((token, res))

    def _poll(self):
        if self._closing:
            return
        try:
            while True:
                token, res = self._q.get_nowait()
                if token == self._token:
                    self._apply_preview(res)
        except queue.Empty:
            pass
        self.after(120, self._poll)

    def _apply_preview(self, res):
        if res.get('error'):
            self.preview_label.configure(
                text='Не удалось рассчитать состав: ' + res['error'],
                text_color=DANGER)
            return
        files = res.get('files', [])
        if len(files) == 1:
            head = (f"Будет страниц: ~{files[0]['pages']} · "
                    f"изолятов: {files[0]['isolates']}")
        elif files:
            head = (f"Файлов: {len(files)} · страниц всего: ~{res['pages']} "
                    f"(в среднем {res['pages'] // len(files)} на файл)")
        else:
            head = 'Нет данных для отчёта'
        locs = res.get('locations', [])
        self._rebuild_locs(locs)
        listing = ' · '.join(f"{l['label']}: {l['isolates']}"
                             + ('' if l['detail'] else ' (без детальной)')
                             for l in locs[:8])
        warn = ('  ⚠ ' + ' '.join(res.get('warnings', [])[:1])) if res.get('warnings') else ''
        self.preview_label.configure(
            text=head + '\n' + (listing or 'локализаций нет') + warn,
            text_color=WARN if warn else HINT)

    def _rebuild_locs(self, locs):
        labels = [l['label'] for l in locs]
        if labels == list(self._loc_vars):
            return
        keep = {k: v.get() for k, v in self._loc_vars.items()}
        for w in self.loc_scroll.winfo_children():
            w.destroy()
        self._loc_vars.clear()
        for i, l in enumerate(locs):
            var = tk.BooleanVar(master=self, value=keep.get(l['label'], True))
            var.trace_add('write', lambda *_: self._schedule_preview())
            ctk.CTkCheckBox(self.loc_scroll,
                            text=f"{l['label']} — изолятов {l['isolates']}, "
                                 f"пациентов {l['patients']}, проб с ростом {l['pos']}",
                            variable=var, font=ctk.CTkFont(size=12)).grid(
                row=i, column=0, sticky='w', pady=2)
            self._loc_vars[l['label']] = var

    def _set_all_locs(self, value):
        for v in self._loc_vars.values():
            v.set(value)

    # ---------------- пресеты ---------------- #
    def _pick_path(self):
        p = filedialog.asksaveasfilename(
            parent=self, title='Сохранить PDF как', defaultextension='.pdf',
            initialfile=os.path.basename(self.path_var.get() or 'отчёт.pdf'),
            filetypes=[('PDF', '*.pdf')])
        if p:
            self.path_var.set(p)

    def _preset_dict(self):
        d = self._get_options()
        d.update(title_org=self.org_var.get().strip(),
                 open_after=bool(self.open_var.get()))
        d.pop('locations', None)
        d.pop('clinics', None)
        return d

    def _save_preset(self):
        p = filedialog.asksaveasfilename(parent=self, title='Сохранить пресет PDF',
                                         defaultextension='.json',
                                         filetypes=[('JSON', '*.json')])
        if not p:
            return
        try:
            with open(p, 'w', encoding='utf-8') as f:
                json.dump(self._preset_dict(), f, ensure_ascii=False, indent=2)
            messagebox.showinfo('Пресет сохранён', os.path.basename(p), parent=self)
        except OSError as e:
            messagebox.showerror('Ошибка', str(e), parent=self)

    def _load_preset(self):
        p = filedialog.askopenfilename(parent=self, title='Загрузить пресет PDF',
                                       filetypes=[('JSON', '*.json')])
        if not p:
            return
        try:
            with open(p, 'r', encoding='utf-8') as f:
                self._apply_settings(json.load(f))
        except (OSError, ValueError) as e:
            messagebox.showerror('Ошибка загрузки', str(e), parent=self)

    def _apply_last(self):
        if not self._last:
            messagebox.showinfo('Нет данных',
                                'В этой сессии отчёт ещё не формировался.',
                                parent=self)
            return
        self._apply_settings(self._last)

    def _apply_settings(self, s):
        s = dict(s or {})
        self.batch_menu.set(_rev(BATCH, s.get('batch_mode', 'single'), 'Один PDF'))
        self.detail_menu.set(_rev(DETAIL, s.get('detail_level', 'category'),
                                  'Категории материала'))
        self.cell_menu.set(_rev(CELL, s.get('cell_mode', 'count'), '12'))
        self.cat_menu.set(_rev(CATSORT, s.get('cat_sort', 'pos'),
                               'По положительным пробам'))
        self.ab_menu.set(_rev(ABSORT, s.get('ab_sort', 'alpha'), 'По алфавиту'))
        self.draws_menu.set(_rev(DRAWSM, s.get('draws_mode', 'profile'),
                                 'Профиль в одной колонке'))
        self.fmt_menu.set(_rev(FMT, s.get('page_format', 'A3'), 'A3 альбомный'))
        self.top_var.set(str(s.get('top_orgs', 12)))
        self.heat_var.set(bool(s.get('heat', False)))
        self.merge_var.set(bool(s.get('merge_ab', True)))
        self.open_var.set(bool(s.get('open_after', True)))
        self.org_var.set(str(s.get('title_org', '')))

        # Восстанавливаем пороги по разделам
        thresholds = s.get('thresholds', {})
        for section_key, var in self._threshold_vars.items():
            var.set(str(thresholds.get(section_key, 0)))

        if s.get('clinic') in self._clinics:
            self.clinic_menu.set(s['clinic'])
        self._on_scope()

    # ---------------- завершение ---------------- #
    def _ok(self):
        self._validate()
        if str(self.ok_btn.cget('state')) != 'normal':
            return
        opts = self._get_options()
        opts.update(title_org=self.org_var.get().strip(),
                    output_path=self.path_var.get().strip(),
                    open_after=bool(self.open_var.get()))
        if self._batch() == 'single':
            opts['treated_patients'] = int(self.treated_var.get())
            opts['treated_by_clinic'] = {}
        else:
            opts['treated_by_clinic'] = {c: int(v.get())
                                         for c, v in self._treat_vars.items()}
            opts['treated_patients'] = None
        self.result = opts
        self._close()

    def _cancel(self):
        self.result = None
        self._close()

    def _close(self):
        self._closing = True
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


def open_pdf_settings(master, clinics=None, preview_getter=None, last_settings=None,
                      default_path='', treated_default=None):
    dlg = PdfSettingsDialog(master, clinics=clinics, preview_getter=preview_getter,
                            last_settings=last_settings, default_path=default_path,
                            treated_default=treated_default)
    dlg.wait_window()
    return dlg.result