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
category_editor.py — редактор распределения материалов по категориям.

Исправления:
  • Убран ctk.CTkInputDialog: его __init__ не принимает parent/master
    (TypeError в установленной версии CustomTkinter) и окно не было модальным.
    Вместо него — собственный диалог _Prompt (ввод текста и выбор из списка),
    корректно центрируется над окном-владельцем и возвращает ему grab.
  • Удаление категории выбирается из списка, а не вводится руками.
  • Материалы, отличающиеся только регистром/пробелами, больше не создают
    дублирующийся iid в Treeview (это приводило к TclError).
  • Таблица перекрашивается под текущую тему, исключённые материалы — красным.

Добавлено: полноэкранный режим (кнопка в шапке, F11, Esc — выход).
"""
from __future__ import annotations

import tkinter as tk
import tkinter.ttk as ttk
from tkinter import messagebox

import customtkinter as ctk

try:
    from app_core import categorize_material, _norm, EXCLUDED_MARKER
except ImportError:                                    # pragma: no cover
    from app_core import categorize_material, _norm
    EXCLUDED_MARKER = '__EXCLUDED__'

ACCENT = "#2CC98F"
ACCENT_HOVER = "#25A878"
DANGER = "#E35D4A"
BLUE = "#3B82F6"
HINT = ("gray40", "gray65")
WARN = ("#B45309", "#F59E0B")

_NEW_CAT = "— новая категория —"
_LAST_FULLSCREEN = False        # запоминаем режим между открытиями окна


# ---------------------------------------------------------------------------
# Собственный модальный диалог ввода / выбора (замена CTkInputDialog)
# ---------------------------------------------------------------------------
class _Prompt(ctk.CTkToplevel):
    """Небольшое модальное окно: ввод строки либо выбор из списка."""

    def __init__(self, owner, title, prompt, options=None, initial=""):
        super().__init__(owner)
        self._owner = owner
        self._options = list(options or [])
        self.value: str | None = None

        self.title(title)
        self.transient(owner)
        self.resizable(False, False)

        box = ctk.CTkFrame(self, fg_color="transparent")
        box.pack(fill="both", expand=True, padx=18, pady=14)

        ctk.CTkLabel(box, text=prompt, font=ctk.CTkFont(size=13),
                     justify="left", anchor="w", wraplength=380).pack(fill="x")

        self._var = ctk.StringVar(value=initial)
        if self._options:
            self._widget = ctk.CTkOptionMenu(box, values=self._options,
                                             variable=self._var, width=360,
                                             height=30)
            self._var.set(initial if initial in self._options else self._options[0])
        else:
            self._widget = ctk.CTkEntry(box, textvariable=self._var,
                                        width=360, height=32,
                                        placeholder_text="Название…")
        self._widget.pack(fill="x", pady=(10, 0))

        self._err = ctk.CTkLabel(box, text="", font=ctk.CTkFont(size=11),
                                 text_color=DANGER, anchor="w")
        self._err.pack(fill="x", pady=(4, 0))

        btns = ctk.CTkFrame(box, fg_color="transparent")
        btns.pack(fill="x", pady=(8, 0))
        ctk.CTkButton(btns, text="Отмена", width=92, height=30,
                      fg_color="transparent", border_width=1,
                      command=self._cancel).pack(side="right", padx=(8, 0))
        ctk.CTkButton(btns, text="ОК", width=92, height=30,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      font=ctk.CTkFont(size=12, weight="bold"),
                      command=self._ok).pack(side="right")

        self.bind("<Return>", lambda *_: self._ok())
        self.bind("<Escape>", lambda *_: self._cancel())
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.after(20, self._show)

    def _show(self):
        try:
            self.update_idletasks()
            w = max(420, self.winfo_reqwidth())
            h = max(150, self.winfo_reqheight())
            x = self._owner.winfo_rootx() + max(0, (self._owner.winfo_width() - w) // 2)
            y = self._owner.winfo_rooty() + max(0, (self._owner.winfo_height() - h) // 3)
            self.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")
            self.wait_visibility()
            self.grab_set()
            self.focus_set()
            self._widget.focus_set()
            if not self._options:
                try:
                    self._widget.icursor("end")
                except Exception:
                    pass
        except Exception:
            pass

    def _ok(self):
        val = str(self._var.get() or "").strip()
        if not self._options and not val:
            self._err.configure(text="Введите название.")
            self.bell()
            return
        self.value = val or None
        self._close()

    def _cancel(self):
        self.value = None
        self._close()

    def _close(self):
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()
        # возвращаем модальность окну-владельцу
        try:
            self._owner.grab_set()
            self._owner.focus_set()
        except Exception:
            pass


def _ask_text(owner, title, prompt, initial="") -> str | None:
    dlg = _Prompt(owner, title, prompt, initial=initial)
    dlg.wait_window()
    return dlg.value


def _ask_choice(owner, title, prompt, options) -> str | None:
    options = [str(o) for o in (options or [])]
    if not options:
        return None
    dlg = _Prompt(owner, title, prompt, options=options, initial=options[0])
    dlg.wait_window()
    return dlg.value


# ---------------------------------------------------------------------------
# Основное окно
# ---------------------------------------------------------------------------
class CategoryEditorDialog(ctk.CTkToplevel):
    """Модальное окно редактирования категорий материалов."""

    def __init__(self, master, materials: list[str],
                 current_mapping: dict[str, str] | None = None):
        super().__init__(master)
        self.title("Распределение материалов по категориям")
        self.geometry("1060x720")
        self.minsize(900, 560)
        self.transient(master)

        # дедупликация по нормализованному ключу: иначе дубли iid в Treeview
        uniq: dict[str, str] = {}
        for m in (materials or []):
            key = _norm(m)
            if key:
                uniq.setdefault(key, str(m).strip())
        self._materials = sorted(uniq.values(), key=str.lower)

        self.result_mapping: dict[str, str] | None = None
        self._mapping: dict[str, str] = {}
        self._categories: list[str] = []

        self._fs = False
        self._fs_geom = None

        self._init_mapping(current_mapping)
        self._build_ui()
        self._populate_list()
        self._update_status()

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

    def _init_mapping(self, current_mapping):
        cats: list[str] = []
        for m in self._materials:
            norm = _norm(m)
            default_cat = categorize_material(m)[0]
            cat = (current_mapping or {}).get(norm, default_cat)
            self._mapping[norm] = cat
            if cat != EXCLUDED_MARKER and cat not in cats:
                cats.append(cat)
        for v in (current_mapping or {}).values():
            if v != EXCLUDED_MARKER and v not in cats:
                cats.append(v)
        if not cats:
            cats = ["другие"]
        self._categories = cats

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
        hbox.pack(fill="x", padx=16, pady=10)

        titles = ctk.CTkFrame(hbox, fg_color="transparent")
        titles.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(titles, text="Распределение материалов по категориям",
                     font=ctk.CTkFont(size=16, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(titles,
                     text="Назначьте материалу категорию, создайте группу, "
                          "исключите материал из статистики. F11 — на весь экран.",
                     font=ctk.CTkFont(size=12), text_color=HINT).pack(anchor="w")

        tools = ctk.CTkFrame(hbox, fg_color="transparent")
        tools.pack(side="right")
        self._fs_btn = ctk.CTkButton(tools, text="⛶ На весь экран", width=150,
                                     height=30, fg_color="transparent",
                                     border_width=1, command=self._toggle_fs)
        self._fs_btn.pack(side="right")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=14, pady=(8, 4))
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        self._build_table(body)
        self._build_actions(body)
        self._build_bottom()

    def _build_table(self, body):
        left = ctk.CTkFrame(body)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left.rowconfigure(1, weight=1)
        left.columnconfigure(0, weight=1)

        top = ctk.CTkFrame(left, fg_color="transparent")
        top.grid(row=0, column=0, columnspan=2, sticky="ew", padx=12, pady=(10, 4))
        top.columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text=f"Материалы в файле: {len(self._materials)}",
                     font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=0, sticky="w")
        self._filter_var = ctk.StringVar()
        self._filter_var.trace_add("write", lambda *_: self._populate_list())
        ctk.CTkEntry(top, textvariable=self._filter_var, width=200, height=28,
                     placeholder_text="Поиск материала…").grid(
            row=0, column=1, sticky="e")

        holder = ctk.CTkFrame(left, fg_color="transparent")
        holder.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=12, pady=(0, 10))

        self._style = ttk.Style()
        try:
            self._style.theme_use("clam")
        except Exception:
            pass

        self._tree = ttk.Treeview(holder, columns=("material", "category"),
                                  show="headings", selectmode="extended")
        self._tree.heading("material", text="Материал")
        self._tree.heading("category", text="Категория")
        self._tree.column("material", width=400, stretch=True)
        self._tree.column("category", width=210, stretch=False)
        vsb = ttk.Scrollbar(holder, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self._tree.bind("<<TreeviewSelect>>", self._on_select)
        self._style_tree()

    def _style_tree(self):
        light = ctk.get_appearance_mode() == "Light"
        bg = "#ffffff" if light else "#2b2b2b"
        fg = "#111318" if light else "#e5e5e5"
        hbg = "#dbe4ee" if light else "#3a3a3a"
        try:
            self._style.configure("Treeview", background=bg, fieldbackground=bg,
                                  foreground=fg, rowheight=24, borderwidth=0)
            self._style.configure("Treeview.Heading", background=hbg,
                                  foreground=fg, font=("Segoe UI", 10, "bold"))
            self._style.map("Treeview", background=[("selected", BLUE)],
                            foreground=[("selected", "white")])
            self._tree.tag_configure("excluded", foreground=DANGER)
        except Exception:
            pass

    def _build_actions(self, body):
        right = ctk.CTkFrame(body)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)

        ctk.CTkLabel(right, text="Действия с выбранными материалами",
                     font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=(10, 6))

        box = ctk.CTkFrame(right, fg_color="transparent")
        box.grid(row=1, column=0, sticky="ew", padx=12)

        self._cat_var = ctk.StringVar(value=self._categories[0])
        self._cat_combo = ctk.CTkOptionMenu(
            box, variable=self._cat_var,
            values=self._categories + [_NEW_CAT], width=230,
            command=self._on_category_chosen)
        self._cat_combo.pack(fill="x", pady=(0, 6))

        ctk.CTkButton(box, text="Назначить категорию", height=30,
                      fg_color=BLUE, command=self._assign_category).pack(fill="x", pady=2)
        ctk.CTkButton(box, text="Сделать отдельной категорией", height=30,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      command=self._make_own_category).pack(fill="x", pady=2)
        ctk.CTkButton(box, text="⛔ Исключить из статистики", height=30,
                      fg_color=DANGER, command=self._exclude_selected).pack(fill="x", pady=2)
        ctk.CTkButton(box, text="Вернуть в статистику", height=30,
                      fg_color="transparent", border_width=1,
                      command=self._include_selected).pack(fill="x", pady=(2, 12))

        ctk.CTkButton(box, text="➕ Добавить категорию…", height=28,
                      fg_color="transparent", border_width=1,
                      command=self._add_category).pack(fill="x", pady=2)
        ctk.CTkButton(box, text="🗑 Удалить категорию…", height=28,
                      fg_color="transparent", border_width=1,
                      command=self._remove_category).pack(fill="x", pady=(2, 12))
        ctk.CTkButton(box, text="↺ Сбросить к умолчаниям", height=28,
                      fg_color="transparent", border_width=1,
                      command=self._reset_defaults).pack(fill="x", pady=2)

        self._info_label = ctk.CTkLabel(right, text="Выберите материал(ы) в списке слева",
                                        font=ctk.CTkFont(size=11), text_color=HINT,
                                        justify="left", wraplength=230)
        self._info_label.grid(row=2, column=0, sticky="w", padx=12, pady=(10, 0))

    def _build_bottom(self):
        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.pack(fill="x", padx=14, pady=(4, 12))
        self._status_label = ctk.CTkLabel(bottom, text="", font=ctk.CTkFont(size=11),
                                          text_color=HINT, anchor="w", justify="left")
        self._status_label.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(bottom, text="Отмена", width=100, height=34,
                      fg_color="transparent", border_width=1,
                      command=self._cancel).pack(side="right", padx=(8, 0))
        ctk.CTkButton(bottom, text="✔ Применить", width=140, height=34,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      font=ctk.CTkFont(size=13, weight="bold"),
                      command=self._apply).pack(side="right")

    # ------------------------------------------------------------------ #
    #  Список
    # ------------------------------------------------------------------ #
    def _populate_list(self):
        self._tree.delete(*self._tree.get_children())
        q = self._filter_var.get().strip().lower()
        for m in self._materials:
            if q and q not in m.lower():
                continue
            norm = _norm(m)
            cat = self._mapping.get(norm, "другие")
            excluded = cat == EXCLUDED_MARKER
            self._tree.insert("", "end", iid=norm,
                              values=(m, "⛔ ИСКЛЮЧЁН" if excluded else cat),
                              tags=("excluded",) if excluded else ())
        self._update_status()

    def _update_status(self):
        n_excl = sum(1 for v in self._mapping.values() if v == EXCLUDED_MARKER)
        cats = {v for v in self._mapping.values() if v != EXCLUDED_MARKER}
        self._status_label.configure(
            text=f"материалов: {len(self._materials)} · категорий: {len(cats)} · "
                 f"исключено материалов: {n_excl}")

    def _on_select(self, _event=None):
        sel = self._tree.selection()
        if not sel:
            self._info_label.configure(text="Выберите материал(ы) в списке слева")
        elif len(sel) == 1:
            cat = self._mapping.get(sel[0], "другие")
            txt = ("⛔ Исключён из статистики" if cat == EXCLUDED_MARKER
                   else f"Категория: {cat}")
            self._info_label.configure(text=f"{sel[0]}\n{txt}")
        else:
            self._info_label.configure(text=f"Выбрано материалов: {len(sel)}")

    def _selected(self) -> list[str]:
        return list(self._tree.selection())

    def _require_selection(self) -> list[str]:
        sel = self._selected()
        if not sel:
            messagebox.showinfo("Выбор", "Сначала выберите материал(ы) в списке.",
                                parent=self)
        return sel

    def _refresh_categories(self):
        self._cat_combo.configure(values=self._categories + [_NEW_CAT])
        if self._cat_var.get() not in self._categories:
            self._cat_var.set(self._categories[0] if self._categories else _NEW_CAT)

    # ------------------------------------------------------------------ #
    #  Действия
    # ------------------------------------------------------------------ #
    def _assign_category(self):
        cat = self._cat_var.get()
        if cat == _NEW_CAT:
            self._add_category(assign=True)
            return
        sel = self._require_selection()
        if not sel:
            return
        if cat not in self._categories:
            messagebox.showwarning("Категория", "Выберите категорию из списка.",
                                   parent=self)
            return
        for norm in sel:
            self._mapping[norm] = cat
        self._populate_list()
        self._status_label.configure(
            text=f"Назначено: {len(sel)} материал(ов) → «{cat}»")

    def _on_category_chosen(self, choice):
        if choice == _NEW_CAT:
            self._add_category(assign=True)

    def _make_own_category(self):
        sel = self._require_selection()
        if not sel:
            return
        for norm in sel:
            name = norm or "прочее"
            if name not in self._categories:
                self._categories.append(name)
            self._mapping[norm] = name
        self._refresh_categories()
        self._populate_list()
        self._status_label.configure(
            text=f"Создано отдельных категорий: {len(sel)}")

    def _exclude_selected(self):
        sel = self._require_selection()
        if not sel:
            return
        for norm in sel:
            self._mapping[norm] = EXCLUDED_MARKER
        self._populate_list()
        self._status_label.configure(
            text=f"Исключено из статистики: {len(sel)} материал(ов)")

    def _include_selected(self):
        sel = self._require_selection()
        if not sel:
            return
        for norm in sel:
            self._mapping[norm] = categorize_material(norm)[0]
            cat = self._mapping[norm]
            if cat not in self._categories:
                self._categories.append(cat)
        self._refresh_categories()
        self._populate_list()
        self._status_label.configure(text=f"Возвращено в статистику: {len(sel)}")

    def _add_category(self, assign=False):
        name = _ask_text(self, "Новая категория",
                         "Введите название новой категории:")
        if not name:
            self._refresh_categories()
            return
        existing = next((c for c in self._categories if c.lower() == name.lower()), None)
        if existing:
            messagebox.showinfo("Дубликат", f"Категория «{existing}» уже существует.",
                                parent=self)
            target = existing
        else:
            self._categories.append(name)
            target = name
        self._refresh_categories()
        if assign:
            sel = self._selected()
            for norm in sel:
                self._mapping[norm] = target
            self._cat_var.set(target)
            self._populate_list()
            self._status_label.configure(
                text=f"Категория «{target}» назначена {len(sel)} материал(ам)")
        else:
            self._cat_var.set(target)
            self._status_label.configure(text=f"Категория «{target}» добавлена.")

    def _remove_category(self):
        if not self._categories:
            messagebox.showinfo("Нет категорий", "Список категорий пуст.", parent=self)
            return
        name = _ask_choice(self, "Удалить категорию",
                           "Какую категорию удалить?\n"
                           "Её материалы будут перемещены в «другие».",
                           self._categories)
        if not name or name not in self._categories:
            return
        self._categories.remove(name)
        if "другие" not in self._categories:
            self._categories.append("другие")
        for norm, cat in list(self._mapping.items()):
            if cat == name:
                self._mapping[norm] = "другие"
        self._refresh_categories()
        self._populate_list()
        self._status_label.configure(
            text=f"Категория «{name}» удалена, материалы → «другие».")

    def _reset_defaults(self):
        if not messagebox.askyesno("Сброс",
                                   "Вернуть распределение по умолчанию?\n"
                                   "Все пользовательские изменения будут потеряны.",
                                   parent=self):
            return
        cats: list[str] = []
        for m in self._materials:
            cat = categorize_material(m)[0]
            self._mapping[_norm(m)] = cat
            if cat not in cats:
                cats.append(cat)
        self._categories = cats or ["другие"]
        self._refresh_categories()
        self._populate_list()
        self._status_label.configure(text="Распределение сброшено к умолчаниям.")

    # ------------------------------------------------------------------ #
    def _apply(self):
        active = [v for v in self._mapping.values() if v != EXCLUDED_MARKER]
        if not active:
            messagebox.showerror("Ошибка",
                                 "Все материалы исключены. Должен остаться хотя бы "
                                 "один материал в статистике.", parent=self)
            return
        self.result_mapping = dict(self._mapping)
        self._close()

    def _cancel(self):
        self.result_mapping = None
        self._close()

    def _close(self):
        global _LAST_FULLSCREEN
        _LAST_FULLSCREEN = self._fs
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()


def open_category_editor(master, materials: list[str],
                         current_mapping: dict[str, str] | None = None
                         ) -> dict[str, str] | None:
    """Открыть редактор категорий. Возвращает mapping или None (отмена)."""
    dlg = CategoryEditorDialog(master, materials, current_mapping)
    dlg.wait_window()
    return dlg.result_mapping