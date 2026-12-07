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
pdf_report.py — PDF-отчёт для руководителя (SIRSTAT). A4, альбомная, 8 страниц.

v10 — исправления вёрстки и семантики:
  • перенос текста считается из геометрии (_chars_for_width), а не «на глаз»;
  • круговая диаграмма: линии-выноски убраны, вместо них цветовой ключ-таблица;
  • стр. 5 «Резистентность» рисует R% (а не S%);
  • стр. 7: одна составная полоса S/I/R на клинику, n вынесен за полосу;
  • у всех горизонтальных полос есть фоновая «дорожка» — значение 0 видно.

v11 — изменения по итогам предварительной презентации:
  1. Заборы: учитываются 1-й…5-й поштучно, пробы 6+ исключены ядром при загрузке.
     PDF дополнительно защищается от них сам и показывает факт исключения
     в «Сводке», «Качестве исходных данных» и на странице «Методика».
  2. Категории материалов могут быть заданы пользователем. Карта читается из
     data.attrs['custom_categories'] (или из параметра custom_mapping),
     материалы с меткой EXCLUDED_MARKER не участвуют в расчётах.
  3. Страница «Методика» получила два новых блока («Заборы материала» и
     «Категории материалов»); вёрстка страницы стала адаптивной по числу блоков.
"""
from __future__ import annotations

import math
import os
import textwrap
import warnings

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import FancyBboxPatch, Rectangle

warnings.filterwarnings('ignore')

try:
    from app_core import (categorize_material, DEFAULT_CLINIC_LABEL,
                          parse_min_significant, DEFAULT_MIN_SIGNIFICANT,
                          CLSI_MIN_N, DEDUP_MODES)
except Exception:                                        # pragma: no cover
    DEFAULT_CLINIC_LABEL = 'Общая выборка'
    DEFAULT_MIN_SIGNIFICANT = 0
    CLSI_MIN_N = 30
    DEDUP_MODES = {}

    def parse_min_significant(v, default=0):
        try:
            return max(0, int(float(str(v).strip())))
        except Exception:
            return default

    def categorize_material(m, custom_mapping=None):
        s = str(m).lower()
        if any(k in s for k in ('ликвор', 'спинномозг', 'цереброспин')):
            return 'жидкость цереброспинальная', 'церебр'
        if 'моч' in s or 'уретр' in s:
            return 'моча', 'моча'
        if 'кров' in s:
            return 'кровь', 'катетер и кровь'
        if 'катетер' in s:
            return 'катетер', 'катетер и кровь'
        if any(k in s for k in ('мокрот', 'бронх', 'аспират', 'трахе', 'дыхатель')):
            return 'мокрота и т.д.', 'мокрота'
        if any(k in s for k in ('плевр', 'перитон', 'желч', 'пунктат')):
            return 'стерильные жидкости', 'стерильные'
        if 'кал' in s or 'стул' in s:
            return 'ЖКТ', 'ЖКТ'
        if any(k in s for k in ('ран', 'гной', 'абсцесс', 'отделяемое')):
            return 'РАНЫ', 'раны'
        return 'другие', 'другие'

# --- новые константы ядра v11: мягкий импорт ---------------------------------
try:
    from app_core import MAX_DRAW_INCLUDED, EXCLUDED_MARKER
except ImportError:                                      # pragma: no cover
    MAX_DRAW_INCLUDED = 5
    EXCLUDED_MARKER = '__EXCLUDED__'


# ---------------------------------------------------------------------------
# Оформление
# ---------------------------------------------------------------------------
DPI = 150
PAGE_W, PAGE_H = 11.69, 8.27

PRIMARY   = "#1F4E79"
ACCENT    = "#2CC98F"
ACCENT_DK = "#1a7a5a"
DANGER    = "#E35D4A"
WARNING   = "#F59E0B"
MUTED     = "#6B7280"
INK       = "#1F2937"
HAIRLINE  = "#E5E7EB"
TRACK     = "#F1F3F6"

TINT = {PRIMARY: "#EAF1F8", ACCENT_DK: "#E6F6EF",
        WARNING: "#FEF4E2", DANGER: "#FDECEA", MUTED: "#F3F4F6"}

CAT_PALETTE = ["#3B82F6", "#10B981", "#F59E0B", "#EF4444", "#8B5CF6",
               "#EC4899", "#06B6D4", "#84CC16", "#F97316", "#6366F1",
               "#14B8A6", "#A855F7"]

FONT_FAMILY = "DejaVu Sans"
LEFT_EDGE, RIGHT_EDGE = 0.035, 0.965
CYR_WIDTH = 0.62          # средняя ширина кириллического знака / fontsize


def _setup_fonts():
    plt.rcParams['font.family'] = FONT_FAMILY
    plt.rcParams['axes.unicode_minus'] = False
    plt.rcParams['figure.autolayout'] = False


# ---------------------------------------------------------------------------
# Геометрия текста — основа всех переносов
# ---------------------------------------------------------------------------
def _chars_for_width(frac_width, fontsize, factor=CYR_WIDTH):
    """Сколько знаков влезает в долю ширины страницы при данном кегле."""
    pts = max(frac_width, 0.01) * PAGE_W * 72.0
    return max(8, int(pts / (fontsize * factor)))


def _wrap_label(text, width):
    s = str(text).strip()
    if len(s) <= width:
        return s
    return textwrap.fill(s, width=width, break_long_words=True,
                         break_on_hyphens=True, replace_whitespace=True)


def _wrap_frac(text, frac_width, fontsize):
    return _wrap_label(text, _chars_for_width(frac_width, fontsize))


def _text_width_frac(n_chars, fontsize):
    return n_chars * fontsize * CYR_WIDTH / (72.0 * PAGE_W)


def _label_left(labels, fontsize, wrap, minimum=0.16, maximum=0.52):
    longest = 0
    for lbl in labels:
        for line in _wrap_label(lbl, wrap).split('\n'):
            longest = max(longest, len(line))
    need = LEFT_EDGE + _text_width_frac(longest, fontsize) + 0.018
    return max(minimum, min(need, maximum))


def _records(df):
    """Строки как словари: 'S%' недоступен как атрибут namedtuple."""
    if df is None or len(df) == 0:
        return []
    return df.to_dict('records')


def _pct(num, den):
    return round(num / den * 100, 1) if den else 0.0


def _bool(s):
    """Булева маска без NA."""
    return s.fillna(False).astype(bool)


def _clean_axes(ax, grid_axis='x'):
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color(HAIRLINE)
    ax.spines['bottom'].set_color(HAIRLINE)
    ax.tick_params(colors=MUTED, length=3)
    if grid_axis:
        ax.grid(axis=grid_axis, color=HAIRLINE, linestyle='-', linewidth=0.7)
        ax.set_axisbelow(True)


def _new_figure():
    fig = plt.figure(figsize=(PAGE_W, PAGE_H), dpi=DPI)
    fig.patch.set_facecolor('white')
    return fig


def _page_shell(fig, title, subtitle):
    fig.patches.append(Rectangle((0, 0.965), 1.0, 0.035,
                                 transform=fig.transFigure,
                                 facecolor=ACCENT, edgecolor='none', zorder=6))
    fig.text(0.045, 0.915, title, fontsize=17, fontweight='bold',
             color=PRIMARY, va='center')
    fig.text(0.045, 0.884, _wrap_frac(subtitle, 0.92, 9), fontsize=9,
             color=MUTED, va='center', linespacing=1.3)
    fig.patches.append(Rectangle((0.045, 0.862), 0.92, 0.0012,
                                 transform=fig.transFigure,
                                 facecolor=HAIRLINE, edgecolor='none'))


def _page_footer(fig, n, total, period):
    fig.patches.append(Rectangle((0.045, 0.062), 0.92, 0.0012,
                                 transform=fig.transFigure,
                                 facecolor=HAIRLINE, edgecolor='none'))
    fig.text(0.045, 0.035, "SIRSTAT · аналитический отчёт",
             fontsize=7.5, color=MUTED, va='center')
    fig.text(0.5, 0.035, _wrap_frac(period, 0.40, 7.5), fontsize=7.5,
             color=MUTED, ha='center', va='center')
    fig.text(0.955, 0.035, f"Стр. {n} из {total}",
             fontsize=7.5, color=MUTED, ha='right', va='center')


def _track(ax, y, vmax, height):
    """Фоновая дорожка: значение 0 остаётся видимым как пустая строка шкалы."""
    ax.barh(y, vmax, height=height, color=TRACK, edgecolor='none', zorder=1)


def _bar_value(ax, y, v, label, vmax, inside_from=0.30, fontsize=8):
    if vmax > 0 and v >= vmax * inside_from:
        ax.text(v - vmax * 0.015, y, label, ha='right', va='center',
                fontsize=fontsize, color='white', fontweight='bold', zorder=6)
    else:
        ax.text(v + vmax * 0.015, y, label, ha='left', va='center',
                fontsize=fontsize, color=INK, zorder=6)


def _empty_note(ax, text):
    ax.text(0.5, 0.5, _wrap_frac(text, 0.45, 11), ha='center', va='center',
            fontsize=11, color=MUTED, transform=ax.transAxes, linespacing=1.4)
    ax.axis('off')


def _s_heat(v):
    if v >= 80: return "#10B981"
    if v >= 60: return "#34D399"
    if v >= 40: return "#FCD34D"
    if v >= 20: return "#FB923C"
    return "#EF4444"


def _r_heat(v):
    if v >= 60: return "#DC2626"
    if v >= 40: return "#EF4444"
    if v >= 20: return "#F87171"
    if v > 0:   return "#FCA5A5"
    return "#D1FAE5"


# ---------------------------------------------------------------------------
# Нормализованный RSI
# ---------------------------------------------------------------------------
def _rsi_columns(df, antibiotics):
    return [(ab, f'RSI::{ab}') for ab in antibiotics
            if f'RSI::{ab}' in df.columns]


def _sir(frame, rsi_cols):
    s = i = r = 0
    for ab, col in rsi_cols:
        vc = frame[col].value_counts()
        s += int(vc.get('S', 0))
        i += int(vc.get('I', 0))
        r += int(vc.get('R', 0))
    return s, i, r


def _sir_row(s, i, r):
    n = s + i + r
    return {'S': s, 'I': i, 'R': r, 'n': n,
            'S%': _pct(s, n), 'I%': _pct(i, n), 'R%': _pct(r, n)}


# ---------------------------------------------------------------------------
# Пользовательские категории и отсечение заборов 6+
# ---------------------------------------------------------------------------
def _custom_map(df, custom_mapping=None):
    """Карта категорий: явный параметр или attrs датафрейма."""
    if custom_mapping is not None:
        return custom_mapping
    return (getattr(df, 'attrs', None) or {}).get('custom_categories')


def _categorize(material, custom_mapping=None):
    """categorize_material с картой, если ядро её поддерживает."""
    if custom_mapping:
        try:
            return categorize_material(material, custom_mapping)
        except TypeError:
            pass
    return categorize_material(material)


def _included_frame(df):
    """Защита: без заборов 6+ и без материалов, исключённых пользователем."""
    out = df
    if 'draw_excluded' in out.columns:
        out = out[~_bool(out['draw_excluded'])]
    elif 'draw_no' in out.columns:
        out = out[pd.to_numeric(out['draw_no'], errors='coerce')
                  .fillna(1) <= MAX_DRAW_INCLUDED]
    if 'category' in out.columns:
        out = out[~out['category'].astype(str).eq(EXCLUDED_MARKER)]
    return out


# ---------------------------------------------------------------------------
# Агрегация
# ---------------------------------------------------------------------------
def _empty_report(report, message):
    report.update(
        period='нет данных', neg_samples=0,
        kpi={'Пациентов': 0, 'Проб всего': 0, 'Проб с ростом': 0,
             '% положительных': 0.0, 'Изолятов': 0,
             'Изолятов (дедуп.)': 0, 'С АБЧ': 0, '% с АБЧ': 0.0},
        categories=pd.Series(dtype='int64'),
        top_materials=pd.Series(dtype='int64'),
        top_organisms=pd.DataFrame(), ab_worst=pd.DataFrame(),
        ab_best=pd.DataFrame(), ab_all=pd.DataFrame(),
        org_worst=pd.DataFrame(), monthly=pd.DataFrame(),
        clinics=pd.DataFrame(), org_eff_min=max(report.get('min_n', 0), 1),
        quality={})
    report.setdefault('draws', {'max': MAX_DRAW_INCLUDED,
                                'excluded_samples': 0, 'excluded_rows': 0})
    report.setdefault('materials_custom', False)
    report.setdefault('excluded_materials', [])
    report['bullets'] = [('info', message)]
    report['overall'] = message
    return report


def _compute_report_data(data, antibiotics, ab_indices, min_n=0,
                         custom_mapping=None):
    report = {'min_n': int(min_n)}
    attrs = getattr(data, 'attrs', {}) or {}
    report['meta'] = attrs.get('meta', {})
    meta = report['meta']

    cmap = _custom_map(data, custom_mapping)
    report['draws'] = {
        'max': MAX_DRAW_INCLUDED,
        'excluded_samples': int(meta.get('excluded_draw_samples', 0) or 0),
        'excluded_rows': int(meta.get('excluded_draw_rows', 0) or 0),
    }
    report['materials_custom'] = bool(meta.get('custom_categories') or cmap)
    report['excluded_materials'] = [str(m) for m in
                                    (meta.get('excluded_materials') or [])]

    if data is None or len(data) == 0:
        return _empty_report(report, 'Отчёт не может быть сформирован: нет записей.')

    df = data.copy()
    df.attrs = dict(attrs)
    if 'category' not in df.columns:
        df['category'] = df['material_raw'].map(lambda x: _categorize(x, cmap)[0])

    # заборы 6+ и исключённые материалы не участвуют ни в одном агрегате
    df = _included_frame(df)
    if df.empty:
        return _empty_report(
            report,
            'После исключения заборов '
            f'{MAX_DRAW_INCLUDED + 1}+ и отмеченных материалов данных не осталось.')

    pos_all = df[_bool(df['is_positive'])]
    keep = _bool(pos_all['dedup_keep']) if 'dedup_keep' in pos_all.columns \
        else pd.Series(True, index=pos_all.index)
    pos = pos_all[keep]

    rsi_cols = _rsi_columns(df, antibiotics)
    dates = df['date'].dropna()
    report['period'] = (f"{dates.min():%d.%m.%Y} — {dates.max():%d.%m.%Y}"
                        if len(dates) else 'период не определён')

    has_sid = 'sample_id' in df.columns
    n_samples = int(df['sample_id'].nunique()) if has_sid else len(df)
    pos_samples = int(pos_all['sample_id'].nunique()) if has_sid else len(pos_all)
    if 'record_type' in df.columns:
        neg = df[df['record_type'].eq('no_growth')]
        neg_samples = int(neg['sample_id'].nunique()) if has_sid else len(neg)
    else:
        neg_samples = max(n_samples - pos_samples, 0)
    ast_n = int(df['diagnostic'].sum()) if 'diagnostic' in df.columns else 0

    report['neg_samples'] = neg_samples
    report['kpi'] = {
        'Пациентов': int(df['patient_id'].nunique()),
        'Проб всего': n_samples,
        'Проб с ростом': pos_samples,
        '% положительных': _pct(pos_samples, n_samples),
        'Изолятов': len(pos_all),
        'Изолятов (дедуп.)': len(pos),
        'С АБЧ': ast_n,
        '% с АБЧ': _pct(ast_n, len(pos_all)),
    }

    report['categories'] = pos['category'].value_counts()
    report['top_materials'] = pos['material_raw'].value_counts().head(10)

    rows = []
    total_iso = len(pos)
    for org, g in pos.groupby('organism'):
        s, i, r = _sir(g, rsi_cols)
        rows.append({'organism': str(org), 'count': len(g),
                     'share': _pct(len(g), total_iso), **_sir_row(s, i, r)})
    org_df = pd.DataFrame(rows)
    report['top_organisms'] = (org_df.sort_values('count', ascending=False).head(15)
                               if not org_df.empty else pd.DataFrame())

    # ранжирование «худших» — только по значимым строкам, минимум 1 определение
    eff = max(int(min_n), 1)
    sig_org = org_df[org_df['n'] >= eff] if not org_df.empty else org_df
    report['org_worst'] = (sig_org.sort_values(['R%', 'n'], ascending=[False, False]).head(10)
                           if not sig_org.empty else pd.DataFrame())
    report['org_eff_min'] = eff

    rows = []
    for ab, col in rsi_cols:
        s, i, r = _sir(pos, [(ab, col)])
        if s + i + r == 0:
            continue
        rows.append({'antibiotic': ab, **_sir_row(s, i, r)})
    ab_df = pd.DataFrame(rows)
    ab_sig = ab_df[ab_df['n'] >= eff] if not ab_df.empty else ab_df
    report['ab_worst'] = ab_sig.sort_values(['S%', 'n'], ascending=[True, False]).head(10) \
        if not ab_sig.empty else pd.DataFrame()
    report['ab_best'] = ab_sig.sort_values(['S%', 'n'], ascending=[False, False]).head(10) \
        if not ab_sig.empty else pd.DataFrame()
    report['ab_all'] = ab_df

    monthly = pd.DataFrame()
    if 'date' in df.columns and len(dates):
        tmp = df.copy()
        tmp['_ym'] = tmp['date'].dt.to_period('M')
        all_m = tmp.groupby('_ym')['sample_id'].nunique() if has_sid \
            else tmp.groupby('_ym').size()
        p = tmp[_bool(tmp['is_positive'])].copy()
        p_ast = p[_bool(p['dedup_keep'])] if 'dedup_keep' in p.columns else p
        rows = []
        for ym, g in p.groupby('_ym'):
            ga = p_ast[p_ast['_ym'] == ym]
            s, i, r = _sir(ga, rsi_cols)
            tot = int(all_m.get(ym, 0))
            grow = int(g['sample_id'].nunique()) if has_sid else len(g)
            rows.append({'ym_str': str(ym), 'isolates': len(g),
                         'pos%': _pct(grow, tot), **_sir_row(s, i, r)})
        monthly = pd.DataFrame(rows).sort_values('ym_str').tail(14)
    report['monthly'] = monthly

    clinics = pd.DataFrame()
    if 'clinic' in df.columns:
        rows = []
        for cl in [c for c in df['clinic'].dropna().astype(str).str.strip().unique()
                   if c and c != DEFAULT_CLINIC_LABEL]:
            sub = pos[pos['clinic'].astype(str).str.strip() == cl]
            if sub.empty:
                continue
            s, i, r = _sir(sub, rsi_cols)
            rows.append({'clinic': cl, 'isolates': len(sub), **_sir_row(s, i, r)})
        cdf = pd.DataFrame(rows)
        if not cdf.empty:
            cdf = cdf[cdf['n'] >= eff]
            clinics = cdf.sort_values('R%', ascending=False).head(10)
    report['clinics'] = clinics

    untested, issues = attrs.get('untested'), attrs.get('issues')
    report['quality'] = {
        'Препаратов без определений': 0 if untested is None else len(untested),
        'Записей в «Исключено»': 0 if issues is None else len(issues),
        'Проб без роста': neg_samples,
        'Токсин-тестов': int(df['record_type'].isin(['toxin_pos', 'toxin_neg']).sum())
        if 'record_type' in df.columns else 0,
        'Дедупликация': DEDUP_MODES.get(meta.get('dedup_mode', ''), 'по настройке загрузки'),
        'Заборы учитываются': f'1–{MAX_DRAW_INCLUDED} поштучно',
        'Исключено проб (забор 6+)': report['draws']['excluded_samples'],
        'Распределение материалов':
            'пользовательское' if report['materials_custom'] else 'по умолчанию',
        'Материалов исключено пользователем': len(report['excluded_materials']),
        'Титр в исходнике': 'есть' if meta.get('titre_available') else 'нет',
    }

    report['bullets'] = _build_bullets(report)
    report['overall'] = _build_overall(report)
    return report


# ---------------------------------------------------------------------------
# Выводы
# ---------------------------------------------------------------------------
def _build_bullets(report):
    out = []
    k, mn = report['kpi'], report['min_n']
    out.append(('info',
                f"{k['Проб всего']} проб от {k['Пациентов']} пациентов; "
                f"рост в {k['Проб с ростом']} пробах ({k['% положительных']}%), "
                f"без роста — {report.get('neg_samples', 0)}."))
    out.append(('info',
                f"Выделено {k['Изолятов']} изолятов, после дедупликации — "
                f"{k['Изолятов (дедуп.)']}; АБЧ есть у {k['С АБЧ']} "
                f"({k['% с АБЧ']}%)."))

    draws = report.get('draws', {})
    if draws.get('excluded_samples'):
        out.append(('info',
                    f"Учитываются заборы 1–{draws.get('max', MAX_DRAW_INCLUDED)}; "
                    f"проб с номером {MAX_DRAW_INCLUDED + 1}+ исключено: "
                    f"{draws['excluded_samples']}."))
    if report.get('materials_custom'):
        n_excl = len(report.get('excluded_materials') or [])
        out.append(('info',
                    'Категории материалов заданы пользователем'
                    + (f'; исключено материалов: {n_excl}.' if n_excl else '.')))

    ab_all = report.get('ab_all', pd.DataFrame())
    if not ab_all.empty:
        hi_r = ab_all[(ab_all['R%'] >= 50) & (ab_all['n'] >= max(mn, 1))]
        if not hi_r.empty:
            names = ', '.join(f"{r['antibiotic']} ({r['R%']}%)"
                              for r in _records(hi_r.sort_values('R%', ascending=False).head(3)))
            out.append(('bad', f"Резистентность выше 50%: {names}."))

    ow = report['org_worst']
    if not ow.empty:
        names = ', '.join(f"{r['organism']} (R={r['R%']}%, n={int(r['n'])})"
                          for r in _records(ow.head(2)))
        out.append(('warn', f"Наиболее устойчивые возбудители: {names}."))

    if not report['ab_worst'].empty:
        r = _records(report['ab_worst'])[0]
        out.append(('warn', f"Слабый препарат: {r['antibiotic']} — "
                            f"S={r['S%']}%, R={r['R%']}% (n={int(r['n'])})."))
    if not report['ab_best'].empty:
        r = _records(report['ab_best'])[0]
        out.append(('ok', f"Надёжный препарат: {r['antibiotic']} — "
                          f"S={r['S%']}% (n={int(r['n'])})."))

    cl = report['clinics']
    if not cl.empty and len(cl) >= 2:
        recs = _records(cl)
        w, b = recs[0], recs[-1]
        out.append(('warn',
                    f"Разброс клиник по R%: {w['clinic']} R={w['R%']}% против "
                    f"{b['clinic']} R={b['R%']}% "
                    f"(разница {round(w['R%'] - b['R%'], 1)} п.п.)."))

    q = report['quality']
    if q.get('Препаратов без определений'):
        out.append(('info',
                    f"{q['Препаратов без определений']} препаратов без определений — "
                    f"лист «Не тестировались»."))

    m = report['monthly']
    if not m.empty:
        low = int((m['n'] < max(mn, CLSI_MIN_N)).sum())
        if low:
            out.append(('warn',
                        f"{low} мес. с числом определений ниже "
                        f"{max(mn, CLSI_MIN_N)} — проценты нестабильны (CLSI M39)."))
    return out


def _build_overall(report):
    k = report['kpi']
    parts = [f"За период {report['period']} обработано {k['Проб всего']} проб "
             f"от {k['Пациентов']} пациентов; выделено {k['Изолятов']} изолятов."]
    ab_all = report.get('ab_all', pd.DataFrame())
    if not ab_all.empty:
        tot = ab_all[['S', 'I', 'R']].sum()
        n = int(tot.sum())
        if n:
            parts.append(f"Суммарно по всем препаратам: S={_pct(int(tot['S']), n)}%, "
                         f"I={_pct(int(tot['I']), n)}%, R={_pct(int(tot['R']), n)}% "
                         f"(n={n}).")
    cl = report['clinics']
    if not cl.empty and len(cl) >= 2:
        parts.append("Клиники различаются по устойчивости — см. стр. 7.")
    parts.append(f"Проценты от n = S+I+R; порог n ≥ {report['min_n']}; "
                 f"учитываются заборы 1–{MAX_DRAW_INCLUDED}. "
                 f"Интерпретация S/I/R выполнена лабораторной системой (LIS).")
    return ' '.join(parts)


# ---------------------------------------------------------------------------
# СТРАНИЦА 1 — СВОДКА
# ---------------------------------------------------------------------------
def _kpi_card(fig, x, y, w, h, label, value, color, note=None):
    ax = fig.add_axes([x, y, w, h])
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis('off')
    ax.add_patch(FancyBboxPatch((0.03, 0.05), 0.94, 0.90,
                                boxstyle="round,pad=0.006,rounding_size=0.05",
                                facecolor=TINT.get(color, "#F3F4F6"),
                                edgecolor=color, linewidth=1.1,
                                transform=ax.transAxes))
    ax.add_patch(Rectangle((0.03, 0.05), 0.022, 0.90, facecolor=color,
                           edgecolor='none', transform=ax.transAxes))
    ax.text(0.10, 0.74, _wrap_frac(label, w * 0.84, 8.5), fontsize=8.5,
            color=MUTED, va='center', transform=ax.transAxes, linespacing=1.2)
    ax.text(0.10, 0.40, str(value), fontsize=19, fontweight='bold',
            color=color, va='center', transform=ax.transAxes)
    if note:
        ax.text(0.10, 0.14, _wrap_frac(note, w * 0.84, 7.5), fontsize=7.5,
                color=MUTED, va='center', transform=ax.transAxes)


def _page_summary(fig, report):
    _page_shell(fig, 'Сводка ключевых показателей',
                f"Период анализа: {report['period']} · "
                f"знаменатель n = S+I+R · порог n ≥ {report['min_n']} · "
                f"заборы 1–{MAX_DRAW_INCLUDED} "
                f"({MAX_DRAW_INCLUDED + 1}+ исключены)")
    k = report['kpi']
    cards = [
        ('Пациентов', k['Пациентов'], PRIMARY, 'уникальных историй болезни'),
        ('Проб всего', k['Проб всего'], PRIMARY, f"без роста: {report.get('neg_samples', 0)}"),
        ('Проб с ростом', k['Проб с ростом'], ACCENT_DK, 'выделен микроорганизм'),
        ('% положительных', f"{k['% положительных']}%", WARNING, 'от всех проб'),
        ('Изолятов', k['Изолятов'], PRIMARY, f"после дедуп.: {k['Изолятов (дедуп.)']}"),
        ('% с антибиотикограммой', f"{k['% с АБЧ']}%", DANGER, f"изолятов с АБЧ: {k['С АБЧ']}"),
    ]
    cw, ch, gx, gy = 0.196, 0.145, 0.014, 0.022
    for i, (lbl, val, col, note) in enumerate(cards):
        _kpi_card(fig, 0.045 + (i % 3) * (cw + gx),
                  0.655 - (i // 3) * (ch + gy), cw, ch, lbl, val, col, note)

    # правый блок
    bx, bw = 0.695, RIGHT_EDGE - 0.712
    fig.text(bx, 0.815, 'Что важно', fontsize=12, fontweight='bold', color=PRIMARY)
    fig.patches.append(Rectangle((bx, 0.806), 0.27, 0.0022,
                                 transform=fig.transFigure,
                                 facecolor=ACCENT, edgecolor='none'))
    colors = {'ok': ACCENT_DK, 'warn': WARNING, 'bad': DANGER, 'info': PRIMARY}
    y = 0.775
    for kind, text in report['bullets'][:7]:
        wrapped = _wrap_frac(text, bw, 8.2)
        fig.text(bx, y, '●', fontsize=8, color=colors[kind], va='top')
        fig.text(0.712, y, wrapped, fontsize=8.2, color=INK,
                 va='top', linespacing=1.35)
        y -= 0.028 + 0.019 * wrapped.count('\n')
        if y < 0.315:
            break

    # лента «Общий вывод» — ширина переноса считается от геометрии
    band_x, band_w = 0.045, 0.92
    ax = fig.add_axes([band_x, 0.115, band_w, 0.175])
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis('off')
    ax.add_patch(FancyBboxPatch((0.012, 0.06), 0.976, 0.88,
                                boxstyle="round,pad=0.004,rounding_size=0.02",
                                facecolor=TINT[PRIMARY], edgecolor=PRIMARY,
                                linewidth=1.0, transform=ax.transAxes))
    pad = 0.030
    ax.text(pad, 0.80, 'ОБЩИЙ ВЫВОД', fontsize=9, fontweight='bold',
            color=PRIMARY, va='center', transform=ax.transAxes)
    ax.text(pad, 0.42,
            _wrap_frac(report['overall'], band_w * (1 - 2 * pad), 9.2),
            fontsize=9.2, color=INK, va='center', linespacing=1.45,
            transform=ax.transAxes)


# ---------------------------------------------------------------------------
# СТРАНИЦА 2 — СТРУКТУРА ПОСЕВОВ (без линий-выносок)
# ---------------------------------------------------------------------------
def _donut_with_key(fig, donut_rect, key_rect, series, palette,
                    min_inside_pct=7.0):
    """Кольцевая диаграмма + цветовой ключ-таблица.

    Линии-выноски не рисуются вовсе: у узких секторов они пересекались.
    Доли и количества вынесены в таблицу справа — ничего не теряется.
    """
    values = [int(v) for v in series.values]
    labels = [str(i) for i in series.index]
    total = sum(values) or 1

    ax = fig.add_axes(donut_rect)
    ax.axis('off')
    wedges, _ = ax.pie(values, colors=palette[:len(values)], startangle=110,
                       wedgeprops=dict(width=0.40, edgecolor='white', linewidth=1.4))
    for w, v in zip(wedges, values):
        p = v / total * 100
        if p >= min_inside_pct:
            ang = math.radians((w.theta1 + w.theta2) / 2.0)
            ax.text(0.80 * math.cos(ang), 0.80 * math.sin(ang), f"{p:.0f}%",
                    ha='center', va='center', fontsize=8.5,
                    color='white', fontweight='bold')
    ax.text(0, 0, f"{total}\nизолятов", ha='center', va='center',
            fontsize=9.5, fontweight='bold', color=PRIMARY, linespacing=1.3)
    ax.set_xlim(-1.12, 1.12); ax.set_ylim(-1.12, 1.12)
    ax.set_aspect('equal')

    kx = fig.add_axes(key_rect)
    kx.axis('off'); kx.set_xlim(0, 1); kx.set_ylim(0, 1)
    n = max(len(values), 1)
    row_h = 1.0 / n
    name_w = key_rect[2] * 0.60
    wrap = _chars_for_width(name_w, 8.2)
    for i, (lbl, v) in enumerate(zip(labels, values)):
        yc = 1.0 - (i + 0.5) * row_h
        kx.add_patch(Rectangle((0.0, yc - row_h * 0.26), 0.026, row_h * 0.52,
                               facecolor=palette[i % len(palette)],
                               edgecolor='none', transform=kx.transAxes))
        kx.text(0.042, yc, _wrap_label(lbl, wrap), fontsize=8.2, color=INK,
                va='center', linespacing=1.2, transform=kx.transAxes)
        kx.text(0.80, yc, str(v), fontsize=8.8, color=INK, ha='right',
                va='center', fontweight='bold', transform=kx.transAxes)
        kx.text(1.0, yc, f"{v / total * 100:.1f}%", fontsize=8.8, color=MUTED,
                ha='right', va='center', transform=kx.transAxes)


def _page_materials(fig, report):
    src = ('категории заданы пользователем' if report.get('materials_custom')
           else 'категории по умолчанию')
    _page_shell(fig, 'Структура посевов',
                f'Категории биоматериала ({src}): доля внутри широких секторов, '
                f'точные значения — в таблице справа · ниже — топ-10 локализаций')
    cats = report['categories']
    fig.text(0.035, 0.828, 'КАТЕГОРИИ МАТЕРИАЛА', fontsize=8.6,
             fontweight='bold', color=PRIMARY)
    fig.text(0.30 + 0.665 * 0.80, 0.828, 'изолятов', fontsize=8,
             color=MUTED, ha='right')
    fig.text(0.965, 0.828, 'доля', fontsize=8, color=MUTED, ha='right')

    if not cats.empty:
        plot = pd.concat([cats.head(7),
                          pd.Series({'прочие категории': int(cats.iloc[7:].sum())})]) \
            if len(cats) > 8 else cats
        _donut_with_key(fig, [0.035, 0.465, 0.25, 0.345],
                        [0.300, 0.465, 0.665, 0.345], plot, CAT_PALETTE)
    else:
        ax = fig.add_axes([0.035, 0.465, 0.93, 0.345])
        _empty_note(ax, 'Нет данных о категориях материала')

    mats = report['top_materials']
    fs = 8.2
    wrap = _chars_for_width(0.30 - LEFT_EDGE - 0.018, fs)
    ax2 = fig.add_axes([0.30, 0.105, RIGHT_EDGE - 0.30, 0.30])
    if not mats.empty:
        y = np.arange(len(mats))
        vmax = float(mats.max()) * 1.20
        _track(ax2, y, vmax, 0.66)
        ax2.barh(y, mats.values, color=CAT_PALETTE[0], height=0.66,
                 alpha=0.95, edgecolor='white', linewidth=0.7, zorder=3)
        ax2.set_yticks(y)
        ax2.set_yticklabels([_wrap_label(m, wrap) for m in mats.index],
                            fontsize=fs, linespacing=1.2)
        ax2.invert_yaxis()
        ax2.set_xlim(0, vmax)
        for yy, v in zip(y, mats.values):
            _bar_value(ax2, yy, float(v), str(int(v)), vmax,
                       inside_from=0.55, fontsize=8.2)
        _clean_axes(ax2, grid_axis='x')
        ax2.set_xlabel('Число выделений', fontsize=9, color=MUTED, labelpad=6)
    else:
        _empty_note(ax2, 'Нет данных о локализациях')
    ax2.set_title('Топ-10 локализаций', fontsize=11, fontweight='bold',
                  color=PRIMARY, pad=10, loc='left')


# ---------------------------------------------------------------------------
# СТРАНИЦА 3 — МИКРООРГАНИЗМЫ
# ---------------------------------------------------------------------------
def _page_organisms(fig, report):
    _page_shell(fig, 'Выделенные микроорганизмы',
                'Топ-15 по частоте · рядом: доля от всех изолятов и '
                'n — число определённых ответов S/I/R по всем препаратам')
    recs = _records(report['top_organisms'])
    wrap, fs = 40, 9.0
    left = _label_left([r['organism'] for r in recs] or [''], fs, wrap, minimum=0.26)
    ax = fig.add_axes([left, 0.13, RIGHT_EDGE - left - 0.02, 0.68])
    if not recs:
        _empty_note(ax, 'Нет выделенных микроорганизмов')
        return
    y = np.arange(len(recs))
    vals = np.array([r['count'] for r in recs], dtype=float)
    vmax = float(vals.max()) * 1.34
    _track(ax, y, vmax, 0.66)
    ax.barh(y, vals, color=[CAT_PALETTE[i % len(CAT_PALETTE)]
                            for i in range(len(recs))],
            height=0.66, alpha=0.95, edgecolor='white', linewidth=0.7, zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels([_wrap_label(r['organism'], wrap) for r in recs],
                       fontsize=fs, linespacing=1.25)
    ax.invert_yaxis()
    ax.set_xlim(0, vmax)
    for yy, r in zip(y, recs):
        _bar_value(ax, yy, float(r['count']),
                   f"{int(r['count'])} ({r['share']}%) · n={int(r['n'])}",
                   vmax, inside_from=0.62, fontsize=8.4)
    _clean_axes(ax, grid_axis='x')
    ax.set_xlabel('Число изолятов (после дедупликации)', fontsize=9,
                  color=MUTED, labelpad=8)


# ---------------------------------------------------------------------------
# СТРАНИЦА 4 — АНТИБИОТИКИ
# ---------------------------------------------------------------------------
def _ab_panel(fig, rect, df, title, color, wrap=28, fs=8.2):
    recs = _records(df)
    left = _label_left([r['antibiotic'] for r in recs] or [''],
                       fs, wrap, minimum=rect[0], maximum=rect[0] + 0.175)
    ax = fig.add_axes([left, rect[1], rect[2] - (left - rect[0]), rect[3]])
    if not recs:
        _empty_note(ax, 'Нет препаратов, прошедших порог n')
        ax.set_title(title, fontsize=10.5, fontweight='bold', color=color, pad=12)
        return
    y = np.arange(len(recs))
    _track(ax, y, 100.0, 0.62)
    for yy, r in zip(y, recs):
        v = float(r['S%'])
        ax.barh(yy, v, color=_s_heat(v), height=0.62,
                edgecolor='white', linewidth=0.8, zorder=3)
        _bar_value(ax, yy, v, f"{v}%  n={int(r['n'])}", 100.0,
                   inside_from=0.34, fontsize=7.8)
    ax.set_yticks(y)
    ax.set_yticklabels([_wrap_label(r['antibiotic'], wrap) for r in recs],
                       fontsize=fs, linespacing=1.2)
    ax.invert_yaxis()
    ax.set_xlim(0, 100)
    ax.set_xticks([0, 25, 50, 75, 100])
    _clean_axes(ax, grid_axis='x')
    ax.set_xlabel('S%, доля чувствительных', fontsize=8.5, color=MUTED, labelpad=6)
    ax.set_title(title, fontsize=10.5, fontweight='bold', color=color, pad=12)


def _page_antibiotics(fig, report, min_n=0):
    _page_shell(fig, 'Антибиотикочувствительность',
                f'S% = S/(S+I+R)×100 · «НД» в знаменатель не входит · '
                f'порог значимости n ≥ {max(min_n, 1)} · серая дорожка — шкала 0–100%')
    _ab_panel(fig, [0.045, 0.14, 0.435, 0.66], report['ab_worst'],
              'Наименее эффективные (низкий S%)', DANGER)
    _ab_panel(fig, [0.525, 0.14, 0.440, 0.66], report['ab_best'],
              'Наиболее эффективные (высокий S%)', ACCENT_DK)


# ---------------------------------------------------------------------------
# СТРАНИЦА 5 — РЕЗИСТЕНТНОСТЬ (R%, а не S%)
# ---------------------------------------------------------------------------
def _page_org_resistance(fig, report, min_n=0):
    eff = report.get('org_eff_min', max(min_n, 1))
    _page_shell(fig, 'Резистентность микроорганизмов',
                f'Топ-10 наиболее устойчивых возбудителей · '
                f'R% = R/(S+I+R)×100 по всем испытанным препаратам · '
                f'порог n ≥ {eff}')
    recs = _records(report['org_worst'])
    wrap, fs = 42, 9.0
    left = _label_left([r['organism'] for r in recs] or [''], fs, wrap, minimum=0.26)
    ax = fig.add_axes([left, 0.13, RIGHT_EDGE - left - 0.02, 0.68])
    if not recs:
        _empty_note(ax, f'Нет возбудителей с числом определений ≥ {eff}')
        return
    y = np.arange(len(recs))
    _track(ax, y, 100.0, 0.62)
    for yy, r in zip(y, recs):
        v = float(r['R%'])                 # ← именно R%, страница о резистентности
        ax.barh(yy, v, color=_r_heat(v), height=0.62,
                edgecolor='white', linewidth=0.8, zorder=3)
        _bar_value(ax, yy, v,
                   f"R={v}%  S={r['S%']}%  n={int(r['n'])}", 100.0,
                   inside_from=0.45, fontsize=8.2)
    ax.set_yticks(y)
    ax.set_yticklabels([_wrap_label(r['organism'], wrap) for r in recs],
                       fontsize=fs, linespacing=1.25)
    ax.invert_yaxis()
    ax.set_xlim(0, 100)
    ax.set_xticks([0, 25, 50, 75, 100])
    _clean_axes(ax, grid_axis='x')
    ax.set_xlabel('R%, доля резистентных (чем длиннее полоса — тем хуже)',
                  fontsize=9, color=MUTED, labelpad=8)
    ax.axvline(50, color=DANGER, linestyle=(0, (4, 3)), linewidth=1.1, alpha=0.6)


# ---------------------------------------------------------------------------
# СТРАНИЦА 6 — ДИНАМИКА
# ---------------------------------------------------------------------------
def _page_trend(fig, report, min_n=0):
    limit = max(min_n, CLSI_MIN_N)
    _page_shell(fig, 'Динамика показателей',
                'Помесячно: доля проб с ростом и S% / I% / R% от определённых '
                f'ответов (S+I+R) · * — месяц с n < {limit}')
    m = report['monthly']
    ax = fig.add_axes([0.075, 0.155, 0.885, 0.645])
    if m is None or m.empty:
        _empty_note(ax, 'Недостаточно данных с датами для построения динамики')
        return
    x = np.arange(len(m))
    drawn = 0
    for col, color, style, label in (
            ('S%', ACCENT, 'o-', 'S% (чувствительные)'),
            ('I%', WARNING, 's-', 'I% (увеличенная экспозиция)'),
            ('R%', DANGER, '^-', 'R% (резистентные)'),
            ('pos%', MUTED, 'd--', 'Доля проб с ростом')):
        if col not in m.columns:
            continue
        vals = pd.to_numeric(m[col], errors='coerce').fillna(0).values
        ax.plot(x, vals, style, color=color, linewidth=2.2, markersize=5.5,
                label=label, zorder=5, alpha=0.95 if col != 'pos%' else 0.7)
        drawn += 1
    if not drawn:
        _empty_note(ax, 'В данных нет определённых ответов S/I/R по месяцам')
        return
    marks = [str(r['ym_str']) + ('*' if int(r.get('n', 0)) < limit else '')
             for r in _records(m)]
    ax.set_xticks(x)
    ax.set_xticklabels(marks, fontsize=8, rotation=45, ha='right')
    ax.set_ylim(0, 100)
    ax.set_yticks([0, 20, 40, 60, 80, 100])
    ax.legend(loc='upper left', fontsize=8.5, framealpha=0.95, ncol=2)
    _clean_axes(ax, grid_axis='both')
    ax.set_ylabel('%', fontsize=9, color=MUTED)
    ax.text(0.0, -0.16,
            _wrap_frac(f'* — число определений в месяце ниже {limit}: '
                       f'процент нестабилен (CLSI M39).', 0.885, 7.8),
            transform=ax.transAxes, fontsize=7.8, color=MUTED)


# ---------------------------------------------------------------------------
# СТРАНИЦА 7 — КЛИНИКИ (составная полоса S/I/R)
# ---------------------------------------------------------------------------
def _page_clinics(fig, report, min_n=0):
    eff = report.get('org_eff_min', max(min_n, 1))
    _page_shell(fig, 'Сравнение клиник',
                f'Состав изолятов по ответам S/I/R, % от n = S+I+R · '
                f'порог n ≥ {eff} · клиники упорядочены по убыванию R%')
    recs = _records(report['clinics'])
    wrap, fs = 24, 9.0
    left = _label_left([r['clinic'] for r in recs] or [''], fs, wrap,
                       minimum=0.14, maximum=0.34)
    ax = fig.add_axes([left, 0.42, RIGHT_EDGE - left - 0.02, 0.40])
    if len(recs) < 2:
        _empty_note(ax, 'Недостаточно клиник со значимыми данными для сравнения')
    else:
        y = np.arange(len(recs))
        h = 0.62                       # одна полоса на клинику — подписи влезают
        _track(ax, y, 100.0, h)
        lefts = np.zeros(len(recs))
        for col, color, lbl in (('S%', ACCENT_DK, 'S% — чувствительные'),
                                ('I%', WARNING, 'I% — увеличенная экспозиция'),
                                ('R%', DANGER, 'R% — резистентные')):
            vals = np.array([r[col] for r in recs], dtype=float)
            ax.barh(y, vals, h, left=lefts, color=color, alpha=0.95,
                    edgecolor='white', linewidth=0.8, label=lbl, zorder=3)
            for yy, v, lf in zip(y, vals, lefts):
                if v >= 11:            # подпись только если сегмент достаточно широк
                    ax.text(lf + v / 2, yy, f"{v:.0f}%", ha='center', va='center',
                            fontsize=8, color='white', fontweight='bold', zorder=6)
            lefts = lefts + vals
        for yy, r in zip(y, recs):
            ax.text(101.5, yy, f"n={int(r['n'])}", ha='left', va='center',
                    fontsize=8, color=MUTED, zorder=6)
        ax.set_yticks(y)
        ax.set_yticklabels([_wrap_label(r['clinic'], wrap) for r in recs],
                           fontsize=fs, linespacing=1.2)
        ax.invert_yaxis()
        ax.set_xlim(0, 118)
        ax.set_xticks([0, 25, 50, 75, 100])
        leg = ax.legend(loc='lower left', bbox_to_anchor=(0.0, 1.02),
                        fontsize=8.2, ncol=3, frameon=True,
                        framealpha=0.96, facecolor='white',
                        edgecolor=HAIRLINE, borderaxespad=0.0,
                        handlelength=1.5, handleheight=0.9,
                        columnspacing=1.8, labelspacing=0.4)
        leg.set_zorder(10)
        _clean_axes(ax, grid_axis='x')
        ax.set_xlabel('% от определённых ответов (S+I+R)', fontsize=9, color=MUTED)

    ax2 = fig.add_axes([0.045, 0.10, 0.92, 0.27])
    ax2.set_xlim(0, 1); ax2.set_ylim(0, 1); ax2.axis('off')
    ax2.add_patch(FancyBboxPatch((0.012, 0.06), 0.976, 0.88,
                                 boxstyle="round,pad=0.004,rounding_size=0.02",
                                 facecolor="#F9FAFB", edgecolor=HAIRLINE,
                                 linewidth=1.0, transform=ax2.transAxes))
    ax2.text(0.03, 0.84, 'КЛЮЧЕВЫЕ НАБЛЮДЕНИЯ', fontsize=9,
             fontweight='bold', color=PRIMARY, va='center',
             transform=ax2.transAxes)
    colors = {'ok': ACCENT_DK, 'warn': WARNING, 'bad': DANGER, 'info': PRIMARY}
    y = 0.66
    for kind, text in report['bullets'][:4]:
        ax2.text(0.03, y, '●', fontsize=8, color=colors[kind],
                 va='center', transform=ax2.transAxes)
        ax2.text(0.048, y, _wrap_frac(text, 0.92 * 0.93, 8.6), fontsize=8.6,
                 color=INK, va='center', linespacing=1.3,
                 transform=ax2.transAxes)
        y -= 0.17


# ---------------------------------------------------------------------------
# СТРАНИЦА 8 — МЕТОДИКА (адаптивная вёрстка по числу блоков)
# ---------------------------------------------------------------------------
def _page_methodology(fig, report):
    _page_shell(fig, 'Методика расчёта и ограничения',
                'Как читать цифры отчёта и что они не гарантируют')
    q = report['quality']
    draws = report.get('draws', {})
    excl_draws = int(draws.get('excluded_samples', 0) or 0)
    excl_mats = report.get('excluded_materials') or []
    custom = report.get('materials_custom')

    mat_text = ('Распределение: пользовательское — задано в редакторе категорий '
                'материалов на главном окне. ' if custom else
                'Распределение: по умолчанию — девять групп, порядок проверок '
                'задан в программе. ')
    mat_text += ('Таксономия материалов — инженерное решение, а не стандарт '
                 'EUCAST/CLSI. Материалы, помеченные как «не учитывать», '
                 'исключены из всех расчётов')
    mat_text += (f' ({len(excl_mats)} шт.: ' + ', '.join(excl_mats[:4])
                 + ('…' if len(excl_mats) > 4 else '') + ').'
                 if excl_mats else '.')

    titre_text = ('Титр (КОЕ) в исходнике есть.' if q.get('Титр в исходнике') == 'есть'
                  else 'Титр (КОЕ) в исходнике отсутствует, поэтому показатель '
                       '«в диагностическом титре» не рассчитывается — вместо него '
                       'используется «с антибиотикограммой».')

    blocks = [
        ('Знаменатель процентов', PRIMARY,
         'S% = S/(S+I+R)×100, I% и R% — аналогично. Ответы «НД» в знаменатель '
         'не входят: иначе препараты, которые почти не назначались, показывали бы '
         'искусственно низкую чувствительность. Полнота тестирования контролируется '
         'отдельно (колонки «Всего изолятов» и «Охват%» в Excel).'),
        ('Дедупликация изолятов', ACCENT_DK,
         f"Режим: {q.get('Дедупликация', 'по настройке загрузки')}. Для статистики "
         f"резистентности учитывается первый изолят вида на пациента "
         f"(WHONET / CLSI M39) — иначе один тяжёлый пациент с десятками повторных "
         f"посевов искажает картину отделения."),
        ('Заборы материала', PRIMARY,
         f"Номер забора — порядковый номер пробы этого материала у пациента. "
         f"Учитываются заборы 1–{MAX_DRAW_INCLUDED} поштучно; пробы с номером "
         f"{MAX_DRAW_INCLUDED + 1}+ полностью исключены из всех расчётов "
         f"(исключено проб: {excl_draws}). Ранжирование включает пробы без роста; "
         f"пробы без даты получают номер после датированных."),
        ('Порог значимости', WARNING,
         f"Текущий порог: n ≥ {report['min_n']}; для рейтингов применяется "
         f"n ≥ {report.get('org_eff_min', max(report['min_n'], 1))}. Строки с меньшим "
         f"числом определений исключаются. При n < {CLSI_MIN_N} процент "
         f"статистически нестабилен (CLSI M39) — такие месяцы на стр. 6 "
         f"помечены звёздочкой."),
        ('Категория I по EUCAST', DANGER,
         'С 2019 года I означает «чувствительный при увеличенной экспозиции», '
         'а не «промежуточный». Складывать S+I и называть это чувствительностью '
         'при стандартном режиме дозирования некорректно, поэтому S% и I% '
         'показываются раздельно.'),
        ('Категории материалов', ACCENT_DK, mat_text),
        ('Что отчёт НЕ проверяет', MUTED,
         'Программа агрегирует готовые буквы S/I/R из лабораторной системы и '
         'не перепроверяет интерпретацию МПК. Корректность букв зависит от '
         'версии breakpoints, которую использует LIS. Если в течение периода '
         'версия менялась — проценты резистентности между месяцами могут быть '
         'несравнимы.'),
        ('Качество исходных данных', PRIMARY,
         f"Проб без роста: {q.get('Проб без роста', 0)}; токсин-тестов (не изоляты): "
         f"{q.get('Токсин-тестов', 0)}; препаратов без определений: "
         f"{q.get('Препаратов без определений', 0)}; записей в листе «Исключено»: "
         f"{q.get('Записей в «Исключено»', 0)}. " + titre_text),
    ]

    n = max(len(blocks), 1)
    top, bottom = 0.815, 0.085
    step = (top - bottom) / n
    h = step * 0.94
    fs = 8.6 if n <= 6 else (8.2 if n <= 7 else 8.0)
    title_fs = 8.6 if n <= 6 else 8.2

    y = top
    for title, color, text in blocks:
        ax = fig.add_axes([0.045, y - h, 0.92, h])
        ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis('off')
        ax.add_patch(Rectangle((0.0, 0.06), 0.006, 0.86, facecolor=color,
                               edgecolor='none', transform=ax.transAxes))
        ax.text(0.018, 0.80, title.upper(), fontsize=title_fs, fontweight='bold',
                color=color, va='center', transform=ax.transAxes)
        ax.text(0.018, 0.34, _wrap_frac(text, 0.92 * 0.96, fs), fontsize=fs,
                color=INK, va='center', linespacing=1.35,
                transform=ax.transAxes)
        y -= step


def _page_conclusions(fig, report):
    _page_methodology(fig, report)


# ---------------------------------------------------------------------------
# ГЛАВНАЯ ФУНКЦИЯ
# ---------------------------------------------------------------------------
def generate_pdf_report(input_path, output_path, clinic=None, log_func=None,
                        min_n=None, dedup_mode=None, breakpoint_standard=None,
                        preloaded=None, custom_mapping=None):
    """
    Формирует PDF-отчёт.

    custom_mapping : пользовательское распределение материалов
                     {нормализованный материал: категория | EXCLUDED_MARKER}.
                     Если данные переданы как preloaded, карта уже применена
                     ядром и читается из data.attrs['custom_categories'].
    """
    _setup_fonts()
    log = log_func or (lambda m: None)
    log("PDF: загрузка данных…")

    if preloaded is not None:
        _, _, data, antibiotics, ab_indices = preloaded
        cmap = _custom_map(data, custom_mapping)
    else:
        from app_core import load_data
        kw = {}
        if dedup_mode:
            kw['dedup_mode'] = dedup_mode
        if breakpoint_standard:
            kw['breakpoint_standard'] = breakpoint_standard
        if custom_mapping is not None:
            kw['custom_mapping'] = custom_mapping
        try:
            _, _, data, antibiotics, ab_indices = load_data(
                input_path, log_func=log, **kw)
        except TypeError:
            # старое ядро: нет custom_mapping / breakpoint_standard
            for k in ('custom_mapping', 'breakpoint_standard'):
                kw.pop(k, None)
            try:
                _, _, data, antibiotics, ab_indices = load_data(
                    input_path, log_func=log, **kw)
            except TypeError:
                _, _, data, antibiotics, ab_indices = load_data(
                    input_path, log_func=log)
        cmap = _custom_map(data, custom_mapping)

    if clinic and 'clinic' in data.columns:
        attrs = dict(getattr(data, 'attrs', {}) or {})
        data = data[data['clinic'].astype(str).str.strip()
                    == str(clinic).strip()].copy()
        data.attrs = attrs
        if data.empty:
            raise ValueError(f"Клиника «{clinic}» не найдена в файле.")

    thr = parse_min_significant(min_n, DEFAULT_MIN_SIGNIFICANT)
    log(f"PDF: расчёт агрегатов ({len(data)} строк, {len(antibiotics)} "
        f"антибиотиков, порог n≥{thr})…")
    report = _compute_report_data(data, antibiotics, ab_indices, min_n=thr,
                                  custom_mapping=cmap)

    draws = report.get('draws', {})
    if draws.get('excluded_samples'):
        log(f"PDF: заборы {MAX_DRAW_INCLUDED + 1}+ исключены "
            f"({draws['excluded_samples']} проб); учитываются "
            f"1–{MAX_DRAW_INCLUDED} поштучно.")
    if report.get('materials_custom'):
        n_excl = len(report.get('excluded_materials') or [])
        log(f"PDF: распределение материалов — пользовательское "
            f"(исключено материалов: {n_excl}).")
    else:
        log("PDF: распределение материалов — по умолчанию.")

    if clinic:
        report['period'] += f" · клиника: {clinic}"

    pages = [
        ('Сводка', lambda f, r: _page_summary(f, r)),
        ('Структура посевов', lambda f, r: _page_materials(f, r)),
        ('Микроорганизмы', lambda f, r: _page_organisms(f, r)),
        ('Антибиотики', lambda f, r: _page_antibiotics(f, r, thr)),
        ('Резистентность микробов', lambda f, r: _page_org_resistance(f, r, thr)),
        ('Динамика', lambda f, r: _page_trend(f, r, thr)),
        ('Клиники', lambda f, r: _page_clinics(f, r, thr)),
        ('Методика', lambda f, r: _page_methodology(f, r)),
    ]
    total = len(pages)

    dirname = os.path.dirname(os.path.abspath(output_path))
    if dirname:
        os.makedirs(dirname, exist_ok=True)

    with PdfPages(output_path) as pdf:
        for i, (name, fn) in enumerate(pages, start=1):
            fig = _new_figure()
            try:
                log(f"PDF: страница {i}/{total} — «{name}»")
                fn(fig, report)
            except Exception as e:                        # noqa: BLE001
                import traceback
                fig.clf()
                fig.patch.set_facecolor('white')
                fig.text(0.5, 0.55, f"Страница «{name}» не построена",
                         ha='center', va='center', fontsize=14, color=DANGER)
                fig.text(0.5, 0.47, f"{type(e).__name__}: {e}",
                         ha='center', va='center', fontsize=10, color=MUTED)
                log(f"PDF: ОШИБКА страницы «{name}»: {type(e).__name__}: {e}")
                log(traceback.format_exc())
            _page_footer(fig, i, total, report['period'])
            pdf.savefig(fig, dpi=DPI)
            plt.close(fig)

    log(f"PDF: отчёт сохранён → {output_path}")
    return output_path


if __name__ == '__main__':
    import sys
    if len(sys.argv) < 2:
        print("Использование: python pdf_report.py <input.xls> [output.pdf] "
              "[clinic] [min_n]")
        raise SystemExit(1)
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(src)[0] + '.pdf'
    cl = sys.argv[3] if len(sys.argv) > 3 else None
    mn = sys.argv[4] if len(sys.argv) > 4 else None
    generate_pdf_report(src, dst, clinic=cl, log_func=print, min_n=mn)