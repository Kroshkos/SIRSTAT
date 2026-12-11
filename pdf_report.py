# -*- coding: utf-8 -*-
# =============================================================================
# SIRSTAT — анализ антибиотикорезистентности и эпидемиологии посевов
# Copyright (c) 2026 [Коршунов Константин Сергеевич / Kroshkos]
# Все права защищены.
# =============================================================================
"""
pdf_report.py — PDF-отчёт SIRSTAT, v14.5. A3/A4, альбомная ориентация.
Изменения v14.5:
• Матрица: профиль заборов идёт сразу после числа (без переноса строки).
• Детальные страницы: после каждого микроорганизма (после "5-й забор") 
  добавлена утолщённая горизонтальная линия для визуального разделения.
• Краткий и итоговый вывод расширены и структурированы.
• Сводка: в карточке "пациентов исследования" показан % охвата;
  в карточке "пациентов на лечении" указан период.
"""
from __future__ import annotations
import os
import re
import textwrap
import warnings
from datetime import datetime
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import FancyBboxPatch, Rectangle
from matplotlib.lines import Line2D
warnings.filterwarnings('ignore')

try:
    from app_core import (categorize_material, MAX_DRAW_INCLUDED,
                         EXCLUDED_MARKER, DEFAULT_CLINIC_LABEL)
except Exception:
    MAX_DRAW_INCLUDED = 5
    EXCLUDED_MARKER = 'EXCLUDED'
    DEFAULT_CLINIC_LABEL = 'Общая выборка'

def categorize_material(m, custom_mapping=None):
    s = str(m).lower()
    if any(k in s for k in ('ликвор', 'спинномозг', 'цереброспин', 'цсж')):
        return 'жидкость цереброспинальная', 'церебр'
    if 'моч' in s or 'уретр' in s:
        return 'моча', 'моча'
    if 'кров' in s:
        return 'кровь', 'катетер и кровь'
    if 'катетер' in s:
        return 'катетер', 'катетер и кровь'
    if any(k in s for k in ('мокрот', 'бронх', 'аспират', 'трахе', 'бал')):
        return 'мокрота и т.д.', 'мокрота'
    if any(k in s for k in ('плевр', 'перитон', 'перикард', 'синов', 'асцит',
                            'желч', 'пунктат', 'экссудат', 'стерильн')):
        return 'стерильные жидкости', 'стерильные'
    if 'кал' in s or 'стул' in s:
        return 'ЖКТ', 'ЖКТ'
    if any(k in s for k in ('рана', 'ранев', 'язва', 'соскоб', 'гной', 'абсцесс',
                            'отделяемое', 'эроз', 'содержимое', 'биопт', 'ткан')):
        return 'РАНЫ', 'раны'
    return 'другие', 'другие'

# ---------------------------------------------------------------------------
# Оформление и геометрия
# ---------------------------------------------------------------------------
DPI = 150
PAGE_SIZES = {'A4': (11.69, 8.27), 'A3': (16.54, 11.69)}
PRIMARY, ACCENT, ACCENT_DK = '#1F4E79', '#2CC98F', '#1a7a5a'
DANGER, WARNING, MUTED = '#E35D4A', '#F59E0B', '#6B7280'
INK, HAIRLINE, TRACK = '#1F2937', '#E5E7EB', '#F1F3F6'
TINT = {PRIMARY: '#EAF1F8', ACCENT_DK: '#E6F6EF', WARNING: '#FEF4E2',
        DANGER: '#FDECEA', MUTED: '#F3F4F6'}
HEAT = [(0.8, '#C6EFCE'), (0.6, '#E2F0D9'), (0.4, '#FFEB9C'),
        (0.2, '#FFCC99'), (0.0, '#FFC7CE')]
FONT_FAMILY, CYR_WIDTH = 'DejaVu Sans', 0.62
TABLE_RECT = (0.035, 0.115, 0.93, 0.665)
DRAWS = [1, 2, 3, 4, 5]
CELL_K = {'count': 4.8, 'count_n': 7.6, 'count_pct': 7.2}
FONT_STEPS = (10.0, 9.5, 9.0, 8.5, 8.0, 7.5, 7.0)

DEFAULT_OPTIONS = dict(
    detail_level='category', locations=None, top_orgs=12,
    cell_mode='count', heat=False,
    ab_sort='alpha', cat_sort='pos', draws_mode='profile', merge_ab=True,
    page_format='A3', title_org='', batch_mode='single', clinics=None,
    treated_patients=None, treated_by_clinic=None,
    thresholds=None)

def normalize_options(o=None):
    opts = dict(DEFAULT_OPTIONS)
    for k, v in (o or {}).items():
        if k in opts:
            opts[k] = v
    for k, d in (('top_orgs', 12),):
        try:
            opts[k] = max(0, int(opts[k]))
        except (TypeError, ValueError):
            opts[k] = d

    if opts['thresholds'] is None:
        opts['thresholds'] = {}
    default_thresholds = {
        'summary': 0, 'locations': 0, 'matrix': 5,
        'draws': 5, 'draws_org': 5, 'detail': 5
    }
    for section, default_val in default_thresholds.items():
        if section not in opts['thresholds']:
            opts['thresholds'][section] = default_val
        else:
            try:
                opts['thresholds'][section] = max(0, int(opts['thresholds'][section]))
            except (TypeError, ValueError):
                opts['thresholds'][section] = default_val

    for k, allowed in (('page_format', PAGE_SIZES), ('cell_mode', CELL_K),
                       ('draws_mode', ('profile', 'columns', 'page')),
                       ('detail_level', ('category', 'material')),
                       ('ab_sort', ('alpha', 'tested', 'si')),
                       ('cat_sort', ('pos', 'iso', 'alpha')),
                       ('batch_mode', ('single', 'per_clinic_files', 'sections'))):
        if opts[k] not in allowed:
            opts[k] = DEFAULT_OPTIONS[k]
    opts['merge_ab'] = bool(opts['merge_ab'])
    opts['heat'] = bool(opts['heat'])
    return opts

def _setup_fonts():
    plt.rcParams['font.family'] = FONT_FAMILY
    plt.rcParams['axes.unicode_minus'] = False
    plt.rcParams['figure.autolayout'] = False

def _pw(opts):
    return PAGE_SIZES[opts['page_format']][0]

def _ph(opts):
    return PAGE_SIZES[opts['page_format']][1]

def _chars(frac, fs, pw):
    return max(6, int(max(frac, 0.005) * pw * 72.0 / (fs * CYR_WIDTH)))

def _wrap(text, width):
    s = str(text).strip()
    return s if len(s) <= width else textwrap.fill(
        s, width=width, break_long_words=True, break_on_hyphens=True,
        replace_whitespace=True)

def _wrapf(text, frac, fs, pw):
    return _wrap(text, _chars(frac, fs, pw))

def _wrapc(text, frac, fs, pw, max_lines=3):
    w = _chars(frac, fs, pw)
    # Сначала разбиваем по существующим переносам строк
    initial_lines = str(text).split('\n')
    lines = []
    for line in initial_lines:
        if len(line) > w:
            wrapped = textwrap.fill(line, width=w, break_long_words=True,
                                    break_on_hyphens=True, replace_whitespace=False)
            lines.extend(wrapped.split('\n'))
        else:
            lines.append(line)
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        lines[-1] = lines[-1][:max(1, w - 1)] + '…'
    return '\n'.join(lines)

# ---------------------------------------------------------------------------
# Мелкие утилиты
# ---------------------------------------------------------------------------
def _norm(s):
    return re.sub(r'\s+', ' ', str(s or '').strip().lower()
                  .replace('\xa0', ' ').replace('ё', 'е'))

def _label(v):
    s = str(v).strip()
    return s if s and s.lower() not in ('nan', 'none', 'nat', '') else 'без категории'

def _bool(s):
    return s.fillna(False).astype(bool)

def _pct(a, b):
    return round(a / b * 100, 1) if b else 0.0

def _positive_int(v):
    try:
        n = int(float(str(v).strip().replace(',', '.')))
    except (TypeError, ValueError, AttributeError):
        return None
    return n if n > 0 else None

def _safe_name(s):
    return ''.join(ch for ch in str(s) if ch not in r'\/:*?"<>|').strip() or 'клиника'

def _included(df):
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
# Слияние препаратов одного действующего вещества
# ---------------------------------------------------------------------------
_AB_QUAL = ('высокого уровня', 'высокий уровень', 'high level', 'high-level',
            'hlg', 'hls', 'скрининг', 'screen', 'screening', 'синергизм',
            'синергия', 'synergy', 'неосложненная', 'неосложнённая', 'неосложн',
            'uncomplicated', 'моча', 'urine', 'systemic')

def canonical_ab_name(name):
    s = _norm(name)
    s = re.sub(r'[[^]]]', ' ', s)
    s = re.sub(r'([^)])', ' ', s)
    for q in _AB_QUAL:
        s = s.replace(q, ' ')
    s = re.sub(r'\b\d+([.,]\d+)?\s*(мкг|мг|ug|mcg|µg|mg|ед|u)?\b', ' ', s)
    s = re.sub(r'[^0-9a-zа-я+-/ ]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip(' -/') or _norm(name)

def ab_groups(antibiotics, merge):
    if not merge:
        return {a: [a] for a in antibiotics}
    tmp = {}
    for a in antibiotics:
        tmp.setdefault(canonical_ab_name(a), []).append(a)
    return {min(v, key=lambda s: (len(s), s.lower())): v for v in tmp.values()}

def merged_codes(pos, groups):
    out = pd.DataFrame(index=pos.index)
    conflicts = 0
    for disp, members in groups.items():
        cols = [f'RSI::{m}' for m in members if f'RSI::{m}' in pos.columns]
        if not cols:
            continue
        sub = pos[cols].replace({'S': 1.0, 'I': 2.0, 'R': 3.0})
        sub = sub.apply(pd.to_numeric, errors='coerce')
        out[disp] = sub.max(axis=1, skipna=True)
        if len(cols) > 1:
            conflicts += int((sub.nunique(axis=1) > 1).sum())
    return out, conflicts

# ---------------------------------------------------------------------------
# Агрегация (без дедупликации)
# ---------------------------------------------------------------------------
def _blank_rep(opts, scope, meta, treated):
    return {
        'opts': opts, 'scope': scope, 'meta': meta, 'treated': treated,
        'period': 'нет данных', 'warnings': [], 'merged': {},
        'merge_conflicts': 0, 'pos_patients': 0,
        'kpi': dict(treated=treated, patients=0, samples=0, pos_samples=0,
                    pos_pct=0.0, isolates=0),
        'mini': {}, 'locations': pd.DataFrame(),
        'matrix': pd.DataFrame(), 'loc_draws': pd.DataFrame(),
        'loc_org': pd.DataFrame(), 'cells': {}, 'cells_draw': {},
        'patients_draw': {}, 'ab_loc': {},
        'ab_by_loc': {}, 'abs_by_loc': {}, 'untested_by_loc': {},
        'org_totals': pd.Series(dtype='int64'),
        'detail_locs': [], 'skipped_locs': [],
    }

def build_report(data, antibiotics, opts, custom_mapping=None, scope=None):
    attrs = getattr(data, 'attrs', {}) or {}
    meta = attrs.get('meta', {}) or {}
    cmap = custom_mapping if custom_mapping is not None else attrs.get('custom_categories')
    tmap = opts.get('treated_by_clinic') or {}
    treated = int(tmap.get(scope) or opts.get('treated_patients') or 0)
    rep = _blank_rep(opts, scope, meta, treated)
    if data is None or len(data) == 0:
        rep['warnings'].append('Нет записей для формирования отчёта.')
        return rep

    df = data.copy()
    df.attrs = dict(attrs)
    if 'category' not in df.columns:
        df['category'] = df['material_raw'].map(
            lambda x: categorize_material(x, cmap)[0])
    df = _included(df)
    src = 'material_raw' if opts['detail_level'] == 'material' else 'category'
    if src not in df.columns:
        src = 'category'
    df['_loc'] = df[src].map(_label)
    if opts['locations']:
        df = df[df['_loc'].isin(set(opts['locations']))]
    if df.empty:
        rep['warnings'].append('После исключения заборов 6+, отмеченных материалов '
                               'и отбора локализаций данных не осталось.')
        return rep

    if 'patient_id' not in df.columns:
        df['patient_id'] = df.index.astype(str)
    if 'draw_no' not in df.columns:
        df['draw_no'] = 1
    df['draw_no'] = pd.to_numeric(df['draw_no'], errors='coerce').fillna(1).astype(int)
    if 'has_ast' not in df.columns:
        rsi = [c for c in df.columns if str(c).startswith('RSI::')]
        df['has_ast'] = df[rsi].isin(['S', 'I', 'R']).any(axis=1) if rsi else False
    df['has_ast'] = _bool(df['has_ast'])

    dates = (df['date'].dropna() if 'date' in df.columns
             else pd.Series(dtype='datetime64[ns]'))
    rep['period'] = (f'{dates.min():%d.%m.%Y} — {dates.max():%d.%m.%Y}'
                     if len(dates) else 'период не определён')

    pos = df[_bool(df['is_positive'])].copy()
    has_sid = 'sample_id' in df.columns
    n_samples = int(df['sample_id'].nunique()) if has_sid else len(df)
    pos_samples = int(pos['sample_id'].nunique()) if has_sid else len(pos)
    rep['pos_patients'] = int(pos['patient_id'].nunique())
    rep['kpi'] = dict(treated=treated,
                      patients=int(df['patient_id'].nunique()),
                      samples=n_samples, pos_samples=pos_samples,
                      pos_pct=_pct(pos_samples, n_samples), isolates=len(pos))

    rt = (df['record_type'] if 'record_type' in df.columns
          else pd.Series('', index=df.index))
    neg = df[rt.eq('no_growth')]
    n_ast = int(pos['has_ast'].sum())
    n_rep_draw = int((pos['draw_no'] > 1).sum())
    rep['mini'] = {
        'Проб без роста': int(neg['sample_id'].nunique()) if has_sid else len(neg),
        'Пациентов с ростом': rep['pos_patients'],
        'Изолятов с АБЧ': n_ast,
        '% изолятов с АБЧ': _pct(n_ast, len(pos)),
        'Токсин-тестов': int(rt.isin(['toxin_pos', 'toxin_neg']).sum()),
        'Изолятов на пациента': (round(len(pos) / rep['kpi']['patients'], 2)
                                 if rep['kpi']['patients'] else 0.0),
        'Повторных заборов (2–5)': n_rep_draw,
        'Доля повторных, %': _pct(n_rep_draw, len(pos)),
    }

    groups = ab_groups(antibiotics, opts['merge_ab'])
    rep['merged'] = {k: v for k, v in groups.items() if len(v) > 1}
    codes, conflicts = merged_codes(pos, groups)
    rep['merge_conflicts'] = conflicts
    if rep['merged']:
        rep['warnings'].append(
            f"Объединено препаратов: {len(rep['merged'])} групп; "
            f"конфликтующих ответов: {conflicts} (принят худший, R>I>S).")
    if str(meta.get('patient_key', '')).startswith('номер строки'):
        rep['warnings'].append('Идентификатор пациента не найден — каждая строка '
                               'считается пациентом; карточка «пациентов» недостоверна.')
    di = meta.get('date_info') or {}
    if di.get('unparsed'):
        rep['warnings'].append(f"Не распознано дат: {di['unparsed']} — "
                               'период может быть занижен.')

    # --- локализации ---
    base = (df.groupby('_loc')['sample_id'].nunique() if has_sid
            else df.groupby('_loc').size())
    loc = pd.DataFrame({'samples': base})
    if len(pos):
        loc = loc.join(pd.DataFrame({
            'pos_samples': (pos.groupby('_loc')['sample_id'].nunique()
                            if has_sid else pos.groupby('_loc').size()),
            'isolates': pos.groupby('_loc').size(),
            'patients': pos.groupby('_loc')['patient_id'].nunique(),
            'ast': pos.groupby('_loc')['has_ast'].sum()})).fillna(0)
    else:
        for c in ('pos_samples', 'isolates', 'patients', 'ast'):
            loc[c] = 0
    loc = loc.astype('int64')
    loc['pos_share'] = [_pct(v, pos_samples) for v in loc['pos_samples']]
    key = {'pos': 'pos_samples', 'iso': 'isolates', 'alpha': None}[opts['cat_sort']]
    by, asc = ([key, '_loc'], [False, True]) if key else (['_loc'], [True])
    loc = (loc.reset_index().sort_values(by, ascending=asc, kind='mergesort')
           .set_index('_loc'))
    rep['locations'] = loc

    loc_threshold = opts.get('thresholds', {}).get('locations', 0)
    rep['detail_locs'] = [i for i, r in loc.iterrows()
                          if r['isolates'] > 0 and r['isolates'] >= loc_threshold]
    rep['skipped_locs'] = [i for i in loc.index if i not in set(rep['detail_locs'])]

    if not len(pos):
        return rep

    # --- матрица и заборы ---
    rep['matrix'] = pos.pivot_table(index='_loc', columns='organism',
                                    aggfunc='size', fill_value=0).astype('int64')
    totals = pos['organism'].value_counts()
    rep['org_totals'] = totals.reindex(
        sorted(totals.index, key=lambda o: (-int(totals[o]), str(o).lower())))
    rep['loc_draws'] = (pos.pivot_table(index='_loc', columns='draw_no',
                                        aggfunc='size', fill_value=0)
                        .reindex(columns=DRAWS, fill_value=0).astype('int64'))
    g = pos.groupby(['_loc', 'organism'])
    lo = pd.DataFrame({'isolates': g.size(),
                       'patients': g['patient_id'].nunique(),
                       'ast': g['has_ast'].sum()})
    lod = (pos.pivot_table(index=['_loc', 'organism'], columns='draw_no',
                           aggfunc='size', fill_value=0)
           .reindex(columns=DRAWS, fill_value=0).astype('int64'))
    rep['loc_org'] = lo.join(lod)

    # --- ячейки S+I ---
    tmp = codes.copy()
    tmp['_loc'] = pos['_loc'].values
    tmp['organism'] = pos['organism'].values
    tmp['draw_no'] = pos['draw_no'].values
    long = tmp.melt(id_vars=['_loc', 'organism', 'draw_no'], var_name='ab',
                    value_name='code').dropna(subset=['code'])
    if not long.empty:
        long['si'] = (long['code'] <= 2).astype('int64')
        cells = long.groupby(['_loc', 'organism', 'ab']).agg(
            n=('code', 'size'), si=('si', 'sum'))
        cells_draw = long.groupby(['_loc', 'organism', 'draw_no', 'ab']).agg(
            n=('code', 'size'), si=('si', 'sum'))
        abl = long.groupby(['_loc', 'ab']).agg(n=('code', 'size'), si=('si', 'sum'))
        rep['cells'] = cells.to_dict('index')
        rep['cells_draw'] = cells_draw.to_dict('index')
        rep['ab_loc'] = abl.to_dict('index')

    patients_draw = pos.groupby(['_loc', 'organism', 'draw_no'])['patient_id'].nunique()
    rep['patients_draw'] = patients_draw.to_dict()

    ab_by_loc = {}
    for (l, ab), st in rep['ab_loc'].items():
        ab_by_loc.setdefault(l, {})[ab] = st
    rep['ab_by_loc'] = ab_by_loc
    all_abs = list(groups.keys())
    for l in loc.index:
        stats = ab_by_loc.get(l, {})
        rep['abs_by_loc'][l] = _sort_abs(stats, opts['ab_sort'])
        rep['untested_by_loc'][l] = sorted(set(all_abs) - set(stats), key=str.lower)
    return rep

def _sort_abs(stats, mode):
    def key(a):
        st = stats.get(a, {'n': 0, 'si': 0})
        if mode == 'tested':
            return (-int(st['n']), a.lower())
        if mode == 'si':
            return (-int(st['si']), a.lower())
        return (a.lower(),)
    return sorted(stats, key=key)

# ---------------------------------------------------------------------------
# Адаптивная вёрстка таблиц
# ---------------------------------------------------------------------------
def _fixed_cols(opts, tw, kind):
    label = tw * (0.20 if kind == 'matrix' else 0.22)
    cols = [('label', label), ('iso', 54.0), ('pat', 54.0)]
    if opts['draws_mode'] == 'profile':
        cols.append(('draws', 82.0))
    elif opts['draws_mode'] == 'columns':
        cols += [(f'd{i}', 34.0) for i in DRAWS]
    return cols

def _layout(opts, n_cols, n_rows, fixed_pt, header_lines=3, body_lines=2):
    tw = TABLE_RECT[2] * _pw(opts) * 72.0
    th = TABLE_RECT[3] * _ph(opts) * 72.0
    avail = max(tw - fixed_pt, 80.0)
    k = CELL_K[opts['cell_mode']]
    best = None
    for fs in FONT_STEPS:
        cap_c = max(1, int(avail / (k * fs)))
        head_h = header_lines * fs * 1.30 + 8.0
        row_h = body_lines * fs * 1.30 + 6.0
        cap_r = max(1, int((th - head_h) / row_h))
        best = (fs, cap_c, cap_r)
        if n_cols <= cap_c and n_rows <= cap_r:
            break
    return best

def _widths(fixed, tw, n_chunk):
    used = sum(p for _, p in fixed)
    rest = max(tw - used, 40.0) / max(n_chunk, 1)
    return [p / tw for _, p in fixed] + [rest / tw] * n_chunk

def _cell(si, n, opts, section='detail'):
    if n <= 0:
        return '—', None
    si, n = int(si), int(n)

    section_threshold = opts.get('thresholds', {}).get(section, 0)
    if section_threshold > 0 and n < section_threshold:
        return '—', None

    if opts['cell_mode'] == 'count_n':
        txt = f'{si} из {n}'
    elif opts['cell_mode'] == 'count_pct':
        txt = f'{si} ({_pct(si, n)}%)'
    else:
        txt = str(si)

    color = None
    if opts['heat']:
        r = si / n
        color = next(c for th, c in HEAT if r >= th)
    return txt, color

def _table_page(title, sub, columns, rows, widths, fs, opts,
                heat=None, note='', scope=None, loc=None, locs=None,
                separator_rows=None):
    """separator_rows: список индексов строк (0-based, без header), после которых 
    нужно нарисовать утолщённую горизонтальную линию."""
    return dict(kind='table', title=title, sub=sub, columns=columns, rows=rows,
                widths=widths, fs=fs, ph=_ph(opts), heat=heat or {}, note=note,
                _scope=scope, _loc=loc, _locs=locs,
                separator_rows=separator_rows or [])

# ---------------------------------------------------------------------------
# План страниц
# ---------------------------------------------------------------------------
def _content_pages(rep, opts):
    pages = [{'kind': 'summary', 'title': 'Сводка ключевых показателей', 'rep': rep}]
    scope = rep.get('scope')
    suffix = f' · {scope}' if scope else ''
    tw = TABLE_RECT[2] * _pw(opts) * 72.0
    loc = rep['locations']

    rows, names = [], []
    for l, r in loc.iterrows():
        rows.append([l, f"{int(r['pos_samples'])} ({r['pos_share']}%)",
                     str(int(r['isolates'])), '—'])
        names.append(l)
    if rows:
        k = rep['kpi']
        rows.append(['ИТОГО', str(k['pos_samples']), str(k['isolates']), ''])
    fs, _, _ = _layout(opts, 1, max(len(rows), 1), tw * 0.5,
                       header_lines=2, body_lines=2)

    loc_threshold = opts.get('thresholds', {}).get('locations', 0)
    note = 'Локализации без изолятов или ниже порога не имеют детальных страниц.'
    if loc_threshold:
        note += f" Порог исключения: изолятов ≥ {loc_threshold}."

    pages.append(_table_page(
        'Структура посевов по локализациям' + suffix,
        'Процент — доля от всех положительных проб · изоляты без дедупликации',
        ['Локализация', 'Положительных проб (% от всех положительных)',
         'Изолятов', 'Стр. детализации'],
        rows, [0.42, 0.32, 0.14, 0.12], fs, opts, note=note,
        scope=scope, locs=names))

    pages.extend(_matrix_pages(rep, opts, suffix, tw))
    pages.extend(_draws_pages(rep, opts, suffix, tw))
    for l in rep['detail_locs']:
        pages.extend(_detail_pages(rep, opts, l, suffix, tw))
    return pages

def _matrix_pages(rep, opts, suffix, tw):
    mat = rep['matrix']
    if mat is None or mat.empty:
        return [_table_page('Локализации × микроорганизмы' + suffix,
                            'Число изолятов без дедупликации',
                            ['Локализация'], [], [1.0], 9.0, opts,
                            note='Нет выделенных изолятов.',
                            scope=rep.get('scope'))]

    order = list(rep['org_totals'].index)
    n_top = opts['top_orgs'] or len(order)
    top, rest = order[:n_top], order[n_top:]
    cols_all = top + (['прочие'] if rest else [])
    fixed = _fixed_cols(opts, tw, 'matrix')
    fixed = [(k, p) for k, p in fixed if not k.startswith('d') and k != 'draws']
    fs, cap_c, cap_r = _layout(opts, len(cols_all), len(rep['locations']) + 1,
                               sum(p for _, p in fixed), header_lines=4)
    chunks = [cols_all[i:i + cap_c] for i in range(0, len(cols_all), cap_c)] or [[]]
    cats = list(rep['locations'].index)
    rchunks = [cats[i:i + cap_r] for i in range(0, len(cats), cap_r)] or [[]]
    ld, loc = rep['loc_draws'], rep['locations']
    matrix_threshold = opts.get('thresholds', {}).get('matrix', 0)
    out = []
    for ci, ch in enumerate(chunks, 1):
        for ri, rc in enumerate(rchunks, 1):
            columns = ['Локализация', 'Изолятов', 'Пациентов'] + [str(c) for c in ch]
            rows = []
            for l in rc:
                row = [l, str(int(loc.loc[l, 'isolates'])),
                       str(int(loc.loc[l, 'patients']))]
                for c in ch:
                    if c == 'прочие':
                        v = int(mat.loc[l, rest].sum()) if l in mat.index else 0
                        cell_text = '—' if v == 0 else str(v)
                    else:
                        v = (int(mat.loc[l, c])
                             if l in mat.index and c in mat.columns else 0)
                        if v == 0:
                            cell_text = '—'
                        else:
                            # <-- ПРАВКА 1: профиль заборов сразу после числа (без переноса)
                            draws_text = ''
                            if (l, c) in rep['loc_org'].index:
                                draws = [int(rep['loc_org'].loc[(l, c), i]) for i in DRAWS]
                                if any(draws):
                                    draws_text = '\n' + '/'.join(str(d) for d in draws)
                            if matrix_threshold > 0 and v < matrix_threshold:
                                cell_text = '—'
                            else:
                                cell_text = str(v) + draws_text
                    row.append(cell_text)
                rows.append(row)
            total = ['ИТОГО', str(int(loc['isolates'].sum())),
                     str(rep['pos_patients'])]
            for c in ch:
                total.append(str(int(mat[rest].sum().sum())) if c == 'прочие'
                             else str(int(mat[c].sum())) if c in mat.columns else '—')
            rows.append(total)
            title = 'Локализации × микроорганизмы' + suffix
            if len(chunks) > 1:
                title += f' · микроорганизмы {ci}/{len(chunks)}'
            if len(rchunks) > 1:
                title += f' · локализации {ri}/{len(rchunks)}'
            note = 'Пациенты не суммируются по строкам: один пациент может быть в нескольких локализациях.'
            if rest:
                note += f' Топ-{n_top} микроорганизмов, остальные — «прочие».'
            note += ' Профиль заборов: 1-й/2-й/3-й/4-й/5-й (по организму в локализации).'
            if matrix_threshold > 0:
                note += f' Ячейки с n < {matrix_threshold} исключены (показаны как «—»).'
            out.append(_table_page(
                title, 'Число изолятов без дедупликации · 0 — не выделялся',
                columns, rows, _widths(fixed, tw, len(ch)), fs, opts,
                note=note, scope=rep.get('scope')))
    return out

def _draws_pages(rep, opts, suffix, tw):
    ld = rep['loc_draws']
    if ld is None or ld.empty:
        return []
    draws_threshold = opts.get('thresholds', {}).get('draws', 0)
    rows = []
    excluded_locs = 0
    for l, r in ld.iterrows():
        tot = int(r.sum())
        if draws_threshold > 0 and tot < draws_threshold:
            excluded_locs += 1
            continue
        rows.append([l] + [str(int(r[i])) for i in DRAWS]
                    + [str(tot), f'{_pct(tot - int(r[1]), tot)}%'])
    s = ld.sum()
    tot = int(s.sum())
    rows.append(['ИТОГО'] + [str(int(s[i])) for i in DRAWS]
                + [str(tot), f'{_pct(tot - int(s[1]), tot)}%'])
    fs, _, cap_r = _layout(opts, 7, len(rows), tw * 0.32, header_lines=2)
    head = ['Локализация'] + [f'{i}-й забор' for i in DRAWS] + ['Всего', '% повторных']
    widths = [0.32] + [0.09] * 5 + [0.11, 0.12]
    out = []
    for i in range(0, len(rows), cap_r):
        part = rows[i:i + cap_r]
        if i + cap_r >= len(rows):
            part = part + [rows[-1]] if part[-1] != rows[-1] else part
        note = 'Изоляты без дедупликации по номеру забора · % повторных = заборы 2–5'
        if draws_threshold > 0:
            note += f' · Строки с n < {draws_threshold} исключены'
            if excluded_locs:
                note += f' (исключено локализаций: {excluded_locs})'
        out.append(_table_page(
            'Распределение по заборам' + suffix,
            'Изоляты без дедупликации по номеру забора · % повторных = заборы 2–5',
            head, part, widths, fs, opts, note=note, scope=rep.get('scope')))

    lo = rep['loc_org']
    if lo is not None and not lo.empty:
        g = lo.groupby(level=1)[DRAWS].sum()
        g['tot'] = g.sum(axis=1)
        g = g.reindex(sorted(g.index, key=lambda o: (-int(g.loc[o, 'tot']),
                                                     str(o).lower())))
        n_top = opts['top_orgs'] or len(g)
        g = g.head(n_top)
        draws_org_threshold = opts.get('thresholds', {}).get('draws_org', 0)
        rows2 = []
        excluded_orgs = 0
        for o, r in g.iterrows():
            tot_o = int(r['tot'])
            if draws_org_threshold > 0 and tot_o < draws_org_threshold:
                excluded_orgs += 1
                continue
            rows2.append([str(o)] + [str(int(r[i])) for i in DRAWS]
                         + [str(tot_o),
                            f'{_pct(tot_o - int(r[1]), tot_o)}%'])
        total_row = ['ИТОГО'] + [str(int(g[i].sum())) for i in DRAWS]
        total_row += [str(int(g['tot'].sum())),
                      f'{_pct(int(g["tot"].sum()) - int(g[1].sum()), int(g["tot"].sum()))}%']
        fs2, _, cap_r2 = _layout(opts, 7, len(rows2) + 1, tw * 0.32, header_lines=2)
        n_pages = max(1, (len(rows2) + cap_r2 - 1) // cap_r2)
        for i in range(0, max(len(rows2), 1), cap_r2):
            part = rows2[i:i + cap_r2]
            page_idx = i // cap_r2 + 1
            if page_idx == n_pages:
                part = part + [total_row]
            title = 'Заборы × микроорганизмы (топ-N)' + suffix
            if n_pages > 1:
                title += f' · часть {page_idx}/{n_pages}'
            note = 'Число изолятов по номеру забора · ключ к профилю «1-й/2-й/…/5-й»'
            if draws_org_threshold > 0:
                note += f' · Строки с n < {draws_org_threshold} исключены'
                if excluded_orgs:
                    note += f' (исключено микроорганизмов: {excluded_orgs})'
            out.append(_table_page(
                title,
                'Число изолятов по номеру забора · ключ к профилю «1-й/2-й/…/5-й»',
                ['Микроорганизм'] + [f'{i}-й забор' for i in DRAWS] + ['Всего', '% повторных'],
                part, widths, fs2, opts, note=note, scope=rep.get('scope')))
    return out

def _detail_pages(rep, opts, loc, suffix, tw):
    lo = rep['loc_org']
    if lo is None or lo.empty or loc not in lo.index.get_level_values(0):
        return []
    sub = lo.loc[loc].copy()

    detail_threshold = opts.get('thresholds', {}).get('detail', 0)
    if detail_threshold > 0:
        sub = sub[sub['isolates'] >= detail_threshold]
    if sub.empty:
        return []

    sub = sub.reindex(sorted(sub.index, key=lambda o: (-int(sub.loc[o, 'isolates']),
                                                       str(o).lower())))
    abs_ = rep['abs_by_loc'].get(loc, [])
    fixed = _fixed_cols(opts, tw, 'detail')
    fixed = [(k, p) for k, p in fixed if not k.startswith('d') and k != 'draws']
    fs, cap_c, cap_r = _layout(opts, max(len(abs_), 1), len(sub) * 5 + 1,
                               sum(p for _, p in fixed))
    achunks = [abs_[i:i + cap_c] for i in range(0, len(abs_), cap_c)] or [[]]
    orgs = list(sub.index)
    rchunks = [orgs[i:i + cap_r // 5] for i in range(0, len(orgs), cap_r // 5)] or [[]]
    lr = rep['locations'].loc[loc]
    sub_txt = (f"Изолятов: {int(lr['isolates'])} · проб с ростом: {int(lr['pos_samples'])} · "
               f"пациентов: {int(lr['patients'])} · с АБЧ: {int(lr['ast'])} · "
               'значение — число ответов S+I; «—» — не тестировался или исключено по порогу')
    untested = rep['untested_by_loc'].get(loc, [])
    note = ''
    if untested:
        note = ('В этой локализации не тестировались: ' + ', '.join(untested[:12])
                + ('…' if len(untested) > 12 else '') + '.')
    if detail_threshold > 0:
        note += f' Порог исключения: микроорганизмы с isolates < {detail_threshold} не показаны.'

    nfix = 3
    out = []
    for ai, ac in enumerate(achunks, 1):
        for ri, rc in enumerate(rchunks, 1):
            columns = ['Микроорганизм', 'Изолятов', 'Пациентов'] + [str(a) for a in ac]
            widths = (_widths(fixed, tw, len(ac)) if ac else [0.70, 0.30])
            rows, heat = [], {}
            separator_rows = []
            r_i = 1
            for org_idx, o in enumerate(rc):
                # <-- ПРАВКА: r_i — это индекс первой строки текущего организма в таблице (1-based, header=0)
                if org_idx > 0:
                    separator_rows.append(r_i)
                
                for draw_idx, draw_no in enumerate(DRAWS):
                    draw_count = int(sub.loc[o, draw_no]) if draw_no in sub.columns else 0
                    if draw_idx == 0:
                        row = [str(o), str(int(sub.loc[o, 'isolates'])),
                               str(int(sub.loc[o, 'patients']))]
                    else:
                        pat_draw = rep['patients_draw'].get((loc, o, draw_no), 0)
                        row = [f'  {draw_no}-й забор', str(draw_count), str(pat_draw)]
                    for c_i, a in enumerate(ac):
                        if draw_idx == 0:
                            st = rep['cells'].get((loc, o, a))
                            txt, col = _cell(st['si'] if st else 0, st['n'] if st else 0, opts, section='detail')
                            row.append(txt)
                            if col:
                                heat[(r_i, nfix + c_i)] = col
                        else:
                            st_draw = rep['cells_draw'].get((loc, o, draw_no, a))
                            if st_draw:
                                txt, col = _cell(st_draw['si'], st_draw['n'], opts, section='detail')
                                if col:
                                    heat[(r_i, nfix + c_i)] = col
                            else:
                                txt = '—'
                            row.append(txt)
                    rows.append(row)
                    r_i += 1
            
            total = ['ИТОГО', str(int(sub['isolates'].sum())),
                     str(int(lr['patients']))]
            for a in ac:
                st = rep['ab_loc'].get((loc, a))
                txt, _ = _cell(st['si'] if st else 0, st['n'] if st else 0, opts, section='detail')
                total.append(txt)
            rows.append(total)
            title = f'Локализация: {loc}' + suffix
            if len(achunks) > 1:
                title += f' · антибиотики {ai}/{len(achunks)}'
            if len(rchunks) > 1:
                title += f' · микроорганизмы {ri}/{len(rchunks)}'
            out.append(_table_page(title, sub_txt, columns, rows, widths, fs,
                                   opts, heat=heat, note=note,
                                   scope=rep.get('scope'), loc=loc,
                                   separator_rows=separator_rows))
    return out

def _toc_rows(opts):
    h = _ph(opts) * 72.0
    return max(10, int(0.74 * h / (9.5 * 1.55)))

def plan_document(reps, opts, title_info):
    content = []
    for rep in reps:
        content.extend(_content_pages(rep, opts))
    multi = len(reps) > 1
    per = _toc_rows(opts)
    n_toc = max(1, (len(content) + per - 1) // per)
    offset = 1 + n_toc
    first_detail = {}
    for i, p in enumerate(content):
        if p.get('_loc') is not None:
            first_detail.setdefault((p.get('_scope'), p['_loc']), offset + i)
    for p in content:
        if p.get('_locs'):
            for row, l in zip(p['rows'][:-1], p['_locs']):
                row[-1] = str(first_detail.get((p.get('_scope'), l), '—'))
    titles = [(f"{p['_scope']} — {p['title']}" if multi and p.get('_scope')
               else p['title']) for p in content]
    entries = list(zip(titles, range(offset, offset + len(content))))
    toc = [{'kind': 'toc', 'title': 'Оглавление', 'entries': entries[i:i + per],
            'part': (i // per + 1, n_toc)}
           for i in range(0, max(len(entries), 1), per)]

    conclusion = {'kind': 'conclusion', 'title': 'Развёрнутый общий вывод', 'reps': reps}
    return [{'kind': 'title', 'title': 'Титульный лист', 'info': title_info}] + toc + content + [conclusion]

# ---------------------------------------------------------------------------
# Рендер
# ---------------------------------------------------------------------------
def _new_figure(opts):
    fig = plt.figure(figsize=PAGE_SIZES[opts['page_format']], dpi=DPI)
    fig.patch.set_facecolor('white')
    return fig

def _shell(fig, title, sub, opts):
    pw = _pw(opts)
    fig.patches.append(Rectangle((0, 0.965), 1, 0.035, transform=fig.transFigure,
                                 facecolor=ACCENT, edgecolor='none', zorder=6))
    fig.text(0.035, 0.925, title, fontsize=17, fontweight='bold',
             color=PRIMARY, va='center')
    fig.text(0.035, 0.893, _wrapf(sub, 0.93, 9, pw), fontsize=9, color=MUTED,
             va='center', linespacing=1.3)
    fig.patches.append(Rectangle((0.035, 0.872), 0.93, 0.0012,
                                 transform=fig.transFigure,
                                 facecolor=HAIRLINE, edgecolor='none'))

def _footer(fig, n, total, period, opts):
    fig.patches.append(Rectangle((0.035, 0.062), 0.93, 0.0012,
                                 transform=fig.transFigure,
                                 facecolor=HAIRLINE, edgecolor='none'))
    fig.text(0.035, 0.035, 'SIRSTAT · аналитический отчёт', fontsize=7.5,
             color=MUTED, va='center')
    fig.text(0.5, 0.035, _wrapf(period, 0.4, 7.5, _pw(opts)), fontsize=7.5,
             color=MUTED, ha='center', va='center')
    fig.text(0.965, 0.035, f'Стр. {n} из {total}', fontsize=7.5, color=MUTED,
             ha='right', va='center')

def _empty(ax, text, opts):
    ax.text(0.5, 0.5, _wrapf(text, 0.45, 11, _pw(opts)), ha='center', va='center',
            fontsize=11, color=MUTED, transform=ax.transAxes, linespacing=1.4)
    ax.axis('off')

def _kpi(fig, x, y, w, h, label, value, color, opts, note=None):
    pw = _pw(opts)
    ax = fig.add_axes([x, y, w, h])
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis('off')
    ax.add_patch(FancyBboxPatch((0.03, 0.05), 0.94, 0.90,
                                boxstyle='round,pad=0.006,rounding_size=0.05',
                                facecolor=TINT.get(color, '#F3F4F6'),
                                edgecolor=color, linewidth=1.1,
                                transform=ax.transAxes))
    ax.add_patch(Rectangle((0.03, 0.05), 0.022, 0.90, facecolor=color,
                           edgecolor='none', transform=ax.transAxes))
    ax.text(0.10, 0.76, _wrapf(label, w * 0.84, 8.5, pw), fontsize=8.5,
            color=MUTED, va='center', transform=ax.transAxes, linespacing=1.2)
    ax.text(0.10, 0.42, str(value), fontsize=19, fontweight='bold', color=color,
            va='center', transform=ax.transAxes)
    if note:
        ax.text(0.10, 0.14, _wrapf(note, w * 0.84, 7.5, pw), fontsize=7.5,
                color=MUTED, va='center', transform=ax.transAxes)

def _render_table(fig, p, opts):
    _shell(fig, p['title'], p['sub'], opts)
    ax = fig.add_axes(TABLE_RECT)
    ax.axis('off')
    if not p['rows']:
        _empty(ax, p.get('note') or 'Нет данных для отображения', opts)
        return
    fs, w, pw, ph = p['fs'], p['widths'], _pw(opts), p['ph']
    head = [_wrapc(c, wi * TABLE_RECT[2] * 0.96, fs, pw, 4)
            for c, wi in zip(p['columns'], w)]
    body = [[_wrapc(v, wi * TABLE_RECT[2] * 0.96, fs, pw, 3)
             for v, wi in zip(r, w)] for r in p['rows']]
    tbl = ax.table(cellText=body, colLabels=head, colWidths=w,
                   cellLoc='center', loc='upper center')
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(fs)
    hl = max(c.count('\n') + 1 for c in head)
    bl = max(v.count('\n') + 1 for r in body for v in r)
    line = fs * 1.30 / (72.0 * ph * TABLE_RECT[3])
    hh, rh = hl * line + 0.020, bl * line + 0.016
    tot = hh + len(body) * rh
    if tot > 1.0:
        hh, rh = hh / tot, rh / tot
    last = len(body)
    
    separator_rows = p.get('separator_rows', [])
    
    for (r, c), cell in tbl.get_celld().items():
        cell.set_height(hh if r == 0 else rh)
        cell.set_edgecolor(HAIRLINE)
        cell.set_linewidth(0.6)
        if r == 0:
            cell.set_facecolor(PRIMARY)
            cell.set_text_props(color='white', fontweight='bold', linespacing=1.15)
            continue
        col = p['heat'].get((r, c))
        if col:
            cell.set_facecolor(col)
        elif r % 2 == 0:
            cell.set_facecolor('#F5F8FC')
        cell.set_text_props(linespacing=1.15)
        if r == last and p.get('kind') not in ('draws',):
            if not col:
                cell.set_facecolor(TINT[PRIMARY])
                cell.set_text_props(fontweight='bold', linespacing=1.15)
        
        # <-- ПРАВКА: толстая верхняя граница для separator_rows
        if r in separator_rows:
            cell.set_linewidth(2.0)
            cell.set_edgecolor('#1F4E79')
    
    if p.get('note'):
        fig.text(0.035, 0.088, _wrapf(p['note'], 0.93, 7.6, pw), fontsize=7.6,
                 color=MUTED, va='center', linespacing=1.25)

def _render_title(fig, info, opts):
    pw = _pw(opts)
    fig.patches.append(Rectangle((0, 0.90), 1, 0.10, transform=fig.transFigure,
                                 facecolor=PRIMARY, edgecolor='none'))
    fig.text(0.06, 0.945, info['org'] or 'Микробиологическая лаборатория',
             fontsize=15, color='white', va='center', fontweight='bold')
    fig.text(0.06, 0.74,
             'Отчёт о результатах микробиологических\nисследований '
             'и антибиотикорезистентности',
             fontsize=25, color=PRIMARY, va='center', fontweight='bold',
             linespacing=1.35)
    lines = [
        ('Период анализа', info['period']),
        ('Выборка', info['scope']),
        ('Уровень детализации', info['detail']),
        ('Пациентов на лечении (введено)', info['treated']),
        ('Взято проб / изолятов', f"{info['samples']} / {info['isolates']}"),
        ('Источник', info['source']),
        ('Сформировано', datetime.now().strftime('%d.%m.%Y %H:%M')),
        ('Методика', info['method']),
    ]
    y = 0.56
    for k, v in lines:
        fig.text(0.06, y, k, fontsize=10.5, color=MUTED, va='center')
        fig.text(0.34, y, _wrapf(str(v), 0.60, 11.5, pw), fontsize=11.5,
                 color=INK, va='center', fontweight='bold', linespacing=1.25)
        y -= 0.058
    fig.text(0.06, 0.10,
             'Для внутреннего использования. Интерпретация S/I/R выполнена '
             'лабораторной системой (LIS); программа не перепроверяет breakpoints.',
             fontsize=8.5, color=MUTED, va='center')

def _render_toc(fig, p, opts):
    pw = _pw(opts)
    part, parts = p['part']
    _shell(fig, 'Оглавление' + (f' · часть {part}/{parts}' if parts > 1 else ''),
           'Номера страниц соответствуют этому файлу', opts)
    ax = fig.add_axes([0.035, 0.10, 0.93, 0.74])
    ax.axis('off'); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
    n = max(len(p['entries']), 1)
    step = min(0.030, 0.95 / n)
    y = 0.97
    for title, num in p['entries']:
        ax.text(0.0, y, _wrapf(title, 0.85, 9.5, pw), fontsize=9.5, color=INK,
                va='top', transform=ax.transAxes)
        ax.text(1.0, y, str(num), fontsize=9.5, color=PRIMARY, ha='right',
                va='top', fontweight='bold', transform=ax.transAxes)
        y -= step

def _render_summary(fig, rep, opts):
    pw = _pw(opts)
    k, mini = rep['kpi'], rep['mini']
    suffix = f" · {rep['scope']}" if rep.get('scope') else ''
    _shell(fig, 'Сводка ключевых показателей' + suffix,
           f"Период анализа: {rep['period']} · все изоляты учитываются "
           'без дедупликации', opts)

    coverage_pct = _pct(k['patients'], k['treated']) if k['treated'] > 0 else 0.0
    coverage_note = f"охват {coverage_pct}% от пациентов на лечении"

    cards = [
        ('Количество пациентов, находящихся на лечении в период',
         k['treated'], PRIMARY, rep['period']),
        ('Количество пациентов, которым проводили исследование',
         f"{k['patients']} ({coverage_pct}%)", PRIMARY, coverage_note),
        ('Взято проб', k['samples'], PRIMARY, 'всего проб за период'),
        ('Положительных проб', f"{k['pos_pct']}% ({k['pos_samples']})",
         ACCENT_DK, 'доля от взятых проб'),
        ('Изолятов', k['isolates'], WARNING, 'без дедупликации'),
    ]
    if opts['page_format'] == 'A3':
        cw, gx = (0.93 - 4 * 0.018) / 5, 0.018
        for i, (l, v, c, nt) in enumerate(cards):
            _kpi(fig, 0.035 + i * (cw + gx), 0.60, cw, 0.20, l, v, c, opts, nt)
        mini_y, mini_h, con_y, con_h, fs = 0.40, 0.17, 0.115, 0.26, 9.4
    else:
        cw, gx = 0.29, 0.025
        for i in range(3):
            _kpi(fig, 0.035 + i * (cw + gx), 0.63, cw, 0.16, *cards[i], opts)
        cw2 = (0.93 - gx) / 2
        for i in range(2):
            _kpi(fig, 0.035 + i * (cw2 + gx), 0.455, cw2, 0.16, *cards[3 + i], opts)
        mini_y, mini_h, con_y, con_h, fs = 0.29, 0.15, 0.115, 0.16, 8.6

    ax = fig.add_axes([0.035, mini_y, 0.93, mini_h])
    ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis('off')
    ax.add_patch(FancyBboxPatch((0.008, 0.05), 0.984, 0.90,
                                boxstyle='round,pad=0.004,rounding_size=0.02',
                                facecolor='#F9FAFB', edgecolor=HAIRLINE,
                                linewidth=1.0, transform=ax.transAxes))
    ax.text(0.02, 0.84, 'ДОПОЛНИТЕЛЬНЫЕ ПОКАЗАТЕЛИ', fontsize=9,
            fontweight='bold', color=PRIMARY, va='center', transform=ax.transAxes)
    for i, (name, val) in enumerate(list(mini.items())[:8]):
        col, row = i % 4, i // 4
        x, y = 0.02 + col * 0.245, 0.56 - row * 0.28
        ax.text(x, y, name, fontsize=8.2, color=MUTED, va='center',
                transform=ax.transAxes)
        ax.text(x + 0.20, y, str(val), fontsize=10.5, color=INK,
                fontweight='bold', ha='right', va='center', transform=ax.transAxes)

    lead = rep['org_totals'].index[0] if len(rep['org_totals']) else None
    top_loc = (rep['locations']['isolates'].idxmax()
               if len(rep['locations']) else None)

    # Структурированный краткий вывод
    lines = []
    lines.append(f"Период: {rep['period']}")
    lines.append(f"Пациентов на лечении: {k['treated']} · Исследовано: {k['patients']} (охват {coverage_pct}%)")
    lines.append(f"Проб взято: {k['samples']} · Положительных: {k['pos_samples']} ({k['pos_pct']}%) · Изолятов: {k['isolates']}")
    if top_loc:
        loc_iso = int(rep['locations'].loc[top_loc, 'isolates'])
        loc_pat = int(rep['locations'].loc[top_loc, 'patients'])
        lines.append(f"Топ локализация: «{top_loc}» — {loc_iso} изолятов, {loc_pat} пациентов")
    if lead:
        lines.append(f"Лидирующий микроорганизм: {lead} ({int(rep['org_totals'].iloc[0])} изолятов)")
    lines.append(f"АБЧ выполнена: {mini.get('Изолятов с АБЧ', 0)} ({mini.get('% изолятов с АБЧ', 0)}%) · Повторные заборы: {mini.get('Доля повторных, %', 0)}%")

    text = '\n'.join(lines)

    ay = fig.add_axes([0.035, con_y, 0.93, con_h])
    ay.set_xlim(0, 1); ay.set_ylim(0, 1); ay.axis('off')
    ay.add_patch(FancyBboxPatch((0.008, 0.05), 0.984, 0.90,
                                boxstyle='round,pad=0.004,rounding_size=0.02',
                                facecolor=TINT[PRIMARY], edgecolor=PRIMARY,
                                linewidth=1.0, transform=ay.transAxes))
    ay.text(0.02, 0.92, 'КРАТКИЙ ВЫВОД', fontsize=10, fontweight='bold',
            color=PRIMARY, va='top', transform=ay.transAxes)
    ay.text(0.02, 0.80, _wrapf(text, 0.89, fs, pw), fontsize=fs, color=INK,
            va='top', linespacing=1.5, transform=ay.transAxes)
    warn = ' · '.join(rep['warnings'][:2])
    if warn:
        ay.text(0.02, 0.18, _wrapf('⚠ ' + warn, 0.89, 8.0, pw), fontsize=8.0,
                color=DANGER, va='center', linespacing=1.3, transform=ay.transAxes)


def _render_conclusion(fig, reps, opts):
    pw = _pw(opts)
    _shell(fig, 'Развёрнутый общий вывод',
           'Итоговый анализ по всем локализациям и микроорганизмам', opts)
    ax = fig.add_axes([0.035, 0.10, 0.93, 0.74])
    ax.axis('off'); ax.set_xlim(0, 1); ax.set_ylim(0, 1)

    total_samples = sum(r['kpi']['samples'] for r in reps)
    total_patients = sum(r['kpi']['patients'] for r in reps)
    total_treated = sum(r['kpi']['treated'] for r in reps)
    total_pos_samples = sum(r['kpi']['pos_samples'] for r in reps)
    total_isolates = sum(r['kpi']['isolates'] for r in reps)
    total_pos_pct = _pct(total_pos_samples, total_samples) if total_samples else 0.0
    total_ast = sum(r['mini'].get('Изолятов с АБЧ', 0) for r in reps)
    total_ast_pct = _pct(total_ast, total_isolates) if total_isolates else 0.0
    total_repeat = sum(r['mini'].get('Повторных заборов (2–5)', 0) for r in reps)
    total_repeat_pct = _pct(total_repeat, total_isolates) if total_isolates else 0.0
    coverage_pct = _pct(total_patients, total_treated) if total_treated > 0 else 0.0

    all_locs = pd.DataFrame()
    all_orgs = pd.Series(dtype='int64')
    for r in reps:
        if not r['locations'].empty:
            all_locs = pd.concat([all_locs, r['locations']])
        if not r['org_totals'].empty:
            all_orgs = all_orgs.add(r['org_totals'], fill_value=0)

    top_locs = []
    if not all_locs.empty:
        loc_agg = all_locs.groupby(all_locs.index).agg({'isolates': 'sum', 'patients': 'sum'})
        loc_agg = loc_agg.sort_values('isolates', ascending=False).head(5)
        top_locs = [f"{l} ({int(r['isolates'])} изол., {int(r['patients'])} паци.)"
                    for l, r in loc_agg.iterrows()]

    top_orgs = []
    if not all_orgs.empty:
        top_orgs_series = all_orgs.sort_values(ascending=False).head(5)
        top_orgs = [f"{o} ({int(v)})" for o, v in top_orgs_series.items()]

    period = reps[0]['period'] if reps else 'период не определён'

    sections = []
    sections.append('ОБЩАЯ СТАТИСТИКА')
    sections.append(f'  • Период: {period}')
    sections.append(f'  • Пациентов на лечении: {total_treated}')
    sections.append(f'  • Исследовано пациентов: {total_patients} (охват {coverage_pct}%)')
    sections.append(f'  • Проб взято: {total_samples}')
    sections.append(f'  • Положительных проб: {total_pos_samples} ({total_pos_pct}%)')
    sections.append(f'  • Изолятов выделено: {total_isolates}')
    sections.append(f'  • С антибиотикограммой: {total_ast} ({total_ast_pct}%)')
    sections.append(f'  • Повторные заборы (2–5): {total_repeat} ({total_repeat_pct}%)')

    if top_locs:
        sections.append('')
        sections.append('ТОП ЛОКАЛИЗАЦИЙ ПО НАГРУЗКЕ')
        for i, loc_txt in enumerate(top_locs, 1):
            sections.append(f'  {i}. {loc_txt}')

    if top_orgs:
        sections.append('')
        sections.append('ТОП МИКРООРГАНИЗМОВ')
        for i, org_txt in enumerate(top_orgs, 1):
            sections.append(f'  {i}. {org_txt}')

    all_warnings = []
    for r in reps:
        all_warnings.extend(r.get('warnings', []))
    if all_warnings:
        sections.append('')
        sections.append('ПРЕДУПРЕЖДЕНИЯ')
        for w in all_warnings[:3]:
            sections.append(f'  • {w}')

    sections.append('')
    sections.append('СТРУКТУРА ОТЧЁТА')
    sections.append('  • Сводка ключевых показателей')
    sections.append('  • Структура посевов по локализациям')
    sections.append('  • Матрица «локализации × микроорганизмы»')
    sections.append('  • Распределение по заборам')
    sections.append('  • Детальные страницы по локализациям')

    full_text = '\n'.join(sections)

    ax.add_patch(FancyBboxPatch((0.008, 0.05), 0.984, 0.90,
                                boxstyle='round,pad=0.004,rounding_size=0.02',
                                facecolor=TINT[PRIMARY], edgecolor=PRIMARY,
                                linewidth=1.0, transform=ax.transAxes))
    ax.text(0.02, 0.95, 'ИТОГОВЫЙ АНАЛИЗ', fontsize=11, fontweight='bold',
            color=PRIMARY, va='top', transform=ax.transAxes)
    ax.text(0.02, 0.90, _wrapf(full_text, 0.89, 8.5, pw), fontsize=8.5, color=INK,
            va='top', linespacing=1.4, transform=ax.transAxes)

def _self_checks(rep, log):
    if rep['locations'].empty:
        return
    k = rep['kpi']
    ok1 = int(rep['locations']['isolates'].sum()) == k['isolates']
    ok2 = int(rep['locations']['pos_samples'].sum()) == k['pos_samples']
    ok3 = True
    if not rep['matrix'].empty:
        ok3 = int(rep['matrix'].sum().sum()) == k['isolates']
    log(f"PDF: проверки — изоляты {'OK' if ok1 else 'ОШИБКА'}, "
        f"положительные пробы {'OK' if ok2 else 'ОШИБКА'}, "
        f"матрица {'OK' if ok3 else 'ОШИБКА'}.")
    if not (ok1 and ok2 and ok3):
        log('ВНИМАНИЕ: расхождение в контрольных суммах PDF — сообщите автору.')

# ---------------------------------------------------------------------------
# Выборки, превью, самопроверки
# ---------------------------------------------------------------------------
def _scopes(data, opts, clinic):
    if opts['batch_mode'] == 'single':
        if clinic and 'clinic' in data.columns:
            d = data[data['clinic'].astype(str).str.strip() == str(clinic).strip()]
            return [(str(clinic), d)]
        return [(None, data)]
    known = []
    if 'clinic' in data.columns:
        for c in data['clinic'].dropna().astype(str).str.strip():
            if c and c != DEFAULT_CLINIC_LABEL and c not in known:
                known.append(c)
    sel = [c for c in (opts.get('clinics') or known) if c in known] or known
    return [(c, data[data['clinic'].astype(str).str.strip() == c]) for c in sel]

def preview(data, antibiotics, options=None, custom_mapping=None, clinic=None):
    opts = normalize_options(options)
    out = {'files': [], 'pages': 0, 'locations': [], 'warnings': []}
    for i, (label, sub) in enumerate(_scopes(data, opts, clinic)):
        rep = build_report(sub, antibiotics, opts, custom_mapping, scope=label)
        n = len(plan_document([rep], opts, _title_info(rep, opts, {})))
        out['files'].append({'scope': label or 'Общая выборка', 'pages': n,
                             'isolates': rep['kpi']['isolates']})
        out['pages'] += n
        if i == 0:
            for l, r in rep['locations'].iterrows():
                out['locations'].append({
                    'label': l, 'isolates': int(r['isolates']),
                    'patients': int(r['patients']), 'pos': int(r['pos_samples']),
                    'detail': l in set(rep['detail_locs'])})
            out['warnings'] = list(rep['warnings'])
    return out

def _title_info(rep, opts, meta, scope_text=None, treated=None,
                samples=None, isolates=None, period=None):
    return {
        'org': opts.get('title_org') or '',
        'period': period or rep['period'],
        'scope': scope_text or (rep.get('scope') or 'общая выборка'),
        'detail': ('материалы (локации)' if opts['detail_level'] == 'material'
                   else 'категории материала'),
        'treated': treated if treated is not None else rep['kpi']['treated'],
        'samples': samples if samples is not None else rep['kpi']['samples'],
        'isolates': isolates if isolates is not None else rep['kpi']['isolates'],
        'source': f"{meta.get('file', '—')} · лист «{meta.get('sheet', '—')}»",
        'method': (f'без дедупликации · заборы 1–{MAX_DRAW_INCLUDED} · '
                   + ('препараты объединены по веществу (R>I>S)'
                      if opts['merge_ab'] else 'препараты раздельно')),
    }

# ---------------------------------------------------------------------------
# Главная функция
# ---------------------------------------------------------------------------
def generate_pdf_report(input_path, output_path, clinic=None, log_func=None,
                        min_n=None, dedup_mode=None, breakpoint_standard=None,
                        preloaded=None, custom_mapping=None,
                        treated_patients=None, options=None):
    _setup_fonts()
    log = log_func or (lambda m: None)
    opts = normalize_options(options)
    opts['treated_patients'] = treated_patients
    log('PDF: загрузка данных…')
    if preloaded is not None:
        _, _, data, antibiotics, _ = preloaded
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
            _, _, data, antibiotics, _ = load_data(input_path, log_func=log, **kw)
        except TypeError:
            kw.pop('custom_mapping', None)
            kw.pop('breakpoint_standard', None)
            try:
                _, _, data, antibiotics, _ = load_data(input_path, log_func=log, **kw)
            except TypeError:
                _, _, data, antibiotics, _ = load_data(input_path, log_func=log)

    cmap = (custom_mapping if custom_mapping is not None
            else (getattr(data, 'attrs', {}) or {}).get('custom_categories'))
    meta = (getattr(data, 'attrs', {}) or {}).get('meta', {}) or {}
    scopes = _scopes(data, opts, clinic)
    if not scopes:
        raise ValueError('Не выбрано ни одной клиники для формирования отчёта.')
    tmap = opts.get('treated_by_clinic') or {}
    if opts['batch_mode'] == 'single':
        if _positive_int(treated_patients) is None:
            raise ValueError('PDF не сформирован: укажите количество пациентов, '
                             'находящихся на лечении (окно настройки отчёта).')
    else:
        missing = [c for c, _ in scopes if _positive_int(tmap.get(c)) is None]
        if missing:
            raise ValueError('PDF не сформирован: не указано число пациентов '
                             'на лечении для клиник: ' + ', '.join(missing[:5]))
    if min_n:
        log('PDF: порог n≥ не применяется (в отчёте количества, а не проценты).')

    thresholds = opts.get('thresholds', {})
    log(f'PDF: пороги исключения n по разделам — '
        f'сводка: {thresholds.get("summary", 0)}, '
        f'локализации: {thresholds.get("locations", 0)}, '
        f'матрица: {thresholds.get("matrix", 5)}, '
        f'заборы: {thresholds.get("draws", 5)}, '
        f'заборы×микроорганизмы: {thresholds.get("draws_org", 5)}, '
        f'детальные: {thresholds.get("detail", 5)}.')

    log(f'PDF: {opts["page_format"]} альбомный · детализация '
        f'{"материалы" if opts["detail_level"] == "material" else "категории"} · '
        f'дедупликация отключена · заборы: {opts["draws_mode"]} · '
        f'слияние препаратов: {"да" if opts["merge_ab"] else "нет"} · '
        f'ячейка: {opts["cell_mode"]}.')

    reps = [build_report(sub, antibiotics, opts, cmap, scope=label)
            for label, sub in scopes]
    docs = []
    if opts['batch_mode'] == 'sections':
        total_treated = sum(int(tmap.get(r['scope']) or 0) for r in reps)
        info = _title_info(
            reps[0], opts, meta,
            scope_text=f'разделы по клиникам: {len(reps)}',
            treated=total_treated,
            samples=sum(r['kpi']['samples'] for r in reps),
            isolates=sum(r['kpi']['isolates'] for r in reps))
        docs.append((output_path, plan_document(reps, opts, info), reps))
    else:
        root, ext = os.path.splitext(output_path)
        for rep in reps:
            path = (output_path if opts['batch_mode'] == 'single'
                    else f'{root} — {_safe_name(rep["scope"])}{ext or ".pdf"}')
            info = _title_info(rep, opts, meta)
            docs.append((path, plan_document([rep], opts, info), [rep]))

    made = []
    for path, pages, group in docs:
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        total = len(pages)
        period = group[0]['period']
        with PdfPages(path) as pdf:
            info = pdf.infodict()
            info['Title'] = f'SIRSTAT — отчёт {period}'
            info['Author'] = opts.get('title_org') or 'SIRSTAT'
            info['Subject'] = ('Микробиологические исследования '
                               'и антибиотикорезистентность')
            info['Keywords'] = 'SIRSTAT, антибиотикорезистентность, изоляты, заборы'
            info['CreationDate'] = datetime.now()
            for i, p in enumerate(pages, start=1):
                fig = _new_figure(opts)
                try:
                    if p['kind'] == 'title':
                        _render_title(fig, p['info'], opts)
                    elif p['kind'] == 'toc':
                        _render_toc(fig, p, opts)
                    elif p['kind'] == 'summary':
                        _render_summary(fig, p['rep'], opts)
                    elif p['kind'] == 'conclusion':
                        _render_conclusion(fig, p['reps'], opts)
                    else:
                        _render_table(fig, p, opts)
                except Exception as e:
                    import traceback
                    fig.clf()
                    fig.patch.set_facecolor('white')
                    fig.text(0.5, 0.55, f"Страница «{p['title']}» не построена",
                             ha='center', fontsize=14, color=DANGER)
                    fig.text(0.5, 0.47, f'{type(e).__name__}: {e}',
                             ha='center', fontsize=10, color=MUTED)
                    log(f'PDF: ОШИБКА страницы «{p["title"]}»: {type(e).__name__}: {e}')
                    log(traceback.format_exc())
                _footer(fig, i, total, period, opts)
                pdf.savefig(fig, dpi=DPI)
                plt.close(fig)
        for rep in group:
            _self_checks(rep, log)
            for w in rep['warnings']:
                log('PDF: ВНИМАНИЕ: ' + w)
        log(f'PDF: сохранён {os.path.basename(path)} — {total} стр.')
        made.append(path)
    return made

if __name__ == '__main__':
    import sys
    if len(sys.argv) < 5:
        print('Использование: python pdf_report.py <input.xls> <output.pdf> '
              '<clinic|-> <treated_patients> [A3|A4]')
        raise SystemExit(1)
    src, dst, cl, tp = sys.argv[1:5]
    fmt = sys.argv[5] if len(sys.argv) > 5 else 'A3'
    generate_pdf_report(src, dst, clinic=None if cl in ('-', '') else cl,
                        log_func=print, treated_patients=tp,
                        options={'page_format': fmt})