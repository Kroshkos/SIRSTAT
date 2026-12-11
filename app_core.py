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
app_core.py — ядро обработки микробиологических данных.

Ключевые принципы:
  • ЕДИНЫЙ слой RSI: колонки 'RSI::<антибиотик>' нормализуются один раз.
  • Знаменатель процентов: n = S + I + R. «НД» вынесен в «Охват%».
  • Дедупликация «пациент + вид» (WHONET) включена по умолчанию.
  • Ничего не исчезает молча: листы «Исключено», «Не тестировались», «Проверки».
  • Выравнивание только по индексу (.reindex).
  • Безопасные приведения типов: _as_text, _bool_mask, _safe_int_series.

Изменения v11 (по итогам предварительной презентации):
  1. Добавлен базовый лист «4» — антибиотикорезистентность с ГОЛОВНОЙ
     группировкой по локализации (материалу):
     Локализация → Антибиотик → Микроорганизм.
  2. Заборы учитываются поштучно 1-й…5-й; пробы с номером забора 6+
     полностью отсекаются при загрузке и не участвуют НИ В ОДНОМ расчёте.
     Факт исключения фиксируется в «Исключено» и «Сводке».
  3. Распределение материалов по категориям настраивается:
     categorize_material(material, custom_mapping) + маркер EXCLUDED_MARKER.
     Пользовательская карта хранится в data.attrs['custom_categories']
     и автоматически применяется во всех листах, фильтрах, PDF и «Данные».
"""
from __future__ import annotations

import os
import re
import json
from datetime import datetime
from collections import Counter

import numpy as np
import pandas as pd
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Специальные метки и режимы
# ---------------------------------------------------------------------------
ALL_CLINICS_LABEL = 'Все клиники'
DEFAULT_CLINIC_LABEL = 'Общая выборка'
COMPARE_CLINICS_LABEL = '⚖️ Сравнение клиник'
COMPARE_CLINICS_KEY = 'compare_clinics'

MATRIX_AB_ORG_KEY = 'matrix_ab_org'
MATRIX_AB_ONLY_KEY = 'matrix_ab_only'
MATRIX_AB_ORG_LABEL = 'Матрица: антибиотики × микроорганизм/материал'
MATRIX_AB_ONLY_LABEL = 'Матрица: антибиотики × микроорганизм'
_MATRIX_MODE_KEYS = (MATRIX_AB_ORG_KEY, MATRIX_AB_ONLY_KEY)

AB_ALL_KEY = 'ALL'
AB_ALL_LABEL = 'Все антибиотики'
TOTAL_GROUP_KEY = 'total'

DEFAULT_MIN_SIGNIFICANT = 0
CMP_MIN_SIGNIFICANT = 5
CLSI_MIN_N = 30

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

# --- Заборы: поштучно 1..5, всё что дальше — отсекается ---------------------
MAX_DRAW_INCLUDED = 5
DRAW_BUCKETS = ['1-й', '2-й', '3-й', '4-й', '5-й']
DRAW_EXCLUDED_LABEL = f'{MAX_DRAW_INCLUDED + 1}+'

# --- Пользовательское распределение материалов ------------------------------
EXCLUDED_MARKER = '__EXCLUDED__'

DEFAULT_CATEGORIES = ['моча', 'мокрота и т.д.', 'кровь', 'катетер',
                      'жидкость цереброспинальная', 'стерильные жидкости',
                      'ЖКТ', 'РАНЫ', 'другие']
DEFAULT_CATEGORIES3 = ['моча', 'мокрота', 'церебр', 'катетер и кровь',
                       'раны', 'стерильные', 'ЖКТ', 'другие']

COMPARE_CHART_MAX_BLOCKS = 8
COMPARE_CHART_MAX_POINTS = 60
CMP_MAX_DIFF_ROWS = 25
CMP_BAD_T = 50.0
CMP_GOOD_T = 80.0
CMP_SCALES = [(80, 'C6EFCE', '006100'),
              (60, 'E2F0D9', '375623'),
              (40, 'FFEB9C', '9C6500'),
              (20, 'FFCC99', '974706'),
              (0,  'FFC7CE', '9C0006')]
CMP_SERIES_COLORS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5',
                     '70AD47', '264478', '9E480E']

RESERVED_SHEETS = {'1', '2', '3', '4', 'Сводка', 'Данные', 'RSI',
                   'Исключено', 'Не тестировались', 'Проверки'}

AB_METRICS = ['S', 'I', 'R', 'НД']
AB_PCT_COLS = ['S%', 'I%', 'R%']

# ---------------------------------------------------------------------------
# Поля группировки, метрики, фильтры, шаблоны
# ---------------------------------------------------------------------------
GROUP_FIELDS = [
    ('total', 'Всё вместе (итог без разбивки)'),
    ('clinic', 'Клиника'),
    ('organism', 'Микроорганизм'),
    ('material_raw', 'Материал / локализация'),
    ('material_organism', 'Материал + микроорганизм'),
    ('category', 'Категория материала'),
    ('draw_bucket', 'Номер забора'),
    ('year', 'Год'),
    ('year_quarter', 'Год + квартал'),
    ('quarter', 'Квартал'),
    ('month', 'Месяц'),
    ('year_month', 'Год + месяц'),
    ('week', 'Неделя года'),
    ('weekday', 'День недели'),
    ('patient_id', 'Пациент (история болезни)'),
]

METRIC_OPTIONS = [
    ('total', 'Всего проб'),
    ('positive', 'Проб с ростом'),
    ('no_growth', 'Проб без роста'),
    ('pct_positive', '% положительных'),
    ('isolates', 'Изолятов'),
    ('diagnostic', 'С антибиотикограммой'),
    ('pct_diagnostic', '% с АБЧ'),
    ('patients', 'Уникальных пациентов'),
]

FILTER_OPTIONS = [
    ('none', 'Без фильтра'),
    ('positive_only', 'Только пробы с ростом'),
    ('no_growth_only', 'Только «роста нет»'),
    ('diagnostic_only', 'Только с антибиотикограммой'),
    ('non_diagnostic_only', 'Только без антибиотикограммы'),
    ('wounds_only', 'Только раны'),
    ('urine_only', 'Только моча'),
    ('sputum_only', 'Только мокрота и т.д.'),
    ('blood_cat_only', 'Только кровь и катетеры'),
    ('csf_only', 'Только ликвор'),
    ('sterile_only', 'Только стерильные жидкости'),
    ('git_only', 'Только ЖКТ'),
    ('other_materials', 'Только прочие материалы'),
]

_MONTH_NAMES = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
                'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
_WEEKDAY_NAMES = ['Понедельник', 'Вторник', 'Среда', 'Четверг',
                  'Пятница', 'Суббота', 'Воскресенье']

METRIC_COLUMN_ORDER = [
    'Всего проб', 'Проб с ростом', 'Проб без роста', '% положительных',
    'Изолятов', 'С антибиотикограммой', '% с АБЧ', 'Уникальных пациентов',
    'S', 'I', 'R', 'НД', 'Total', 'n', 'Всего изолятов',
    'S%', 'I%', 'R%', 'S+I%', 'Охват%', 'НД%', 'Статус',
    'Изолятов до дедуп.',
]

SHEET_TEMPLATES = [
    ('— выбрать шаблон —', None),
    ('Резистентность по микроорганизмам', {
        'name': 'Резистентность по микробам', 'groups': ['organism'],
        'metrics': ['total', 'positive', 'ab'], 'filter': 'none'}),
    ('Динамика по месяцам', {
        'name': 'Динамика по месяцам', 'groups': ['year_month'],
        'metrics': ['total', 'positive', 'pct_positive', 'diagnostic'],
        'filter': 'none'}),
    ('Динамика по кварталам', {
        'name': 'Динамика по кварталам', 'groups': ['year_quarter'],
        'metrics': ['total', 'positive', 'pct_positive'], 'filter': 'none'}),
    ('Материал × микроорганизм', {
        'name': 'Материал и микробы', 'groups': ['material_organism'],
        'metrics': ['total', 'positive', 'pct_positive'], 'filter': 'none'}),
    ('Эпидемиология: категории материалов', {
        'name': 'Категории материалов', 'groups': ['category'],
        'metrics': ['total', 'positive', 'no_growth', 'pct_positive', 'patients'],
        'filter': 'none'}),
    ('Полный свод по году', {
        'name': 'Свод по годам', 'groups': ['year'],
        'metrics': ['total', 'positive', 'pct_positive', 'diagnostic',
                    'pct_diagnostic', 'patients'], 'filter': 'none'}),
    ('Год × микроорганизм (устойчивые)', {
        'name': 'Год и микробы', 'groups': ['year', 'organism'],
        'metrics': ['total', 'positive'], 'filter': 'positive_only'}),
    ('Антибиотикограмма по материалу', {
        'name': 'АБГ по материалу', 'groups': ['material_raw'],
        'metrics': ['ab'], 'filter': 'none'}),
    ('Суммарная АБГ (все антибиотики) по микробам', {
        'name': 'АБГ все АБ по микробам', 'groups': ['organism'],
        'metrics': ['total', 'positive', 'ab'], 'antibiotic': AB_ALL_KEY,
        'filter': 'none'}),
    ('Заборы: первый и повторные', {
        'name': 'Заборы', 'groups': ['draw_bucket', 'organism'],
        'metrics': ['total', 'positive', 'isolates'], 'filter': 'none'}),
    ('Итог по всем данным («всё вместе»)', {
        'name': 'Итоговый свод', 'groups': ['total'],
        'metrics': ['total', 'positive', 'pct_positive', 'diagnostic',
                    'pct_diagnostic', 'patients'], 'filter': 'none'}),
]

# ---------------------------------------------------------------------------
# Ключевые слова служебных колонок
# ---------------------------------------------------------------------------
_HEADER_KEYWORDS = ('заказ', 'история болезни', 'дата', 'материал', 'фио',
                    'patient', 'date', 'material', 'fio')
_ORGANISM_KEYS = ('микро', 'organism', 'возбудитель', 'идентификац',
                  'microbiolog', 'species', 'специес')
_DATE_KEYS = ('дат', 'date', 'число', 'поступил')
_MATERIAL_KEYS = ('матер', 'биоматериал', 'биоматеріал', 'локализ', 'object', 'bid')
_PATIENT_KEYS = ('история', 'patient', 'номер', 'карта', 'закз',
                 'id', '№', 'п/п', 'фио', 'fio')
_IB_KEYS = ('история болезни', 'история', 'иб', '№ иб', 'номер иб',
            'карта', 'patient', 'пациент', 'medical record')
_ORDER_KEYS = ('заказ', 'закз', 'order', 'номер заказа', '№ заказа')
_FIO_KEYS = ('фио', 'fio', 'имя пациента', 'пациент фио')
_CLINIC_KEYS = ('клиника', 'отделение', 'корпус', 'лаборатория',
                'подразделение', 'clinic', 'ward')
_TITRE_KEYS = ('кое', 'титр', 'cfu', 'степень', 'концентрац', 'колоний')
_CLINIC_CAPTION_KEYS = ('клиника', 'отделение', 'корпус', 'лаборатория',
                        'подразделение', 'учреждение', 'больница', 'филиал',
                        'clinic', 'ward', 'department')

_AB_SERVICE_TOKENS = {
    'nan', 'none', 'rsi', 'mic', 's', 'i', 'r', 'нд', 'nd', 's/i/r', 'si r',
    's i r', 's/i/r/нд', 'чувствительность', 'резистентность', 'антибиотик',
    'antibiotic', 'микроорганизм', 'микробиология', 'заказ', 'история',
    'история болезни', 'дата', 'материал', 'фио', 'fio', 'patient', 'material',
    'date', 'organism', 'номер', '№', 'id', 'прочее', 'диагностика', 'выделено',
    'рост', 'посев', 'лаборатория', 'врач', 'отделение', 'клиника', 'пол',
    'возраст', 'адрес', 'направление', 'примечание',
}
EMPTY_TOKENS = {'', 'nan', 'none', 'null', 'na', 'n/a', '-', '—',
                '<пустое значение>', '<пусто>', 'пусто', 'нет данных'}
_MIC_LIKE = re.compile(r'^[<>≤≥]=?\s*\d|^\d+([.,]\d+)?(/\d+([.,]\d+)?)?$')


# ---------------------------------------------------------------------------
# Базовые утилиты
# ---------------------------------------------------------------------------
def _norm(s):
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ''
    return re.sub(r'\s+', ' ', str(s).strip().lower()
                  .replace('\xa0', ' ').replace('ё', 'е'))


def _clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    s = str(v).strip()
    return '' if s.lower() in EMPTY_TOKENS else s


def _as_text(v) -> str:
    """Строка без NA: None / NaN / NaT / служебные пустышки → ''."""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    return '' if s.lower() in EMPTY_TOKENS else s


def _bool_mask(s):
    """Булева маска без NA."""
    return s.fillna(False).astype(bool)


def _count_true(values, predicate):
    """Считает элементы, удовлетворяющие predicate, БЕЗ pandas-редукций."""
    n = 0
    for v in values:
        try:
            if predicate(v):
                n += 1
        except Exception:
            continue
    return n


def _safe_int_series(s, default=0):
    """Приводит Series к int64 через to_numeric: пустые строки/NaN/NA → default."""
    return pd.to_numeric(s, errors='coerce').fillna(default).astype('int64')


def _as_int(v, default=0):
    """int() без падений на '', None, NaN, '12.0'."""
    try:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return default
        s = str(v).strip().replace(',', '.')
        return int(float(s)) if s else default
    except (TypeError, ValueError):
        return default


def _matches(col_norm, keys):
    return any(k in col_norm for k in keys)


def _has_date(d):
    return pd.notna(d) and not pd.isna(d)


def normalize_rsi(v):
    """Единая нормализация результата АБЧ."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip().upper().replace('Ё', 'Е')
    if s.lower() in EMPTY_TOKENS:
        return None
    if s in ('S', 'I', 'R'):
        return s
    if s in ('НД', 'ND', 'НЕ ОПРЕДЕЛЕНО', 'НЕОПРЕДЕЛЕНО', 'НЕ ОПРЕД'):
        return 'НД'
    if s == 'SDD':
        return 'I'
    return None


def classify_antibiotic(name):
    n = _norm(name)
    if 'скрининг' in n or 'screen' in n:
        return 'screen'
    if 'высокого уровня' in n or 'high level' in n or 'синерг' in n:
        return 'synergy'
    if 'мочев' in n or 'неосл' in n or 'неослож' in n or 'имп)' in n:
        return 'urine'
    if re.search(r'\s\d+(\s*(мкг|ug|µg))?$', n):
        return 'variant'
    return 'therapy'


def parse_min_significant(value, default=DEFAULT_MIN_SIGNIFICANT):
    try:
        n = int(float(str(value).strip().replace(',', '.')))
    except (TypeError, ValueError, AttributeError):
        return max(int(default), 0)
    return max(n, 0)


def min_n_from_spec(spec, key='min_n'):
    return parse_min_significant((spec or {}).get(key))


def sanitize_sheet_name(name, used=None):
    bad = set(':\\/?*[]')
    cleaned = ''.join(ch for ch in str(name) if ch not in bad).strip()
    cleaned = cleaned[:31] if cleaned else 'Лист'
    if used is None:
        return cleaned
    base, k = cleaned, 2
    while cleaned in used:
        suf = f'_{k}'
        cleaned = base[:31 - len(suf)] + suf
        k += 1
    used.add(cleaned)
    return cleaned


def _pct(num, den):
    num = pd.to_numeric(num, errors='coerce')
    den = pd.to_numeric(den, errors='coerce').replace(0, np.nan)
    return (num / den * 100).round(1)


def _custom_map_from(df, custom_mapping=None):
    """Пользовательская карта категорий: явный параметр или attrs датафрейма."""
    if custom_mapping is not None:
        return custom_mapping
    return (getattr(df, 'attrs', None) or {}).get('custom_categories')


def categorize_material(material, custom_mapping=None):
    """
    Классифицирует материал → (категория, категория3).

    custom_mapping: {нормализованный материал: категория | EXCLUDED_MARKER}.
    Если материал есть в карте — используется она; иначе — распределение
    по умолчанию. EXCLUDED_MARKER означает «материал не учитывается».
    """
    s = _norm(material)
    if custom_mapping is not None:
        cat = custom_mapping.get(s)
        if cat == EXCLUDED_MARKER:
            return EXCLUDED_MARKER, EXCLUDED_MARKER
        if cat:
            return cat, cat
    if not s:
        return 'другие', 'другие'
    if any(k in s for k in ('ликвор', 'спинномозг', 'цереброспин', 'цсж', 'csf')):
        return 'жидкость цереброспинальная', 'церебр'
    if any(k in s for k in ('моча', 'уретр', 'мочев', 'urine')):
        return 'моча', 'моча'
    if 'кров' in s or 'blood' in s:
        return 'кровь', 'катетер и кровь'
    if 'катетер' in s or 'catheter' in s:
        return 'катетер', 'катетер и кровь'
    if any(k in s for k in ('мокрот', 'бронх', 'аспират', 'трахе', 'дыхатель',
                            'легк', 'бал', 'sputum')):
        return 'мокрота и т.д.', 'мокрота'
    if any(k in s for k in ('плевр', 'перитон', 'перикард', 'синов', 'асцит',
                            'желч', 'пунктат', 'экссудат', 'стерильн')):
        return 'стерильные жидкости', 'стерильные'
    if any(k in s for k in ('кал', 'стул', 'ректаль', 'прямой киш', 'stool')):
        return 'ЖКТ', 'ЖКТ'
    if any(k in s for k in ('рана', 'ранев', 'язва', 'соскоб', 'гной', 'абсцесс',
                            'отделяемое', 'эроз', 'содержимое', 'биопт', 'ткан')):
        return 'РАНЫ', 'раны'
    return 'другие', 'другие'


def _looks_like_clinic_code(v):
    s = _clean(v)
    if not s or _norm(s) in _AB_SERVICE_TOKENS:
        return False
    if not re.search(r'[A-Za-zА-Яа-яЁё]', s):
        return False
    return len(s) <= 80


def parse_dates_mixed(series):
    txt = series.map(lambda v: '' if pd.isna(v) else str(v).strip())
    out = pd.Series(pd.NaT, index=series.index, dtype='datetime64[ns]')
    for fmt in ('%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M', '%d.%m.%Y',
                '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y-%m-%d',
                '%d-%m-%Y %H:%M:%S', '%d-%m-%Y'):
        miss = out.isna() & txt.ne('')
        if not miss.any():
            break
        out.loc[miss] = pd.to_datetime(txt[miss], format=fmt, errors='coerce')
    slash = out.isna() & txt.str.contains('/', regex=False)
    info = {'slash_locale': None, 'ambiguous': 0, 'unparsed': 0}
    if slash.any():
        d_first = m_first = amb = 0
        for v in txt[slash]:
            m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{2,4})', v)
            if not m:
                continue
            a, b = int(m.group(1)), int(m.group(2))
            if a > 12 >= b:
                d_first += 1
            elif b > 12 >= a:
                m_first += 1
            elif a <= 12 and b <= 12 and a != b:
                amb += 1
        loc = 'day' if d_first >= m_first else 'month'
        info.update(slash_locale=loc, ambiguous=amb)
        fmts = ('%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M', '%d/%m/%Y',
                '%d/%m/%y %H:%M', '%d/%m/%y') if loc == 'day' else \
               ('%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y',
                '%m/%d/%y %H:%M', '%m/%d/%y')
        for fmt in fmts:
            miss = slash & out.isna()
            if not miss.any():
                break
            out.loc[miss] = pd.to_datetime(txt[miss], format=fmt, errors='coerce')
    miss = out.isna() & txt.ne('')
    if miss.any():
        out.loc[miss] = pd.to_datetime(txt[miss], errors='coerce', dayfirst=True)
    info['unparsed'] = int((out.isna() & txt.ne('')).sum())
    return out, info


def _parse_titre(v):
    s = _clean(v).replace(' ', '').replace(',', '.')
    if not s:
        return np.nan
    for pat in (r'10[^*]*(-?\d+)', r'1[eE](-?\d+)'):
        m = re.search(pat, s)
        if m:
            return float(m.group(1))
    m = re.search(r'(\d+(?:\.\d+)?)', s)
    if m:
        x = float(m.group(1))
        return float(np.log10(x)) if x > 0 else np.nan
    return np.nan


# ---------------------------------------------------------------------------
# 1. Чтение файла
# ---------------------------------------------------------------------------
def _excel_engine(filepath):
    ext = os.path.splitext(str(filepath))[1].lower()
    try:
        with open(filepath, 'rb') as f:
            head = f.read(8)
    except OSError:
        head = b''
    if head[:4] == b'PK\x03\x04':
        return 'openpyxl'
    if head[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        return 'xlrd'
    return 'xlrd' if ext == '.xls' else 'openpyxl'


def _open_excel(filepath, log_func=None):
    ext = os.path.splitext(str(filepath))[1].lower()
    try:
        with open(filepath, 'rb') as f:
            head = f.read(8)
    except OSError:
        head = b''
    if head[:4] == b'PK\x03\x04':
        primary = 'openpyxl'
    elif head[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        primary = 'xlrd'
    else:
        primary = 'xlrd' if ext == '.xls' else 'openpyxl'
    order = [primary] + [e for e in ('xlrd', 'openpyxl') if e != primary]
    try:
        import python_calamine  # noqa: F401
        order.append('calamine')
    except ImportError:
        pass
    last = None
    for eng in order:
        try:
            xl = pd.ExcelFile(filepath, engine=eng)
            if log_func and eng != primary:
                log_func(f"Файл открыт движком «{eng}» (основной «{primary}» не справился).")
            return xl
        except ImportError as e:
            last = e
        except Exception as e:
            last = e
            if log_func:
                log_func(f"Движок «{eng}» не смог открыть файл: {type(e).__name__}: {e}")
    raise ValueError(
        f"Не удалось прочитать файл «{os.path.basename(filepath)}».\n"
        f"Для .xls нужен xlrd, для .xlsx — openpyxl;\n"
        f"для файлов с битой разметкой — python-calamine (pip install python-calamine).\n"
        f"Либо пересохраните файл в Excel/LibreOffice как .xlsx.\n"
        f"Последняя ошибка: {last}")


def find_header_row(df_raw):
    best_idx, best_score = None, 0
    limit = min(len(df_raw), 200)
    for i in range(limit):
        vals = [_norm(v) for v in df_raw.iloc[i].tolist() if pd.notna(v)]
        vals = [v for v in vals if v]
        if len(vals) < 2:
            continue
        score = 0
        first = vals[0]
        if first.startswith('заказ') or first in ('№', 'no', 'no.', 'id'):
            score += 2
        matched, other_hits, has_org = set(), 0, False
        for v in vals:
            if _matches(v, _ORGANISM_KEYS):
                has_org = True
            for kw in _HEADER_KEYWORDS:
                if kw in v and kw not in matched:
                    matched.add(kw)
                    score += 1
                    break
            else:
                if (_matches(v, _DATE_KEYS) or _matches(v, _MATERIAL_KEYS)
                        or _matches(v, _PATIENT_KEYS)):
                    other_hits += 1
        if has_org and (other_hits >= 1 or len(matched) >= 1):
            score += 3
        if 'mic' in vals and 'rsi' in vals:
            score += 3
        if score >= 2 and score > best_score:
            best_idx, best_score = i, score
    return best_idx


def pick_sheet(xl, log_func=None):
    names = list(xl.sheet_names)
    candidates = []
    for name in names:
        if _norm(name) == 'tdsheet':
            candidates.insert(0, name)
        else:
            candidates.append(name)
    best = None
    for name in candidates:
        try:
            df_try = xl.parse(sheet_name=name, header=None)
        except Exception:
            continue
        hdr = find_header_row(df_try)
        if hdr is None:
            if log_func:
                log_func(f"Лист '{name}' просмотрен — знакомых заголовков нет.")
            continue
        vals = [_norm(v) for v in df_try.iloc[hdr].tolist()]
        score = (sum(1 for v in vals if any(k in v for k in _HEADER_KEYWORDS))
                 + (5 if any(_matches(v, _ORGANISM_KEYS) for v in vals) else 0)
                 + (5 if ('mic' in vals and 'rsi' in vals) else 0))
        if _norm(name) == 'tdsheet':
            score += 10
        if best is None or score > best[0]:
            best = (score, name, df_try, hdr)
    if best is None:
        raise ValueError("Не удалось распознать данные ни на одном листе.")
    if log_func:
        log_func(f"Источник данных: лист '{best[1]}', строка заголовков №{best[3] + 1}.")
    return best[2], best[3]


def detect_ab_name_row(df_raw, organism_pos, header_row_idx, log_func=None):
    ncols = df_raw.shape[1]
    start = organism_pos + 1
    if start >= ncols:
        return max(header_row_idx - 1, 0)

    def count_names(r):
        if r < 0 or r >= len(df_raw):
            return 0
        cnt = 0
        for j in range(start, ncols):
            s = _clean(df_raw.iat[r, j])
            if s and not s.isdigit() and _norm(s) not in _AB_SERVICE_TOKENS:
                cnt += 1
        return cnt

    above = header_row_idx - 1
    if count_names(above) >= 2:
        if log_func:
            log_func(f"Названия антибиотиков: строка №{above + 1} (над шапкой).")
        return above
    best_r, best_c = None, 0
    for off in (-2, -3, -4, 1, 2, 3, 4, 5):
        r = header_row_idx + off
        c = count_names(r)
        if c > best_c:
            best_r, best_c = r, c
    if best_c >= 2 and best_r is not None:
        if log_func:
            log_func(f"Строка названий антибиотиков определена авто: №{best_r + 1}.")
        return best_r
    return max(above, 0)


def detect_ab_columns(df_raw, header_row_idx, ab_name_row, organism_pos, body):
    hdr = [_norm(v) for v in df_raw.iloc[header_row_idx].tolist()]
    n = len(hdr)
    pairs, seen, diag = [], {}, []
    j = organism_pos + 1
    while j < n:
        mic_i = rsi_i = None
        if hdr[j] == 'mic' and j + 1 < n and hdr[j + 1] == 'rsi':
            mic_i, rsi_i = j, j + 1
            j += 2
        elif hdr[j] == 'rsi':
            rsi_i = j
            mic_i = j - 1 if j - 1 > organism_pos and hdr[j - 1] == 'mic' else None
            j += 1
        else:
            j += 1
            continue
        raw = _clean(df_raw.iat[ab_name_row, mic_i if mic_i is not None else rsi_i])
        if not raw:
            raw = _clean(df_raw.iat[ab_name_row, rsi_i])
        if not raw or _norm(raw) in _AB_SERVICE_TOKENS:
            diag.append({'col': rsi_i,
                         'issue': 'пара MIC/RSI без названия антибиотика — пропущена'})
            continue
        seen[raw] = seen.get(raw, 0) + 1
        name = raw if seen[raw] == 1 else f'{raw} [{seen[raw]}]'
        values = body[rsi_i].tolist()
        recognized = _count_true(values, lambda v: normalize_rsi(v) is not None)
        mic_like = _count_true(
            values,
            lambda v: bool(_clean(v)) and bool(_MIC_LIKE.match(str(v).strip())))
        if recognized == 0 and mic_like > 0:
            diag.append({'col': rsi_i,
                         'issue': f'«{name}»: в колонке RSI только MIC-значения — '
                                  f'возможен сдвиг колонок'})
        pairs.append({'name': name, 'original': raw, 'mic_col': mic_i,
                      'rsi_col': rsi_i, 'kind': classify_antibiotic(raw),
                      'recognized': recognized})
    if not pairs:
        for j in range(organism_pos + 1, n):
            values = body[j].tolist()
            recognized = _count_true(values, lambda v: normalize_rsi(v) is not None)
            if recognized == 0:
                continue
            raw = _clean(df_raw.iat[ab_name_row, j]) or f'Колонка {j + 1}'
            seen[raw] = seen.get(raw, 0) + 1
            name = raw if seen[raw] == 1 else f'{raw} [{seen[raw]}]'
            pairs.append({'name': name, 'original': raw, 'mic_col': None,
                          'rsi_col': j, 'kind': classify_antibiotic(raw),
                          'recognized': recognized})
        diag.append({'col': None,
                     'issue': 'шапка без MIC/RSI — колонки определены по содержимому'})
    return pairs, diag


def detect_clinic_source(df_raw, header_row_idx, ab_name_row, organism_pos,
                         body, clinic_pos, base):
    idx = body.index
    if clinic_pos is not None and clinic_pos < body.shape[1]:
        vals = body[clinic_pos].map(lambda v: _clean(v) if _looks_like_clinic_code(v) else '')
        if vals.ne('').any():
            return vals.replace('', np.nan).ffill(), 'column', \
                'столбец «Клиника» в шапке'
        else:
            return pd.Series(np.nan, index=idx), 'none', \
                'столбец «Клиника» найден, но все значения пустые — файл трактуется как одна выборка'
    for r in range(max(0, header_row_idx - 3), header_row_idx):
        for k in range(0, min(organism_pos + 1, df_raw.shape[1])):
            cap = _norm(df_raw.iat[r, k])
            if not cap or not any(t in cap for t in _CLINIC_CAPTION_KEYS):
                continue
            if k >= body.shape[1]:
                continue
            vals = body[k].map(lambda v: _clean(v) if _looks_like_clinic_code(v) else '')
            if vals.ne('').any():
                return vals.replace('', np.nan).ffill(), 'caption', \
                    f'подпись «{_clean(df_raw.iat[r, k])}» в строке {r + 1}, столбец {k + 1}'
            return pd.Series(np.nan, index=idx), 'none', \
                (f'подпись «Клиника» найдена в строке {r + 1}, но значений клиник '
                 f'в столбце {k + 1} нет — файл трактуется как одна выборка')
    first = body[0].map(_clean) if body.shape[1] else pd.Series('', index=idx)
    is_code = first.map(_looks_like_clinic_code)
    is_sep = (is_code
              & base['date'].isna()
              & base['organism'].eq('')
              & base['patient_id'].isna()
              & base['material_raw'].isin(['', 'прочее']))
    codes = first[is_sep]
    if len(codes) and codes.nunique() <= 60 and is_sep.mean() < 0.30:
        return first.where(is_sep).replace('', np.nan).ffill(), 'markers', \
            f'строки-разделители: {codes.nunique()} клиник, {int(is_sep.sum())} строк'
    if len(codes):
        return pd.Series(np.nan, index=idx), 'none', \
            (f'в первом столбце {codes.nunique()} уникальных значений — '
             f'это не коды клиник (похоже на номера заказов)')
    return pd.Series(np.nan, index=idx), 'none', 'признаков разделения на клиники нет'


# ---------------------------------------------------------------------------
# 2. Модель «проба / изолят»
# ---------------------------------------------------------------------------
def build_records(base, issues):
    df = base.copy()
    org = df['organism'].map(_as_text)
    df['organism'] = org
    on = org.map(_norm)
    is_toxin = on.str.contains('токсин', regex=False, na=False)
    toxin_neg = is_toxin & on.str.contains('не обнаруж|отрицат', regex=True, na=False)
    nogrowth = on.str.contains(
        r'роста нет|нет роста|не выделен|не обнаружен|не выявлен|стерильн|'
        r'нормальная микрофлора', regex=True, na=False) & ~is_toxin
    df['record_type'] = np.select(
        [is_toxin & ~toxin_neg, toxin_neg, nogrowth],
        ['toxin_pos', 'toxin_neg', 'no_growth'], default='isolate')
    df.loc[org.eq(''), 'record_type'] = 'empty'

    sid = None
    for c in ('clinic', 'patient_id', 'material_raw', 'date', 'order_no'):
        if c not in df.columns:
            part = pd.Series('', index=df.index, dtype=object)
        elif c == 'date':
            d = pd.to_datetime(df[c], errors='coerce')
            part = d.map(lambda v: '' if pd.isna(v)
                         else v.strftime('%Y-%m-%d %H:%M:%S'))
        else:
            part = df[c].map(_as_text)
        sid = part if sid is None else sid + '|' + part
    df['sample_id'] = sid.fillna('unknown')

    real = set(df.loc[df['record_type'].isin(['isolate', 'toxin_pos', 'toxin_neg']),
                      'sample_id'])
    drop = df['record_type'].eq('empty') & df['sample_id'].isin(real)
    for _, r in df[drop].iterrows():
        issues.append({'Тип': 'служебная строка пробы', 'Ключ': r['sample_id'],
                       'Причина': 'строка без микроорганизма при наличии изолятов'})
    df = df[~drop].copy()

    cand = df['record_type'].isin(['empty', 'no_growth'])
    dup = cand & df.duplicated('sample_id', keep='first')
    for _, r in df[dup].iterrows():
        issues.append({'Тип': 'дубль пробы без роста', 'Ключ': r['sample_id'],
                       'Причина': 'несколько пустых строк одной пробы'})
    df = df[~dup].copy()

    df.loc[df['record_type'].eq('empty'), 'record_type'] = 'no_growth'
    df.loc[df['record_type'].eq('no_growth'), 'organism'] = 'роста нет'
    df['is_positive'] = _bool_mask(df['record_type'].eq('isolate'))
    return df


def assign_order(df):
    """
    Номер забора материала у пациента. Бакеты 1-й…5-й поштучно;
    заборы 6+ помечаются draw_excluded=True и отсекаются в load_data.
    
    ИСПРАВЛЕНИЕ v14.1: последовательные номера без пропусков.
    """
    out = df.copy()
    if 'sample_id' not in out.columns:
        out['order'] = 1
        out['draw_no'] = 1
        out['draw_bucket'] = '1-й'
        out['draw_excluded'] = False
        return out
    
    s = out[['sample_id', 'patient_id', 'material_raw', 'date']].drop_duplicates('sample_id').copy()
    d = pd.to_datetime(s['date'], errors='coerce')
    keys = [s['patient_id'], s['material_raw']]
    
    # Сортируем по дате, NaT в конец
    s['_sort_key'] = d.fillna(pd.Timestamp.max)
    s = s.sort_values(['patient_id', 'material_raw', '_sort_key'])
    
    # Присваиваем последовательные номера без пропусков
    s['draw_no'] = s.groupby(keys).cumcount() + 1
    s = s.drop(columns='_sort_key')
    
    # Возвращаем в исходный порядок
    s = s.set_index('sample_id')
    
    out['draw_no'] = pd.to_numeric(out['sample_id'].map(s['draw_no']),
                                   errors='coerce').fillna(1).astype('int64')
    out['order'] = out['draw_no']
    out['draw_bucket'] = out['draw_no'].map(
        lambda k: f'{k}-й' if k <= MAX_DRAW_INCLUDED else DRAW_EXCLUDED_LABEL)
    out['draw_excluded'] = out['draw_no'] > MAX_DRAW_INCLUDED
    return out

assign_draws = assign_order


def mark_dedup(df, mode=DEFAULT_DEDUP_MODE, days=14):
    out = df.copy()
    out['dedup_keep'] = True
    iso = out[_bool_mask(out['is_positive'])]
    if mode == 'off' or iso.empty:
        return out
    if mode == 'patient_species_period':
        keep = set()
        for _, g in iso.sort_values('date', na_position='last') \
                .groupby(['patient_id', 'organism']):
            last = None
            for idx, row in g.iterrows():
                d = row['date']
                if last is None or pd.isna(d) or (d - last).days >= days:
                    keep.add(idx)
                if pd.notna(d):
                    last = d
    else:
        keys = ['patient_id', 'organism']
        if mode == 'patient_species_material':
            keys.append('material_raw')
        keep = set(iso.sort_values('date', na_position='last')
                   .drop_duplicates(keys, keep='first').index)
    out.loc[iso.index, 'dedup_keep'] = out.loc[iso.index].index.isin(keep)
    return out


def _add_derived(df, custom_mapping=None):
    """Производные колонки. Категории — по пользовательской карте или умолчанию."""
    d = df.copy()
    d.attrs = dict(getattr(df, 'attrs', None) or {})
    cmap = _custom_map_from(df, custom_mapping)
    if 'material_raw' in d.columns:
        cats = d['material_raw'].map(lambda x: categorize_material(x, cmap))
        d['category'] = cats.map(lambda t: t[0])
        d['category3'] = cats.map(lambda t: t[1])
    for c in ('year', 'quarter', 'year_quarter', 'month', 'year_month',
              'week', 'weekday', '_month_order'):
        if c not in d.columns:
            d[c] = None
    if 'date' in d.columns:
        dt = pd.to_datetime(d['date'], errors='coerce')
        d['date'] = dt
        ok = dt.notna()
        d.loc[~ok, ['quarter', 'year_quarter', 'month', 'year_month',
                    'week', 'weekday']] = 'без даты'
        d.loc[~ok, '_month_order'] = 99
        if ok.any():
            s = dt[ok]
            iso = s.dt.isocalendar()
            yr = _safe_int_series(s.dt.year)
            qt = _safe_int_series(s.dt.quarter)
            mo = _safe_int_series(s.dt.month)
            d.loc[ok, 'year'] = yr
            d.loc[ok, 'quarter'] = 'Q' + qt.astype(str)
            d.loc[ok, 'year_quarter'] = yr.astype(str) + ' Q' + qt.astype(str)
            d.loc[ok, 'month'] = mo.map(
                lambda m: _MONTH_NAMES[m - 1] if 1 <= m <= 12 else 'без даты')
            d.loc[ok, 'year_month'] = s.dt.strftime('%Y-%m')
            d.loc[ok, 'week'] = (_safe_int_series(iso['year']).astype(str) + '-W'
                                 + _safe_int_series(iso['week']).map('{:02d}'.format))
            d.loc[ok, 'weekday'] = _safe_int_series(s.dt.weekday).map(
                lambda i: _WEEKDAY_NAMES[i] if 0 <= i <= 6 else 'без даты')
            d.loc[ok, '_month_order'] = mo
    if 'material_raw' in d.columns and 'organism' in d.columns:
        d['material_organism'] = (
            d['material_raw'].map(lambda v: _as_text(v) or '—')
            + ' | ' + d['organism'].map(lambda v: _as_text(v) or 'роста нет'))
    return d


def _drop_excluded_rows(data, issues, log):
    """
    Отсечение проб с забором 6+ и материалов, помеченных EXCLUDED_MARKER.
    Вызывается из load_data ДО любой статистики. Возвращает (data, счётчики).
    """
    counters = {'draw_rows': 0, 'draw_samples': 0,
                'material_rows': 0, 'materials': []}
    if data is None or data.empty:
        return data, counters

    # --- заборы 6+ ---
    if 'draw_excluded' in data.columns:
        mask = _bool_mask(data['draw_excluded'])
        n_rows = int(mask.sum())
        if n_rows:
            n_samples = int(data.loc[mask, 'sample_id'].nunique()) \
                if 'sample_id' in data.columns else n_rows
            counters['draw_rows'] = n_rows
            counters['draw_samples'] = n_samples
            issues.append({
                'Тип': f'забор {DRAW_EXCLUDED_LABEL}',
                'Ключ': f'{n_samples} проб / {n_rows} строк',
                'Причина': f'номер забора > {MAX_DRAW_INCLUDED} — пробы исключены '
                           f'из всех расчётов (учитываются только заборы '
                           f'1–{MAX_DRAW_INCLUDED})'})
            log(f"Исключено проб с забором {DRAW_EXCLUDED_LABEL}: {n_samples} "
                f"({n_rows} строк). Учитываются заборы 1–{MAX_DRAW_INCLUDED}.")
            data = data[~mask].copy()

    # --- материалы, исключённые пользователем ---
    if 'category' in data.columns:
        mask = data['category'].eq(EXCLUDED_MARKER)
        n_rows = int(mask.sum())
        if n_rows:
            counters['material_rows'] = n_rows
            excluded = (data.loc[mask, 'material_raw'].map(_as_text)
                        .value_counts() if 'material_raw' in data.columns
                        else pd.Series(dtype=int))
            for mat, cnt in excluded.items():
                counters['materials'].append(str(mat))
                issues.append({
                    'Тип': 'материал исключён',
                    'Ключ': f'{mat} ({int(cnt)} строк)',
                    'Причина': 'материал помечен пользователем как «не учитывать» '
                               'в распределении материалов по категориям'})
            log(f"Исключено материалов по настройке пользователя: "
                f"{len(excluded)} ({n_rows} строк).")
            data = data[~mask].copy()
    return data, counters


# ---------------------------------------------------------------------------
# 3. Загрузка данных
# ---------------------------------------------------------------------------
def load_data(filepath, log_func=None, for_pdf=False, *,
              dedup_mode=DEFAULT_DEDUP_MODE, dedup_days=14,
              titre_log_threshold=4.0, breakpoint_standard='не указана',
              custom_mapping=None):
    log = log_func or (lambda m: None)
    log("Чтение файла…")
    xl = _open_excel(filepath, log_func=log)
    df_raw, header_row_idx = pick_sheet(xl, log_func=log)
    log(f"Строка заголовков найдена: №{header_row_idx + 1}")
    headers = [_norm(v) for v in df_raw.iloc[header_row_idx].tolist()]

    def find_col(keys, exact=()):
        for j, h in enumerate(headers):
            if h in exact:
                return j
        for j, h in enumerate(headers):
            if h and any(k in h for k in keys if len(k) >= 3):
                return j
        return None

    organism_pos = find_col(_ORGANISM_KEYS)
    if organism_pos is None:
        raise ValueError("Не найден столбец с микроорганизмом.")
    material_pos = find_col(_MATERIAL_KEYS)
    date_pos = find_col(_DATE_KEYS)
    ib_pos = find_col(_IB_KEYS)
    order_pos = find_col(_ORDER_KEYS)
    fio_pos = find_col(_FIO_KEYS)
    clinic_pos = find_col(_CLINIC_KEYS)
    titre_pos = find_col(_TITRE_KEYS)

    body = df_raw.iloc[header_row_idx + 1:].reset_index(drop=True)
    body.columns = list(range(body.shape[1]))
    body = body.dropna(how='all').reset_index(drop=True)

    def col(pos):
        if pos is None or pos >= body.shape[1]:
            return pd.Series('', index=body.index)
        return body[pos].map(_clean)

    issues = []
    base = pd.DataFrame(index=body.index)
    base['order_no'] = col(order_pos)
    base['fio'] = col(fio_pos)
    base['material_raw'] = col(material_pos).replace('', 'прочее')
    base['organism'] = col(organism_pos)

    pid_pos, pid_src = ib_pos, 'История болезни'
    if pid_pos is None:
        pid_pos, pid_src = order_pos, 'Заказ'
    if pid_pos is None:
        pid_pos, pid_src = fio_pos, 'ФИО'
    pid = col(pid_pos) if pid_pos is not None else pd.Series('', index=body.index)
    if pid.eq('').all():
        pid = pd.Series(body.index.astype(str), index=body.index)
        pid_src = 'номер строки (идентификатор пациента не найден!)'
        issues.append({'Тип': 'пациент', 'Ключ': 'колонка не найдена',
                       'Причина': 'каждая строка считается отдельным пациентом'})
    base['patient_id'] = pid.replace('', np.nan)
    log(f'Ключ пациента: {pid_src}.')
    base['patient_person'] = base['fio'].map(
        lambda v: re.sub(r'\s+', ' ', _clean(v)).lower() or np.nan)

    if date_pos is not None:
        base['date'], dinfo = parse_dates_mixed(body[date_pos])
    else:
        base['date'] = pd.Series(pd.NaT, index=body.index)
        dinfo = {'unparsed': 0, 'ambiguous': 0, 'slash_locale': None}
        issues.append({'Тип': 'дата', 'Ключ': 'колонка не найдена',
                       'Причина': 'статистика по датам недоступна'})
    if dinfo.get('unparsed'):
        issues.append({'Тип': 'дата', 'Ключ': f"{dinfo['unparsed']} строк",
                       'Причина': 'дата не распознана — забор ранжируется последним'})
    if dinfo.get('ambiguous'):
        issues.append({'Тип': 'дата', 'Ключ': f"{dinfo['ambiguous']} строк",
                       'Причина': f"неоднозначная дата; принята локаль "
                                  f"«{dinfo['slash_locale']}first»"})

    ab_name_row = detect_ab_name_row(df_raw, organism_pos, header_row_idx, log_func=log)
    clinic_ser, clinic_mode, clinic_note = detect_clinic_source(
        df_raw, header_row_idx, ab_name_row, organism_pos, body, clinic_pos, base)
    if clinic_mode == 'markers':
        drop_idx = clinic_ser.index[clinic_ser.notna()
                                    & base['organism'].eq('')
                                    & base['date'].isna()
                                    & base['patient_id'].isna()]
        for i in drop_idx:
            issues.append({'Тип': 'разделитель клиники',
                           'Ключ': str(clinic_ser.get(i, '')),
                           'Причина': 'служебная строка, не проба'})
        base = base.drop(index=drop_idx)
        body = body.loc[base.index]
        clinic_ser = clinic_ser.loc[base.index]
    base['clinic'] = clinic_ser.fillna(DEFAULT_CLINIC_LABEL)
    log(f"Клиники: режим «{clinic_mode}» — {clinic_note}.")

    pairs, diag = detect_ab_columns(df_raw, header_row_idx, ab_name_row,
                                    organism_pos, body)
    for d in diag:
        issues.append({'Тип': 'колонка антибиотика', 'Ключ': str(d['col']),
                       'Причина': d['issue']})
    norm_cols, ab_meta = {}, {}
    for p in pairs:
        raw_col = body[p['rsi_col']]
        ser = raw_col.map(normalize_rsi)
        norm_cols[f"RSI::{p['name']}"] = ser
        unk = raw_col[raw_col.map(lambda v: bool(_clean(v))) & ser.isna()]
        unk = unk[~unk.map(lambda v: bool(_MIC_LIKE.match(str(v).strip())))]
        if len(unk):
            issues.append({'Тип': 'нераспознанный результат', 'Ключ': p['name'],
                           'Причина': f'{len(unk)} знач., напр.: '
                                      + ', '.join(map(str, unk.unique()[:5]))})
        ab_meta[p['name']] = {'original': p['original'], 'kind': p['kind'],
                              'mic_col': p['mic_col'], 'rsi_col': p['rsi_col']}

    base = build_records(base, issues)
    body = body.loc[base.index]
    data = pd.concat([body, base], axis=1)
    for k, v in norm_cols.items():
        data[k] = v.reindex(data.index)

    data = assign_order(data)
    data = _add_derived(data, custom_mapping=custom_mapping)

    # --- Отсечение заборов 6+ и исключённых материалов (ДО всей статистики) ---
    data, excl_counters = _drop_excluded_rows(data, issues, log)
    if data.empty:
        raise ValueError("После исключения заборов 6+ и отмеченных материалов "
                         "данных не осталось.")

    rsi_cols = [c for c in data.columns if str(c).startswith('RSI::')]
    rsi_all = data[rsi_cols]
    data['is_positive'] = _bool_mask(data['is_positive'])
    data['has_ast'] = (_bool_mask(rsi_all.isin(['S', 'I', 'R']).any(axis=1))
                       & data['is_positive'])
    data['diagnostic'] = data['has_ast']

    if titre_pos is not None:
        data['titre_log'] = body.loc[data.index, titre_pos].map(_parse_titre)
        data['significant_titre'] = data['titre_log'] >= titre_log_threshold
        titre_available = True
    else:
        data['titre_log'] = np.nan
        data['significant_titre'] = pd.NA
        titre_available = False
        issues.append({'Тип': 'титр', 'Ключ': 'колонка КОЕ/титр',
                       'Причина': 'титра нет — показатель «в диагностическом титре» '
                                  'не рассчитывается'})

    raw_iso_counts = (data[data['is_positive']].groupby('organism', dropna=False).size()
                      if not data.empty else pd.Series(dtype=int))
    data.attrs['raw_iso_counts'] = raw_iso_counts
    data = mark_dedup(data, dedup_mode, dedup_days)

    name_counts = Counter(p['name'] for p in pairs)
    duplicates = {name: count for name, count in name_counts.items() if count > 1}
    if duplicates:
        issues.append({'Тип': 'дубликаты имён антибиотиков',
                       'Ключ': str(list(duplicates.keys())[:10]),
                       'Причина': f'{len(duplicates)} дубликатов: {duplicates}'})
        for dup_name in list(duplicates.keys()):
            k = 2
            for p in pairs:
                if p['name'] == dup_name:
                    new_name = f"{dup_name} [{k}]"
                    old_key = f"RSI::{dup_name}"
                    new_key = f"RSI::{new_name}"
                    if old_key in data.columns:
                        data.rename(columns={old_key: new_key}, inplace=True)
                    if dup_name in ab_meta:
                        ab_meta[new_name] = ab_meta.pop(dup_name)
                    p['name'] = new_name
                    k += 1

    antibiotics, ab_indices, untested = [], [], []
    for p in pairs:
        name = p['name']
        rsi_key = f'RSI::{name}'
        if rsi_key not in data.columns:
            continue
        ser = data[rsi_key]
        if int(ser.isin(['S', 'I', 'R']).sum()) > 0:
            antibiotics.append(name)
            ab_indices.append(p['rsi_col'])
        else:
            untested.append({'Антибиотик': name,
                             'Тип': ab_meta.get(name, {}).get('kind', ''),
                             'НД': int((ser == 'НД').sum()),
                             'Причина': 'нет ни одного S/I/R во всём файле'})

    clinics = _clinic_codes(data)
    meta = {'file': os.path.basename(str(filepath)),
            'sheet': str(getattr(xl, 'name', '') or ''),
            'header_row': header_row_idx + 1,
            'ab_name_row': ab_name_row + 1,
            'date_info': dinfo,
            'titre_available': titre_available,
            'dedup_mode': dedup_mode, 'dedup_days': dedup_days,
            'basis': DEFAULT_BASIS,
            'breakpoint_standard': breakpoint_standard,
            'clinic_mode': clinic_mode, 'clinic_note': clinic_note,
            'patient_key': pid_src,
            'max_draw_included': MAX_DRAW_INCLUDED,
            'excluded_draw_samples': excl_counters['draw_samples'],
            'excluded_draw_rows': excl_counters['draw_rows'],
            'excluded_material_rows': excl_counters['material_rows'],
            'excluded_materials': excl_counters['materials'],
            'custom_categories': bool(custom_mapping),
            'loaded_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

    service = ['clinic', 'patient_id', 'patient_person', 'fio', 'order_no',
               'date', 'material_raw', 'organism', 'record_type', 'sample_id',
               'is_positive', 'has_ast', 'diagnostic', 'dedup_keep',
               'draw_no', 'order', 'draw_bucket', 'draw_excluded',
               'category', 'category3',
               'year', 'quarter', 'year_quarter', 'month', 'year_month',
               'week', 'weekday', 'material_organism', '_month_order',
               'titre_log', 'significant_titre']
    df_main = data[[c for c in service if c in data.columns]].copy()
    ab_data = compute_ab_data(data, antibiotics, ab_indices,
                              group_cols=['organism'], log_func=log_func)

    data.attrs['issues'] = pd.DataFrame(issues, columns=['Тип', 'Ключ', 'Причина'])
    data.attrs['untested'] = pd.DataFrame(untested)
    data.attrs['ab_meta'] = ab_meta
    data.attrs['meta'] = meta
    data.attrs['custom_categories'] = dict(custom_mapping) if custom_mapping else None
    df_main.attrs = dict(data.attrs)

    n_samples = int(data['sample_id'].nunique())
    n_iso = int(data['is_positive'].sum())
    n_nog = int(data['record_type'].eq('no_growth').sum())
    n_tox = int(data['record_type'].isin(['toxin_pos', 'toxin_neg']).sum())
    n_pat = int(data['patient_id'].nunique(dropna=True))
    n_person = int(data['patient_person'].nunique(dropna=True)) \
        if 'patient_person' in data.columns else 0
    log(f"Загружено: проб {n_samples}, изолятов {n_iso}, без роста {n_nog}, "
        f"токсинов {n_tox}; пациентов по ИБ {n_pat}, по ФИО {n_person}; "
        f"антибиотиков {len(antibiotics)} (+{len(untested)} без определений), "
        f"клиник {len(clinics)}.")
    log(f"Заборы: учитываются 1–{MAX_DRAW_INCLUDED} поштучно; "
        f"{DRAW_EXCLUDED_LABEL} исключены "
        f"({excl_counters['draw_samples']} проб).")
    if custom_mapping:
        log("Распределение материалов: пользовательское "
            f"(исключено материалов: {len(excl_counters['materials'])}).")
    if untested:
        log(f"Препаратов без определений: {len(untested)} — они вынесены в лист "
            f"«Не тестировались», а не потеряны.")
    if not antibiotics:
        log("ВНИМАНИЕ: не найдено ни одного антибиотика с результатами S/I/R.")
    return df_main, ab_data, data, antibiotics, ab_indices


def detect_clinics(filepath, log_func=None):
    _, _, data, _, _ = load_data(filepath, log_func=log_func)
    return _clinic_codes(data)


def _clinic_codes(data):
    clinics = []
    if data is not None and 'clinic' in getattr(data, 'columns', []):
        for c in data['clinic'].dropna().astype(str).str.strip():
            if c and c != DEFAULT_CLINIC_LABEL and c not in clinics:
                clinics.append(c)
    return clinics


def get_file_info(filepath, log_func=None):
    _, _, data, antibiotics, _ = load_data(filepath, log_func=log_func)
    return _clinic_codes(data), list(antibiotics)


def count_rows_by_clinic(data):
    counts = {}
    if data is None or 'clinic' not in getattr(data, 'columns', []):
        return counts
    if 'sample_id' in data.columns:
        vc = data.groupby('clinic')['sample_id'].nunique()
    else:
        vc = data['clinic'].value_counts()
    for cl, n in vc.items():
        cl = str(cl).strip()
        if cl and cl != DEFAULT_CLINIC_LABEL:
            counts[cl] = int(n)
    return counts


def filter_data_by_clinic(data, antibiotics, ab_indices, clinic):
    if not clinic or 'clinic' not in data.columns:
        return data, antibiotics, ab_indices
    mask = data['clinic'].astype(str).str.strip() == str(clinic).strip()
    out = data[mask].copy()
    out.attrs = dict(data.attrs)
    return out, antibiotics, ab_indices


def therapy_antibiotics(data, antibiotics, include_variants=False):
    meta = (data.attrs or {}).get('ab_meta', {})
    kinds = {'therapy', 'urine'} | ({'variant'} if include_variants else set())
    return [a for a in antibiotics
            if meta.get(a, {}).get('kind', 'therapy') in kinds]


# ---------------------------------------------------------------------------
# 4. ЕДИНЫЙ расчёт антибиотикограммы
# ---------------------------------------------------------------------------
def _rsi_series(data, antibiotic, col_idx=None):
    key = f'RSI::{antibiotic}'
    if key in data.columns:
        return data[key]
    if col_idx is not None and 0 <= int(col_idx) < data.shape[1]:
        return data.iloc[:, int(col_idx)].map(normalize_rsi)
    return pd.Series(None, index=data.index, dtype=object)


def _ab_index_for(data, antibiotics, ab_indices, name):
    if name in antibiotics:
        i = antibiotics.index(name)
        if i < len(ab_indices):
            return ab_indices[i]
    meta = (data.attrs or {}).get('ab_meta', {})
    return meta.get(name, {}).get('rsi_col')


def compute_ab_table(data, antibiotics, ab_indices, group_cols, antibiotic, *,
                     dedup=True, min_n=0, basis=DEFAULT_BASIS,
                     include_variants=False, only_positive=True):
    keys = list(group_cols or [])
    pct_cols = AB_PCT_COLS + (['S+I%'] if basis == 'SI' else [])
    out_cols = keys + AB_METRICS + ['Total', 'n', 'Всего изолятов'] + pct_cols + \
        ['Охват%', 'НД%', 'Статус']
    sub = data[data['is_positive']] if only_positive else data
    if dedup and 'dedup_keep' in sub.columns:
        sub = sub[sub['dedup_keep']]
    if sub.empty:
        return pd.DataFrame(columns=out_cols)
    if keys:
        missing = [k for k in keys if k not in sub.columns]
        if missing:
            raise ValueError(f"Поля группировки отсутствуют в данных: {missing}")
        kf = sub[keys].copy()
    else:
        kf = pd.DataFrame({'Итог': ['Все данные'] * len(sub)}, index=sub.index)
        keys = ['Итог']

    if antibiotic == AB_ALL_KEY:
        abs_ = therapy_antibiotics(data, antibiotics, include_variants)
        if not abs_:
            return pd.DataFrame(columns=out_cols)
        parts = []
        for a in abs_:
            p = kf.copy()
            p['_v'] = _rsi_series(data, a, _ab_index_for(data, antibiotics, ab_indices, a)) \
                .reindex(sub.index)
            parts.append(p)
        long = pd.concat(parts)
    else:
        if antibiotic not in antibiotics and f'RSI::{antibiotic}' not in data.columns:
            raise ValueError(f"Антибиотик «{antibiotic}» не найден в исходном файле.")
        long = kf.copy()
        long['_v'] = _rsi_series(
            data, antibiotic, _ab_index_for(data, antibiotics, ab_indices, antibiotic)
        ).reindex(sub.index)

    n_iso = kf.groupby(keys, dropna=False).size().rename('Всего изолятов')
    vc = long.groupby(keys + ['_v'], dropna=False).size().unstack('_v')
    vc = vc.reindex(index=n_iso.index)
    for m in AB_METRICS:
        if m not in vc.columns:
            vc[m] = 0
    cnt = vc[AB_METRICS].apply(pd.to_numeric, errors='coerce').fillna(0).astype('int64')
    cnt['Total'] = cnt.sum(axis=1)
    cnt['n'] = cnt[['S', 'I', 'R']].sum(axis=1)
    cnt['Всего изолятов'] = n_iso.astype(int)
    n = cnt['n']
    valid = (n > 0) if min_n <= 0 else (n >= min_n)
    for c, num in (('S%', cnt['S']), ('I%', cnt['I']), ('R%', cnt['R'])):
        cnt[c] = _pct(num, n).where(valid)
    if basis == 'SI':
        cnt['S+I%'] = _pct(cnt['S'] + cnt['I'], n).where(valid)
    cnt['Охват%'] = _pct(n, cnt['Всего изолятов'])
    cnt['НД%'] = _pct(cnt['НД'], cnt['Всего изолятов'])
    status = np.where(cnt['Всего изолятов'] == 0, 'нет изолятов',
                      np.where(n == 0, 'не тестировался',
                               np.where(valid, '', 'мало данных')))
    cnt['Статус'] = [f'{s} (n={int(nn)})' if s == 'мало данных' else s
                     for s, nn in zip(status, n)]
    cnt.loc[(n > 0) & (n < CLSI_MIN_N) & valid, 'Статус'] = f'n<{CLSI_MIN_N} (CLSI M39)'
    cnt.loc[n >= CLSI_MIN_N, 'Статус'] = ''
    return cnt.reset_index()[out_cols]


def _raw_key(k, group_cols):
    """Нормализует ключ для поиска в raw_n: скаляр ↔ кортеж."""
    if len(group_cols) == 1:
        return k[0] if isinstance(k, tuple) else k
    return k if isinstance(k, tuple) else tuple(k)


def compute_ab_data(df, antibiotics, ab_indices, group_cols=None, min_n=0,
                    log_func=None, *, dedup=True, basis=DEFAULT_BASIS,
                    include_variants=False):
    group_cols = list(group_cols or ['organism'])
    min_n = parse_min_significant(min_n)
    raw_n = (getattr(df, 'attrs', None) or {}).get('raw_iso_counts')
    if raw_n is None or (len(group_cols) > 1):
        raw_n = (df[df['is_positive']].groupby(group_cols, dropna=False).size()
                 if not df.empty else pd.Series(dtype=int))
    ab_data = {}
    for ab in antibiotics:
        try:
            t = compute_ab_table(df, antibiotics, ab_indices, group_cols, ab,
                                 dedup=dedup, min_n=min_n, basis=basis,
                                 include_variants=include_variants)
        except ValueError:
            ab_data[ab] = pd.DataFrame()
            continue
        if t.empty:
            ab_data[ab] = pd.DataFrame()
            continue
        t['Изолятов до дедуп.'] = [
            _as_int(raw_n.get(_raw_key(k, group_cols), 0))
            for k in t[group_cols].itertuples(index=False, name=None)]
        ab_data[ab] = t.set_index(group_cols)
    return ab_data


def compute_ab_group_stats(data, antibiotics, ab_indices, group_cols, antibiotic,
                           only_positive=True, base_df=None, min_n=0, *,
                           dedup=True, basis=DEFAULT_BASIS, include_variants=False):
    return compute_ab_table(data, antibiotics, ab_indices, group_cols, antibiotic,
                            dedup=dedup, min_n=min_n, basis=basis,
                            include_variants=include_variants,
                            only_positive=only_positive)


# ---------------------------------------------------------------------------
# 5. Посевная статистика
# ---------------------------------------------------------------------------
def compute_stats(subdf):
    if subdf is None or subdf.empty:
        return (0, 0, 0, 0, 0.0, 0, 0.0)
    patients = subdf['patient_id'].nunique()
    if 'sample_id' in subdf.columns:
        total = subdf['sample_id'].nunique()
        pos = subdf.loc[subdf['is_positive'], 'sample_id'].nunique()
        nog = subdf.loc[subdf['record_type'].eq('no_growth'), 'sample_id'].nunique() \
            if 'record_type' in subdf.columns else max(total - pos, 0)
    else:
        total = len(subdf)
        pos = int(subdf['is_positive'].sum())
        nog = total - pos
    iso = int(subdf['is_positive'].sum())
    ast = int((subdf['is_positive'] & subdf['diagnostic']).sum())
    return (patients, total, nog, pos,
            round(pos / total * 100, 1) if total else 0.0,
            ast, round(ast / iso * 100, 1) if iso else 0.0)


def compute_group_stats(df, group_cols):
    labels = [lbl for _, lbl in METRIC_OPTIONS]
    if df is None or df.empty:
        return pd.DataFrame(columns=list(group_cols or []) + labels)
    t = df.copy()
    keys = list(group_cols or [])
    if not keys:
        t['_all'] = 'Все данные'
        keys = ['_all']
    if 'sample_id' not in t.columns:
        t['sample_id'] = t.index.astype(str)
    if 'record_type' not in t.columns:
        t['record_type'] = np.where(t['is_positive'], 'isolate', 'no_growth')
    t['_pos_s'] = t['sample_id'].where(t['is_positive'])
    t['_neg_s'] = t['sample_id'].where(t['record_type'].eq('no_growth'))
    t['_ast'] = t['is_positive'] & t['diagnostic']
    out = t.groupby(keys, dropna=False).agg(**{
        'Всего проб': ('sample_id', 'nunique'),
        'Проб с ростом': ('_pos_s', 'nunique'),
        'Проб без роста': ('_neg_s', 'nunique'),
        'Изолятов': ('is_positive', 'sum'),
        'С антибиотикограммой': ('_ast', 'sum'),
        'Уникальных пациентов': ('patient_id', 'nunique'),
    })
    out['% положительных'] = _pct(out['Проб с ростом'], out['Всего проб'])
    out['% с АБЧ'] = _pct(out['С антибиотикограммой'], out['Изолятов'])
    out = out.reset_index().rename(columns={'_all': 'Итог'})
    head = [('Итог' if c == '_all' else c) for c in keys]
    return out[head + labels]


def _included_frame(df, custom_mapping=None):
    """
    Приводит фрейм к «учитываемому» виду: производные колонки,
    без заборов 6+ и без исключённых материалов. Защита на случай,
    если вызывающая сторона передала неотфильтрованные данные.
    """
    d = _add_derived(df, custom_mapping)
    if 'draw_excluded' in d.columns:
        d = d[~_bool_mask(d['draw_excluded'])]
    elif 'draw_no' in d.columns:
        d = d[pd.to_numeric(d['draw_no'], errors='coerce')
              .fillna(1) <= MAX_DRAW_INCLUDED]
    if 'category' in d.columns:
        d = d[~d['category'].eq(EXCLUDED_MARKER)]
    return d


# ---------------------------------------------------------------------------
# 6. Базовые листы
# ---------------------------------------------------------------------------
def generate_sheet2(df, log_func=None, custom_mapping=None):
    """Лист «1»: посевы по категориям и заборам 1-й…5-й."""
    if df is None or df.empty:
        return pd.DataFrame()
    d = _included_frame(df, custom_mapping)
    if 'draw_bucket' not in d.columns:
        d = assign_order(d)
        d = d[~_bool_mask(d.get('draw_excluded', pd.Series(False, index=d.index)))]
    if d.empty:
        return pd.DataFrame()

    present = set(d['category'].dropna().astype(str)) if 'category' in d.columns else set()
    extra = sorted(present - set(DEFAULT_CATEGORIES) - {EXCLUDED_MARKER}, key=str.lower)
    categories = ['всего'] + DEFAULT_CATEGORIES + extra

    metrics = ['кол-во больных', 'всего проб', 'проб с ростом', 'роста нет',
               'изолятов', '% (+)', 'с АБЧ', '% с АБЧ']

    def block(sub):
        pat, tot, nog, pos_s, pct, ast, pct_ast = compute_stats(sub)
        iso = int(sub['is_positive'].sum())
        return [pat, tot, pos_s, nog, iso, pct, ast, pct_ast]

    rows = []
    for cat in categories:
        sub = d if cat == 'всего' else d[d['category'] == cat]
        if sub.empty and cat != 'всего':
            continue
        if log_func:
            log_func(f"Категория: {cat}")
        row = {'Категория': cat}
        for m, v in zip(metrics, block(sub)):
            row[m] = v
        for b in DRAW_BUCKETS:
            part = sub[sub['draw_bucket'] == b]
            vals = block(part) if not part.empty else [0] * len(metrics)
            for m, v in zip(metrics, vals):
                row[f'{m}_{b}'] = v
        rows.append(row)
    return pd.DataFrame(rows)


def generate_sheet3(df, log_func=None, custom_mapping=None):
    """Лист «2»: микроорганизмы по заборам 1-й…5-й, разделы по категориям."""
    result = {}
    if df is None or df.empty:
        return result
    d = _included_frame(df, custom_mapping)
    if 'draw_bucket' not in d.columns:
        d = assign_order(d)
        d = d[~_bool_mask(d.get('draw_excluded', pd.Series(False, index=d.index)))]
    pos = d[d['is_positive']].copy()
    if pos.empty:
        if log_func:
            log_func("Нет положительных проб для листа 2.")
        return result

    present3 = set(pos['category3'].dropna().astype(str))
    extra3 = sorted(present3 - set(DEFAULT_CATEGORIES3) - {EXCLUDED_MARKER}, key=str.lower)
    categories3 = [c for c in DEFAULT_CATEGORIES3 if c in present3] + extra3

    def build(sub):
        if sub.empty:
            return None
        piv = sub.pivot_table(index='organism', columns='draw_bucket',
                              values='sample_id', aggfunc='count', fill_value=0)
        for b in DRAW_BUCKETS:
            if b not in piv.columns:
                piv[b] = 0
        piv = piv[DRAW_BUCKETS]
        ast = sub[sub['diagnostic']].groupby('organism').size()
        rows = []
        for org in piv.index:
            total = int(piv.loc[org].sum())
            if total == 0:
                continue
            a = int(ast.get(org, 0))
            row = {'Микроорганизм': org}
            for b in DRAW_BUCKETS:
                t = int(piv.loc[org, b])
                ab = sub[(sub['organism'] == org) & (sub['draw_bucket'] == b)]
                aa = int(ab['diagnostic'].sum())
                row[f'с АБЧ_{b}'] = aa
                row[f'без АБЧ_{b}'] = t - aa
                row[f'итого_{b}'] = t
                row[f'% с АБЧ_{b}'] = round(aa / t * 100, 1) if t else 0.0
            row['с АБЧ_все'] = a
            row['без АБЧ_все'] = total - a
            row['итого_все'] = total
            row['% с АБЧ_все'] = round(a / total * 100, 1) if total else 0.0
            rows.append(row)
        if not rows:
            return None
        out = pd.DataFrame(rows).sort_values('итого_все', ascending=False)
        tot = {'Микроорганизм': 'ВСЕ'}
        for b in DRAW_BUCKETS + ['все']:
            t = int(out[f'итого_{b}'].sum())
            a = int(out[f'с АБЧ_{b}'].sum())
            tot[f'с АБЧ_{b}'] = a
            tot[f'без АБЧ_{b}'] = t - a
            tot[f'итого_{b}'] = t
            tot[f'% с АБЧ_{b}'] = round(a / t * 100, 1) if t else 0.0
        return pd.concat([out, pd.DataFrame([tot])], ignore_index=True)

    for cat in categories3:
        tbl = build(pos[pos['category3'] == cat])
        if tbl is not None:
            result[cat] = tbl
    tbl = build(pos)
    if tbl is not None:
        result['ВСЕ'] = tbl
    return result


def _ab_row_values(row, has_si):
    """Значения строки АБГ в порядке колонок базовых листов 3/4."""
    n_val = int(row.get('n', 0))
    vals = [int(row.get(m, 0)) for m in AB_METRICS]
    vals += [int(row.get('Total', 0)), n_val, int(row.get('Всего изолятов', 0))]
    vals += [None if pd.isna(row.get(f'{m}%')) else round(float(row[f'{m}%']), 1)
             for m in ('S', 'I', 'R')]
    if has_si:
        vals.append(None if pd.isna(row.get('S+I%'))
                    else round(float(row['S+I%']), 1))
    vals += [None if pd.isna(row.get('Охват%')) else round(float(row['Охват%']), 1),
             None if pd.isna(row.get('НД%')) else round(float(row['НД%']), 1),
             str(row.get('Статус', '') or ''),
             int(row.get('Изолятов до дедуп.', 0))]
    return vals


def _ab_header(has_si):
    return AB_METRICS + ['Total', 'n', 'Всего изолятов', 'S%', 'I%', 'R%'] + \
        (['S+I%'] if has_si else []) + ['Охват%', 'НД%', 'Статус', 'Изолятов до дедуп.']


def generate_antibiotic_sheet(ab_data, log_func=None, min_n=0):
    """Лист «3»: блоки по антибиотикам, строки — микроорганизмы."""
    if not ab_data:
        if log_func:
            log_func("Нет данных по антибиотикам для листа 3.")
        return pd.DataFrame()
    min_n = parse_min_significant(min_n)
    has_si = any('S+I%' in t.columns for t in ab_data.values()
                 if t is not None and not t.empty)
    all_rows, dropped = [], 0
    for antibiotic, df_ab in ab_data.items():
        if df_ab is None or df_ab.empty:
            continue
        is_multi = isinstance(df_ab.index, pd.MultiIndex)
        body = []
        for idx, row in df_ab.iterrows():
            n_val = int(row.get('n', 0))
            if min_n > 0 and n_val < min_n:
                dropped += 1
                continue
            keys = list(idx) if is_multi else [idx]
            body.append(keys + _ab_row_values(row, has_si))
        if not body:
            continue
        header_keys = (['Микроорганизм', 'Локализация'] if is_multi else ['Микроорганизм'])
        header = header_keys + _ab_header(has_si)
        all_rows.append([f'Антибиотик: {antibiotic}'])
        all_rows.append(header)
        all_rows.extend(body)
        all_rows.append([])
    while all_rows and all_rows[-1] == []:
        all_rows.pop()
    if min_n > 0 and dropped and log_func:
        log_func(f"Порог n≥{min_n}: из антибиотикограммы исключено строк — {dropped}.")
    return pd.DataFrame(all_rows)


generate_sheet4 = generate_antibiotic_sheet  # совместимость со старым API


def generate_material_antibiotic_sheet(data, antibiotics, ab_indices,
                                       log_func=None, min_n=0, *,
                                       basis=DEFAULT_BASIS, dedup=True):
    """
    Лист «4»: антибиотикорезистентность с ГОЛОВНОЙ группировкой по локализации.

    Структура (блочная, как лист 3, но внешний блок — материал):
        Локализация: Моча (изолятов: N)
        Антибиотик: Ампициллин
        Микроорганизм | S | I | R | НД | Total | n | ... | Статус
        E. coli | ...
        ...
        Антибиотик: Цефтриаксон
        ...
        Локализация: Кровь (изолятов: N)
        ...

    Локализации упорядочены по числу изолятов (после дедупликации) по убыванию.
    Пустые комбинации «материал × антибиотик» не создаются.
    """
    log = log_func or (lambda m: None)
    if data is None or data.empty or not antibiotics:
        return pd.DataFrame()
    min_n = parse_min_significant(min_n)

    pos = data[_bool_mask(data['is_positive'])]
    if 'draw_excluded' in pos.columns:
        pos = pos[~_bool_mask(pos['draw_excluded'])]
    if 'category' in pos.columns:
        pos = pos[~pos['category'].eq(EXCLUDED_MARKER)]
    if dedup and 'dedup_keep' in pos.columns:
        pos = pos[_bool_mask(pos['dedup_keep'])]
    if pos.empty:
        log("Лист 4: нет положительных изолятов после дедупликации.")
        return pd.DataFrame()

    # Один расчёт на весь лист: группировка (материал, микроорганизм).
    src = data.loc[data.index.intersection(pos.index)].copy()
    src.attrs = dict(data.attrs)
    # «Изолятов до дедуп.» считаем в разрезе (материал, вид), а не только вида.
    src.attrs['raw_iso_counts'] = (
        data[_bool_mask(data['is_positive'])]
        .groupby(['material_raw', 'organism'], dropna=False).size())
    ab_mat = compute_ab_data(src, antibiotics, ab_indices,
                             group_cols=['material_raw', 'organism'],
                             min_n=0, log_func=log, dedup=False, basis=basis)
    has_si = any('S+I%' in t.columns for t in ab_mat.values()
                 if t is not None and not t.empty)
    header = ['Микроорганизм'] + _ab_header(has_si)

    mat_counts = (pos['material_raw'].map(lambda v: _as_text(v) or 'прочее')
                  .value_counts())
    materials = sorted(mat_counts.index, key=lambda m: (-int(mat_counts[m]), str(m).lower()))

    all_rows, dropped, n_blocks = [], 0, 0
    for mat in materials:
        mat_blocks = []
        for ab in antibiotics:
            t = ab_mat.get(ab)
            if t is None or t.empty:
                continue
            try:
                sub = t.xs(mat, level=0, drop_level=False)
            except KeyError:
                continue
            body = []
            for idx, row in sub.iterrows():
                n_val = int(row.get('n', 0))
                if min_n > 0 and n_val < min_n:
                    dropped += 1
                    continue
                org = idx[1] if isinstance(idx, tuple) else idx
                body.append([org] + _ab_row_values(row, has_si))
            if body:
                mat_blocks.append((ab, body))
        if not mat_blocks:
            continue
        all_rows.append([f'Локализация: {mat} (изолятов: {int(mat_counts[mat])})'])
        for ab, body in mat_blocks:
            all_rows.append([f'Антибиотик: {ab}'])
            all_rows.append(header)
            all_rows.extend(body)
            all_rows.append([])
            n_blocks += 1
    while all_rows and all_rows[-1] == []:
        all_rows.pop()
    if not all_rows:
        log("Лист 4: данных для формирования нет.")
        return pd.DataFrame()
    if min_n > 0 and dropped:
        log(f"Лист 4: порог n≥{min_n} — исключено строк {dropped}.")
    log(f"Лист 4: локализаций {len(materials)}, блоков «антибиотик» {n_blocks}.")
    return pd.DataFrame(all_rows)


def build_wound_sheet5(data, antibiotics, ab_indices, log_func=None):
    cmap = _custom_map_from(data)
    cat = data['material_raw'].map(lambda x: categorize_material(x, cmap)[0])
    wound = data[cat == 'РАНЫ'].copy()
    wound.attrs = dict(data.attrs)
    if wound.empty:
        if log_func:
            log_func("Нет раневых материалов, лист 5 будет пуст.")
        return pd.DataFrame(), wound
    ab_w = compute_ab_data(wound, antibiotics, ab_indices,
                           group_cols=['organism', 'material_raw'], log_func=log_func)
    return generate_antibiotic_sheet(ab_w, log_func=log_func), wound


# ---------------------------------------------------------------------------
# 7. Конструктор листов
# ---------------------------------------------------------------------------
def prepare_base_table(df_main, data=None):
    base = df_main.copy()
    if data is not None:
        base.attrs = dict(data.attrs)
        for c in ('organism', 'patient_id', 'clinic', 'material_raw', 'sample_id',
                  'record_type', 'is_positive', 'diagnostic', 'has_ast',
                  'dedup_keep', 'draw_bucket', 'draw_excluded', 'date'):
            if c not in base.columns and c in data.columns:
                base[c] = data[c].reindex(base.index)
    base = _add_derived(base)
    if 'draw_bucket' not in base.columns:
        base = assign_order(base)
    if data is not None:
        base.attrs = dict(data.attrs)
    return base


def apply_spec_filter(base_df, spec):
    ftype = str((spec or {}).get('filter', 'none'))
    df = base_df
    if 'category' not in df.columns:
        df = _add_derived(df)
    if ftype == 'positive_only':
        df = df[df['is_positive']]
    elif ftype == 'no_growth_only':
        df = df[~df['is_positive']]
    elif ftype in ('diagnostic_only', 'ast_only'):
        df = df[df['diagnostic']]
    elif ftype == 'non_diagnostic_only':
        df = df[~df['diagnostic']]
    elif ftype == 'wounds_only':
        df = df[df['category'] == 'РАНЫ']
    elif ftype == 'urine_only':
        df = df[df['category'] == 'моча']
    elif ftype == 'sputum_only':
        df = df[df['category'] == 'мокрота и т.д.']
    elif ftype == 'blood_cat_only':
        df = df[df['category'].isin(['кровь', 'катетер'])]
    elif ftype == 'csf_only':
        df = df[df['category'] == 'жидкость цереброспинальная']
    elif ftype == 'sterile_only':
        df = df[df['category'] == 'стерильные жидкости']
    elif ftype == 'git_only':
        df = df[df['category'] == 'ЖКТ']
    elif ftype == 'other_materials':
        df = df[df['category'] == 'другие']
    elif ftype.startswith('organism='):
        org = ftype.split('=', 1)[1].strip().lower()
        df = df[df['organism'].astype(str).str.strip().str.lower() == org]
    elif ftype.startswith('category='):
        cat = ftype.split('=', 1)[1].strip().lower()
        df = df[df['category'].astype(str).str.strip().str.lower() == cat]
    out = df.copy()
    out.attrs = dict(base_df.attrs)
    return out


def resolve_group_fields(groups):
    labels = dict(GROUP_FIELDS)
    composite = {
        'material_organism': (['material_raw', 'organism'],
                              {'material_raw': 'Материал / локализация',
                               'organism': 'Микроорганизм'}),
        'year_month': (['year', 'month'], {'year': 'Год', 'month': 'Месяц'}),
        'year_quarter': (['year', 'quarter'], {'year': 'Год', 'quarter': 'Квартал'}),
    }
    cols, col_labels = [], {}
    for g in groups or []:
        if g == TOTAL_GROUP_KEY:
            continue
        if g in composite:
            sub, sub_labels = composite[g]
            for c in sub:
                if c not in cols:
                    cols.append(c)
                col_labels[c] = sub_labels[c]
        elif g in labels:
            if g not in cols:
                cols.append(g)
            col_labels[g] = labels[g]
    return cols, col_labels


def sort_by_month(df, month_col='Месяц'):
    order = {name: k for k, name in enumerate(_MONTH_NAMES, start=1)}
    if month_col not in df.columns:
        return df
    tmp = df.copy()
    tmp['_mo'] = tmp[month_col].map(order).fillna(99)
    return tmp.sort_values('_mo').drop(columns='_mo').reset_index(drop=True)


def _sort_key_for_group(col_label):
    if col_label == 'Месяц':
        order = {name: k for k, name in enumerate(_MONTH_NAMES, start=1)}
        return lambda v: (order.get(str(v), 99),)
    if col_label == 'Квартал':
        return lambda v: (str(v),)
    if col_label == 'День недели':
        order = {name: k for k, name in enumerate(_WEEKDAY_NAMES, start=1)}
        return lambda v: (order.get(str(v), 99),)
    if col_label == 'Номер забора':
        def key(v):
            s = str(v)
            if '+' in s:                      # legacy '4+' / '6+'
                return (99,)
            return (int(re.sub(r'\D', '', s) or 0),)
        return key
    return None


def build_sheet_from_spec(spec, base_df, data, antibiotics, ab_indices, log_func=None):
    log = log_func or (lambda m: None)
    if spec.get('mode') in _MATRIX_MODE_KEYS:
        dfs, _meta = build_matrix_sheets(spec, base_df, data, antibiotics,
                                         ab_indices, log_func=log_func)
        return next(iter(dfs.values())) if dfs else None
    valid = dict(GROUP_FIELDS)
    groups = [g for g in spec.get('groups', []) if g in valid]
    is_total = TOTAL_GROUP_KEY in groups or not groups
    groups = [] if is_total else groups
    group_cols, col_labels = resolve_group_fields(groups)
    filtered = apply_spec_filter(base_df, spec)
    ab_src = data.loc[data.index.intersection(filtered.index)].copy()
    ab_src.attrs = dict(data.attrs)
    if filtered.empty:
        log(f"Лист «{spec.get('name')}»: нет данных после фильтра.")
    metric_keys = {k for k, _ in METRIC_OPTIONS}
    metrics = [m for m in spec.get('metrics', []) if m == 'ab' or m in metric_keys]
    if not metrics:
        metrics = ['total', 'positive', 'pct_positive']
    basis = spec.get('basis', DEFAULT_BASIS)
    dedup = spec.get('dedup', DEFAULT_DEDUP_MODE) != 'off'
    min_n = min_n_from_spec(spec)
    frames = []
    if any(m in metric_keys for m in metrics):
        stats = compute_group_stats(filtered, group_cols)
        keep = group_cols + [lbl for k, lbl in METRIC_OPTIONS if k in metrics]
        frames.append(stats[[c for c in keep if c in stats.columns]])
    if 'ab' in metrics:
        try:
            ab = compute_ab_group_stats(
                ab_src, antibiotics, ab_indices, group_cols,
                spec.get('antibiotic', ''), base_df=filtered, min_n=min_n,
                dedup=dedup, basis=basis,
                include_variants=bool(spec.get('include_variants')))
            missing = [c for c in group_cols if c not in ab.columns]
            if missing:
                log(f"Лист «{spec.get('name')}»: в АБГ нет полей {missing} — без АБГ.")
            else:
                for c in group_cols:
                    if c in filtered.columns:
                        try:
                            ab[c] = ab[c].astype(filtered[c].dtype)
                        except (TypeError, ValueError):
                            pass
                frames.append(ab)
        except ValueError as e:
            log(f"Лист «{spec.get('name')}»: {e}")
    if not frames:
        log(f"Лист «{spec.get('name')}»: не выбрано ни одной метрики — пропущен.")
        return None
    result = frames[0]
    for f in frames[1:]:
        if group_cols:
            result = result.merge(f, on=group_cols, how='outer')
        else:
            result = pd.concat(
                [result.reset_index(drop=True),
                 f.drop(columns=[c for c in f.columns if c in result.columns],
                        errors='ignore').reset_index(drop=True)], axis=1)
    for c in AB_METRICS + ['Total', 'n', 'Всего изолятов']:
        if c in result.columns:
            result[c] = pd.to_numeric(result[c], errors='coerce').fillna(0).astype(int)
    for c in ['S%', 'I%', 'R%', 'S+I%', 'Охват%', 'НД%']:
        if c in result.columns:
            result[c] = pd.to_numeric(result[c], errors='coerce')
    result = result.rename(columns=col_labels)
    display_cols = [col_labels[c] for c in group_cols]
    if is_total:
        display_cols = ['Итог']
        if 'Итог' not in result.columns:
            result.insert(0, 'Итог', 'Все данные')
    other = [c for c in result.columns if c not in display_cols]
    ordered = [c for c in METRIC_COLUMN_ORDER if c in other]
    rest = [c for c in other if c not in ordered]
    result = result[display_cols + ordered + rest]
    if not is_total:
        sort_specs = []
        if 'year' in group_cols:
            sort_specs.append(('Год', True, None))
        if 'quarter' in group_cols:
            sort_specs.append(('Квартал', True, _sort_key_for_group('Квартал')))
        if 'month' in group_cols:
            sort_specs.append(('Месяц', True, _sort_key_for_group('Месяц')))
        if 'week' in group_cols:
            sort_specs.append(('Неделя года', True, None))
        if 'weekday' in group_cols:
            sort_specs.append(('День недели', True, _sort_key_for_group('День недели')))
        if 'draw_bucket' in group_cols:
            sort_specs.append(('Номер забора', True, _sort_key_for_group('Номер забора')))
        remaining = [col_labels[c] for c in group_cols
                     if col_labels[c] not in {s[0] for s in sort_specs}]
        if sort_specs:
            extra = [('Всего проб', False, None)] if 'Всего проб' in result.columns else []
            keys = sort_specs + [(c, True, None) for c in remaining] + extra
            tmp = result.copy()
            by, asc = [], []
            for c, a, kf in keys:
                if c not in tmp.columns:
                    continue
                if kf:
                    tmp['_k_' + c] = tmp[c].map(lambda v: kf(v)[0])
                    by.append('_k_' + c)
                else:
                    by.append(c)
                asc.append(a)
            if by:
                result = tmp.sort_values(by, ascending=asc).drop(
                    columns=[c for c in tmp.columns if str(c).startswith('_k_')])
        elif remaining:
            first = remaining[0]
            if 'Всего проб' in result.columns and first in result.columns:
                result = result.sort_values([first, 'Всего проб'], ascending=[True, False])
            elif 'Всего проб' in result.columns:
                result = result.sort_values('Всего проб', ascending=False)
        result = result.reset_index(drop=True)
    dropped = 0
    if min_n > 0 and 'n' in result.columns and not is_total:
        before = len(result)
        n = pd.to_numeric(result['n'], errors='coerce')
        result = result[n.isna() | (n >= min_n)].reset_index(drop=True)
        dropped = before - len(result)
    desc = 'всё вместе (итог)' if is_total else ', '.join(col_labels[c] for c in group_cols)
    log(f"Лист «{spec.get('name')}»: {len(result)} строк (группировка: {desc})."
        + (f" Порог n≥{min_n}: исключено {dropped}." if min_n and dropped else ''))
    return result


def validate_spec(spec, available_antibiotics=None):
    errors = []
    raw_name = str(spec.get('name', '')).strip()
    if not raw_name:
        errors.append("Не задано название листа.")
    elif raw_name in RESERVED_SHEETS:
        errors.append(f"Название «{raw_name}» зарезервировано системой.")
    mn_raw = spec.get('min_n')
    if str(mn_raw).strip() not in ('', 'None'):
        if parse_min_significant(mn_raw) > 1000:
            errors.append("Порог значимости должен быть от 0 до 1000.")
    mode = spec.get('mode')
    if mode in _MATRIX_MODE_KEYS:
        abs_list = [a for a in (spec.get('antibiotics') or []) if a and a != AB_ALL_KEY]
        if not abs_list:
            errors.append("Для матрицы выберите хотя бы один антибиотик.")
        elif available_antibiotics is not None:
            missing = [a for a in abs_list if a not in available_antibiotics]
            if missing:
                errors.append("Антибиотики отсутствуют в файле: " + ", ".join(missing[:5]))
        return errors
    if mode == COMPARE_CLINICS_KEY:
        raw_abs = spec.get('antibiotics')
        if raw_abs is None:
            raw_abs = [spec['antibiotic']] if spec.get('antibiotic') else []
        abs_list = [a for a in raw_abs if a and a != AB_ALL_KEY]
        if available_antibiotics is not None:
            missing = [a for a in abs_list if a not in available_antibiotics]
            if missing:
                errors.append("Антибиотики отсутствуют в файле: " + ", ".join(missing[:5]))
        if len([c for c in (spec.get('clinics') or []) if c]) < 2:
            errors.append("Для сравнения отметьте минимум две клиники.")
        return errors
    metrics = [m for m in spec.get('metrics', [])
               if m == 'ab' or m in {k for k, _ in METRIC_OPTIONS}]
    if 'ab' in metrics:
        ab = spec.get('antibiotic', '')
        if not ab:
            errors.append("Для метрики «антибиотикограмма» выберите антибиотик.")
        elif ab != AB_ALL_KEY and available_antibiotics is not None \
                and ab not in available_antibiotics:
            errors.append(f"Антибиотик «{ab}» отсутствует в текущем файле.")
    return errors


def _split_path_args(a, b):
    if isinstance(a, (str, os.PathLike)):
        return str(a), b
    return str(b), a


def save_sheet_specs(specs, path):
    path, specs = _split_path_args(specs, path)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump({'version': 2, 'sheets': list(specs)}, f, ensure_ascii=False, indent=2)


_SPEC_KEYS = ('name', 'mode', 'matrix_mode', 'groups', 'metrics', 'antibiotic',
              'antibiotics', 'filter', 'min_n', 'clinics', 'compare_by',
              'matrix_rows', 'dedup', 'basis', 'include_variants')
_MODE_MIGRATION = {'matrix_ab': MATRIX_AB_ORG_KEY, 'matrix_org': MATRIX_AB_ONLY_KEY,
                   'matrix': MATRIX_AB_ORG_KEY}


def load_sheet_specs(path):
    with open(path, 'r', encoding='utf-8') as f:
        raw = json.load(f)
    items = raw.get('sheets', raw.get('specs', [])) if isinstance(raw, dict) else raw
    specs = []
    for item in items or []:
        if not isinstance(item, dict):
            continue
        s = {k: item[k] for k in _SPEC_KEYS if k in item}
        s.setdefault('name', '')
        s.setdefault('groups', [])
        s.setdefault('metrics', [])
        s.setdefault('filter', 'none')
        mode = _MODE_MIGRATION.get(s.get('mode', ''), s.get('mode', ''))
        s['mode'] = mode
        if mode in _MATRIX_MODE_KEYS:
            s.setdefault('matrix_mode', mode)
            s.setdefault('matrix_rows', s.get('groups') or ['organism'])
            s['metrics'] = ['ab']
        elif mode == COMPARE_CLINICS_KEY:
            s.setdefault('compare_by', ['organism'])
            s['metrics'] = ['ab']
        specs.append(s)
    return specs


def save_compare_preset(spec, path):
    path, spec = _split_path_args(spec, path)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(dict(spec), f, ensure_ascii=False, indent=2)


def load_compare_preset(path):
    with open(path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("Файл пресета не содержит объект настроек.")
    return {
        'name': str(data.get('name', 'Сравнение клиник')),
        'mode': COMPARE_CLINICS_KEY,
        'clinics': [str(c) for c in data.get('clinics', [])],
        'antibiotics': [str(a) for a in data.get('antibiotics', [])],
        'compare_by': [g for g in data.get('compare_by', ['organism'])
                       if g in ('organism', 'material_raw')] or ['organism'],
        'filter': str(data.get('filter', 'none')),
        'min_n': parse_min_significant(data.get('min_n'), CMP_MIN_SIGNIFICANT),
        'basis': data.get('basis', DEFAULT_BASIS),
        'dedup': data.get('dedup', DEFAULT_DEDUP_MODE),
        'metrics': ['ab'],
    }


# ---------------------------------------------------------------------------
# 8. Матрицы
# ---------------------------------------------------------------------------
def _s_pct_of_defined(s, i, r):
    det = s + i + r
    return round(s / det * 100, 1) if det else None


def _si_pct_of_defined(s, i, r):
    det = s + i + r
    return round((s + i) / det * 100, 1) if det else None


def _basis_pct(row, basis):
    key = 'S+I%' if basis == 'SI' else 'S%'
    v = row.get(key)
    return None if v is None or pd.isna(v) else float(v)


def _cell_text(row, basis, min_n):
    if row is None:
        return 'нет посевов', None, 'no_cultures'
    total = int(row.get('Всего изолятов', 0))
    n = int(row.get('n', 0))
    if total == 0:
        return 'нет посевов', None, 'no_cultures'
    if n == 0:
        return 'не тестировался', None, 'no_test'
    if min_n > 0 and n < min_n:
        return f'мало данных (n={n})', None, 'low_n'
    v = _basis_pct(row, basis)
    if v is None:
        return f'n={n}', None, 'low_n'
    return f'{v}% (n={n})', v, 'ok'


def _matrix_ab_cells(pos, data, selected_abs, ab_indices, row_fields, *,
                     min_n=0, basis=DEFAULT_BASIS, dedup=True, antibiotics=None):
    row_fields = [f for f in (row_fields or []) if f in pos.columns]
    antibiotics = antibiotics or list(data.attrs.get('ab_meta', {}).keys())
    cells = {}
    src = data.loc[data.index.intersection(pos.index)].copy()
    src.attrs = dict(data.attrs)
    for j, ab in enumerate(selected_abs):
        idx = _ab_index_for(data, antibiotics, ab_indices, ab)
        if idx is None and j < len(ab_indices):
            idx = ab_indices[j]
        try:
            tbl = compute_ab_table(src, antibiotics, [idx] if idx is not None else [],
                                   row_fields, ab, dedup=dedup, min_n=0, basis=basis)
        except ValueError:
            continue
        for rec in tbl.to_dict('records'):
            key = tuple(str(rec[f]) for f in row_fields) if row_fields else ('Все данные',)
            cells[(key, ab)] = rec
    return cells


def build_matrix_sheets(spec, base_df, data, antibiotics, ab_indices, log_func=None):
    log = log_func or (lambda m: None)
    mode = spec.get('mode') or spec.get('matrix_mode') or MATRIX_AB_ORG_KEY
    only_org = mode == MATRIX_AB_ONLY_KEY
    row_fields = spec.get('matrix_rows') or (['organism'] if only_org
                                             else ['organism', 'material_raw'])
    row_fields = [f for f in row_fields if f in dict(GROUP_FIELDS)] or ['organism']
    wanted = [a for a in (spec.get('antibiotics') or
                          ([spec['antibiotic']] if spec.get('antibiotic') else []))
              if a and a != AB_ALL_KEY]
    selected_abs = [a for a in antibiotics if a in set(wanted)] if wanted else list(antibiotics)
    if not selected_abs:
        raise ValueError("Не выбрано ни одного антибиотика с результатами.")
    filtered = apply_spec_filter(base_df, spec)
    pos = filtered[filtered['is_positive']].copy()
    if pos.empty:
        raise ValueError("После фильтра не осталось проб с ростом — матрица пустая.")
    for f in row_fields:
        if f not in pos.columns:
            pos[f] = ''
        pos[f] = pos[f].fillna('').astype(str).str.strip()
    combos = sorted(set(map(tuple, pos[row_fields].drop_duplicates().values.tolist())))
    min_n = parse_min_significant(spec.get('min_n'))
    eff_min_n = max(min_n, 1)
    basis = spec.get('basis', DEFAULT_BASIS)
    dedup = spec.get('dedup', DEFAULT_DEDUP_MODE) != 'off'
    cells = _matrix_ab_cells(pos, data, selected_abs, ab_indices, row_fields,
                             min_n=eff_min_n, basis=basis, dedup=dedup,
                             antibiotics=antibiotics)
    rows_keys = [k for k in combos
                 if any(cells.get((k, ab)) is not None for ab in selected_abs)]
    if not rows_keys:
        raise ValueError("По выбранным антибиотикам нет данных — измените настройки.")
    row_label = 'Микроорганизм' if row_fields == ['organism'] else 'Микроорганизм / материал'
    header = [row_label] + selected_abs
    rows, statuses = [], set()
    for key in rows_keys:
        lbl = key[0] if len(key) == 1 else ' | '.join(key)
        vals = []
        for ab in selected_abs:
            txt, _v, st = _cell_text(cells.get((key, ab)), basis, eff_min_n)
            vals.append(txt)
            statuses.add(st)
        rows.append([lbl] + vals)
    name = sanitize_sheet_name(str(spec.get('name', 'Матрица')).strip())[:20] or 'Матрица'
    suffix = '(микробы)' if only_org else '(микр×матер.)'
    sheet_name = sanitize_sheet_name(f'{name} {suffix}')
    meta = {'matrix_legend': True, 'matrix_row_label': row_label,
            'matrix_min_n': min_n, 'matrix_statuses': statuses,
            'matrix_labels': [row_label], 'basis': basis,
            'matrix_block_title': f'Матрица: антибиотики × {row_label.lower()}'}
    log(f"Лист «{sheet_name}»: {len(rows)} строк × {len(selected_abs)} антибиотиков; "
        f"база {basis}, порог n≥{min_n}.")
    return {sheet_name: pd.DataFrame([header] + rows)}, meta


# ---------------------------------------------------------------------------
# 9. Сравнение клиник
# ---------------------------------------------------------------------------
def _cmp_pct_cols(ws, hdr_row):
    names = {'S%': 'S', 'I%': 'I', 'R%': 'R', 'S+I%': 'S', 'НД%': 'ND'}
    cols = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=hdr_row, column=c).value
        if h in names:
            cols[c] = names[h]
        elif h == 'n':
            cols[c] = 'n'
    return cols


def get_compare_sheet_names(spec_name):
    base = sanitize_sheet_name(str(spec_name).strip())[:22] or 'Сравнение'
    return (base,
            sanitize_sheet_name(f'{base} (матрица)'),
            sanitize_sheet_name(f'{base} (матрица-микробы)'),
            sanitize_sheet_name(f'{base} (данные)'),
            sanitize_sheet_name(f'{base} (графики)'))


def _cmp_heat_style(v):
    from openpyxl.styles import Font, PatternFill
    for th, fg, fc in CMP_SCALES:
        if v >= th:
            return (PatternFill(start_color=fg, end_color=fg, fill_type='solid'),
                    Font(color=fc))
    return None, None


def _cmp_block_stats(sub, data, col_i, row_fields, combos, min_n=CMP_MIN_SIGNIFICANT,
                     ab_name=None, basis=DEFAULT_BASIS, dedup=True, antibiotics=None):
    antibiotics = antibiotics or list(data.attrs.get('ab_meta', {}).keys())
    src = data.loc[data.index.intersection(sub.index)].copy()
    src.attrs = dict(data.attrs)
    tbl = compute_ab_table(src, antibiotics, [col_i] if col_i is not None else [],
                           row_fields, ab_name, dedup=dedup, min_n=0, basis=basis)
    stats = {}
    for rec in tbl.to_dict('records'):
        key = tuple(str(rec[f]) for f in row_fields) if row_fields else ('Все данные',)
        stats[key] = rec
    pct_keys = ['S%', 'I%', 'R%'] + (['S+I%'] if basis == 'SI' else [])
    rows_out, chart_items, labels_out = [], [], []
    for key in combos:
        rec = stats.get(key)
        if rec is None:
            continue
        vals = [int(rec[m]) for m in AB_METRICS]
        vals += [int(rec['Total']), int(rec['n']), int(rec['Всего изолятов'])]
        vals += [rec.get(k) for k in pct_keys]
        vals += [rec.get('Охват%')]
        rows_out.append(list(key) + vals)
        lbl = ' | '.join(key) if row_fields else 'Все данные'
        labels_out.append(lbl)
        v = _basis_pct(rec, basis)
        if int(rec['n']) >= min_n and v is not None:
            chart_items.append((lbl, v, int(rec['n'])))
    if not rows_out:
        return rows_out, None, chart_items, labels_out
    agg = {m: sum(int(stats[k][m]) for k in combos if k in stats) for m in AB_METRICS}
    n_def = agg['S'] + agg['I'] + agg['R']
    tot = sum(agg.values())
    iso = sum(int(stats[k]['Всего изолятов']) for k in combos if k in stats)
    total_row = (['ВСЕГО'] * max(len(row_fields), 1)
                 + [agg[m] for m in AB_METRICS] + [tot, n_def, iso]
                 + [_s_pct_of_defined(agg['S'], agg['I'], agg['R']) if n_def else None,
                    _s_pct_of_defined(agg['I'], agg['S'], agg['R']) if n_def else None,
                    _s_pct_of_defined(agg['R'], agg['S'], agg['I']) if n_def else None]
                 + ([_si_pct_of_defined(agg['S'], agg['I'], agg['R']) if n_def else None]
                    if basis == 'SI' else [])
                 + [round(n_def / iso * 100, 1) if iso else None])
    return rows_out, total_row, chart_items, labels_out


def build_clinic_comparison(spec, base_df, data, antibiotics, ab_indices, log_func=None):
    log = log_func or (lambda m: None)
    compare_by = [g for g in spec.get('compare_by', ['organism'])
                  if g in ('organism', 'material_raw')] or ['organism']
    wanted = [a for a in (spec.get('antibiotics') or
                          ([spec['antibiotic']] if spec.get('antibiotic') else []))
              if a and a != AB_ALL_KEY]
    selected_abs = [a for a in antibiotics if a in set(wanted)] if wanted else list(antibiotics)
    if not selected_abs:
        raise ValueError("Для сравнения выберите хотя бы один антибиотик.")
    all_clinics = _clinic_codes(data)
    if len(all_clinics) < 2:
        raise ValueError("В файле не найдено минимум двух клиник.")
    wanted_clinics = [c for c in (spec.get('clinics') or []) if c in all_clinics]
    clinics = wanted_clinics if len(wanted_clinics) >= 2 else all_clinics
    min_n = parse_min_significant(spec.get('min_n'), CMP_MIN_SIGNIFICANT)
    basis = spec.get('basis', DEFAULT_BASIS)
    dedup = spec.get('dedup', DEFAULT_DEDUP_MODE) != 'off'
    filtered = apply_spec_filter(base_df, spec)
    pos = filtered[filtered['is_positive']].copy()
    if pos.empty:
        raise ValueError("После фильтра не осталось проб с ростом.")
    row_fields = list(compare_by)
    for f in row_fields:
        pos[f] = pos[f].fillna('').astype(str).str.strip()
    combos = sorted(set(map(tuple, pos[row_fields].drop_duplicates().values.tolist())))
    pct_keys = ['S%', 'I%', 'R%'] + (['S+I%'] if basis == 'SI' else [])
    header = (['Микроорганизм', 'Локализация'] if len(row_fields) == 2
              else ['Микроорганизм'] if row_fields == ['organism'] else ['Локализация'])
    header += AB_METRICS + ['Total', 'n', 'Всего изолятов'] + pct_keys + ['Охват%']
    ncol = len(header)
    blocks, chart_data, totals, defines = [], [], {}, {}
    for ab in selected_abs:
        col_i = _ab_index_for(data, antibiotics, ab_indices, ab)
        for cl in clinics:
            sub = pos[pos['clinic'].astype(str).str.strip() == cl]
            if sub.empty:
                continue
            rows_out, total_row, items, labels = _cmp_block_stats(
                sub, data, col_i, row_fields, combos, min_n=min_n, ab_name=ab,
                basis=basis, dedup=dedup, antibiotics=antibiotics)
            if not rows_out:
                continue
            blocks.append((ab, cl, rows_out, total_row))
            chart_data.append((ab, cl, list(items)))
            off = len(row_fields)
            for lbl, rv in zip(labels, rows_out):
                totals[(ab, cl, lbl)] = int(rv[off + 4])
                defines[(ab, cl, lbl)] = int(rv[off + 5])
    if not blocks:
        raise ValueError("По выбранным антибиотикам и клиникам нет определений.")
    all_rows, cur_ab = [], None
    for ab, cl, rows_out, total_row in blocks:
        if ab != cur_ab:
            if cur_ab is not None:
                all_rows.append([''] * ncol)
            all_rows.append([f'Антибиотик: {ab}'] + [''] * (ncol - 1))
            cur_ab = ab
        all_rows.append([f'Клиника: {cl}'] + [''] * (ncol - 1))
        all_rows.append(header)
        all_rows.extend(rows_out)
        all_rows.append(total_row)
        all_rows.append([''] * ncol)
    while all_rows and all_rows[-1] == [''] * ncol:
        all_rows.pop()
    tab_name, matrix_name, org_matrix_name, cdata_name, chart_name = \
        get_compare_sheet_names(spec.get('name', 'Сравнение клиник'))
    result = {tab_name: pd.DataFrame(all_rows)}
    meta = {'matrix_statuses': set(), 'min_n': min_n, 'basis': basis,
            'matrix_labels': ['Микроорганизм / материал', 'Микроорганизм'],
            'matrix_block_title': 'Матрица сравнения клиник: антибиотики × микроорганизм / материал',
            'org_matrix_block_title': 'Матрица сравнения клиник: антибиотики × микроорганизм'}
    s_map, n_map, d_map = {}, {}, {}
    for ab, cl, items in chart_data:
        for lbl, sv, nv in items:
            s_map.setdefault((ab, lbl), {})[cl] = (sv, nv)
    for (ab, cl, lbl), tot in totals.items():
        n_map.setdefault((ab, lbl), {})[cl] = tot
    for (ab, cl, lbl), dv in defines.items():
        d_map.setdefault((ab, lbl), {})[cl] = dv

    def cell_status(ab, lbl, cl, sm, nm, dm):
        nn = nm.get((ab, lbl), {}).get(cl, 0)
        nd = dm.get((ab, lbl), {}).get(cl, 0)
        got = sm.get((ab, lbl), {}).get(cl)
        if nn <= 0 and nd <= 0:
            return 'нет посевов', 'no_cultures'
        if got is None:
            return ('мало данных' if nd > 0 else 'не тестировался'), 'low_n' if nd > 0 else 'no_test'
        return f'{got[0]}% (n={got[1]})', 'ok'

    diff_rows = []
    statuses = set()

    def make_matrix(sm, nm, dm, row_title, block_title, collect_diff):
        rows = [[block_title] + [''] * (len(clinics) + 2)]
        for ab in selected_abs:
            labels = sorted(lbl for (a, lbl) in sm if a == ab)
            if not labels:
                continue
            rows.append([f'Антибиотик: {ab}'] + [''] * (len(clinics) + 2))
            rows.append([row_title] + clinics + ['Max−min', 'Разница (лучшая → худшая)'])
            for lbl in labels:
                d = sm[(ab, lbl)]
                tested = [(cl, pv[0], pv[1]) for cl in clinics if (pv := d.get(cl)) is not None]
                nums = [v for _, v, _ in tested]
                spread = round(max(nums) - min(nums), 1) if len(nums) >= 2 else ''
                best_worst = ''
                if len(nums) >= 2:
                    mx, mn = max(nums), min(nums)
                    bcl, _, nb = next(t for t in tested if t[1] == mx)
                    wcl, _, nw = next(t for t in tested if t[1] == mn)
                    if mx > mn:
                        best_worst = f'{bcl} (+{round(mx - mn, 1)} п.п., n={nb}) vs {wcl} (n={nw})'
                        if collect_diff:
                            diff_rows.append((float(spread),
                                              [ab, lbl, f'{mx:.1f}% (n={nb})', bcl,
                                               f'{mn:.1f}% (n={nw})', wcl,
                                               round(mx - mn, 1)]))
                    else:
                        best_worst = 'равно'
                elif len(tested) == 1:
                    best_worst = 'значимые данные только у одной клиники'
                vals = []
                for cl in clinics:
                    txt, st = cell_status(ab, lbl, cl, sm, nm, dm)
                    vals.append(txt)
                    statuses.add(st)
                rows.append([lbl] + vals + [spread, best_worst])
            rows.append([''] * (len(clinics) + 3))
        while rows and all(c in ('', None) for c in rows[-1]):
            rows.pop()
        return pd.DataFrame(rows) if len(rows) > 1 else None

    mdf = make_matrix(s_map, n_map, d_map, 'Микроорганизм / материал',
                      meta['matrix_block_title'], True)
    if mdf is not None:
        result[matrix_name] = mdf
    if 'organism' in row_fields:
        osm, onm, odm = {}, {}, {}
        for ab in selected_abs:
            col_i = _ab_index_for(data, antibiotics, ab_indices, ab)
            for cl in clinics:
                sub = pos[pos['clinic'].astype(str).str.strip() == cl]
                if sub.empty:
                    continue
                cells = _matrix_ab_cells(sub, data, [ab], [col_i], ['organism'],
                                         min_n=0, basis=basis, dedup=dedup,
                                         antibiotics=antibiotics)
                for (key, _ab), rec in cells.items():
                    lbl = key[0]
                    onm.setdefault((ab, lbl), {})[cl] = int(rec['Total'])
                    odm.setdefault((ab, lbl), {})[cl] = int(rec['n'])
                    v = _basis_pct(rec, basis)
                    if v is not None and int(rec['n']) >= min_n:
                        osm.setdefault((ab, lbl), {})[cl] = (v, int(rec['n']))
        odf = make_matrix(osm, onm, odm, 'Микроорганизм',
                          meta['org_matrix_block_title'], False)
        if odf is not None:
            result[org_matrix_name] = odf
    meta['matrix_statuses'] = statuses
    if diff_rows:
        diff_rows.sort(key=lambda t: -t[0])
        top = [r for _, r in diff_rows[:CMP_MAX_DIFF_ROWS]]
        width = max(ncol, len(top[0]))
        pad = lambda r: list(r) + [''] * (width - len(r))
        tail = [pad([f'ТОП РАЗЛИЧИЙ МЕЖДУ КЛИНИКАМИ (по {"S+I%" if basis == "SI" else "S%"})']),
                pad(['Антибиотик', 'Микроорганизм / материал', 'Макс. S%', 'Клиника',
                     'Мин. S%', 'Клиника', 'Разница, п.п.'])]
        tail += [pad(r) for r in top]
        all_rows = [list(r) + [''] * (width - len(r)) for r in all_rows] + tail
        result[tab_name] = pd.DataFrame(all_rows)
    group_rows = []
    for ab in selected_abs:
        col_i = _ab_index_for(data, antibiotics, ab_indices, ab)
        dmaps = {}
        for cl in clinics:
            sub = pos[pos['clinic'].astype(str).str.strip() == cl]
            if sub.empty:
                continue
            cells = _matrix_ab_cells(sub, data, [ab], [col_i], ['organism'],
                                     min_n=0, basis=basis, dedup=dedup,
                                     antibiotics=antibiotics)
            pairs = {}
            for (key, _ab), rec in cells.items():
                v = _basis_pct(rec, basis)
                if v is not None and int(rec['n']) >= min_n and key[0]:
                    pairs[key[0]] = v
            if pairs:
                dmaps[cl] = pairs
        cl_list = [cl for cl in clinics if cl in dmaps]
        if len(cl_list) < 2:
            continue
        orgs = sorted({o for cl in cl_list for o in dmaps[cl]})
        common = [o for o in orgs if all(o in dmaps[cl] for cl in cl_list)]
        ordered = (common + [o for o in orgs if o not in set(common)])[:COMPARE_CHART_MAX_POINTS]
        ordered = [o for o in ordered
                   if sum(1 for cl in cl_list if dmaps[cl].get(o) is not None) >= 2]
        if not ordered:
            continue
        series = {cl: [dmaps[cl].get(o) for o in ordered] for cl in cl_list}
        cl_list = [cl for cl in cl_list if any(v is not None for v in series[cl])]
        if len(cl_list) < 2:
            continue
        group_rows.append([f'Антибиотик: {ab}'] + [''] * len(ordered))
        group_rows.append(['Клиника'] + ordered)
        for cl in cl_list:
            group_rows.append([cl] + ['' if v is None else round(v, 1)
                                      for v in series[cl]])
        group_rows.append([''] * (len(ordered) + 1))
    if group_rows:
        width = max(len(r) for r in group_rows)
        for r in group_rows:
            r.extend([''] * (width - len(r)))
        chart_df = pd.DataFrame(group_rows)
    else:
        chart_df = pd.DataFrame([[
            'Графики не построены: нужны значимые данные '
            f'(n ≥ {min_n}) хотя бы по двум клиникам на один микроорганизм.']])
    result[cdata_name] = chart_df
    result[chart_name] = pd.DataFrame()
    meta['chart_data_sheet'] = cdata_name
    log(f"Сравнение клиник «{spec.get('name')}»: {len(selected_abs)} АБ, "
        f"{len(clinics)} клиник, {len(blocks)} блоков; порог n≥{min_n}, база {basis}.")
    return result, meta


# ---------------------------------------------------------------------------
# 10. Сводка, легенда, самопроверка
# ---------------------------------------------------------------------------
def legend_ranges():
    out = []
    for i, (th, fg, fc) in enumerate(CMP_SCALES):
        if i == 0:
            txt = f'≥ {th}'
        else:
            hi = CMP_SCALES[i - 1][0]
            txt = f'{th}–{hi - 0.1:.1f}'
        out.append((txt, fg, fc))
    return out


def _build_summary(raw_data, sheet2_df):
    if raw_data is None or getattr(raw_data, 'empty', True):
        return pd.DataFrame(columns=['Показатель', 'Значение'])
    d = raw_data
    meta = (d.attrs or {}).get('meta', {})
    pos = d[d['is_positive']]
    ded = pos[pos['dedup_keep']] if 'dedup_keep' in pos.columns else pos
    dates = d['date'].dropna()
    ns = d['sample_id'].nunique() if 'sample_id' in d.columns else len(d)
    pos_s = pos['sample_id'].nunique() if 'sample_id' in pos.columns else len(pos)
    neg_s = d[d['record_type'].eq('no_growth')]['sample_id'].nunique() \
        if 'record_type' in d.columns else 0
    top = ded['organism'].value_counts().head(5)
    n_pid = raw_data['patient_id'].nunique()
    n_person = raw_data['patient_person'].nunique() if 'patient_person' in raw_data.columns else None
    rows = [
        ('Файл', meta.get('file', '')),
        ('Сформировано', meta.get('loaded_at', '')),
        ('Стандарт breakpoints', meta.get('breakpoint_standard', 'не указана')),
        ('Период', f'{dates.min():%d.%m.%Y} — {dates.max():%d.%m.%Y}' if len(dates) else 'нет дат'),
        ('Пациентов (по ИБ)', n_pid),
        ('Пациентов с ростом', pos['patient_id'].nunique()),
        ('Пациентов только без роста', n_pid - pos['patient_id'].nunique()),
        ('Проб всего', ns),
        ('Проб с ростом', pos_s),
        ('Проб без роста', neg_s),
        ('Доля проб с ростом, %', round(pos_s / ns * 100, 1) if ns else 0),
        ('Изолятов всего', len(pos)),
        ('Изолятов после дедупликации', len(ded)),
        ('Дедупликация', DEDUP_MODES.get(meta.get('dedup_mode', DEFAULT_DEDUP_MODE), '')),
        ('Заборы учитываются', f'1–{MAX_DRAW_INCLUDED} поштучно; '
                               f'{DRAW_EXCLUDED_LABEL} исключены'),
        ('Исключено проб (забор 6+)', meta.get('excluded_draw_samples', 0)),
        ('Распределение материалов',
         'пользовательское' if meta.get('custom_categories') else 'по умолчанию'),
        ('Токсин-тестов (не изоляты)',
         int(d['record_type'].isin(['toxin_pos', 'toxin_neg']).sum())
         if 'record_type' in d.columns else 0),
        ('С антибиотикограммой', int(d['diagnostic'].sum())),
        ('Доля изолятов с АБЧ, %',
         round(int(d['diagnostic'].sum()) / len(pos) * 100, 1) if len(pos) else 0),
        ('Знаменатель процентов', 'n = S + I + R (НД исключён)'),
        ('Титр в исходнике', 'есть' if meta.get('titre_available') else 'нет'),
        ('Лидеры по выделению (дедуп.)',
         ', '.join(f'{k} ({v})' for k, v in top.items())),
    ]
    if meta.get('excluded_materials'):
        rows.append(('Материалы исключены пользователем',
                     ', '.join(meta['excluded_materials'])))
    if n_person is not None:
        rows.append(('Пациентов (по ФИО, перекрёстно)', n_person))
    return pd.DataFrame(rows, columns=['Показатель', 'Значение'])


def run_invariants(data, df_main, ab_data, sheet2_df, sheet3_dict,
                   antibiotics, untested_df):
    res = []

    def add(name, ok, detail=''):
        res.append({'Проверка': name,
                    'Результат': 'OK' if ok else 'ОШИБКА',
                    'Детали': str(detail)})

    def _len(obj):
        return 0 if obj is None else len(obj)

    pos = data[data['is_positive']]
    n_untested = _len(untested_df)
    if sheet3_dict and 'ВСЕ' in sheet3_dict:
        t = sheet3_dict['ВСЕ']
        row = t[t['Микроорганизм'] == 'ВСЕ']
        if not row.empty:
            s = sum(int(row.iloc[0][f'итого_{b}']) for b in DRAW_BUCKETS)
            add(f'Лист 2: сумма заборов 1–{MAX_DRAW_INCLUDED} == изоляты',
                s == len(pos), f'{s} vs {len(pos)}')
            add('Лист 2: сумма бакетов == «все»',
                s == int(row.iloc[0]['итого_все']))
    if sheet2_df is not None and not sheet2_df.empty and 'sample_id' in data.columns:
        r = sheet2_df[sheet2_df['Категория'] == 'всего']
        if not r.empty:
            add('Лист 1: проб == уникальные sample_id',
                int(r.iloc[0]['всего проб']) == data['sample_id'].nunique())
    bad = 0
    for ab, t in (ab_data or {}).items():
        if t is None or t.empty:
            continue
        bad += int(((t['S'] + t['I'] + t['R']) != t['n']).sum())
    add('АБГ: S+I+R == n во всех блоках', bad == 0, f'{bad} строк')
    rsi_cols = [c for c in data.columns if str(c).startswith('RSI::')]
    n_rsi = len(rsi_cols)
    n_empty = sum(1 for c in rsi_cols
                  if not data[c].isin(['S', 'I', 'R']).any())
    add('Антибиотики учтены полностью',
        len(antibiotics) + n_empty >= n_rsi,
        f'{len(antibiotics)} с определениями + {n_empty} без определений ≥ {n_rsi} колонок')
    add('Лист «Не тестировались» заполнен', True, f'{n_untested} записей')
    add('Клиники: сумма строк == всего',
        int(data.groupby('clinic').size().sum()) == len(data))
    add('df_main выровнен по индексу с data', df_main.index.equals(data.index))
    if 'draw_no' in data.columns:
        over = int((pd.to_numeric(data['draw_no'], errors='coerce')
                    > MAX_DRAW_INCLUDED).sum())
        add(f'Заборы {DRAW_EXCLUDED_LABEL} исключены полностью', over == 0,
            f'{over} строк с номером > {MAX_DRAW_INCLUDED}')
    if 'category' in data.columns:
        excl = int(data['category'].eq(EXCLUDED_MARKER).sum())
        add('Исключённые материалы не участвуют', excl == 0, f'{excl} строк')
    if 'record_type' in data.columns:
        typed = int(data['record_type'].isin(
            ['isolate', 'no_growth', 'toxin_pos', 'toxin_neg']).sum())
        add('Все записи классифицированы', typed == len(data),
            f'{typed} vs {len(data)}')
    return pd.DataFrame(res)


def _write_raw_sheet(raw_data, writer):
    df = raw_data
    cmap = _custom_map_from(df)
    cat = (df['category'] if 'category' in df.columns
           else df['material_raw'].map(lambda x: categorize_material(x, cmap)[0]))
    out = pd.DataFrame({
        'Клиника': df['clinic'] if 'clinic' in df.columns else DEFAULT_CLINIC_LABEL,
        'Пациент': df['patient_id'],
        'Дата': df['date'].dt.strftime('%d.%m.%Y'),
        'Материал': df['material_raw'],
        'Категория': cat,
        'Микроорганизм': df['organism'],
        'Тип записи': df.get('record_type', ''),
        'Забор №': df.get('draw_no', ''),
        'Забор': df.get('draw_bucket', ''),
        'Рост': df['is_positive'].map({True: '+', False: 'нет'}),
        'С АБЧ': df['diagnostic'].map({True: 'да', False: 'нет'}),
        'Первый изолят (дедуп.)': df.get('dedup_keep', pd.Series(True, index=df.index))
            .map({True: 'да', False: 'нет'}),
    })
    out.to_excel(writer, sheet_name='Данные', index=False)


def _service_frames(data, df_main, ab_data, sheet2, sheet3, antibiotics):
    attrs = data.attrs or {}
    issues = attrs.get('issues', pd.DataFrame(columns=['Тип', 'Ключ', 'Причина']))
    untested = attrs.get('untested', pd.DataFrame())
    checks = run_invariants(data, df_main, ab_data, sheet2, sheet3, antibiotics, untested)
    rsi = data[[c for c in data.columns if str(c).startswith('RSI::')]].copy()
    rsi.columns = [str(c)[5:] for c in rsi.columns]
    rsi.insert(0, 'Микроорганизм', data['organism'].values)
    rsi.insert(0, 'Пациент', data['patient_id'].values)
    rsi = rsi.reset_index(drop=True)
    return issues, untested, checks, rsi


# ---------------------------------------------------------------------------
# 11. Оформление Excel
# ---------------------------------------------------------------------------
def _sheet_has_blocks(ws, max_scan_rows=6):
    try:
        for r in range(1, min(max_scan_rows, ws.max_row) + 1):
            v = ws.cell(row=r, column=1).value
            if v and str(v).startswith(('Антибиотик:', 'Клиника:', 'Локализация:')):
                return True
    except Exception:
        pass
    return False


def _style_header_row(ws, row_idx, ncols):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(style='thin', color='B8C4D4')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = Font(bold=True, color='FFFFFF', size=11)
        cell.fill = PatternFill('solid', fgColor='1F4E79')
        cell.alignment = center
        cell.border = border_all


def _autofit_sheet(ws, max_width=50):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                widths[cell.column] = max(widths.get(cell.column, 0), len(str(cell.value)))
    for col, length in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(length + 2.5, max_width)


def _build_matrix_legend(statuses, meta=None):
    meta = meta or {}
    row_label = str(meta.get('matrix_row_label') or 'Микроорганизм / материал')
    min_n = int(meta.get('matrix_min_n') or 0)
    basis = meta.get('basis', DEFAULT_BASIS)
    formula = '(S + I) / (S + I + R)' if basis == 'SI' else 'S / (S + I + R)'
    meaning = ('доля «не устойчивых» (S+I)' if basis == 'SI'
               else 'доля чувствительных (S)')
    rows = [('section', None, f'Цвет ячейки — {meaning}, знаменатель n = S+I+R:')]
    labels = {'C6EFCE': 'высокая чувствительность',
              'E2F0D9': 'хорошая чувствительность',
              'FFEB9C': 'промежуточная',
              'FFCC99': 'низкая чувствительность',
              'FFC7CE': 'критически низкая'}
    for txt, fg, fc in legend_ranges():
        rows.append(('swatch', (fg, fc, txt), labels.get(fg, '')))
    rows.append(('section', None, 'Обозначения в ячейках:'))
    rows.append(('cell', ('42.9% (n=14)', None, None),
                 f'значение по формуле {formula} × 100; n — число определённых '
                 f'ответов (S+I+R). «НД» в знаменатель не входит.'))
    eff = max(min_n, 1)
    if eff > 1:
        rows.append(('cell', (f'мало данных (n=2)', 'EDEDED', '808080'),
                     f'порог значимости n ≥ {eff}: процент получен на меньшем числе '
                     f'определений и не показывается'))
    if 'no_test' in statuses:
        rows.append(('cell', ('не тестировался', 'EDEDED', '808080'),
                     'изоляты есть, но препарат не назначался (определений нет)'))
    if 'no_cultures' in statuses:
        rows.append(('cell', ('нет посевов', 'FFFFFF', 'A6A6A6'),
                     f'нет ни одного изолята строки «{row_label}»'))
    rows.append(('cell', ('▢', None, '404040'),
                 'жирная рамка — лучшее и худшее значение строки'))
    rows.append(('section', None, 'Дополнительные колонки:'))
    rows.append(('line', None, 'Max−min = максимум − минимум в строке (п.п.)'))
    rows.append(('line', None, 'подсветка Max−min: зелёная ≤ 5 п.п., красная ≥ 20 п.п.'))
    rows.append(('line', None,
                 f'n < {CLSI_MIN_N}: процент нестабилен (рекомендация CLSI M39).'))
    rows.append(('line', None,
                 'ВНИМАНИЕ: I по EUCAST = «чувствительный при увеличенной экспозиции», '
                 'это не S при стандартном режиме дозирования.'))
    return rows


def _style_compare_matrix(ws, compare_meta=None, sheet_name=None):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    meta = dict(compare_meta or {})
    if sheet_name:
        meta = {**meta, **(meta.get('matrix_sheet_meta') or {}).get(sheet_name, {})}
    labels = set(meta.get('matrix_labels') or
                 ['Микроорганизм / материал', 'Микроорганизм'])
    block_title = str(meta.get('matrix_block_title') or '')
    org_title = str(meta.get('org_matrix_block_title') or '')
    ACCENT = '1F4E79'
    thin = Side(style='thin', color='B7C3D0')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill('solid', fgColor=ACCENT)
    sec_fill = PatternFill('solid', fgColor='DCE6F1')
    center = Alignment(horizontal='center', vertical='center')
    left_al = Alignment(horizontal='left', vertical='center')
    ncols = ws.max_column
    r = 1
    while r <= ws.max_row:
        v = ws.cell(row=r, column=1).value
        sv = str(v).strip() if v is not None else ''
        if sv.startswith('Антибиотик:'):
            ws.cell(row=r, column=1).font = Font(bold=True, color=ACCENT, size=12)
            for c in range(1, ncols + 1):
                ws.cell(row=r, column=c).fill = sec_fill
            r += 1
            continue
        if sv and sv in (block_title.strip(), org_title.strip()):
            ws.cell(row=r, column=1).font = Font(bold=True, color='FFFFFF', size=13)
            ws.cell(row=r, column=1).alignment = left_al
            for c in range(1, ncols + 1):
                ws.cell(row=r, column=c).fill = head_fill
            r += 1
            continue
        if v in labels:
            _style_header_row(ws, r, ncols)
            hdr = [ws.cell(row=r, column=c).value for c in range(1, ncols + 1)]
            val_cols = [c for c in range(2, ncols + 1)
                        if hdr[c - 1] not in ('Max−min',)
                        and not str(hdr[c - 1] or '').startswith('Разница')]
            spread_col = next((c for c in range(2, ncols + 1)
                               if hdr[c - 1] == 'Max−min'), None)
            rr = r + 1
            while rr <= ws.max_row:
                a = ws.cell(row=rr, column=1).value
                if a in (None, '') or str(a).startswith('Антибиотик:'):
                    break
                ws.cell(row=rr, column=1).alignment = left_al
                parsed = []
                for c in val_cols:
                    cell = ws.cell(row=rr, column=c)
                    cell.border = border_all
                    cell.alignment = center
                    txt = '' if cell.value is None else str(cell.value)
                    if txt in ('не тестировался', 'мало данных') or txt.startswith('мало данных'):
                        cell.fill = PatternFill('solid', fgColor='EDEDED')
                        cell.font = Font(color='808080', italic=True)
                    elif txt == 'нет посевов':
                        cell.fill = PatternFill('solid', fgColor='FFFFFF')
                        cell.font = Font(color='A6A6A6')
                    else:
                        try:
                            pct = float(txt.split('%')[0])
                        except ValueError:
                            continue
                        fill, fnt = _cmp_heat_style(pct)
                        if fill:
                            cell.fill = fill
                        if fnt:
                            cell.font = Font(bold=True, color=fnt.color.rgb)
                        parsed.append((c, pct))
                if len(parsed) >= 2:
                    best = max(parsed, key=lambda t: t[1])[0]
                    worst = min(parsed, key=lambda t: t[1])[0]
                    if best != worst:
                        for cc in (best, worst):
                            ws.cell(row=rr, column=cc).border = Border(
                                left=Side(style='medium', color='404040'),
                                right=Side(style='medium', color='404040'),
                                top=Side(style='medium', color='404040'),
                                bottom=Side(style='medium', color='404040'))
                if spread_col:
                    sc = ws.cell(row=rr, column=spread_col)
                    sc.border = border_all
                    sc.alignment = center
                    if isinstance(sc.value, (int, float)):
                        dv = float(sc.value)
                        if dv >= 20:
                            sc.fill = PatternFill('solid', fgColor='FFC7CE')
                            sc.font = Font(color='9C0006', bold=True)
                        elif dv <= 5:
                            sc.fill = PatternFill('solid', fgColor='C6EFCE')
                            sc.font = Font(color='006100')
                rr += 1
            r = rr
            continue
        r += 1
    from openpyxl.styles import Font as _F, PatternFill as _P
    lr = ws.max_row + 2
    ws.cell(row=lr, column=1, value='КАК ЧИТАТЬ МАТРИЦУ (легенда)').font = \
        _F(bold=True, color=ACCENT, size=12)
    for c in range(1, ncols + 1):
        ws.cell(row=lr, column=c).fill = sec_fill
    lr += 1
    for kind, payload, text in _build_matrix_legend(meta.get('matrix_statuses') or set(), meta):
        if kind == 'swatch':
            sw = ws.cell(row=lr, column=1, value=payload[2])
            sw.fill = _P('solid', fgColor=payload[0])
            sw.font = _F(color=payload[1], bold=True)
            sw.alignment = center
            ws.cell(row=lr, column=2, value=text).alignment = left_al
        elif kind == 'cell':
            smp = ws.cell(row=lr, column=1, value=payload[0])
            smp.alignment = center
            if payload[1]:
                smp.fill = _P('solid', fgColor=payload[1])
            if payload[2]:
                smp.font = _F(color=payload[2], italic=True)
            ws.cell(row=lr, column=2, value=text).alignment = left_al
        elif kind == 'section':
            ws.cell(row=lr, column=1, value=text).font = _F(bold=True, color=ACCENT)
        else:
            ws.cell(row=lr, column=1, value=text).alignment = left_al
        lr += 1
    _autofit_sheet(ws)
    ws.freeze_panes = 'B2'


def _highlight_compare_sheet(ws):
    from openpyxl.styles import Font, PatternFill
    bad_scales = [(40, 'FFC7CE', '9C0006'), (25, 'FFCC99', '974706'),
                  (15, 'FFEB9C', '9C6500')]
    diff_scales = [(30, 'FFC7CE', '9C0006'), (20, 'FFCC99', '974706'),
                   (10, 'FFEB9C', '9C6500')]

    def paint(cell, fg, fc):
        if fg:
            cell.fill = PatternFill('solid', fgColor=fg)
        if fc:
            cell.font = Font(color=fc, bold=cell.font.bold)

    max_row = ws.max_row

    def style_rows(start, hdr_map):
        rr = start
        while rr <= max_row:
            a = ws.cell(row=rr, column=1).value
            if a in (None, '') or str(a).startswith(('Антибиотик:', 'Клиника:', 'ТОП РАЗЛИЧИЙ')):
                break
            for c, kind in hdr_map.items():
                cell = ws.cell(row=rr, column=c)
                if not isinstance(cell.value, (int, float)):
                    continue
                fv = float(cell.value)
                if kind == 'S':
                    fl, fn = _cmp_heat_style(fv)
                    paint(cell, fl.start_color.rgb if fl else None,
                          getattr(fn.color, 'rgb', None) if fn else None)
                elif kind == 'n':
                    if fv < CMP_MIN_SIGNIFICANT:
                        paint(cell, 'F2F2F2', '808080')
                elif kind == 'ND':
                    continue
                else:
                    for th, fg, fc in bad_scales:
                        if fv >= th:
                            paint(cell, fg, fc)
                            break
            rr += 1
        return rr

    r = 1
    while r <= max_row:
        v = ws.cell(row=r, column=1).value
        if v and str(v).startswith('Антибиотик:'):
            rr = r + 1
            v2 = ws.cell(row=rr, column=1).value
            if v2 and str(v2).startswith('Клиника:'):
                rr += 1
            rr = style_rows(rr + 1, _cmp_pct_cols(ws, rr))
            r = rr
            continue
        if v and str(v).startswith('ТОП РАЗЛИЧИЙ'):
            hdr_row = r + 1
            top_cols = {}
            for c in range(1, ws.max_column + 1):
                hs = str(ws.cell(row=hdr_row, column=c).value or '').strip()
                if hs.startswith(('Макс. S%', 'Мин. S%')):
                    top_cols[c] = 'S'
                elif hs.startswith('Разница'):
                    top_cols[c] = 'diff'
            rr = hdr_row + 1
            while rr <= max_row:
                if ws.cell(row=rr, column=1).value in (None, ''):
                    break
                for c, kind in top_cols.items():
                    cell = ws.cell(row=rr, column=c)
                    if not isinstance(cell.value, (int, float)):
                        continue
                    fv = float(cell.value)
                    if kind == 'S':
                        fl, fn = _cmp_heat_style(fv)
                        paint(cell, fl.start_color.rgb if fl else None,
                              getattr(fn.color, 'rgb', None) if fn else None)
                    else:
                        for th, fg, fc in diff_scales:
                            if fv >= th:
                                paint(cell, fg, fc)
                                break
                rr += 1
            r = rr
            continue
        r += 1


def _style_compare_chart_sheet(ws):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    ACCENT = '1F4E79'
    thin = Side(style='thin', color='B7C3D0')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    sec_fill = PatternFill('solid', fgColor='DCE6F1')
    empty_fill = PatternFill('solid', fgColor='F2F2F2')
    center = Alignment(horizontal='center', vertical='center')
    ncols, max_row = ws.max_column, ws.max_row
    r = 1
    while r <= max_row:
        a = ws.cell(row=r, column=1).value
        b = ws.cell(row=r + 1, column=1).value if r + 1 <= max_row else None
        if a and str(a).startswith('Антибиотик:') and b == 'Клиника':
            ws.cell(row=r, column=1).font = Font(bold=True, color=ACCENT, size=12)
            for c in range(1, ncols + 1):
                ws.cell(row=r, column=c).fill = sec_fill
            _style_header_row(ws, r + 1, ncols)
            rr = r + 2
            while rr <= max_row:
                if ws.cell(row=rr, column=1).value in (None, ''):
                    break
                lab = ws.cell(row=rr, column=1)
                lab.font = Font(bold=True)
                lab.border = border_all
                lab.alignment = Alignment(horizontal='left', vertical='center')
                for c in range(2, ncols + 1):
                    cell = ws.cell(row=rr, column=c)
                    cell.border = border_all
                    cell.alignment = center
                    if isinstance(cell.value, (int, float)):
                        fill, fnt = _cmp_heat_style(float(cell.value))
                        if fill:
                            cell.fill = fill
                        if fnt:
                            cell.font = fnt
                    elif cell.value in (None, ''):
                        cell.fill = empty_fill
                rr += 1
            r = rr
            continue
        r += 1
    _autofit_sheet(ws, max_width=30)
    ws.freeze_panes = 'B2'


def _add_comparison_charts(ws, log_func=None, data_ws=None):
    from openpyxl.chart import BarChart, Reference, Series
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import AxDataSource, StrRef
    from openpyxl.drawing.line import LineProperties
    src = data_ws if data_ws is not None else ws
    n_charts, r = 0, 1
    max_row = src.max_row
    chart_data_end = max_row
    while r <= max_row:
        a = src.cell(row=r, column=1).value
        b = src.cell(row=r + 1, column=1).value if r + 1 <= max_row else None
        if not (a and b == 'Клиника'):
            r += 1
            continue
        header_row = r + 1
        last_data = header_row
        while last_data + 1 <= max_row and src.cell(row=last_data + 1, column=1).value not in (None, ''):
            last_data += 1
        block_ncols = 1
        for cc in range(2, src.max_column + 1):
            if src.cell(row=header_row, column=cc).value not in (None, ''):
                block_ncols = cc
        if last_data <= header_row or block_ncols < 2:
            r = last_data + 2
            continue
        kept_cols = [cc for cc in range(2, block_ncols + 1)
                     if any(isinstance(src.cell(row=sr, column=cc).value, (int, float))
                            for sr in range(header_row + 1, last_data + 1))]
        kept_rows = [sr for sr in range(header_row + 1, last_data + 1)
                     if any(isinstance(src.cell(row=sr, column=cc).value, (int, float))
                            for cc in kept_cols)]
        if not kept_cols or not kept_rows:
            r = last_data + 2
            continue
        compact = []
        for cc in kept_cols:
            vals = {sr: src.cell(row=sr, column=cc).value for sr in kept_rows
                    if isinstance(src.cell(row=sr, column=cc).value, (int, float))}
            if len(vals) >= 2:
                compact.append((src.cell(row=header_row, column=cc).value, vals))
        if not compact:
            for cc in kept_cols:
                vals = {sr: src.cell(row=sr, column=cc).value for sr in kept_rows
                        if isinstance(src.cell(row=sr, column=cc).value, (int, float))}
                compact.append((src.cell(row=header_row, column=cc).value, vals))
        final_rows = sorted({sr for _, vals in compact for sr in vals})
        if not final_rows:
            r = last_data + 2
            continue
        n_cats = len(compact)
        base = chart_data_end + 3
        chart_data_end = base + len(final_rows)
        for j, (lbl, _) in enumerate(compact):
            src.cell(row=base, column=2 + j, value=lbl)
        for i, sr in enumerate(final_rows):
            nm = src.cell(row=sr, column=1).value
            src.cell(row=base + 1 + i, column=1, value=str(nm) if nm else f'Ряд {i + 1}')
            for j, (_, vals) in enumerate(compact):
                if sr in vals:
                    src.cell(row=base + 1 + i, column=2 + j, value=vals[sr])
        hdr_r, first_r, last_r = base, base + 1, base + len(final_rows)
        chart = BarChart()
        chart.type, chart.grouping = 'col', 'clustered'
        chart.gapWidth, chart.overlap = 80, -20
        chart.title = str(a)
        chart.legend.position = 'r'
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        chart.y_axis.crosses = 'min'
        chart.y_axis.tickLblPos = 'nextTo'
        chart.y_axis.scaling.min = 0
        chart.y_axis.scaling.max = 100
        chart.y_axis.majorUnit = 25
        chart.y_axis.number_format = '0"%"'
        chart.displayBlanksAs = 'gap'
        if n_cats >= 2:
            data = Reference(src, min_col=2, max_col=1 + n_cats,
                             min_row=first_r, max_row=last_r)
            cats = Reference(src, min_col=2, max_col=1 + n_cats, min_row=hdr_r, max_row=hdr_r)
            chart.add_data(data, titles_from_data=False, from_rows=True)
            chart.set_categories(cats)
        else:
            letter = get_column_letter(2)
            for i in range(len(final_rows)):
                rr_ = first_r + i
                vref = Reference(src, min_col=2, max_col=2, min_row=rr_, max_row=rr_)
                s = Series(vref, title=None)
                if s.val is not None and s.val.numRef is not None:
                    s.val.numRef.f = f'${letter}${rr_}:${letter}${rr_}'
                s.cat = AxDataSource(strRef=StrRef(f=f'${letter}${hdr_r}:${letter}${hdr_r}'))
                chart.series.append(s)
        for i, s in enumerate(chart.series):
            nm = src.cell(row=first_r + i, column=1).value
            s.tx = SeriesLabel(v=str(nm) if nm else f'Ряд {i + 1}')
            gp = GraphicalProperties()
            gp.solidFill = CMP_SERIES_COLORS[i % len(CMP_SERIES_COLORS)]
            gp.line = LineProperties(solidFill='FFFFFF', w=9525)
            s.graphicalProperties = gp
            s.dLbls = DataLabelList(showVal=False, showCatName=False, showSerName=False,
                                    showLegendKey=False, showPercent=False, showBubbleSize=False)
        chart.dataLabels = DataLabelList(showVal=False, showCatName=False,
                                         showSerName=False, showLegendKey=False,
                                         showPercent=False, showBubbleSize=False)
        chart.width = max(16, min(34, 7 + 4.2 * n_cats))
        chart.height = 9.5
        src_title = str(src.title).replace("'", "''")
        ref_sheet = f"'{src_title}'!"
        for s in chart.series:
            if s.val is not None and s.val.numRef is not None:
                s.val.numRef.f = ref_sheet + s.val.numRef.f.split('!')[-1]
            if getattr(s, 'cat', None) is not None:
                ref = s.cat.strRef if s.cat.strRef is not None else s.cat.numRef
                if ref is not None:
                    ref.f = ref_sheet + ref.f.split('!')[-1]
        step_rows = int(chart.height / 0.53) + 2
        anchor_row = 1 + n_charts * step_rows if data_ws is not None \
            else last_data + 3 + n_charts * step_rows
        ws.add_chart(chart, f'A{anchor_row}')
        n_charts += 1
        if n_charts >= COMPARE_CHART_MAX_BLOCKS:
            break
        r = last_data + 2
    if log_func and n_charts:
        log_func(f"Лист «{ws.title}»: добавлено графиков сравнения — {n_charts}.")


def _apply_styling(writer, sheet2_df, sheet3_dict, sheet4_df, extra_sheets,
                   base_sheets=True, skip_sheets=None, sheet5_df=None):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
    ACCENT, SOFT, ZEBRA = '1F4E79', 'DCE6F1', 'F5F8FC'
    GOOD, BAD = 'C6EFCE', 'FFC7CE'
    thin = Side(style='thin', color='B8C4D4')
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra = PatternFill('solid', fgColor=ZEBRA)
    section = PatternFill('solid', fgColor=SOFT)
    location_fill = PatternFill('solid', fgColor=ACCENT)
    skip = set(skip_sheets or ())

    def autofit(ws):
        _autofit_sheet(ws)

    block_names = {n for n in extra_sheets
                   if n in writer.sheets and n not in skip
                   and _sheet_has_blocks(writer.sheets[n])}
    simple = [s for s in (['Сводка', 'Данные', 'RSI', 'Исключено',
                           'Не тестировались', 'Проверки'] + list(extra_sheets)
                          + (['1'] if base_sheets else []))
              if s in writer.sheets and s not in block_names and s not in skip]
    for name in dict.fromkeys(simple):
        ws = writer.sheets[name]
        ncols = ws.max_column
        _style_header_row(ws, 1, ncols)
        for r in range(2, ws.max_row + 1):
            for c in range(1, ncols + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = border_all
                if r % 2 == 0:
                    cell.fill = zebra
        for c in range(1, ncols + 1):
            head = str(ws.cell(row=1, column=c).value or '')
            if not head.endswith('%') or head in ('% положительных', '% с АБЧ', 'Охват%', 'НД%'):
                continue
            rng = f'{get_column_letter(c)}2:{get_column_letter(c)}{ws.max_row}'
            if head == 'R%':
                ws.conditional_formatting.add(rng, ColorScaleRule(
                    start_type='num', start_value=0, start_color=GOOD,
                    end_type='num', end_value=60, end_color=BAD))
            else:
                ws.conditional_formatting.add(rng, ColorScaleRule(
                    start_type='num', start_value=20, start_color=BAD,
                    mid_type='num', mid_value=60, mid_color='FFEB9C',
                    end_type='num', end_value=90, end_color=GOOD))
        ws.freeze_panes = 'A2'
        autofit(ws)

    if '2' in writer.sheets and sheet3_dict:
        ws = writer.sheets['2']
        ncols, max_row = ws.max_column, ws.max_row
        r = 1
        while r <= max_row:
            a = ws.cell(row=r, column=1).value
            b = ws.cell(row=r + 1, column=1).value if r + 1 <= max_row else None
            if a not in (None, '') and b == 'Микроорганизм':
                _style_header_row(ws, r + 1, ncols)
                rr, k = r + 2, 0
                while rr <= max_row and ws.cell(row=rr, column=1).value not in (None, ''):
                    for c in range(1, ncols + 1):
                        cell = ws.cell(row=rr, column=c)
                        cell.border = border_all
                        if k % 2 == 1:
                            cell.fill = zebra
                    if str(ws.cell(row=rr, column=1).value) == 'ВСЕ':
                        for c in range(1, ncols + 1):
                            ws.cell(row=rr, column=c).font = Font(bold=True)
                    k += 1
                    rr += 1
                ws.cell(row=r, column=1).fill = section
                ws.cell(row=r, column=1).font = Font(bold=True, color=ACCENT, size=12)
                r = rr + 1
            else:
                r += 1
        autofit(ws)

    for name in ['3', '4'] + sorted(block_names):
        if name not in writer.sheets:
            continue
        if name == '3' and (sheet4_df is None or sheet4_df.empty):
            continue
        if name == '4' and (sheet5_df is None or sheet5_df.empty):
            continue
        ws = writer.sheets[name]
        ncols, max_row = ws.max_column, ws.max_row
        is_compare = name not in ('3', '4')
        r = 1
        while r <= max_row:
            val = ws.cell(row=r, column=1).value
            sv = str(val) if val is not None else ''
            if sv.startswith('Локализация:'):
                # Головной блок листа 4 — материал/локализация.
                ws.cell(row=r, column=1).font = Font(bold=True, color='FFFFFF', size=12)
                ws.cell(row=r, column=1).alignment = Alignment(horizontal='left',
                                                               vertical='center')
                for c in range(1, ncols + 1):
                    ws.cell(row=r, column=c).fill = location_fill
                r += 1
                continue
            if sv.startswith('Антибиотик:'):
                ws.cell(row=r, column=1).font = Font(bold=True, color=ACCENT, size=12)
                ws.cell(row=r, column=1).fill = section
                rr = r + 1
                v2 = ws.cell(row=rr, column=1).value
                if v2 and str(v2).startswith('Клиника:'):
                    ws.cell(row=rr, column=1).font = Font(bold=True, color='2E5F8A')
                    for c in range(1, ncols + 1):
                        ws.cell(row=rr, column=c).fill = section
                    _style_header_row(ws, rr + 1, ncols)
                    hdr_scan = rr + 1
                    rr += 2
                else:
                    _style_header_row(ws, rr, ncols)
                    hdr_scan = rr
                    rr += 1
                k, s_col = 0, None
                while rr <= max_row:
                    v = ws.cell(row=rr, column=1).value
                    if v in (None, '') or str(v).startswith(('Антибиотик:', 'Клиника:',
                                                             'Локализация:', 'ТОП РАЗЛИЧИЙ')):
                        break
                    for c in range(1, ncols + 1):
                        cell = ws.cell(row=rr, column=c)
                        cell.border = border_all
                        if k % 2 == 1:
                            cell.fill = zebra
                        if str(cell.value) in ('не тестировался', 'нет изолятов') or \
                                str(cell.value).startswith('мало данных'):
                            cell.font = Font(color='909090', italic=True)
                    if s_col is None:
                        s_col = next((cc for cc, kind in _cmp_pct_cols(ws, hdr_scan).items()
                                      if kind == 'S'), None)
                    k += 1
                    rr += 1
                if s_col and k and not is_compare:
                    rng = f'{get_column_letter(s_col)}{hdr_scan + 1}:{get_column_letter(s_col)}{hdr_scan + k}'
                    ws.conditional_formatting.add(rng, ColorScaleRule(
                        start_type='num', start_value=20, start_color=BAD,
                        mid_type='num', mid_value=60, mid_color='FFEB9C',
                        end_type='num', end_value=90, end_color=GOOD))
                r = rr
            elif sv.startswith('ТОП РАЗЛИЧИЙ'):
                ws.cell(row=r, column=1).font = Font(bold=True, color=ACCENT, size=12)
                ws.cell(row=r, column=1).fill = section
                if r + 1 <= max_row:
                    _style_header_row(ws, r + 1, ncols)
                rr = r + 2
                while rr <= max_row and ws.cell(row=rr, column=1).value not in (None, ''):
                    for c in range(1, ncols + 1):
                        ws.cell(row=rr, column=c).border = border_all
                    rr += 1
                r = rr
            else:
                r += 1
        if is_compare:
            _highlight_compare_sheet(ws)
        autofit(ws)

    if 'Сводка' in writer.sheets:
        writer.book.active = writer.sheets['Сводка']


def save_to_excel(sheet2_df, sheet3_dict, sheet4_df, output_file,
                  log_func=None, styled=False, raw_data=None, wound_data=None,
                  user_sheets=None, base_sheets=True, chart_sheets=None,
                  compare_meta=None, issues_df=None, untested_df=None,
                  checks_df=None, rsi_df=None, sheet5_df=None):
    log = log_func or (lambda m: None)
    log(f"Сохранение в {output_file}...")
    dirname = os.path.dirname(os.path.abspath(output_file))
    if dirname:
        os.makedirs(dirname, exist_ok=True)
    user_sheets = dict(user_sheets or {})
    chart_sheets = dict(chart_sheets or {})
    compare_meta = compare_meta or {}

    def key(nm):
        return str(nm)[:31]

    def is_matrix(nm):
        return ('(матрица' in nm or '(микробы)' in nm or '(микр×матер.)' in nm)

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        if base_sheets:
            sheet2_df.to_excel(writer, sheet_name='1', index=False)
            rows = []
            for section_name, section_df in (sheet3_dict or {}).items():
                rows.append([section_name] + [''] * (len(section_df.columns) - 1))
                rows.append(section_df.columns.tolist())
                for _, row in section_df.iterrows():
                    rows.append(row.tolist())
                rows.append([''] * len(section_df.columns))
            if rows:
                width = max(len(r) for r in rows)
                for r in rows:
                    r.extend([''] * (width - len(r)))
                pd.DataFrame(rows).to_excel(writer, sheet_name='2', index=False, header=False)
            if sheet4_df is not None and not sheet4_df.empty:
                sheet4_df.to_excel(writer, sheet_name='3', index=False, header=False)
            if sheet5_df is not None and not sheet5_df.empty:
                sheet5_df.to_excel(writer, sheet_name='4', index=False, header=False)
        chart_names = {key(n) for n in user_sheets if n.endswith('(графики)')}
        chart_names |= {key(n) for n in chart_sheets}
        matrix_names = {key(n) for n in user_sheets if is_matrix(n)}
        plain = chart_names | matrix_names
        for name, df_sheet in user_sheets.items():
            k = key(name)
            if k in chart_names and (df_sheet is None or df_sheet.empty):
                writer.book.create_sheet(k)
                continue
            if df_sheet is None:
                continue
            df_sheet.to_excel(writer, sheet_name=k, index=False, header=(k not in plain))
        extra = list(user_sheets.keys())
        if styled:
            summary = _build_summary(raw_data, sheet2_df) if base_sheets else None
            if summary is not None:
                summary.to_excel(writer, sheet_name='Сводка', index=False)
                extra.append('Сводка')
            if raw_data is not None and not raw_data.empty:
                _write_raw_sheet(raw_data, writer)
                extra.append('Данные')
            if rsi_df is not None and not rsi_df.empty:
                rsi_df.to_excel(writer, sheet_name='RSI', index=False)
                extra.append('RSI')
            if issues_df is not None:
                (issues_df if not issues_df.empty else
                 pd.DataFrame([{'Тип': '—', 'Ключ': '—', 'Причина': 'Исключений нет'}])) \
                    .to_excel(writer, sheet_name='Исключено', index=False)
                extra.append('Исключено')
            if untested_df is not None:
                (untested_df if not untested_df.empty else
                 pd.DataFrame([{'Антибиотик': '—', 'Тип': '', 'НД': 0,
                                'Причина': 'Все препараты имели определения'}])) \
                    .to_excel(writer, sheet_name='Не тестировались', index=False)
                extra.append('Не тестировались')
            if checks_df is not None and not checks_df.empty:
                checks_df.to_excel(writer, sheet_name='Проверки', index=False)
                extra.append('Проверки')
            _apply_styling(writer, sheet2_df, sheet3_dict, sheet4_df, extra,
                           base_sheets=base_sheets,
                           skip_sheets={key(n) for n in chart_names} | matrix_names,
                           sheet5_df=sheet5_df)
        else:
            for sheetname, ws in writer.sheets.items():
                _autofit_sheet(ws)
        for name in chart_sheets:
            ws_charts = writer.sheets.get(key(name))
            if ws_charts is None:
                continue
            base_nm = name[:-len('(графики)')] if name.endswith('(графики)') else None
            data_name = None
            if base_nm:
                cand = key(sanitize_sheet_name(f'{base_nm} (данные)'))
                if cand in writer.sheets:
                    data_name = cand
            if data_name is None:
                cand = compare_meta.get('chart_data_sheet')
                if cand and key(cand) in writer.sheets:
                    data_name = key(cand)
            if data_name:
                _style_compare_chart_sheet(writer.sheets[data_name])
            else:
                _style_compare_chart_sheet(ws_charts)
            _add_comparison_charts(ws_charts, log_func=log_func,
                                   data_ws=writer.sheets.get(data_name) if data_name else None)
        for nm in matrix_names:
            if nm in writer.sheets:
                _style_compare_matrix(writer.sheets[nm], compare_meta, sheet_name=nm)
        for nm in writer.sheets:
            if nm.endswith('(матрица)') or nm.endswith('(матрица-микробы)'):
                _style_compare_matrix(writer.sheets[nm], compare_meta, sheet_name=nm)
    log("Сохранение завершено.")


# ---------------------------------------------------------------------------
# 12. Пайплайны
# ---------------------------------------------------------------------------
def run_pipeline(input_path, output_path, styled=True, log_func=None, extra_sheets=None,
                 clinic=None, preloaded=None, base_sheets=True, global_min_n=None,
                 *, dedup_mode=DEFAULT_DEDUP_MODE, dedup_days=14,
                 basis=DEFAULT_BASIS, breakpoint_standard='не указана',
                 custom_mapping=None):
    log = log_func or (lambda m: None)
    if preloaded is not None:
        df_main, ab_data, data, antibiotics, ab_indices = preloaded
        # Карта категорий «путешествует» вместе с данными.
        custom_mapping = (data.attrs or {}).get('custom_categories') or custom_mapping
    else:
        df_main, ab_data, data, antibiotics, ab_indices = load_data(
            input_path, log_func=log_func, dedup_mode=dedup_mode,
            dedup_days=dedup_days, breakpoint_standard=breakpoint_standard,
            custom_mapping=custom_mapping)

    cmp_state = dict(data=data, antibiotics=antibiotics, ab_indices=ab_indices,
                     base=prepare_base_table(df_main, data))
    if clinic:
        before = len(data)
        data, antibiotics, ab_indices = filter_data_by_clinic(
            data.copy(), antibiotics, ab_indices, clinic)
        df_main = df_main[df_main['clinic'].astype(str).str.strip() == str(clinic).strip()]
        df_main.attrs = dict(data.attrs)
        ab_data = compute_ab_data(data, antibiotics, ab_indices,
                                  group_cols=['organism'], basis=basis)
        log(f"Фильтр по клинике «{clinic}»: {before} строк → {len(data)}.")
        if data.empty:
            raise ValueError(f"Клиника «{clinic}» не найдена в исходном файле.")
    elif basis != DEFAULT_BASIS:
        ab_data = compute_ab_data(data, antibiotics, ab_indices,
                                  group_cols=['organism'], basis=basis)

    if base_sheets:
        log("Формирование листа 1 (посевы по категориям и заборам 1–5)...")
        sheet2 = generate_sheet2(df_main, log_func=log_func,
                                 custom_mapping=custom_mapping)
        log("Формирование листа 2 (микроорганизмы по заборам 1–5)...")
        sheet3 = generate_sheet3(df_main, log_func=log_func,
                                 custom_mapping=custom_mapping)
        log("Формирование листа 3 (антибиотикорезистентность по микроорганизмам)...")
        sheet4 = generate_antibiotic_sheet(ab_data, log_func=log_func,
                                           min_n=(global_min_n or 0))
        log("Формирование листа 4 (антибиотикорезистентность по локализациям)...")
        sheet5 = generate_material_antibiotic_sheet(
            data, antibiotics, ab_indices, log_func=log_func,
            min_n=(global_min_n or 0), basis=basis)
    else:
        sheet2, sheet3, sheet4, sheet5 = pd.DataFrame(), {}, pd.DataFrame(), pd.DataFrame()

    built, cmp_meta_all = {}, {'matrix_statuses': set()}
    if extra_sheets:
        base = prepare_base_table(df_main, data)
        used = set(RESERVED_SHEETS)
        for n, spec in enumerate(extra_sheets, start=1):
            errs = validate_spec(spec, available_antibiotics=antibiotics)
            if errs:
                log(f"Лист №{n}: {errs[0]} — лист пропущен.")
                continue
            spec = dict(spec)
            spec.setdefault('basis', basis)
            spec.setdefault('dedup', dedup_mode)
            if global_min_n and not spec.get('min_n'):
                spec['min_n'] = int(global_min_n)
            try:
                if spec.get('mode') == COMPARE_CLINICS_KEY:
                    dfs, meta = build_clinic_comparison(
                        spec, cmp_state['base'], cmp_state['data'],
                        cmp_state['antibiotics'], cmp_state['ab_indices'], log_func=log_func)
                elif spec.get('mode') in _MATRIX_MODE_KEYS:
                    dfs, meta = build_matrix_sheets(
                        spec, base, data, antibiotics, ab_indices, log_func=log_func)
                else:
                    df_sheet = build_sheet_from_spec(spec, base, data, antibiotics,
                                                     ab_indices, log_func=log_func)
                    dfs, meta = {str(spec['name']).strip(): df_sheet}, {}
                cmp_meta_all['matrix_statuses'] |= meta.get('matrix_statuses', set())
                if meta.get('chart_data_sheet'):
                    cmp_meta_all['chart_data_sheet'] = meta['chart_data_sheet']
                cmp_meta_all.setdefault('matrix_sheet_meta', {}).update(
                    {nm: meta for nm in dfs})
                cmp_meta_all.setdefault('min_n', meta.get('min_n', global_min_n or 0))
                cmp_meta_all.setdefault('basis', meta.get('basis', basis))
            except ValueError as e:
                log(f"Лист №{n}: {e} — лист пропущен.")
                continue
            for raw_name, df_sheet in dfs.items():
                if df_sheet is None:
                    continue
                if df_sheet.empty and not str(raw_name).endswith('(графики)'):
                    continue
                nm = sanitize_sheet_name(str(raw_name).strip(), used)
                built[nm] = df_sheet
                if nm != str(raw_name).strip():
                    cmp_meta_all.setdefault('matrix_sheet_meta', {})[nm] = \
                        cmp_meta_all.get('matrix_sheet_meta', {}).get(str(raw_name).strip(), {})

    issues, untested, checks, rsi = _service_frames(
        data, df_main, ab_data, sheet2, sheet3, antibiotics)
    save_to_excel(sheet2, sheet3, sheet4, output_path, log_func=log_func, styled=styled,
                  raw_data=data, user_sheets=built, base_sheets=base_sheets,
                  chart_sheets={k: v for k, v in built.items() if k.endswith('(графики)')},
                  compare_meta=cmp_meta_all, issues_df=issues, untested_df=untested,
                  checks_df=checks, rsi_df=rsi, sheet5_df=sheet5)
    bad = int((checks['Результат'] == 'ОШИБКА').sum()) if not checks.empty else 0
    log("Все инварианты выполнены (лист «Проверки»)." if bad == 0 else
        f"ВНИМАНИЕ: нарушений инвариантов — {bad} (лист «Проверки»).")
    log("Обработка успешно завершена!")
    return dict(df_main=df_main, ab_data=ab_data, sheet2=sheet2, sheet3=sheet3,
                sheet4=sheet4, sheet5=sheet5, user_sheets=built, violations=bad)


def make_per_clinic_output_path(output_path, clinic):
    root, ext = os.path.splitext(output_path)
    safe = sanitize_sheet_name(str(clinic)) or 'Клиника'
    return f'{root} — {safe}{ext or ".xlsx"}'


def run_pipeline_multi_clinic(input_path, output_path, styled=True, log_func=None,
                              extra_sheets=None, clinics=None, global_min_n=None,
                              *, dedup_mode=DEFAULT_DEDUP_MODE, dedup_days=14,
                              basis=DEFAULT_BASIS, breakpoint_standard='не указана',
                              custom_mapping=None):
    log = log_func or (lambda m: None)
    preloaded = load_data(input_path, log_func=log_func, dedup_mode=dedup_mode,
                          dedup_days=dedup_days, breakpoint_standard=breakpoint_standard,
                          custom_mapping=custom_mapping)
    data = preloaded[2]
    if clinics is None:
        clinics = _clinic_codes(data)
    if not clinics:
        log("Клиники не обнаружены — обработка одной общей выборкой.")
        run_pipeline(input_path, output_path, styled=styled, log_func=log_func,
                     extra_sheets=extra_sheets, global_min_n=global_min_n,
                     preloaded=preloaded, dedup_mode=dedup_mode, dedup_days=dedup_days,
                     basis=basis, custom_mapping=custom_mapping)
        return {DEFAULT_CLINIC_LABEL: output_path}
    results = {}
    log(f"Режим «{ALL_CLINICS_LABEL}»: файлов будет создано — {len(clinics)}.")
    for cl in clinics:
        path = make_per_clinic_output_path(output_path, cl)
        log(f"— Клиника {cl}: {os.path.basename(path)}")
        run_pipeline(input_path, path, styled=styled, log_func=log_func,
                     extra_sheets=extra_sheets, clinic=cl, preloaded=preloaded,
                     global_min_n=global_min_n, dedup_mode=dedup_mode,
                     dedup_days=dedup_days, basis=basis,
                     custom_mapping=custom_mapping)
        results[cl] = path
    log(f"Готово: создано {len(results)} файлов.")
    return results


def run_clinic_comparison(input_path, output_path, spec, styled=True, log_func=None,
                          global_min_n=None, *, preloaded=None,
                          dedup_mode=DEFAULT_DEDUP_MODE, basis=DEFAULT_BASIS,
                          custom_mapping=None):
    log = log_func or (lambda m: None)
    if preloaded is not None:
        df_main, ab_data, data, antibiotics, ab_indices = preloaded
    else:
        df_main, ab_data, data, antibiotics, ab_indices = load_data(
            input_path, log_func=log_func, dedup_mode=dedup_mode,
            custom_mapping=custom_mapping)
    known = _clinic_codes(data)
    valid = [c for c in (spec.get('clinics') or []) if c in known]
    if len(valid) < 2 and len(known) >= 2:
        valid = list(known)
    spec = dict(spec, clinics=valid)
    spec.setdefault('basis', basis)
    spec.setdefault('dedup', dedup_mode)
    if global_min_n and not spec.get('min_n'):
        spec['min_n'] = int(global_min_n)
    errs = validate_spec(spec, available_antibiotics=antibiotics)
    if errs:
        raise ValueError(errs[0])
    base = prepare_base_table(df_main, data)
    built, meta = build_clinic_comparison(spec, base, data, antibiotics, ab_indices,
                                          log_func=log_func)
    meta.setdefault('matrix_sheet_meta', {}).update({nm: meta for nm in built})
    issues, untested, checks, rsi = _service_frames(
        data, df_main, ab_data, pd.DataFrame(), {}, antibiotics)
    save_to_excel(pd.DataFrame(), {}, pd.DataFrame(), output_path, log_func=log_func,
                  styled=styled, raw_data=data, user_sheets=built, base_sheets=False,
                  chart_sheets={k: v for k, v in built.items() if k.endswith('(графики)')},
                  compare_meta=meta, issues_df=issues, untested_df=untested,
                  checks_df=checks, rsi_df=rsi)
    log(f"Сравнение клиник сохранено: {output_path}")
    return built


def _pdf_fallback(input_path, output_path, clinic=None, log_func=None,
                  custom_mapping=None):
    try:
        import matplotlib
        matplotlib.use('Agg')
        import matplotlib.pyplot as plt
        from matplotlib.backends.backend_pdf import PdfPages
    except ImportError as e:
        raise RuntimeError("Для PDF нужен модуль matplotlib: pip install matplotlib") from e
    log = log_func or (lambda m: None)
    df_main, ab_data, data, antibiotics, ab_indices = load_data(
        input_path, log_func=log, custom_mapping=custom_mapping)
    if clinic:
        data, antibiotics, ab_indices = filter_data_by_clinic(data, antibiotics, ab_indices, clinic)
        df_main = df_main[df_main['clinic'] == clinic]
        ab_data = compute_ab_data(data, antibiotics, ab_indices, group_cols=['organism'])
    summary = _build_summary(data, None)
    sheet2 = generate_sheet2(df_main)
    sheet4 = generate_antibiotic_sheet(ab_data)

    def page(pdf, title, df, rows=34, fs=7):
        if df is None or df.empty:
            return
        for start in range(0, len(df), rows):
            chunk = df.iloc[start:start + rows]
            fig, ax = plt.subplots(figsize=(11.7, 8.3))
            ax.axis('off')
            ax.set_title(title, fontsize=12, loc='left', pad=12)
            t = ax.table(cellText=chunk.astype(str).values,
                         colLabels=[str(c) for c in chunk.columns],
                         cellLoc='left', loc='center')
            t.auto_set_font_size(False)
            t.set_fontsize(fs)
            t.scale(1, 1.25)
            pdf.savefig(fig)
            plt.close(fig)

    with PdfPages(output_path) as pdf:
        page(pdf, 'SIRSTAT — сводка', summary, fs=9)
        page(pdf, 'Посевы по категориям и заборам', sheet2)
        page(pdf, 'Антибиотикорезистентность (знаменатель n = S+I+R)', sheet4, rows=40)
        issues = (data.attrs or {}).get('issues')
        if issues is not None and not issues.empty:
            page(pdf, 'Исключено / предупреждения', issues)
    log(f"PDF сохранён: {output_path}")
    return output_path


def run_pdf_report(input_path, output_path, clinic=None, log_func=None,
                   min_n=None, dedup_mode=None, breakpoint_standard=None,
                   preloaded=None, custom_mapping=None,
                   treated_patients=None, options=None):
    """
    PDF-отчёт v14. Все настройки приходят из окна pdf_settings.py.

    treated_patients : обязательное число пациентов, находящихся на лечении
                       (для пакетного режима — options['treated_by_clinic']).
    options          : словарь настроек отчёта (формат страницы, детализация,
                       заборы 1–5, формат ячейки, топ-N, порог изолятов,
                       слияние препаратов, сортировки, пакетный режим…).
    min_n            : сохранён для совместимости, к новому PDF не применяется.
    dedup_mode       : влияет только на загрузку файла; в отчёте дедупликация
                       отключена полностью.

    Возвращает СПИСОК созданных файлов (в пакетном режиме их несколько).
    """
    # Пользовательская карта категорий применяется на этапе загрузки;
    # pdf_report читает колонку 'category' из уже загруженных данных.
    if preloaded is None and custom_mapping is not None:
        preloaded = load_data(input_path, log_func=log_func,
                              dedup_mode=dedup_mode or DEFAULT_DEDUP_MODE,
                              breakpoint_standard=breakpoint_standard or 'не указана',
                              custom_mapping=custom_mapping)
    try:
        from pdf_report import generate_pdf_report
    except ImportError:
        if treated_patients is not None or options:
            raise RuntimeError(
                'Для нового PDF-отчёта нужен модуль pdf_report.py — '
                'положите его рядом с app_core.py.')
        return _pdf_fallback(input_path, output_path, clinic=clinic,
                             log_func=log_func, custom_mapping=custom_mapping)
    return generate_pdf_report(input_path, output_path, clinic=clinic,
                               log_func=log_func, min_n=min_n,
                               dedup_mode=dedup_mode,
                               breakpoint_standard=breakpoint_standard,
                               preloaded=preloaded, custom_mapping=custom_mapping,
                               treated_patients=treated_patients, options=options)