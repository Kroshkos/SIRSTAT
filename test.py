import pandas as pd, app_core as c
df = pd.DataFrame({'material_raw': ['Моча', None],
                   'organism': ['E. coli', None],
                   'date': pd.to_datetime(['2026-05-04', None])})
print(c._add_derived(df)['material_organism'].tolist())

import pandas as pd, app_core as c

df = pd.DataFrame({
    'sample_id':    ['a', 'b', 'c', 'd'],
    'patient_id':   ['p', 'p', 'p', 'q'],
    'material_raw': ['Моча', 'Моча', 'Моча', 'Кал'],
    'date': pd.to_datetime(['2026-05-04', '2026-05-06', None, None]),
})
print(c.assign_order(df)[['sample_id', 'draw_no', 'draw_bucket']].to_string(index=False))

import app_core as c

df_main, ab_data, data, ab, idx = c.load_data('пример.xls', log_func=print)
print('dtype:', data['is_positive'].dtype, '| NA:', int(data['is_positive'].isna().sum()))
print('строк:', len(data), '| df_main:', len(df_main),
      '| индексы совпадают:', data.index.equals(df_main.index))
print('изолятов:', int(data['is_positive'].sum()),
      '| без роста:', int(data['record_type'].eq('no_growth').sum()),
      '| токсинов:', int(data['record_type'].isin(['toxin_pos','toxin_neg']).sum()))
print("Ожидается: dtype: bool | NA: 0")

import app_core as c

need = ['_open_excel', 'pick_sheet', 'detect_ab_name_row', 'detect_ab_columns',
        'detect_clinic_source', '_looks_like_clinic_code', 'build_records',
        'assign_order', '_add_derived', 'mark_dedup', 'compute_ab_data',
        '_as_text', '_bool_mask', '_count_true', '_safe_int_series',
        'parse_dates_mixed', 'normalize_rsi', 'classify_antibiotic',
        '_parse_titre', '_clinic_codes', '_clean', '_norm']
missing = [n for n in need if not hasattr(c, n)]
print('Не хватает:', missing or 'ничего, всё на месте')

for k in ('_IB_KEYS', '_ORDER_KEYS', '_FIO_KEYS', '_CLINIC_CAPTION_KEYS'):
    print(k, '=', getattr(c, k, 'НЕТ'))

import app_core as c

need = ['_as_text', '_bool_mask', '_count_true', '_safe_int_series']
missing = [n for n in need if not hasattr(c, n)]
print('Не хватает:', missing or 'ничего, всё на месте')