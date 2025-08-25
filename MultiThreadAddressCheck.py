import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
import re, sys, warnings
from typing import Optional, Set, List, Dict, Tuple

# ========= НАСТРОЙКИ =========
FILE_DF1 = 'Users export Shopify (after import).xlsx'   # ГДЕ ИЩЕМ (Shopify, Excel)
FILE_DF2 = 'USERS_20250701_090402.csv'                  # ОТКУДА БЕРЁМ (CSV)

EMAIL_COL_DF1 = 'Email'
EMAIL_COL_DF2 = 'Email'

# пары сравнения: left (DF2), right (DF1), kind: "text" | "code" | "postal"
COMPARE_PAIRS = [
    {'left':'Address1',     'right':'Address Line 1',       'kind':'text'},
    {'left':'Address2',     'right':'Address Line 2',       'kind':'text'},
    {'left':'City',         'right':'Address City',         'kind':'text'},
    {'left':'Province',     'right':'Address Province Code','kind':'code'},
    {'left':'CountryCode',  'right':'Address Country Code', 'kind':'code'},
    {'left':'PostalCode',   'right':'Address Zip',          'kind':'postal'},
]

OUTPUT_XLSX = 'compare_report_address.xlsx'
MAX_THREADS  = 8

# Текстовая нормализация
CASE_INSENSITIVE = True
TRIM_WHITESPACE  = True
COLLAPSE_SPACES  = True

warnings.filterwarnings('ignore', category=pd.errors.DtypeWarning)

# ========= УТИЛИТЫ =========
def fail_missing_columns(df, cols, file_label):
    miss = [c for c in cols if c not in df.columns]
    if miss:
        print(f"ОШИБКА: в файле «{file_label}» нет столбца(ов): {miss}")
        print(f"Доступные столбцы: {list(df.columns)}")
        sys.exit(1)

def norm_email(x):
    if pd.isna(x): return None
    return str(x).strip().lower()

def norm_text(x):
    if pd.isna(x): return ''
    s = str(x)
    if TRIM_WHITESPACE: s = s.strip()
    if COLLAPSE_SPACES: s = re.sub(r'\s+', ' ', s)
    if CASE_INSENSITIVE: s = s.lower()
    return s

def norm_code(x):
    if pd.isna(x): return ''
    return re.sub(r'\s+', '', str(x).strip()).upper()

def postal_variants(raw) -> Set[str]:
    """
    Индекс: возвращаем полный нормализованный (без пробелов/дефисов, UPPER)
    и, если только цифры и длина >=5 — первые 5 (ZIP5).
    """
    if pd.isna(raw): return set()
    s = re.sub(r'[\s-]+', '', str(raw).strip()).upper()
    if not s:
        return set()
    out = {s}
    if s.isdigit() and len(s) >= 5:
        out.add(s[:5])
    return out

def safe_sheet(name):  # Excel: 31 символ, запретные знаки
    return re.sub(r'[:\\/?*\[\]]', '_', name)[:31]

def read_csv_safely(path, needed_cols):
    opts = dict(usecols=needed_cols, dtype='string', low_memory=False)
    try:
        return pd.read_csv(path, **opts)
    except Exception:
        try:
            return pd.read_csv(path, sep=';', **opts)
        except Exception:
            return pd.read_csv(path, sep='\t', **opts)

# === Очистка недопустимых символов для Excel ===
ILLEGAL_XLSX_RE = re.compile(r'[\x00-\x08\x0B-\x0C\x0E-\x1F]')

def clean_df_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Убирает управляющие символы, запрещённые в XLSX, из строковых столбцов."""
    df = df.copy()
    for col in df.select_dtypes(include=['object', 'string']).columns:
        df[col] = df[col].map(lambda v: (None if pd.isna(v) else ILLEGAL_XLSX_RE.sub('', str(v))))
    return df

def find_illegal_cells(df: pd.DataFrame):
    """Опционально: вывести первые «грязные» строки (для отладки)."""
    mask = pd.DataFrame(False, index=df.index, columns=df.columns)
    for col in df.select_dtypes(include=['object', 'string']).columns:
        mask[col] = df[col].map(lambda v: isinstance(v, str) and bool(ILLEGAL_XLSX_RE.search(v)))
    bad = df[mask.any(axis=1)]
    print(f'Найдено строк с недопустимыми символами: {len(bad)}')
    if not bad.empty:
        print(bad.head(10))

# --- кандидаты DF1 по email (все строки)
def build_df1_candidates(df1_sel: pd.DataFrame, right: str, kind: str) -> Tuple[Dict[str, Set[str]], Dict[str, List[str]]]:
    col = f'{right}__df1'
    sub = df1_sel[['_email_key', col]].copy()
    sub['disp'] = sub[col].astype('string').fillna('').str.strip()

    if kind == 'text':
        sub['norm'] = sub['disp'].apply(norm_text)
        sub = sub[sub['norm'] != '']
        set_map  = sub.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = sub.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

    if kind == 'code':
        sub['norm'] = sub['disp'].apply(norm_code)
        sub = sub[sub['norm'] != '']
        set_map  = sub.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = sub.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

    # postal
    rows = []
    for _, r in sub.iterrows():
        for v in postal_variants(r['disp']):
            rows.append((r['_email_key'], v, r['disp']))
    if not rows:
        return {}, {}
    tmp = pd.DataFrame(rows, columns=['_email_key','norm','disp'])
    set_map  = tmp.groupby('_email_key')['norm'].apply(set).to_dict()
    disp_map = tmp.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
    return set_map, disp_map

# --- кандидаты DF2 по email (все дубли)
def build_df2_candidates(df2_sel: pd.DataFrame, left: str, kind: str) -> Tuple[Dict[str, Set[str]], Dict[str, List[str]]]:
    col = f'{left}__df2'
    sub = df2_sel[['_email_key', col]].copy()
    sub['disp'] = sub[col].astype('string').fillna('').str.strip()

    if kind == 'text':
        sub['norm'] = sub['disp'].apply(norm_text)
        sub = sub[sub['norm'] != '']
        set_map  = sub.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = sub.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

    if kind == 'code':
        sub['norm'] = sub['disp'].apply(norm_code)
        sub = sub[sub['norm'] != '']
        set_map  = sub.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = sub.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

    # postal
    rows = []
    for _, r in sub.iterrows():
        for v in postal_variants(r['disp']):
            rows.append((r['_email_key'], v, r['disp']))
    if not rows:
        return {}, {}
    tmp = pd.DataFrame(rows, columns=['_email_key','norm','disp'])
    set_map  = tmp.groupby('_email_key')['norm'].apply(set).to_dict()
    disp_map = tmp.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
    return set_map, disp_map

# --- агрегированное сравнение (пер-email)
def compare_pair_aggregated(df2_sel: pd.DataFrame, df1_sel: pd.DataFrame, left: str, right: str, kind: str) -> pd.DataFrame:
    df1_set, df1_disp = build_df1_candidates(df1_sel, right, kind)
    df2_set, df2_disp = build_df2_candidates(df2_sel, left,  kind)

    keys_both = set(df2_sel['_email_key'].dropna().unique()) & set(df1_sel['_email_key'].dropna().unique())

    df2_first_email = df2_sel.dropna(subset=['_email_key']).drop_duplicates('_email_key')[['_email_key', 'email_df2']]
    df1_first_email = df1_sel.dropna(subset=['_email_key']).drop_duplicates('_email_key')[['_email_key', 'email_df1']]
    email_map = df2_first_email.merge(df1_first_email, on='_email_key', how='outer').set_index('_email_key').to_dict('index')

    rows = []
    for k in keys_both:
        s1 = df1_set.get(k, set())
        s2 = df2_set.get(k, set())
        d1 = df1_disp.get(k, [])
        d2 = df2_disp.get(k, [])

        if not s1 and not s2:
            issue = 'both_missing'
        elif not s1 and s2:
            issue = 'missing_df1_value'
        elif s1 and not s2:
            issue = 'missing_df2_value'
        else:
            issue = '' if s1.intersection(s2) else 'different'

        if issue:
            def short(lst): return '; '.join(lst[:10] + (['…'] if len(lst) > 10 else []))
            rows.append({
                '_email_key': k,
                'email_df2': email_map.get(k, {}).get('email_df2'),
                'email_df1': email_map.get(k, {}).get('email_df1'),
                f'{left} (DF2) candidates': short(d2),
                f'{right} (DF1) candidates': short(d1),
                'issue': issue
            })

    cols = ['_email_key','email_df2','email_df1',
            f'{left} (DF2) candidates', f'{right} (DF1) candidates','issue']
    return pd.DataFrame(rows, columns=cols).sort_values('_email_key')

# ========= ЗАГРУЗКА =========
try:
    df1 = pd.read_excel(FILE_DF1)
    needed_df2 = [EMAIL_COL_DF2] + [p['left'] for p in COMPARE_PAIRS]
    df2 = read_csv_safely(FILE_DF2, needed_df2)
except FileNotFoundError as e:
    print(f"ОШИБКА чтения файла: {e}")
    sys.exit(1)

# строгие проверки заголовков
df1_required = [EMAIL_COL_DF1] + [p['right'] for p in COMPARE_PAIRS]
df2_required = [EMAIL_COL_DF2] + [p['left']  for p in COMPARE_PAIRS]
fail_missing_columns(df1, df1_required, FILE_DF1)
fail_missing_columns(df2, df2_required, FILE_DF2)

# берём нужные колонки и помечаем стороны
df1_sel = df1[[EMAIL_COL_DF1] + [p['right'] for p in COMPARE_PAIRS]].copy()
df2_sel = df2[[EMAIL_COL_DF2] + [p['left']  for p in COMPARE_PAIRS]].copy()

df1_sel.rename(columns={EMAIL_COL_DF1:'email_df1', **{p['right']:f"{p['right']}__df1" for p in COMPARE_PAIRS}}, inplace=True)
df2_sel.rename(columns={EMAIL_COL_DF2:'email_df2', **{p['left']: f"{p['left']}__df2" for p in COMPARE_PAIRS}}, inplace=True)

# ключ
df1_sel['_email_key'] = df1_sel['email_df1'].apply(norm_email)
df2_sel['_email_key'] = df2_sel['email_df2'].apply(norm_email)

# дубликаты email
dup_email_df1 = (df1_sel[df1_sel['_email_key'].notna()].groupby('_email_key').size().reset_index(name='count'))
dup_email_df1 = dup_email_df1[dup_email_df1['count'] > 1]
dup_email_df2 = (df2_sel[df2_sel['_email_key'].notna()].groupby('_email_key').size().reset_index(name='count'))
dup_email_df2 = dup_email_df2[dup_email_df2['count'] > 1]

# email из DF2, которых нет в DF1
df1_keys = set(df1_sel['_email_key'].dropna().unique())
emails_not_found = df2_sel[df2_sel['_email_key'].notna() & ~df2_sel['_email_key'].isin(df1_keys)][['_email_key','email_df2']].drop_duplicates()

# ========= СРАВНЕНИЕ (многопоточно, агрегировано) =========
pair_results = {}
with ThreadPoolExecutor(max_workers=MAX_THREADS) as ex:
    futs = {ex.submit(compare_pair_aggregated, df2_sel, df1_sel, p['left'], p['right'], p['kind']): p for p in COMPARE_PAIRS}
    for fut in as_completed(futs):
        p = futs[fut]
        try:
            df_res = fut.result()
        except Exception as e:
            print(f"Пара {p['left']} vs {p['right']}: ошибка сравнения: {e}")
            df_res = pd.DataFrame(columns=['_email_key','email_df2','email_df1',
                                           f"{p['left']} (DF2) candidates", f"{p['right']} (DF1) candidates",'issue'])
        pair_results[safe_sheet(f"mismatch_{p['left']}_vs_{p['right']}")] = df_res

# ========= ВЫГРУЗКА (с очисткой) =========
with pd.ExcelWriter(OUTPUT_XLSX, engine='openpyxl') as xw:
    clean_df_for_excel(emails_not_found).to_excel(xw, index=False, sheet_name='emails_not_found')
    for sheet, df_res in pair_results.items():
        clean_df_for_excel(df_res).to_excel(xw, index=False, sheet_name=sheet)
    clean_df_for_excel(dup_email_df1).to_excel(xw, index=False, sheet_name='duplicates_email_df1')
    clean_df_for_excel(dup_email_df2).to_excel(xw, index=False, sheet_name='duplicates_email_df2')

print("Готово. Отчёт записан в", OUTPUT_XLSX)
print(f"Email не найдено в DF1: {len(emails_not_found)}")
print(f"Дубликаты email — DF1: {len(dup_email_df1)} уникальных ключей с дубликатами")
print(f"Дубликаты email — DF2: {len(dup_email_df2)} уникальных ключей с дубликатами")
