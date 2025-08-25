from __future__ import annotations
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
import re, sys, warnings
from typing import List, Dict, Set, Tuple, Optional

# ========= НАСТРОЙКИ =========
FILE_DF1 = 'Customers.csv'                    # Shopify (CSV)
FILE_DF2 = 'USERS_20250701_090402.csv'       # Источник (CSV)

EMAIL_COL_DF1 = 'Email'
EMAIL_COL_DF2 = 'Email'

# пары сравнения (пер-email): left (DF2), right (DF1), fallbacks (DF1), kind: "phone"
COMPARE_PAIRS = [
    {
        'left': 'Phone',
        'right': 'Phone',
        'fallbacks': ['Address Phone', 'Metafield: custom.phone [single_line_text_field]'],
        'kind': 'phone'
    },
]

OUTPUT_XLSX = 'compare_report_phone.xlsx'
MAX_THREADS  = 8

# нормализация текстов (для сервисных задач; телефоны нормализуем отдельно)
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

def warn_missing_columns(df, cols, file_label):
    miss = [c for c in cols if c not in df.columns]
    if miss:
        print(f"ПРЕДУПРЕЖДЕНИЕ: в файле «{file_label}» отсутствуют столбцы-фолбэки: {miss}. Сравнение выполнится без них.")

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

# --- нормализация телефона и генерация вариантов
EXT_TAIL_RE = re.compile(r'(?i)\s*(?:ext\.?|x|доб\.?|#)\s*\d+\s*$')
PLAIN_TAIL_RE = re.compile(r'\s\d{1,6}\s*$')  # « 206» и т.п.

def strip_extension_tail(s: str) -> str:
    s1 = EXT_TAIL_RE.sub('', s)
    if s1 != s:
        return s1
    if PLAIN_TAIL_RE.search(s) and len(re.sub(r'\D', '', s)) > 10:
        return PLAIN_TAIL_RE.sub('', s)
    return s

def phone_variants(raw) -> Set[str]:
    """
    Возвращает варианты телефона:
      - последние 10 цифр (национальный)
      - '1' + последние 10 (E.164 US/CAN)
    Игнорируем добавочные.
    """
    if pd.isna(raw): return set()
    s = str(raw).strip()
    if not s: return set()
    s = s.lstrip("'")  # Excel-апостроф
    s = strip_extension_tail(s)
    digits = re.sub(r'\D', '', s)
    if not digits: return set()
    last10 = digits[-10:] if len(digits) >= 10 else digits
    out = set()
    if last10:
        out.add(last10)
        out.add('1' + last10)
    return out

def safe_sheet(name):  # Excel: 31 символ, запретные знаки
    return re.sub(r'[:\\/?*\[\]]', '_', name)[:31]

def read_csv_safely(path, needed_cols=None):
    # Если needed_cols не переданы — читаем все колонки (для гибкости с фолбэками)
    common = dict(dtype='string', low_memory=False)
    try:
        return pd.read_csv(path, **({**common, 'usecols': needed_cols} if needed_cols else common))
    except Exception:
        try:
            return pd.read_csv(path, sep=';', **({**common, 'usecols': needed_cols} if needed_cols else common))
        except Exception:
            return pd.read_csv(path, sep='\t', **({**common, 'usecols': needed_cols} if needed_cols else common))

# --- сбор кандидатов DF1 по email из right + всех fallbacks
def build_df1_candidates(df1_sel: pd.DataFrame, right: str, fallbacks: List[str], kind: str) -> Tuple[Dict[str, Set[str]], Dict[str, List[str]]]:
    cols = [f'{right}__df1'] + [f'{fb}__df1' for fb in fallbacks if f'{fb}__df1' in df1_sel.columns]
    melted = df1_sel[['_email_key'] + cols].melt('_email_key', value_name='val')
    if kind == 'phone':
        melted['val_norm_set'] = melted['val'].apply(phone_variants)
        melted['val_disp']     = melted['val'].astype('string').fillna('').str.strip()
        rows = []
        for _, r in melted.iterrows():
            for v in r['val_norm_set']:
                rows.append((r['_email_key'], v, r['val_disp']))
        if not rows: return {}, {}
        tmp = pd.DataFrame(rows, columns=['_email_key','norm','disp'])
        set_map  = tmp.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = tmp.groupby('_email_key')['disp'].apply(lambda s: sorted(set([x for x in s if x]))).to_dict()
        return set_map, disp_map
    else:
        # на будущее (если будут текстовые пары)
        melted['val_disp'] = melted['val'].astype('string').fillna('').str.strip()
        melted['val_norm'] = melted['val_disp'].apply(norm_text)
        melted = melted[melted['val_norm'] != '']
        set_map  = melted.groupby('_email_key')['val_norm'].apply(set).to_dict()
        disp_map = melted.groupby('_email_key')['val_disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

# --- сбор кандидатов DF2 по email (все дубли)
def build_df2_candidates(df2_sel: pd.DataFrame, left: str, kind: str) -> Tuple[Dict[str, Set[str]], Dict[str, List[str]]]:
    col = f'{left}__df2'
    sub = df2_sel[['_email_key', col]].copy()
    if kind == 'phone':
        sub['norm_set'] = sub[col].apply(phone_variants)
        sub['disp']     = sub[col].astype('string').fillna('').str.strip()
        rows = []
        for _, r in sub.iterrows():
            for v in r['norm_set']:
                rows.append((r['_email_key'], v, r['disp']))
        if not rows: return {}, {}
        tmp = pd.DataFrame(rows, columns=['_email_key','norm','disp'])
        set_map  = tmp.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = tmp.groupby('_email_key')['disp'].apply(lambda s: sorted(set([x for x in s if x]))).to_dict()
        return set_map, disp_map
    else:
        sub['disp'] = sub[col].astype('string').fillna('').str.strip()
        sub['norm'] = sub['disp'].apply(norm_text)
        sub = sub[sub['norm'] != '']
        set_map  = sub.groupby('_email_key')['norm'].apply(set).to_dict()
        disp_map = sub.groupby('_email_key')['disp'].apply(lambda s: sorted(set([v for v in s if v]))).to_dict()
        return set_map, disp_map

def label_df1_candidates(right: str, fallbacks: List[str]) -> str:
    label = right
    if fallbacks:
        label += " / " + " / ".join(fallbacks)
    return f"{label} (DF1) candidates"

# --- агрегированное сравнение по одной паре (пер-email)
def compare_pair_aggregated(df2_sel: pd.DataFrame, df1_sel: pd.DataFrame, left: str, right: str, fallbacks: List[str], kind: str) -> pd.DataFrame:
    df1_set, df1_disp = build_df1_candidates(df1_sel, right, fallbacks, kind)
    df2_set, df2_disp = build_df2_candidates(df2_sel, left, kind)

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
                label_df1_candidates(right, fallbacks): short(d1),
                'issue': issue
            })

    cols = ['_email_key','email_df2','email_df1',
            f'{left} (DF2) candidates', label_df1_candidates(right, fallbacks), 'issue']
    return pd.DataFrame(rows, columns=cols).sort_values('_email_key')

# ========= ЗАГРУЗКА =========
try:
    # DF1 (Shopify): читаем целиком (чтобы не упасть, если какого-то фолбэка нет)
    df1 = read_csv_safely(FILE_DF1, needed_cols=None)

    # DF2 (источник): читаем только нужные колонки
    needed_df2 = [EMAIL_COL_DF2] + [p['left'] for p in COMPARE_PAIRS]
    df2 = read_csv_safely(FILE_DF2, needed_cols=needed_df2)
except FileNotFoundError as e:
    print(f"ОШИБКА чтения файла: {e}")
    sys.exit(1)

# нормализуем формат конфигурации: поддержка 'fallback' и 'fallbacks'
for p in COMPARE_PAIRS:
    if 'fallbacks' not in p:
        p['fallbacks'] = []
        if p.get('fallback'):
            p['fallbacks'] = [p['fallback']]

# строгая проверка заголовков
df1_required = [EMAIL_COL_DF1] + [p['right'] for p in COMPARE_PAIRS]
fail_missing_columns(df1, df1_required, FILE_DF1)

# фолбэки — необязательные: предупреждаем, но не падаем
all_fallbacks = [fb for p in COMPARE_PAIRS for fb in p['fallbacks']]
warn_missing_columns(df1, all_fallbacks, FILE_DF1)

df2_required = [EMAIL_COL_DF2] + [p['left'] for p in COMPARE_PAIRS]
fail_missing_columns(df2, df2_required, FILE_DF2)

# где нет фолбэков — создаём пустые колонки (для единообразия)
for fb in all_fallbacks:
    if fb not in df1.columns:
        df1[fb] = pd.NA

# берём нужные колонки и помечаем стороны
df1_cols = list({EMAIL_COL_DF1} | {p['right'] for p in COMPARE_PAIRS} | set(all_fallbacks))
df2_cols = [EMAIL_COL_DF2] + [p['left'] for p in COMPARE_PAIRS]
df1_sel = df1[df1_cols].copy()
df2_sel = df2[df2_cols].copy()

df1_ren = {EMAIL_COL_DF1: 'email_df1'}
df1_ren.update({p['right']: f"{p['right']}__df1" for p in COMPARE_PAIRS})
df1_ren.update({fb: f"{fb}__df1" for fb in all_fallbacks})
df1_sel.rename(columns=df1_ren, inplace=True)

df2_ren = {EMAIL_COL_DF2: 'email_df2'}
df2_ren.update({p['left']: f"{p['left']}__df2" for p in COMPARE_PAIRS})
df2_sel.rename(columns=df2_ren, inplace=True)

# ключ
df1_sel['_email_key'] = df1_sel['email_df1'].apply(norm_email)
df2_sel['_email_key'] = df2_sel['email_df2'].apply(norm_email)

# дубликаты email (только email, как раньше)
dup_email_df1 = (df1_sel[df1_sel['_email_key'].notna()]
                 .groupby('_email_key').size().reset_index(name='count'))
dup_email_df1 = dup_email_df1[dup_email_df1['count'] > 1]

dup_email_df2 = (df2_sel[df2_sel['_email_key'].notna()]
                 .groupby('_email_key').size().reset_index(name='count'))
dup_email_df2 = dup_email_df2[dup_email_df2['count'] > 1]

# email из DF2, которых нет в DF1
df1_keys = set(df1_sel['_email_key'].dropna().unique())
emails_not_found = (df2_sel[df2_sel['_email_key'].notna() & ~df2_sel['_email_key'].isin(df1_keys)]
                    [['_email_key','email_df2']].drop_duplicates())

# ========= СРАВНЕНИЕ (многопоточно, агрегировано по email) =========
pair_results: Dict[str, pd.DataFrame] = {}
with ThreadPoolExecutor(max_workers=MAX_THREADS) as ex:
    futs = {
        ex.submit(
            compare_pair_aggregated,
            df2_sel, df1_sel,
            p['left'], p['right'], p['fallbacks'], p['kind']
        ): p
        for p in COMPARE_PAIRS
    }
    for fut in as_completed(futs):
        p = futs[fut]
        try:
            df_res = fut.result()
        except Exception as e:
            print(f"Пара {p['left']} vs {p['right']}: ошибка сравнения: {e}")
            df_res = pd.DataFrame(columns=[
                '_email_key','email_df2','email_df1',
                f"{p['left']} (DF2) candidates",
                label_df1_candidates(p['right'], p['fallbacks']),
                'issue'
            ])
        sheet = safe_sheet(f"mismatch_{p['left']}_vs_{p['right']}")
        pair_results[sheet] = df_res

# ========= ВЫГРУЗКА =========
with pd.ExcelWriter(OUTPUT_XLSX, engine='openpyxl') as xw:
    emails_not_found.to_excel(xw, index=False, sheet_name='emails_not_found')
    for sheet, df_res in pair_results.items():
        df_res.to_excel(xw, index=False, sheet_name=sheet)
    dup_email_df1.to_excel(xw, index=False, sheet_name='duplicates_email_df1')
    dup_email_df2.to_excel(xw, index=False, sheet_name='duplicates_email_df2')

print("Готово. Отчёт записан в", OUTPUT_XLSX)
print(f"Email не найдено в DF1: {len(emails_not_found)}")
print(f"Дубликаты email — DF1: {len(dup_email_df1)} уникальных ключей с дубликатами")
print(f"Дубликаты email — DF2: {len(dup_email_df2)} уникальных ключей с дубликатами")
