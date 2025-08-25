# README.md

## Address Migration Checker

Скрипт на Python для массовой сверки **адресных полей** между двумя выгрузками:

- **DF1 (Shopify, Excel):** `Users export Shopify (after import).xlsx`
- **DF2 (Source, CSV):** `USERS_20250701_090402.csv`

Сверка идёт **по email-ключу** с учётом **дубликатов** (берём все значения с обеих сторон для одного email и сравниваем множества).  
Результат — Excel-отчёт с несоответствиями и служебными листами.

---

### Что сравниваем

| DF2 (источник) | DF1 (Shopify)               | Тип нормализации |
|---|---|---|
| `Address1`     | `Address Line 1`            | `text` |
| `Address2`     | `Address Line 2`            | `text` |
| `City`         | `Address City`              | `text` |
| `Province`     | `Address Province Code`     | `code` (UPPER, без пробелов) |
| `CountryCode`  | `Address Country Code`      | `code` (UPPER, без пробелов) |
| `PostalCode`   | `Address Zip`               | `postal` (без пробелов/дефисов; ZIP+4≈ZIP5) |

---

### Нормализация значений

- **text:** `strip` → схлопывание пробелов → приведение к нижнему регистру  
- **code:** `strip` → удаление пробелов → **UPPERCASE**  
- **postal:** удаление пробелов/дефисов → **UPPERCASE**; если индекс состоит только из цифр и длина ≥ 5 — совпадение считается и по полному значению, и по **первым 5 цифрам** (ZIP+4≈ZIP5)

---

### Выходной файл

`compare_report_address.xlsx` с листами:

- `emails_not_found` — email есть в DF2, но отсутствует в DF1
- `mismatch_<DF2col>_vs_<DF1col>` — по каждой паре: все уникальные «кандидаты» значений с обеих сторон и причина:
  - `both_missing`, `missing_df1_value`, `missing_df2_value`, `different`
- `duplicates_email_df1` / `duplicates_email_df2` — email-ключи с количеством дублей внутри файла

---

### Требования

- **Python** 3.9+ (рекомендуется 3.10+)
- Пакеты: `pandas`, `openpyxl`

`requirements.txt`: 
pandas>=2.0
openpyxl>=3.1


---

### Установка и запуск

```bash
# 1) Виртуальное окружение
python -m venv venv
# Windows:
venv\Scripts\activate
# macOS/Linux:
source venv/bin/activate
```
### 2) Зависимости
pip install -r requirements.txt

### 3) Входные файлы положить рядом со скриптом (названия файлов ):
- Users export Shopify (after import).xlsx
- USERS_20250701_090402.csv

### 4) Запуск
```bash
python MultiThreadAddressCheck.py
```
### Настройка

В начале файла:
В начале файла отредактируйте пути, пары сравнения и число потоков:
```bash
FILE_DF1 = 'Users export Shopify (after import).xlsx'
FILE_DF2 = 'USERS_20250701_090402.csv'

COMPARE_PAIRS = [
    {'left': 'Address1',    'right': 'Address Line 1',        'kind': 'text'},
    {'left': 'Address2',    'right': 'Address Line 2',        'kind': 'text'},
    {'left': 'City',        'right': 'Address City',          'kind': 'text'},
    {'left': 'Province',    'right': 'Address Province Code', 'kind': 'code'},
    {'left': 'CountryCode', 'right': 'Address Country Code',  'kind': 'code'},
    {'left': 'PostalCode',  'right': 'Address Zip',           'kind': 'postal'},
]

MAX_THREADS = 8
```

## Как работает скрипт
1. Читает DF1 (Excel) и DF2 (CSV).
2. Проверяет наличие требуемых колонок (при отсутствии — понятная ошибка со списком доступных колонок).
3. Формирует ключ _email_key из Email (нижний регистр, strip).
4. По каждому email собирает множества нормализованных значений из обеих таблиц.
5. Сравнивает множества; фиксирует несоответствия.
6. Перед записью в Excel удаляет недопустимые управляющие символы (чтобы избежать IllegalCharacterError).
7. Записывает итоговый отчёт.

## Частые проблемы
- ОШИБКА: в файле нет столбца(ов) — проверьте точные названия заголовков в исходных файлах.
- IllegalCharacterError — в исходных данных были управляющие символы; очистка в скрипте уже включена.
- DtypeWarning — предупреждение о смешанных типах при чтении CSV; на сравнение строк это не влияет.

## 📊 Что в отчёте

Генерируется файл `compare_report_address.xlsx` с листами:

- `emails_not_found` — email присутствует в DF2, отсутствует в DF1.
- `mismatch_Address1_vs_Address Line 1`, `…` — для каждой пары колонок включаются поля:
  - `_email_key`
  - `email_df2`
  - `email_df1`
  - `… (DF2) candidates` — уникальные варианты из DF2
  - `… (DF1) candidates` — уникальные варианты из DF1
  - `issue` — тип проблемы:
    - `both_missing` — пусто у обеих сторон
    - `missing_df1_value` — значение есть в DF2, но отсутствует в DF1
    - `missing_df2_value` — наоборот
    - `different` — множества непустые, но пересечения нет
- `duplicates_email_df1` / `duplicates_email_df2` — email-ключи с количеством дублей.

> 🔎 Перед записью выполняется очистка недопустимых символов, чтобы избежать ошибок Excel (`IllegalCharacterError`).
