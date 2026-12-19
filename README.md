# excel-processor

[![tests](https://github.com/davyd-chyhyr/excel-processor/actions/workflows/tests.yml/badge.svg)](https://github.com/davyd-chyhyr/excel-processor/actions/workflows/tests.yml)

Python-скрипт, який перетворює таблицю змін (CSV) на готовий Excel-звіт:
рахує заробіток за кожну зміну, відбирає довгі зміни та робить підсумки по кожній людині.

Стек: Python, pandas, openpyxl.

## Що робить

1. Читає CSV зі змінами й перевіряє, що в ньому є потрібні колонки та числа.
2. Рахує заробіток за зміну: `pay = hours × rate`.
3. Відбирає **довгі зміни** (довші за 7 годин; поріг можна змінити).
4. Рахує підсумки (години та гроші) для кожної людини.
5. Зберігає все в `result.xlsx` з двома аркушами: «Довгі зміни» і «Підсумки».
   Заголовки жирні, перший рядок закріплений, ширина колонок підігнана.

## Формат вхідного файлу

CSV із колонками `date`, `name`, `hours`, `rate` (приклад: [shifts.csv](shifts.csv)):

```csv
date,name,hours,rate
2026-12-01,Давид,8,120
2026-12-03,Ірина,10,130
```

## Запуск

```powershell
pip install -r requirements.txt
python process.py
```

За замовчуванням береться `shifts.csv`, результат пишеться в `result.xlsx`. Свої файли та поріг:

```powershell
python process.py мої_зміни.csv -o звіт.xlsx --long-hours 8
```

| Параметр | Що робить | За замовчуванням |
|---|---|---|
| `input` | вхідний CSV | `shifts.csv` |
| `-o`, `--output` | вихідний Excel | `result.xlsx` |
| `--long-hours N` | довга зміна = понад N годин | `7` |

Якщо файлу немає, бракує колонки або в числовій колонці текст, скрипт покаже зрозуміле
повідомлення замість помилки Python.

## Приклад результату

Підсумки для [shifts.csv](shifts.csv):

| name | hours | pay |
|---|---|---|
| Ірина | 17 | 2210 |
| Давид | 23 | 2760 |

Готовий файл-приклад: [result.xlsx](result.xlsx).

## Тести

```powershell
pip install pytest
pytest
```

Тести перевіряють розрахунок заробітку, фільтр довгих змін, підсумки, обробку помилок
і створення Excel-файлу. Вони також запускаються в GitHub Actions на кожен push.

## Структура

```
excel-processor/
├── process.py        # скрипт: читання, розрахунок, запис в Excel
├── shifts.csv        # приклад вхідних даних
├── result.xlsx       # приклад результату
├── tests/            # тести (pytest)
├── requirements.txt
└── .github/workflows/tests.yml
```
