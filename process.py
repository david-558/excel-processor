"""Обробка таблиці змін: shifts.csv -> result.xlsx.

Скрипт рахує заробіток за кожну зміну (години × ставка), відбирає довгі зміни
та формує підсумки по кожній людині. Результат зберігається в Excel-файл
з двома аркушами: «Довгі зміни» і «Підсумки».
"""

import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font

REQUIRED_COLUMNS = ["date", "name", "hours", "rate"]
DEFAULT_LONG_HOURS = 7


def load_shifts(path):
    """Читає CSV зі змінами й перевіряє, що в ньому є потрібні колонки та числа."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Файл не знайдено: {path}")

    df = pd.read_csv(path)

    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError("У файлі немає колонок: " + ", ".join(missing))

    for col in ("hours", "rate"):
        try:
            df[col] = pd.to_numeric(df[col])
        except (ValueError, TypeError):
            raise ValueError(f"Колонка «{col}» має містити лише числа") from None

    return df


def process(df, long_hours=DEFAULT_LONG_HOURS):
    """Повертає (довгі зміни, підсумки по людях)."""
    df = df.copy()
    df["pay"] = df["hours"] * df["rate"]

    long_shifts = df[df["hours"] > long_hours]
    summary = df.groupby("name")[["hours", "pay"]].sum().reset_index()

    return long_shifts, summary


def _format_sheet(sheet):
    """Жирні заголовки, закріплений перший рядок і підігнана ширина колонок."""
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    for column in sheet.columns:
        longest = max(len(str(cell.value)) for cell in column if cell.value is not None)
        sheet.column_dimensions[column[0].column_letter].width = longest + 2


def save_excel(long_shifts, summary, output):
    """Зберігає результат в Excel із двома аркушами."""
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        long_shifts.to_excel(writer, sheet_name="Довгі зміни", index=False)
        summary.to_excel(writer, sheet_name="Підсумки", index=False)
        for sheet in writer.sheets.values():
            _format_sheet(sheet)


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Обробка таблиці змін: CSV -> Excel з довгими змінами та підсумками."
    )
    parser.add_argument(
        "input", nargs="?", default="shifts.csv", help="вхідний CSV (за замовчуванням shifts.csv)"
    )
    parser.add_argument(
        "-o", "--output", default="result.xlsx", help="вихідний Excel (за замовчуванням result.xlsx)"
    )
    parser.add_argument(
        "--long-hours",
        type=float,
        default=DEFAULT_LONG_HOURS,
        help=f"зміна вважається довгою, якщо триває більше N годин (за замовчуванням {DEFAULT_LONG_HOURS})",
    )
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    try:
        df = load_shifts(args.input)
        long_shifts, summary = process(df, args.long_hours)
        print(summary)
        save_excel(long_shifts, summary, args.output)
    except (FileNotFoundError, ValueError) as error:
        print(f"Помилка: {error}", file=sys.stderr)
        return 1
    except PermissionError:
        print(f"Помилка: не вдалося записати {args.output}. Закрий файл в Excel і спробуй ще раз.", file=sys.stderr)
        return 1

    print(f"Готово: {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
