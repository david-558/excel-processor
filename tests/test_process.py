import pandas as pd
import pytest
from openpyxl import load_workbook

import process


def sample_df():
    return pd.DataFrame(
        {
            "date": ["2026-12-01", "2026-12-02", "2026-12-03", "2026-12-04", "2026-12-05"],
            "name": ["Давид", "Давид", "Ірина", "Ірина", "Давид"],
            "hours": [8, 6, 10, 7, 9],
            "rate": [120, 120, 130, 130, 120],
        }
    )


def test_pay_is_hours_times_rate():
    long_shifts, _ = process.process(sample_df())
    assert list(long_shifts["pay"]) == [960, 1300, 1080]


def test_long_shifts_are_strictly_longer_than_threshold():
    long_shifts, _ = process.process(sample_df())
    # зміна рівно на 7 годин не вважається довгою
    assert list(long_shifts["hours"]) == [8, 10, 9]


def test_custom_threshold():
    long_shifts, _ = process.process(sample_df(), long_hours=9)
    assert list(long_shifts["hours"]) == [10]


def test_summary_per_person():
    _, summary = process.process(sample_df())
    result = {row["name"]: (row["hours"], row["pay"]) for _, row in summary.iterrows()}
    assert result == {"Давид": (23, 2760), "Ірина": (17, 2210)}


def test_missing_file(tmp_path):
    with pytest.raises(FileNotFoundError):
        process.load_shifts(tmp_path / "nope.csv")


def test_missing_columns(tmp_path):
    path = tmp_path / "bad.csv"
    path.write_text("date,name,hours\n2026-12-01,Давид,8\n", encoding="utf-8")
    with pytest.raises(ValueError, match="rate"):
        process.load_shifts(path)


def test_non_numeric_hours(tmp_path):
    path = tmp_path / "bad.csv"
    path.write_text("date,name,hours,rate\n2026-12-01,Давид,вісім,120\n", encoding="utf-8")
    with pytest.raises(ValueError, match="hours"):
        process.load_shifts(path)


def test_main_writes_excel_with_two_sheets(tmp_path):
    source = tmp_path / "shifts.csv"
    sample_df().to_csv(source, index=False)
    output = tmp_path / "result.xlsx"

    code = process.main([str(source), "-o", str(output)])

    assert code == 0
    workbook = load_workbook(output)
    assert workbook.sheetnames == ["Довгі зміни", "Підсумки"]


def test_main_returns_error_code_for_missing_file(tmp_path, capsys):
    code = process.main([str(tmp_path / "nope.csv"), "-o", str(tmp_path / "out.xlsx")])
    assert code == 1
    assert "Файл не знайдено" in capsys.readouterr().err
