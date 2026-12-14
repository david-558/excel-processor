# Підключаємо pandas (інструмент для таблиць) і називаємо його коротко pd
import pandas as pd

# 1. Відкриваємо файл shifts.csv. Таблиця тепер у змінній df
df = pd.read_csv("shifts.csv")

# 2. Додаємо нову колонку «pay»: години × ставка для кожного рядка
df["pay"] = df["hours"] * df["rate"]

# 3. Фільтр: залишаємо лише зміни довші за 7 годин
long_shifts = df[df["hours"] > 7]

# 4. Підсумки: групуємо за іменем і складаємо години та гроші
summary = df.groupby("name")[["hours", "pay"]].sum().reset_index()

# Показуємо підсумки на екрані
print(summary)

# 5. Створюємо новий Excel-файл result.xlsx із двома аркушами
with pd.ExcelWriter("result.xlsx") as writer:
    long_shifts.to_excel(writer, sheet_name="Довгі зміни", index=False)
    summary.to_excel(writer, sheet_name="Підсумки", index=False)

print("Готово: result.xlsx")