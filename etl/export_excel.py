"""
Выгрузка ежемесячного отчёта KazTel из PostgreSQL в Excel.

Создаёт файл excel/KazTel_report_2025.xlsx с листами:
    Описание            — что лежит на каждом листе
    KPI_по_месяцам      — абоненты, отток, выручка, ARPU, долг по месяцам
    Абоненты            — все абоненты с сегментами (основа для сводных таблиц)
    Справочник_тарифов  — тарифы (для XLOOKUP)
    Зона_риска          — активные абоненты с резким падением трафика

Запуск из корня проекта:
    python etl/export_excel.py
"""

from datetime import date
from pathlib import Path
import sys

import pandas as pd
import psycopg2
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT_FILE = ROOT / "excel" / "KazTel_report_2025.xlsx"

# -------------------------------------------------------------
# SQL-запросы для каждого листа
# -------------------------------------------------------------
QUERIES = {
    "KPI_по_месяцам": """
        SELECT m.month_name                                        AS "Месяц",
               SUM(f.is_active)                                    AS "Активные абоненты",
               SUM(f.is_new)                                       AS "Новые",
               COALESCE(SUM(f.is_churned), 0)                      AS "Ушедшие",
               ROUND(COALESCE(SUM(f.is_churned), 0)::numeric
                     / SUM(f.is_active), 4)                        AS "Отток",
               SUM(f.paid_kzt)                                     AS "Выручка, ₸",
               ROUND(SUM(f.paid_kzt) / SUM(f.is_active), 0)        AS "ARPU, ₸",
               SUM(f.debt_kzt)                                     AS "Задолженность, ₸",
               SUM(f.has_debt)                                     AS "Должники"
        FROM bi.fact_subscriber_month f
        JOIN bi.dim_month m ON m.month = f.month
        GROUP BY m.month, m.month_name
        ORDER BY m.month
    """,
    "Абоненты": """
        SELECT subscriber_id   AS "ID абонента",
               gender          AS "Пол",
               age_group       AS "Возраст",
               city_name       AS "Город",
               tariff_name     AS "Тариф",
               status          AS "Статус",
               is_churned      AS "Ушёл (1/0)",
               value_segment   AS "Ценность",
               tickets_group   AS "Обращения",
               risk_status     AS "Зона риска",
               tenure_months   AS "Стаж, мес",
               total_paid_kzt  AS "Оплачено за год, ₸",
               tickets_cnt     AS "Число обращений"
        FROM bi.dim_subscriber
        ORDER BY subscriber_id
    """,
    "Справочник_тарифов": """
        SELECT tariff_name      AS "Тариф",
               tariff_type      AS "Тип",
               monthly_fee_kzt  AS "Абонплата, ₸",
               data_gb          AS "Интернет, ГБ",
               voice_min        AS "Минуты"
        FROM dwh.dim_tariff
        ORDER BY monthly_fee_kzt
    """,
    "Зона_риска": """
        SELECT subscriber_id   AS "ID абонента",
               city_name       AS "Город",
               tariff_name     AS "Тариф",
               value_segment   AS "Ценность",
               tickets_cnt     AS "Число обращений",
               total_paid_kzt  AS "Оплачено за год, ₸"
        FROM bi.dim_subscriber
        WHERE risk_status = 'В зоне риска'
        ORDER BY total_paid_kzt DESC
    """,
}

DESCRIPTION = [
    ("Лист", "Что содержит"),
    ("KPI_по_месяцам", "Ключевые показатели 2025 года по месяцам"),
    ("Абоненты", "Все абоненты с сегментами: основа для сводных таблиц"),
    ("Справочник_тарифов", "Тарифы и абонплата: для подстановки через XLOOKUP"),
    ("Зона_риска", "Активные абоненты, у которых трафик упал больше чем вдвое; "
                   "отсортированы по сумме оплат: кому звонить первым"),
    ("", ""),
    ("Источник", "Хранилище KazTel DWH (PostgreSQL), представления схемы bi"),
    ("Дата выгрузки", date.today().strftime("%d.%m.%Y")),
]

# Форматы чисел для колонок (по названию)
NUMBER_FORMATS = {
    "Отток": "0.00%",
    "Выручка, ₸": "#,##0",
    "ARPU, ₸": "#,##0",
    "Задолженность, ₸": "#,##0",
    "Оплачено за год, ₸": "#,##0",
    "Абонплата, ₸": "#,##0",
    "Активные абоненты": "#,##0",
    "Должники": "#,##0",
}


def read_env(path: Path) -> dict:
    """Читает файл .env вида КЛЮЧ=значение."""
    if not path.exists():
        sys.exit(f"Не найден файл {path}. Создай его по инструкции.")
    settings = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            settings[key.strip()] = value.strip()
    return settings


def fetch(cur, sql: str) -> pd.DataFrame:
    cur.execute(sql)
    columns = [c[0] for c in cur.description]
    df = pd.DataFrame(cur.fetchall(), columns=columns)
    # Decimal из PostgreSQL -> обычные числа, чтобы Excel их понимал
    for col in df.columns:
        if not pd.api.types.is_numeric_dtype(df[col]):
            converted = pd.to_numeric(df[col], errors="coerce")
            if converted.notna().sum() == df[col].notna().sum():
                df[col] = converted
    return df


def style_workbook(path: Path):
    """Оформление: жирные заголовки, ширина колонок, фильтры, форматы чисел."""
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = "A2"

        for col_idx, header in enumerate([c.value for c in ws[1]], start=1):
            letter = get_column_letter(col_idx)
            values = [str(c.value) for c in ws[letter][:200] if c.value is not None]
            width = max(len(v) for v in values) if values else 10
            ws.column_dimensions[letter].width = min(max(width + 2, 10), 60)
            fmt = NUMBER_FORMATS.get(header)
            if fmt:
                for cell in ws[letter][1:]:
                    cell.number_format = fmt

        if ws.title != "Описание":
            ws.auto_filter.ref = ws.dimensions

    wb.save(path)


def main():
    env = read_env(ROOT / ".env")
    try:
        conn = psycopg2.connect(
            host=env.get("PGHOST", "localhost"),
            port=env.get("PGPORT", "5432"),
            dbname=env["PGDATABASE"],
            user=env["PGUSER"],
            password=env.get("PGPASSWORD", ""),
        )
    except (psycopg2.OperationalError, UnicodeDecodeError):
        sys.exit("Не удалось подключиться к базе. Проверь .env и что PostgreSQL запущен.")
    conn.set_client_encoding("UTF8")
    cur = conn.cursor()

    OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    print("Выгружаю данные из базы:")
    with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as writer:
        pd.DataFrame(DESCRIPTION[1:], columns=DESCRIPTION[0]).to_excel(
            writer, sheet_name="Описание", index=False)
        for sheet, sql in QUERIES.items():
            df = fetch(cur, sql)
            df.to_excel(writer, sheet_name=sheet, index=False)
            print(f"  {sheet:<20} {len(df):>7,} строк")

    cur.close()
    conn.close()

    style_workbook(OUT_FILE)
    print(f"\nГотово! Файл: {OUT_FILE}")


if __name__ == "__main__":
    main()
