"""Формирование отчёта Excel."""

import pandas as pd
from sqlalchemy import text, create_engine
from sqlalchemy.ext.asyncio import AsyncConnection

from config import DATABASE_URL_SYNC
from db import engine as async_engine

async def print_stats():
    """Выводит сводную статистику по всем таблицам."""
    async with async_engine.begin() as conn:
        stats: dict[str, int] = {}
        for t in ("employees", "tabel_hours", "ckud_events", "ckud_hours"):
            r = await conn.execute(text(f"SELECT COUNT(*) FROM {t}"))
            stats[t] = r.scalar()

        r = await conn.execute(text(
            "SELECT COUNT(*) FROM ckud_hours WHERE exit_assumed = TRUE"
        ))
        assumed = r.scalar()

    print("\nСТАТИСТИКА:")
    print(f"   Сотрудников:          {stats['employees']:>10,}")
    print(f"   Записей табеля:       {stats['tabel_hours']:>10,}")
    print(f"   Событий СКУД:         {stats['ckud_events']:>10,}")
    print(f"   Дней СКУД (расчёт):   {stats['ckud_hours']:>10,}")
    print(f"   Выход подставлен:     {assumed:>10,}")

async def generate_report(
    output_file: str = "report_comparison.xlsx",
    start_date=None,
    end_date=None,
    employee_name: str = None,
) -> pd.DataFrame:
    """
    Формирует Excel-отчёт из v_comparison.

    Листы:
      • Детализация      — все строки
      • Сводка           — сумма часов по сотруднику
      • Расхождения >1ч  — строки где |разница| > 1 часа
      • Выход подставлен — дни где использовалось 18:30
    """
    print("\n" + "=" * 60)
    print("ФОРМИРОВАНИЕ ОТЧЁТА")
    print("=" * 60)

    query = """
        SELECT
            "Сотрудник",
            "Табельный_номер"  AS "Таб.номер",
            "Подразделение",
            "Дата",
            "Часы_табеля"      AS "Часы табеля",
            "Часы_СКУД"        AS "Часы СКУД",
            "Разница"          AS "Разница (ч)",
            "Код_дня"          AS "Код дня",
            "Первый_вход"      AS "Первый вход",
            "Последний_выход"  AS "Последний выход",
            "Выход_по_умолч"   AS "Выход 18:30"
        FROM v_comparison
        WHERE 1=1
    """
    params: dict = {}

    if start_date:
        query += ' AND "Дата" >= :s'
        params["s"] = start_date
    if end_date:
        query += ' AND "Дата" <= :e'
        params["e"] = end_date
    if employee_name:
        query += ' AND "Сотрудник" ILIKE :n'
        params["n"] = f"%{employee_name}%"

    query += ' ORDER BY "Сотрудник", "Дата"'

    sync_engine = create_engine(DATABASE_URL_SYNC)
    try:
        df = pd.read_sql_query(text(query), sync_engine, params=params)
    finally:
        sync_engine.dispose()

    print(f"   Строк в отчёте: {len(df):,}")

    if len(df) == 0:
        print("    Нет данных для отчёта.")
        return df

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

        df.to_excel(writer, sheet_name="Детализация", index=False)

        summary = (
            df.groupby("Сотрудник")
            .agg({"Часы табеля": "sum", "Часы СКУД": "sum", "Разница (ч)": "sum"})
            .round(2)
            .reset_index()
        )
        summary.columns = ["Сотрудник", "Σ Табель", "Σ СКУД", "Σ Разница"]
        summary = summary.sort_values("Σ Разница", key=abs, ascending=False)
        summary.to_excel(writer, sheet_name="Сводка", index=False)

        problems = df[df["Разница (ч)"].abs() > 1.0]
        if len(problems) > 0:
            problems.to_excel(writer, sheet_name="Расхождения >1ч", index=False)
            print(f"    Расхождений >1ч: {len(problems):,}")

        assumed = df[df["Выход 18:30"] == True]
        if len(assumed) > 0:
            assumed.to_excel(writer, sheet_name="Выход подставлен", index=False)

        for sheet_name, ws in writer.sheets.items():
            for col in ws.columns:
                max_len = max(
                    (len(str(cell.value or "")) for cell in col),
                    default=10,
                )
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 45)

    print(f"   Отчёт сохранён: {output_file}")
    return df

async def quick_view(limit: int = 20):
    """Выводит топ-N строк с наибольшим расхождением."""
    async with async_engine.begin() as conn:
        r = await conn.execute(text(f"""
            SELECT
                "Сотрудник",
                "Дата",
                "Часы_табеля",
                "Часы_СКУД",
                "Разница",
                "Выход_по_умолч"
            FROM v_comparison
            WHERE "Часы_табеля" > 0 OR "Часы_СКУД" > 0
            ORDER BY ABS("Разница") DESC
            LIMIT {limit}
        """))
        rows = r.fetchall()

    if not rows:
        print("\nНет данных для просмотра.")
        return

    print(f"\nТоп-{limit} расхождений:")
    print(f"{'Сотрудник':<35} {'Дата':<12} {'Табель':>7} {'СКУД':>7} {'Δ':>8}  {'Флаг'}")
    print("" * 78)
    for row in rows:
        name  = (str(row[0]) or "")[:33]
        dt    = str(row[1])
        t_h   = float(row[2] or 0)
        c_h   = float(row[3] or 0)
        diff  = float(row[4] or 0)
        flag  = "18:30" if row[5] else ""
        print(f"{name:<35} {dt:<12} {t_h:>7.2f} {c_h:>7.2f} {diff:>8.2f}  {flag}")
