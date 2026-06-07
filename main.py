
"""
Табель vs СКУД PostgreSQL.

Использование:
  python main.py --clear              # Очистить БД и импортировать всё
  python main.py                      # Импорт без очистки
  python main.py --import-only        # Только импорт, без отчёта
  python main.py --report-only        # Только отчёт, без импорта
  python main.py --employee "Иванов"  # Отчёт по конкретному сотруднику
  python main.py --start 2025-04-01 --end 2025-04-30
"""

import asyncio
import argparse
import logging
import os

from config import TABEL_DIR, CKUD_DIR, OUTPUT_FILE

logging.basicConfig(
    level=logging.WARNING,
    format="%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

async def run(args: argparse.Namespace):
    from db import init_db, clear_all
    from parse_tabel import import_all_tabels
    from parse_ckud import import_all_ckud, calculate_ckud_hours
    from report import generate_report, print_stats, quick_view

    print("ТАБЕЛЬ vs СКУД PostgreSQL")
    print("   • Нет выхода 18:30")
    print("   • Нет входа  не был")
    print("=" * 60)

    await init_db()

    if args.clear:
        await clear_all()

    if not args.report_only:

        if os.path.isdir(args.tabel_dir):
            await import_all_tabels(args.tabel_dir)
        else:
            print(f" Папка табелей не найдена: {args.tabel_dir}")

        if os.path.isdir(args.ckud_dir):
            await import_all_ckud(args.ckud_dir)
        else:
            print(f" Папка СКУД не найдена: {args.ckud_dir}")

        await calculate_ckud_hours()

    if not args.import_only:
        await print_stats()
        await generate_report(
            output_file=args.output,
            start_date=args.start,
            end_date=args.end,
            employee_name=args.employee,
        )
        await quick_view(args.top)

    print("\nГотово!")

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Сравнение табеля и СКУД",
        formatter_class=argparse.RawTextHelpFormatter,
    )
    p.add_argument(
        "--clear", action="store_true",
        help="Очистить все таблицы перед импортом",
    )
    p.add_argument(
        "--import-only", action="store_true",
        help="Только импорт данных (без отчёта)",
    )
    p.add_argument(
        "--report-only", action="store_true",
        help="Только отчёт (без импорта)",
    )
    p.add_argument(
        "--tabel-dir", default=TABEL_DIR,
        help=f"Папка с табелями (по умолч.: {TABEL_DIR})",
    )
    p.add_argument(
        "--ckud-dir", default=CKUD_DIR,
        help=f"Папка с файлами СКУД (по умолч.: {CKUD_DIR})",
    )
    p.add_argument(
        "--output", default=OUTPUT_FILE,
        help=f"Имя файла отчёта (по умолч.: {OUTPUT_FILE})",
    )
    p.add_argument(
        "--start", default=None, metavar="YYYY-MM-DD",
        help="Начальная дата для отчёта",
    )
    p.add_argument(
        "--end", default=None, metavar="YYYY-MM-DD",
        help="Конечная дата для отчёта",
    )
    p.add_argument(
        "--employee", default=None, metavar="ФИО",
        help="Фильтр по сотруднику (ILIKE %%ФИО%%)",
    )
    p.add_argument(
        "--top", type=int, default=20,
        help="Сколько строк показать в топе расхождений (по умолч.: 20)",
    )
    return p

def main():
    parser = build_parser()
    args   = parser.parse_args()
    asyncio.run(run(args))

if __name__ == "__main__":
    main()
