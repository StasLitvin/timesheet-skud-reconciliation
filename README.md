# ckud_tabels — сверка табелей и СКУД

Инструмент сопоставления данных учёта рабочего времени: **табелей** (плановые/учётные часы) и логов **СКУД** (системы контроля и управления доступом — фактические проходы). Извлекает данные из Excel-файлов, в том числе из вставленных в Excel сканов через OCR, импортирует всё в PostgreSQL и строит сводный отчёт по сотрудникам.

## Файлы проекта

- `main.py` — точка входа с CLI: импорт, отчёты, фильтры по сотруднику и периоду.
- `ocr_engine.py` — OCR-движок: извлекает изображения из `.xlsx`/`.xls` и распознаёт текст (Tesseract).
- `parse_ckud.py` — парсер выгрузок СКУД.
- `parse_tabel.py`, `parser_tabel_V2.py` — парсеры табелей (несколько версий).
- `parser_V3.py`, `pars.py` — версии общего парсера.
- `db.py` — работа с PostgreSQL (async).
- `report.py` — формирование сводного отчёта (табель vs СКУД).
- `config.py` — пути к данным (`TABEL_DIR`, `CKUD_DIR`, `OUTPUT_FILE`), настройки Tesseract.
- `test.py` — тесты/проверки.
- `requirements.txt` — зависимости.
- `Shtatnye sotrudniki dlya SKUD (XLSX).xlsx` — справочник сотрудников.

## Команды

```bash
python main.py --clear                 # очистить БД и импортировать всё
python main.py                         # импорт без очистки
python main.py --import-only           # только импорт
python main.py --report-only           # только отчёт
python main.py --employee "Иванов"     # отчёт по сотруднику
python main.py --start 2025-04-01 --end 2025-04-30
```

## Технологии

asyncpg + SQLAlchemy[asyncio], PostgreSQL, openpyxl, xlrd, pandas, Pillow, pytesseract (Tesseract OCR).

## Запуск

```bash
pip install -r requirements.txt
# установите Tesseract OCR в системе и пропишите путь в config.py (TESSERACT_CMD)
python main.py --clear
```

## Замечания

- Несколько версий парсеров (`V2`, `V3`) указывают на итеративную доработку — стоит оставить актуальную и убрать устаревшие.
- OCR нужен для табелей, приходящих сканами внутри Excel.
- Справочник сотрудников содержит персональные данные — рассмотрите исключение из репозитория.
