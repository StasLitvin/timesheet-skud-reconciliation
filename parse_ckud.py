'''
Парсер СКУД. Данные в ячейках Excel.

Ожидаемый заголовок:
  Дата/время | Субъект | Идентификатор | Событие | Источник | Группа доступа | Подразделение
'''

import logging
import os
import re
from datetime import datetime
from typing import Optional

import pandas as pd
from sqlalchemy import text as sql_text

from config import DEFAULT_EXIT_TIME
from db import engine, bulk_get_or_create_employees, with_deadlock_retry

log = logging.getLogger(__name__)

def find_ckud_header(df: pd.DataFrame) -> Optional[tuple[int, dict]]:
    '''
    Ищет строку-заголовок среди первых 15 строк.
    Возвращает (row_index, {field: col_index}) или None.
    '''
    keywords = {
        'dt':     ['дата', 'время'],
        'name':   ['субъект', 'сотрудник', 'фио'],
        'event':  ['событие', 'действие'],
        'card':   ['идентификатор', 'карта'],
        'source': ['источник', 'устройство'],
        'group':  ['группа'],
        'dept':   ['подразделение', 'отдел'],
    }

    for ri in range(min(15, len(df))):
        row = [str(v).strip().lower() for v in df.iloc[ri].tolist()]
        found: dict[str, int] = {}

        for ci, val in enumerate(row):
            if not val or val == 'nan':
                continue
            for field, kws in keywords.items():
                if field not in found:
                    for kw in kws:
                        if kw in val:
                            found[field] = ci
                            break

        if all(k in found for k in ('dt', 'name', 'event')):
            return ri, found

    return None

def parse_event_type(s: str) -> Optional[str]:
    '''Определяет тип события: 'вход' или 'выход'.'''
    sl = s.lower()
    if 'вход' in sl:
        return 'вход'
    if 'выход' in sl:
        return 'выход'
    return None

def parse_dt(val) -> Optional[datetime]:
    '''Конвертирует значение ячейки в datetime.'''
    if isinstance(val, datetime):
        return val
    if isinstance(val, pd.Timestamp):
        return val.to_pydatetime()
    s = str(val).strip()
    for fmt in (
        '%d.%m.%Y %H:%M:%S',
        '%d.%m.%Y %H:%M',
        '%Y-%m-%d %H:%M:%S',
        '%Y-%m-%d %H:%M',
    ):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None

def read_ckud_file(filepath: str) -> list[dict]:
    '''
    Читает Excel-файл СКУД и возвращает список событий:
    [
      {
        'event_datetime': datetime,
        'event_type':     'вход' | 'выход',
        'full_name':      'Иванов Иван Иванович',
        'card_id':        '...',
        'event_raw':      '...',
        'source_device':  '...',
        'access_group':   '...',
        'department':     '...',
      },
      ...
    ]
    '''
    ext = os.path.splitext(filepath)[1].lower()
    xl_engine = 'xlrd' if ext == '.xls' else 'openpyxl'

    try:
        xls = pd.ExcelFile(filepath, engine=xl_engine)
    except Exception as exc:
        print(f'   Не удалось открыть файл: {exc}')
        return []

    records: list[dict] = []

    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet, header=None)
        if df.shape[1] < 3:
            continue

        result = find_ckud_header(df)
        if result is None:
            continue

        hrow, cm = result
        dt_c     = cm['dt']
        name_c   = cm['name']
        event_c  = cm['event']
        card_c   = cm.get('card')
        source_c = cm.get('source')
        group_c  = cm.get('group')
        dept_c   = cm.get('dept')

        def safe_get(row_idx: int, col_idx: Optional[int]) -> Optional[str]:
            if col_idx is None or col_idx >= len(df.columns):
                return None
            val = df.iloc[row_idx, col_idx]
            if pd.isna(val):
                return None
            s = str(val).strip()
            return s if s and s.lower() != 'nan' else None

        for ri in range(hrow + 1, len(df)):
            dv = df.iloc[ri, dt_c]
            if pd.isna(dv):
                continue
            edt = parse_dt(dv)
            if edt is None:
                continue

            nv = df.iloc[ri, name_c]
            if pd.isna(nv) or not str(nv).strip():
                continue
            fname = re.sub(r'\s+', ' ', str(nv).strip())
            if len(fname) < 3:
                continue

            ev_raw = safe_get(ri, event_c) or ''
            etype  = parse_event_type(ev_raw)
            if etype is None:
                continue

            records.append({
                'event_datetime': edt,
                'event_type':     etype,
                'full_name':      fname,
                'card_id':        safe_get(ri, card_c),
                'event_raw':      ev_raw[:200],
                'source_device':  safe_get(ri, source_c),
                'access_group':   safe_get(ri, group_c),
                'department':     safe_get(ri, dept_c),
            })

    return records

async def parse_ckud_file(filepath: str) -> int:
    '''Парсит один файл СКУД и сохраняет в БД.'''
    print(f'\nСКУД: {os.path.basename(filepath)}')

    records = read_ckud_file(filepath)
    print(f'   Записей: {len(records)}')

    if not records:
        print('    Нет данных.')
        return 0

    source_file = os.path.basename(filepath)

    async def _do_save():
        async with engine.begin() as conn:

            employee_dicts = [
                {
                    'full_name':    r['full_name'],
                    'card_id':      r.get('card_id'),
                    'access_group': r.get('access_group'),
                    'department':   r.get('department'),
                }
                for r in records
            ]
            emp_cache = await bulk_get_or_create_employees(conn, employee_dicts)

            rows: list[dict] = []
            for rec in records:
                fn  = rec['full_name']
                eid = emp_cache.get(fn)
                if eid is None:
                    log.warning('Нет employee_id для: %s', fn)
                    continue
                rows.append({
                    'e':   eid,
                    'n':   fn,
                    'c':   rec.get('card_id'),
                    'dt':  rec['event_datetime'],
                    'et':  rec['event_type'],
                    'raw': rec.get('event_raw'),
                    'sd':  rec.get('source_device'),
                    'ag':  rec.get('access_group'),
                    'dp':  rec.get('department'),
                    'sf':  source_file,
                })

            if rows:
                await conn.execute(
                    sql_text('''
                        INSERT INTO ckud_events
                            (employee_id, full_name, card_id, event_datetime,
                             event_type, event_raw, source_device,
                             access_group, department, source_file)
                        VALUES
                            (:e, :n, :c, :dt, :et, :raw, :sd, :ag, :dp, :sf)
                    '''),
                    rows,
                )

            return len(rows)

    n = await with_deadlock_retry(_do_save)
    print(f'   В БД: {n}')
    return n

async def calculate_ckud_hours():
    '''
    Агрегирует события СКУД в ckud_hours по правилам:
      Есть вход + выход  last_exit − first_entry
       Есть вход, нет выхода до DEFAULT_EXIT_TIME (18:30)
      Нет входа           запись НЕ создаётся (сотрудник не был)

    ВАЖНО: DEFAULT_EXIT_TIME вставляется как литерал через f-string,
    т.к. asyncpg не поддерживает :param::type синтаксис.
    Значение берётся из config.py — не из пользовательского ввода.
    '''
    print('\n' + '=' * 60)
    print(' РАСЧЁТ ЧАСОВ СКУД')
    print(f'   Нет выхода {DEFAULT_EXIT_TIME}')
    print(f'   Нет входа  не был')
    print('=' * 60)

    sql = f'''
        INSERT INTO ckud_hours
            (employee_id, work_date, hours,
             first_entry, last_exit,
             exit_assumed, entry_count, exit_count)
        SELECT
            sub.employee_id,
            sub.work_date,
            CASE
                WHEN sub.last_exit IS NULL THEN
                    GREATEST(0, ROUND(CAST(
                        EXTRACT(EPOCH FROM (
                            (sub.work_date + CAST('{DEFAULT_EXIT_TIME}' AS TIME))
                            - sub.first_entry
                        )) / 3600.0 AS NUMERIC
                    ), 2))
                ELSE
                    GREATEST(0, ROUND(CAST(
                        EXTRACT(EPOCH FROM (
                            sub.last_exit - sub.first_entry
                        )) / 3600.0 AS NUMERIC
                    ), 2))
            END                                                         AS hours,
            sub.first_entry,
            COALESCE(
                sub.last_exit,
                sub.work_date + CAST('{DEFAULT_EXIT_TIME}' AS TIME)
            )                                                           AS last_exit,
            CASE WHEN sub.last_exit IS NULL THEN TRUE ELSE FALSE END    AS exit_assumed,
            sub.entry_count,
            sub.exit_count
        FROM (
            SELECT
                employee_id,
                DATE(event_datetime)                                     AS work_date,
                MIN(CASE WHEN event_type = 'вход'
                    THEN event_datetime END)                             AS first_entry,
                MAX(CASE WHEN event_type = 'выход'
                    THEN event_datetime END)                             AS last_exit,
                SUM(CASE WHEN event_type = 'вход'
                    THEN 1 ELSE 0 END)::int                             AS entry_count,
                SUM(CASE WHEN event_type = 'выход'
                    THEN 1 ELSE 0 END)::int                             AS exit_count
            FROM ckud_events
            GROUP BY employee_id, DATE(event_datetime)
        ) sub
        WHERE sub.first_entry IS NOT NULL
    '''

    async with engine.begin() as conn:
        await conn.execute(sql_text('TRUNCATE ckud_hours RESTART IDENTITY'))
        await conn.execute(sql_text(sql))

        r = await conn.execute(sql_text('SELECT COUNT(*) FROM ckud_hours'))
        total = r.scalar()

        r2 = await conn.execute(sql_text(
            'SELECT COUNT(*) FROM ckud_hours WHERE exit_assumed = TRUE'
        ))
        assumed = r2.scalar()

    print(f'   Дневных записей: {total:,}')
    print(f'    Подставлен выход 18:30: {assumed:,}')

async def import_all_ckud(base_dir: str = 'ckud'):
    '''Импортирует все .xls/.xlsx из папки base_dir рекурсивно.'''
    print('\n' + '=' * 60)
    print('ИМПОРТ СКУД')
    print('=' * 60)

    total_files = total_events = 0

    for root, _dirs, files in os.walk(base_dir):
        for fname in sorted(files):
            if not fname.endswith(('.xls', '.xlsx')):
                continue
            if fname.startswith('~$'):
                continue

            fp = os.path.join(root, fname)
            try:
                n = await parse_ckud_file(fp)
                total_files  += 1
                total_events += n
            except Exception as exc:
                print(f'   {fname}: {exc}')
                import traceback
                traceback.print_exc()

    print(f'\nСКУД: {total_files} файлов, {total_events:,} событий')
