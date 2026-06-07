"""PostgreSQL: таблицы + атомарный UPSERT с защитой от дедлоков."""

import asyncio
import logging
from sqlalchemy.ext.asyncio import create_async_engine
from sqlalchemy import text
from config import DATABASE_URL

log = logging.getLogger(__name__)

engine = create_async_engine(
    DATABASE_URL,
    echo=False,
    pool_size=5,
    max_overflow=10,
    pool_pre_ping=True,
)

async def init_db():
    async with engine.begin() as conn:

        await conn.execute(text("""
            CREATE TABLE IF NOT EXISTS employees (
                id              SERIAL PRIMARY KEY,
                full_name       TEXT NOT NULL,
                tab_number      TEXT,
                card_id         TEXT,
                department      TEXT,
                position        TEXT,
                access_group    TEXT,
                UNIQUE(full_name)
            )
        """))

        await conn.execute(text("""
            CREATE TABLE IF NOT EXISTS tabel_hours (
                id              SERIAL PRIMARY KEY,
                employee_id     INTEGER NOT NULL REFERENCES employees(id),
                work_date       DATE NOT NULL,
                hours           REAL NOT NULL DEFAULT 0,
                day_code        TEXT,
                source_file     TEXT,
                UNIQUE(employee_id, work_date)
            )
        """))

        await conn.execute(text("""
            CREATE TABLE IF NOT EXISTS ckud_events (
                id              SERIAL PRIMARY KEY,
                employee_id     INTEGER REFERENCES employees(id),
                full_name       TEXT NOT NULL,
                card_id         TEXT,
                event_datetime  TIMESTAMP NOT NULL,
                event_type      TEXT NOT NULL,
                event_raw       TEXT,
                source_device   TEXT,
                access_group    TEXT,
                department      TEXT,
                source_file     TEXT
            )
        """))

        await conn.execute(text("""
            CREATE TABLE IF NOT EXISTS ckud_hours (
                id              SERIAL PRIMARY KEY,
                employee_id     INTEGER NOT NULL REFERENCES employees(id),
                work_date       DATE NOT NULL,
                hours           REAL NOT NULL DEFAULT 0,
                first_entry     TIMESTAMP,
                last_exit       TIMESTAMP,
                exit_assumed    BOOLEAN DEFAULT FALSE,
                entry_count     INTEGER DEFAULT 0,
                exit_count      INTEGER DEFAULT 0,
                UNIQUE(employee_id, work_date)
            )
        """))

        for idx in [
            "CREATE INDEX IF NOT EXISTS idx_tabel_ed ON tabel_hours(employee_id, work_date)",
            "CREATE INDEX IF NOT EXISTS idx_ckud_ev  ON ckud_events(employee_id, event_datetime)",
            "CREATE INDEX IF NOT EXISTS idx_ckud_h   ON ckud_hours(employee_id, work_date)",
            "CREATE INDEX IF NOT EXISTS idx_emp_n    ON employees(full_name)",
        ]:
            await conn.execute(text(idx))

        await conn.execute(text("DROP VIEW IF EXISTS v_comparison"))
        await conn.execute(text("""
            CREATE VIEW v_comparison AS
            SELECT
                e.id                                    AS employee_id,
                e.full_name                             AS "Сотрудник",
                e.tab_number                            AS "Табельный_номер",
                e.department                            AS "Подразделение",
                COALESCE(t.work_date, c.work_date)      AS "Дата",
                COALESCE(t.hours, 0)                    AS "Часы_табеля",
                COALESCE(c.hours, 0)                    AS "Часы_СКУД",
                ROUND(CAST(
                    COALESCE(t.hours, 0) - COALESCE(c.hours, 0) AS NUMERIC
                ), 2)                                   AS "Разница",
                t.day_code                              AS "Код_дня",
                c.first_entry                           AS "Первый_вход",
                c.last_exit                             AS "Последний_выход",
                c.exit_assumed                          AS "Выход_по_умолч"
            FROM employees e
            LEFT JOIN tabel_hours t ON e.id = t.employee_id
            FULL OUTER JOIN ckud_hours c
                ON e.id = c.employee_id AND t.work_date = c.work_date
            WHERE COALESCE(t.work_date, c.work_date) IS NOT NULL
        """))

    print("PostgreSQL: таблицы созданы.")

async def clear_all():
    async with engine.begin() as conn:
        await conn.execute(text(
            "TRUNCATE ckud_hours, ckud_events, tabel_hours, employees "
            "RESTART IDENTITY CASCADE"
        ))
    print(" Таблицы очищены.")

_RETRYABLE_MARKERS = (
    "deadlockdetectederror",
    "serializationfailure",
    "40001",
    "40p01",
    "deadlock",
)

def _is_retryable(exc: Exception) -> bool:
    msg = (type(exc).__name__ + str(exc)).lower()
    return any(m in msg for m in _RETRYABLE_MARKERS)

async def with_deadlock_retry(coro_factory, retries: int = 7, base_delay: float = 0.15):
    """
    Выполняет coro_factory() с повтором при дедлоке.
    coro_factory — callable без аргументов, возвращающий coroutine.
    Каждый раз создаётся новый coroutine (важно!).

    Задержки: 0.15 0.30 0.60 1.20 2.40 4.80 9.60 сек
    """
    for attempt in range(retries):
        try:
            return await coro_factory()
        except Exception as exc:
            if _is_retryable(exc) and attempt < retries - 1:
                delay = base_delay * (2 ** attempt)
                log.warning(
                    " Дедлок (попытка %d/%d), повтор через %.2f с — %s",
                    attempt + 1, retries, delay, exc,
                )
                await asyncio.sleep(delay)
            else:
                raise

async def bulk_get_or_create_employees(
    conn,
    employees: list[dict],
) -> dict[str, int]:
    """
    Один SQL-запрос для всех сотрудников вместо N отдельных UPSERT.
    Возвращает: {full_name: employee_id}

    Защита от дедлока:
    - Строки сортируются по full_name одинаковый порядок блокировок
      в любом процессе дедлок структурно невозможен.
    - Один round-trip к БД вместо 3000+.
    """
    if not employees:
        return {}

    seen: dict[str, dict] = {}
    for e in employees:
        name = e["full_name"]
        if name not in seen:
            seen[name] = e

    employees_sorted = sorted(seen.values(), key=lambda x: x["full_name"])

    names       = [e["full_name"]         for e in employees_sorted]
    tab_numbers = [e.get("tab_number")    for e in employees_sorted]
    card_ids    = [e.get("card_id")       for e in employees_sorted]
    departments = [e.get("department")    for e in employees_sorted]
    positions   = [e.get("position")      for e in employees_sorted]
    groups      = [e.get("access_group")  for e in employees_sorted]

    result = await conn.execute(text("""
        INSERT INTO employees
            (full_name, tab_number, card_id, department, position, access_group)
        SELECT
            u.name, u.tab, u.card, u.dept, u.pos, u.grp
        FROM UNNEST(
            :names ::text[],
            :tabs  ::text[],
            :cards ::text[],
            :depts ::text[],
            :poses ::text[],
            :grps  ::text[]
        ) AS u(name, tab, card, dept, pos, grp)
        ON CONFLICT (full_name) DO UPDATE SET
            tab_number   = COALESCE(employees.tab_number,   EXCLUDED.tab_number),
            card_id      = COALESCE(employees.card_id,      EXCLUDED.card_id),
            department   = COALESCE(employees.department,   EXCLUDED.department),
            position     = COALESCE(employees.position,     EXCLUDED.position),
            access_group = COALESCE(employees.access_group, EXCLUDED.access_group)
        RETURNING full_name, id
    """), {
        "names": names,
        "tabs":  tab_numbers,
        "cards": card_ids,
        "depts": departments,
        "poses": positions,
        "grps":  groups,
    })

    return {row[0]: row[1] for row in result.fetchall()}

async def get_or_create_employee(conn, full_name: str, **kwargs) -> int:
    """
    Атомарный UPSERT одного сотрудника.
    Рекомендуется вызывать через with_deadlock_retry.
    """
    result = await conn.execute(text("""
        INSERT INTO employees
            (full_name, tab_number, card_id, department, position, access_group)
        VALUES (:name, :tab, :card, :dept, :pos, :grp)
        ON CONFLICT (full_name) DO UPDATE SET
            tab_number   = COALESCE(employees.tab_number,   EXCLUDED.tab_number),
            card_id      = COALESCE(employees.card_id,      EXCLUDED.card_id),
            department   = COALESCE(employees.department,   EXCLUDED.department),
            position     = COALESCE(employees.position,     EXCLUDED.position),
            access_group = COALESCE(employees.access_group, EXCLUDED.access_group)
        RETURNING id
    """), {
        "name": full_name,
        "tab":  kwargs.get("tab_number"),
        "card": kwargs.get("card_id"),
        "dept": kwargs.get("department"),
        "pos":  kwargs.get("position"),
        "grp":  kwargs.get("access_group"),
    })
    return result.scalar_one()
