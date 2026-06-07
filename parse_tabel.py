import os
import re
import psycopg2
from psycopg2.extras import execute_values
import pandas as pd
import numpy as np
from datetime import datetime, date
from collections import defaultdict
import logging
import traceback
import calendar

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

DB_CONFIG = {
    'host': '89.169.164.25',
    'port': 5432,
    'dbname': 'ckud_tabels',
    'user': 'postgres',
    'password': 'Mpu123!'
}

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TABEL_DIR = os.path.join(BASE_DIR, 'tabel')
CKUD_DIR = os.path.join(BASE_DIR, 'ckud')

DORMITORY_KEYWORDS = ['общежитие', 'общеж']
STUDENT_KEYWORDS_DEPT = [
    'студент', 'магистратур', 'аспирант', 'ординатор',
    'проживающие в общежити', 'обучающ',
]
STUDENT_KEYWORDS_POS = [
    'студент', 'магистрант', 'аспирант', 'ординатор',
    'обучающийся', 'слушатель', 'стажер', 'практикант'
]

MONTH_MAP = {
    'январ': 1, 'феврал': 2, 'март': 3, 'апрел': 4,
    'май': 5, 'мая': 5, 'июн': 6, 'июл': 7,
    'август': 8, 'сентябр': 9, 'октябр': 10,
    'ноябр': 11, 'декабр': 12,
}

DAY_CODES = {
    'Я', 'В', 'Б', 'ОТ', 'НН', 'ДО', 'ОЗ', 'К', 'Р', 'У',
    'Г', 'ПР', 'С', 'ОВ', 'ОД', 'Т', 'ПК', 'НО', 'РП', 'НБ',
    'О', 'РВ', 'ОЖ', 'Н', 'НВ', 'ОР', 'КА', 'ДБ', 'ДД', 'КР',
    'Д', 'НОД', 'X', 'Х',
}

def get_connection():
    return psycopg2.connect(**DB_CONFIG)

def normalize_name(name):
    if not name or not isinstance(name, str):
        return ''
    return re.sub(r'\s+', ' ', name.strip())

def safe_str(val):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ''
    return str(val).strip()

def is_dormitory(source):
    if not source:
        return False
    return any(kw in source.lower() for kw in DORMITORY_KEYWORDS)

def is_student_dept(dept):
    if not dept:
        return False
    return any(kw in dept.lower() for kw in STUDENT_KEYWORDS_DEPT)

def is_student_pos(pos):
    if not pos:
        return False
    return any(kw in pos.lower() for kw in STUDENT_KEYWORDS_POS)

def parse_month_year_from_path(filepath):
    """Извлекает месяц и год из пути/имени файла."""
    for text in [
        os.path.basename(filepath),
        os.path.basename(os.path.dirname(filepath)),
        os.path.basename(os.path.dirname(os.path.dirname(filepath))),
        filepath,
    ]:
        tl = text.lower()
        for mname, mnum in MONTH_MAP.items():
            if mname in tl:
                ym = re.search(r'20\d{2}', text)
                if ym:
                    return mnum, int(ym.group())
    return None, None

def open_excel_safe(filepath, dtype=None):
    """Открывает Excel, пробуя разные движки."""
    ext = os.path.splitext(filepath)[1].lower()

    if ext == '.xls':
        engines = ['xlrd', 'openpyxl']
    else:
        engines = ['openpyxl', 'xlrd']
    for engine in engines:
        try:
            return pd.ExcelFile(filepath, engine=engine)
        except Exception:
            continue
    raise Exception(f"Не удалось открыть: {filepath}")

def read_excel_safe(filepath, **kwargs):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == '.xls':
        engines = ['xlrd', 'openpyxl']
    else:
        engines = ['openpyxl', 'xlrd']
    for engine in engines:
        try:
            return pd.read_excel(filepath, engine=engine, **kwargs)
        except Exception:
            continue
    raise Exception(f"Не удалось прочитать: {filepath}")

def create_tables():
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        DROP TABLE IF EXISTS report_combined CASCADE;
        DROP TABLE IF EXISTS ckud_hours_daily CASCADE;
        DROP TABLE IF EXISTS ckud_events CASCADE;
        DROP TABLE IF EXISTS tabel_records CASCADE;
        DROP TABLE IF EXISTS employees CASCADE;
        DROP TABLE IF EXISTS departments CASCADE;

        CREATE TABLE departments (
            id SERIAL PRIMARY KEY,
            name TEXT NOT NULL,
            parent_id INTEGER REFERENCES departments(id),
            level INTEGER DEFAULT 0,
            full_path TEXT,
            level_1 TEXT DEFAULT '',
            level_2 TEXT DEFAULT '',
            level_3 TEXT DEFAULT '',
            level_4 TEXT DEFAULT '',
            level_5 TEXT DEFAULT ''
        );
        CREATE INDEX idx_dept_name ON departments(name);

        CREATE TABLE employees (
            id SERIAL PRIMARY KEY,
            full_name TEXT NOT NULL,
            tab_number TEXT,
            position TEXT,
            employment_type TEXT,
            rate NUMERIC(5,2),
            department_name TEXT,
            parent_department_name TEXT,
            department_id INTEGER REFERENCES departments(id),
            is_student_like BOOLEAN DEFAULT FALSE
        );
        CREATE INDEX idx_emp_name_lower ON employees(LOWER(TRIM(full_name)));
        CREATE INDEX idx_emp_tab ON employees(tab_number);

        CREATE TABLE tabel_records (
            id SERIAL PRIMARY KEY,
            employee_name TEXT NOT NULL,
            tab_number TEXT,
            record_date DATE NOT NULL,
            hours NUMERIC(6,2) DEFAULT 0,
            day_type TEXT,
            month_year TEXT,
            department_name TEXT,
            raw_value TEXT
        );
        CREATE INDEX idx_tabel_emp_date ON tabel_records(employee_name, record_date);
        CREATE INDEX idx_tabel_emp_tab_date ON tabel_records(employee_name, tab_number, record_date);

        CREATE TABLE ckud_events (
            id SERIAL PRIMARY KEY,
            event_datetime TIMESTAMP NOT NULL,
            employee_name TEXT NOT NULL,
            identifier TEXT,
            event_type TEXT,
            source TEXT,
            access_group TEXT,
            department TEXT,
            is_entry BOOLEAN,
            is_exit BOOLEAN,
            is_dormitory_source BOOLEAN DEFAULT FALSE,
            is_student_like BOOLEAN DEFAULT FALSE,
            record_date DATE,
            month_year TEXT
        );
        CREATE INDEX idx_ckud_evt_emp_date ON ckud_events(employee_name, record_date);

        CREATE TABLE ckud_hours_daily (
            id SERIAL PRIMARY KEY,
            employee_name TEXT NOT NULL,
            record_date DATE NOT NULL,
            total_hours NUMERIC(6,2) DEFAULT 0,
            total_hours_no_dorm NUMERIC(6,2) DEFAULT 0,
            entries_count INTEGER DEFAULT 0,
            exits_count INTEGER DEFAULT 0,
            first_entry TIMESTAMP,
            last_exit TIMESTAMP,
            month_year TEXT,
            sources TEXT,
            is_student_like BOOLEAN DEFAULT FALSE
        );
        CREATE INDEX idx_ckud_d_emp_date ON ckud_hours_daily(employee_name, record_date);

        CREATE TABLE report_combined (
            id SERIAL PRIMARY KEY,
            hierarchy_level_1 TEXT DEFAULT '',
            hierarchy_level_2 TEXT DEFAULT '',
            hierarchy_level_3 TEXT DEFAULT '',
            hierarchy_level_4 TEXT DEFAULT '',
            hierarchy_level_5 TEXT DEFAULT '',
            department_full_path TEXT DEFAULT '',
            employee_name TEXT NOT NULL,
            tab_number TEXT DEFAULT '',
            position TEXT DEFAULT '',
            employment_type TEXT DEFAULT '',
            rate NUMERIC(5,2) DEFAULT 0,
            record_date DATE NOT NULL,
            tabel_hours NUMERIC(6,2) DEFAULT 0,
            ckud_hours NUMERIC(6,2) DEFAULT 0,
            hours_difference NUMERIC(6,2) DEFAULT 0,
            month_year TEXT DEFAULT ''
        );
        CREATE INDEX idx_rpt_emp ON report_combined(employee_name);
        CREATE INDEX idx_rpt_date ON report_combined(record_date);
    """)
    conn.commit()
    cur.close()
    conn.close()
    logger.info("Таблицы созданы")

class DepartmentTree:
    """
    Строит дерево подразделений.
    Гарантирует: level_1 = Ректор, level_2 = Проректор, и т.д.
    """

    def __init__(self):
        self.parent_map = {}
        self.children_map = defaultdict(set)
        self.db_ids = {}
        self.hierarchy_cache = {}
        self.roots = set()

    def add_edge(self, child, parent):
        if not child:
            return
        child = child.strip()
        parent = parent.strip() if parent else None

        if child and parent and child != parent:
            self.parent_map[child] = parent
            self.children_map[parent].add(child)
            if parent not in self.parent_map:
                self.parent_map[parent] = None
        elif child:
            if child not in self.parent_map:
                self.parent_map[child] = None

    def _find_roots(self):
        """
        Находит корневые узлы.
        Если среди корней есть 'Ректор' — все 'Проректор по ...'
        и другие сироты подчиняются ему.
        """
        self.roots = set()
        for name, parent in self.parent_map.items():
            if parent is None:
                self.roots.add(name)

        rector_node = None
        for r in self.roots:
            rl = r.lower().strip()
            if rl == 'ректор' or rl == 'ректорат':
                rector_node = r
                break

        if rector_node:
            orphans_to_attach = []
            for r in list(self.roots):
                if r == rector_node:
                    continue
                rl = r.lower()

                if 'проректор' in rl or 'первый проректор' in rl:
                    orphans_to_attach.append(r)

            for orphan in orphans_to_attach:
                self.parent_map[orphan] = rector_node
                self.children_map[rector_node].add(orphan)
                self.roots.discard(orphan)

            logger.info(f"  Ректор найден: '{rector_node}', "
                        f"подчинено проректоров: {len(orphans_to_attach)}")

        logger.info(f"  Корневые узлы ({len(self.roots)}): "
                     f"{list(self.roots)[:5]}")

    def get_chain(self, dept_name, max_depth=15):
        """Цепочка от dept_name до корня."""
        chain = []
        visited = set()
        current = dept_name
        while current and current not in visited and len(chain) < max_depth:
            visited.add(current)
            chain.append(current)
            current = self.parent_map.get(current)
        return chain

    def get_hierarchy(self, dept_name):
        """
        Возвращает (level_1, level_2, level_3, level_4, level_5,
                     full_path, depth).
        level_1 = корень (Ректор).
        """
        if not dept_name:
            return ('', '', '', '', '', '', 0)
        if dept_name in self.hierarchy_cache:
            return self.hierarchy_cache[dept_name]

        chain = self.get_chain(dept_name)
        chain.reverse()

        levels = ['', '', '', '', '']
        for i, name in enumerate(chain):
            if i < 5:
                levels[i] = name

        full_path = ' -> '.join(chain)
        result = (levels[0], levels[1], levels[2], levels[3], levels[4],
                  full_path, len(chain) - 1)
        self.hierarchy_cache[dept_name] = result
        return result

    def save_to_db(self):
        self._find_roots()
        conn = get_connection()
        cur = conn.cursor()

        all_depts = set()
        for child, parent in self.parent_map.items():
            all_depts.add(child)
            if parent:
                all_depts.add(parent)

        inserted = set()
        for iteration in range(30):
            added = 0
            for name in list(all_depts):
                if name in inserted:
                    continue
                parent = self.parent_map.get(name)
                if parent and parent not in inserted:
                    continue
                parent_id = self.db_ids.get(parent) if parent else None
                h = self.get_hierarchy(name)
                try:
                    cur.execute("""
                        INSERT INTO departments
                            (name, parent_id, level, full_path,
                             level_1, level_2, level_3, level_4, level_5)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                        RETURNING id
                    """, (name, parent_id, h[6], h[5],
                          h[0], h[1], h[2], h[3], h[4]))
                    self.db_ids[name] = cur.fetchone()[0]
                    inserted.add(name)
                    added += 1
                    conn.commit()
                except Exception:
                    conn.rollback()
            if added == 0:
                break

        for name in all_depts - inserted:
            h = self.get_hierarchy(name)
            try:
                cur.execute("""
                    INSERT INTO departments
                        (name, parent_id, level, full_path,
                         level_1, level_2, level_3, level_4, level_5)
                    VALUES (%s, NULL, %s, %s, %s, %s, %s, %s, %s)
                    RETURNING id
                """, (name, h[6], h[5], h[0], h[1], h[2], h[3], h[4]))
                self.db_ids[name] = cur.fetchone()[0]
                conn.commit()
            except Exception:
                conn.rollback()

        cur.close()
        conn.close()
        logger.info(f"  Подразделений в БД: {len(self.db_ids)}")

        sample_depts = list(all_depts)[:5]
        for d in sample_depts:
            h = self.get_hierarchy(d)
            logger.info(f"    Пример: {h[5]}")

def find_staff_file():
    for f in os.listdir(BASE_DIR):
        if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$'):
            fl = f.lower()
            if 'shtatny' in fl or 'штатн' in fl or len(f) > 60:
                return os.path.join(BASE_DIR, f)
    for f in os.listdir(BASE_DIR):
        if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$'):
            fp = os.path.join(BASE_DIR, f)
            if os.path.isfile(fp):
                return fp
    return None

def parse_staff_file(filepath):
    logger.info(f"Штатный файл: {os.path.basename(filepath)}")
    df = read_excel_safe(filepath, header=None)
    logger.info(f"  Размер: {df.shape}")

    for i in range(min(5, len(df))):
        vals = [f"[{j}]={repr(v)}" for j, v in enumerate(df.iloc[i]) if pd.notna(v)]
        logger.info(f"  Строка {i}: {', '.join(vals[:10])}")

    header_row = None
    col_map = {}
    for idx in range(min(15, len(df))):
        row_text = ' '.join([str(v).lower().strip() for v in df.iloc[idx] if pd.notna(v)])
        if 'подразделение' in row_text and ('сотрудник' in row_text or 'фио' in row_text or 'работник' in row_text):
            header_row = idx
            for ci, val in enumerate(df.iloc[idx]):
                if pd.isna(val):
                    continue
                vl = str(val).lower().strip()
                if vl in ('подразделение', 'наименование подразделения'):
                    col_map.setdefault('dept', ci)
                elif 'вышестоящ' in vl or 'родительск' in vl or 'головное' in vl:
                    col_map['parent'] = ci
                elif vl in ('сотрудник', 'фио', 'работник', 'фио сотрудника'):
                    col_map['name'] = ci
                elif 'табельн' in vl:
                    col_map['tab'] = ci
                elif 'должность' in vl:
                    col_map['pos'] = ci
                elif 'вид' in vl and ('занятост' in vl or 'договор' in vl):
                    col_map['type'] = ci
                elif 'ставок' in vl or 'ставк' in vl or 'доля' in vl:
                    col_map['rate'] = ci
            break

    if header_row is None or 'name' not in col_map:
        logger.warning("  Заголовок не найден стандартно, пробуем fallback")
        col_map = {'dept': 0, 'name': 1, 'parent': 2, 'tab': 3, 'pos': 4, 'type': 5, 'rate': 6}
        first_text = ' '.join([str(v).lower() for v in df.iloc[0] if pd.notna(v)])
        if 'подразделение' in first_text or 'сотрудник' in first_text:
            df = df.iloc[1:].reset_index(drop=True)
    else:
        df = df.iloc[header_row + 1:].reset_index(drop=True)

    logger.info(f"  Маппинг: {col_map}")

    tree = DepartmentTree()
    employees = []

    for idx, row in df.iterrows():
        try:
            def gcol(key):
                if key in col_map and col_map[key] < len(row):
                    return safe_str(row.iloc[col_map[key]])
                return ''

            name = gcol('name')
            if not name or len(name) < 3 or not re.search(r'[а-яА-ЯёЁ]{2,}', name):
                continue

            dept = gcol('dept')
            parent = gcol('parent')
            tab = gcol('tab')
            pos = gcol('pos')
            emp_type = gcol('type')

            rate = 0.0
            if 'rate' in col_map and col_map['rate'] < len(row):
                rv = row.iloc[col_map['rate']]
                if pd.notna(rv):
                    try:
                        rate = float(str(rv).replace(',', '.'))
                    except ValueError:
                        pass

            tree.add_edge(dept, parent)
            if parent:
                tree.add_edge(parent, None)

            employees.append({
                'full_name': normalize_name(name),
                'department_name': dept,
                'parent_department_name': parent,
                'tab_number': tab,
                'position': pos,
                'employment_type': emp_type,
                'rate': rate,
                'is_student_like': is_student_pos(pos)
            })
        except Exception:
            continue

    logger.info(f"  Сотрудников: {len(employees)}, связей: {len(tree.parent_map)}")
    return employees, tree

def insert_employees(employees, tree):
    conn = get_connection()
    cur = conn.cursor()
    inserted = 0
    for emp in employees:
        dept_id = tree.db_ids.get(emp['department_name'])
        try:
            cur.execute("""
                INSERT INTO employees
                (full_name, tab_number, position, employment_type, rate,
                 department_name, parent_department_name, department_id, is_student_like)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                emp['full_name'], emp['tab_number'], emp['position'],
                emp['employment_type'], emp['rate'],
                emp['department_name'], emp['parent_department_name'],
                dept_id, emp['is_student_like']
            ))
            inserted += 1
        except Exception:
            conn.rollback()
    conn.commit()
    cur.close()
    conn.close()
    logger.info(f"  В БД: {inserted}")

def parse_cell_value(val_str):
    """
    Разбирает текстовое значение ячейки дня.

    Примеры:
      "8,25" (8.25, None)      — рабочий день, 8.25 часов
      "8.25" (8.25, None)
      "В"    (0.0,  "В")       — выходной
      "ДО"   (0.0,  "ДО")      — отпуск за свой счёт
      "7"    (7.0,  None)
      ""     (0.0,  None)       — пустая ячейка
      "НН"   (0.0,  "НН")      — неявка
    """
    s = val_str.strip()
    if not s or s.lower() == 'nan' or s.lower() == 'none':
        return 0.0, None

    upper = s.upper()

    if upper in DAY_CODES:
        return 0.0, upper

    try:
        v = float(s.replace(',', '.'))
        if 0.0 <= v <= 24.0:
            return v, None
    except ValueError:
        pass

    m = re.match(r'^(\d{1,2}):(\d{2})$', s)
    if m:
        h = int(m.group(1)) + int(m.group(2)) / 60.0
        if 0 < h <= 24:
            return h, None

    m2 = re.match(r'^(\d+[.,]?\d*)\s*([А-Яа-яA-Za-z]+)$', s)
    if m2:
        try:
            v = float(m2.group(1).replace(',', '.'))
            code = m2.group(2).upper()
            if 0 < v <= 24:
                return v, code
        except ValueError:
            pass

    m3 = re.match(r'^([А-Яа-яA-Za-z]+)\s*(\d+[.,]?\d*)$', s)
    if m3:
        try:
            v = float(m3.group(2).replace(',', '.'))
            code = m3.group(1).upper()
            if 0 < v <= 24:
                return v, code
        except ValueError:
            pass

    if 1 <= len(s) <= 3 and s.replace('-', '').isalpha():
        return 0.0, upper

    return 0.0, None

def build_day_column_map(df, header_row_idx=0):
    """
    Читает строку-заголовок и строит маппинг:
        день_месяца (1-31)   индекс_колонки

    Обрабатывает:
      - Числа: "01", "1", 1, 1.0
      - Даты datetime: берёт .day
      - Строки дат: "01.05.2025", "2025-05-01 00:00:00"
    """
    day_map = {}
    row = df.iloc[header_row_idx]

    for col_idx in range(len(df.columns)):
        val = row.iloc[col_idx]
        if pd.isna(val):
            continue

        s = str(val).strip()
        if not s or s.lower() in ('nan', 'none', ''):
            continue

        day_num = None

        try:
            d = int(float(s))
            if 1 <= d <= 31:
                day_num = d
        except (ValueError, TypeError):
            pass

        if day_num is None:
            if isinstance(val, (datetime, pd.Timestamp)):
                day_num = val.day

        if day_num is None:
            m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', s)
            if m:
                day_num = int(m.group(3))

        if day_num is None:
            m = re.match(r'^(\d{1,2})[./](\d{1,2})[./](\d{4})', s)
            if m:
                day_num = int(m.group(1))

        if day_num is not None and 1 <= day_num <= 31:
            if day_num not in day_map:
                day_map[day_num] = col_idx

    return day_map

def find_header_row(df):
    """
    Ищет строку-заголовок в табеле.
    Заголовок = строка, содержащая слово 'Сотрудник'/'ФИО' И номера дней 01..31.
    Возвращает (header_row_idx, name_col, tab_col, day_map) или None.
    """
    for idx in range(min(20, len(df))):
        row = df.iloc[idx]

        found_name_col = None
        found_tab_col = None
        found_no_col = None

        for ci, val in enumerate(row):
            if pd.isna(val):
                continue
            s = str(val).strip()
            sl = s.lower()

            if sl in ('сотрудник', 'фио', 'работник', 'ф.и.о.', 'ф.и.о'):
                found_name_col = ci
            elif 'табельн' in sl and 'номер' in sl:
                found_tab_col = ci
            elif sl == 'табельный номер':
                found_tab_col = ci
            elif sl in ('no', '##', '№', 'n'):
                found_no_col = ci

        day_map = build_day_column_map(df, idx)

        if found_name_col is not None and len(day_map) >= 20:
            return idx, found_name_col, found_tab_col, day_map

    for idx in range(min(20, len(df))):
        day_map = build_day_column_map(df, idx)
        if len(day_map) >= 25:

            min_dc = min(day_map.values())
            name_col = None
            for c in range(min_dc):
                samples = df.iloc[idx + 1:idx + 8, c].dropna()
                fio_count = 0
                for sv in samples:
                    svs = str(sv).strip()
                    if (len(svs) > 5
                            and re.search(r'[а-яА-ЯёЁ]{2,}\s+[а-яА-ЯёЁ]', svs)):
                        fio_count += 1
                if fio_count >= 2:
                    name_col = c
                    break
            if name_col is None:
                name_col = 1
            return idx, name_col, None, day_map

    return None

def _parse_tabel_sheet_two_row(df, month, year, month_year, sheet_name):
    """
    Парсер для ДВУХСТРОЧНОГО формата табеля.

    Каждый сотрудник = 2 строки:
      Строка A: [порядк.номер] [ФИО] [Таб.номер] [Итого] [Территория] [пусто...]
      Строка B: [пусто]        [пусто] [пусто]     [пусто]  [8,25] [В] [7] ...

    Часы берутся из СТРОКИ B (следующей после ФИО).
    """
    records = []
    max_day = calendar.monthrange(year, month)[1]

    if df.empty or df.shape[1] < 10:
        return records

    result = find_header_row(df)
    if result is None:
        logger.warning(f"      Заголовок не найден на листе '{sheet_name}'!")
        for i in range(min(5, len(df))):
            vals = [f"[{j}]='{v}'" for j, v in enumerate(df.iloc[i]) if pd.notna(v)]
            logger.warning(f"        Строка {i}: {', '.join(vals[:12])}")
        return records

    header_row, name_col, tab_col, day_cols = result

    logger.info(f"      Заголовок: строка {header_row}, "
                f"name_col={name_col}, tab_col={tab_col}, "
                f"дней={len(day_cols)}, "
                f"диапазон колонок: {min(day_cols.values())}-{max(day_cols.values())}")

    if tab_col is None:
        min_day_col = min(day_cols.values())
        for c in range(name_col + 1, min_day_col):
            samples = df.iloc[header_row + 1: min(header_row + 10, len(df)), c].dropna()
            tab_like = 0
            for sv in samples:
                svs = str(sv).strip()
                if re.search(r'(\d{3,}|ЗК|зк|0000)', svs) and len(svs) < 30:
                    tab_like += 1
            if tab_like >= max(1, len(samples) * 0.3):
                tab_col = c
                break

    parsed_employees = 0
    row_idx = header_row + 1

    while row_idx < len(df):
        row_a = df.iloc[row_idx]

        raw_name = row_a.iloc[name_col] if name_col < len(row_a) else None
        if pd.isna(raw_name) or not str(raw_name).strip():
            row_idx += 1
            continue

        name_val = str(raw_name).strip()
        if name_val.lower() in ('nan', 'none', ''):
            row_idx += 1
            continue

        if len(name_val) < 4:
            row_idx += 1
            continue
        if not re.search(r'[а-яА-ЯёЁ]{2,}', name_val):
            row_idx += 1
            continue

        nl = name_val.lower()
        skip_keywords = ['итого', 'всего', 'total', 'подпись', 'руководитель',
                         'ответственное', 'табель', '---', 'лицо',
                         'подразделение', 'сотрудник', 'unnamed']
        if any(kw in nl for kw in skip_keywords):
            row_idx += 1
            continue

        words = [w for w in name_val.split() if len(w) >= 1]
        if len(words) < 2:
            row_idx += 1
            continue

        is_employee_start = False
        col0_val = str(row_a.iloc[0]).strip() if pd.notna(row_a.iloc[0]) else ''
        try:
            float(col0_val)
            is_employee_start = True
        except ValueError:

            if words[0][0].isupper():
                is_employee_start = True

        if not is_employee_start:
            row_idx += 1
            continue

        tab_num = ''
        if tab_col is not None and tab_col < len(row_a):
            tv = row_a.iloc[tab_col]
            if pd.notna(tv):
                tab_num = str(tv).strip()
                if tab_num.lower() in ('nan', 'none'):
                    tab_num = ''
                if tab_num.endswith('.0'):
                    tab_num = tab_num[:-2]

        employee_name = normalize_name(name_val)

        data_row_idx = row_idx + 1
        if data_row_idx >= len(df):

            data_row_idx = row_idx

        row_b = df.iloc[data_row_idx]
        row_has_data = False

        for day_num, col_idx in day_cols.items():
            if day_num > max_day:
                continue
            try:
                record_date = date(year, month, day_num)
            except ValueError:
                continue

            raw_val = ''
            if col_idx < len(row_b):
                cell = row_b.iloc[col_idx]
                if pd.notna(cell):
                    raw_val = str(cell).strip()
                    if raw_val.lower() in ('nan', 'none'):
                        raw_val = ''

            hours, code = parse_cell_value(raw_val)
            day_type = code if code else ('work' if hours > 0 else 'empty')

            if hours > 0 or code:
                row_has_data = True

            records.append({
                'employee_name': employee_name,
                'tab_number': tab_num,
                'record_date': record_date,
                'hours': hours,
                'day_type': day_type,
                'month_year': month_year,
                'department_name': sheet_name,
                'raw_value': raw_val[:100]
            })

        if row_has_data:
            parsed_employees += 1

        if data_row_idx == row_idx + 1:
            row_idx += 2
        else:
            row_idx += 1

    logger.info(f"      Сотрудников с данными: {parsed_employees}")
    return records

def _parse_tabel_sheet_single_row(df, month, year, month_year, sheet_name):
    """
    Fallback парсер для ОДНОСТРОЧНОГО формата табеля.
    Каждый сотрудник = 1 строка, часы в той же строке.
    Используется если двухстрочный парсер не нашёл данных.
    """
    records = []
    max_day = calendar.monthrange(year, month)[1]

    result = find_header_row(df)
    if result is None:
        return records

    header_row, name_col, tab_col, day_cols = result

    for idx in range(header_row + 1, len(df)):
        row = df.iloc[idx]

        raw_name = row.iloc[name_col] if name_col < len(row) else None
        if pd.isna(raw_name):
            continue
        name_val = str(raw_name).strip()
        if len(name_val) < 4 or not re.search(r'[а-яА-ЯёЁ]{2,}', name_val):
            continue

        nl = name_val.lower()
        if any(kw in nl for kw in ['итого', 'всего', 'подпись', 'руководитель']):
            continue

        words = name_val.split()
        if len(words) < 2 or not words[0][0].isupper():
            continue

        tab_num = ''
        if tab_col is not None and tab_col < len(row):
            tv = row.iloc[tab_col]
            if pd.notna(tv):
                tab_num = str(tv).strip()
                if tab_num.endswith('.0'):
                    tab_num = tab_num[:-2]

        employee_name = normalize_name(name_val)

        for day_num, col_idx in day_cols.items():
            if day_num > max_day:
                continue
            try:
                record_date = date(year, month, day_num)
            except ValueError:
                continue

            raw_val = ''
            if col_idx < len(row):
                cell = row.iloc[col_idx]
                if pd.notna(cell):
                    raw_val = str(cell).strip()

            hours, code = parse_cell_value(raw_val)
            day_type = code if code else ('work' if hours > 0 else 'empty')

            records.append({
                'employee_name': employee_name,
                'tab_number': tab_num,
                'record_date': record_date,
                'hours': hours,
                'day_type': day_type,
                'month_year': month_year,
                'department_name': sheet_name,
                'raw_value': raw_val[:100]
            })

    return records

def parse_tabel_file(filepath):
    """
    Читает файл табеля. Ключевое: dtype=str чтобы pandas не
    конвертировал числа и даты автоматически.
    """
    logger.info(f"Табель: {os.path.basename(filepath)}")

    month, year = parse_month_year_from_path(filepath)
    if not month or not year:
        month, year = _extract_period_from_content(filepath)
    if not month or not year:
        logger.error(f"  Период не определен, пропуск")
        return []

    month_year = f"{year}-{month:02d}"
    logger.info(f"  Период: {month_year}")

    ext = os.path.splitext(filepath)[1].lower()
    xl_engine = 'xlrd' if ext == '.xls' else 'openpyxl'

    try:
        xls = pd.ExcelFile(filepath, engine=xl_engine)
    except Exception:

        alt_engine = 'openpyxl' if xl_engine == 'xlrd' else 'xlrd'
        try:
            xls = pd.ExcelFile(filepath, engine=alt_engine)
            xl_engine = alt_engine
        except Exception as e:
            logger.error(f"  Ошибка открытия: {e}")
            return []

    all_records = []

    for sheet_name in xls.sheet_names:
        try:

            df = pd.read_excel(
                xls, sheet_name=sheet_name,
                header=None, dtype=str,
            )
            logger.info(f"    Лист '{sheet_name}': {df.shape[0]}x{df.shape[1]}")

            if df.shape[0] < 3 or df.shape[1] < 10:
                logger.info(f"    Слишком маленький лист, пропуск")
                continue

            records = _parse_tabel_sheet_two_row(
                df, month, year, month_year, sheet_name
            )

            non_zero = sum(1 for r in records if r['hours'] > 0)
            if non_zero == 0 and records:
                logger.info(f"      Двухстрочный: 0 часов. Пробуем однострочный...")
                records_alt = _parse_tabel_sheet_single_row(
                    df, month, year, month_year, sheet_name
                )
                non_zero_alt = sum(1 for r in records_alt if r['hours'] > 0)
                if non_zero_alt > non_zero:
                    logger.info(f"      Однострочный лучше: {non_zero_alt} ненулевых")
                    records = records_alt

            all_records.extend(records)

            non_zero_final = sum(1 for r in records if r['hours'] > 0)
            logger.info(f"    -> {len(records)} записей, "
                        f"из них ненулевых: {non_zero_final}")

        except Exception as e:
            logger.error(f"    Ошибка листа '{sheet_name}': {e}")
            traceback.print_exc()

    logger.info(f"  Итого: {len(all_records)}")

    non_zero_total = [r for r in all_records if r['hours'] > 0]
    logger.info(f"  Ненулевых: {len(non_zero_total)}")
    for r in non_zero_total[:3]:
        logger.info(f"    Пример: {r['employee_name']} | {r['record_date']} | "
                     f"{r['hours']}ч | raw='{r['raw_value']}'")

    return all_records

def _extract_period_from_content(filepath):
    try:
        df = read_excel_safe(filepath, header=None, nrows=30)
        text = ' '.join(df.astype(str).values.flatten()).lower()
        for mname, mnum in MONTH_MAP.items():
            if mname in text:
                ym = re.search(r'20\d{2}', text)
                if ym:
                    return mnum, int(ym.group())
    except Exception:
        pass
    return None, None

def parse_ckud_file(filepath):
    logger.info(f"СКУД: {os.path.basename(filepath)}")

    month, year = parse_month_year_from_path(filepath)
    month_year = f"{year}-{month:02d}" if month and year else 'unknown'

    try:
        xls = open_excel_safe(filepath)
    except Exception as e:
        logger.error(f"  Ошибка: {e}")
        return []

    all_events = []
    for sheet_name in xls.sheet_names:
        try:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            events = _parse_ckud_sheet(df, month_year, sheet_name)
            all_events.extend(events)
            logger.info(f"    Лист '{sheet_name}': {len(events)} событий")
        except Exception as e:
            logger.error(f"    Ошибка: {e}")
            traceback.print_exc()

    logger.info(f"  Итого: {len(all_events)}")
    return all_events

def _parse_ckud_sheet(df, month_year, sheet_name):
    events = []
    header_row = None
    col_map = {}

    for idx in range(min(20, len(df))):
        row = df.iloc[idx]
        found = {}
        for ci, val in enumerate(row):
            if pd.isna(val):
                continue
            v = str(val).strip()
            vl = v.lower()
            if vl == 'дата/время' or ('дата' in vl and 'врем' in vl):
                found['datetime'] = ci
            elif 'субъект' in vl:
                found['subject'] = ci
            elif 'идентификатор' in vl:
                found['identifier'] = ci
            elif 'событие' in vl:
                found['event'] = ci
            elif vl == 'источник':
                found['source'] = ci
            elif 'группа доступа' in vl:
                found['access_group'] = ci
            elif vl == 'подразделение':
                found['department'] = ci

        if 'datetime' in found and 'subject' in found:
            header_row = idx
            col_map = found
            break

    if header_row is None:
        logger.warning(f"    Заголовок СКУД не найден: '{sheet_name}'")
        return events

    for idx in range(header_row + 1, len(df)):
        row = df.iloc[idx]

        dt_raw = row.iloc[col_map['datetime']]
        if pd.isna(dt_raw):
            continue
        event_dt = _parse_ckud_dt(dt_raw)
        if event_dt is None:
            continue

        subj_raw = row.iloc[col_map['subject']]
        if pd.isna(subj_raw):
            continue
        subj = str(subj_raw).strip()
        if not subj or len(subj) < 3 or subj.lower().startswith('охрана'):
            continue

        def gc(key):
            if key in col_map and col_map[key] < len(row):
                v = row.iloc[col_map[key]]
                return str(v).strip() if pd.notna(v) else ''
            return ''

        event_text = gc('event')
        source = gc('source')
        access_group = gc('access_group')
        department = gc('department')
        identifier = gc('identifier')

        el = event_text.lower()
        entry = ('вход' in el)
        exit_ = ('выход' in el) and ('вход' not in el)
        if 'запрос на вход' in el and 'фактическ' in el:
            entry = True
            exit_ = False

        dorm = is_dormitory(source)
        student = is_student_dept(department)
        if not student and access_group:
            if any(kw in access_group.lower() for kw in ['студент', 'магистратур', 'проживающ']):
                student = True

        events.append({
            'event_datetime': event_dt,
            'employee_name': normalize_name(subj),
            'identifier': identifier,
            'event_type': event_text,
            'source': source,
            'access_group': access_group,
            'department': department,
            'is_entry': entry,
            'is_exit': exit_,
            'is_dormitory_source': dorm,
            'is_student_like': student,
            'record_date': event_dt.date(),
            'month_year': month_year
        })

    return events

def _parse_ckud_dt(val):
    if isinstance(val, (datetime, pd.Timestamp)):
        return val if isinstance(val, datetime) else val.to_pydatetime()
    s = str(val).strip()
    if not s or s in ('nan', 'None', 'NaT'):
        return None

    for pat, fmt in [
        (r'^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})$', 'dmy'),
        (r'^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2})$', 'dmy'),
        (r'^(\d{4})-(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2}):(\d{2})$', 'ymd'),
        (r'^(\d{4})-(\d{1,2})-(\d{1,2})T(\d{1,2}):(\d{2}):(\d{2})$', 'ymd'),
    ]:
        m = re.match(pat, s)
        if m:
            g = [int(x) for x in m.groups()]
            try:
                if fmt == 'dmy':
                    d, mo, y = g[0], g[1], g[2]
                else:
                    y, mo, d = g[0], g[1], g[2]
                h = g[3] if len(g) > 3 else 0
                mi = g[4] if len(g) > 4 else 0
                sec = g[5] if len(g) > 5 else 0
                return datetime(y, mo, d, h, mi, sec)
            except (ValueError, IndexError):
                continue

    try:
        return pd.to_datetime(s, dayfirst=True).to_pydatetime()
    except Exception:
        return None

def insert_tabel_records(records):
    if not records:
        return
    conn = get_connection()
    cur = conn.cursor()
    batch = [(r['employee_name'], r.get('tab_number', ''), r['record_date'],
              r['hours'], r.get('day_type', ''), r.get('month_year', ''),
              r.get('department_name', ''), r.get('raw_value', ''))
             for r in records]
    execute_values(cur, """
        INSERT INTO tabel_records
        (employee_name, tab_number, record_date, hours, day_type,
         month_year, department_name, raw_value)
        VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    cur.close()
    conn.close()
    logger.info(f"    -> БД tabel_records: {len(batch)}")

def insert_ckud_events(events):
    if not events:
        return
    conn = get_connection()
    cur = conn.cursor()
    batch = [(e['event_datetime'], e['employee_name'], e.get('identifier', ''),
              e.get('event_type', ''), e.get('source', ''), e.get('access_group', ''),
              e.get('department', ''), e['is_entry'], e['is_exit'],
              e['is_dormitory_source'], e['is_student_like'],
              e['record_date'], e.get('month_year', ''))
             for e in events]
    execute_values(cur, """
        INSERT INTO ckud_events
        (event_datetime, employee_name, identifier, event_type, source,
         access_group, department, is_entry, is_exit,
         is_dormitory_source, is_student_like, record_date, month_year)
        VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    cur.close()
    conn.close()
    logger.info(f"    -> БД ckud_events: {len(batch)}")

def calculate_ckud_hours():
    logger.info("Подсчет часов СКУД по парам вход/выход...")
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("TRUNCATE TABLE ckud_hours_daily")

    cur.execute("""
        SELECT DISTINCT employee_name, record_date, month_year
        FROM ckud_events WHERE record_date IS NOT NULL
    """)
    combos = cur.fetchall()
    logger.info(f"  Пар (сотрудник, день): {len(combos)}")

    cur.execute("SELECT LOWER(TRIM(full_name)) FROM employees WHERE is_student_like = TRUE")
    student_names = set(r[0] for r in cur.fetchall())

    batch = []
    for emp_name, rec_date, m_year in combos:
        cur.execute("""
            SELECT event_datetime, is_entry, is_exit,
                   is_dormitory_source, is_student_like, source
            FROM ckud_events
            WHERE employee_name = %s AND record_date = %s
            ORDER BY event_datetime
        """, (emp_name, rec_date))
        rows = cur.fetchall()
        if not rows:
            continue

        person_student = (any(r[4] for r in rows)
                          or (emp_name.lower().strip() in student_names))

        all_ev = [(r[0], r[1], r[2]) for r in rows]
        nodorm_ev = [(r[0], r[1], r[2]) for r in rows
                     if not (person_student and r[3])]

        total_h = _calc_hours(all_ev)
        nodorm_h = _calc_hours(nodorm_ev)

        entries = sum(1 for r in rows if r[1])
        exits = sum(1 for r in rows if r[2])
        first_e = min((r[0] for r in rows if r[1]), default=None)
        last_x = max((r[0] for r in rows if r[2]), default=None)
        srcs = '; '.join(sorted(set(r[5] for r in rows if r[5])))[:500]

        batch.append((emp_name, rec_date,
                       round(total_h, 2), round(nodorm_h, 2),
                       entries, exits, first_e, last_x,
                       m_year, srcs, person_student))

        if len(batch) >= 3000:
            _flush_ckud(cur, conn, batch)
            batch = []

    if batch:
        _flush_ckud(cur, conn, batch)

    conn.commit()
    cur.execute("SELECT COUNT(*) FROM ckud_hours_daily WHERE total_hours > 0")
    logger.info(f"  Записей с часами: {cur.fetchone()[0]}")
    cur.close()
    conn.close()

def _flush_ckud(cur, conn, batch):
    execute_values(cur, """
        INSERT INTO ckud_hours_daily
        (employee_name, record_date, total_hours, total_hours_no_dorm,
         entries_count, exits_count, first_entry, last_exit,
         month_year, sources, is_student_like)
        VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    batch.clear()

def _calc_hours(events):
    total_sec = 0
    last_entry = None
    for dt, is_entry, is_exit in events:
        if is_entry:
            if last_entry is None:
                last_entry = dt
        elif is_exit and last_entry is not None:
            delta = (dt - last_entry).total_seconds()
            if 0 < delta <= 86400:
                total_sec += delta
            last_entry = None
    return total_sec / 3600.0

def build_report(tree):
    logger.info("Сводная таблица...")
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("TRUNCATE TABLE report_combined")

    cur.execute("""
        SELECT id, full_name, tab_number, position, employment_type, rate,
               department_name, parent_department_name
        FROM employees
    """)
    emp_cache = defaultdict(list)
    for row in cur.fetchall():
        emp_cache[row[1].lower().strip()].append({
            'id': row[0], 'name': row[1], 'tab': row[2] or '',
            'pos': row[3] or '', 'type': row[4] or '',
            'rate': row[5] or 0, 'dept': row[6] or '', 'parent': row[7] or ''
        })

    cur.execute("""
        SELECT employee_name, tab_number, record_date,
               SUM(hours)::float, MIN(month_year), MIN(department_name)
        FROM tabel_records WHERE record_date IS NOT NULL
        GROUP BY employee_name, tab_number, record_date
    """)
    tabel_rows = cur.fetchall()
    logger.info(f"  Табель (сгруппированных): {len(tabel_rows)}")

    cur.execute("""
        SELECT employee_name, record_date,
               total_hours_no_dorm::float, month_year
        FROM ckud_hours_daily
    """)
    ckud_map = {}
    for emp, dt, hrs, my in cur.fetchall():
        ckud_map[(emp.lower().strip(), dt)] = (hrs, my)

    tabel_totals = defaultdict(float)
    for emp, tab, dt, hrs, my, dept in tabel_rows:
        tabel_totals[(emp.lower().strip(), dt)] += hrs

    batch = []
    seen_ckud = set()

    for emp_name, tab_num, rec_date, t_hours, m_year, t_dept in tabel_rows:
        emp_key = emp_name.lower().strip()
        ckud_key = (emp_key, rec_date)
        seen_ckud.add(ckud_key)

        ckud_total = ckud_map.get(ckud_key, (0, None))[0]
        total_t = tabel_totals.get(ckud_key, 0)
        ckud_share = ((ckud_total * t_hours / total_t)
                      if total_t > 0 and ckud_total > 0 else 0)
        diff = t_hours - ckud_share

        ei = _find_emp(emp_cache, emp_key, tab_num or '')
        dept_name = ei['dept'] if ei else (t_dept or '')
        h = tree.get_hierarchy(dept_name)

        batch.append((
            h[0], h[1], h[2], h[3], h[4], h[5],
            emp_name, tab_num or '',
            ei['pos'] if ei else '', ei['type'] if ei else '',
            ei['rate'] if ei else 0,
            rec_date, t_hours, round(ckud_share, 2),
            round(diff, 2), m_year or ''
        ))

        if len(batch) >= 5000:
            _flush_report(cur, conn, batch)
            batch = []

    for (emp_key, rec_date), (ckud_hrs, m_year) in ckud_map.items():
        if (emp_key, rec_date) in seen_ckud or ckud_hrs <= 0:
            continue

        ei = _find_emp(emp_cache, emp_key, '')
        if ei:
            h = tree.get_hierarchy(ei['dept'])
            en = ei['name']
        else:
            h = ('', '', '', '', '', '', 0)
            cur.execute("""
                SELECT employee_name FROM ckud_hours_daily
                WHERE LOWER(TRIM(employee_name)) = %s
                  AND record_date = %s LIMIT 1
            """, (emp_key, rec_date))
            nr = cur.fetchone()
            en = nr[0] if nr else emp_key

        batch.append((
            h[0], h[1], h[2], h[3], h[4], h[5],
            en, '',
            ei['pos'] if ei else '', ei['type'] if ei else '',
            ei['rate'] if ei else 0,
            rec_date, 0, round(ckud_hrs, 2),
            round(-ckud_hrs, 2), m_year or ''
        ))

        if len(batch) >= 5000:
            _flush_report(cur, conn, batch)
            batch = []

    if batch:
        _flush_report(cur, conn, batch)

    conn.commit()
    cur.execute("SELECT COUNT(*) FROM report_combined")
    logger.info(f"  report_combined: {cur.fetchone()[0]}")
    cur.execute("SELECT COUNT(*) FROM report_combined WHERE tabel_hours > 0")
    logger.info(f"  с часами табеля > 0: {cur.fetchone()[0]}")
    cur.execute("SELECT COUNT(*) FROM report_combined WHERE ckud_hours > 0")
    logger.info(f"  с часами СКУД > 0: {cur.fetchone()[0]}")
    cur.close()
    conn.close()

def _find_emp(cache, emp_key, tab_num):
    matches = cache.get(emp_key, [])
    if not matches:
        return None
    if tab_num:
        for m in matches:
            if m['tab'] == tab_num:
                return m
    for m in matches:
        if m['type'] and 'основное' in m['type'].lower():
            return m
    return matches[0]

def _flush_report(cur, conn, batch):
    execute_values(cur, """
        INSERT INTO report_combined
        (hierarchy_level_1, hierarchy_level_2, hierarchy_level_3,
         hierarchy_level_4, hierarchy_level_5, department_full_path,
         employee_name, tab_number, position, employment_type, rate,
         record_date, tabel_hours, ckud_hours, hours_difference, month_year)
        VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    batch.clear()

def create_views():
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        DROP VIEW IF EXISTS v_monthly_summary CASCADE;
        CREATE VIEW v_monthly_summary AS
        SELECT
            hierarchy_level_1 AS "Ур.1 (Ректор)",
            hierarchy_level_2 AS "Ур.2 (Проректор)",
            hierarchy_level_3 AS "Ур.3 (Управление/Факультет)",
            hierarchy_level_4 AS "Ур.4 (Центр/Кафедра)",
            hierarchy_level_5 AS "Ур.5 (Отдел/Сектор)",
            employee_name AS "Сотрудник",
            tab_number AS "Таб.номер",
            position AS "Должность",
            employment_type AS "Вид занятости",
            rate AS "Ставка",
            month_year AS "Месяц",
            COUNT(*) FILTER (WHERE tabel_hours > 0 OR ckud_hours > 0)
                AS "Раб.дней",
            ROUND(SUM(tabel_hours)::numeric, 2) AS "Часы табеля",
            ROUND(SUM(ckud_hours)::numeric, 2) AS "Часы СКУД",
            ROUND(SUM(hours_difference)::numeric, 2) AS "Разница"
        FROM report_combined
        GROUP BY hierarchy_level_1, hierarchy_level_2, hierarchy_level_3,
                 hierarchy_level_4, hierarchy_level_5,
                 employee_name, tab_number, position,
                 employment_type, rate, month_year;

        DROP VIEW IF EXISTS v_suspicious CASCADE;
        CREATE VIEW v_suspicious AS
        SELECT *,
            CASE
                WHEN tabel_hours > 0 AND ckud_hours = 0 THEN 'Нет СКУД'
                WHEN tabel_hours = 0 AND ckud_hours > 0 THEN 'Нет табеля'
                WHEN hours_difference > 2 THEN 'Табель >> СКУД'
                WHEN hours_difference < -2 THEN 'СКУД >> Табель'
            END AS status
        FROM report_combined
        WHERE ABS(hours_difference) > 2
           OR (tabel_hours > 0 AND ckud_hours = 0)
           OR (tabel_hours = 0 AND ckud_hours > 0);

        DROP VIEW IF EXISTS v_dept_summary CASCADE;
        CREATE VIEW v_dept_summary AS
        SELECT hierarchy_level_1, hierarchy_level_2,
               hierarchy_level_3, month_year,
            COUNT(DISTINCT employee_name) AS employees,
            ROUND(SUM(tabel_hours)::numeric, 2) AS total_tabel,
            ROUND(SUM(ckud_hours)::numeric, 2) AS total_ckud,
            ROUND(SUM(hours_difference)::numeric, 2) AS total_diff
        FROM report_combined
        GROUP BY hierarchy_level_1, hierarchy_level_2,
                 hierarchy_level_3, month_year
        ORDER BY 1, 2, 3;

        DROP VIEW IF EXISTS v_hierarchy CASCADE;
        CREATE VIEW v_hierarchy AS
        SELECT REPEAT('  ', level) || name AS tree,
               name, level, full_path,
               level_1, level_2, level_3, level_4, level_5
        FROM departments ORDER BY full_path;
    """)
    conn.commit()
    cur.close()
    conn.close()
    logger.info("Views созданы")

def find_files(base_dir):
    files = []
    if not os.path.exists(base_dir):
        logger.warning(f"  Директория не найдена: {base_dir}")
        return files
    for root, dirs, filenames in os.walk(base_dir):
        for fn in sorted(filenames):
            if fn.endswith(('.xlsx', '.xls')) and not fn.startswith('~$'):
                files.append(os.path.join(root, fn))
    return sorted(files)

def main():
    logger.info("=" * 70)
    logger.info("ЗАГРУЗКА ТАБЕЛЕЙ И СКУД (v3)")
    logger.info("=" * 70)

    logger.info("\n[1/8] Создание таблиц...")
    create_tables()

    logger.info("\n[2/8] Штатный файл...")
    sf = find_staff_file()
    tree = DepartmentTree()
    employees = []
    if sf:
        employees, tree = parse_staff_file(sf)
    else:
        logger.warning("  Штатный файл не найден!")

    logger.info("\n[3/8] Подразделения + сотрудники...")
    tree.save_to_db()
    if employees:
        insert_employees(employees, tree)

    logger.info("\n[4/8] Табели...")
    tf = find_files(TABEL_DIR)
    logger.info(f"  Файлов: {len(tf)}")
    total_t = 0
    total_nonzero = 0
    for fp in tf:
        recs = parse_tabel_file(fp)
        if recs:
            insert_tabel_records(recs)
            total_t += len(recs)
            total_nonzero += sum(1 for r in recs if r['hours'] > 0)
    logger.info(f"  ИТОГО записей: {total_t}, ненулевых: {total_nonzero}")

    logger.info("\n[5/8] СКУД...")
    cf = find_files(CKUD_DIR)
    logger.info(f"  Файлов: {len(cf)}")
    total_c = 0
    for fp in cf:
        evts = parse_ckud_file(fp)
        if evts:
            insert_ckud_events(evts)
            total_c += len(evts)
    logger.info(f"  ИТОГО событий: {total_c}")

    logger.info("\n[6/8] Часы СКУД...")
    calculate_ckud_hours()

    logger.info("\n[7/8] Сводная таблица...")
    build_report(tree)

    logger.info("\n[8/8] Views...")
    create_views()

    _print_stats()
    logger.info("\n" + "=" * 70)
    logger.info("ГОТОВО!")
    logger.info("=" * 70)

def _print_stats():
    conn = get_connection()
    cur = conn.cursor()
    logger.info("\n--- СТАТИСТИКА ---")
    for t in ['departments', 'employees', 'tabel_records', 'ckud_events',
              'ckud_hours_daily', 'report_combined']:
        cur.execute(f"SELECT COUNT(*) FROM {t}")
        logger.info(f"  {t}: {cur.fetchone()[0]}")

    cur.execute("""
        SELECT employee_name, tab_number, month_year,
               COUNT(*) FILTER (WHERE hours > 0) AS work_days,
               ROUND(SUM(hours)::numeric, 2) AS total
        FROM tabel_records
        GROUP BY employee_name, tab_number, month_year
        ORDER BY total DESC LIMIT 5
    """)
    rows = cur.fetchall()
    if rows:
        logger.info("\n--- ТОП-5 ТАБЕЛЬ (по часам) ---")
        for r in rows:
            logger.info(f"  {r[0]} | {r[1]} | {r[2]} | {r[3]} дн | {r[4]} ч")
    else:
        logger.warning("\n--- ТАБЕЛЬ ПУСТ! ---")

    cur.execute("""
        SELECT employee_name, record_date,
               tabel_hours, ckud_hours, hours_difference,
               hierarchy_level_1, hierarchy_level_2
        FROM report_combined
        WHERE tabel_hours > 0 AND ckud_hours > 0
        ORDER BY ABS(hours_difference) DESC LIMIT 5
    """)
    rows = cur.fetchall()
    if rows:
        logger.info("\n--- НАИБОЛЬШИЕ РАСХОЖДЕНИЯ ---")
        for r in rows:
            logger.info(f"  {r[0]} | {r[1]} | Т={r[2]} С={r[3]} Δ={r[4]}")
            logger.info(f"    {r[5]} -> {r[6]}")

    cur.execute("""
        SELECT DISTINCT hierarchy_level_1
        FROM report_combined
        WHERE hierarchy_level_1 != '' LIMIT 10
    """)
    roots = cur.fetchall()
    if roots:
        logger.info("\n--- КОРНЕВЫЕ УРОВНИ ИЕРАРХИИ ---")
        for r in roots:
            logger.info(f"  Level 1: {r[0]}")

    cur.close()
    conn.close()

if __name__ == '__main__':
    main()
