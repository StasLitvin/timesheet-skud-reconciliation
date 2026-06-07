import os
import re
import psycopg2
from psycopg2.extras import execute_values
import pandas as pd
import numpy as np
from datetime import datetime, date, timedelta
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

    'январ': 1, 'феврал': 2, 'март': 3, 'марта': 3, 'апрел': 4,
    'май': 5, 'мая': 5, 'июн': 6, 'июл': 7,
    'август': 8, 'сентябр': 9, 'октябр': 10,
    'ноябр': 11, 'декабр': 12,

    'yanvar': 1, 'janvar': 1, 'januar': 1,
    'fevral': 2, 'februar': 2,
    'mart': 3, 'march': 3,
    'aprel': 4, 'april': 4,
    'mai': 5, 'may': 5,
    'iyun': 6, 'june': 6, 'jun': 6,
    'iyul': 7, 'july': 7, 'jul': 7,
    'avg': 8, 'august': 8, 'avgus': 8,
    'sentyabr': 9, 'sent': 9, 'septemb': 9,
    'oktyabr': 10, 'okt': 10, 'octob': 10,
    'noyabr': 11, 'nov': 11, 'novemb': 11,
    'dekabr': 12, 'dec': 12, 'decemb': 12,
}

DAY_CODES = {
    'Я', 'В', 'Б', 'ОТ', 'НН', 'ДО', 'ОЗ', 'К', 'Р', 'У',
    'Г', 'ПР', 'С', 'ОВ', 'ОД', 'Т', 'ПК', 'НО', 'РП', 'НБ',
    'О', 'РВ', 'ОЖ', 'Н', 'НВ', 'ОР', 'КА', 'ДБ', 'ДД', 'КР',
    'Д', 'НОД', 'X', 'Х',

    'ПТД', 'ВМ', 'КМ', 'ПВ', 'ЛЧ', 'СБ', 'ВВ', 'НД', 'ПП',
    'ЧС', 'ВН', 'ЗН', 'УВ', 'СЦ', 'НС', 'ДВ', 'ВУ', 'НК',
    'АД', 'ОН', 'ОС', 'ОБ', 'СВ', 'ВТ', 'ПН', 'ЧТ', 'ПТ',
    'УД', 'КД', 'ОМ',
}

INTERNAL_SOURCE_KEYWORDS = [
    'столовая', 'столов', 'cafeteria', 'canteen',
    'буфет', 'кафе ',
]

ENTRY_KEYWORDS = [
    'вход разрешен', 'вход разрешён', 'проход разрешен',
    'проход разрешён', 'доступ разрешен', 'доступ разрешён',
    'вход по', 'проход по', 'вошел', 'вошёл',
    'запрос на вход', 'идентификация вход',
    'нормальный вход',
    'вход',
]

EXIT_KEYWORDS = [
    'выход разрешен', 'выход разрешён', 'проход на выход',
    'выход по', 'вышел', 'идентификация выход',
    'запрос на выход',
    'нормальный выход',
    'выход',
]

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

def is_internal_source(source):
    if not source:
        return False
    sl = source.lower()
    return any(kw in sl for kw in INTERNAL_SOURCE_KEYWORDS)

def is_student_dept(dept):
    if not dept:
        return False
    return any(kw in dept.lower() for kw in STUDENT_KEYWORDS_DEPT)

def is_student_pos(pos):
    if not pos:
        return False
    return any(kw in pos.lower() for kw in STUDENT_KEYWORDS_POS)

def parse_month_year_from_path(filepath):
    """Определяет месяц и год из пути к файлу (кириллица + латиница)."""
    for text in [
        os.path.basename(filepath),
        os.path.basename(os.path.dirname(filepath)),
        os.path.basename(os.path.dirname(os.path.dirname(filepath))),
        filepath,
    ]:
        tl = text.lower()
        for mname, mnum in sorted(MONTH_MAP.items(), key=lambda x: -len(x[0])):
            if mname in tl:
                ym = re.search(r'20\d{2}', text)
                if ym:
                    return mnum, int(ym.group())
    return None, None

def open_excel_safe(filepath, dtype=None):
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

def detect_entry_exit(event_text):
    if not event_text:
        return False, False
    el = event_text.lower().strip()
    for kw in EXIT_KEYWORDS:
        if kw in el:
            return False, True
    for kw in ENTRY_KEYWORDS:
        if kw in el:
            return True, False
    if 'проход' in el or 'доступ' in el or 'идентификац' in el:
        return True, False
    return False, False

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
            is_internal_source BOOLEAN DEFAULT FALSE,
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
            orphans = [r for r in list(self.roots)
                       if r != rector_node and 'проректор' in r.lower()]
            for orphan in orphans:
                self.parent_map[orphan] = rector_node
                self.children_map[rector_node].add(orphan)
                self.roots.discard(orphan)
            logger.info(f"  Ректор: '{rector_node}', подчинено: {len(orphans)}")
        logger.info(f"  Корневые узлы ({len(self.roots)}): {list(self.roots)[:5]}")

    def get_chain(self, dept_name, max_depth=15):
        chain, visited, current = [], set(), dept_name
        while current and current not in visited and len(chain) < max_depth:
            visited.add(current)
            chain.append(current)
            current = self.parent_map.get(current)
        return chain

    def get_hierarchy(self, dept_name):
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
        for _ in range(30):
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
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id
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
                    VALUES (%s, NULL, %s,%s,%s,%s,%s,%s,%s) RETURNING id
                """, (name, h[6], h[5], h[0], h[1], h[2], h[3], h[4]))
                self.db_ids[name] = cur.fetchone()[0]
                conn.commit()
            except Exception:
                conn.rollback()
        cur.close()
        conn.close()
        logger.info(f"  Подразделений в БД: {len(self.db_ids)}")

def find_staff_file():
    for f in os.listdir(BASE_DIR):
        if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$'):
            fl = f.lower()
            if 'shtatny' in fl or 'штатн' in fl or 'sotrudnik' in fl or 'skud' in fl:
                return os.path.join(BASE_DIR, f)
    for f in os.listdir(BASE_DIR):
        if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$'):
            fp = os.path.join(BASE_DIR, f)
            if os.path.isfile(fp) and os.path.getsize(fp) > 100000:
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

    logger.info(f"  Сотрудников (записей): {len(employees)}")
    unique_names = set(e['full_name'].lower() for e in employees)
    logger.info(f"  Уникальных ФИО: {len(unique_names)}")
    unique_tabs = set(e['tab_number'] for e in employees if e['tab_number'])
    logger.info(f"  Уникальных таб.номеров: {len(unique_tabs)}")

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
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (emp['full_name'], emp['tab_number'], emp['position'],
                  emp['employment_type'], emp['rate'],
                  emp['department_name'], emp['parent_department_name'],
                  dept_id, emp['is_student_like']))
            inserted += 1
        except Exception:
            conn.rollback()
    conn.commit()
    cur.close()
    conn.close()
    logger.info(f"  В БД: {inserted}")

def parse_cell_value(val_str):
    """Парсит значение ячейки табеля: возвращает (часы, код_дня)."""
    s = val_str.strip()
    if not s or s.lower() in ('nan', 'none', ''):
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
            if 0 < v <= 24:
                return v, m2.group(2).upper()
        except ValueError:
            pass

    m3 = re.match(r'^([А-Яа-яA-Za-z]+)\s*(\d+[.,]?\d*)$', s)
    if m3:
        try:
            v = float(m3.group(2).replace(',', '.'))
            if 0 < v <= 24:
                return v, m3.group(1).upper()
        except ValueError:
            pass

    if 1 <= len(s) <= 4 and s.replace('-', '').replace('/', '').isalpha():
        return 0.0, upper

    return 0.0, None

def _is_sequential_numbers(row_values, max_expected=31):
    """
    Проверяет, является ли набор значений строки последовательными
    номерами столбцов (1, 2, 3, ..., N) — а не номерами дней месяца.
    Возвращает True если это номера столбцов (нужно пропустить).
    """
    nums = []
    for v in row_values:
        try:
            n = int(float(v))
            if 1 <= n <= 100:
                nums.append(n)
        except (ValueError, TypeError):
            continue
    if len(nums) < 20:
        return False

    if any(n > max_expected for n in nums):
        return True

    sorted_nums = sorted(set(nums))
    if sorted_nums and sorted_nums[-1] > 31:
        return True

    if len(sorted_nums) >= 2:
        expected_seq = list(range(sorted_nums[0], sorted_nums[-1] + 1))
        if sorted_nums == expected_seq and len(sorted_nums) > 33:
            return True
    return False

def build_day_column_map(df, header_row_idx=0):
    """
    Строит маппинг: номер_дня индекс_столбца.
    Фильтрует строки с номерами столбцов (>31).
    """
    day_map = {}
    row = df.iloc[header_row_idx]

    all_vals = []
    for col_idx in range(len(df.columns)):
        val = row.iloc[col_idx]
        if pd.notna(val):
            all_vals.append(str(val).strip())
        else:
            all_vals.append('')

    if _is_sequential_numbers(all_vals, max_expected=31):
        logger.debug(f"      Строка {header_row_idx}: пропуск (номера столбцов)")
        return {}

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

        if day_num is None and isinstance(val, (datetime, pd.Timestamp)):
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

def _is_name_header_cell(val_str):
    """Проверяет, является ли ячейка заголовком столбца ФИО."""
    sl = val_str.lower().strip()

    if sl in ('сотрудник', 'фио', 'работник', 'ф.и.о.', 'ф.и.о',
              'фамилия имя отчество', 'фамилия, имя, отчество',
              'ф. и. о.'):
        return True

    if 'фамили' in sl or 'фио' in sl or 'ф.и.о' in sl:
        return True
    if sl == 'сотрудник' or sl == 'работник':
        return True
    return False

def _is_tab_header_cell(val_str):
    """Проверяет, является ли ячейка заголовком столбца табельного номера."""
    sl = val_str.lower().strip()
    if ('табельн' in sl and 'номер' in sl) or sl == 'табельный номер':
        return True
    if ('учетн' in sl and 'номер' in sl) or sl == 'учетный номер':
        return True
    if sl in ('таб.номер', 'таб. номер', 'таб.№', 'таб. №'):
        return True
    return False

def _is_position_header_cell(val_str):
    """Проверяет, является ли ячейка заголовком столбца должности."""
    sl = val_str.lower().strip()
    return sl == 'должность' or sl == 'должн.' or 'должност' in sl

def find_header_row(df):
    """
    Ищет строку-заголовок с номерами дней (1..31) и столбцом ФИО.
    Возвращает: (header_row, name_col, tab_col, pos_col, day_cols) или None.
    """
    best_result = None
    best_day_count = 0

    for idx in range(min(25, len(df))):
        row = df.iloc[idx]
        found_name_col = None
        found_tab_col = None
        found_pos_col = None

        for ci, val in enumerate(row):
            if pd.isna(val):
                continue
            sl = str(val).strip()
            if not sl:
                continue
            if _is_name_header_cell(sl):
                found_name_col = ci
            elif _is_tab_header_cell(sl):
                found_tab_col = ci
            elif _is_position_header_cell(sl):
                found_pos_col = ci

        day_map = build_day_column_map(df, idx)

        if found_name_col is not None and len(day_map) >= 15:
            if len(day_map) > best_day_count:
                best_result = (idx, found_name_col, found_tab_col, found_pos_col, day_map)
                best_day_count = len(day_map)

    if best_result and best_day_count >= 15:
        return best_result

    for idx in range(min(25, len(df))):
        day_map = build_day_column_map(df, idx)
        if len(day_map) >= 25:
            min_dc = min(day_map.values())
            name_col = None
            tab_col = None
            pos_col = None

            for c in range(min_dc):
                samples = df.iloc[idx + 1:idx + 8, c].dropna()
                fio_count = sum(1 for sv in samples
                                if len(str(sv).strip()) > 5
                                and re.search(r'[а-яА-ЯёЁ]{2,}\s+[а-яА-ЯёЁ]', str(sv).strip()))
                if fio_count >= 2:
                    name_col = c
                    break

            if name_col is None:

                if min_dc > 1:
                    name_col = 1
                else:
                    name_col = 0

            for c in range(name_col + 1, min_dc):
                samples = df.iloc[idx + 1:min(idx + 10, len(df)), c].dropna()
                tab_like = sum(1 for sv in samples
                               if re.search(r'(\d{3,}|ЗК|зк|0000)', str(sv).strip())
                               and len(str(sv).strip()) < 30)
                if tab_like >= max(1, len(samples) * 0.3):
                    tab_col = c
                    break

            return (idx, name_col, tab_col, pos_col, day_map)

    for idx in range(min(25, len(df))):
        day_map = build_day_column_map(df, idx)
        if len(day_map) >= 20:
            min_dc = min(day_map.values())
            name_col = 1 if min_dc > 1 else 0
            return (idx, name_col, None, None, day_map)

    return None

def _is_fio_row(row, name_col):
    """Проверяет, содержит ли строка ФИО в указанном столбце."""
    raw = row.iloc[name_col] if name_col < len(row) else None
    if pd.isna(raw) or not str(raw).strip():
        return False, ''
    name_val = str(raw).strip()
    if name_val.lower() in ('nan', 'none', ''):
        return False, ''
    if len(name_val) < 4 or not re.search(r'[а-яА-ЯёЁ]{2,}', name_val):
        return False, ''
    nl = name_val.lower()
    skip = ['итого', 'всего', 'total', 'подпись', 'руководитель',
            'ответственное', 'табель', '---', 'лицо',
            'подразделение', 'сотрудник', 'unnamed',
            'исполнитель', 'бухгалтер', 'ректор',
            'отметка', 'ответственный', 'расшифровка',
            'фамилия', 'наименование']
    if any(kw in nl for kw in skip):
        return False, ''

    words = [w for w in name_val.split() if len(w) >= 1]
    if len(words) < 2:
        return False, ''

    first_alpha = None
    for w in words:
        if re.search(r'[а-яА-ЯёЁ]{2,}', w):
            first_alpha = w
            break
    if first_alpha and not first_alpha[0].isupper():
        return False, ''
    return True, name_val

def _extract_fio_from_composite(cell_text):
    """
    Извлекает ФИО из составной ячейки вида:
    '63 . Алексеева Евгения Владимировна 7278 Ведущий документовед'
    Возвращает: (name, tab_number, position) или (name, '', '')
    """
    if not cell_text or not isinstance(cell_text, str):
        return cell_text, '', ''

    text = cell_text.strip()

    m = re.match(
        r'^(\d+)\s*\.\s*'
        r'([А-ЯЁ][а-яёА-ЯЁ]+\s+[А-ЯЁ][а-яёА-ЯЁ]+(?:\s+[А-ЯЁ][а-яёА-ЯЁ]+)?)\s+'
        r'(\S+)\s+'
        r'(.+)$',
        text
    )
    if m:
        return m.group(2).strip(), m.group(3).strip(), m.group(4).strip()

    m2 = re.match(
        r'^([А-ЯЁ][а-яёА-ЯЁ]+\s+[А-ЯЁ][а-яёА-ЯЁ]+(?:\s+[А-ЯЁ][а-яёА-ЯЁ]+)?)\s+'
        r'(\d{3,}[-]?\d*)\s+'
        r'(.+)$',
        text
    )
    if m2:
        return m2.group(1).strip(), m2.group(2).strip(), m2.group(3).strip()

    return text, '', ''

def _count_day_values_in_row(row, day_cols, max_day):
    """Считает количество ненулевых часов и кодов в строке по маппингу дней."""
    hours_count = 0
    codes_count = 0
    total_hours = 0.0

    for day_num, col_idx in day_cols.items():
        if day_num > max_day:
            continue
        if col_idx >= len(row):
            continue
        cell = row.iloc[col_idx]
        if pd.isna(cell):
            continue
        raw = str(cell).strip()
        if raw.lower() in ('nan', 'none', ''):
            continue
        hours, code = parse_cell_value(raw)
        if hours > 0:
            hours_count += 1
            total_hours += hours
        if code:
            codes_count += 1

    return hours_count, codes_count, total_hours

def _parse_tabel_sheet_auto(df, month, year, month_year, sheet_name):
    """
    Универсальный парсер табеля: определяет формат автоматически.

    Поддерживает:
    - Формат A: строка ФИО содержит часы, следующая строка — коды
    - Формат B: строка ФИО содержит коды, следующая строка — часы
    - Формат C: одна строка на сотрудника (часы или коды)
    """
    records = []
    max_day = calendar.monthrange(year, month)[1]

    if df.empty or df.shape[1] < 5:
        return records

    result = find_header_row(df)
    if result is None:
        logger.info(f"      Заголовок не найден")
        return records

    header_row, name_col, tab_col, pos_col, day_cols = result
    logger.info(f"      Заголовок: строка {header_row}, name={name_col}, "
                f"tab={tab_col}, pos={pos_col}, дней={len(day_cols)}")

    if not day_cols or len(day_cols) < 10:
        logger.info(f"      Мало дней ({len(day_cols)}), пропуск")
        return records

    if tab_col is None:
        min_day_col = min(day_cols.values())
        for c in range(name_col + 1, min_day_col):
            samples = df.iloc[header_row + 1: min(header_row + 10, len(df)), c].dropna()
            tab_like = sum(1 for sv in samples
                          if re.search(r'(\d{3,}|ЗК|зк|0000)', str(sv).strip())
                          and len(str(sv).strip()) < 30)
            if tab_like >= max(1, len(samples) * 0.3):
                tab_col = c
                logger.info(f"      Таб.номер обнаружен в столбце {c}")
                break

    format_scores = {'A': 0, 'B': 0, 'C': 0}
    sample_count = 0

    row_idx = header_row + 1
    while row_idx < len(df) and sample_count < 5:
        row_a = df.iloc[row_idx]
        is_fio, name_val = _is_fio_row(row_a, name_col)
        if not is_fio:
            row_idx += 1
            continue

        h_a, c_a, _ = _count_day_values_in_row(row_a, day_cols, max_day)

        next_idx = row_idx + 1
        if next_idx < len(df):
            row_b = df.iloc[next_idx]
            is_fio_b, _ = _is_fio_row(row_b, name_col)
            if not is_fio_b:

                h_b, c_b, _ = _count_day_values_in_row(row_b, day_cols, max_day)

                if h_a > 0 and c_b > 0 and h_a >= c_a:
                    format_scores['A'] += 1
                elif c_a > 0 and h_b > 0 and c_a >= h_a:
                    format_scores['B'] += 1
                elif h_a > 0 and h_b == 0 and c_b == 0:
                    format_scores['C'] += 1
                elif h_b > 0 and h_a == 0:
                    format_scores['B'] += 1
                elif h_a > 0 and h_b == 0:
                    format_scores['A'] += 1
                else:
                    format_scores['C'] += 1
                row_idx = next_idx + 1
            else:

                format_scores['C'] += 1
                row_idx += 1
        else:
            format_scores['C'] += 1
            row_idx += 1

        sample_count += 1

    detected_format = max(format_scores, key=format_scores.get)
    logger.info(f"      Формат: {format_scores} выбран '{detected_format}'")
    logger.info(f"        A = ФИО+часы/коды_ниже, B = ФИО+коды/часы_ниже, C = однострочный")

    parsed_employees = 0
    row_idx = header_row + 1

    while row_idx < len(df):
        row_a = df.iloc[row_idx]
        is_fio, name_val = _is_fio_row(row_a, name_col)
        if not is_fio:
            row_idx += 1
            continue

        employee_name = normalize_name(name_val)
        tab_num = ''
        position = ''

        extracted_name, extracted_tab, extracted_pos = _extract_fio_from_composite(name_val)
        if extracted_tab:
            employee_name = normalize_name(extracted_name)
            tab_num = extracted_tab
            position = extracted_pos

        if tab_col is not None and tab_col < len(row_a):
            tv = row_a.iloc[tab_col]
            if pd.notna(tv):
                t = str(tv).strip()
                if t.lower() not in ('nan', 'none', ''):
                    if t.endswith('.0'):
                        t = t[:-2]
                    tab_num = t

        if pos_col is not None and pos_col < len(row_a):
            pv = row_a.iloc[pos_col]
            if pd.notna(pv):
                p = str(pv).strip()
                if p.lower() not in ('nan', 'none', ''):
                    position = p

        hours_row = None
        codes_row = None
        advance = 1

        if detected_format == 'B':

            codes_row = row_a
            next_idx = row_idx + 1
            if next_idx < len(df):
                row_b = df.iloc[next_idx]
                is_fio_b, _ = _is_fio_row(row_b, name_col)
                if not is_fio_b:
                    hours_row = row_b
                    advance = 2
                else:

                    hours_row = row_a
                    advance = 1
            else:
                hours_row = row_a
                advance = 1

        elif detected_format == 'A':

            hours_row = row_a
            next_idx = row_idx + 1
            if next_idx < len(df):
                row_b = df.iloc[next_idx]
                is_fio_b, _ = _is_fio_row(row_b, name_col)
                if not is_fio_b:
                    codes_row = row_b
                    advance = 2
                else:
                    advance = 1
            else:
                advance = 1

        else:
            hours_row = row_a
            advance = 1

        row_has_data = False

        for day_num, col_idx in day_cols.items():
            if day_num > max_day:
                continue
            try:
                record_date = date(year, month, day_num)
            except ValueError:
                continue

            hours = 0.0
            code = None
            raw_val = ''

            if hours_row is not None and col_idx < len(hours_row):
                cell = hours_row.iloc[col_idx]
                if pd.notna(cell):
                    raw_val = str(cell).strip()
                    if raw_val.lower() not in ('nan', 'none', ''):
                        hours, code = parse_cell_value(raw_val)

            if hours == 0 and code and codes_row is not None and codes_row is not hours_row:

                if col_idx < len(codes_row):
                    cell2 = codes_row.iloc[col_idx]
                    if pd.notna(cell2):
                        raw2 = str(cell2).strip()
                        if raw2.lower() not in ('nan', 'none', ''):
                            h2, c2 = parse_cell_value(raw2)
                            if h2 > 0:
                                hours = h2

            if hours > 0 and code is None and codes_row is not None and codes_row is not hours_row:
                if col_idx < len(codes_row):
                    cell3 = codes_row.iloc[col_idx]
                    if pd.notna(cell3):
                        raw3 = str(cell3).strip()
                        if raw3.lower() not in ('nan', 'none', ''):
                            _, c3 = parse_cell_value(raw3)
                            if c3:
                                code = c3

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

        row_idx += advance

    logger.info(f"      Сотрудников с данными: {parsed_employees}, записей: {len(records)}")
    return records

def _parse_tabel_sheet_fallback_single(df, month, year, month_year, sheet_name):
    """Fallback: однострочный парсинг (каждый сотрудник — одна строка)."""
    records = []
    max_day = calendar.monthrange(year, month)[1]
    result = find_header_row(df)
    if result is None:
        return records
    header_row, name_col, tab_col, pos_col, day_cols = result

    for idx in range(header_row + 1, len(df)):
        row = df.iloc[idx]
        is_fio, name_val = _is_fio_row(row, name_col)
        if not is_fio:
            continue

        employee_name = normalize_name(name_val)
        extracted_name, extracted_tab, extracted_pos = _extract_fio_from_composite(name_val)
        if extracted_tab:
            employee_name = normalize_name(extracted_name)

        tab_num = ''
        if extracted_tab:
            tab_num = extracted_tab
        if tab_col is not None and tab_col < len(row):
            tv = row.iloc[tab_col]
            if pd.notna(tv):
                t = str(tv).strip()
                if t.lower() not in ('nan', 'none', '') and t != '0':
                    if t.endswith('.0'):
                        t = t[:-2]
                    tab_num = t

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
    """Парсит файл табеля (поддерживает оба формата)."""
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
        try:
            xls = pd.ExcelFile(filepath, engine='openpyxl' if xl_engine == 'xlrd' else 'xlrd')
        except Exception as e:
            logger.error(f"  Ошибка: {e}")
            return []

    all_records = []
    for sheet_name in xls.sheet_names:
        try:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=str)
            logger.info(f"    Лист '{sheet_name}': {df.shape[0]}x{df.shape[1]}")
            if df.shape[0] < 3 or df.shape[1] < 5:
                logger.info(f"    Пропуск (мало данных)")
                continue

            records = _parse_tabel_sheet_auto(df, month, year, month_year, sheet_name)

            non_zero = sum(1 for r in records if r['hours'] > 0)
            total_recs = len(records)

            if non_zero == 0 and total_recs > 0:
                logger.info(f"      Нет часов в основном парсере, пробуем fallback...")
                alt = _parse_tabel_sheet_fallback_single(df, month, year, month_year, sheet_name)
                alt_non_zero = sum(1 for r in alt if r['hours'] > 0)
                if alt_non_zero > non_zero:
                    logger.info(f"      Fallback лучше: {alt_non_zero} ненулевых (vs {non_zero})")
                    records = alt
                    non_zero = alt_non_zero

            all_records.extend(records)
            logger.info(f"    -> {len(records)} записей, ненулевых: {non_zero}")

        except Exception as e:
            logger.error(f"    Ошибка листа '{sheet_name}': {e}")
            traceback.print_exc()

    total_nz = sum(1 for r in all_records if r['hours'] > 0)
    logger.info(f"  Итого: {len(all_records)}, ненулевых: {total_nz}")
    return all_records

def _extract_period_from_content(filepath):
    """Извлекает месяц/год из содержимого файла (первые 30 строк)."""
    try:
        df = read_excel_safe(filepath, header=None, nrows=30)
        text = ' '.join(df.astype(str).values.flatten()).lower()
        for mname, mnum in sorted(MONTH_MAP.items(), key=lambda x: -len(x[0])):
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
    entries = sum(1 for e in all_events if e['is_entry'])
    exits = sum(1 for e in all_events if e['is_exit'])
    internal = sum(1 for e in all_events if e['is_internal_source'])
    logger.info(f"  Итого: {len(all_events)} (вх: {entries}, вых: {exits}, внутр: {internal})")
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
            vl = str(val).strip().lower()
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

        entry, exit_ = detect_entry_exit(event_text)
        if not entry and not exit_:
            sl = source.lower() if source else ''
            if 'выход' in sl:
                exit_ = True
            elif 'вход' in sl:
                entry = True
            else:
                entry = True

        dorm = is_dormitory(source)
        internal = is_internal_source(source)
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
            'is_entry': entry, 'is_exit': exit_,
            'is_dormitory_source': dorm,
            'is_student_like': student,
            'is_internal_source': internal,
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
                return datetime(y, mo, d, g[3] if len(g) > 3 else 0,
                                g[4] if len(g) > 4 else 0,
                                g[5] if len(g) > 5 else 0)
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
         month_year, department_name, raw_value) VALUES %s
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
              e.get('is_internal_source', False),
              e['record_date'], e.get('month_year', ''))
             for e in events]
    execute_values(cur, """
        INSERT INTO ckud_events
        (event_datetime, employee_name, identifier, event_type, source,
         access_group, department, is_entry, is_exit,
         is_dormitory_source, is_student_like, is_internal_source,
         record_date, month_year) VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    cur.close()
    conn.close()
    logger.info(f"    -> БД ckud_events: {len(batch)}")

def _calc_hours_territory(events_all):
    if not events_all:
        return 0.0
    territory = [(dt, ie, ix) for dt, ie, ix, internal in events_all if not internal]
    all_times = [e[0] for e in events_all]
    last_time = max(all_times)
    first_time = min(all_times)

    if not territory:
        if len(all_times) >= 2:
            delta = (last_time - first_time).total_seconds()
            return delta / 3600.0 if 0 < delta <= 86400 else 0.0
        return 0.0

    intervals = []
    inside = False
    entry_time = None
    for dt, is_entry, is_exit in territory:
        if is_entry:
            if not inside:
                entry_time = dt
                inside = True
        elif is_exit:
            if inside and entry_time is not None:
                intervals.append((entry_time, dt))
                inside = False
                entry_time = None

    if inside and entry_time is not None and last_time > entry_time:
        intervals.append((entry_time, last_time))

    if not intervals:
        fe = next((dt for dt, ie, ix in territory if ie), None)
        lx = None
        for dt, ie, ix in territory:
            if ix:
                lx = dt
        if fe and lx and lx > fe:
            intervals.append((fe, lx))

    if not intervals:
        return 0.0

    intervals.sort(key=lambda x: x[0])
    merged = [intervals[0]]
    for s, e in intervals[1:]:
        ps, pe = merged[-1]
        if s <= pe:
            merged[-1] = (ps, max(pe, e))
        else:
            merged.append((s, e))

    return sum((e - s).total_seconds() / 3600.0
               for s, e in merged
               if 0 < (e - s).total_seconds() <= 86400)

def calculate_ckud_hours():
    logger.info("=" * 60)
    logger.info("Подсчёт часов СКУД (v9)")
    logger.info("=" * 60)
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
                   is_dormitory_source, is_student_like, source,
                   is_internal_source
            FROM ckud_events
            WHERE employee_name = %s AND record_date = %s
            ORDER BY event_datetime
        """, (emp_name, rec_date))
        rows = cur.fetchall()
        if not rows:
            continue
        person_student = any(r[4] for r in rows) or (emp_name.lower().strip() in student_names)
        all_ev = [(r[0], r[1], r[2], r[6]) for r in rows]
        nodorm_ev = [(r[0], r[1], r[2], r[6]) for r in rows
                     if not (person_student and r[3])]
        total_h = _calc_hours_territory(all_ev)
        nodorm_h = _calc_hours_territory(nodorm_ev) if nodorm_ev else 0
        n_entries = sum(1 for r in rows if r[1])
        n_exits = sum(1 for r in rows if r[2])
        first_e = min((r[0] for r in rows if r[1]), default=min(r[0] for r in rows))
        last_x = max((r[0] for r in rows if r[2]), default=max(r[0] for r in rows))
        srcs = '; '.join(sorted(set(r[5] for r in rows if r[5])))[:500]
        batch.append((emp_name, rec_date,
                       round(total_h, 2), round(nodorm_h, 2),
                       n_entries, n_exits, first_e, last_x,
                       m_year, srcs, person_student))
        if len(batch) >= 3000:
            _flush_ckud(cur, conn, batch)
            batch = []
    if batch:
        _flush_ckud(cur, conn, batch)
    conn.commit()
    cur.execute("SELECT COUNT(*) FROM ckud_hours_daily WHERE total_hours > 0")
    logger.info(f"  Записей с часами > 0: {cur.fetchone()[0]}")
    cur.close()
    conn.close()

def _flush_ckud(cur, conn, batch):
    execute_values(cur, """
        INSERT INTO ckud_hours_daily
        (employee_name, record_date, total_hours, total_hours_no_dorm,
         entries_count, exits_count, first_entry, last_exit,
         month_year, sources, is_student_like) VALUES %s
    """, batch, page_size=5000)
    conn.commit()
    batch.clear()

def build_report(tree):
    logger.info("=" * 60)
    logger.info("Сводная таблица (v9 — привязка по таб.номеру из штатного)")
    logger.info("=" * 60)

    conn = get_connection()
    cur = conn.cursor()
    cur.execute("TRUNCATE TABLE report_combined")

    cur.execute("""
        SELECT full_name, tab_number, position, employment_type, rate,
               department_name
        FROM employees
    """)
    staff_by_tab = {}
    staff_by_name = defaultdict(list)
    known_tabs = set()

    for row in cur.fetchall():
        name_key = row[0].lower().strip()
        tab = row[1] or ''
        rec = {
            'name': row[0], 'tab': tab,
            'pos': row[2] or '', 'type': row[3] or '',
            'rate': row[4] or 0, 'dept': row[5] or ''
        }
        staff_by_name[name_key].append(rec)
        if tab:
            staff_by_tab[tab] = rec
            known_tabs.add(tab)

    logger.info(f"  Штатный: {len(known_tabs)} уник. таб.номеров, "
                f"{len(staff_by_name)} уник. ФИО")

    staff_primary = {}
    for name_key, records in staff_by_name.items():
        primary = None
        for r in records:
            if r['type'] and 'основное' in r['type'].lower():
                if primary is None or r['rate'] > primary['rate']:
                    primary = r
        if primary is None and records:
            primary = records[0]
        staff_primary[name_key] = primary

    cur.execute("""
        SELECT employee_name, tab_number, record_date,
               SUM(hours)::float, MIN(month_year)
        FROM tabel_records
        WHERE record_date IS NOT NULL
        GROUP BY employee_name, tab_number, record_date
    """)
    tabel_rows = cur.fetchall()
    logger.info(f"  Табель строк (ФИО+таб+дата): {len(tabel_rows)}")

    cur.execute("""
        SELECT employee_name, record_date,
               total_hours_no_dorm::float, month_year
        FROM ckud_hours_daily
    """)
    ckud_map = {}
    for emp, dt, hrs, my in cur.fetchall():
        key = (emp.lower().strip(), dt)
        if key not in ckud_map or hrs > ckud_map[key][0]:
            ckud_map[key] = (hrs, my)

    logger.info(f"  СКУД дней: {len(ckud_map)}")

    batch = []
    seen_ckud = set()
    skipped_no_staff = 0
    added_from_tabel = 0

    for emp_name, tab_num, rec_date, t_hours, m_year in tabel_rows:
        emp_key = emp_name.lower().strip()
        tab = tab_num or ''

        staff_rec = staff_by_tab.get(tab)

        if staff_rec is None:

            staff_list = staff_by_name.get(emp_key)
            if staff_list:

                staff_rec = staff_list[0]
            else:
                skipped_no_staff += 1
                continue

        if staff_rec['name'].lower().strip() != emp_key:

            staff_list = staff_by_name.get(emp_key)
            if staff_list:
                staff_rec = staff_list[0]
            else:
                skipped_no_staff += 1
                continue

        ckud_key = (emp_key, rec_date)
        seen_ckud.add(ckud_key)

        ckud_total = ckud_map.get(ckud_key, (0, None))[0]
        diff = t_hours - ckud_total

        dept_name = staff_rec['dept']
        h = tree.get_hierarchy(dept_name)

        batch.append((
            h[0], h[1], h[2], h[3], h[4], h[5],
            emp_name,
            staff_rec['tab'],
            staff_rec['pos'],
            staff_rec['type'],
            staff_rec['rate'],
            rec_date,
            round(t_hours, 2),
            round(ckud_total, 2),
            round(diff, 2),
            m_year or ''
        ))
        added_from_tabel += 1

        if len(batch) >= 5000:
            _flush_report(cur, conn, batch)
            batch = []

    logger.info(f"  Из табеля добавлено: {added_from_tabel}")
    logger.info(f"  Пропущено (нет в штатном): {skipped_no_staff}")

    ckud_only = 0
    for (emp_key, rec_date), (ckud_hrs, m_year) in ckud_map.items():
        if (emp_key, rec_date) in seen_ckud or ckud_hrs <= 0:
            continue

        ei = staff_primary.get(emp_key)
        if ei is None:
            continue

        h = tree.get_hierarchy(ei['dept'])

        batch.append((
            h[0], h[1], h[2], h[3], h[4], h[5],
            ei['name'],
            ei['tab'],
            ei['pos'],
            ei['type'],
            ei['rate'],
            rec_date, 0, round(ckud_hrs, 2),
            round(-ckud_hrs, 2), m_year or ''
        ))
        ckud_only += 1

        if len(batch) >= 5000:
            _flush_report(cur, conn, batch)
            batch = []

    if batch:
        _flush_report(cur, conn, batch)

    logger.info(f"  СКУД-only (есть в штатном): {ckud_only}")

    conn.commit()
    cur.execute("SELECT COUNT(*) FROM report_combined")
    total = cur.fetchone()[0]
    logger.info(f"  report_combined итого: {total}")

    cur.execute("""
        SELECT employee_name, tab_number, record_date, COUNT(*)
        FROM report_combined
        GROUP BY employee_name, tab_number, record_date
        HAVING COUNT(*) > 1 LIMIT 5
    """)
    dupes = cur.fetchall()
    if dupes:
        logger.warning(f"  Дубли (ФИО+таб+дата): {len(dupes)}")
        for d in dupes:
            logger.warning(f"    {d[0]} | {d[1]} | {d[2]} | count={d[3]}")
    else:
        logger.info(f"  Дублей нет")

    cur.execute("""
        SELECT record_date, tab_number, position, tabel_hours, ckud_hours
        FROM report_combined
        WHERE LOWER(employee_name) LIKE '%захаров илья%'
        ORDER BY record_date, tab_number LIMIT 10
    """)
    rows = cur.fetchall()
    if rows:
        logger.info(f"\n  ПРОВЕРКА Захаров Илья:")
        for r in rows:
            logger.info(f"    {r[0]} | таб={r[1]} | {r[2]} | Т={r[3]} С={r[4]}")

    cur.close()
    conn.close()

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
            hierarchy_level_1 AS "Ур.1",
            hierarchy_level_2 AS "Ур.2",
            hierarchy_level_3 AS "Ур.3",
            hierarchy_level_4 AS "Ур.4",
            hierarchy_level_5 AS "Ур.5",
            employee_name AS "Сотрудник",
            tab_number AS "Таб.номер",
            position AS "Должность",
            employment_type AS "Вид занятости",
            rate AS "Ставка",
            month_year AS "Месяц",
            COUNT(*) FILTER (WHERE tabel_hours > 0 OR ckud_hours > 0) AS "Раб.дней",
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

        DROP VIEW IF EXISTS v_daily_check CASCADE;
        CREATE VIEW v_daily_check AS
        SELECT
            r.employee_name AS "Сотрудник",
            r.tab_number AS "Таб.номер",
            r.position AS "Должность",
            r.employment_type AS "Вид занятости",
            r.rate AS "Ставка",
            r.record_date AS "Дата",
            r.tabel_hours AS "Часы табеля",
            r.ckud_hours AS "Часы СКУД",
            r.hours_difference AS "Разница",
            c.first_entry AS "Первый вход",
            c.last_exit AS "Последний выход",
            c.entries_count AS "Входов",
            c.exits_count AS "Выходов",
            c.sources AS "Источники"
        FROM report_combined r
        LEFT JOIN ckud_hours_daily c
            ON LOWER(TRIM(r.employee_name)) = LOWER(TRIM(c.employee_name))
            AND r.record_date = c.record_date
        ORDER BY r.employee_name, r.record_date;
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
    logger.info("ЗАГРУЗКА ТАБЕЛЕЙ И СКУД (v9)")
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
    for fp in tf:
        recs = parse_tabel_file(fp)
        if recs:
            insert_tabel_records(recs)
            total_t += len(recs)
    logger.info(f"  ИТОГО записей табеля: {total_t}")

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

    for check in ['Захаров Илья', 'Шолохов', 'Алексеева']:
        cur.execute("""
            SELECT record_date, tab_number, position, employment_type,
                   rate, tabel_hours, ckud_hours, hours_difference
            FROM report_combined
            WHERE LOWER(employee_name) LIKE %s
            ORDER BY record_date, tab_number LIMIT 10
        """, (f'%{check.lower()}%',))
        rows = cur.fetchall()
        if rows:
            logger.info(f"\n--- ПРОВЕРКА: {check} ---")
            for r in rows:
                pct = round(r[6] / r[5] * 100, 1) if r[5] > 0 else 0
                logger.info(f"  {r[0]} | {r[1]} | {r[2]} | {r[3]} | ставка={r[4]} | "
                            f"Т={r[5]} С={r[6]} ({pct}%) Δ={r[7]}")

    cur.execute("""
        SELECT DISTINCT hierarchy_level_1 FROM report_combined
        WHERE hierarchy_level_1 != '' LIMIT 10
    """)
    roots = cur.fetchall()
    if roots:
        logger.info("\n--- КОРНЕВЫЕ УРОВНИ ---")
        for r in roots:
            logger.info(f"  {r[0]}")

    cur.close()
    conn.close()

if __name__ == '__main__':
    main()
