"""
Модуль выгрузки данных из АСУ "ВУЗ" в Excel-файлы для ФИС ГИА и приема.

Программа:
1. Читает параметры подключения к MS SQL Server из config.ini.
2. Получает сведения об обучающихся и их успеваемости.
3. Проверяет обязательные поля.
4. Формирует два Excel-файла:
   - student_cards_YYYYMMDD.xlsx
   - grade_books_YYYYMMDD.xlsx
5. Ошибочные записи пишет в errors.log и продолжает обработку.
"""

from __future__ import annotations

import argparse
import configparser
import logging
import re
import sys
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

import pyodbc
from academia_connection import DatabaseConfig, connect_database, read_database_config, str_to_bool
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DATE_INPUT_FORMATS = (
    "%Y-%m-%d",
    "%d.%m.%Y",
    "%Y-%m-%d %H:%M:%S",
    "%d.%m.%Y %H:%M:%S",
)

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_CELL_TEXT_LENGTH = 32_767
EXCEL_ILLEGAL_CHARACTERS_RE = re.compile(r"[\000-\010\013-\014\016-\037]")

STUDENT_CARD_HEADERS = [
    "Фамилия",
    "Имя",
    "Отчество",
    "СНИЛС",
    "Дата рождения",
    "Номер студенческого",
    "Номер зачётки",
    "Курс",
    "Группа",
    "Код специальности",
    "Название специальности",
    "Форма обучения",
    "Дата зачисления",
    "Номер приказа",
    "Дата приказа",
]

GRADE_BOOK_HEADERS = [
    "Номер зачётки",
    "Название дисциплины",
    "Оценка",
    "Семестр",
    "Дата",
]

GRADE_BOOK_PIVOT_BASE_HEADERS = [
    "UID студенческого билета",
    "ФАМИЛИЯ",
    "ИМЯ",
    "ОТЧЕСТВО",
    "КУРС",
    "НОМЕР ЗАЧЕТНОЙ КНИЖКИ",
]


@dataclass
class PathConfig:
    output_dir: Path
    errors_log: Path
    student_card_template: Optional[Path]
    grade_book_template: Optional[Path]
    use_templates: bool
    template_start_row: int


@dataclass
class ValidationConfig:
    require_middle_name: bool
    required_date_fields: List[str]


@dataclass
class DatabaseDumpConfig:
    enabled: bool
    output_file: str
    include_tables: List[str]
    exclude_tables: List[str]
    row_limit: int


@dataclass
class AppConfig:
    database: DatabaseConfig
    paths: PathConfig
    validation: ValidationConfig
    date_format: str
    use_stored_procedure: bool
    export_mode: str
    database_dump: DatabaseDumpConfig


@dataclass
class StudentRecord:
    student_id: Any
    last_name: str
    first_name: str
    middle_name: str
    gender: str
    snils: str
    birth_date: Optional[date]
    passport_type: str
    passport_series: str
    passport_number: str
    passport_issue_date: Optional[date]
    citizenship: str
    education_level_name: str
    education_level_code: str
    student_card_number: str
    student_card_issue_date: Optional[date]
    grade_book_number: str
    grade_book_issue_date: Optional[date]
    course: str
    current_study_year: str
    group_number: str
    specialization_code: str
    specialization_name: str
    education_program_name: str
    education_form: str
    enrollment_date: Optional[date]
    order_number: str
    order_date: Optional[date]
    study_duration_months: str
    funding_source: str
    places_type: str
    has_first_higher_education: str
    has_scholarship: str
    has_transfers: str
    has_academic_leave: str
    planned_graduation_date: Optional[date]
    send_to_gir: str


@dataclass
class GradeBookRecord:
    student_id: Any
    last_name: str
    first_name: str
    middle_name: str
    course: str
    grade_book_number: str
    grade_book_issue_date: Optional[date]
    discipline_name: str
    grade: str
    semester: str
    grade_date: Optional[date]


@dataclass
class ExportSummary:
    success: bool
    message: str
    processed_students: int = 0
    exported_students: int = 0
    grade_rows: int = 0
    errors: int = 0
    errors_log: Optional[Path] = None
    student_cards_path: Optional[Path] = None
    grade_books_path: Optional[Path] = None
    database_dump_path: Optional[Path] = None
    database_dump_tables: int = 0
    database_dump_rows: int = 0


ProgressCallback = Optional[Callable[[str], None]]


def notify(progress_callback: ProgressCallback, message: str) -> None:
    if progress_callback:
        progress_callback(message)


def split_csv(value: str) -> List[str]:
    return [item.strip() for item in value.split(",") if item.strip()]


def get_int_setting(section: Any, key: str, default: int) -> int:
    if hasattr(section, "getint"):
        return section.getint(key, fallback=default)
    value = section.get(key, default)
    return int(value or default)


def resolve_path(base_dir: Path, value: str, default: str = "") -> Optional[Path]:
    raw_value = (value or default).strip()
    if not raw_value:
        return None
    path = Path(raw_value)
    if not path.is_absolute():
        path = base_dir / path
    return path.resolve()


def load_config(config_path: str = "config.ini") -> AppConfig:
    """Загружает настройки подключения к БД и пути для выгрузки."""
    path = Path(config_path).resolve()
    if not path.exists():
        raise FileNotFoundError(
            f"Не найден файл настроек {path}. Создайте его на основе config.ini.example."
        )

    parser = configparser.ConfigParser()
    parser.read(path, encoding="utf-8")
    base_dir = path.parent

    db = parser["database"]
    paths = parser["paths"]
    export = parser["export"] if parser.has_section("export") else {}
    validation = parser["validation"] if parser.has_section("validation") else {}
    database_dump = parser["database_dump"] if parser.has_section("database_dump") else {}

    output_dir = resolve_path(base_dir, paths.get("output_dir", "output"), "output")
    errors_log = resolve_path(base_dir, paths.get("errors_log", "errors.log"), "errors.log")
    student_template = resolve_path(base_dir, paths.get("student_card_template", ""))
    grade_template = resolve_path(base_dir, paths.get("grade_book_template", ""))

    if output_dir is None or errors_log is None:
        raise ValueError("В config.ini должны быть заданы output_dir и errors_log.")

    return AppConfig(
        database=read_database_config(db),
        paths=PathConfig(
            output_dir=output_dir,
            errors_log=errors_log,
            student_card_template=student_template,
            grade_book_template=grade_template,
            use_templates=str_to_bool(paths.get("use_templates", "false"), False),
            template_start_row=paths.getint("template_start_row", fallback=2),
        ),
        validation=ValidationConfig(
            require_middle_name=str_to_bool(
                validation.get("require_middle_name", "true"),
                True,
            ),
            required_date_fields=split_csv(
                validation.get("required_date_fields", "birthDate,enrollmentDate,orderDate")
            ),
        ),
        date_format=export.get("date_format", "DD.MM.YYYY"),
        use_stored_procedure=str_to_bool(export.get("use_stored_procedure", "true"), True),
        export_mode=export.get("mode", "fis").strip().lower(),
        database_dump=DatabaseDumpConfig(
            enabled=str_to_bool(database_dump.get("enabled", "false"), False),
            output_file=database_dump.get("output_file", "academia_dump_{date}.xlsx"),
            include_tables=split_csv(database_dump.get("include_tables", "")),
            exclude_tables=split_csv(database_dump.get("exclude_tables", "")),
            row_limit=get_int_setting(database_dump, "row_limit", 0),
        ),
    )


def setup_logging(log_path: Path) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=str(log_path),
        filemode="w",
        level=logging.ERROR,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8",
        force=True,
    )


def connect_to_database(config: AppConfig) -> pyodbc.Connection:
    """Подключается к MS SQL Server через pyodbc."""
    return connect_database(config.database)


def fetch_all_dicts(cursor: pyodbc.Cursor) -> List[Dict[str, Any]]:
    columns = [column[0] for column in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def fetch_grade_book_issue_dates(connection: pyodbc.Connection) -> Dict[str, Any]:
    cursor = connection.cursor()
    try:
        cursor.execute(
            """
            SELECT
                CodStudent,
                MIN(DateEvent) AS GradeBookIssueDate
            FROM dbo.OrderItems
            WHERE CodStudent IS NOT NULL
              AND DateEvent IS NOT NULL
            GROUP BY CodStudent;
            """
        )
    except pyodbc.Error as exc:
        logging.error("Academia OrderItems issue dates unavailable: %s", exc)
        return {}

    return {clean_text(student_id): issue_date for student_id, issue_date in cursor.fetchall()}


def enrich_rows_with_grade_book_issue_dates(
    connection: pyodbc.Connection,
    rows: Sequence[Dict[str, Any]],
) -> None:
    issue_dates = fetch_grade_book_issue_dates(connection)
    if not issue_dates:
        return
    for row in rows:
        student_id = clean_text(get_value(row, "studentId", "CodStudent"))
        issue_date = issue_dates.get(student_id)
        if issue_date is not None:
            row["gradeBookIssueDate"] = issue_date


def quote_sql_identifier(value: str) -> str:
    return f"[{value.replace(']', ']]')}]"


def qualified_table_name(schema_name: str, table_name: str) -> str:
    return f"{quote_sql_identifier(schema_name)}.{quote_sql_identifier(table_name)}"


def table_matches_filter(schema_name: str, table_name: str, filters: Sequence[str]) -> bool:
    if not filters:
        return False

    table_key = table_name.lower()
    full_key = f"{schema_name}.{table_name}".lower()
    normalized_filters = {item.lower() for item in filters}
    return table_key in normalized_filters or full_key in normalized_filters


def list_database_tables(connection: pyodbc.Connection, dump_config: DatabaseDumpConfig) -> List[Tuple[str, str]]:
    cursor = connection.cursor()
    cursor.execute(
        """
        SELECT
            s.name AS schemaName,
            t.name AS tableName
        FROM sys.tables AS t
        INNER JOIN sys.schemas AS s ON s.schema_id = t.schema_id
        WHERE t.is_ms_shipped = 0
        ORDER BY s.name, t.name;
        """
    )

    tables: List[Tuple[str, str]] = []
    for schema_name, table_name in cursor.fetchall():
        if dump_config.include_tables and not table_matches_filter(schema_name, table_name, dump_config.include_tables):
            continue
        if table_matches_filter(schema_name, table_name, dump_config.exclude_tables):
            continue
        tables.append((schema_name, table_name))
    return tables


def describe_database_schema(connection: pyodbc.Connection) -> List[Dict[str, Any]]:
    cursor = connection.cursor()
    cursor.execute(
        """
        SELECT
            s.name AS schemaName,
            t.name AS tableName,
            c.name AS columnName,
            ty.name AS dataType,
            c.max_length AS maxLength,
            c.is_nullable AS isNullable
        FROM sys.tables AS t
        INNER JOIN sys.schemas AS s ON s.schema_id = t.schema_id
        INNER JOIN sys.columns AS c ON c.object_id = t.object_id
        INNER JOIN sys.types AS ty ON ty.user_type_id = c.user_type_id
        WHERE t.is_ms_shipped = 0
        ORDER BY s.name, t.name, c.column_id;
        """
    )

    tables: Dict[str, Dict[str, Any]] = {}
    for schema_name, table_name, column_name, data_type, max_length, is_nullable in cursor.fetchall():
        key = f"{schema_name}.{table_name}"
        table = tables.setdefault(
            key,
            {
                "schema": schema_name,
                "name": table_name,
                "full_name": key,
                "columns": [],
            },
        )
        table["columns"].append(
            {
                "name": column_name,
                "type": data_type,
                "max_length": max_length,
                "nullable": bool(is_nullable),
            }
        )

    return list(tables.values())


def find_table_with_columns(
    connection: pyodbc.Connection,
    required_any: Sequence[str],
    min_score: int = 1,
    required_all: Sequence[str] = (),
) -> Optional[Dict[str, Any]]:
    schema = describe_database_schema(connection)
    required = {column.lower() for column in required_any}
    required_exact = {column.lower() for column in required_all}
    best_table: Optional[Dict[str, Any]] = None
    best_score = 0

    for table in schema:
        columns = {column["name"].lower() for column in table["columns"]}
        if required_exact and not required_exact.issubset(columns):
            continue
        score = len(required & columns)
        if score > best_score:
            best_score = score
            best_table = table

    return best_table if best_score >= min_score else None


def normalized_identifier(value: str) -> str:
    return re.sub(r"[^0-9a-zа-яё]+", "", value.lower())


def column_matches(column_name: str, candidate: str) -> bool:
    column_key = normalized_identifier(column_name)
    candidate_key = normalized_identifier(candidate)
    if not column_key or not candidate_key:
        return False
    if column_key == candidate_key:
        return True
    if len(candidate_key) <= 1:
        return False
    return candidate_key in column_key


def first_matching_column(columns: Sequence[Dict[str, Any]], candidates: Sequence[str]) -> Optional[str]:
    exact_column = first_existing_column(columns, candidates)
    if exact_column:
        return exact_column
    for candidate in candidates:
        for column in columns:
            if column_matches(column["name"], candidate):
                return column["name"]
    return None


def table_name_contains(table: Dict[str, Any], parts: Sequence[str]) -> bool:
    table_name = normalized_identifier(table["full_name"])
    return any(part in table_name for part in parts)


def is_bad_person_source(table: Dict[str, Any]) -> bool:
    return table_name_contains(
        table,
        (
            "order",
            "project",
            "kontaccount",
            "file",
            "portfolio",
            "exam",
            "olap",
            "practica",
            "passwd",
            "contract",
            "attest",
            "vedom",
            "log",
        ),
    )


def student_person_table_score(table: Dict[str, Any], main_table: Dict[str, Any]) -> int:
    if table["full_name"] == main_table["full_name"]:
        return 0
    if is_bad_person_source(table):
        return 0

    columns = table["columns"]
    if not first_matching_column(columns, ("CodStudent", "studentId", "IdStudent")):
        return 0

    score = 10
    name_key = normalized_identifier(table["full_name"])
    for word in ("student", "stud", "person", "human", "people", "anket", "card", "студ", "персон"):
        if word in name_key:
            score += 2

    groups = (
        ("FIO", "NewFIO", "FullName", "fio", "фамилия", "familia", "surname", "lastname", "family"),
        ("FirstName", "firstname", "имя", "imya"),
        ("MiddleName", "Patronymic", "otch", "отчество"),
        ("DBorn", "DateBorn", "BirthDate", "Birthday", "рожден"),
        ("POLIS", "SNILS", "Snils", "снил"),
        ("SPassp", "PassportSeries", "SeriesPassport", "серия"),
        ("NPassp", "PassportNumber", "NumPassport", "номер"),
        ("DPasp", "PassportIssueDate", "DatePassport", "выдач"),
    )
    for group in groups:
        if first_matching_column(columns, group):
            score += 4
    return score


def rank_student_person_tables(
    schema: Sequence[Dict[str, Any]],
    main_table: Dict[str, Any],
) -> List[Dict[str, Any]]:
    ranked: List[Dict[str, Any]] = []
    for table in schema:
        score = student_person_table_score(table, main_table)
        if score:
            ranked.append({**table, "score": score})
    return sorted(ranked, key=lambda item: item["score"], reverse=True)


def person_table_score(table: Dict[str, Any]) -> int:
    if is_bad_person_source(table):
        return 0

    columns = table["columns"]
    if not first_matching_column(columns, ("CodPerson", "IdPerson", "PersonId")):
        return 0

    score = 10
    name_key = normalized_identifier(table["full_name"])
    for word in ("person", "human", "people", "anket", "client", "abit", "персон", "человек", "физлиц"):
        if word in name_key:
            score += 4

    groups = (
        ("FIO", "FullName", "fio", "фамилия", "familia", "surname", "lastname", "family", "Fam"),
        ("FirstName", "Name", "firstname", "имя", "imya"),
        ("MiddleName", "Patronymic", "otch", "отчество"),
        ("DBorn", "DateBorn", "BirthDate", "Birthday", "рожден"),
        ("POLIS", "SNILS", "Snils", "снил"),
        ("SPassp", "PassportSeries", "SeriesPassport", "серия"),
        ("NPassp", "PassportNumber", "NumPassport", "номер"),
        ("DPasp", "PassportIssueDate", "DatePassport", "выдач"),
    )
    matched_groups = 0
    for group in groups:
        if first_matching_column(columns, group):
            matched_groups += 1
            score += 5
    if matched_groups == 0:
        return 0
    return score


def rank_person_tables(schema: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    ranked: List[Dict[str, Any]] = []
    for table in schema:
        score = person_table_score(table)
        if score:
            ranked.append({**table, "score": score})
    return sorted(ranked, key=lambda item: item["score"], reverse=True)


def find_student_bridge_table(
    schema: Sequence[Dict[str, Any]],
    main_table: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    candidates: List[Tuple[int, Dict[str, Any]]] = []
    for table in schema:
        if table["full_name"] == main_table["full_name"]:
            continue
        columns = table["columns"]
        if not first_matching_column(columns, ("CodStudent", "studentId", "IdStudent")):
            continue
        if not first_matching_column(columns, ("CodPerson", "IdPerson", "PersonId")):
            continue
        if is_bad_person_source(table):
            continue

        score = 10
        table_key = normalized_identifier(table["full_name"])
        if table_key.endswith("student"):
            score += 20
        if "student" in table_key or "stud" in table_key or "студ" in table_key:
            score += 10
        if first_matching_column(columns, ("NomerZachKnizka", "NumZach", "GradeBookNumber")):
            score += 8
        if first_matching_column(columns, ("StNum", "StudentCardNumber", "idstudbil")):
            score += 6
        if first_matching_column(columns, ("Course", "Kurs")):
            score += 4
        candidates.append((score, {**table, "score": score}))

    if not candidates:
        return None
    return sorted(candidates, key=lambda item: item[0], reverse=True)[0][1]


def grade_table_score(table: Dict[str, Any]) -> int:
    table_name = normalized_identifier(table["full_name"])
    if any(part in table_name for part in ("order", "project", "kontaccount", "file", "portfolio", "practica", "passwd", "contract", "student")):
        return 0

    columns = table["columns"]
    if not first_matching_column(columns, ("CodStudent", "studentId", "IdStudent")):
        return 0

    score = 0
    if table_name.endswith("exam"):
        score += 20
    if "olap" in table_name:
        score -= 8
    for word in ("grade", "mark", "exam", "ocen", "discip", "attest", "vedom", "оцен", "дисцип"):
        if word in table_name:
            score += 3

    groups = (
        ("disciplineName", "NameDiscipline", "Discipline", "Disciplina", "Predmet", "Subject", "NameKursRabot", "CodExamRow", "предмет", "дисцип"),
        ("grade", "Ocenka", "Mark", "Ball", "Itog", "Result", "оцен"),
        ("semester", "Semestr", "Sem", "NumTerm", "Course", "семестр"),
        ("date", "DateMark", "DExam", "Data", "DateExam", "дата"),
    )
    for group in groups:
        if first_matching_column(columns, group):
            score += 5
    return score


def rank_grade_tables(schema: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    ranked: List[Dict[str, Any]] = []
    for table in schema:
        score = grade_table_score(table)
        if score:
            ranked.append({**table, "score": score})
    return sorted(ranked, key=lambda item: item["score"], reverse=True)


def lookup_table_score(table: Dict[str, Any], key_column: str) -> int:
    columns = table["columns"]
    if not first_matching_column(columns, (key_column,)):
        return 0

    score = 5
    table_key = normalized_identifier(table["full_name"])
    if first_matching_column(columns, ("CodStudent", "studentId", "IdStudent")) and "examrow" not in table_key:
        return 0
    key_base = normalized_identifier(key_column)
    if key_base.replace("cod", "") in table_key:
        score += 10
    if any(part in table_key for part in ("examrow", "discip", "predmet", "subject", "kurs", "дисцип", "предмет")):
        score += 10
    if any(part in table_key for part in ("log", "history", "file", "portfolio", "student", "exam")) and "examrow" not in table_key:
        score -= 8

    for group in (
        ("NameDiscipline", "Discipline", "Disciplina", "Predmet", "Subject", "NamePredmet", "Name", "Title", "дисцип", "предмет"),
        ("CodDiscipline", "CodPredmet", "CodSubject"),
    ):
        if first_matching_column(columns, group):
            score += 8
    return score


def find_lookup_table_by_key(
    schema: Sequence[Dict[str, Any]],
    key_column: str,
    exclude_table: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    candidates: List[Dict[str, Any]] = []
    for table in schema:
        if table["full_name"] == exclude_table["full_name"]:
            continue
        score = lookup_table_score(table, key_column)
        if score > 0:
            candidates.append({**table, "score": score})
    if not candidates:
        return None
    return sorted(candidates, key=lambda item: item["score"], reverse=True)[0]


def find_subject_table(schema: Sequence[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    candidates: List[Dict[str, Any]] = []
    for table in schema:
        columns = table["columns"]
        if not first_matching_column(columns, ("CodSub", "CodSubject", "CodPredmet")):
            continue
        if not first_matching_column(columns, ("NameSub", "NameSubject", "NamePredmet", "Discipline", "Name")):
            continue
        score = 10
        table_key = normalized_identifier(table["full_name"])
        if table_key.endswith("subs") or table_key.endswith("subject"):
            score += 20
        if any(part in table_key for part in ("subs", "subject", "predmet", "discip")):
            score += 10
        candidates.append({**table, "score": score})
    if not candidates:
        return None
    return sorted(candidates, key=lambda item: item["score"], reverse=True)[0]


def find_hours_vars_table(schema: Sequence[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    for table in schema:
        table_key = normalized_identifier(table["full_name"])
        columns = table["columns"]
        if "hoursvars" in table_key and first_matching_column(columns, ("CodVar",)) and first_matching_column(columns, ("CodSub",)):
            return table
    for table in schema:
        columns = table["columns"]
        if first_matching_column(columns, ("CodVar",)) and first_matching_column(columns, ("CodSub",)):
            return table
    return None


def find_join_table_with_columns(
    connection: pyodbc.Connection,
    main_table: Dict[str, Any],
    required_any: Sequence[str],
    min_score: int = 1,
) -> Optional[Dict[str, Any]]:
    schema = describe_database_schema(connection)
    required = {column.lower() for column in required_any}

    best_table: Optional[Dict[str, Any]] = None
    best_score = 0
    for table in schema:
        if student_person_table_score(table, main_table) == 0:
            continue
        columns = {column["name"].lower() for column in table["columns"]}
        score = len(required & columns)
        if score == 0:
            score = student_person_table_score(table, main_table)
        if score > best_score:
            best_score = score
            best_table = table

    return best_table if best_score >= min_score else None


def first_existing_column(columns: Sequence[Dict[str, Any]], candidates: Sequence[str]) -> Optional[str]:
    column_map = {column["name"].lower(): column["name"] for column in columns}
    for candidate in candidates:
        real_name = column_map.get(candidate.lower())
        if real_name:
            return real_name
    return None


def build_detected_select(
    table: Dict[str, Any],
    alias_candidates: Dict[str, Sequence[str]],
) -> str:
    select_parts: List[str] = []
    for alias, candidates in alias_candidates.items():
        column_name = first_matching_column(table["columns"], candidates)
        if column_name:
            select_parts.append(f"{quote_sql_identifier(column_name)} AS {quote_sql_identifier(alias)}")
        else:
            select_parts.append(f"CAST(NULL AS nvarchar(255)) AS {quote_sql_identifier(alias)}")

    return (
        "SELECT "
        + ", ".join(select_parts)
        + f" FROM {qualified_table_name(table['schema'], table['name'])};"
    )


def build_detected_select_from_sources(
    from_clause: str,
    source_columns: Dict[str, Sequence[Dict[str, Any]]],
    alias_candidates: Dict[str, Sequence[Tuple[str, str]]],
    text_coalesce_aliases: Sequence[str] = ("FIO",),
) -> str:
    select_parts: List[str] = []
    coalesce_aliases = set(text_coalesce_aliases)

    for alias, candidates in alias_candidates.items():
        if alias in coalesce_aliases:
            text_expressions: List[str] = []
            for source_alias, column_name in candidates:
                columns = source_columns.get(source_alias, ())
                real_column = first_matching_column(columns, (column_name,))
                if real_column:
                    text_expressions.append(
                        f"NULLIF(LTRIM(RTRIM(CONVERT(nvarchar(max), {source_alias}.{quote_sql_identifier(real_column)}))), N'')"
                    )
            if text_expressions:
                text_expressions.append("CAST(NULL AS nvarchar(max))")
                select_parts.append(f"COALESCE({', '.join(text_expressions)}) AS {quote_sql_identifier(alias)}")
            else:
                select_parts.append(f"CAST(NULL AS nvarchar(255)) AS {quote_sql_identifier(alias)}")
            continue

        selected_expression = ""
        for source_alias, column_name in candidates:
            columns = source_columns.get(source_alias, ())
            real_column = first_matching_column(columns, (column_name,))
            if real_column:
                selected_expression = f"{source_alias}.{quote_sql_identifier(real_column)}"
                break
        if selected_expression:
            select_parts.append(f"{selected_expression} AS {quote_sql_identifier(alias)}")
        else:
            select_parts.append(f"CAST(NULL AS nvarchar(255)) AS {quote_sql_identifier(alias)}")

    return "SELECT " + ", ".join(select_parts) + " " + from_clause + ";"


def build_detected_select_with_join(
    main_table: Dict[str, Any],
    joined_table: Optional[Dict[str, Any]],
    alias_candidates: Dict[str, Sequence[Tuple[str, str]]],
) -> str:
    from_clause = f"FROM {qualified_table_name(main_table['schema'], main_table['name'])} AS m"
    if joined_table:
        from_clause += (
            f" LEFT JOIN {qualified_table_name(joined_table['schema'], joined_table['name'])} AS p"
            " ON p.[CodStudent] = m.[CodStudent]"
        )
    return build_detected_select_from_sources(
        from_clause,
        {"m": main_table["columns"], "p": joined_table["columns"] if joined_table else []},
        alias_candidates,
    )


def build_detected_select_with_student_person_join(
    main_table: Dict[str, Any],
    student_table: Dict[str, Any],
    person_table: Dict[str, Any],
    schema: Sequence[Dict[str, Any]],
    alias_candidates: Dict[str, Sequence[Tuple[str, str]]],
) -> str:
    main_student_column = first_matching_column(main_table["columns"], ("CodStudent", "studentId", "IdStudent"))
    bridge_student_column = first_matching_column(student_table["columns"], ("CodStudent", "studentId", "IdStudent"))
    bridge_person_column = first_matching_column(student_table["columns"], ("CodPerson", "IdPerson", "PersonId"))
    person_person_column = first_matching_column(person_table["columns"], ("CodPerson", "IdPerson", "PersonId"))
    if not all((main_student_column, bridge_student_column, bridge_person_column, person_person_column)):
        raise RuntimeError("Не удалось построить связь KontAccount -> Student -> Person: не найдены ключевые поля")

    table_by_name = {table["name"].lower(): table for table in schema}
    group_table = table_by_name.get("grup")
    speciality_table = table_by_name.get("speciality")
    specialization_table = table_by_name.get("specialization")

    from_clause = (
        f"FROM {qualified_table_name(main_table['schema'], main_table['name'])} AS m"
        f" INNER JOIN {qualified_table_name(student_table['schema'], student_table['name'])} AS st"
        f" ON st.{quote_sql_identifier(bridge_student_column)} = m.{quote_sql_identifier(main_student_column)}"
        f" INNER JOIN {qualified_table_name(person_table['schema'], person_table['name'])} AS p"
        f" ON p.{quote_sql_identifier(person_person_column)} = st.{quote_sql_identifier(bridge_person_column)}"
    )
    source_columns: Dict[str, Sequence[Dict[str, Any]]] = {
        "m": main_table["columns"],
        "st": student_table["columns"],
        "p": person_table["columns"],
        "gr": [],
        "sp": [],
        "sz": [],
    }

    if group_table:
        student_group_column = first_matching_column(student_table["columns"], ("CodGrup",))
        group_group_column = first_matching_column(group_table["columns"], ("CodGrup",))
        if student_group_column and group_group_column:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(group_table['schema'], group_table['name'])} AS gr"
                f" ON gr.{quote_sql_identifier(group_group_column)} = st.{quote_sql_identifier(student_group_column)}"
            )
            source_columns["gr"] = group_table["columns"]

    if speciality_table:
        speciality_key = first_matching_column(speciality_table["columns"], ("CodSpeciality",))
        speciality_type = first_matching_column(speciality_table["columns"], ("CodTypeEdu",))
        group_speciality = first_matching_column(source_columns["gr"], ("CodSpeciality",))
        group_type = first_matching_column(source_columns["gr"], ("CodTypeEdu",))
        if speciality_key and group_speciality:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(speciality_table['schema'], speciality_table['name'])} AS sp"
                f" ON sp.{quote_sql_identifier(speciality_key)} = gr.{quote_sql_identifier(group_speciality)}"
            )
            if speciality_type and group_type:
                from_clause += f" AND sp.{quote_sql_identifier(speciality_type)} = gr.{quote_sql_identifier(group_type)}"
            source_columns["sp"] = speciality_table["columns"]

    if specialization_table:
        specialization_key = first_matching_column(specialization_table["columns"], ("CodSpecialization",))
        specialization_speciality = first_matching_column(specialization_table["columns"], ("CodSpeciality",))
        specialization_type = first_matching_column(specialization_table["columns"], ("CodTypeEdu",))
        group_specialization = first_matching_column(source_columns["gr"], ("CodSpecialization",))
        group_speciality = first_matching_column(source_columns["gr"], ("CodSpeciality",))
        group_type = first_matching_column(source_columns["gr"], ("CodTypeEdu",))
        if specialization_key and group_specialization:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(specialization_table['schema'], specialization_table['name'])} AS sz"
                f" ON sz.{quote_sql_identifier(specialization_key)} = gr.{quote_sql_identifier(group_specialization)}"
            )
            if specialization_speciality and group_speciality:
                from_clause += f" AND sz.{quote_sql_identifier(specialization_speciality)} = gr.{quote_sql_identifier(group_speciality)}"
            if specialization_type and group_type:
                from_clause += f" AND sz.{quote_sql_identifier(specialization_type)} = gr.{quote_sql_identifier(group_type)}"
            source_columns["sz"] = specialization_table["columns"]

    return build_detected_select_from_sources(
        from_clause,
        source_columns,
        alias_candidates,
    )


def find_schema_candidates(schema: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    keywords = {
        "student": ("student", "stud", "обуч", "учащ", "студ", "person", "фам", "name", "snils", "снил", "зач", "grade"),
        "grades": ("grade", "mark", "оцен", "дисцип", "discip", "предмет", "semester", "семестр", "зач"),
        "orders": ("order", "приказ", "enroll", "зачис", "group", "груп", "course", "курс"),
    }

    candidates: List[Dict[str, Any]] = []
    for table in schema:
        haystack = " ".join(
            [table["full_name"]]
            + [column["name"] for column in table["columns"]]
        ).lower()
        score = 0
        matched: List[str] = []
        for group, words in keywords.items():
            group_hits = [word for word in words if word in haystack]
            if group_hits:
                score += len(group_hits)
                matched.append(group)
        if score:
            candidates.append(
                {
                    "full_name": table["full_name"],
                    "score": score,
                    "matched": sorted(set(matched)),
                    "columns": [column["name"] for column in table["columns"]],
                }
            )

    return sorted(candidates, key=lambda item: item["score"], reverse=True)[:20]


def safe_sheet_title(raw_title: str, used_titles: set[str]) -> str:
    invalid_chars = set("[]:*?/\\")
    title = "".join("_" if char in invalid_chars else char for char in raw_title).strip()
    title = title or "table"
    title = title[:31]

    if title not in used_titles:
        used_titles.add(title)
        return title

    suffix = 2
    while True:
        suffix_text = f"_{suffix}"
        candidate = f"{title[:31 - len(suffix_text)]}{suffix_text}"
        if candidate not in used_titles:
            used_titles.add(candidate)
            return candidate
        suffix += 1


def excel_safe_value(value: Any) -> Any:
    if value is None or isinstance(value, (int, float, bool, date, datetime)):
        return value
    if isinstance(value, (bytes, bytearray, memoryview)):
        return bytes(value).hex()

    text = str(value)
    text = EXCEL_ILLEGAL_CHARACTERS_RE.sub("", text)
    if len(text) > EXCEL_MAX_CELL_TEXT_LENGTH:
        return text[:EXCEL_MAX_CELL_TEXT_LENGTH]
    return text


def export_database_dump(
    connection: pyodbc.Connection,
    config: AppConfig,
    progress_callback: ProgressCallback = None,
) -> Tuple[Path, int, int]:
    """Exports selected SQL Server tables into one workbook, one table per sheet."""
    dump_config = config.database_dump
    tables = list_database_tables(connection, dump_config)

    today = datetime.now().strftime("%Y%m%d")
    output_name = dump_config.output_file.format(date=today)
    output_path = config.paths.output_dir / output_name
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook(write_only=True)
    used_titles: set[str] = set()
    total_rows = 0

    if not tables:
        ws = wb.create_sheet("tables")
        ws.append(["message"])
        ws.append(["No user tables matched database_dump filters."])
    else:
        for index, (schema_name, table_name) in enumerate(tables, start=1):
            notify(
                progress_callback,
                f"Выгрузка таблицы {schema_name}.{table_name} ({index}/{len(tables)})",
            )
            sheet_title = safe_sheet_title(f"{schema_name}.{table_name}", used_titles)
            ws = wb.create_sheet(sheet_title)

            requested_limit = max(dump_config.row_limit, 0)
            excel_row_limit = EXCEL_MAX_ROWS - 1
            row_limit = min(requested_limit or excel_row_limit, excel_row_limit)
            top_clause = f"TOP ({row_limit}) "
            query = f"SELECT {top_clause}* FROM {qualified_table_name(schema_name, table_name)};"

            cursor = connection.cursor()
            cursor.execute(query)
            columns = [column[0] for column in cursor.description]
            ws.append(columns)

            table_rows = 0
            for row in cursor:
                ws.append([excel_safe_value(value) for value in row])
                table_rows += 1

            total_rows += table_rows
            notify(
                progress_callback,
                f"Таблица {schema_name}.{table_name}: выгружено строк {table_rows}",
            )

    wb.save(output_path)
    return output_path, len(tables), total_rows


def fetch_students(connection: pyodbc.Connection) -> List[Dict[str, Any]]:
    """
    Получает основные сведения об обучающихся.

    Имена таблиц и полей вынесены в один SQL-блок, чтобы их было проще
    адаптировать под реальную структуру базы АСУ "ВУЗ".
    """
    query = """
        SELECT
            s.id AS studentId,
            s.lastName,
            s.firstName,
            s.middleName,
            s.snils,
            s.birthDate,
            s.studentCardNumber,
            s.gradeBookNumber,
            si.course,
            si.groupNumber,
            si.specializationCode,
            si.specializationName,
            si.educationForm,
            si.enrollmentDate,
            si.orderNumber,
            si.orderDate
        FROM Students AS s
        LEFT JOIN StudyInfo AS si ON si.studentId = s.id
        ORDER BY s.lastName, s.firstName, s.middleName;
    """
    cursor = connection.cursor()
    try:
        cursor.execute(query)
    except pyodbc.Error as exc:
        raise RuntimeError(
            "В базе Academia не найдены таблицы Students/StudyInfo из примера. "
            "Нажмите «Проверить конфиг» и пришлите блок «Похожие таблицы», "
            "чтобы настроить SQL под реальную структуру базы."
        ) from exc
    return fetch_all_dicts(cursor)


def fetch_students_academia(connection: pyodbc.Connection) -> List[Dict[str, Any]]:
    try:
        return fetch_students(connection)
    except Exception:
        table = find_table_with_columns(
            connection,
            (
                "FIO",
                "NewFIO",
                "ФИО",
                "Fam",
                "Name",
                "DBorn",
                "POLIS",
                "SNILS",
                "Course",
                "CodTypeEdu",
                "CodFormStudy",
                "NameGrup",
            ),
            min_score=3,
        )
        if table is None:
            raise RuntimeError(
                "Не удалось найти таблицу студентов Academia по набору полей FIO/DBorn/POLIS/Course. "
                "Нажмите «Проверить конфиг» и пришлите блок «Похожие таблицы»."
            )

        table_columns = [column["name"] for column in table["columns"]]
        if not first_existing_column(table["columns"], ("FIO", "NewFIO", "ФИО")):
            raise RuntimeError(
                f"Автоопределение выбрало {table['full_name']}, но там нет поля FIO/ФИО. "
                f"Колонки: {', '.join(table_columns[:40])}. "
                "Нажмите «Проверить конфиг» и пришлите блок «Похожие таблицы»."
            )

        logging.error(
            "Academia students source: %s; columns: %s",
            table["full_name"],
            ", ".join(table_columns),
        )

        schema = describe_database_schema(connection)
        student_bridge = find_student_bridge_table(schema, table)
        if student_bridge:
            logging.error(
                "Academia student bridge source: %s; columns: %s",
                student_bridge["full_name"],
                ", ".join(column["name"] for column in student_bridge["columns"]),
            )
        else:
            logging.error("Academia student bridge source was not detected")

        person_candidates = rank_person_tables(schema)
        if person_candidates:
            logging.error(
                "Academia person candidates: %s",
                " | ".join(
                    f"{candidate['full_name']} score={candidate['score']} columns="
                    f"{', '.join(column['name'] for column in candidate['columns'][:18])}"
                    for candidate in person_candidates[:8]
                ),
            )
        else:
            logging.error("Academia person candidates: none")

        person_table = person_candidates[0] if person_candidates else None
        if person_table:
            logging.error(
                "Academia person source: %s; columns: %s",
                person_table["full_name"],
                ", ".join(column["name"] for column in person_table["columns"]),
            )
        else:
            logging.error("Academia person source was not detected")

        student_alias_candidates = {
                "studentId": (("m", "CodStudent"), ("st", "CodStudent"), ("m", "IdStudent"), ("m", "ID"), ("m", "id")),
                "lastName": (
                    ("p", "LastName"),
                    ("p", "Surname"),
                    ("p", "Fam"),
                    ("p", "Familia"),
                    ("p", "Family"),
                    ("p", "F"),
                    ("m", "LastName"),
                    ("m", "Surname"),
                    ("m", "Fam"),
                    ("m", "Familia"),
                    ("m", "Family"),
                    ("m", "F"),
                ),
                "firstName": (
                    ("p", "FirstName"),
                    ("p", "Name"),
                    ("p", "Imya"),
                    ("p", "I"),
                    ("m", "FirstName"),
                    ("m", "Name"),
                    ("m", "Imya"),
                    ("m", "I"),
                ),
                "middleName": (
                    ("p", "MiddleName"),
                    ("p", "Patronymic"),
                    ("p", "Otch"),
                    ("p", "Otchestvo"),
                    ("p", "O"),
                    ("m", "MiddleName"),
                    ("m", "Patronymic"),
                    ("m", "Otch"),
                    ("m", "Otchestvo"),
                    ("m", "O"),
                ),
                "FIO": (
                    ("p", "FIO"),
                    ("p", "NewFIO"),
                    ("p", "ФИО"),
                    ("p", "Fam"),
                    ("p", "Familia"),
                    ("p", "LastName"),
                    ("p", "Surname"),
                    ("m", "FIO"),
                    ("m", "NewFIO"),
                    ("m", "ФИО"),
                    ("m", "Fam"),
                    ("m", "Familia"),
                    ("m", "LastName"),
                    ("m", "Surname"),
                ),
                "gender": (("p", "Sex"), ("p", "CodSex"), ("m", "Sex"), ("m", "CodSex"), ("p", "Gender")),
                "DBorn": (("p", "DBorn"), ("p", "DateBorn"), ("p", "BirthDate"), ("m", "DBorn")),
                "SPassp": (("p", "SPassp"), ("m", "SPassp"), ("p", "PassportSeries")),
                "NPassp": (("p", "NPassp"), ("m", "NPassp"), ("p", "PassportNumber")),
                "DPasp": (("p", "DPasp"), ("m", "DPasp"), ("p", "PassportIssueDate")),
                "POLIS": (("p", "POLIS"), ("m", "POLIS"), ("p", "SNILS"), ("p", "Snils"), ("m", "SNILS")),
                "CodTypeEdu": (("gr", "CodTypeEdu"), ("sp", "CodTypeEdu"), ("sz", "CodTypeEdu"), ("m", "CodTypeEdu"), ("m", "TypeEdu")),
                "CodFormStudy": (("gr", "CodFormStudy"), ("m", "CodFormStudyNew"), ("m", "CodFormStudy"), ("m", "FormStudy")),
                "studentCardNumber": (("st", "StNum"), ("m", "idstudbil"), ("st", "StudentBilet"), ("m", "StudentBilet"), ("st", "StudentCardNumber"), ("m", "StudentCardNumber"), ("m", "CodStudent")),
                "gradeBookNumber": (("st", "NomerZachKnizka"), ("m", "NumZach"), ("m", "NomerZach"), ("st", "ZachBook"), ("m", "ZachBook"), ("st", "GradeBookNumber"), ("m", "GradeBookNumber"), ("m", "CodStudent")),
                "Course": (("st", "Course"), ("m", "Course"), ("gr", "YearStudy")),
                "NameGrup": (("gr", "NameGrup"), ("m", "NameGrup"), ("m", "GroupName"), ("m", "GroupNumber"), ("st", "CodGrup")),
                "CodSpecialityOKSO": (("sp", "CodSpecialityOKSO"), ("sz", "CodSpeciality"), ("m", "CodSpecialityOKSO"), ("m", "OKSO"), ("m", "SpecialityCode"), ("m", "CodSpeciality")),
                "Speciality": (("sz", "Specialization"), ("sp", "Speciality"), ("m", "Speciality"), ("m", "SpecialityName")),
                "DateEnrollment": (("st", "DFromAc"), ("m", "DateEnrollment"), ("m", "DBSt"), ("m", "DOrder"), ("m", "DateOrder")),
                "DateOrder": (("m", "DateOrder"), ("m", "DBSt"), ("m", "DOrder")),
                "NumOrder": (("m", "NumOrder"), ("m", "NOrder"), ("m", "OrderNumber")),
        }

        if student_bridge and person_table:
            student_alias_candidates["FIO"] = tuple(
                candidate for candidate in student_alias_candidates["FIO"] if candidate[0] == "p"
            )
            query = build_detected_select_with_student_person_join(
                table,
                student_bridge,
                person_table,
                schema,
                student_alias_candidates,
            )
        else:
            query = build_detected_select_with_join(
                table,
                None,
                student_alias_candidates,
            )
        cursor = connection.cursor()
        cursor.execute(query)
        rows = fetch_all_dicts(cursor)
        enrich_rows_with_grade_book_issue_dates(connection, rows)
        deduped_rows = dedupe_student_rows(rows)
        logging.error(
            "Academia students rows: raw=%s, deduped=%s",
            len(rows),
            len(deduped_rows),
        )
        return deduped_rows


def fetch_grades_for_student(
    connection: pyodbc.Connection,
    student_id: Any,
    use_stored_procedure: bool,
) -> List[Dict[str, Any]]:
    """Получает дисциплины и оценки студента через процедуру или прямой SQL-запрос."""
    cursor = connection.cursor()

    if use_stored_procedure:
        cursor.execute("EXEC sp_GetStudentGrades ?", student_id)
    else:
        cursor.execute(
            """
            SELECT
                disciplineName,
                grade,
                semester,
                date,
                CAST(NULL AS nvarchar(10)) AS course
            FROM GradeRecords
            WHERE studentId = ?
            ORDER BY semester, date, disciplineName;
            """,
            student_id,
        )

    return fetch_all_dicts(cursor)


def fetch_grades_direct_academia(
    connection: pyodbc.Connection,
    student_id: Any,
) -> List[Dict[str, Any]]:
    schema = describe_database_schema(connection)
    grade_candidates = rank_grade_tables(schema)
    if not getattr(fetch_grades_direct_academia, "_logged_candidates", False):
        if grade_candidates:
            logging.error(
                "Academia grade candidates: %s",
                " | ".join(
                    f"{candidate['full_name']} score={candidate['score']} columns="
                    f"{', '.join(column['name'] for column in candidate['columns'][:18])}"
                    for candidate in grade_candidates[:8]
                ),
            )
        else:
            logging.error("Academia grade candidates: none")
        setattr(fetch_grades_direct_academia, "_logged_candidates", True)

    table = grade_candidates[0] if grade_candidates else None
    if table is None or table["score"] < 15:
        raise RuntimeError("Не удалось автоопределить таблицу оценок Academia")

    student_column = first_matching_column(
        table["columns"], ("CodStudent", "studentId", "IdStudent")
    )
    if not student_column:
        raise RuntimeError(f"В таблице {table['full_name']} нет поля CodStudent/studentId")

    exam_row_column = first_matching_column(table["columns"], ("CodExamRow",))
    lookup_table = find_lookup_table_by_key(schema, "CodExamRow", table) if exam_row_column else None
    subject_table = find_subject_table(schema) if exam_row_column else None
    hours_vars_table = find_hours_vars_table(schema) if first_matching_column(table["columns"], ("CodVar",)) else None
    if hours_vars_table and not getattr(fetch_grades_direct_academia, "_logged_hours_vars", False):
        logging.error(
            "Academia hours vars source: %s; columns: %s",
            hours_vars_table["full_name"],
            ", ".join(column["name"] for column in hours_vars_table["columns"]),
        )
        setattr(fetch_grades_direct_academia, "_logged_hours_vars", True)
    if subject_table and not getattr(fetch_grades_direct_academia, "_logged_subject", False):
        logging.error(
            "Academia subject source: %s; columns: %s",
            subject_table["full_name"],
            ", ".join(column["name"] for column in subject_table["columns"]),
        )
        setattr(fetch_grades_direct_academia, "_logged_subject", True)
    if lookup_table and not getattr(fetch_grades_direct_academia, "_logged_lookup", False):
        logging.error(
            "Academia grade lookup source: %s; columns: %s",
            lookup_table["full_name"],
            ", ".join(column["name"] for column in lookup_table["columns"]),
        )
        setattr(fetch_grades_direct_academia, "_logged_lookup", True)

    alias_candidates = {
        "disciplineName": (
            ("subhv", "NameSub"),
            ("subhv", "NameSubject"),
            ("subhv", "NamePredmet"),
            ("subhv", "Discipline"),
            ("subhv", "Name"),
            ("sub", "NameSub"),
            ("sub", "NameSubject"),
            ("sub", "NamePredmet"),
            ("sub", "Discipline"),
            ("sub", "Name"),
            ("er", "NameDiscipline"),
            ("er", "Discipline"),
            ("er", "Disciplina"),
            ("er", "Predmet"),
            ("er", "Subject"),
            ("er", "NamePredmet"),
            ("er", "Name"),
            ("er", "Title"),
            ("g", "disciplineName"),
            ("g", "NameDiscipline"),
            ("g", "Discipline"),
            ("g", "Disciplina"),
            ("g", "Predmet"),
            ("g", "Subject"),
            ("g", "NamePredmet"),
            ("g", "NameKursRabot"),
            ("g", "CodExamRow"),
        ),
        "grade": (("g", "grade"), ("g", "Ocenka"), ("g", "Mark"), ("g", "Ball"), ("g", "Itog"), ("g", "Result"), ("g", "CodECTSmark")),
        "course": (("g", "Course"), ("g", "Kurs")),
        "semester": (("g", "semester"), ("g", "Semestr"), ("g", "Sem"), ("g", "NumTerm")),
        "date": (("g", "date"), ("g", "DateMark"), ("g", "DExam"), ("g", "Data"), ("g", "DateExam"), ("g", "DateHandling")),
    }
    from_clause = f"FROM {qualified_table_name(table['schema'], table['name'])} AS g"
    source_columns = {"g": table["columns"], "er": [], "sub": [], "hv": [], "subhv": []}
    if hours_vars_table and subject_table:
        grade_var_column = first_matching_column(table["columns"], ("CodVar",))
        hours_var_column = first_matching_column(hours_vars_table["columns"], ("CodVar",))
        hours_subject_column = first_matching_column(hours_vars_table["columns"], ("CodSub", "CodSubject", "CodPredmet"))
        subject_key_column = first_matching_column(subject_table["columns"], ("CodSub", "CodSubject", "CodPredmet"))
        if grade_var_column and hours_var_column and hours_subject_column and subject_key_column:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(hours_vars_table['schema'], hours_vars_table['name'])} AS hv"
                f" ON hv.{quote_sql_identifier(hours_var_column)} = g.{quote_sql_identifier(grade_var_column)}"
                f" LEFT JOIN {qualified_table_name(subject_table['schema'], subject_table['name'])} AS subhv"
                f" ON subhv.{quote_sql_identifier(subject_key_column)} = hv.{quote_sql_identifier(hours_subject_column)}"
            )
            source_columns["hv"] = hours_vars_table["columns"]
            source_columns["subhv"] = subject_table["columns"]
    if subject_table and exam_row_column:
        subject_key_column = first_matching_column(subject_table["columns"], ("CodSub", "CodSubject", "CodPredmet"))
        if subject_key_column:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(subject_table['schema'], subject_table['name'])} AS sub"
                f" ON sub.{quote_sql_identifier(subject_key_column)} = g.{quote_sql_identifier(exam_row_column)}"
            )
            source_columns["sub"] = subject_table["columns"]
    if lookup_table and exam_row_column:
        lookup_key_column = first_matching_column(lookup_table["columns"], ("CodExamRow",))
        if lookup_key_column:
            from_clause += (
                f" LEFT JOIN {qualified_table_name(lookup_table['schema'], lookup_table['name'])} AS er"
                f" ON er.{quote_sql_identifier(lookup_key_column)} = g.{quote_sql_identifier(exam_row_column)}"
            )
            source_columns["er"] = lookup_table["columns"]
    query = build_detected_select_from_sources(
        from_clause,
        source_columns,
        alias_candidates,
        text_coalesce_aliases=("disciplineName",),
    ).rstrip(";")
    query += f" WHERE g.{quote_sql_identifier(student_column)} = ?;"

    if not getattr(fetch_grades_direct_academia, "_logged_source", False):
        logging.error(
            "Academia grades source: %s; columns: %s",
            table["full_name"],
            ", ".join(column["name"] for column in table["columns"]),
        )
        setattr(fetch_grades_direct_academia, "_logged_source", True)

    cursor = connection.cursor()
    cursor.execute(query, student_id)
    return fetch_all_dicts(cursor)


def fetch_grades_for_student_academia(
    connection: pyodbc.Connection,
    student_id: Any,
    use_stored_procedure: bool,
) -> List[Dict[str, Any]]:
    if use_stored_procedure:
        try:
            return fetch_grades_for_student(connection, student_id, use_stored_procedure)
        except pyodbc.Error as exc:
            if not getattr(fetch_grades_for_student_academia, "_logged_sp_error", False):
                logging.error("Academia grades stored procedure/query failed: %s", exc)
                setattr(fetch_grades_for_student_academia, "_logged_sp_error", True)
    try:
        return fetch_grades_direct_academia(connection, student_id)
    except Exception as exc:
        if not getattr(fetch_grades_for_student_academia, "_logged_fallback_error", False):
            logging.error("Academia grades fallback failed: %s", exc)
            setattr(fetch_grades_for_student_academia, "_logged_fallback_error", True)
        return []


def get_value(row: Dict[str, Any], *names: str) -> Any:
    """Возвращает значение поля без жесткой привязки к регистру имени колонки."""
    lower_map = {str(key).lower(): key for key in row.keys()}
    for name in names:
        if name in row:
            return row[name]
        real_key = lower_map.get(name.lower())
        if real_key is not None:
            return row[real_key]
    return None


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_date_value(value: Any) -> Optional[date]:
    if value is None or clean_text(value) == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = clean_text(value)
    for date_format in DATE_INPUT_FORMATS:
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    raise ValueError(f"некорректная дата: {text}")


def require_text(value: Any, field_name: str, errors: List[str]) -> str:
    text = clean_text(value)
    if not text:
        errors.append(f"{field_name}: поле не заполнено")
    return text


def validate_date(
    value: Any,
    field_name: str,
    errors: List[str],
    required: bool = False,
) -> Optional[date]:
    if clean_text(value) == "":
        if required:
            errors.append(f"{field_name}: дата не заполнена")
        return None

    try:
        return parse_date_value(value)
    except ValueError as exc:
        errors.append(f"{field_name}: {exc}")
        return None


def split_fio(value: Any) -> Tuple[str, str, str]:
    parts = clean_text(value).split()
    last_name = parts[0] if len(parts) > 0 else ""
    first_name = parts[1] if len(parts) > 1 else ""
    middle_name = " ".join(parts[2:]) if len(parts) > 2 else ""
    return last_name, first_name, middle_name


def looks_like_person_name(last_name: str, first_name: str, middle_name: str = "") -> bool:
    parts = [part for part in (last_name, first_name, middle_name) if part]
    if len(parts) < 2:
        return False

    bad_words = {
        "смена",
        "спец-ти",
        "специальности",
        "группы",
        "назначить",
        "старостой",
        "тип",
        "фин",
        "общежития",
        "отчисление",
        "зачисление",
        "перевод",
        "договор",
        "приказ",
        "форма",
        "обучения",
    }
    for part in parts[:3]:
        lowered = part.lower().strip(".,;:()[]{}")
        if lowered in bad_words:
            return False
        if any(char.isdigit() for char in part):
            return False
        if not re.fullmatch(r"[A-Za-zА-Яа-яЁё][A-Za-zА-Яа-яЁё'`-]*", part):
            return False
    return True


def student_row_quality(row: Dict[str, Any]) -> int:
    last_name = clean_text(get_value(row, "lastName", "last_name"))
    first_name = clean_text(get_value(row, "firstName", "first_name"))
    middle_name = clean_text(get_value(row, "middleName", "middle_name"))
    if not last_name or not first_name:
        fio_last, fio_first, fio_middle = split_fio(get_value(row, "FIO", "fio"))
        last_name = last_name or fio_last
        first_name = first_name or fio_first
        middle_name = middle_name or fio_middle

    score = 0
    if looks_like_person_name(last_name, first_name, middle_name):
        score += 50
    for field in (
        "DBorn",
        "POLIS",
        "Course",
        "NameGrup",
        "CodSpecialityOKSO",
        "Speciality",
        "DateEnrollment",
        "DateOrder",
        "NumOrder",
    ):
        if clean_text(get_value(row, field)):
            score += 1
    return score


def dedupe_student_rows(rows: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    best_rows: Dict[str, Dict[str, Any]] = {}
    best_scores: Dict[str, int] = {}
    for row in rows:
        student_id = clean_text(get_value(row, "studentId", "id", "IdStudent", "CodStudent"))
        key = student_id or f"row-{len(best_rows)}"
        score = student_row_quality(row)
        if key not in best_rows or score > best_scores[key]:
            best_rows[key] = row
            best_scores[key] = score
    return list(best_rows.values())


def dedupe_student_records(records: Sequence[StudentRecord]) -> List[StudentRecord]:
    seen_ids: set[str] = set()
    seen_cards: set[str] = set()
    seen_grade_books: set[str] = set()
    deduped: List[StudentRecord] = []
    for record in records:
        student_id = clean_text(record.student_id).lower()
        card_number = clean_text(record.student_card_number).lower()
        grade_book_number = clean_text(record.grade_book_number).lower()
        if student_id and student_id in seen_ids:
            continue
        if card_number and card_number in seen_cards:
            continue
        if grade_book_number and grade_book_number in seen_grade_books:
            continue

        if student_id:
            seen_ids.add(student_id)
        if card_number:
            seen_cards.add(card_number)
        if grade_book_number:
            seen_grade_books.add(grade_book_number)
        deduped.append(record)
    return deduped


def normalize_gender(value: Any) -> str:
    text = clean_text(value).lower()
    if text in {"1", "м", "муж", "male", "m"}:
        return "Муж"
    if text in {"2", "ж", "жен", "female", "f"}:
        return "Жен"
    return clean_text(value)


def education_level_from_code(value: Any) -> Tuple[str, str]:
    text = clean_text(value)
    mapping = {
        "03": ("Среднее профессиональное", "03"),
        "3": ("Среднее профессиональное", "03"),
        "09": ("Высшее - бакалавриат", "09"),
        "9": ("Высшее - бакалавриат", "09"),
        "10": ("Высшее - специалитет", "10"),
        "11": ("Высшее - магистратура", "11"),
    }
    return mapping.get(text, ("", text))


def education_form_from_code(value: Any) -> str:
    text = clean_text(value)
    mapping = {
        "1": "Очная",
        "2": "Очно-заочная (вечерняя)",
        "3": "Заочная",
    }
    return mapping.get(text, text)


def study_duration_months(level_code: str, education_form: str) -> str:
    if level_code == "03":
        return "36"
    if "магистрат" in education_form.lower():
        return "24"
    if level_code == "10":
        return "60"
    if level_code == "09":
        return "48"
    return ""


def add_months(base_date: Optional[date], months: str) -> Optional[date]:
    if not base_date or not clean_text(months).isdigit():
        return None
    total_month = base_date.month - 1 + int(months)
    year = base_date.year + total_month // 12
    month = total_month % 12 + 1
    day = min(base_date.day, 28)
    return date(year, month, day)


def is_required_date(field_code: str, config: ValidationConfig) -> bool:
    normalized = {field.lower() for field in config.required_date_fields}
    return field_code.lower() in normalized


def validate_student(
    row: Dict[str, Any],
    validation_config: ValidationConfig,
) -> Tuple[Optional[StudentRecord], List[str]]:
    """Проверяет обязательные поля студента перед выгрузкой."""
    errors: List[str] = []

    student_id = get_value(row, "studentId", "id")
    last_name = require_text(get_value(row, "lastName", "last_name"), "Фамилия", errors)
    first_name = require_text(get_value(row, "firstName", "first_name"), "Имя", errors)
    middle_name = clean_text(get_value(row, "middleName", "middle_name"))
    if validation_config.require_middle_name and not middle_name:
        errors.append("Отчество: поле не заполнено")

    snils = require_text(get_value(row, "snils"), "СНИЛС", errors)
    grade_book_number = require_text(
        get_value(row, "gradeBookNumber", "grade_book_number"),
        "Номер зачётки",
        errors,
    )

    birth_date = validate_date(
        get_value(row, "birthDate", "birth_date"),
        "Дата рождения",
        errors,
        required=is_required_date("birthDate", validation_config),
    )
    enrollment_date = validate_date(
        get_value(row, "enrollmentDate", "enrollment_date"),
        "Дата зачисления",
        errors,
        required=is_required_date("enrollmentDate", validation_config),
    )
    order_date = validate_date(
        get_value(row, "orderDate", "order_date"),
        "Дата приказа",
        errors,
        required=is_required_date("orderDate", validation_config),
    )

    if errors:
        return None, errors

    return (
        StudentRecord(
            student_id=student_id,
            last_name=last_name,
            first_name=first_name,
            middle_name=middle_name,
            snils=snils,
            birth_date=birth_date,
            student_card_number=clean_text(get_value(row, "studentCardNumber")),
            grade_book_number=grade_book_number,
            grade_book_issue_date=validate_date(
                get_value(row, "gradeBookIssueDate", "DateGradeBook", "gradeBookIssueDate"),
                "Дата выдачи зачётной книжки",
                [],
                required=False,
            ),
            course=clean_text(get_value(row, "course")),
            group_number=clean_text(get_value(row, "groupNumber", "group_number")),
            specialization_code=clean_text(
                get_value(row, "specializationCode", "specialization_code")
            ),
            specialization_name=clean_text(
                get_value(row, "specializationName", "specialization_name")
            ),
            education_form=clean_text(get_value(row, "educationForm", "education_form")),
            enrollment_date=enrollment_date,
            order_number=clean_text(get_value(row, "orderNumber", "order_number")),
            order_date=order_date,
        ),
        [],
    )


def validate_student_academia(
    row: Dict[str, Any],
    validation_config: ValidationConfig,
) -> Tuple[Optional[StudentRecord], List[str]]:
    errors: List[str] = []

    student_id = get_value(row, "studentId", "id", "IdStudent", "CodStudent")
    last_name = clean_text(get_value(row, "lastName", "last_name"))
    first_name = clean_text(get_value(row, "firstName", "first_name"))
    middle_name = clean_text(get_value(row, "middleName", "middle_name"))

    if not last_name or not first_name:
        fio_last, fio_first, fio_middle = split_fio(get_value(row, "FIO", "fio"))
        if looks_like_person_name(fio_last, fio_first, fio_middle):
            last_name = last_name or fio_last
            first_name = first_name or fio_first
            middle_name = middle_name or fio_middle

    if (last_name or first_name) and not looks_like_person_name(last_name, first_name, middle_name):
        errors.append(
            "ФИО: похоже на текст приказа или служебное описание, а не на фамилию/имя студента"
        )

    last_name = require_text(last_name, "Фамилия", errors)
    first_name = require_text(first_name, "Имя", errors)
    if validation_config.require_middle_name and not middle_name:
        errors.append("Отчество: поле не заполнено")

    snils = clean_text(get_value(row, "POLIS", "snils", "SNILS")) or "-"
    grade_book_number = clean_text(
        get_value(row, "gradeBookNumber", "grade_book_number", "NumZach", "NomerZach", "ZachBook")
    ) or clean_text(student_id)

    birth_date = validate_date(
        get_value(row, "birthDate", "birth_date", "DBorn"),
        "Дата рождения",
        errors,
        required=False,
    )
    enrollment_date = validate_date(
        get_value(row, "enrollmentDate", "enrollment_date", "DateEnrollment", "DBSt", "DOrder", "DateOrder"),
        "Дата зачисления",
        errors,
        required=False,
    )
    order_date = validate_date(
        get_value(row, "orderDate", "order_date", "DateOrder", "DBSt"),
        "Дата приказа",
        errors,
        required=False,
    )
    passport_issue_date = validate_date(
        get_value(row, "passportIssueDate", "DPasp"),
        "Дата выдачи документа РФ",
        errors,
        required=False,
    )

    education_level_name, education_level_code = education_level_from_code(
        get_value(row, "educationLevelCode", "CodTypeEdu")
    )
    education_form = education_form_from_code(get_value(row, "educationForm", "CodFormStudy"))
    duration_months = clean_text(get_value(row, "studyDurationMonths"))
    duration_months = duration_months or study_duration_months(education_level_code, education_form)
    planned_graduation_date = validate_date(
        get_value(row, "plannedGraduationDate"),
        "Планируемая дата окончания",
        errors,
        required=False,
    ) or add_months(enrollment_date, duration_months)

    if errors:
        return None, errors

    return (
        StudentRecord(
            student_id=student_id,
            last_name=last_name,
            first_name=first_name,
            middle_name=middle_name,
            gender=normalize_gender(get_value(row, "gender", "Sex", "CodSex")),
            snils=snils,
            birth_date=birth_date,
            passport_type=clean_text(get_value(row, "passportType")) or "Паспорт гражданина Российской Федерации",
            passport_series=clean_text(get_value(row, "passportSeries", "SPassp")),
            passport_number=clean_text(get_value(row, "passportNumber", "NPassp")),
            passport_issue_date=passport_issue_date,
            citizenship=clean_text(get_value(row, "citizenship")) or "643",
            education_level_name=education_level_name,
            education_level_code=education_level_code,
            student_card_number=clean_text(get_value(row, "studentCardNumber", "idstudbil")) or clean_text(student_id) or "090909",
            student_card_issue_date=enrollment_date,
            grade_book_number=grade_book_number,
            grade_book_issue_date=validate_date(
                get_value(row, "gradeBookIssueDate", "DateGradeBook", "gradeBookIssueDate"),
                "Дата выдачи зачётной книжки",
                [],
                required=False,
            ) or enrollment_date,
            course=clean_text(get_value(row, "course", "Course")),
            current_study_year=clean_text(get_value(row, "currentStudyYear")) or str(datetime.now().year),
            group_number=clean_text(get_value(row, "groupNumber", "group_number", "NameGrup")),
            specialization_code=clean_text(get_value(row, "specializationCode", "specialization_code", "CodSpecialityOKSO", "CodSpeciality")),
            specialization_name=clean_text(get_value(row, "specializationName", "specialization_name", "Speciality")),
            education_program_name=clean_text(get_value(row, "educationProgramName")),
            education_form=education_form,
            enrollment_date=enrollment_date,
            order_number=clean_text(get_value(row, "orderNumber", "order_number", "NumOrder", "NOrder")),
            order_date=order_date,
            study_duration_months=duration_months,
            funding_source=clean_text(get_value(row, "fundingSource")) or "Федеральный бюджет",
            places_type=clean_text(get_value(row, "placesType")) or "Основные места в рамках КЦП",
            has_first_higher_education=clean_text(get_value(row, "hasFirstHigherEducation")) or "Нет",
            has_scholarship=clean_text(get_value(row, "hasScholarship")) or "Нет",
            has_transfers=clean_text(get_value(row, "hasTransfers")) or "Нет",
            has_academic_leave=clean_text(get_value(row, "hasAcademicLeave")) or "Нет",
            planned_graduation_date=planned_graduation_date,
            send_to_gir="Да" if education_form == "Очная" else "",
        ),
        [],
    )


def validate_grade(
    row: Dict[str, Any],
    student: StudentRecord,
) -> Tuple[Optional[GradeBookRecord], List[str]]:
    """Проверяет строку зачетной книжки: дисциплину, оценку, семестр и дату."""
    errors: List[str] = []
    discipline_name = require_text(
        get_value(row, "disciplineName", "discipline_name"),
        "Название дисциплины",
        errors,
    )
    grade = require_text(get_value(row, "grade"), "Оценка", errors)
    semester = require_text(get_value(row, "semester"), "Семестр", errors)
    grade_date = validate_date(
        get_value(row, "date", "gradeDate", "grade_date"),
        "Дата оценки",
        errors,
        required=True,
    )

    if errors:
        return None, errors

    grade_course = clean_text(get_value(row, "course", "Course", "Kurs"))
    if not grade_course:
        grade_course = course_from_semester(semester) or student.course

    return (
        GradeBookRecord(
            student_id=student.student_id,
            last_name=student.last_name,
            first_name=student.first_name,
            middle_name=student.middle_name,
            course=grade_course,
            grade_book_number=student.grade_book_number,
            grade_book_issue_date=student.grade_book_issue_date,
            discipline_name=discipline_name,
            grade=grade,
            semester=semester,
            grade_date=grade_date,
        ),
        [],
    )


def grade_record_key(record: GradeBookRecord) -> Tuple[str, str, str]:
    return (
        clean_text(record.grade_book_number).lower(),
        clean_text(record.discipline_name).lower(),
        clean_text(record.semester).lower(),
    )


def grade_value_score(value: Any) -> int:
    text = clean_text(value).lower()
    numeric_match = re.search(r"\d+", text)
    if numeric_match:
        return int(numeric_match.group(0))
    if text in {"зачет", "зачёт", "зачтено", "зач"}:
        return 5
    if text in {"не зачет", "незачет", "незачёт", "не зачтено"}:
        return 2
    return 0


def grade_record_score(record: GradeBookRecord) -> Tuple[int, date]:
    return (
        grade_value_score(record.grade),
        record.grade_date or date.min,
    )


def dedupe_grade_records(records: Sequence[GradeBookRecord]) -> List[GradeBookRecord]:
    best_records: Dict[Tuple[str, str, str], GradeBookRecord] = {}
    best_scores: Dict[Tuple[str, str, str], Tuple[int, date]] = {}
    for record in records:
        key = grade_record_key(record)
        score = grade_record_score(record)
        if key not in best_records or score > best_scores[key]:
            best_records[key] = record
            best_scores[key] = score
    return list(best_records.values())


def log_student_errors(student_id: Any, errors: Iterable[str]) -> None:
    logging.error("Студент id=%s пропущен: %s", student_id, "; ".join(errors))


def should_silently_skip_student(errors: Sequence[str]) -> bool:
    return bool(errors) and all(
        error.startswith("ФИО: похоже на текст приказа")
        or error.startswith("Фамилия: поле не заполнено")
        or error.startswith("Имя: поле не заполнено")
        or error.startswith("Отчество: поле не заполнено")
        for error in errors
    )


def log_grade_errors(student: StudentRecord, errors: Iterable[str]) -> None:
    logging.error(
        "Оценка студента id=%s, зачётка=%s пропущена: %s",
        student.student_id,
        student.grade_book_number,
        "; ".join(errors),
    )


def create_workbook(
    headers: Sequence[str],
    sheet_title: str,
    template_path: Optional[Path],
    config: AppConfig,
) -> Tuple[Workbook, Any, int]:
    """
    Создает новую книгу или заполняет готовый шаблон.

    По умолчанию шаблоны не используются. Чтобы заполнить готовый образец,
    укажите путь к нему в config.ini и установите use_templates = true.
    """
    if config.paths.use_templates and template_path and template_path.exists():
        wb = load_workbook(template_path)
        ws = wb.active
        start_row = max(config.paths.template_start_row, 2)
        return wb, ws, start_row

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    write_headers(ws, headers)
    return wb, ws, 2


def write_headers(ws: Any, headers: Sequence[str]) -> None:
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for column_index, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=column_index, value=excel_safe_value(title))
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def append_row(ws: Any, row_index: int, values: Sequence[Any], date_format: str) -> None:
    for column_index, value in enumerate(values, start=1):
        write_cell_value(ws, row_index, column_index, value, date_format)


def template_header_map(ws: Any, header_row: int = 1) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for cell in ws[header_row]:
        if cell.value is None:
            continue
        headers[clean_text(cell.value)] = cell.column
    return headers


def write_template_values(
    ws: Any,
    row_index: int,
    headers: Dict[str, int],
    values_by_header: Dict[str, Any],
    date_format: str,
) -> None:
    for header, value in values_by_header.items():
        column_index = headers.get(header)
        if column_index is None:
            continue
        write_cell_value(ws, row_index, column_index, value, date_format)


def column_letter_to_index(column_letter: str) -> int:
    index = 0
    for char in column_letter.upper():
        if not ("A" <= char <= "Z"):
            continue
        index = index * 26 + ord(char) - ord("A") + 1
    return index


def write_template_columns(
    ws: Any,
    row_index: int,
    values_by_column: Dict[str, Any],
    date_format: str,
) -> None:
    for column_letter, value in values_by_column.items():
        column_index = column_letter_to_index(column_letter)
        write_cell_value(ws, row_index, column_index, value, date_format)


def write_cell_value(ws: Any, row_index: int, column_index: int, value: Any, date_format: str) -> None:
    safe_value = excel_safe_value(value)
    cell = ws.cell(row=row_index, column=column_index, value=safe_value)
    if isinstance(safe_value, date):
        cell.number_format = date_format
    cell.alignment = Alignment(vertical="top", wrap_text=True)


def border_with_outline(
    existing_border: Border,
    *,
    left: Optional[Side] = None,
    right: Optional[Side] = None,
    top: Optional[Side] = None,
    bottom: Optional[Side] = None,
) -> Border:
    return Border(
        left=left or existing_border.left,
        right=right or existing_border.right,
        top=top or existing_border.top,
        bottom=bottom or existing_border.bottom,
        diagonal=existing_border.diagonal,
        diagonal_direction=existing_border.diagonal_direction,
        diagonalUp=existing_border.diagonalUp,
        diagonalDown=existing_border.diagonalDown,
        outline=existing_border.outline,
        vertical=existing_border.vertical,
        horizontal=existing_border.horizontal,
    )


def apply_template_outline(ws: Any, start_row: int = 1, start_column: int = 1) -> None:
    end_row = ws.max_row
    end_column = ws.max_column
    if end_row < start_row or end_column < start_column:
        return

    black_side = Side(style="thin", color="000000")
    for column_index in range(start_column, end_column + 1):
        for row_index, side_name in ((start_row, "top"), (end_row, "bottom")):
            cell = ws.cell(row=row_index, column=column_index)
            try:
                cell.border = border_with_outline(cell.border, **{side_name: black_side})
            except AttributeError:
                continue

    for row_index in range(start_row, end_row + 1):
        for column_index, side_name in ((start_column, "left"), (end_column, "right")):
            cell = ws.cell(row=row_index, column=column_index)
            try:
                cell.border = border_with_outline(cell.border, **{side_name: black_side})
            except AttributeError:
                continue


def autosize_columns(ws: Any, max_width: int = 45) -> None:
    for column_index, column_cells in enumerate(ws.columns, start=1):
        max_length = 0
        for cell in column_cells:
            if cell.value is None:
                continue
            max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(column_index)].width = min(
            max(max_length + 2, 12),
            max_width,
        )


def save_workbook(wb: Workbook, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def grade_student_key(grade: GradeBookRecord) -> str:
    return clean_text(grade.grade_book_number).lower() or clean_text(grade.student_id).lower()


def grade_discipline_key(grade: GradeBookRecord) -> Tuple[str, str]:
    return (
        clean_text(grade.discipline_name),
        clean_text(grade.semester),
    )


def grade_discipline_title(key: Tuple[str, str]) -> str:
    discipline_name, semester = key
    if semester:
        return f"{discipline_name} (семестр {semester})"
    return discipline_name


def date_to_text(value: Optional[date], date_format: str) -> str:
    if value is None:
        return ""
    if date_format.upper() == "DD.MM.YYYY":
        return value.strftime("%d.%m.%Y")
    if date_format.upper() == "YYYY-MM-DD":
        return value.strftime("%Y-%m-%d")
    return value.strftime("%d.%m.%Y")


def course_from_semester(value: Any) -> str:
    text = clean_text(value)
    match = re.search(r"\d+", text)
    if not match:
        return ""
    semester = int(match.group(0))
    if semester <= 0:
        return ""
    return str(min(4, max(1, (semester + 1) // 2)))


def normalize_course(value: Any, fallback_semester: Any = None) -> str:
    text = clean_text(value)
    match = re.search(r"\d+", text)
    if match:
        course = int(match.group(0))
        if 1 <= course <= 4:
            return str(course)
    return course_from_semester(fallback_semester)


def academic_year_from_date(value: Optional[date]) -> str:
    if value is None:
        return ""
    start_year = value.year if value.month >= 9 else value.year - 1
    return f"{start_year}/{start_year + 1}"


def full_student_name_from_grade(grade: GradeBookRecord) -> str:
    return " ".join(
        part
        for part in (
            clean_text(grade.last_name),
            clean_text(grade.first_name),
            clean_text(grade.middle_name),
        )
        if part
    )


def grade_template_item(grade: GradeBookRecord, date_format: str) -> str:
    return " | ".join(
        (
            clean_text(grade.discipline_name),
            academic_year_from_date(grade.grade_date),
            "",
            clean_text(grade.grade),
            date_to_text(grade.grade_date, date_format),
            "",
        )
    )


def prepare_grade_book_attestation_columns(ws: Any, max_discipline_count: int) -> None:
    start_column = 18
    discipline_count = max(max_discipline_count, 1)
    end_column = start_column + discipline_count - 1

    attestation_header = clean_text(ws.cell(1, start_column).value) or (
        "Сведения о результатах промежуточной аттестации: зачеты и экзамены "
        "[Наименование учебных предметов/курсов/дисциплин (модулей) | Учебный год | "
        "Общее количество часов (в зачетной единице) | Оценка | Дата сдачи | "
        "Фамилия и инициалы преподавателя ]"
    )
    header_style_source = ws.cell(1, start_column)

    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row == 1 and merged_range.max_row == 1 and merged_range.max_col >= start_column:
            ws.unmerge_cells(str(merged_range))

    for column_index in range(start_column, max(ws.max_column, end_column) + 1):
        cell = ws.cell(1, column_index)
        if column_index == start_column:
            cell.value = attestation_header
        elif column_index <= end_column:
            cell.value = None
        elif column_index <= 34:
            cell.value = None

        cell._style = copy(header_style_source._style)
        cell.font = copy(header_style_source.font)
        cell.fill = copy(header_style_source.fill)
        cell.border = copy(header_style_source.border)
        cell.alignment = copy(header_style_source.alignment)

    if end_column > start_column:
        ws.merge_cells(start_row=1, start_column=start_column, end_row=1, end_column=end_column)

    for column_index in range(start_column, end_column + 1):
        ws.column_dimensions[get_column_letter(column_index)].width = 34


def grouped_grades_by_student(
    grades: Sequence[GradeBookRecord],
) -> List[Tuple[GradeBookRecord, Dict[Tuple[str, str], GradeBookRecord]]]:
    grouped: Dict[str, Dict[Tuple[str, str], GradeBookRecord]] = {}
    first_grade: Dict[str, GradeBookRecord] = {}
    best_scores: Dict[Tuple[str, Tuple[str, str]], Tuple[int, date]] = {}

    for grade in grades:
        student_key = grade_student_key(grade)
        if not student_key:
            continue

        first_grade.setdefault(student_key, grade)
        discipline_key = grade_discipline_key(grade)
        score_key = (student_key, discipline_key)
        score = grade_record_score(grade)
        if score_key not in best_scores or score > best_scores[score_key]:
            grouped.setdefault(student_key, {})[discipline_key] = grade
            best_scores[score_key] = score

    return [(first_grade[key], grouped[key]) for key in first_grade if key in grouped]


def sorted_grade_discipline_keys(grades: Sequence[GradeBookRecord]) -> List[Tuple[str, str]]:
    keys = {grade_discipline_key(grade) for grade in grades if clean_text(grade.discipline_name)}
    return sorted(keys, key=lambda item: (clean_text(item[1]).zfill(3), clean_text(item[0]).lower()))


def write_grade_book_template_summary(
    ws: Any,
    row_index: int,
    grouped_students: Sequence[Tuple[GradeBookRecord, Dict[Tuple[str, str], GradeBookRecord]]],
    config: AppConfig,
) -> int:
    headers = template_header_map(ws)
    for first_grade, grades_by_discipline in grouped_students:
        ordered_grades = [
            grades_by_discipline[key]
            for key in sorted(grades_by_discipline, key=lambda item: (clean_text(item[1]).zfill(3), clean_text(item[0]).lower()))
        ]
        write_template_values(
            ws,
            row_index,
            headers,
            {
                "UID студенческого билета": first_grade.student_id,
                "ФАМИЛИЯ": first_grade.last_name,
                "ИМЯ": first_grade.first_name,
                "ОТЧЕСТВО": first_grade.middle_name,
                "КУРС": first_grade.course,
                "НОМЕР ЗАЧЕТНОЙ КНИЖКИ": first_grade.grade_book_number,
            },
            config.date_format,
        )
        for column_index, value in {
            18: "\n".join(grade.discipline_name for grade in ordered_grades),
            19: "\n".join(grade.semester for grade in ordered_grades),
            20: "\n".join(grade.grade for grade in ordered_grades),
            21: "\n".join(date_to_text(grade.grade_date, config.date_format) for grade in ordered_grades),
        }.items():
            write_cell_value(ws, row_index, column_index, value, config.date_format)
        row_index += 1
    return row_index


def write_transposed_grade_books_sheet(
    wb: Workbook,
    grades: Sequence[GradeBookRecord],
    config: AppConfig,
    sheet_title: str = "По дисциплинам",
) -> None:
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    ws = wb.create_sheet(sheet_title)

    grouped_students = grouped_grades_by_student(grades)
    discipline_keys = sorted_grade_discipline_keys(grades)
    max_discipline_count = max((EXCEL_MAX_COLUMNS - len(GRADE_BOOK_PIVOT_BASE_HEADERS)) // 3, 0)
    if len(discipline_keys) > max_discipline_count:
        logging.error(
            "Обрезан широкий лист зачётных книжек: дисциплин=%s, помещается=%s",
            len(discipline_keys),
            max_discipline_count,
        )
        discipline_keys = discipline_keys[:max_discipline_count]

    headers = list(GRADE_BOOK_PIVOT_BASE_HEADERS)
    for key in discipline_keys:
        title = grade_discipline_title(key)
        headers.extend([f"{title} | Оценка", f"{title} | Семестр", f"{title} | Дата"])

    write_headers(ws, headers)
    ws.freeze_panes = "G2"
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 22
    discipline_columns = {key: len(GRADE_BOOK_PIVOT_BASE_HEADERS) + index * 3 + 1 for index, key in enumerate(discipline_keys)}
    for first_column in discipline_columns.values():
        ws.column_dimensions[get_column_letter(first_column)].width = 14
        ws.column_dimensions[get_column_letter(first_column + 1)].width = 12
        ws.column_dimensions[get_column_letter(first_column + 2)].width = 13

    row_index = 2
    for first_grade, grades_by_discipline in grouped_students:
        base_values: List[Any] = [
            first_grade.student_id,
            first_grade.last_name,
            first_grade.first_name,
            first_grade.middle_name,
            first_grade.course,
            first_grade.grade_book_number,
        ]
        append_row(ws, row_index, base_values, config.date_format)
        for key, grade in grades_by_discipline.items():
            first_column = discipline_columns.get(key)
            if first_column is None:
                continue
            for offset, value in enumerate((grade.grade, grade.semester, grade.grade_date)):
                write_cell_value(ws, row_index, first_column + offset, value, config.date_format)
        row_index += 1


def grouped_grades_by_student_course(
    grades: Sequence[GradeBookRecord],
) -> List[Tuple[GradeBookRecord, str, List[GradeBookRecord]]]:
    grouped: Dict[str, Dict[str, Dict[Tuple[str, str], GradeBookRecord]]] = {}
    first_grade: Dict[str, GradeBookRecord] = {}
    best_scores: Dict[Tuple[str, str, Tuple[str, str]], Tuple[int, date]] = {}

    for grade in grades:
        student_key = grade_student_key(grade)
        if not student_key:
            continue
        course = normalize_course(grade.course, grade.semester)
        if not course:
            course = "1"
        if int(course) > 4:
            continue

        first_grade.setdefault(student_key, grade)
        discipline_key = grade_discipline_key(grade)
        score_key = (student_key, course, discipline_key)
        score = grade_record_score(grade)
        if score_key not in best_scores or score > best_scores[score_key]:
            grouped.setdefault(student_key, {}).setdefault(course, {})[discipline_key] = grade
            best_scores[score_key] = score

    rows: List[Tuple[GradeBookRecord, str, List[GradeBookRecord]]] = []
    for student_key, by_course in grouped.items():
        first = first_grade[student_key]
        for course in sorted(by_course, key=lambda item: int(item)):
            course_grades = sorted(
                by_course[course].values(),
                key=lambda grade: (
                    normalize_course(grade.course, grade.semester),
                    clean_text(grade.semester).zfill(3),
                    clean_text(grade.discipline_name).lower(),
                    grade.grade_date or date.min,
                ),
            )
            rows.append((first, course, course_grades))
    return rows


def write_grade_book_template_row(
    ws: Any,
    row_index: int,
    first_grade: GradeBookRecord,
    course: str,
    course_grades: Sequence[GradeBookRecord],
    config: AppConfig,
) -> None:
    headers = template_header_map(ws)
    issue_date = first_grade.grade_book_issue_date

    write_template_values(
        ws,
        row_index,
        headers,
        {
            "UID студенческого билета": first_grade.student_id,
            "ФАМИЛИЯ": first_grade.last_name,
            "ИМЯ": first_grade.first_name,
            "ОТЧЕСТВО": first_grade.middle_name,
            "КУРС": course,
            "НОМЕР ЗАЧЕТНОЙ КНИЖКИ": first_grade.grade_book_number,
            "ДАТА ВЫДАЧИ ЗАЧЕТНОЙ КНИЖКИ": issue_date,
        },
        config.date_format,
    )
    for column_index, value in {
        1: first_grade.student_id,
        2: first_grade.last_name,
        3: first_grade.first_name,
        4: first_grade.middle_name,
        5: course,
        6: first_grade.grade_book_number,
        7: issue_date,
    }.items():
        write_cell_value(ws, row_index, column_index, value, config.date_format)

    for offset, grade in enumerate(course_grades):
        write_cell_value(
            ws,
            row_index,
            18 + offset,
            grade_template_item(grade, config.date_format),
            config.date_format,
        )


def write_student_cards(
    students: Sequence[StudentRecord],
    output_path: Path,
    config: AppConfig,
) -> None:
    wb, ws, row_index = create_workbook(
        STUDENT_CARD_HEADERS,
        "Студенческие билеты",
        config.paths.student_card_template,
        config,
    )

    if config.paths.use_templates and config.paths.student_card_template:
        headers = template_header_map(ws)
        for student in students:
            write_template_values(
                ws,
                row_index,
                headers,
                {
                    "Фамилия получателя": student.last_name,
                    "Имя получателя": student.first_name,
                    "Отчество получателя": student.middle_name,
                    "Дата рождения получателя": student.birth_date,
                    "СНИЛС": student.snils,
                    "Номер студенческого билета или иного документа, подтверждающего обучение": student.student_card_number,
                    "Номер курса": student.course,
                    "Текущий год обучения": student.course,
                    "Наименование профессии, специальности, направления подготовки по которой проводится обучение": student.specialization_name,
                    "Код (шифр) профессии, специальности, направления подготовки, по которой проводится обучение": student.specialization_code,
                    "Наименование образовательной программы, по которой проводится обучение": student.specialization_name,
                    "Форма обучения": student.education_form,
                    "Студенческая  группа": student.group_number,
                    "Дата зачисления в образовательную или научную организацию": student.enrollment_date,
                    "Дата приказа о зачислении": student.order_date,
                    "Номер приказа о зачислении": student.order_number,
                    "Внешний идентификатор студбилета": student.student_id,
                },
                config.date_format,
            )
            write_template_columns(
                ws,
                row_index,
                {
                    "A": student.last_name,
                    "B": student.first_name,
                    "C": student.middle_name,
                    "G": student.gender,
                    "H": student.birth_date,
                    "J": student.passport_type,
                    "K": student.passport_series,
                    "L": student.passport_number,
                    "M": student.passport_issue_date,
                    "N": student.snils,
                    "Y": student.citizenship,
                    "Z": student.education_level_name,
                    "AA": student.education_level_code,
                    "AB": student.student_card_number,
                    "AC": student.student_card_issue_date,
                    "AD": student.course,
                    "AE": student.current_study_year,
                    "AF": student.specialization_name,
                    "AG": student.specialization_code,
                    "AH": student.education_program_name,
                    "AL": student.education_form,
                    "AM": student.group_number,
                    "AN": student.enrollment_date,
                    "AO": student.order_date,
                    "AP": student.order_number,
                    "AQ": student.study_duration_months,
                    "AR": student.funding_source,
                    "AS": student.places_type,
                    "AT": student.has_first_higher_education,
                    "AU": student.has_scholarship,
                    "AV": student.has_transfers,
                    "AW": student.has_academic_leave,
                    "AX": student.planned_graduation_date,
                    "BI": student.send_to_gir,
                    "BJ": student.student_id,
                },
                config.date_format,
            )
            row_index += 1

        apply_template_outline(ws)
        save_workbook(wb, output_path)
        return

    for student in students:
        append_row(
            ws,
            row_index,
            [
                student.last_name,
                student.first_name,
                student.middle_name,
                student.snils,
                student.birth_date,
                student.student_card_number,
                student.grade_book_number,
                student.course,
                student.group_number,
                student.specialization_code,
                student.specialization_name,
                student.education_form,
                student.enrollment_date,
                student.order_number,
                student.order_date,
            ],
            config.date_format,
        )
        row_index += 1

    autosize_columns(ws)
    apply_template_outline(ws)
    save_workbook(wb, output_path)


def write_grade_books(
    grades: Sequence[GradeBookRecord],
    output_path: Path,
    config: AppConfig,
) -> None:
    grade_rows = grouped_grades_by_student_course(grades)
    max_discipline_count = max((len(course_grades) for _, _, course_grades in grade_rows), default=1)

    if config.paths.use_templates and config.paths.grade_book_template and config.paths.grade_book_template.exists():
        wb = load_workbook(config.paths.grade_book_template)
        ws = wb.active
        for extra_ws in list(wb.worksheets[1:]):
            del wb[extra_ws.title]
        row_index = max(config.paths.template_start_row, 2)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Зачётные книжки"
        headers = list(GRADE_BOOK_PIVOT_BASE_HEADERS)
        headers.extend([""] * (17 - len(headers)))
        headers.append(
            "Сведения о результатах промежуточной аттестации: зачеты и экзамены "
            "[Наименование учебных предметов/курсов/дисциплин (модулей) | Учебный год | "
            "Общее количество часов (в зачетной единице) | Оценка | Дата сдачи | "
            "Фамилия и инициалы преподавателя]"
        )
        write_headers(ws, headers)
        row_index = 2

    prepare_grade_book_attestation_columns(ws, max_discipline_count)

    for first_grade, course, course_grades in grade_rows:
        write_grade_book_template_row(ws, row_index, first_grade, course, course_grades, config)
        row_index += 1

    apply_template_outline(ws)
    save_workbook(wb, output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description='Выгрузка данных из АСУ "ВУЗ" в Excel для ФИС ГИА и приема.'
    )
    parser.add_argument(
        "--config",
        default="config.ini",
        help="Путь к файлу настроек. По умолчанию: config.ini",
    )
    return parser.parse_args()


def run_export(
    config_path: str = "config.ini",
    progress_callback: ProgressCallback = None,
) -> ExportSummary:
    """Выполняет выгрузку и возвращает итоговую сводку для CLI или веб-интерфейса."""
    try:
        notify(progress_callback, "Загрузка конфигурации")
        config = load_config(config_path)
        config.paths.output_dir.mkdir(parents=True, exist_ok=True)
        setup_logging(config.paths.errors_log)
    except Exception as exc:
        return ExportSummary(success=False, message=f"Ошибка загрузки конфигурации: {exc}")

    try:
        notify(progress_callback, "Подключение к базе данных")
        connection = connect_to_database(config)
    except pyodbc.Error as exc:
        logging.exception("Ошибка подключения к БД")
        return ExportSummary(
            success=False,
            message=f"Не удалось подключиться к БД: {exc}",
            errors=1,
            errors_log=config.paths.errors_log,
        )

    if config.export_mode == "database_dump":
        try:
            notify(progress_callback, "Выгрузка базы данных в Excel")
            dump_path, dump_tables, dump_rows = export_database_dump(
                connection,
                config,
                progress_callback,
            )
        except Exception:
            logging.exception("Ошибка выгрузки базы данных в Excel")
            return ExportSummary(
                success=False,
                message="Не удалось выгрузить базу данных в Excel",
                errors=1,
                errors_log=config.paths.errors_log,
            )
        finally:
            connection.close()

        notify(progress_callback, "Выгрузка базы данных завершена")
        return ExportSummary(
            success=True,
            message="Выгрузка базы данных завершена",
            processed_students=dump_rows,
            exported_students=dump_tables,
            errors=0,
            errors_log=config.paths.errors_log,
            database_dump_path=dump_path,
            database_dump_tables=dump_tables,
            database_dump_rows=dump_rows,
        )

    processed_students = 0
    error_count = 0
    valid_students: List[StudentRecord] = []
    grade_records: List[GradeBookRecord] = []

    try:
        try:
            notify(progress_callback, "Получение списка студентов")
            raw_students = fetch_students_academia(connection)
        except (pyodbc.Error, RuntimeError):
            logging.exception("Ошибка получения списка студентов")
            return ExportSummary(
                success=False,
                message="Не удалось получить список студентов",
                errors=1,
                errors_log=config.paths.errors_log,
            )

        for row in raw_students:
            processed_students += 1
            if processed_students == 1 or processed_students % 50 == 0:
                notify(progress_callback, f"Проверка данных студентов: {processed_students}/{len(raw_students)}")
            student, errors = validate_student_academia(row, config.validation)
            if errors or student is None:
                if should_silently_skip_student(errors):
                    continue
                error_count += len(errors)
                log_student_errors(get_value(row, "studentId", "id"), errors)
                continue
            valid_students.append(student)

        before_student_dedupe = len(valid_students)
        valid_students = dedupe_student_records(valid_students)
        if before_student_dedupe != len(valid_students):
            logging.error(
                "Academia student records deduped: raw=%s, deduped=%s",
                before_student_dedupe,
                len(valid_students),
            )

        notify(progress_callback, f"Корректных студентов: {len(valid_students)}")
        for grade_index, student in enumerate(valid_students, start=1):
            try:
                notify(
                    progress_callback,
                    f"Получение оценок: {grade_index}/{len(valid_students)} зачётка {student.grade_book_number}",
                )
                raw_grades = fetch_grades_for_student_academia(
                    connection,
                    student.student_id,
                    config.use_stored_procedure,
                )
            except pyodbc.Error:
                error_count += 1
                logging.exception(
                    "Не удалось получить оценки студента id=%s, зачётка=%s",
                    student.student_id,
                    student.grade_book_number,
                )
                continue

            for grade_row in raw_grades:
                grade_record, errors = validate_grade(grade_row, student)
                if errors or grade_record is None:
                    error_count += len(errors)
                    log_grade_errors(student, errors)
                    continue
                grade_records.append(grade_record)

        before_grade_dedupe = len(grade_records)
        grade_records = dedupe_grade_records(grade_records)
        if before_grade_dedupe != len(grade_records):
            logging.error(
                "Academia grade rows deduped: raw=%s, deduped=%s",
                before_grade_dedupe,
                len(grade_records),
            )

        today = datetime.now().strftime("%Y%m%d")
        student_cards_path = config.paths.output_dir / f"student_cards_{today}.xlsx"
        grade_books_path = config.paths.output_dir / f"grade_books_{today}.xlsx"

        try:
            notify(progress_callback, "Запись файла студенческих билетов")
            write_student_cards(valid_students, student_cards_path, config)
            notify(progress_callback, "Запись файла зачётных книжек")
            write_grade_books(grade_records, grade_books_path, config)
        except Exception:
            logging.exception("Ошибка записи Excel-файлов")
            return ExportSummary(
                success=False,
                message="Не удалось записать Excel-файлы",
                processed_students=processed_students,
                exported_students=len(valid_students),
                grade_rows=len(grade_records),
                errors=error_count + 1,
                errors_log=config.paths.errors_log,
                student_cards_path=student_cards_path,
                grade_books_path=grade_books_path,
            )

    finally:
        connection.close()

    notify(progress_callback, "Выгрузка завершена")
    return ExportSummary(
        success=True,
        message="Выгрузка завершена",
        processed_students=processed_students,
        exported_students=len(valid_students),
        grade_rows=len(grade_records),
        errors=error_count,
        errors_log=config.paths.errors_log,
        student_cards_path=student_cards_path,
        grade_books_path=grade_books_path,
    )


def main() -> int:
    args = parse_args()
    summary = run_export(args.config, progress_callback=print)

    if not summary.success:
        print(summary.message, file=sys.stderr)
        if summary.errors_log:
            print(f"Подробности записаны в {summary.errors_log}")
        return 1

    print("Выгрузка завершена.")
    if summary.database_dump_path:
        print(f"Выгружено таблиц: {summary.database_dump_tables}")
        print(f"Выгружено строк: {summary.database_dump_rows}")
        print(f"Файл выгрузки базы данных: {summary.database_dump_path}")
        print(f"Лог ошибок: {summary.errors_log}")
        return 0

    print(f"Обработано студентов: {summary.processed_students}")
    print(f"Выгружено студентов: {summary.exported_students}")
    print(f"Выгружено строк зачётных книжек: {summary.grade_rows}")
    print(f"Ошибок: {summary.errors}")
    print(f"Лог ошибок: {summary.errors_log}")
    print(f"Файл студенческих билетов: {summary.student_cards_path}")
    print(f"Файл зачётных книжек: {summary.grade_books_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
