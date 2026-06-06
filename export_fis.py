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
import sys
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

import pyodbc
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DATE_INPUT_FORMATS = (
    "%Y-%m-%d",
    "%d.%m.%Y",
    "%Y-%m-%d %H:%M:%S",
    "%d.%m.%Y %H:%M:%S",
)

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


@dataclass
class DatabaseConfig:
    driver: str
    server: str
    database: str
    trusted_connection: bool
    username: str
    password: str
    encrypt: str
    trust_server_certificate: str
    connection_string: str
    timeout: int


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
class AppConfig:
    database: DatabaseConfig
    paths: PathConfig
    validation: ValidationConfig
    date_format: str
    use_stored_procedure: bool


@dataclass
class StudentRecord:
    student_id: Any
    last_name: str
    first_name: str
    middle_name: str
    snils: str
    birth_date: Optional[date]
    student_card_number: str
    grade_book_number: str
    course: str
    group_number: str
    specialization_code: str
    specialization_name: str
    education_form: str
    enrollment_date: Optional[date]
    order_number: str
    order_date: Optional[date]


@dataclass
class GradeBookRecord:
    grade_book_number: str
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


ProgressCallback = Optional[Callable[[str], None]]


def notify(progress_callback: ProgressCallback, message: str) -> None:
    if progress_callback:
        progress_callback(message)


def str_to_bool(value: str, default: bool = False) -> bool:
    if value is None:
        return default
    return str(value).strip().lower() in {"1", "yes", "true", "on", "да"}


def split_csv(value: str) -> List[str]:
    return [item.strip() for item in value.split(",") if item.strip()]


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

    output_dir = resolve_path(base_dir, paths.get("output_dir", "output"), "output")
    errors_log = resolve_path(base_dir, paths.get("errors_log", "errors.log"), "errors.log")
    student_template = resolve_path(base_dir, paths.get("student_card_template", ""))
    grade_template = resolve_path(base_dir, paths.get("grade_book_template", ""))

    if output_dir is None or errors_log is None:
        raise ValueError("В config.ini должны быть заданы output_dir и errors_log.")

    return AppConfig(
        database=DatabaseConfig(
            driver=db.get("driver", "ODBC Driver 18 for SQL Server"),
            server=db.get("server", ""),
            database=db.get("database", ""),
            trusted_connection=str_to_bool(db.get("trusted_connection", "yes"), True),
            username=db.get("username", ""),
            password=db.get("password", ""),
            encrypt=db.get("encrypt", "yes"),
            trust_server_certificate=db.get("trust_server_certificate", "yes"),
            connection_string=db.get("connection_string", ""),
            timeout=db.getint("timeout", fallback=30),
        ),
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


def build_connection_string(db: DatabaseConfig) -> str:
    """Собирает строку подключения. Можно полностью заменить через connection_string."""
    if db.connection_string.strip():
        return db.connection_string.strip()

    parts = [
        f"DRIVER={{{db.driver}}}",
        f"SERVER={db.server}",
        f"DATABASE={db.database}",
        f"Encrypt={db.encrypt}",
        f"TrustServerCertificate={db.trust_server_certificate}",
    ]

    if db.trusted_connection:
        parts.append("Trusted_Connection=yes")
    else:
        parts.append(f"UID={db.username}")
        parts.append(f"PWD={db.password}")

    return ";".join(parts) + ";"


def connect_to_database(config: AppConfig) -> pyodbc.Connection:
    """Подключается к MS SQL Server через pyodbc."""
    connection_string = build_connection_string(config.database)
    return pyodbc.connect(connection_string, timeout=config.database.timeout)


def fetch_all_dicts(cursor: pyodbc.Cursor) -> List[Dict[str, Any]]:
    columns = [column[0] for column in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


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
    cursor.execute(query)
    return fetch_all_dicts(cursor)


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
                date
            FROM GradeRecords
            WHERE studentId = ?
            ORDER BY semester, date, disciplineName;
            """,
            student_id,
        )

    return fetch_all_dicts(cursor)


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

    return (
        GradeBookRecord(
            grade_book_number=student.grade_book_number,
            discipline_name=discipline_name,
            grade=grade,
            semester=semester,
            grade_date=grade_date,
        ),
        [],
    )


def log_student_errors(student_id: Any, errors: Iterable[str]) -> None:
    logging.error("Студент id=%s пропущен: %s", student_id, "; ".join(errors))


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
        start_row = max(config.paths.template_start_row, ws.max_row + 1)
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
        cell = ws.cell(row=1, column=column_index, value=title)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def append_row(ws: Any, row_index: int, values: Sequence[Any], date_format: str) -> None:
    for column_index, value in enumerate(values, start=1):
        cell = ws.cell(row=row_index, column=column_index, value=value)
        if isinstance(value, date):
            cell.number_format = date_format
        cell.alignment = Alignment(vertical="top", wrap_text=True)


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
    save_workbook(wb, output_path)


def write_grade_books(
    grades: Sequence[GradeBookRecord],
    output_path: Path,
    config: AppConfig,
) -> None:
    wb, ws, row_index = create_workbook(
        GRADE_BOOK_HEADERS,
        "Зачётные книжки",
        config.paths.grade_book_template,
        config,
    )

    for grade in grades:
        append_row(
            ws,
            row_index,
            [
                grade.grade_book_number,
                grade.discipline_name,
                grade.grade,
                grade.semester,
                grade.grade_date,
            ],
            config.date_format,
        )
        row_index += 1

    autosize_columns(ws)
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

    processed_students = 0
    error_count = 0
    valid_students: List[StudentRecord] = []
    grade_records: List[GradeBookRecord] = []

    try:
        try:
            notify(progress_callback, "Получение списка студентов")
            raw_students = fetch_students(connection)
        except pyodbc.Error:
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
                notify(progress_callback, f"Проверка данных студентов: {processed_students}")
            student, errors = validate_student(row, config.validation)
            if errors or student is None:
                error_count += len(errors)
                log_student_errors(get_value(row, "studentId", "id"), errors)
                continue
            valid_students.append(student)

        notify(progress_callback, f"Корректных студентов: {len(valid_students)}")
        for student in valid_students:
            try:
                notify(
                    progress_callback,
                    f"Получение оценок: зачётка {student.grade_book_number}",
                )
                raw_grades = fetch_grades_for_student(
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
