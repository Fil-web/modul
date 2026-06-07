"""
Локальный веб-интерфейс для наблюдения за выгрузкой в ФИС ГИА и приема.

Запуск:
    python web_app.py --host 127.0.0.1 --port 8000
"""

from __future__ import annotations

import argparse
import configparser
import logging
import re
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from flask import Flask, jsonify, render_template, request, send_file

from academia_connection import database_config_to_public_dict, read_database_config, update_database_section
from export_fis import (
    ExportSummary,
    connect_to_database,
    describe_database_schema,
    find_table_with_columns,
    find_schema_candidates,
    load_config,
    rank_grade_tables,
    rank_student_person_tables,
    run_export,
)


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = BASE_DIR / "config.ini"
CONNECTION_MODES = {
    "local": {
        "label": "Локальный SQL Server",
        "description": "SQL Server запущен на этом компьютере или в Docker на порту 1433.",
        "server": "localhost,1433",
        "host": "localhost",
        "port": "1433",
        "instance": "",
    },
    "static": {
        "label": "Статический IP/порт",
        "description": "Подключение к серверу с постоянным адресом и TCP-портом.",
        "server": "",
        "host": "",
        "port": "1433",
        "instance": "",
    },
    "dhcp": {
        "label": "DHCP / имя компьютера",
        "description": "Подключение по имени компьютера или named instance, когда IP может меняться.",
        "server": "",
        "host": "",
        "port": "",
        "instance": "SQLEXPRESS",
    },
    "manual": {
        "label": "Строка сервера вручную",
        "description": "Точное значение поля SERVER для ODBC, например localhost\\SQLEXPRESS.",
        "server": "",
        "host": "",
        "port": "",
        "instance": "",
    },
    "connection_string": {
        "label": "Полная строка подключения",
        "description": "Используется готовая ODBC connection string.",
        "server": "",
        "host": "",
        "port": "",
        "instance": "",
    },
}

app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False
logging.getLogger("werkzeug").setLevel(logging.WARNING)


class JobState:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.running = False
        self.status = "idle"
        self.message = "Готово к запуску"
        self.started_at: Optional[str] = None
        self.finished_at: Optional[str] = None
        self.summary: Optional[ExportSummary] = None
        self.events: List[str] = []
        self.progress_percent = 0

    def reset(self) -> None:
        with self.lock:
            self.running = True
            self.status = "running"
            self.message = "Запуск выгрузки"
            self.started_at = now_text()
            self.finished_at = None
            self.summary = None
            self.progress_percent = 1
            self.events = [f"{self.started_at} | Запуск выгрузки"]

    def add_event(self, message: str) -> None:
        with self.lock:
            self.message = message
            self.progress_percent = max(self.progress_percent, estimate_progress(message))
            self.events.append(f"{now_text()} | {message}")
            self.events = self.events[-80:]

    def finish(self, summary: ExportSummary) -> None:
        with self.lock:
            self.running = False
            self.status = "success" if summary.success else "error"
            self.message = summary.message
            self.finished_at = now_text()
            self.summary = summary
            self.progress_percent = 100
            self.events.append(f"{self.finished_at} | {summary.message}")
            self.events = self.events[-80:]

    def snapshot(self) -> Dict[str, Any]:
        with self.lock:
            summary = summary_to_dict(self.summary)
            return {
                "running": self.running,
                "status": self.status,
                "message": self.message,
                "started_at": self.started_at,
                "finished_at": self.finished_at,
                "events": list(self.events),
                "summary": summary,
                "progress_percent": self.progress_percent,
            }


job_state = JobState()


def now_text() -> str:
    return datetime.now().strftime("%H:%M:%S")


def estimate_progress(message: str) -> int:
    if "Загрузка конфигурации" in message:
        return 3
    if "Подключение к базе данных" in message:
        return 7
    if "Получение списка студентов" in message:
        return 10

    student_match = re.search(r"Проверка данных студентов:\s*(\d+)(?:/(\d+))?", message)
    if student_match:
        current = int(student_match.group(1))
        total = int(student_match.group(2) or 0)
        if total:
            return min(45, 10 + round(current / total * 35))
        return min(44, 10 + current // 450)

    if "Корректных студентов" in message:
        return 45

    grade_match = re.search(r"Получение оценок:\s*(\d+)/(\d+)", message)
    if grade_match:
        current = int(grade_match.group(1))
        total = int(grade_match.group(2))
        if total:
            return min(88, 45 + round(current / total * 43))

    if "Получение оценок" in message:
        return 48
    if "Запись файла студенческих билетов" in message:
        return 90
    if "Запись файла зачётных книжек" in message:
        return 96
    if "Выгрузка завершена" in message:
        return 100
    return 1


def safe_path(path: Optional[Path]) -> Optional[str]:
    if not path:
        return None
    try:
        return str(path.resolve().relative_to(BASE_DIR))
    except ValueError:
        return str(path.resolve())


def summary_to_dict(summary: Optional[ExportSummary]) -> Optional[Dict[str, Any]]:
    if summary is None:
        return None
    return {
        "success": summary.success,
        "message": summary.message,
        "processed_students": summary.processed_students,
        "exported_students": summary.exported_students,
        "grade_rows": summary.grade_rows,
        "errors": summary.errors,
        "errors_log": safe_path(summary.errors_log),
        "student_cards_path": safe_path(summary.student_cards_path),
        "grade_books_path": safe_path(summary.grade_books_path),
        "database_dump_path": safe_path(summary.database_dump_path),
        "database_dump_tables": summary.database_dump_tables,
        "database_dump_rows": summary.database_dump_rows,
    }


def config_snapshot(config_path: Path = DEFAULT_CONFIG_PATH) -> Dict[str, Any]:
    config = load_config(str(config_path))
    database_settings = database_config_to_public_dict(config.database)
    connection_profile = read_connection_profile(config_path)
    return {
        "config_path": str(config_path),
        "server": config.database.server,
        "database": config.database.database,
        "driver": config.database.driver,
        "trusted_connection": config.database.trusted_connection,
        "database_settings": database_settings,
        "connection_profile": connection_profile,
        "connection_modes": CONNECTION_MODES,
        "output_dir": str(config.paths.output_dir),
        "errors_log": str(config.paths.errors_log),
        "student_card_template": str(config.paths.student_card_template or ""),
        "grade_book_template": str(config.paths.grade_book_template or ""),
        "use_stored_procedure": config.use_stored_procedure,
        "export_mode": config.export_mode,
        "database_dump_enabled": config.database_dump.enabled,
        "database_dump_output_file": config.database_dump.output_file,
        "database_dump_include_tables": config.database_dump.include_tables,
        "database_dump_exclude_tables": config.database_dump.exclude_tables,
        "database_dump_row_limit": config.database_dump.row_limit,
        "use_templates": config.paths.use_templates,
        "required_date_fields": config.validation.required_date_fields,
    }


def read_connection_profile(config_path: Path) -> Dict[str, str]:
    parser = configparser.ConfigParser()
    parser.read(config_path, encoding="utf-8")
    profile = parser["connection_profile"] if parser.has_section("connection_profile") else {}
    mode = str(profile.get("mode", "")).strip()
    if mode not in CONNECTION_MODES:
        mode = infer_connection_mode(parser)

    preset = CONNECTION_MODES[mode]
    return {
        "mode": mode,
        "host": str(profile.get("host", preset.get("host", ""))).strip(),
        "port": str(profile.get("port", preset.get("port", ""))).strip(),
        "instance": str(profile.get("instance", preset.get("instance", ""))).strip(),
        "server": str(profile.get("server", parser.get("database", "server", fallback=""))).strip(),
    }


def infer_connection_mode(parser: configparser.ConfigParser) -> str:
    if parser.get("database", "connection_string", fallback="").strip():
        return "connection_string"

    server = parser.get("database", "server", fallback="").strip().lower()
    if server in {"localhost,1433", "127.0.0.1,1433"}:
        return "local"
    if "\\" in server:
        return "dhcp"
    if "," in server:
        return "static"
    return "manual"


def build_server_value(values: Dict[str, Any]) -> str:
    mode = str(values.get("connection_mode", "manual")).strip() or "manual"
    if mode not in CONNECTION_MODES:
        raise ValueError("Неизвестный режим подключения.")

    host = str(values.get("host", "")).strip()
    port = str(values.get("port", "")).strip()
    instance = str(values.get("instance", "")).strip().lstrip("\\")
    manual_server = str(values.get("server", "")).strip()

    if mode == "local":
        return "localhost,1433"
    if mode == "static":
        if not host:
            raise ValueError("Для статического подключения укажите IP или DNS-имя сервера.")
        if not port:
            port = "1433"
        if not port.isdigit():
            raise ValueError("Порт SQL Server должен быть числом.")
        return f"{host},{port}"
    if mode == "dhcp":
        if not host:
            raise ValueError("Для DHCP/имени компьютера укажите имя компьютера или DNS-адрес.")
        if instance:
            return f"{host}\\{instance}"
        if port:
            if not port.isdigit():
                raise ValueError("Порт SQL Server должен быть числом.")
            return f"{host},{port}"
        return host
    if mode == "manual":
        if not manual_server:
            raise ValueError("Укажите строку сервера SQL Server.")
        return manual_server

    return manual_server


def update_connection_profile_section(
    parser: configparser.ConfigParser,
    values: Dict[str, Any],
    server: str,
) -> None:
    if not parser.has_section("connection_profile"):
        parser.add_section("connection_profile")

    mode = str(values.get("connection_mode", "manual")).strip() or "manual"
    profile = parser["connection_profile"]
    profile["mode"] = mode
    profile["host"] = str(values.get("host", "")).strip()
    profile["port"] = str(values.get("port", "")).strip()
    profile["instance"] = str(values.get("instance", "")).strip().lstrip("\\")
    profile["server"] = server


def build_db_check(config: Any) -> Dict[str, Any]:
    try:
        connection = connect_to_database(config)
        try:
            cursor = connection.cursor()
            cursor.execute("SELECT DB_NAME()")
            database_name = cursor.fetchone()[0]
            schema = describe_database_schema(connection)
            tables_count = len(schema)
            candidates = find_schema_candidates(schema)
            student_source = find_table_with_columns(
                connection,
                (
                    "FIO",
                    "NewFIO",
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
            person_candidates = (
                rank_student_person_tables(schema, student_source)[:12]
                if student_source
                else []
            )
            grade_candidates = rank_grade_tables(schema)[:12]
            return {
                "ok": True,
                "message": f"Подключение успешно: {database_name}, таблиц к выгрузке: {tables_count}",
                "database": database_name,
                "tables_count": tables_count,
                "candidates": candidates,
                "student_source": student_source["full_name"] if student_source else "",
                "person_candidates": [
                    {
                        "full_name": table["full_name"],
                        "score": table["score"],
                        "columns": [column["name"] for column in table["columns"]],
                    }
                    for table in person_candidates
                ],
                "grade_candidates": [
                    {
                        "full_name": table["full_name"],
                        "score": table["score"],
                        "columns": [column["name"] for column in table["columns"]],
                    }
                    for table in grade_candidates
                ],
                "tables": [
                    {
                        "full_name": table["full_name"],
                        "columns": [column["name"] for column in table["columns"]],
                    }
                    for table in schema[:80]
                ],
            }
        finally:
            connection.close()
    except Exception as exc:
        return {"ok": False, "message": f"Ошибка подключения: {exc}"}


def run_job(config_path: Path) -> None:
    def progress(message: str) -> None:
        job_state.add_event(message)

    try:
        summary = run_export(str(config_path), progress_callback=progress)
    except Exception as exc:
        summary = ExportSummary(
            success=False,
            message=f"Системная ошибка веб-запуска: {exc}",
            errors=1,
        )
    job_state.finish(summary)


@app.get("/")
def index() -> str:
    static_version = int(
        max(
            (BASE_DIR / "static" / "app.js").stat().st_mtime,
            (BASE_DIR / "static" / "styles.css").stat().st_mtime,
        )
    )
    return render_template("index.html", static_version=static_version)


@app.get("/api/config")
def api_config() -> Any:
    config_path = Path(request.args.get("config", DEFAULT_CONFIG_PATH)).resolve()
    try:
        config = load_config(str(config_path))
        snapshot = config_snapshot(config_path)
        db_check = build_db_check(config)
        return jsonify({"ok": True, "config": snapshot, "db_check": db_check})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.get("/api/connection-modes")
def api_connection_modes() -> Any:
    return jsonify({"ok": True, "modes": CONNECTION_MODES})


@app.post("/api/database-settings")
def api_database_settings() -> Any:
    payload = request.get_json(silent=True) or {}
    config_path = Path(payload.get("config", DEFAULT_CONFIG_PATH)).resolve()

    if config_path != DEFAULT_CONFIG_PATH.resolve():
        return jsonify({"ok": False, "error": "Можно менять только основной config.ini проекта."}), 403

    parser = configparser.ConfigParser()
    parser.read(config_path, encoding="utf-8")

    current_password = parser.get("database", "password", fallback="")
    values = dict(payload)
    if values.get("keep_password") and not values.get("password"):
        values["password"] = current_password

    try:
        connection_string = str(values.get("connection_string", "")).strip()
        mode = str(values.get("connection_mode", "manual")).strip() or "manual"
        server = "" if mode == "connection_string" and connection_string else build_server_value(values)
        values["server"] = server
        update_database_section(parser, values)
        update_connection_profile_section(parser, values, server)
    except ValueError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400

    config = load_config(str(config_path))
    config.database = read_database_config(parser["database"])
    db_check = build_db_check(config)
    if not db_check["ok"]:
        return jsonify(
            {
                "ok": False,
                "error": db_check["message"],
                "config": config_snapshot(config_path),
                "db_check": db_check,
            }
        ), 400

    config_path.parent.mkdir(parents=True, exist_ok=True)
    with config_path.open("w", encoding="utf-8") as config_file:
        parser.write(config_file)

    return jsonify(
        {
            "ok": True,
            "message": "Настройки подключения сохранены.",
            "config": config_snapshot(config_path),
            "db_check": build_db_check(config),
        }
    )


@app.post("/api/start")
def api_start() -> Any:
    payload = request.get_json(silent=True) or {}
    config_path = Path(payload.get("config", DEFAULT_CONFIG_PATH))
    config_path = config_path.resolve()

    with job_state.lock:
        if job_state.running:
            return jsonify({"ok": False, "error": "Выгрузка уже выполняется"}), 409

    job_state.reset()
    thread = threading.Thread(target=run_job, args=(config_path,), daemon=True)
    thread.start()
    return jsonify({"ok": True, "message": "Выгрузка запущена"})


@app.get("/api/status")
def api_status() -> Any:
    return jsonify(job_state.snapshot())


@app.get("/api/log")
def api_log() -> Any:
    try:
        config = load_config(str(DEFAULT_CONFIG_PATH))
        log_path = config.paths.errors_log
    except Exception:
        log_path = BASE_DIR / "errors.log"

    if not log_path.exists():
        return jsonify({"ok": True, "exists": False, "lines": []})

    lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()[-80:]
    return jsonify({"ok": True, "exists": True, "lines": lines})


@app.post("/api/log/clear")
def api_log_clear() -> Any:
    with job_state.lock:
        if job_state.running:
            return jsonify({"ok": False, "error": "Нельзя очистить лог во время выгрузки"}), 409

    try:
        config = load_config(str(DEFAULT_CONFIG_PATH))
        log_path = config.paths.errors_log
    except Exception:
        log_path = BASE_DIR / "errors.log"

    log_path.parent.mkdir(parents=True, exist_ok=True)
    log_path.write_text("", encoding="utf-8")

    with job_state.lock:
        job_state.events = []
        if job_state.status == "error":
            job_state.status = "idle"
            job_state.message = "Лог очищен"
            job_state.summary = None

    return jsonify({"ok": True, "message": "Лог очищен"})


@app.get("/download")
def download() -> Any:
    raw_path = request.args.get("path", "")
    if not raw_path:
        return "Не указан путь к файлу", 400

    file_path = (BASE_DIR / raw_path).resolve()
    try:
        file_path.relative_to(BASE_DIR)
    except ValueError:
        return "Скачивание разрешено только из папки проекта", 403

    if not file_path.exists() or not file_path.is_file():
        return "Файл не найден", 404

    return send_file(file_path, as_attachment=True)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Локальный веб-интерфейс выгрузки ФИС.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--debug", action="store_true")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    app.run(host=args.host, port=args.port, debug=args.debug)
