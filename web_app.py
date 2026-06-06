"""
Локальный веб-интерфейс для наблюдения за выгрузкой в ФИС ГИА и приема.

Запуск:
    python web_app.py --host 127.0.0.1 --port 8000
"""

from __future__ import annotations

import argparse
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from flask import Flask, jsonify, render_template, request, send_file

from export_fis import ExportSummary, load_config, run_export


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = BASE_DIR / "config.ini"

app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False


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

    def reset(self) -> None:
        with self.lock:
            self.running = True
            self.status = "running"
            self.message = "Запуск выгрузки"
            self.started_at = now_text()
            self.finished_at = None
            self.summary = None
            self.events = [f"{self.started_at} | Запуск выгрузки"]

    def add_event(self, message: str) -> None:
        with self.lock:
            self.message = message
            self.events.append(f"{now_text()} | {message}")
            self.events = self.events[-80:]

    def finish(self, summary: ExportSummary) -> None:
        with self.lock:
            self.running = False
            self.status = "success" if summary.success else "error"
            self.message = summary.message
            self.finished_at = now_text()
            self.summary = summary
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
            }


job_state = JobState()


def now_text() -> str:
    return datetime.now().strftime("%H:%M:%S")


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
    }


def config_snapshot(config_path: Path = DEFAULT_CONFIG_PATH) -> Dict[str, Any]:
    config = load_config(str(config_path))
    return {
        "config_path": str(config_path),
        "server": config.database.server,
        "database": config.database.database,
        "driver": config.database.driver,
        "trusted_connection": config.database.trusted_connection,
        "output_dir": str(config.paths.output_dir),
        "errors_log": str(config.paths.errors_log),
        "use_stored_procedure": config.use_stored_procedure,
        "use_templates": config.paths.use_templates,
        "required_date_fields": config.validation.required_date_fields,
    }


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
    return render_template("index.html")


@app.get("/api/config")
def api_config() -> Any:
    config_path = Path(request.args.get("config", DEFAULT_CONFIG_PATH)).resolve()
    try:
        return jsonify({"ok": True, "config": config_snapshot(config_path)})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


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
