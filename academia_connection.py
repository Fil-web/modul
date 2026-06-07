"""Connection helpers for Academia SQL Server databases."""

from __future__ import annotations

import configparser
from dataclasses import dataclass
from typing import Any, Mapping

import pyodbc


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


def str_to_bool(value: Any, default: bool = False) -> bool:
    if value is None:
        return default
    normalized = str(value).strip().lower()
    if not normalized:
        return default
    return normalized in {"1", "yes", "true", "on", "да"}


def read_database_config(section: Mapping[str, Any]) -> DatabaseConfig:
    return DatabaseConfig(
        driver=str(section.get("driver", "ODBC Driver 18 for SQL Server")),
        server=str(section.get("server", "")),
        database=str(section.get("database", "")),
        trusted_connection=str_to_bool(section.get("trusted_connection", "yes"), True),
        username=str(section.get("username", "")),
        password=str(section.get("password", "")),
        encrypt=str(section.get("encrypt", "yes")),
        trust_server_certificate=str(section.get("trust_server_certificate", "yes")),
        connection_string=str(section.get("connection_string", "")),
        timeout=int(section.get("timeout", 30) or 30),
    )


def build_connection_string(db: DatabaseConfig) -> str:
    """Build an ODBC connection string, unless a full custom string is provided."""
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


def connect_database(db: DatabaseConfig) -> pyodbc.Connection:
    return pyodbc.connect(build_connection_string(db), timeout=db.timeout)


def database_config_to_public_dict(db: DatabaseConfig) -> dict[str, Any]:
    return {
        "driver": db.driver,
        "server": db.server,
        "database": db.database,
        "trusted_connection": db.trusted_connection,
        "username": db.username,
        "password_set": bool(db.password),
        "encrypt": db.encrypt,
        "trust_server_certificate": db.trust_server_certificate,
        "connection_string_set": bool(db.connection_string.strip()),
        "timeout": db.timeout,
    }


def update_database_section(
    parser: configparser.ConfigParser,
    values: Mapping[str, Any],
) -> None:
    if not parser.has_section("database"):
        parser.add_section("database")

    section = parser["database"]
    fields = {
        "connection_string": str(values.get("connection_string", "")).strip(),
        "driver": str(values.get("driver", "ODBC Driver 18 for SQL Server")).strip(),
        "server": str(values.get("server", "")).strip(),
        "database": str(values.get("database", "Academia")).strip(),
        "trusted_connection": "yes" if str_to_bool(values.get("trusted_connection"), True) else "no",
        "username": str(values.get("username", "")).strip(),
        "password": str(values.get("password", "")),
        "encrypt": str(values.get("encrypt", "no")).strip() or "no",
        "trust_server_certificate": str(values.get("trust_server_certificate", "yes")).strip() or "yes",
        "timeout": str(int(values.get("timeout", 30) or 30)),
    }
    for key, value in fields.items():
        section[key] = value
