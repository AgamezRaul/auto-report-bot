"""Carga y valida toda la configuración desde variables de entorno."""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()


@dataclass(frozen=True)
class EmailConfig:
    host: str
    port: int
    sender: str
    password: str
    recipients: list[str]


@dataclass(frozen=True)
class ReportConfig:
    title: str
    company_name: str


@dataclass(frozen=True)
class AppConfig:
    input_file: Path
    output_dir: Path
    email: EmailConfig
    report: ReportConfig
    schedule_mode: str
    schedule_time: str


def _require(key: str) -> str:
    value = os.getenv(key)
    if not value:
        raise EnvironmentError(f"Variable de entorno requerida no encontrada: {key}")
    return value


def load_config() -> AppConfig:
    """Construye AppConfig validando todas las variables requeridas."""
    recipients_raw = _require("EMAIL_RECIPIENTS")
    recipients = [r.strip() for r in recipients_raw.split(",") if r.strip()]

    output_dir = Path(os.getenv("OUTPUT_DIR", "output"))
    output_dir.mkdir(parents=True, exist_ok=True)

    return AppConfig(
        input_file=Path(os.getenv("INPUT_FILE", "data/sample_data.xlsx")),
        output_dir=output_dir,
        email=EmailConfig(
            host=os.getenv("SMTP_HOST", "smtp.gmail.com"),
            port=int(os.getenv("SMTP_PORT", "587")),
            sender=_require("EMAIL_SENDER"),
            password=_require("EMAIL_PASSWORD"),
            recipients=recipients,
        ),
        report=ReportConfig(
            title=os.getenv("REPORT_TITLE", "Reporte de Ventas"),
            company_name=os.getenv("COMPANY_NAME", "Mi Empresa"),
        ),
        schedule_mode=os.getenv("SCHEDULE_MODE", "daily"),
        schedule_time=os.getenv("SCHEDULE_TIME", "08:00"),
    )
