"""Punto de entrada: ejecución manual o programada del pipeline completo."""
from __future__ import annotations

import argparse
import logging
import sys
from datetime import datetime

import schedule
import time

from config import AppConfig, load_config
from email_sender import send_report
from processor import process_sales
from report_generator import generate_reports

# ── Logger ────────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("output/bot.log", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# ── Pipeline principal ────────────────────────────────────────────────────────

def run_pipeline(cfg: AppConfig) -> bool:
    """
    Ejecuta el pipeline completo:
      1. Procesar Excel de ventas
      2. Generar reporte Excel + PDF
      3. Enviar por correo
    Retorna True si todo fue exitoso.
    """
    log.info("=" * 60)
    log.info("Iniciando pipeline de reportes")
    log.info("Archivo de entrada: %s", cfg.input_file)

    # ── Paso 1: procesar datos ────────────────────────────────────────────────
    log.info("[1/3] Procesando datos de ventas...")
    result = process_sales(cfg.input_file)

    if not result.ok:
        log.error("Error en procesamiento: %s", result.error)
        return False

    s = result.summary
    log.info(
        "  Total: $%s | Transacciones: %d | Top vendedor: %s",
        f"{s.grand_total:,.0f}",
        s.total_transactions,
        s.top_seller,
    )
    if s.growth_pct is not None:
        sign = "+" if s.growth_pct >= 0 else ""
        log.info("  Crecimiento vs mes anterior: %s%.1f%%", sign, s.growth_pct)

    # ── Paso 2: generar reportes ──────────────────────────────────────────────
    log.info("[2/3] Generando reportes (Excel + PDF)...")
    files = generate_reports(
        summary=result.summary,
        output_dir=cfg.output_dir,
        title=cfg.report.title,
        company=cfg.report.company_name,
    )
    log.info("  Excel: %s (%d KB)", files.excel_path, files.excel_path.stat().st_size // 1024)
    log.info("  PDF  : %s (%d KB)", files.pdf_path, files.pdf_path.stat().st_size // 1024)

    # ── Paso 3: enviar correo ─────────────────────────────────────────────────
    log.info("[3/3] Enviando correo a: %s", ", ".join(cfg.email.recipients))
    send_result = send_report(
        config=cfg.email,
        summary=result.summary,
        attachments=[files.excel_path, files.pdf_path],
        title=cfg.report.title,
        company=cfg.report.company_name,
    )

    if not send_result.ok:
        log.error("Error al enviar correo: %s", send_result.error)
        log.info(
            "Los reportes fueron generados correctamente en: %s",
            cfg.output_dir,
        )
        return False

    log.info(
        "Correo enviado exitosamente a %d destinatario(s)",
        len(send_result.recipients_reached),
    )
    log.info("Pipeline completado exitosamente")
    return True


# ── Modo programado ───────────────────────────────────────────────────────────

def _schedule_job(cfg: AppConfig) -> None:
    """Registra el job en schedule y bloquea el hilo principal."""

    def job() -> None:
        log.info("Ejecutando job programado (%s)", datetime.now().strftime("%Y-%m-%d %H:%M"))
        run_pipeline(cfg)

    if cfg.schedule_mode == "weekly":
        schedule.every().monday.at(cfg.schedule_time).do(job)
        log.info(
            "Bot programado: cada lunes a las %s", cfg.schedule_time
        )
    else:
        schedule.every().day.at(cfg.schedule_time).do(job)
        log.info(
            "Bot programado: diariamente a las %s", cfg.schedule_time
        )

    log.info("Esperando próxima ejecución... (Ctrl+C para detener)")
    while True:
        schedule.run_pending()
        time.sleep(30)


# ── CLI ───────────────────────────────────────────────────────────────────────

def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Bot de reportes automáticos de ventas",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Ejemplos:
  python main.py                  # ejecuta el pipeline ahora
  python main.py --schedule       # inicia en modo programado (lee .env)
  python main.py --dry-run        # procesa y genera archivos sin enviar correo
        """,
    )
    parser.add_argument(
        "--schedule",
        action="store_true",
        help="Modo programado: espera y ejecuta según SCHEDULE_MODE y SCHEDULE_TIME",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Procesa y genera archivos pero NO envía el correo",
    )
    return parser.parse_args()


def main() -> None:
    args = _parse_args()

    try:
        cfg = load_config()
    except EnvironmentError as exc:
        log.error("Configuracion invalida: %s", exc)
        log.error("Copia .env.example a .env y completa las variables requeridas.")
        sys.exit(1)

    if args.dry_run:
        log.info("Modo dry-run: se omitira el envio de correo")
        result = process_sales(cfg.input_file)
        if not result.ok:
            log.error(result.error)
            sys.exit(1)
        files = generate_reports(
            summary=result.summary,
            output_dir=cfg.output_dir,
            title=cfg.report.title,
            company=cfg.report.company_name,
        )
        log.info("Dry-run completado. Archivos generados:")
        log.info("  %s", files.excel_path)
        log.info("  %s", files.pdf_path)
        return

    if args.schedule:
        _schedule_job(cfg)
    else:
        success = run_pipeline(cfg)
        sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
