"""Capa de infraestructura: envío de reportes por correo vía SMTP."""
from __future__ import annotations

import smtplib
from dataclasses import dataclass
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

from config import EmailConfig
from processor import SalesSummary


# ── Resultado ─────────────────────────────────────────────────────────────────

@dataclass
class SendResult:
    ok: bool
    recipients_reached: list[str]
    error: str | None = None


# ── Plantilla HTML ────────────────────────────────────────────────────────────

def _build_html(summary: SalesSummary, title: str, company: str) -> str:
    growth_color = "#1E8449" if (summary.growth_pct or 0) >= 0 else "#C0392B"
    growth_str = (
        f"{'+' if (summary.growth_pct or 0) >= 0 else ''}{summary.growth_pct:.1f}%"
        if summary.growth_pct is not None else "N/A"
    )

    seller_rows = "".join(
        f"<tr style='background:{'#EBF5FB' if i % 2 == 0 else '#fff'}'>"
        f"<td style='padding:6px 10px'>{r.Vendedor}</td>"
        f"<td style='padding:6px 10px;text-align:right'>${r.Total:,.0f}</td>"
        f"<td style='padding:6px 10px;text-align:center'>{int(r.Cantidad)}</td>"
        f"<td style='padding:6px 10px;text-align:right'>${r.Promedio:,.0f}</td>"
        f"</tr>"
        for i, r in enumerate(summary.by_seller.itertuples())
    )

    product_rows = "".join(
        f"<tr style='background:{'#EBF5FB' if i % 2 == 0 else '#fff'}'>"
        f"<td style='padding:6px 10px'>{r.Producto}</td>"
        f"<td style='padding:6px 10px;text-align:right'>${r.Total:,.0f}</td>"
        f"<td style='padding:6px 10px;text-align:center'>{int(r.Cantidad)}</td>"
        f"</tr>"
        for i, r in enumerate(summary.by_product.head(5).itertuples())
    )

    return f"""
<!DOCTYPE html>
<html lang="es">
<head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f6f8;font-family:Arial,sans-serif">

  <table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f6f8;padding:20px 0">
  <tr><td align="center">
  <table width="620" cellpadding="0" cellspacing="0" style="background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.1)">

    <!-- Header -->
    <tr><td style="background:#1F4E79;padding:24px 32px;text-align:center">
      <p style="margin:0;color:#fff;font-size:22px;font-weight:bold">{company}</p>
      <p style="margin:6px 0 0;color:#AED6F1;font-size:13px">{title}</p>
    </td></tr>

    <!-- KPIs -->
    <tr><td style="padding:24px 32px">
      <p style="margin:0 0 16px;font-size:16px;font-weight:bold;color:#1F4E79">Indicadores Clave</p>
      <table width="100%" cellspacing="8">
        <tr>
          <td style="background:#D5F5E3;border-radius:6px;padding:12px;text-align:center;width:30%">
            <p style="margin:0;font-size:11px;color:#555">Total Ventas</p>
            <p style="margin:4px 0 0;font-size:18px;font-weight:bold;color:#1E8449">${summary.grand_total:,.0f}</p>
          </td>
          <td style="background:#EBF5FB;border-radius:6px;padding:12px;text-align:center;width:20%">
            <p style="margin:0;font-size:11px;color:#555">Transacciones</p>
            <p style="margin:4px 0 0;font-size:18px;font-weight:bold;color:#1F4E79">{summary.total_transactions}</p>
          </td>
          <td style="background:#EBF5FB;border-radius:6px;padding:12px;text-align:center;width:25%">
            <p style="margin:0;font-size:11px;color:#555">Ticket Promedio</p>
            <p style="margin:4px 0 0;font-size:18px;font-weight:bold;color:#1F4E79">${summary.avg_ticket:,.0f}</p>
          </td>
          <td style="background:#{'D5F5E3' if (summary.growth_pct or 0) >= 0 else 'FADBD8'};border-radius:6px;padding:12px;text-align:center;width:25%">
            <p style="margin:0;font-size:11px;color:#555">Crecimiento</p>
            <p style="margin:4px 0 0;font-size:18px;font-weight:bold;color:{growth_color}">{growth_str}</p>
          </td>
        </tr>
      </table>
    </td></tr>

    <!-- Vendedores -->
    <tr><td style="padding:0 32px 24px">
      <p style="margin:0 0 10px;font-size:15px;font-weight:bold;color:#1F4E79">Rendimiento por Vendedor</p>
      <table width="100%" cellspacing="0" style="border-collapse:collapse;font-size:13px">
        <tr style="background:#2E75B6">
          <th style="padding:8px 10px;color:#fff;text-align:left">Vendedor</th>
          <th style="padding:8px 10px;color:#fff;text-align:right">Total ($)</th>
          <th style="padding:8px 10px;color:#fff;text-align:center">Unidades</th>
          <th style="padding:8px 10px;color:#fff;text-align:right">Promedio ($)</th>
        </tr>
        {seller_rows}
      </table>
    </td></tr>

    <!-- Top productos -->
    <tr><td style="padding:0 32px 24px">
      <p style="margin:0 0 10px;font-size:15px;font-weight:bold;color:#1F4E79">Top 5 Productos</p>
      <table width="100%" cellspacing="0" style="border-collapse:collapse;font-size:13px">
        <tr style="background:#2E75B6">
          <th style="padding:8px 10px;color:#fff;text-align:left">Producto</th>
          <th style="padding:8px 10px;color:#fff;text-align:right">Total ($)</th>
          <th style="padding:8px 10px;color:#fff;text-align:center">Unidades</th>
        </tr>
        {product_rows}
      </table>
    </td></tr>

    <!-- Highlights -->
    <tr><td style="padding:0 32px 24px">
      <table width="100%" cellspacing="8">
        <tr>
          <td style="background:#FEF9E7;border-left:4px solid #F39C12;padding:10px 14px;border-radius:4px">
            <p style="margin:0;font-size:11px;color:#777">Vendedor del periodo</p>
            <p style="margin:4px 0 0;font-size:14px;font-weight:bold;color:#E67E22">{summary.top_seller}</p>
          </td>
          <td style="background:#FEF9E7;border-left:4px solid #F39C12;padding:10px 14px;border-radius:4px">
            <p style="margin:0;font-size:11px;color:#777">Producto estrella</p>
            <p style="margin:4px 0 0;font-size:14px;font-weight:bold;color:#E67E22">{summary.top_product}</p>
          </td>
        </tr>
      </table>
    </td></tr>

    <!-- Footer -->
    <tr><td style="background:#f4f6f8;padding:16px 32px;text-align:center;border-top:1px solid #ddd">
      <p style="margin:0;font-size:11px;color:#999">
        Reporte generado automaticamente &bull; Archivos adjuntos: Excel + PDF<br>
        Este correo fue enviado por el sistema de reportes automaticos de {company}
      </p>
    </td></tr>

  </table>
  </td></tr>
  </table>

</body>
</html>
"""


# ── Adjuntos ──────────────────────────────────────────────────────────────────

def _attach_file(msg: MIMEMultipart, path: Path) -> None:
    with open(path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{path.name}"')
    msg.attach(part)


# ── API pública ───────────────────────────────────────────────────────────────

def send_report(
    config: EmailConfig,
    summary: SalesSummary,
    attachments: list[Path],
    title: str,
    company: str,
) -> SendResult:
    """
    Envía el reporte por correo con adjuntos y cuerpo HTML.
    Retorna SendResult con ok=True si al menos un destinatario recibió el correo.
    """
    subject = f"{title} | {company}"

    msg = MIMEMultipart("mixed")
    msg["From"] = config.sender
    msg["To"] = ", ".join(config.recipients)
    msg["Subject"] = subject

    html_body = _build_html(summary, title, company)
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    for path in attachments:
        if path.exists():
            _attach_file(msg, path)

    try:
        with smtplib.SMTP(config.host, config.port, timeout=30) as smtp:
            smtp.ehlo()
            smtp.starttls()
            smtp.login(config.sender, config.password)
            smtp.sendmail(
                config.sender,
                config.recipients,
                msg.as_bytes(),
            )
        return SendResult(ok=True, recipients_reached=config.recipients)

    except smtplib.SMTPAuthenticationError:
        return SendResult(
            ok=False,
            recipients_reached=[],
            error="Autenticacion SMTP fallida. Verifica EMAIL_SENDER y EMAIL_PASSWORD.",
        )
    except smtplib.SMTPException as exc:
        return SendResult(ok=False, recipients_reached=[], error=f"Error SMTP: {exc}")
    except OSError as exc:
        return SendResult(ok=False, recipients_reached=[], error=f"Error de red: {exc}")
