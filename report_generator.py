"""Capa de presentación: genera reporte Excel formateado y PDF con KPIs."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path

import pandas as pd
from fpdf import FPDF
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    GradientFill,
    PatternFill,
    Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

from processor import SalesSummary


# ── Paleta de colores ─────────────────────────────────────────────────────────

_BLUE_DARK   = "1F4E79"
_BLUE_MID    = "2E75B6"
_BLUE_LIGHT  = "D6E4F0"
_GREEN       = "1E8449"
_GREEN_LIGHT = "D5F5E3"
_RED_LIGHT   = "FADBD8"
_GRAY_LIGHT  = "F2F2F2"
_WHITE       = "FFFFFF"
_ORANGE      = "E67E22"


# ── Helpers de estilo ─────────────────────────────────────────────────────────

def _header_fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


def _thin_border() -> Border:
    thin = Side(style="thin", color="BFBFBF")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def _header_font(white: bool = True) -> Font:
    return Font(bold=True, color=_WHITE if white else _BLUE_DARK, size=11)


def _set_col_width(ws, col: int, width: float) -> None:
    ws.column_dimensions[get_column_letter(col)].width = width


# ── Hoja 1: KPIs ─────────────────────────────────────────────────────────────

def _write_kpi_sheet(wb: Workbook, summary: SalesSummary, title: str, company: str) -> None:
    ws = wb.create_sheet("Resumen KPIs")

    # Título principal
    ws.merge_cells("A1:F1")
    ws["A1"] = company
    ws["A1"].font = Font(bold=True, size=16, color=_WHITE)
    ws["A1"].fill = _header_fill(_BLUE_DARK)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:F2")
    ws["A2"] = f"{title}  |  Generado: {date.today():%d/%m/%Y}"
    ws["A2"].font = Font(italic=True, size=11, color=_BLUE_DARK)
    ws["A2"].alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 22

    # KPI cards (fila 4)
    def _kpi_card(col: int, label: str, value: str, positive: bool | None = None) -> None:
        label_cell = ws.cell(row=4, column=col, value=label)
        label_cell.font = Font(bold=True, size=10, color=_WHITE)
        label_cell.fill = _header_fill(_BLUE_MID)
        label_cell.alignment = Alignment(horizontal="center")

        color = _GREEN_LIGHT if positive else (_RED_LIGHT if positive is False else _GRAY_LIGHT)
        value_cell = ws.cell(row=5, column=col, value=value)
        value_cell.font = Font(bold=True, size=13, color=_BLUE_DARK)
        value_cell.fill = _header_fill(color)
        value_cell.alignment = Alignment(horizontal="center")

        for r in (4, 5):
            ws.cell(row=r, column=col).border = _thin_border()

        ws.row_dimensions[4].height = 22
        ws.row_dimensions[5].height = 30

    grand = f"${summary.grand_total:,.0f}"
    ticket = f"${summary.avg_ticket:,.0f}"
    growth_str = (
        f"{'+' if (summary.growth_pct or 0) >= 0 else ''}{summary.growth_pct:.1f}%"
        if summary.growth_pct is not None else "N/A"
    )
    growth_positive = (summary.growth_pct or 0) >= 0 if summary.growth_pct is not None else None

    _kpi_card(1, "Total Ventas",       grand,                           True)
    _kpi_card(2, "Transacciones",      str(summary.total_transactions), True)
    _kpi_card(3, "Ticket Promedio",    ticket,                          True)
    _kpi_card(4, "Top Vendedor",       summary.top_seller,              None)
    _kpi_card(5, "Producto Estrella",  summary.top_product,             None)
    _kpi_card(6, "Crecimiento",        growth_str,                      growth_positive)

    for col in range(1, 7):
        _set_col_width(ws, col, 20)

    # Tabla por vendedor (fila 8)
    ws["A7"] = "Ventas por Vendedor"
    ws["A7"].font = Font(bold=True, size=12, color=_BLUE_DARK)

    headers = ["Vendedor", "Total ($)", "Unidades", "Promedio ($)"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=8, column=c, value=h)
        cell.font = _header_font()
        cell.fill = _header_fill(_BLUE_MID)
        cell.alignment = Alignment(horizontal="center")
        cell.border = _thin_border()

    for r_idx, row in enumerate(summary.by_seller.itertuples(), 9):
        fill = _header_fill(_BLUE_LIGHT if r_idx % 2 == 0 else _WHITE)
        data = [row.Vendedor, row.Total, row.Cantidad, round(row.Promedio or 0, 0)]
        for c, val in enumerate(data, 1):
            cell = ws.cell(row=r_idx, column=c, value=val)
            cell.fill = fill
            cell.border = _thin_border()
            if c > 1:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal="right")

    # Ajustar anchos
    _set_col_width(ws, 1, 24)
    for col in range(2, 5):
        _set_col_width(ws, col, 18)


# ── Hoja 2: Detalle por producto ──────────────────────────────────────────────

def _write_product_sheet(wb: Workbook, summary: SalesSummary) -> None:
    ws = wb.create_sheet("Por Producto")

    ws["A1"] = "Ventas por Producto"
    ws["A1"].font = Font(bold=True, size=13, color=_BLUE_DARK)

    headers = ["Producto", "Total ($)", "Unidades"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = _header_font()
        cell.fill = _header_fill(_BLUE_DARK)
        cell.alignment = Alignment(horizontal="center")
        cell.border = _thin_border()

    max_total = summary.by_product["Total"].max()

    for r_idx, row in enumerate(summary.by_product.itertuples(), 3):
        # Color proporcional al total: verde más intenso = mayor venta
        intensity = int(200 - (row.Total / max_total) * 150)
        hex_green = f"{intensity:02X}FF{intensity:02X}"  # degradado verde

        data = [row.Producto, row.Total, row.Cantidad]
        for c, val in enumerate(data, 1):
            cell = ws.cell(row=r_idx, column=c, value=val)
            cell.border = _thin_border()
            if c == 1:
                cell.fill = _header_fill(_GRAY_LIGHT if r_idx % 2 == 0 else _WHITE)
            else:
                cell.fill = _header_fill(hex_green)
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal="right")

    _set_col_width(ws, 1, 32)
    _set_col_width(ws, 2, 18)
    _set_col_width(ws, 3, 14)

    # Gráfico de barras horizontales (top 8 productos)
    n_products = min(len(summary.by_product), 8)
    chart = BarChart()
    chart.type = "bar"
    chart.title = "Top Productos por Ventas"
    chart.y_axis.title = "Producto"
    chart.x_axis.title = "Total ($)"
    chart.style = 10
    chart.width = 22
    chart.height = 14

    data_ref = Reference(ws, min_col=2, min_row=2, max_row=2 + n_products)
    cats_ref = Reference(ws, min_col=1, min_row=3, max_row=2 + n_products)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "E2")


# ── Hoja 3: Tendencia diaria ──────────────────────────────────────────────────

def _write_daily_sheet(wb: Workbook, summary: SalesSummary) -> None:
    ws = wb.create_sheet("Tendencia Diaria")

    ws["A1"] = "Ventas por Día"
    ws["A1"].font = Font(bold=True, size=13, color=_BLUE_DARK)

    headers = ["Fecha", "Total ($)", "Transacciones"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = _header_font()
        cell.fill = _header_fill(_BLUE_DARK)
        cell.alignment = Alignment(horizontal="center")
        cell.border = _thin_border()

    for r_idx, row in enumerate(summary.by_day.itertuples(), 3):
        fill = _header_fill(_GRAY_LIGHT if r_idx % 2 == 0 else _WHITE)
        fecha_val = row.Fecha.date() if hasattr(row.Fecha, "date") else row.Fecha
        data = [fecha_val, row.Total, row.Transacciones]
        for c, val in enumerate(data, 1):
            cell = ws.cell(row=r_idx, column=c, value=val)
            cell.fill = fill
            cell.border = _thin_border()
            if c == 1:
                cell.number_format = "DD/MM/YYYY"
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal="right")

    _set_col_width(ws, 1, 16)
    _set_col_width(ws, 2, 18)
    _set_col_width(ws, 3, 18)

    # Gráfico de línea de tendencia
    n_rows = len(summary.by_day)
    chart = LineChart()
    chart.title = "Tendencia de Ventas Diarias"
    chart.y_axis.title = "Total ($)"
    chart.x_axis.title = "Fecha"
    chart.style = 10
    chart.width = 26
    chart.height = 14

    data_ref = Reference(ws, min_col=2, min_row=2, max_row=2 + n_rows)
    cats_ref = Reference(ws, min_col=1, min_row=3, max_row=2 + n_rows)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "E2")


# ── PDF con KPIs ──────────────────────────────────────────────────────────────

class _SalesReport(FPDF):
    _company: str = ""
    _title: str = ""

    def header(self) -> None:
        self.set_fill_color(31, 78, 121)       # _BLUE_DARK
        self.rect(0, 0, 210, 22, "F")
        self.set_font("Helvetica", "B", 14)
        self.set_text_color(255, 255, 255)
        self.cell(0, 12, self._company, align="C", new_x="LMARGIN", new_y="NEXT")
        self.set_font("Helvetica", "", 9)
        # fpdf2 con fuentes core no soporta caracteres fuera de latin-1
        safe_title = self._title.encode("latin-1", errors="replace").decode("latin-1")
        self.cell(0, 8, safe_title, align="C", new_x="LMARGIN", new_y="NEXT")
        self.set_text_color(0, 0, 0)
        self.ln(4)

    def footer(self) -> None:
        self.set_y(-15)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(128, 128, 128)
        self.cell(0, 10, f"Generado: {date.today():%d/%m/%Y}  |  Pag. {self.page_no()}", align="C")


def _kpi_box(pdf: FPDF, x: float, y: float, w: float, h: float,
             label: str, value: str, positive: bool | None = None) -> None:
    # Fondo
    if positive is True:
        pdf.set_fill_color(213, 245, 227)
    elif positive is False:
        pdf.set_fill_color(250, 219, 216)
    else:
        pdf.set_fill_color(242, 242, 242)

    pdf.rect(x, y, w, h, "F")

    # Borde superior azul
    pdf.set_draw_color(46, 117, 182)
    pdf.set_line_width(0.8)
    pdf.line(x, y, x + w, y)
    pdf.set_line_width(0.2)
    pdf.set_draw_color(0, 0, 0)

    # Label
    pdf.set_xy(x + 2, y + 3)
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(w - 4, 5, label, align="C")

    # Value
    pdf.set_xy(x + 2, y + 9)
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(w - 4, 8, value, align="C")


def _pdf_table(pdf: FPDF, headers: list[str], rows: list[list], col_widths: list[float]) -> None:
    # Cabecera
    pdf.set_fill_color(46, 117, 182)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 9)
    for h, w in zip(headers, col_widths):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    # Filas
    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "", 9)
    for i, row in enumerate(rows):
        fill = i % 2 == 0
        pdf.set_fill_color(214, 228, 240) if fill else pdf.set_fill_color(255, 255, 255)
        for val, w in zip(row, col_widths):
            pdf.cell(w, 6, str(val), border=1, align="C", fill=fill)
        pdf.ln()


def generate_pdf(summary: SalesSummary, output_path: Path,
                 title: str, company: str) -> None:
    pdf = _SalesReport()
    pdf._company = company
    pdf._title = f"{title}  |  {date.today():%B %Y}"
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    # ── Sección KPIs ──────────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 8, "Indicadores Clave (KPIs)", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    grand = f"${summary.grand_total:,.0f}"
    ticket = f"${summary.avg_ticket:,.0f}"
    prev = f"${summary.prev_month_total:,.0f}" if summary.prev_month_total else "N/A"
    growth_str = (
        f"{'+' if (summary.growth_pct or 0) >= 0 else ''}{summary.growth_pct:.1f}%"
        if summary.growth_pct is not None else "N/A"
    )
    growth_positive = (summary.growth_pct or 0) >= 0 if summary.growth_pct is not None else None

    box_w, box_h, gap = 44, 22, 3
    base_x, base_y = pdf.get_x(), pdf.get_y()

    kpis = [
        ("Total Ventas",      grand,                           True),
        ("Transacciones",     str(summary.total_transactions), True),
        ("Ticket Promedio",   ticket,                          True),
        ("Mes Anterior",      prev,                            None),
        ("Crecimiento",       growth_str,                      growth_positive),
    ]
    for i, (label, value, positive) in enumerate(kpis):
        _kpi_box(pdf, base_x + i * (box_w + gap), base_y, box_w, box_h, label, value, positive)

    pdf.ln(box_h + 8)

    # ── Top vendedores ────────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 8, "Rendimiento por Vendedor", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    seller_rows = [
        [r.Vendedor, f"${r.Total:,.0f}", str(int(r.Cantidad)), f"${r.Promedio:,.0f}"]
        for r in summary.by_seller.itertuples()
    ]
    _pdf_table(
        pdf,
        ["Vendedor", "Total ($)", "Unidades", "Promedio ($)"],
        seller_rows,
        [65, 40, 30, 40],
    )
    pdf.ln(6)

    # ── Top productos ─────────────────────────────────────────────────────────
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(31, 78, 121)
    pdf.cell(0, 8, "Top 8 Productos por Ventas", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    product_rows = [
        [r.Producto, f"${r.Total:,.0f}", str(int(r.Cantidad))]
        for r in summary.by_product.head(8).itertuples()
    ]
    _pdf_table(
        pdf,
        ["Producto", "Total ($)", "Unidades"],
        product_rows,
        [100, 50, 30],
    )

    pdf.output(str(output_path))


# ── API pública ───────────────────────────────────────────────────────────────

@dataclass
class GeneratedFiles:
    excel_path: Path
    pdf_path: Path


def generate_reports(
    summary: SalesSummary,
    output_dir: Path,
    title: str,
    company: str,
) -> GeneratedFiles:
    """Genera el Excel y el PDF y retorna las rutas de ambos archivos."""
    stamp = date.today().strftime("%Y%m%d")
    excel_path = output_dir / f"reporte_ventas_{stamp}.xlsx"
    pdf_path = output_dir / f"reporte_ventas_{stamp}.pdf"

    # ── Excel ─────────────────────────────────────────────────────────────────
    wb = Workbook()
    wb.remove(wb.active)  # elimina la hoja vacía por defecto

    _write_kpi_sheet(wb, summary, title, company)
    _write_product_sheet(wb, summary)
    _write_daily_sheet(wb, summary)

    wb.save(excel_path)

    # ── PDF ───────────────────────────────────────────────────────────────────
    generate_pdf(summary, pdf_path, title, company)

    return GeneratedFiles(excel_path=excel_path, pdf_path=pdf_path)
