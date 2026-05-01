"""Capa de negocio: lectura, validación y procesamiento de datos de ventas."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pandas as pd


# ── Tipos de resultado ────────────────────────────────────────────────────────

@dataclass
class SalesSummary:
    by_seller: pd.DataFrame          # Vendedor | Total | Cantidad | Promedio
    by_product: pd.DataFrame         # Producto | Total | Cantidad
    by_day: pd.DataFrame             # Fecha | Total | Transacciones
    top_product: str
    top_seller: str
    grand_total: float
    total_transactions: int
    avg_ticket: float
    # Comparativo vs mes anterior (None si no hay datos del mes previo)
    prev_month_total: float | None
    growth_pct: float | None


@dataclass
class ProcessResult:
    ok: bool
    summary: SalesSummary | None = None
    error: str | None = None


# ── Columnas esperadas ────────────────────────────────────────────────────────

_REQUIRED_COLS = {"Fecha", "Vendedor", "Producto", "Cantidad", "Precio"}


# ── Funciones internas ────────────────────────────────────────────────────────

def _load_file(path: Path) -> tuple[pd.DataFrame | None, str | None]:
    """Lee el archivo Excel y retorna (df, error)."""
    if not path.exists():
        return None, f"Archivo no encontrado: {path}"
    try:
        df = pd.read_excel(path, parse_dates=["Fecha"])
        return df, None
    except Exception as exc:
        return None, f"Error al leer el archivo: {exc}"


def _validate(df: pd.DataFrame) -> str | None:
    """Verifica que el DataFrame tenga las columnas requeridas."""
    missing = _REQUIRED_COLS - set(df.columns)
    if missing:
        return f"Columnas faltantes en el archivo: {', '.join(sorted(missing))}"
    if df.empty:
        return "El archivo no contiene datos."
    return None


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    """Limpia y normaliza el DataFrame."""
    df = df.copy()
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0)
    df["Precio"] = pd.to_numeric(df["Precio"], errors="coerce").fillna(0.0)
    df["Total"] = df["Cantidad"] * df["Precio"]
    df = df.dropna(subset=["Fecha"])
    df["Vendedor"] = df["Vendedor"].str.strip()
    df["Producto"] = df["Producto"].str.strip()
    return df


def _by_seller(df: pd.DataFrame) -> pd.DataFrame:
    result = (
        df.groupby("Vendedor")
        .agg(
            Total=("Total", "sum"),
            Cantidad=("Cantidad", "sum"),
        )
        .assign(Promedio=lambda x: x["Total"] / x["Cantidad"].replace(0, pd.NA))
        .sort_values("Total", ascending=False)
        .reset_index()
    )
    return result


def _by_product(df: pd.DataFrame) -> pd.DataFrame:
    result = (
        df.groupby("Producto")
        .agg(
            Total=("Total", "sum"),
            Cantidad=("Cantidad", "sum"),
        )
        .sort_values("Total", ascending=False)
        .reset_index()
    )
    return result


def _by_day(df: pd.DataFrame) -> pd.DataFrame:
    result = (
        df.groupby(df["Fecha"].dt.date)
        .agg(
            Total=("Total", "sum"),
            Transacciones=("Total", "count"),
        )
        .reset_index()
        .rename(columns={"Fecha": "Fecha"})
        .sort_values("Fecha")
    )
    result["Fecha"] = pd.to_datetime(result["Fecha"])
    return result


def _prev_month_comparison(
    df: pd.DataFrame,
    current_month: int,
    current_year: int,
) -> tuple[float | None, float | None]:
    """Calcula total del mes anterior y porcentaje de crecimiento."""
    if current_month == 1:
        prev_month, prev_year = 12, current_year - 1
    else:
        prev_month, prev_year = current_month - 1, current_year

    prev_df = df[
        (df["Fecha"].dt.month == prev_month) & (df["Fecha"].dt.year == prev_year)
    ]

    if prev_df.empty:
        return None, None

    prev_total = prev_df["Total"].sum()
    current_total = df[
        (df["Fecha"].dt.month == current_month) & (df["Fecha"].dt.year == current_year)
    ]["Total"].sum()

    growth = ((current_total - prev_total) / prev_total * 100) if prev_total else None
    return round(prev_total, 2), round(growth, 2) if growth is not None else None


# ── API pública ───────────────────────────────────────────────────────────────

def process_sales(path: Path) -> ProcessResult:
    """
    Lee y procesa el archivo de ventas.
    Retorna ProcessResult con ok=True y summary, o ok=False y error.
    """
    df_raw, load_error = _load_file(path)
    if load_error:
        return ProcessResult(ok=False, error=load_error)

    validation_error = _validate(df_raw)  # type: ignore[arg-type]
    if validation_error:
        return ProcessResult(ok=False, error=validation_error)

    df = _clean(df_raw)  # type: ignore[arg-type]

    # Determina el mes más reciente como "mes actual" para el comparativo
    latest_date = df["Fecha"].max()
    current_month = latest_date.month
    current_year = latest_date.year

    by_seller = _by_seller(df)
    by_product = _by_product(df)
    by_day = _by_day(df)

    grand_total = round(df["Total"].sum(), 2)
    total_transactions = len(df)
    avg_ticket = round(grand_total / total_transactions, 2) if total_transactions else 0.0

    prev_total, growth_pct = _prev_month_comparison(df, current_month, current_year)

    summary = SalesSummary(
        by_seller=by_seller,
        by_product=by_product,
        by_day=by_day,
        top_product=by_product.iloc[0]["Producto"] if not by_product.empty else "N/A",
        top_seller=by_seller.iloc[0]["Vendedor"] if not by_seller.empty else "N/A",
        grand_total=grand_total,
        total_transactions=total_transactions,
        avg_ticket=avg_ticket,
        prev_month_total=prev_total,
        growth_pct=growth_pct,
    )

    return ProcessResult(ok=True, summary=summary)
