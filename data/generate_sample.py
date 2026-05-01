"""Genera data/sample_data.xlsx con datos de ventas realistas para demo."""
from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

VENDEDORES = [
    "Ana Torres",
    "Carlos Mendoza",
    "Laura Jiménez",
    "Pedro Ramírez",
    "Sofía Vargas",
]

PRODUCTOS = {
    "Laptop Dell Inspiron 15":  2_800_000,
    "Monitor LG 27\"":          890_000,
    "Teclado Mecánico Keychron": 320_000,
    "Mouse Logitech MX Master": 285_000,
    "Auriculares Sony WH-1000": 750_000,
    "Webcam Logitech C920":     480_000,
    "SSD Samsung 1TB":          390_000,
    "Hub USB-C 7 puertos":      145_000,
    "Soporte para Laptop":       95_000,
    "Cargador Universal 65W":   120_000,
}


def _random_date(start: date, end: date) -> date:
    delta = (end - start).days
    return start + timedelta(days=random.randint(0, delta))


def generate(output_path: Path, seed: int = 42) -> None:
    random.seed(seed)
    rows: list[dict] = []

    # Dos meses de datos: mes anterior + mes actual (para el comparativo)
    today = date.today()
    first_day_current = today.replace(day=1)
    first_day_prev = (first_day_current - timedelta(days=1)).replace(day=1)

    periods = [
        (first_day_prev, first_day_current - timedelta(days=1), 120),  # mes anterior
        (first_day_current, today, 80),                                 # mes actual
    ]

    for start, end, n_transactions in periods:
        for _ in range(n_transactions):
            producto = random.choice(list(PRODUCTOS.keys()))
            precio_base = PRODUCTOS[producto]
            # Pequeña variación de precio ±5 %
            precio = round(precio_base * random.uniform(0.95, 1.05), -3)
            cantidad = random.choices([1, 2, 3], weights=[70, 20, 10])[0]

            rows.append(
                {
                    "Fecha": _random_date(start, end),
                    "Vendedor": random.choice(VENDEDORES),
                    "Producto": producto,
                    "Cantidad": cantidad,
                    "Precio": int(precio),
                }
            )

    df = pd.DataFrame(rows).sort_values("Fecha").reset_index(drop=True)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(output_path, index=False)
    print(f"Archivo generado: {output_path}  ({len(df)} filas)")


if __name__ == "__main__":
    generate(Path(__file__).parent / "sample_data.xlsx")
