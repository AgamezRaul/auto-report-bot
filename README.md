# auto-report-bot

Bot en Python que lee un Excel de ventas, genera un reporte formateado y lo envía por correo. Lo armé para no tener que hacer ese proceso a mano cada semana.

---

## Qué hace

1. Lee un archivo Excel con columnas: `Fecha`, `Vendedor`, `Producto`, `Cantidad`, `Precio`
2. Calcula ventas por vendedor, top productos, tendencia diaria y comparativo vs mes anterior
3. Genera un Excel con 3 hojas (KPIs, por producto, tendencia) y gráficas incluidas
4. Genera un PDF de una página con los indicadores clave
5. Envía todo por correo con el resumen en el cuerpo del mensaje y los archivos adjuntos
6. Puede ejecutarse una vez o dejarse corriendo en modo programado (diario o semanal)

---

## Requisitos

- Python 3.11+
- Una cuenta Gmail con [contraseña de app](https://myaccount.google.com/apppasswords) activada

```bash
pip install pandas openpyxl fpdf2 schedule python-dotenv
```

---

## Configuración

Copia el archivo de ejemplo y edítalo:

```bash
cp .env.example .env
```

Las variables que necesitas completar:

```env
EMAIL_SENDER=tu_correo@gmail.com
EMAIL_PASSWORD=abcd efgh ijkl mnop   # contraseña de app de Google, no tu clave normal
EMAIL_RECIPIENTS=jefe@empresa.com,otro@empresa.com
```

El resto tiene valores por defecto que funcionan sin cambiarlos.

> **Gmail y la contraseña de app:** ve a *Cuenta de Google → Seguridad → Contraseñas de aplicaciones*. Necesitas tener la verificación en dos pasos activada para que aparezca esa opción.

---

## Uso

```bash
# Ejecutar ahora (procesa, genera archivos y envía el correo)
python main.py

# Generar los archivos sin enviar correo — útil para probar
python main.py --dry-run

# Modo daemon: se queda corriendo y ejecuta según el horario del .env
python main.py --schedule
```

Los archivos quedan en la carpeta `output/` con la fecha en el nombre (`reporte_ventas_20240315.xlsx`). Cada ejecución también escribe en `output/bot.log`.

---

## Estructura

```
auto-report-bot/
├── main.py               # punto de entrada y CLI
├── config.py             # carga y valida el .env
├── processor.py          # toda la lógica de cálculo sobre el Excel
├── report_generator.py   # genera el Excel formateado y el PDF
├── email_sender.py       # arma el correo HTML y lo envía por SMTP
├── .env.example          # plantilla de configuración
├── requirements.txt
└── data/
    ├── sample_data.xlsx      # datos de demo listos para usar
    └── generate_sample.py    # script para regenerar los datos de ejemplo
```

---

## Datos de ejemplo

El repo incluye `data/sample_data.xlsx` con 200 transacciones ficticias repartidas en dos meses, así puedes hacer una demo sin tocar datos reales. Si quieres regenerarlo:

```bash
python data/generate_sample.py
```

---

## Programar ejecución automática

El modo `--schedule` se queda corriendo en segundo plano. Para dejarlo como servicio en Windows puedes usar el Programador de tareas apuntando a:

```
python C:\ruta\al\proyecto\main.py --schedule
```

En Linux/Mac con cron sería más directo, pero para Windows el Programador de tareas es suficiente.

---

## Problemas comunes

**`ModuleNotFoundError`** — asegúrate de instalar las librerías con el mismo Python que usas para ejecutar (`python -m pip install ...` en lugar de solo `pip install ...`).

**Error de autenticación SMTP** — Gmail rechaza la contraseña normal. Necesitas una contraseña de app específica, no tu clave de Google.

**El archivo Excel está abierto** — si tienes el reporte abierto en Excel y vuelves a ejecutar el bot, va a fallar al intentar sobreescribirlo. Ciérralo primero.
