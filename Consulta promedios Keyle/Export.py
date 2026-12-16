import time
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
BASE = Path(__file__).resolve().parent
SALIDA = BASE / "Reportes"
LOG_CADA = 5000
def log(msg, value=None, nivel="INFO"):
    marca = datetime.now().strftime("%H:%M:%S")
    detalle = f" | {value}" if value is not None else ""
    print(f"[{marca}] [{nivel:<5}] {msg}{detalle}", flush=True)


def limpiar(v):
    if isinstance(v, str):
        v = v.strip()

        if v in ("", "#N/D", "N/D", "NULL"):
            return None

    return v


def componentes(v):
    if v is None:
        return "No Aplica"

    v = str(v).strip()

    return {
        "1": "Monocuerpo",
        "2": "Bicuerpo"
    }.get(v, v or "No Aplica")


def preparar(columnas, filas):
    ini = time.perf_counter()
    columnas = [str(c).upper() for c in columnas]
    idx = {c: i for i, c in enumerate(columnas)}
    if len(idx) != len(columnas):
        raise ValueError("Columnas duplicadas en la consulta")

    def numero(valor):
        try:
            return float(str(valor).strip().replace(",", "."))
        except (TypeError, ValueError):
            return None

    def rango_cpi(v):
        v = numero(v)
        if v is None:
            return None
        return "Sin CPI" if v <= 0 else "1 a 6" if v <= 6 else "7 a 12" if v <= 12 else ">12"

    def rango_consumo(v):
        v = numero(v)
        if v is None:
            return None
        for limite, etiqueta in ((80, "0 a 80"), (120, "81 a 120"), (173, "121 a 173"), (300, "174 a 300"), (500, "301 a 500"), (1000, "501 a 1000")):
            if v <= limite:
                return etiqueta
        return ">1000"

    def rango_antiguedad(v):
        v = numero(v)
        if v is None:
            return None
        return "AL DÍA" if v == 0 else "ENTRE 1 Y 6" if v <= 6 else "MAYOR A 6"

    derivados = {
        "CANTIDAD_CPI": ("RANGO CANTIDAD CPI", rango_cpi),
        "CONSUMO_PROMEDIO": ("RANGO CONSUMO PROMEDIO", rango_consumo),
        "ANTIGUEDAD_PAGO": ("RANGO_ANTIGUEDAD", rango_antiguedad),
        "RUTA": ("SECCION", lambda v: str(v).strip()[3:6] if v is not None else None),
    }
    salida = []
    proyeccion = []
    for i, campo in enumerate(columnas):
        salida.append(campo)
        proyeccion.append((i, componentes if campo == "COMPONENTES" else None))
        if campo in derivados:
            nombre, funcion = derivados[campo]
            if nombre not in idx:
                salida.append(nombre)
                proyeccion.append((i, funcion))
    datos = []
    total = len(filas)
    log("PREPARACIÓN | INICIO", f"{total:,} registros")
    for i, fila in enumerate(filas, 1):
        limpia = [limpiar(v) for v in fila]
        datos.append([funcion(limpia[j]) if funcion else limpia[j] for j, funcion in proyeccion])
        if i <= 3 or i % LOG_CADA == 0 or i == total: