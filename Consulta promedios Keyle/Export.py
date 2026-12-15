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
    """Emite una línea de log uniforme, con hora, nivel y detalle opcional."""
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

    log(
        "PREPARACIÓN | INICIO",
        f"{len(filas):,} registros | "
        f"{len(columnas):,} columnas"
    )

    columnas = [
        str(c).upper()
        for c in columnas
    ]

    idx_componentes = (
        columnas.index("COMPONENTES")
        if "COMPONENTES" in columnas
        else -1
    )

    datos = []
    total = len(filas)

    for i, fila in enumerate(filas, 1):
        registro = [
            limpiar(v)
            for v in fila
        ]

        if idx_componentes >= 0:
            registro[idx_componentes] = componentes(
                registro[idx_componentes]
            )

        datos.append(registro)

        if (
            i <= 3
            or i % LOG_CADA == 0
            or i == total
        ):
            log(
                "PROGRESO PREPARACIÓN",
                f"{i:,}/{total:,}"
            )

    # Columnas derivadas que antes dependían de fórmulas de Excel.
    # Se calculan en Python para que el resultado quede como valor y no
    # dependa de que Excel recalcule el archivo al abrirlo.
    def numero(valor):
        if valor is None or (isinstance(valor, str) and not valor.strip()):
            return None
        try:
            return float(str(valor).strip().replace(",", "."))
        except (TypeError, ValueError):
            return None

    derivados = {
        "RANGO CANTIDAD CPI": [],
        "RANGO CONSUMO PROMEDIO": [],
        "RANGO_ANTIGUEDAD": [],
        "SECCION": [],
    }

    idx = {nombre: i for i, nombre in enumerate(columnas)}
    for registro in datos:
        cantidad = numero(registro[idx["CANTIDAD_CPI"]]) if "CANTIDAD_CPI" in idx else None
        consumo = numero(registro[idx["CONSUMO_PROMEDIO"]]) if "CONSUMO_PROMEDIO" in idx else None
        antiguedad = numero(registro[idx["ANTIGUEDAD_PAGO"]]) if "ANTIGUEDAD_PAGO" in idx else None
        ruta = registro[idx["RUTA"]] if "RUTA" in idx else None

        if "RANGO CANTIDAD CPI" not in columnas:
            if cantidad is None:
                derivados["RANGO CANTIDAD CPI"].append(None)
            elif cantidad <= 0:
                derivados["RANGO CANTIDAD CPI"].append("Sin CPI")
            elif cantidad <= 6:
                derivados["RANGO CANTIDAD CPI"].append("1 a 6")
            elif cantidad <= 12:
                derivados["RANGO CANTIDAD CPI"].append("7 a 12")
            else:
                derivados["RANGO CANTIDAD CPI"].append(">12")

        if "RANGO CONSUMO PROMEDIO" not in columnas:
            if consumo is None:
                derivados["RANGO CONSUMO PROMEDIO"].append(None)
            elif consumo <= 80:
                derivados["RANGO CONSUMO PROMEDIO"].append("0 a 80")
            elif consumo <= 120:
                derivados["RANGO CONSUMO PROMEDIO"].append("81 a 120")
            elif consumo <= 173:
                derivados["RANGO CONSUMO PROMEDIO"].append("121 a 173")
            elif consumo <= 300:
                derivados["RANGO CONSUMO PROMEDIO"].append("174 a 300")
            elif consumo <= 500:
                derivados["RANGO CONSUMO PROMEDIO"].append("301 a 500")
            elif consumo <= 1000:
                derivados["RANGO CONSUMO PROMEDIO"].append("501 a 1000")
            else:
                derivados["RANGO CONSUMO PROMEDIO"].append(">1000")

        if "RANGO_ANTIGUEDAD" not in columnas:
            if antiguedad is None:
                derivados["RANGO_ANTIGUEDAD"].append(None)
            elif antiguedad == 0:
                derivados["RANGO_ANTIGUEDAD"].append("AL DÍA")
            elif antiguedad <= 6:
                derivados["RANGO_ANTIGUEDAD"].append("ENTRE 1 Y 6")
            else:
                derivados["RANGO_ANTIGUEDAD"].append("MAYOR A 6")

        if "SECCION" not in columnas:
            derivados["SECCION"].append(str(ruta).strip()[3:6] if ruta is not None else None)

    # Insertar cada derivada después de su campo base, manteniendo el orden del reporte.
    posiciones_insercion = {
        "RANGO CANTIDAD CPI": "CANTIDAD_CPI",
        "RANGO CONSUMO PROMEDIO": "CONSUMO_PROMEDIO",
        "RANGO_ANTIGUEDAD": "ANTIGUEDAD_PAGO",
        "SECCION": "RUTA",
    }
    for nombre, campo_base in posiciones_insercion.items():
        if nombre in columnas:
            continue
        if campo_base not in columnas:
            continue
        pos = columnas.index(campo_base) + 1
        columnas.insert(pos, nombre)
        valores = derivados[nombre]
        for i, registro in enumerate(datos):
            registro.insert(pos, valores[i])

    log(
        "PREPARACIÓN | COMPLETADA",
        f"{len(datos):,} registros | "
        f"{len(columnas):,} columnas | "
        f"{time.perf_counter() - ini:.2f} s"
    )

    return columnas, datos


BLOQUES = [
    ("IDENTIFICACIÓN Y UBICACIÓN", {"CLIENTE", "ESTADO_CLIENTE", "ESTADO_SUMINISTRO", "ZONA", "CICLO", "MUNICIPIO", "AREA", "UBICACION", "NOMBRE", "BARRIO", "RUTA", "SECCION", "CLAVE_HIJA"}, "D9EAF7", "17365D"),
    ("SERVICIO Y MEDIDOR", {"MARCA_MEDIDOR", "MODELO_MEDIDOR", "SERIAL_MEDIDOR", "MEDIDOR_ID", "COMPONENTES", "TIPO_MEDIDOR", "FACTOR_MULTIPLICACION", "TIPO_MEDIDA", "TARIFA", "D_TARIFA", "CLASE_SERVICIO", "D_CLASE_SERVICIO", "ESTRATO", "D_ESTRATO", "TIPO DE FACTURA"}, "D9EAD3", "274E13"),
    ("LECTURAS Y CPI", {"SOLUCION_CONSUMO", "FECHA_CPI", "CANTIDAD_CPI", "RANGO CANTIDAD CPI", "SOLUCION_ANTERIOR", "CONSUMO_PROMEDIO", "RANGO CONSUMO PROMEDIO", "OBSERVACION_LECTURA", "DESC_OBS_LECTURA", "NOTA_TERRENO"}, "FFF2CC", "7F6000"),
    ("FACTURACIÓN Y CARTERA", {"FECHA_FACTURACION", "PERIODICIDAD_CICLO", "ANTIGUEDAD_PAGO", "RANGO_ANTIGUEDAD", "FECHA_ULTIMO_PAGO", "CARTERA_VENCIDA"}, "FCE4D6", "843C0C"),
    ("PROCESOS Y REVISIONES", {"FECHA PROCESO 2273", "FECHA PROCESO 2274", "FECHA PROCESO 2275", "FECHA_PROCESO_2273", "FECHA_PROCESO_2274", "FECHA_PROCESO_2275", "FECHA_REVISION", "FECHA REVISION", "TIPO_REVISION", "MOTIVO REVISIÓN", "ESTADO REVISIÓN", "COMENTARIO REVISIÓN"}, "E4DFEC", "403152"),
    ("PRIORIZACIÓN", {"PERCENTIL_CPI", "PERCENTIL_CONSUMO", "PERCENTIL_ANTIGUEDAD", "PRIORIDAD_CPI", "PRIORIDAD_CONSUMO", "PRIORIDAD_ANTIGUEDAD", "PRIORIDAD_FINAL", "NIVEL_CPI", "NIVEL_CONSUMO", "NIVEL_ANTIGUEDAD", "NIVEL_PRIORIDAD"}, "DDEBF7", "1F4E78"),
    ("ACCIONES OPERATIVAS", {"ININ", "NOTIFICAR TRASLADO", "NOTIFICAR SUSPENSIÓN", "NOTIFICAR CAMBIO", "BOLSA ATC", "BOLSA ININ", "PERDIDAS"}, "D9E1F2", "203864"),
]
COLOR_OTROS = ("E7E6E6", "404040")


def aplicar_formato(ws, columnas):
    ini = time.perf_counter()
    if ws.max_row < 2:
        return

    idx = {str(c).upper(): i + 1 for i, c in enumerate(columnas)}
    bloque_por_columna = {}
    color_por_bloque = {nombre: (fondo, texto) for nombre, _, fondo, texto in BLOQUES}
    for nombre_bloque, columnas_bloque, _, _ in BLOQUES:
        for nombre_columna in columnas_bloque:
            if nombre_columna in idx:
                bloque_por_columna[idx[nombre_columna]] = nombre_bloque

    for col in range(1, ws.max_column + 1):
        nombre_bloque = bloque_por_columna.get(col, "OTROS DATOS")
        fondo, texto = color_por_bloque.get(nombre_bloque, COLOR_OTROS)
        fill = PatternFill("solid", fgColor=fondo)
        font = Font(bold=True, color=texto, size=10)
        for fila in (1, 2):
            cell = ws.cell(fila, col)
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False, shrink_to_fit=False)

    ws.row_dimensions[1].height = 25
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.tabColor = "00843D"

    if ws.max_row >= 3:
        ultima = f"{get_column_letter(ws.max_column)}{ws.max_row}"
        tabla = Table(displayName="ReporteCPI", ref=f"A2:{ultima}")
        tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium4", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        ws.add_table(tabla)
        for row in ws.iter_rows(min_row=3, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=False, shrink_to_fit=False)
        for r in range(3, ws.max_row + 1):
            ws.row_dimensions[r].height = 18
        col_ciclo = idx.get("CICLO")
        if col_ciclo:
            for r in range(3, ws.max_row + 1):
                ws.cell(r, col_ciclo).alignment = Alignment(horizontal="center", vertical="center", wrap_text=False, shrink_to_fit=False)
        col_obs = idx.get("OBSERVACION_LECTURA")
        if col_obs:
            for r in range(3, ws.max_row + 1):
                ws.cell(r, col_obs).alignment = Alignment(horizontal="right", vertical="center", wrap_text=False, shrink_to_fit=False)

    for nombre in ("FECHA_CPI", "FECHA_FACTURACION", "FECHA_ULTIMO_PAGO", "FECHA PROCESO 2273", "FECHA_PROCESO_2273", "FECHA_PROCESO_2274", "FECHA_PROCESO_2275", "FECHA REVISION", "FECHA_REVISION"):
        col = idx.get(nombre)
        if col:
            for r in range(3, ws.max_row + 1):
                ws.cell(r, col).number_format = "DD/MM/YYYY"
    for nombre in ("CONSUMO_PROMEDIO", "CARTERA_VENCIDA"):
        col = idx.get(nombre)
        if col:
            for r in range(3, ws.max_row + 1):
                ws.cell(r, col).number_format = "#,##0.00"
    col_factor = idx.get("FACTOR_MULTIPLICACION")
    if col_factor:
        for r in range(3, ws.max_row + 1):
            ws.cell(r, col_factor).number_format = "0.00"
    col_cliente = idx.get("CLIENTE")
    if col_cliente:
        for r in range(3, ws.max_row + 1):
            ws.cell(r, col_cliente).number_format = "@"
            ws.cell(r, col_cliente).alignment = Alignment(horizontal="center", vertical="center", wrap_text=False, shrink_to_fit=False)
    for nombre in ("MEDIDOR_ID", "CANTIDAD_CPI", "ANTIGUEDAD_PAGO"):
        col = idx.get(nombre)
        if col:
            for r in range(3, ws.max_row + 1):
                ws.cell(r, col).number_format = "#,##0"

    prioridad = idx.get("PRIORIDAD_FINAL")
    if prioridad and ws.max_row >= 3:
        letra = get_column_letter(prioridad)
        rango = f"{letra}3:{letra}{ws.max_row}"
        for valor, color in (("ALTA", "F4CCCC"), ("MEDIA", "FFF2CC"), ("BAJA", "D9EAD3")):
            ws.conditional_formatting.add(rango, FormulaRule(formula=[f'${letra}3="{valor}"'], fill=PatternFill("solid", fgColor=color)))

    for i, nombre in enumerate(columnas, 1):
        nombre = str(nombre).upper()
        if "PERCENTIL" in nombre or (nombre.startswith("PRIORIDAD_") and nombre != "PRIORIDAD_FINAL"):
            ws.column_dimensions[get_column_letter(i)].hidden = True

    anchos = {
        "CLIENTE": 13, "ESTADO_CLIENTE": 22, "ESTADO_SUMINISTRO": 24, "ZONA": 14, "CICLO": 10,
        "MUNICIPIO": 24, "AREA": 20, "UBICACION": 30, "MARCA_MEDIDOR": 18, "MODELO_MEDIDOR": 20,
        "SERIAL_MEDIDOR": 20, "MEDIDOR_ID": 16, "COMPONENTES": 16, "TIPO_MEDIDOR": 18,
        "FACTOR_MULTIPLICACION": 20, "TIPO_MEDIDA": 14, "TARIFA": 12, "D_TARIFA": 24,
        "CLASE_SERVICIO": 18, "D_CLASE_SERVICIO": 24, "ESTRATO": 12, "D_ESTRATO": 18,
        "SOLUCION_CONSUMO": 18, "FECHA_CPI": 14, "FECHA_FACTURACION": 16, "PERIODICIDAD_CICLO": 18,
        "CANTIDAD_CPI": 14, "RANGO CANTIDAD CPI": 18, "SOLUCION_ANTERIOR": 18, "CONSUMO_PROMEDIO": 16, "RANGO CONSUMO PROMEDIO": 22, "NOTA_TERRENO": 24,
        "OBSERVACION_LECTURA": 24, "DESC_OBS_LECTURA": 24, "ANTIGUEDAD_PAGO": 16, "FECHA_ULTIMO_PAGO": 16,
        "CARTERA_VENCIDA": 16, "RANGO_ANTIGUEDAD": 18, "SECCION": 12, "FECHA PROCESO 2273": 18, "FECHA PROCESO 2274": 18, "FECHA PROCESO 2275": 18,
        "FECHA_PROCESO_2273": 18, "FECHA_PROCESO_2274": 18, "FECHA_PROCESO_2275": 18, "FECHA REVISION": 16,
        "FECHA_REVISION": 16, "MOTIVO REVISIÓN": 20, "ESTADO REVISIÓN": 16, "COMENTARIO REVISIÓN": 25,
        "CLAVE_HIJA": 14, "TIPO DE FACTURA": 18, "NOTIFICAR TRASLADO": 20, "NOTIFICAR SUSPENSIÓN": 20,
        "NOTIFICAR CAMBIO": 20, "BOLSA ATC": 14, "BOLSA ININ": 14, "PERDIDAS": 14, "NOMBRE": 26,
        "BARRIO": 22, "RUTA": 14, "TIPO_REVISION": 30, "PRIORIDAD_FINAL": 18
    }
    for i, nombre in enumerate(columnas, 1):
        ws.column_dimensions[get_column_letter(i)].width = anchos.get(str(nombre).upper(), 16)

    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    log("FORMATO EXCEL | COMPLETADO", f"{time.perf_counter() - ini:.2f} s")

def agrupar_encabezados(ws, columnas):
    """Inserta la fila superior con los bloques funcionales acordados."""
    grupos = [(nombre, cols) for nombre, cols, _, _ in BLOQUES]
    # Columnas no asignadas se mantienen en un bloque complementario, sin eliminarlas.
    asignadas = set().union(*(cols for _, cols in grupos))
    indices = {str(c).upper(): i + 1 for i, c in enumerate(columnas)}
    ws.insert_rows(1)
    # Insertar grupo contiguo según el orden real de las columnas; unir solo tramos contiguos.
    nombres_por_col = {}
    for nombre, cols in grupos:
        for c, i in indices.items():
            if c in cols:
                nombres_por_col[i] = nombre
    for c, i in indices.items():
        if i not in nombres_por_col:
            nombres_por_col[i] = "OTROS DATOS"
    inicio = 1
    actual = nombres_por_col.get(1, "OTROS DATOS")
    for i in range(2, len(columnas) + 2):
        siguiente = nombres_por_col.get(i, None)
        if siguiente != actual:
            ws.cell(1, inicio, actual)
            if i - 1 > inicio:
                ws.merge_cells(start_row=1, start_column=inicio, end_row=1, end_column=i-1)
            inicio = i
            actual = siguiente
    if inicio <= len(columnas):
        ws.cell(1, inicio, actual)
        if len(columnas) > inicio:
            ws.merge_cells(start_row=1, start_column=inicio, end_row=1, end_column=len(columnas))

def exportar(columnas, filas):
    ini = time.perf_counter()

    SALIDA.mkdir(
        parents=True,
        exist_ok=True
    )

    ruta = (
        SALIDA /
        f"Reporte_CPI_"
        f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )

    log("EXPORTACIÓN EXCEL | INICIO")

    columnas, filas = preparar(
        columnas,
        filas
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte CPI"

    ws.append(columnas)
    # Fila superior de bloques; los encabezados originales quedan en la fila 2.
    agrupar_encabezados(ws, columnas)

    total = len(filas)

    log(
        "ESCRITURA EXCEL | INICIO",
        f"{total:,} registros | "
        f"{len(columnas):,} columnas"
    )

    ini_escritura = time.perf_counter()

    for i, fila in enumerate(
        filas,
        1
    ):
        ws.append(fila)

        if (
            i <= 3
            or i % LOG_CADA == 0
            or i == total
        ):
            porcentaje = (
                (i / total) * 100
                if total
                else 100
            )

            log(
                "ESCRITURA EXCEL | PROGRESO",
                f"{i:,}/{total:,} "
                f"({porcentaje:.1f}%)"
            )

    log(
        "ESCRITURA EXCEL | COMPLETADA",
        f"{time.perf_counter() - ini_escritura:.2f} s"
    )

    log("APLICANDO FORMATO")

    aplicar_formato(
        ws,
        columnas
    )

    ws_inin = wb.create_sheet("ININ")
    ws_inin.append(["CICLO", "APLICA"])
    ciclos_inin = [132, 133, 139, 240, 241, 386, 388, 389, 401, 402, 404, 432, 433, 434, 435, 436, 438, 439, 541, 542, 543, 544, 545, 546, 547, 548, 549, 550, 551, 552, 474, 440, 441, 442, 475, 476, 477, 478]
    for ciclo_inin in ciclos_inin:
        ws_inin.append([ciclo_inin, "SI"])
    ws_inin.freeze_panes = "A2"
    ws_inin.sheet_view.showGridLines = False
    ws_inin.sheet_properties.tabColor = "00843D"
    for cell in ws_inin[1]:
        cell.fill = PatternFill("solid", fgColor="00843D")
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_inin.column_dimensions["A"].width = 14
    ws_inin.column_dimensions["B"].width = 14
    if ws_inin.max_row >= 2:
        tabla_inin = Table(displayName="TablaININ", ref=f"A1:B{ws_inin.max_row}")
        tabla_inin.tableStyleInfo = TableStyleInfo(name="TableStyleMedium4", showRowStripes=True, showColumnStripes=False)
        ws_inin.add_table(tabla_inin)

    log("GUARDANDO ARCHIVO")

    ini_guardado = time.perf_counter()

    wb.save(ruta)

    log(
        "ARCHIVO | GUARDADO",
        f"{time.perf_counter() - ini_guardado:.2f} s"
    )

    log("VALIDANDO ARCHIVO")

    ini_validacion = time.perf_counter()

    prueba = load_workbook(
        ruta,
        read_only=True,
        data_only=False
    )

    hojas = prueba.sheetnames

    prueba.close()

    if hojas != ["Reporte CPI", "ININ"]:
        raise RuntimeError(
            f"Estructura inesperada: {hojas}"
        )

    log(
        "ARCHIVO | VALIDADO",
        f"hojas={hojas} | "
        f"{time.perf_counter() - ini_validacion:.2f} s"
    )

    tamano_mb = (
        ruta.stat().st_size
        / 1024
        / 1024
    )

    log(
        "EXPORTACIÓN EXCEL | COMPLETADA",
        f"{ruta} | "
        f"{tamano_mb:.2f} MB | "
        f"{time.perf_counter() - ini:.2f} s"
    )

    return ruta
