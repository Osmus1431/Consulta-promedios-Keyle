import time
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from itertools import groupby

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE = Path(__file__).resolve().parent
SALIDA = BASE / "Reportes"

LOG_CADA = 5000

CICLOS_ININ = (
    132, 133, 139, 240, 241,
    386, 388, 389, 401, 402,
    404, 432, 433, 434, 435,
    436, 438, 439, 541, 542,
    543, 544, 545, 546, 547,
    548, 549, 550, 551, 552,
    474, 440, 441, 442, 475,
    476, 477, 478
)

COLUMNAS_REPORTE = (
    "CLIENTE",
    "ESTADO_CLIENTE",
    "ESTADO_SUMINISTRO",
    "ZONA",
    "CICLO",
    "MUNICIPIO",
    "AREA",
    "UBICACION",
    "NOMBRE",
    "DIRECCION",
    "BARRIO",
    "RUTA",
    "SECCION",
    "TIPO DE FACTURA",
    "MARCA_MEDIDOR",
    "MODELO_MEDIDOR",
    "SERIAL_MEDIDOR",
    "MEDIDOR_ID",
    "COMPONENTES",
    "TIPO_MEDIDOR",
    "FACTOR_MULTIPLICACION",
    "TIPO_MEDIDA",
    "NIVEL_TENSION",
    "BICUERPO",
    "TARIFA",
    "D_TARIFA",
    "CLASE_SERVICIO",
    "D_CLASE_SERVICIO",
    "ESTRATO",
    "D_ESTRATO",
    "PROMEDIO_FACTURADO",
    "SOLUCION_CONSUMO",
    "OBS_CRITICA",
    "FECHA_CPI",
    "ROL_CRITICA",
    "LECTURA",
    "CANTIDAD_CPI",
    "RANGO CANTIDAD CPI",
    "SOLUCION_ANTERIOR",
    "CONSUMO_PROMEDIO",
    "RANGO CONSUMO PROMEDIO",
    "NOTA_TERRENO",
    "OBSERVACION_LECTURA",
    "DESC_OBS_LECTURA",
    "OBS_PREDIO",
    "DESC_OBS_PREDIO",
    "FECHA_FACTURACION",
    "TOTAL_FACTURADO",
    "PERIODICIDAD",
    "ANTIGUEDAD_PAGO",
    "RANGO_ANTIGUEDAD",
    "FECHA_ULTIMO_PAGO",
    "CARTERA_VENCIDA",
    "FECHA PROCESO 2273",
    "FECHA PROCESO 2274",
    "FECHA PROCESO 2275",
    "FECHA PROCESO 29",
    "CLASIFICACIÓN 29",
    "OBSERVACION 29",
    "FECHA PROCESO 2261",
    "CLASIFICACIÓN 2261",
    "OBSERVACION 2261",
    "FECHA PROCESO 2263",
    "CLASIFICACIÓN 2263",
    "OBSERVACION 2263",
    "TIPO_REVISION NOR",
    "FECHA REVISION NOR",
    "MOTIVO REVISIÓN NOR",
    "ESTADO REVISIÓN NOR",
    "NOTA REVISION NOR",
    "TIPO_REVISION ROC",
    "FECHA REVISION ROC",
    "MOTIVO REVISIÓN ROC",
    "ESTADO REVISIÓN ROC",
    "NOTA REVISION ROC",
    "LECTURA ROC",
    "OBSERVACION ROC",
    "TIPO_REVISION ROL",
    "FECHA REVISION ROL",
    "MOTIVO REVISIÓN ROL",
    "ESTADO REVISIÓN ROL",
    "NOTA REVISION ROL",
    "LECTURA ROL",
    "OBSERVACION ROL",
    "PERCENTIL_CPI",
    "PERCENTIL_CONSUMO",
    "PERCENTIL_ANTIGUEDAD",
    "PRIORIDAD_CPI",
    "PRIORIDAD_CONSUMO",
    "PRIORIDAD_ANTIGUEDAD",
    "PRIORIDAD_FINAL",
    "ININ",
    "NOTIFICAR TRASLADO",
    "NOTIFICAR SUSPENSIÓN",
    "NOTIFICAR CAMBIO",
    "BOLSA ATC",
    "BOLSA ININ",
    "PERDIDAS"
)

BLOQUES = (
    (
        "IDENTIFICACIÓN Y UBICACIÓN",
        {
            "CLIENTE",
            "ESTADO_CLIENTE",
            "ESTADO_SUMINISTRO",
            "ZONA",
            "CICLO",
            "MUNICIPIO",
            "AREA",
            "UBICACION",
            "NOMBRE",
            "DIRECCION",
            "BARRIO",
            "RUTA",
            "SECCION"
        },
        "D9EAF7",
        "17365D"
    ),
    (
        "SERVICIO Y MEDIDOR",
        {
            "TIPO DE FACTURA",
            "MARCA_MEDIDOR",
            "MODELO_MEDIDOR",
            "SERIAL_MEDIDOR",
            "MEDIDOR_ID",
            "COMPONENTES",
            "TIPO_MEDIDOR",
            "FACTOR_MULTIPLICACION",
            "TIPO_MEDIDA",
            "NIVEL_TENSION",
            "BICUERPO",
            "TARIFA",
            "D_TARIFA",
            "CLASE_SERVICIO",
            "D_CLASE_SERVICIO",
            "ESTRATO",
            "D_ESTRATO"
        },
        "D9EAD3",
        "274E13"
    ),
    (
        "LECTURAS Y CPI",
        {
            "PROMEDIO_FACTURADO",
            "SOLUCION_CONSUMO",
            "OBS_CRITICA",
            "FECHA_CPI",
            "ROL_CRITICA",
            "LECTURA",
            "CANTIDAD_CPI",
            "RANGO CANTIDAD CPI",
            "SOLUCION_ANTERIOR",
            "CONSUMO_PROMEDIO",
            "RANGO CONSUMO PROMEDIO",
            "NOTA_TERRENO",
            "OBSERVACION_LECTURA",
            "DESC_OBS_LECTURA",
            "OBS_PREDIO",
            "DESC_OBS_PREDIO"
        },
        "FFF2CC",
        "7F6000"
    ),
    (
        "FACTURACIÓN Y CARTERA",
        {
            "FECHA_FACTURACION",
            "TOTAL_FACTURADO",
            "PERIODICIDAD",
            "ANTIGUEDAD_PAGO",
            "RANGO_ANTIGUEDAD",
            "FECHA_ULTIMO_PAGO",
            "CARTERA_VENCIDA"
        },
        "FCE4D6",
        "843C0C"
    ),
    (
        "PROCESOS",
        {
            "FECHA PROCESO 2273",
            "FECHA PROCESO 2274",
            "FECHA PROCESO 2275",
            "FECHA PROCESO 29",
            "CLASIFICACIÓN 29",
            "OBSERVACION 29",
            "FECHA PROCESO 2261",
            "CLASIFICACIÓN 2261",
            "OBSERVACION 2261",
            "FECHA PROCESO 2263",
            "CLASIFICACIÓN 2263",
            "OBSERVACION 2263"
        },
        "E4DFEC",
        "403152"
    ),
    (
        "REVISIONES NOR",
        {
            "TIPO_REVISION NOR",
            "FECHA REVISION NOR",
            "MOTIVO REVISIÓN NOR",
            "ESTADO REVISIÓN NOR",
            "NOTA REVISION NOR"
        },
        "D9D2E9",
        "351C75"
    ),
    (
        "REVISIONES ROC",
        {
            "TIPO_REVISION ROC",
            "FECHA REVISION ROC",
            "MOTIVO REVISIÓN ROC",
            "ESTADO REVISIÓN ROC",
            "NOTA REVISION ROC",
            "LECTURA ROC",
            "OBSERVACION ROC"
        },
        "CFE2F3",
        "073763"
    ),
    (
        "REVISIONES ROL",
        {
            "TIPO_REVISION ROL",
            "FECHA REVISION ROL",
            "MOTIVO REVISIÓN ROL",
            "ESTADO REVISIÓN ROL",
            "NOTA REVISION ROL",
            "LECTURA ROL",
            "OBSERVACION ROL"
        },
        "D0E0E3",
        "134F5C"
    ),
    (
        "PRIORIZACIÓN",
        {
            "PERCENTIL_CPI",
            "PERCENTIL_CONSUMO",
            "PERCENTIL_ANTIGUEDAD",
            "PRIORIDAD_CPI",
            "PRIORIDAD_CONSUMO",
            "PRIORIDAD_ANTIGUEDAD",
            "PRIORIDAD_FINAL"
        },
        "DDEBF7",
        "1F4E78"
    ),
    (
        "ACCIONES OPERATIVAS",
        {
            "ININ",
            "NOTIFICAR TRASLADO",
            "NOTIFICAR SUSPENSIÓN",
            "NOTIFICAR CAMBIO",
            "BOLSA ATC",
            "BOLSA ININ",
            "PERDIDAS"
        },
        "D9E1F2",
        "203864"
    )
)

ANCHOS = {
    "CLIENTE": 14,
    "ESTADO_CLIENTE": 22,
    "ESTADO_SUMINISTRO": 24,
    "ZONA": 12,
    "CICLO": 10,
    "MUNICIPIO": 24,
    "AREA": 20,
    "UBICACION": 32,
    "NOMBRE": 35,
    "DIRECCION": 35,
    "BARRIO": 25,
    "RUTA": 14,
    "SECCION": 12,
    "TIPO DE FACTURA": 20,
    "MARCA_MEDIDOR": 20,
    "MODELO_MEDIDOR": 20,
    "SERIAL_MEDIDOR": 22,
    "MEDIDOR_ID": 16,
    "COMPONENTES": 18,
    "TIPO_MEDIDOR": 18,
    "FACTOR_MULTIPLICACION": 25,
    "TIPO_MEDIDA": 16,
    "NIVEL_TENSION": 20,
    "BICUERPO": 16,
    "TARIFA": 12,
    "D_TARIFA": 24,
    "CLASE_SERVICIO": 18,
    "D_CLASE_SERVICIO": 24,
    "ESTRATO": 12,
    "D_ESTRATO": 20,
    "PROMEDIO_FACTURADO": 25,
    "SOLUCION_CONSUMO": 22,
    "OBS_CRITICA": 35,
    "ROL_CRITICA": 20,
    "LECTURA": 18,
    "CANTIDAD_CPI": 16,
    "RANGO CANTIDAD CPI": 22,
    "SOLUCION_ANTERIOR": 22,
    "CONSUMO_PROMEDIO": 22,
    "RANGO CONSUMO PROMEDIO": 28,
    "NOTA_TERRENO": 40,
    "OBSERVACION_LECTURA": 25,
    "DESC_OBS_LECTURA": 35,
    "OBS_PREDIO": 16,
    "DESC_OBS_PREDIO": 35,
    "TOTAL_FACTURADO": 22,
    "PERIODICIDAD": 18,
    "ANTIGUEDAD_PAGO": 22,
    "RANGO_ANTIGUEDAD": 22,
    "CARTERA_VENCIDA": 22,
    "PRIORIDAD_FINAL": 20,
    "ININ": 12,
    "NOTIFICAR TRASLADO": 24,
    "NOTIFICAR SUSPENSIÓN": 26,
    "NOTIFICAR CAMBIO": 24,
    "BOLSA ATC": 16,
    "BOLSA ININ": 16,
    "PERDIDAS": 16
}

BLOQUE_POR_CAMPO = {
    campo: nombre
    for nombre, campos, fondo, texto in BLOQUES
    for campo in campos
}

ESTILOS_BLOQUE = {
    nombre: (
        PatternFill("solid", fgColor=fondo),
        Font(bold=True, color=texto, size=10)
    )
    for nombre, campos, fondo, texto in BLOQUES
}

ESTILOS_BLOQUE["OTROS DATOS"] = (
    PatternFill("solid", fgColor="E7E6E6"),
    Font(bold=True, color="404040", size=10)
)

ALINEACION_CENTRO = Alignment(
    horizontal="center",
    vertical="center"
)

ALINEACION_DERECHA = Alignment(
    horizontal="right",
    vertical="center"
)

ALINEACION_NORMAL = Alignment(
    vertical="center"
)

ALINEACION_ENCABEZADO = Alignment(
    horizontal="center",
    vertical="center",
    wrap_text=True
)

FORMATOS_FECHA = (
    "%d/%m/%Y",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d-%m-%Y",
    "%d-%m-%Y %H:%M:%S",
    "%Y/%m/%d",
    "%Y/%m/%d %H:%M:%S",
    "%Y%m%d",
    "%d-%b-%Y",
    "%d-%b-%y"
)

ORDINAL_MINIMO = date(1900, 1, 1).toordinal()
ORDINAL_MAXIMO = date(2100, 12, 31).toordinal()
DESFASE_JULIANO = 1721425


def log(msg, value=None, nivel="INFO"):
    marca = datetime.now().strftime("%H:%M:%S")

    detalle = (
        f" | {value}"
        if value is not None
        else ""
    )

    print(
        f"[{marca}] [{nivel:<5}] "
        f"{msg}{detalle}",
        flush=True
    )


def limpiar(valor):
    if isinstance(valor, str):
        valor = valor.strip()

        if valor.upper() in (
            "",
            "#N/D",
            "N/D",
            "NULL"
        ):
            return None

    return valor


def numero(valor):
    if valor is None:
        return None

    try:
        return float(
            str(valor).strip().replace(",", ".")
        )
    except (TypeError, ValueError):
        return None


def normalizar_fecha(valor):
    if valor is None:
        return None

    if isinstance(valor, datetime):
        return valor.date()

    if isinstance(valor, date):
        return valor

    texto = str(valor).strip()

    if not texto or texto.upper() in (
        "NULL",
        "N/D",
        "#N/D"
    ):
        return None

    try:
        return datetime.fromisoformat(texto).date()
    except ValueError:
        pass

    for formato in FORMATOS_FECHA:
        try:
            return datetime.strptime(
                texto,
                formato
            ).date()
        except ValueError:
            continue

    try:
        valor_num = Decimal(texto)

        if not valor_num.is_finite():
            return texto

        if valor_num == 0:
            return None

        if valor_num == int(valor_num):
            entero = int(valor_num)
            texto_entero = str(entero)

            if len(texto_entero) == 8:
                try:
                    return datetime.strptime(
                        texto_entero,
                        "%Y%m%d"
                    ).date()
                except ValueError:
                    pass

            ordinal = entero - DESFASE_JULIANO

            if ORDINAL_MINIMO <= ordinal <= ORDINAL_MAXIMO:
                return date.fromordinal(ordinal)

    except (ArithmeticError, ValueError, TypeError):
        pass

    return texto


def componentes(valor):
    if valor is None:
        return "No Aplica"

    valor = str(valor).strip()

    return {
        "1": "Monocuerpo",
        "2": "Bicuerpo"
    }.get(
        valor,
        valor or "No Aplica"
    )


def rango_cpi(valor):
    valor = numero(valor)

    if valor is None:
        return None

    if valor <= 0:
        return "Sin CPI"

    if valor <= 6:
        return "1 a 6"

    if valor <= 12:
        return "7 a 12"

    return ">12"


def rango_consumo(valor):
    valor = numero(valor)

    if valor is None:
        return None

    rangos = (
        (80, "0 a 80"),
        (120, "81 a 120"),
        (173, "121 a 173"),
        (300, "174 a 300"),
        (500, "301 a 500"),
        (1000, "501 a 1000")
    )

    for limite, etiqueta in rangos:
        if valor <= limite:
            return etiqueta

    return ">1000"


def rango_antiguedad(valor):
    valor = numero(valor)

    if valor is None:
        return None

    if valor == 0:
        return "AL DÍA"

    if valor <= 6:
        return "ENTRE 1 Y 6"

    return "MAYOR A 6"


def seccion(valor):
    if valor is None:
        return None

    return str(valor).strip()[3:6]


DERIVADOS = {
    "RANGO CANTIDAD CPI": (
        "CANTIDAD_CPI",
        rango_cpi
    ),
    "RANGO CONSUMO PROMEDIO": (
        "CONSUMO_PROMEDIO",
        rango_consumo
    ),
    "RANGO_ANTIGUEDAD": (
        "ANTIGUEDAD_PAGO",
        rango_antiguedad
    ),
    "SECCION": (
        "RUTA",
        seccion
    )
}


def preparar(columnas, filas):
    ini = time.perf_counter()

    columnas = [
        str(c).strip().upper()
        for c in columnas
    ]

    indices = {
        nombre: i
        for i, nombre in enumerate(columnas)
    }

    if len(indices) != len(columnas):
        raise ValueError(
            "Columnas duplicadas en la consulta SQL"
        )

    salida = list(COLUMNAS_REPORTE)
    campos_reporte = set(COLUMNAS_REPORTE)

    salida.extend(
        campo
        for campo in columnas
        if campo not in campos_reporte
    )

    proyeccion = []

    for campo in salida:
        if campo in indices:
            if campo.startswith("FECHA"):
                funcion = normalizar_fecha

            elif campo == "COMPONENTES":
                funcion = componentes

            else:
                funcion = None

            proyeccion.append(
                (
                    indices[campo],
                    funcion
                )
            )

        elif campo in DERIVADOS:
            campo_base, funcion = DERIVADOS[campo]

            proyeccion.append(
                (
                    indices.get(campo_base),
                    funcion
                )
            )

        else:
            proyeccion.append(
                (None, None)
            )

    datos = []
    fechas_no_reconocidas = {}
    total = len(filas)

    log(
        "PREPARACIÓN | INICIO",
        f"{total:,} registros | "
        f"{len(salida):,} columnas"
    )

    for i, fila in enumerate(filas, 1):
        limpia = [
            limpiar(valor)
            for valor in fila
        ]

        registro = []

        for campo, (posicion, funcion) in zip(
            salida,
            proyeccion
        ):
            valor = (
                limpia[posicion]
                if posicion is not None
                else None
            )

            if funcion is not None:
                valor = funcion(valor)

            if (
                campo.startswith("FECHA")
                and isinstance(valor, str)
            ):
                fechas_no_reconocidas[campo] = (
                    fechas_no_reconocidas.get(campo, 0) + 1
                )

            registro.append(valor)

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

    for campo, cantidad in fechas_no_reconocidas.items():
        log(
            "FECHAS NO RECONOCIDAS",
            f"{campo}: {cantidad:,}",
            nivel="WARN"
        )

    log(
        "PREPARACIÓN | COMPLETADA",
        f"{len(datos):,} registros | "
        f"{len(salida):,} columnas | "
        f"{time.perf_counter() - ini:.2f} s"
    )

    return salida, datos


def nombre_bloque(campo):
    return BLOQUE_POR_CAMPO.get(
        campo,
        "OTROS DATOS"
    )


def agrupar_encabezados(ws, columnas):
    inicio = 1

    grupos = groupby(
        columnas,
        key=nombre_bloque
    )

    for bloque, campos in grupos:
        cantidad = sum(
            1 for _ in campos
        )

        final = inicio + cantidad - 1

        ws.cell(
            row=1,
            column=inicio,
            value=bloque
        )

        if final > inicio:
            ws.merge_cells(
                start_row=1,
                start_column=inicio,
                end_row=1,
                end_column=final
            )

        inicio = final + 1

    for i, campo in enumerate(columnas, 1):
        ws.cell(
            row=2,
            column=i,
            value=campo
        )

        bloque = nombre_bloque(campo)
        fondo, fuente = ESTILOS_BLOQUE[bloque]

        for fila in (1, 2):
            celda = ws.cell(
                row=fila,
                column=i
            )

            celda.fill = fondo
            celda.font = fuente
            celda.alignment = ALINEACION_ENCABEZADO

    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 32


def ancho_columna(nombre):
    if nombre.startswith("FECHA"):
        return 20

    if nombre in ANCHOS:
        return ANCHOS[nombre]

    if nombre.startswith(
        (
            "OBSERVACION",
            "NOTA REVISION",
            "CLASIFICACIÓN"
        )
    ):
        return 38

    if nombre.startswith(
        (
            "TIPO_REVISION",
            "MOTIVO",
            "ESTADO REVISIÓN"
        )
    ):
        return 24

    if nombre.startswith("LECTURA"):
        return 18

    return max(
        16,
        len(nombre) + 3
    )


def formato_columna(nombre):
    if nombre.startswith("FECHA"):
        return "DD/MM/YYYY"

    if nombre == "CLIENTE":
        return "@"

    if nombre == "FACTOR_MULTIPLICACION":
        return "0.00"

    if nombre.startswith("PERCENTIL"):
        return "0.00"

    if nombre in (
        "CONSUMO_PROMEDIO",
        "TOTAL_FACTURADO",
        "CARTERA_VENCIDA"
    ):
        return "#,##0.00"

    if nombre in (
        "MEDIDOR_ID",
        "CANTIDAD_CPI",
        "ANTIGUEDAD_PAGO",
        "LECTURA",
        "LECTURA ROC",
        "LECTURA ROL"
    ):
        return "#,##0"

    return "General"


def alineacion_columna(nombre):
    if nombre.startswith("FECHA"):
        return ALINEACION_CENTRO

    if nombre in (
        "CLIENTE",
        "CICLO",
        "BICUERPO",
        "ININ",
        "PRIORIDAD_FINAL",
        "NOTIFICAR TRASLADO",
        "NOTIFICAR SUSPENSIÓN",
        "NOTIFICAR CAMBIO",
        "BOLSA ATC",
        "BOLSA ININ",
        "PERDIDAS"
    ):
        return ALINEACION_CENTRO

    if nombre == "OBSERVACION_LECTURA":
        return ALINEACION_DERECHA

    return ALINEACION_NORMAL


def crear_tabla(ws, nombre, referencia):
    tabla = Table(
        displayName=nombre,
        ref=referencia
    )

    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium4",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    ws.add_table(tabla)


def aplicar_formato(ws, columnas):
    ini = time.perf_counter()

    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.tabColor = "00843D"
    ws.sheet_format.defaultRowHeight = 18

    indices = {
        campo: i
        for i, campo in enumerate(columnas, 1)
    }

    for i, campo in enumerate(columnas, 1):
        letra = get_column_letter(i)
        dimension = ws.column_dimensions[letra]

        dimension.width = ancho_columna(campo)

        if (
            campo.startswith("PERCENTIL")
            or (
                campo.startswith("PRIORIDAD_")
                and campo != "PRIORIDAD_FINAL"
            )
        ):
            dimension.hidden = True

    if ws.max_row >= 3:
        ultima_columna = get_column_letter(
            len(columnas)
        )

        crear_tabla(
            ws,
            "ReporteCPI",
            f"A2:{ultima_columna}{ws.max_row}"
        )

        prioridad = indices.get(
            "PRIORIDAD_FINAL"
        )

        if prioridad:
            letra = get_column_letter(prioridad)

            rango = (
                f"{letra}3:"
                f"{letra}{ws.max_row}"
            )

            colores = (
                ("ALTA", "F4CCCC"),
                ("MEDIA", "FFF2CC"),
                ("BAJA", "D9EAD3")
            )

            for valor, color in colores:
                ws.conditional_formatting.add(
                    rango,
                    FormulaRule(
                        formula=[
                            f'${letra}3="{valor}"'
                        ],
                        fill=PatternFill(
                            "solid",
                            fgColor=color
                        )
                    )
                )

    ws.print_title_rows = "1:2"

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    log(
        "FORMATO EXCEL | COMPLETADO",
        f"{time.perf_counter() - ini:.2f} s"
    )


def escribir_datos(ws, columnas, filas):
    ini = time.perf_counter()

    total = len(filas)

    if total > 1048574:
        raise ValueError(
            "La cantidad de registros supera "
            "el límite de filas de Excel"
        )

    formatos = [
        formato_columna(campo)
        for campo in columnas
    ]

    alineaciones = [
        alineacion_columna(campo)
        for campo in columnas
    ]

    indice_cliente = (
        columnas.index("CLIENTE")
        if "CLIENTE" in columnas
        else -1
    )

    configuracion = tuple(
        zip(
            formatos,
            alineaciones
        )
    )

    log(
        "ESCRITURA EXCEL | INICIO",
        f"{total:,} registros | "
        f"{len(columnas):,} columnas"
    )

    for i, fila in enumerate(filas, 1):
        numero_fila = i + 2

        for j, (valor, estilo) in enumerate(
            zip(fila, configuracion),
            1
        ):
            formato, alineacion = estilo

            if j - 1 == indice_cliente:
                if valor is not None:
                    valor = str(valor)

            celda = ws.cell(
                row=numero_fila,
                column=j,
                value=valor
            )

            if isinstance(valor, str):
                celda.data_type = "s"

            celda.number_format = formato
            celda.alignment = alineacion

        if (
            i <= 3
            or i % LOG_CADA == 0
            or i == total
        ):
            porcentaje = (
                i / total * 100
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
        f"{time.perf_counter() - ini:.2f} s"
    )


def crear_hoja_inin(wb):
    ws = wb.create_sheet("ININ")

    ws.append(
        ["CICLO", "APLICA"]
    )

    for ciclo in CICLOS_ININ:
        ws.append(
            [ciclo, "SI"]
        )

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "00843D"

    fondo = PatternFill(
        "solid",
        fgColor="00843D"
    )

    fuente = Font(
        bold=True,
        color="FFFFFF",
        size=10
    )

    for celda in ws[1]:
        celda.fill = fondo
        celda.font = fuente
        celda.alignment = ALINEACION_CENTRO

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 14

    for fila in ws.iter_rows(
        min_row=2,
        max_col=2
    ):
        for celda in fila:
            celda.alignment = ALINEACION_CENTRO

    crear_tabla(
        ws,
        "TablaININ",
        f"A1:B{ws.max_row}"
    )


def validar_archivo(ruta, total, columnas):
    ini = time.perf_counter()

    log("VALIDANDO ARCHIVO")

    prueba = load_workbook(
        ruta,
        read_only=True,
        data_only=False
    )

    try:
        hojas = prueba.sheetnames

        if hojas != ["Reporte CPI", "ININ"]:
            raise RuntimeError(
                f"Estructura inesperada: {hojas}"
            )

        ws = prueba["Reporte CPI"]

        if ws.max_row != total + 2:
            raise RuntimeError(
                "Cantidad de filas incorrecta: "
                f"{ws.max_row}"
            )

        if ws.max_column != len(columnas):
            raise RuntimeError(
                "Cantidad de columnas incorrecta: "
                f"{ws.max_column}"
            )

        encabezados = list(
            next(
                ws.iter_rows(
                    min_row=2,
                    max_row=2,
                    values_only=True
                )
            )
        )

        if encabezados != columnas:
            raise RuntimeError(
                "Los encabezados no coinciden "
                "con la estructura del reporte"
            )

    finally:
        prueba.close()

    log(
        "ARCHIVO | VALIDADO",
        f"hojas={hojas} | "
        f"{time.perf_counter() - ini:.2f} s"
    )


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

    columnas, datos = preparar(
        columnas,
        filas
    )

    total = len(datos)

    wb = Workbook()

    ws = wb.active
    ws.title = "Reporte CPI"

    try:
        agrupar_encabezados(
            ws,
            columnas
        )

        escribir_datos(
            ws,
            columnas,
            datos
        )

        del datos

        aplicar_formato(
            ws,
            columnas
        )

        crear_hoja_inin(wb)

        log("GUARDANDO ARCHIVO")

        ini_guardado = time.perf_counter()

        wb.save(ruta)

        log(
            "ARCHIVO | GUARDADO",
            f"{time.perf_counter() - ini_guardado:.2f} s"
        )

    finally:
        wb.close()

    validar_archivo(
        ruta,
        total,
        columnas
    )

    tamano_mb = (
        ruta.stat().st_size / 1024 / 1024
    )

    log(
        "EXPORTACIÓN EXCEL | COMPLETADA",
        f"{ruta} | "
        f"{tamano_mb:.2f} MB | "
        f"{time.perf_counter() - ini:.2f} s"
    )

    return ruta