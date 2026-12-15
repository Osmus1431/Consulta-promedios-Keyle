import json
import time
from datetime import datetime
from pathlib import Path
import oracledb
from Export import exportar

BASE = Path(__file__).resolve().parent
SQL_FILE = BASE / "Consulta.sql"
CRED_FILE = BASE / "credenciales.json"
SALIDA = BASE / "Reportes"

ARRAYSIZE = 5000
PREFETCH = 5000
LOG_CADA = 5000

def log(msg, value=None, nivel="INFO"):
    """Emite una línea de log uniforme, con hora, nivel y detalle opcional."""
    marca = datetime.now().strftime("%H:%M:%S")
    detalle = f" | {value}" if value is not None else ""
    print(f"[{marca}] [{nivel:<5}] {msg}{detalle}", flush=True)


def cargar_credenciales():
    ini = time.perf_counter()

    if not CRED_FILE.exists():
        raise FileNotFoundError(f"No existe: {CRED_FILE}")

    datos = json.loads(
        CRED_FILE.read_text(encoding="utf-8")
    )

    claves = (
        "DB_USER",
        "DB_PASSWORD",
        "DB_HOST",
        "DB_PORT",
        "DB_SID",
    )

    faltantes = [
        k for k in claves
        if datos.get(k) in ("", None)
    ]

    if faltantes:
        raise ValueError(
            f"Faltan credenciales: {', '.join(faltantes)}"
        )

    log(
        "CREDENCIALES CARGADAS",
        f"{time.perf_counter() - ini:.2f} s"
    )

    return datos


def cargar_sql():
    ini = time.perf_counter()

    if not SQL_FILE.exists():
        raise FileNotFoundError(f"No existe: {SQL_FILE}")

    log("CARGANDO CONSULTA", SQL_FILE)

    sql = SQL_FILE.read_text(
        encoding="utf-8-sig"
    ).strip().rstrip(";").strip()

    log(
        "SQL CARGADO",
        f"{len(sql):,} caracteres | "
        f"{time.perf_counter() - ini:.2f} s"
    )

    return sql


def conectar():
    ini = time.perf_counter()

    credenciales = cargar_credenciales()

    dsn = oracledb.makedsn(
        credenciales["DB_HOST"],
        int(credenciales["DB_PORT"]),
        sid=credenciales["DB_SID"]
    )

    log(
        "CONECTANDO A ORACLE",
        f'{credenciales["DB_HOST"]}:'
        f'{credenciales["DB_PORT"]}/'
        f'{credenciales["DB_SID"]}'
    )

    con = oracledb.connect(
        user=credenciales["DB_USER"],
        password=credenciales["DB_PASSWORD"],
        dsn=dsn
    )

    log(
        "CONEXIÓN ESTABLECIDA",
        f"{time.perf_counter() - ini:.2f} s"
    )

    return con



def ejecutar(con, sql):
    ini_total = time.perf_counter()

    cur = con.cursor()
    cur.arraysize = ARRAYSIZE
    cur.prefetchrows = PREFETCH

    log(
        "INICIO EJECUCIÓN SQL",
        f"arraysize={ARRAYSIZE:,} | "
        f"prefetchrows={PREFETCH:,}"
    )

    ini_execute = time.perf_counter()

    cur.execute(sql)

    tiempo_execute = time.perf_counter() - ini_execute

    columnas = [
        d[0]
        for d in cur.description
    ]

    log(
        "SQL EJECUTADO",
        f"{len(columnas):,} columnas | "
        f"execute={tiempo_execute:.2f} s"
    )

    filas = []
    total_filas = 0
    lote_num = 0
    ini_fetch = time.perf_counter()

    while True:
        lote = cur.fetchmany(ARRAYSIZE)

        if not lote:
            break

        lote_num += 1
        filas.extend(lote)
        total_filas += len(lote)

        if (
            lote_num <= 3
            or total_filas % LOG_CADA == 0
            or len(lote) < ARRAYSIZE
        ):
            tiempo_fetch = time.perf_counter() - ini_fetch

            velocidad = (
                total_filas / tiempo_fetch
                if tiempo_fetch > 0
                else 0
            )

            log(
                "PROGRESO EXTRACCIÓN",
                f"lote={lote_num:,} | "
                f"lote_actual={len(lote):,} | "
                f"acumulado={total_filas:,} | "
                f"velocidad={velocidad:,.0f} reg/s"
            )

    tiempo_fetch = time.perf_counter() - ini_fetch

    cur.close()

    velocidad = (
        total_filas / tiempo_fetch
        if tiempo_fetch > 0
        else 0
    )

    log(
        "EXTRACCIÓN FINALIZADA",
        f"{total_filas:,} registros | "
        f"{tiempo_fetch:.2f} s | "
        f"{velocidad:,.0f} reg/s"
    )

    log(
        "SQL FINALIZADO",
        f"{time.perf_counter() - ini_total:.2f} s"
    )

    return columnas, filas


def main():
    total = time.perf_counter()

    print()
    print("=" * 100)
    print("                 REPORTE CPI | PROCESO DE EXTRACCIÓN")
    print(
        f"Inicio: "
        f"{datetime.now():%Y-%m-%d %H:%M:%S}"
    )
    print("=" * 100)

    con = None

    try:
        log("ETAPA 1/5 - CARGA SQL")
        sql = cargar_sql()

        log("ETAPA 2/5 - CONEXIÓN ORACLE")
        con = conectar()
        log("ETAPA 3/4 - EJECUCIÓN SQL")
        columnas, filas = ejecutar(
            con,
            sql
        )

        con.close()
        con = None

        log("CONEXIÓN CERRADA")

        log(
            "RESULTADO SQL",
            f"{len(filas):,} registros | "
            f"{len(columnas):,} columnas"
        )

        log("ETAPA 4/4 - EXPORTACIÓN")
        ruta = exportar(
            columnas,
            filas
        )

        tiempo_total = (
            time.perf_counter() - total
        )

        print()
        print("=" * 100)
        print("REPORTE CPI | PROCESO FINALIZADO CORRECTAMENTE")
        print("=" * 100)
        print(
            f"Registros : {len(filas):,}"
        )
        print(
            f"Columnas  : {len(columnas):,}"
        )
        print(
            f"Archivo   : {ruta}"
        )
        print(
            f"Tiempo    : {tiempo_total:.2f} s"
        )
        print("=" * 100)

    except Exception as e:
        if con:
            try:
                con.close()
            except Exception:
                pass
            log(
                "CONEXIÓN CERRADA POR ERROR")
        print()
        print("=" * 100)
        print("REPORTE CPI | PROCESO INTERRUMPIDO")
        print("=" * 100)
        print(
            f"Tipo      : {type(e).__name__}"
        )
        print(
            f"Mensaje   : {e}"
        )
        print(
            f"Tiempo    : "
            f"{time.perf_counter() - total:.2f} s"
        )
        print("=" * 100)
        raise

if __name__ == "__main__":
    main()
