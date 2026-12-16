WITH
parametros AS (
    SELECT
        TRUNC(SYSDATE, 'MM') AS inicio_mes,
        TRUNC(SYSDATE) + 1 AS fecha_corte,
        TO_NUMBER(TO_CHAR(TRUNC(SYSDATE, 'MM'), 'J')) AS inicio_juliano,
        TO_NUMBER(TO_CHAR(TRUNC(SYSDATE) + 1, 'J')) AS corte_juliano,
        TO_NUMBER(
            TO_CHAR(
                ADD_MONTHS(TRUNC(SYSDATE, 'MM'), -35),
                'J'
            )
        ) AS inicio_historico,
        TO_NUMBER(
            TO_CHAR(
                ADD_MONTHS(TRUNC(SYSDATE, 'MM'), -11),
                'J'
            )
        ) AS inicio_facturacion
    FROM DUAL
),

lectura_actual AS (
    SELECT /*+ MATERIALIZE */
        vl.cliente_id,
        'CPI' AS solucion_consumo,
        MAX(vl.promedio) KEEP (
            DENSE_RANK FIRST ORDER BY
                vl.mes_ano DESC,
                vl.medidor_id DESC
        ) AS promedio,
        MAX(vl.observacion) KEEP (
            DENSE_RANK FIRST ORDER BY
                vl.mes_ano DESC,
                vl.medidor_id DESC
        ) AS observacion,
        MAX(vl.tipo_lectura) KEEP (
            DENSE_RANK FIRST ORDER BY
                vl.mes_ano DESC,
                vl.medidor_id DESC
        ) AS tipo_lectura
    FROM SAC.V_LECTURAS vl
    CROSS JOIN parametros pa
    WHERE vl.mes_ano >= pa.inicio_mes
      AND vl.mes_ano < pa.fecha_corte
      AND vl.solucion_consumo = 'CPI'
      AND vl.tipo_lectura LIKE 'A%'
      AND NOT EXISTS (
          SELECT 1
          FROM SAC.MEDIDORES mr
          WHERE mr.medidor_id = vl.medidor_id
            AND mr.estado = 'R'
      )
    GROUP BY vl.cliente_id
),

cpi_mes_ordenado AS (
    SELECT
        cl.cliente_id,
        cl.fecha_lectura,
        cl.obs_predio,
        cl.solucion_consumo,
        ROW_NUMBER() OVER (
            PARTITION BY cl.cliente_id
            ORDER BY
                cl.fecha_lectura DESC,
                cl.ROWID DESC
        ) AS rn
    FROM SAC.CLI_LECTURAS cl
    JOIN lectura_actual la
      ON la.cliente_id = cl.cliente_id
    CROSS JOIN parametros pa
    WHERE cl.fecha_lectura >= pa.inicio_juliano
      AND cl.fecha_lectura < pa.corte_juliano
      AND cl.tipo_lectura LIKE 'A%'
),

cpi_mes AS (
    SELECT /*+ MATERIALIZE */
        cliente_id,
        fecha_lectura AS fecha_cpi_juliana,
        TO_DATE(TO_CHAR(fecha_lectura), 'J') AS fecha_cpi,
        obs_predio AS clave_hija
    FROM cpi_mes_ordenado
    WHERE rn = 1
      AND solucion_consumo = 'CPI'
),

clientes_candidatos AS (
    SELECT /*+ MATERIALIZE */
        c.cliente_id,
        c.ruta_lectura,
        c.antiguedad_saldo,
        c.saldo_actual,
        c.estado_facturacion,
        v.d_estado_cliente,
        v.d_estado_suministro,
        v.zona,
        v.ciclo,
        v.d_municipio,
        v.d_codigo_area,
        v.direccion,
        v.nombre,
        v.d_barrio,
        v.d_ciclo,
        v.periodicidad_char,
        v.tarifa,
        v.d_tarifa,
        v.clase_servicio,
        v.d_clase_servicio,
        v.estrato,
        v.d_estrato,
        la.solucion_consumo,
        la.promedio,
        la.observacion,
        la.tipo_lectura,
        cm.fecha_cpi_juliana,
        cm.fecha_cpi,
        cm.clave_hija
    FROM cpi_mes cm
    JOIN lectura_actual la
      ON la.cliente_id = cm.cliente_id
    JOIN SAC.CLIENTES c
      ON c.cliente_id = cm.cliente_id
    JOIN SAC.V_DATBAS_CLIENTES v
      ON v.cliente_id = c.cliente_id
    WHERE v.d_estado_cliente = 'Activo'
),

historico_cpi_ordenado AS (
    SELECT
        cl.cliente_id,
        cl.fecha_lectura,
        cl.solucion_consumo,
        ROW_NUMBER() OVER (
            PARTITION BY cl.cliente_id
            ORDER BY
                cl.fecha_lectura DESC,
                cl.ROWID DESC
        ) AS rn
    FROM SAC.CLI_LECTURAS cl
    JOIN clientes_candidatos cb
      ON cb.cliente_id = cl.cliente_id
    CROSS JOIN parametros pa
    WHERE cl.tipo_lectura LIKE 'A%'
      AND cl.fecha_lectura >= pa.inicio_historico
      AND cl.fecha_lectura <= cb.fecha_cpi_juliana
),

historico_cpi AS (
    SELECT
        cliente_id,
        NVL(
            MIN(
                CASE
                    WHEN solucion_consumo IS NULL
                      OR solucion_consumo <> 'CPI'
                    THEN rn
                END
            ) - 1,
            COUNT(*)
        ) AS cantidad_cpi,
        MAX(
            CASE
                WHEN rn = 2 THEN solucion_consumo
            END
        ) AS solucion_anterior
    FROM historico_cpi_ordenado
    GROUP BY cliente_id
),

clientes_base AS (
    SELECT /*+ MATERIALIZE */
        cc.*,
        hc.cantidad_cpi,
        hc.solucion_anterior
    FROM clientes_candidatos cc
    JOIN historico_cpi hc
      ON hc.cliente_id = cc.cliente_id
    WHERE hc.cantidad_cpi > 0
      AND (
          NVL(cc.estado_facturacion, -1) <> 2
          OR (
              cc.estado_facturacion = 2
              AND hc.solucion_anterior = 'CPI'
          )
      )
),

facturacion_base AS (
    SELECT
        cf.cliente_id,
        TO_DATE(
            TO_CHAR(MAX(cf.fecha_facturacion)),
            'J'
        ) AS fecha_facturacion
    FROM SAC.CLI_FACTURACION cf
    JOIN clientes_base cb
      ON cb.cliente_id = cf.cliente_id
    CROSS JOIN parametros pa
    WHERE cf.fecha_facturacion > 0
      AND cf.fecha_facturacion >= pa.inicio_facturacion
      AND cf.fecha_facturacion < pa.corte_juliano
    GROUP BY cf.cliente_id
),

medidores_ordenados AS (
    SELECT
        m.cliente_id,
        m.marca_medidor,
        m.modelo_medidor,
        m.numero_medidor,
        m.medidor_id,
        m.componentes,
        m.tipo_medidor,
        m.factor_multiplicacion,
        ROW_NUMBER() OVER (
            PARTITION BY m.cliente_id
            ORDER BY
                m.fecha_ult_instala DESC NULLS LAST,
                m.medidor_id DESC
        ) AS rn
    FROM SAC.VM_CLI_MEDIDOR m
    JOIN clientes_base cb
      ON cb.cliente_id = m.cliente_id
),

medidor_actual AS (
    SELECT
        cliente_id,
        marca_medidor,
        modelo_medidor,
        numero_medidor,
        medidor_id,
        componentes,
        tipo_medidor,
        factor_multiplicacion
    FROM medidores_ordenados
    WHERE rn = 1
),

revisiones_ordenadas AS (
    SELECT
        r.cliente_id,
        r.tipo,
        r.fecha_revision,
        r.motivo,
        r.estado,
        r.glosa,
        ROW_NUMBER() OVER (
            PARTITION BY r.cliente_id
            ORDER BY
                r.fecha_revision DESC NULLS LAST,
                r.fecha_sistema DESC NULLS LAST,
                r.numero_revision DESC
        ) AS rn
    FROM SAC.REVISIONES r
    JOIN clientes_base cb
      ON cb.cliente_id = r.cliente_id
    WHERE r.tipo IN (3, 9, 700)
      AND r.motivo IN (
          1, 2, 4, 5, 6, 15,
          33, 37, 43, 71
      )
      AND r.cliente_id IS NOT NULL
),

revision_actual AS (
    SELECT
        cliente_id,
        tipo,
        fecha_revision,
        motivo AS motivo_revision,
        estado AS estado_revision,
        glosa AS comentario_revision
    FROM revisiones_ordenadas
    WHERE rn = 1
),

procesos_base AS (
    SELECT
        p.cliente_id,
        CASE
            WHEN REGEXP_LIKE(
                TRIM(TO_CHAR(p.proceso)),
                '^29[0-9]{2}$'
            )
            THEN '29'
            ELSE TRIM(TO_CHAR(p.proceso))
        END AS proceso,
        p.numero_proceso,
        p.fecha_sol,
        p.fecha_fin
    FROM SAC.PROCESOS p
    JOIN clientes_base cb
      ON cb.cliente_id = p.cliente_id
    WHERE (
        p.proceso IN (
            '2273',
            '2274',
            '2275',
            '2261',
            '2263'
        )
        OR REGEXP_LIKE(
            TRIM(TO_CHAR(p.proceso)),
            '^29[0-9]{2}$'
        )
    )
),

procesos_ordenados AS (
    SELECT
        p.cliente_id,
        p.proceso,
        p.numero_proceso,
        p.fecha_sol,
        p.fecha_fin,
        ROW_NUMBER() OVER (
            PARTITION BY
                p.cliente_id,
                p.proceso
            ORDER BY
                p.fecha_fin DESC NULLS LAST,
                p.fecha_sol DESC NULLS LAST,
                p.numero_proceso DESC
        ) AS rn
    FROM procesos_base p
),

procesos_resumen AS (
    SELECT
        cliente_id,
        MAX(
            CASE WHEN proceso = '2273'
                 THEN fecha_fin END
        ) AS fecha_proceso_2273,
        MAX(
            CASE WHEN proceso = '2274'
                 THEN fecha_fin END
        ) AS fecha_proceso_2274,
        MAX(
            CASE WHEN proceso = '2275'
                 THEN fecha_fin END
        ) AS fecha_proceso_2275,
        MAX(
            CASE WHEN proceso = '2261'
                 THEN fecha_fin END
        ) AS fecha_proceso_2261,
        MAX(
            CASE WHEN proceso = '2263'
                 THEN fecha_fin END
        ) AS fecha_proceso_2263,
        MAX(
            CASE WHEN proceso = '29'
                 THEN fecha_fin END
        ) AS fecha_proceso_29
    FROM procesos_ordenados
    WHERE rn = 1
    GROUP BY cliente_id
),

pagos AS (
    SELECT
        p.cliente_id,
        TO_DATE(
            TO_CHAR(MAX(p.fecha_pago)),
            'J'
        ) AS fecha_ultimo_pago
    FROM SAC.CLI_PAGOS p
    JOIN clientes_base cb
      ON cb.cliente_id = p.cliente_id
    WHERE p.fecha_pago > 0
    GROUP BY p.cliente_id
),

nota_terreno AS (
    SELECT
        sl.cliente_id,
        MAX(sl.obs_texto) AS nota_terreno
    FROM (
        SELECT
            CASE
                WHEN REGEXP_LIKE(
                    s.nrosuscripcion,
                    '^[0-9]+$'
                )
                THEN TO_NUMBER(s.nrosuscripcion)
            END AS cliente_id,
            s.obs_texto
        FROM SIRIUS.SIRIUS_LECTURAS_BK s
        WHERE s.ano = EXTRACT(YEAR FROM SYSDATE)
          AND s.mes = EXTRACT(MONTH FROM SYSDATE)
    ) sl
    JOIN clientes_base cb
      ON cb.cliente_id = sl.cliente_id
    GROUP BY sl.cliente_id
),

observaciones_lectura AS (
    SELECT
        codigo_car,
        MAX(descripcion) AS descripcion
    FROM SAC.V_MULTITABLA_SAC
    WHERE tabla = 'CLLEC'
    GROUP BY codigo_car
),

base_reporte AS (
    SELECT
        c.cliente_id AS cliente,
        c.d_estado_cliente AS estado_cliente,
        c.d_estado_suministro AS estado_suministro,
        c.zona,
        c.ciclo,
        c.d_municipio AS municipio,
        c.d_codigo_area AS area,
        c.direccion AS ubicacion,
        c.nombre,
        c.d_barrio AS barrio,
        c.ruta_lectura AS ruta,

        CASE
            WHEN UPPER(NVL(c.d_ciclo, ' '))
                 LIKE '%FACTURACION EN SITIO%'
            THEN 'FENS'
            ELSE 'ESTANDAR'
        END AS tipo_factura,

        m.marca_medidor,
        m.modelo_medidor,
        m.numero_medidor AS serial_medidor,
        m.medidor_id,

        CASE TO_CHAR(m.componentes)
            WHEN '1' THEN 'Monocuerpo'
            WHEN '2' THEN 'Bicuerpo'
            ELSE NVL(
                TO_CHAR(m.componentes),
                'No Aplica'
            )
        END AS componentes,

        m.tipo_medidor,
        m.factor_multiplicacion,
        c.tipo_lectura AS tipo_medida,

        CASE
            WHEN UPPER(TRIM(m.marca_medidor)) IN (
                'ELSTER',
                'EXCELEC',
                'HEXING',
                'INHEMETER',
                'NANSEN'
            )
             AND TO_CHAR(m.componentes) = '2'
            THEN 'Bicuerpo'
            ELSE 'No aplica'
        END AS bicuerpo,

        c.tarifa,
        c.d_tarifa,
        c.clase_servicio,
        c.d_clase_servicio,
        c.estrato,
        c.d_estrato,
        c.solucion_consumo,
        c.fecha_cpi,
        c.cantidad_cpi,
        c.solucion_anterior,
        c.promedio AS consumo_promedio,
        nt.nota_terreno,
        c.observacion AS observacion_lectura,
        ol.descripcion AS desc_obs_lectura,
        c.clave_hija,
        fb.fecha_facturacion,
        c.periodicidad_char AS periodicidad,
        c.antiguedad_saldo AS antiguedad_pago,
        pg.fecha_ultimo_pago,
        c.saldo_actual AS cartera_vencida,

        pr.fecha_proceso_2273,
        pr.fecha_proceso_2274,
        pr.fecha_proceso_2275,
        pr.fecha_proceso_29,
        pr.fecha_proceso_2261,
        pr.fecha_proceso_2263,

        CASE r.tipo
            WHEN 9 THEN
                '09 - NORMALIZACIÓN (ATC y Pérdidas)'
            WHEN 700 THEN
                '700 - NORMALIZACIÓN AOC'
            WHEN 3 THEN
                '3 - COMERCIAL'
        END AS tipo_revision,

        r.fecha_revision,
        r.motivo_revision,
        r.estado_revision,
        r.comentario_revision

    FROM clientes_base c
    LEFT JOIN medidor_actual m
      ON m.cliente_id = c.cliente_id
    LEFT JOIN facturacion_base fb
      ON fb.cliente_id = c.cliente_id
    LEFT JOIN nota_terreno nt
      ON nt.cliente_id = c.cliente_id
    LEFT JOIN observaciones_lectura ol
      ON ol.codigo_car = c.observacion
    LEFT JOIN pagos pg
      ON pg.cliente_id = c.cliente_id
    LEFT JOIN procesos_resumen pr
      ON pr.cliente_id = c.cliente_id
    LEFT JOIN revision_actual r
      ON r.cliente_id = c.cliente_id
),

percentiles AS (
    SELECT
        b.*,
        PERCENT_RANK() OVER (
            ORDER BY b.cantidad_cpi
        ) AS percentil_cpi,
        PERCENT_RANK() OVER (
            ORDER BY b.consumo_promedio
        ) AS percentil_consumo,
        PERCENT_RANK() OVER (
            ORDER BY b.antiguedad_pago DESC
        ) AS percentil_antiguedad
    FROM base_reporte b
),

clasificacion_base AS (
    SELECT
        p.*,

        CASE
            WHEN p.cantidad_cpi = 1 THEN 1
            WHEN p.cantidad_cpi BETWEEN 2 AND 6 THEN 2
            ELSE 3
        END AS nivel_cpi,

        CASE
            WHEN p.consumo_promedio < 130 THEN 1
            WHEN p.consumo_promedio <= 300 THEN 2
            ELSE 3
        END AS nivel_consumo,

        CASE
            WHEN p.antiguedad_pago > 6 THEN 1
            WHEN p.antiguedad_pago BETWEEN 3 AND 6 THEN 2
            WHEN p.antiguedad_pago < 3 THEN 3
            ELSE 1
        END AS nivel_antiguedad,

        CASE
            WHEN p.percentil_cpi <= 0.333333 THEN 1
            WHEN p.percentil_cpi <= 0.666666 THEN 2
            ELSE 3
        END AS nivel_percentil_cpi,

        CASE
            WHEN p.percentil_consumo <= 0.333333 THEN 1
            WHEN p.percentil_consumo <= 0.666666 THEN 2
            ELSE 3
        END AS nivel_percentil_consumo,

        CASE
            WHEN p.percentil_antiguedad <= 0.333333 THEN 1
            WHEN p.percentil_antiguedad <= 0.666666 THEN 2
            ELSE 3
        END AS nivel_percentil_antiguedad

    FROM percentiles p
),

clasificacion AS (
    SELECT
        c.*,
        GREATEST(
            c.nivel_cpi,
            c.nivel_consumo,
            c.nivel_antiguedad,
            c.nivel_percentil_cpi,
            c.nivel_percentil_consumo,
            c.nivel_percentil_antiguedad
        ) AS nivel_prioridad
    FROM clasificacion_base c
),

reglas_inin AS (
    SELECT
        c.*,

        CASE
            WHEN c.ciclo IN (
                132, 133, 139, 240, 241,
                386, 388, 389, 401, 402,
                404, 432, 433, 434, 435,
                436, 438, 439, 541, 542,
                543, 544, 545, 546, 547,
                548, 549, 550, 551, 552,
                474, 440, 441, 442, 475,
                476, 477, 478
            )
            THEN 'SI'
            ELSE 'NO'
        END AS inin

    FROM clasificacion c
),

reglas_base AS (
    SELECT
        c.*,

        CASE
            WHEN NVL(c.clase_servicio, -1)
                 NOT IN (4, 6, 8)
             AND UPPER(c.estado_suministro) =
                 'CON SUMINISTRO'
             AND UPPER(c.desc_obs_lectura) =
                 'IMPOSIBILIDAD DE ACCESO'
             AND c.cantidad_cpi > 3
             AND NVL(c.clave_hija, ' ')
                 NOT IN ('R8', 'R9')
            THEN 'SI'
            ELSE 'NO'
        END AS notificar_traslado,

        CASE
            WHEN UPPER(c.desc_obs_lectura) IN (
                'DESTRUIDO',
                'MEDIDOR DIGITAL',
                'FRAUDE',
                'DIRECTA',
                'PARADO O DAÑADO',
                'REGISTRO DEVOLVIENDO',
                'VOLTEADO'
            )
             AND c.cantidad_cpi > 2
             AND NVL(c.clave_hija, ' ')
                 NOT IN ('R8', 'R9')
            THEN 'SI'
            ELSE 'NO'
        END AS notificar_cambio,

        CASE
            WHEN c.inin = 'NO'
             AND UPPER(c.estado_suministro) =
                 'CON SUMINISTRO'
             AND NVL(c.zona, -1) <> 4
             AND UPPER(c.area) = 'URBANO'
             AND c.antiguedad_pago < 6
             AND c.factor_multiplicacion = 1
             AND UPPER(c.desc_obs_lectura) IN (
                'DESTRUIDO',
                'MEDIDOR DIGITAL',
                'FRAUDE',
                'DIRECTA',
                'PARADO O DAÑADO',
                'REGISTRO DEVOLVIENDO',
                'VOLTEADO'
             )
             AND c.cantidad_cpi > 2
             AND NVL(c.clave_hija, ' ')
                 NOT IN ('R8', 'R9')
            THEN 'SI'
            ELSE 'NO'
        END AS bolsa_atc,

        CASE
            WHEN NVL(c.tipo_revision, ' ') <>
                 '700 - NORMALIZACIÓN AOC'
             AND c.inin = 'SI'
             AND UPPER(c.estado_suministro) =
                 'CON SUMINISTRO'
             AND c.antiguedad_pago < 6
             AND c.factor_multiplicacion = 1
             AND UPPER(c.desc_obs_lectura) IN (
                'DESTRUIDO',
                'MEDIDOR DIGITAL',
                'FRAUDE',
                'PARADO O DAÑADO',
                'DIRECTO',
                'REGISTRO DEVOLVIENDO',
                'VOLTEADO'
             )
             AND c.cantidad_cpi > 2
             AND NVL(c.clave_hija, ' ')
                 NOT IN ('R8', 'R9')
            THEN 'SI'
            ELSE 'NO'
        END AS bolsa_inin

    FROM reglas_inin c
),

reglas_final AS (
    SELECT
        rb.*,
        rb.notificar_traslado AS notificar_suspension,

        CASE
            WHEN UPPER(rb.estado_suministro) =
                 'CON SUMINISTRO'
             AND rb.notificar_cambio = 'SI'
             AND rb.bolsa_atc = 'NO'
             AND rb.bolsa_inin = 'NO'
             AND NVL(rb.tipo_revision, ' ') <>
                 '700 - NORMALIZACIÓN AOC'
            THEN 'SI'
            ELSE 'NO'
        END AS perdidas

    FROM reglas_base rb
)

SELECT
    cliente,
    estado_cliente,
    estado_suministro,
    zona,
    ciclo,
    municipio,
    area,
    ubicacion,
    nombre,
    CAST(NULL AS VARCHAR2(4000)) AS direccion,
    barrio,
    ruta,
    tipo_factura AS "TIPO DE FACTURA",
    marca_medidor,
    modelo_medidor,
    serial_medidor,
    medidor_id,
    componentes,
    tipo_medidor,
    factor_multiplicacion,
    tipo_medida,
    CAST(NULL AS VARCHAR2(100)) AS nivel_tension,
    bicuerpo,
    tarifa,
    d_tarifa,
    clase_servicio,
    d_clase_servicio,
    estrato,
    d_estrato,
    CAST(NULL AS VARCHAR2(30)) AS promedio_facturado,
    solucion_consumo,
    CAST(NULL AS VARCHAR2(4000)) AS obs_critica,
    fecha_cpi,
    CAST(NULL AS VARCHAR2(100)) AS rol_critica,
    CAST(NULL AS NUMBER) AS lectura,
    cantidad_cpi,
    solucion_anterior,
    consumo_promedio,
    nota_terreno,
    observacion_lectura,
    desc_obs_lectura,
    clave_hija AS obs_predio,
    CAST(NULL AS VARCHAR2(4000)) AS desc_obs_predio,
    fecha_facturacion,
    CAST(NULL AS NUMBER) AS total_facturado,
    periodicidad,
    antiguedad_pago,
    fecha_ultimo_pago,
    cartera_vencida,

    fecha_proceso_2273 AS "FECHA PROCESO 2273",
    fecha_proceso_2274 AS "FECHA PROCESO 2274",
    fecha_proceso_2275 AS "FECHA PROCESO 2275",

    fecha_proceso_29 AS "FECHA PROCESO 29",
    CAST(NULL AS VARCHAR2(4000)) AS "CLASIFICACIÓN 29",
    CAST(NULL AS VARCHAR2(4000)) AS "OBSERVACION 29",

    fecha_proceso_2261 AS "FECHA PROCESO 2261",
    CAST(NULL AS VARCHAR2(4000)) AS "CLASIFICACIÓN 2261",
    CAST(NULL AS VARCHAR2(4000)) AS "OBSERVACION 2261",

    fecha_proceso_2263 AS "FECHA PROCESO 2263",
    CAST(NULL AS VARCHAR2(4000)) AS "CLASIFICACIÓN 2263",
    CAST(NULL AS VARCHAR2(4000)) AS "OBSERVACION 2263",

    tipo_revision AS "TIPO_REVISION NOR",
    fecha_revision AS "FECHA REVISION NOR",
    motivo_revision AS "MOTIVO REVISIÓN NOR",
    estado_revision AS "ESTADO REVISIÓN NOR",
    comentario_revision AS "NOTA REVISION NOR",

    CAST(NULL AS VARCHAR2(100)) AS "TIPO_REVISION ROC",
    CAST(NULL AS DATE) AS "FECHA REVISION ROC",
    CAST(NULL AS VARCHAR2(4000)) AS "MOTIVO REVISIÓN ROC",
    CAST(NULL AS VARCHAR2(100)) AS "ESTADO REVISIÓN ROC",
    CAST(NULL AS VARCHAR2(4000)) AS "NOTA REVISION ROC",
    CAST(NULL AS NUMBER) AS "LECTURA ROC",
    CAST(NULL AS VARCHAR2(4000)) AS "OBSERVACION ROC",

    CAST(NULL AS VARCHAR2(100)) AS "TIPO_REVISION ROL",
    CAST(NULL AS DATE) AS "FECHA REVISION ROL",
    CAST(NULL AS VARCHAR2(4000)) AS "MOTIVO REVISIÓN ROL",
    CAST(NULL AS VARCHAR2(100)) AS "ESTADO REVISIÓN ROL",
    CAST(NULL AS VARCHAR2(4000)) AS "NOTA REVISION ROL",
    CAST(NULL AS NUMBER) AS "LECTURA ROL",
    CAST(NULL AS VARCHAR2(4000)) AS "OBSERVACION ROL",

    ROUND(percentil_cpi * 100, 2) AS percentil_cpi,
    ROUND(percentil_consumo * 100, 2) AS percentil_consumo,
    ROUND(percentil_antiguedad * 100, 2) AS percentil_antiguedad,

    CASE nivel_cpi
        WHEN 1 THEN 'BAJA'
        WHEN 2 THEN 'MEDIA'
        WHEN 3 THEN 'ALTA'
    END AS prioridad_cpi,

    CASE nivel_consumo
        WHEN 1 THEN 'BAJA'
        WHEN 2 THEN 'MEDIA'
        WHEN 3 THEN 'ALTA'
    END AS prioridad_consumo,

    CASE nivel_antiguedad
        WHEN 1 THEN 'BAJA'
        WHEN 2 THEN 'MEDIA'
        WHEN 3 THEN 'ALTA'
    END AS prioridad_antiguedad,

    CASE nivel_prioridad
        WHEN 1 THEN 'BAJA'
        WHEN 2 THEN 'MEDIA'
        WHEN 3 THEN 'ALTA'
    END AS prioridad_final,

    inin,
    notificar_traslado AS "NOTIFICAR TRASLADO",
    notificar_suspension AS "NOTIFICAR SUSPENSIÓN",
    notificar_cambio AS "NOTIFICAR CAMBIO",
    bolsa_atc AS "BOLSA ATC",
    bolsa_inin AS "BOLSA ININ",
    perdidas

FROM reglas_final
ORDER BY
    nivel_prioridad DESC,
    cliente;