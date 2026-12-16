        ) AS fecha_proceso_2275,
        MAX(CASE WHEN proceso = '29' THEN fecha_fin END) AS fecha_proceso_29,
        MAX(CASE WHEN proceso = '2261' THEN fecha_fin END) AS fecha_proceso_2261,
        MAX(CASE WHEN proceso = '2263' THEN fecha_fin END) AS fecha_proceso_2263
    FROM procesos_ordenados
    WHERE rn = 1
    GROUP BY cliente_id
),

pagos AS (
    SELECT
        p.cliente_id,
        TO_DATE(MAX(p.fecha_pago), 'J') AS fecha_ultimo_pago
    FROM SAC.CLI_PAGOS p
    JOIN clientes_base cb
      ON cb.cliente_id = p.cliente_id
    GROUP BY p.cliente_id
),

nota_terreno AS (
    SELECT
        sl.cliente_id,
        MAX(sl.obs_texto) AS nota_terreno
    FROM (
        SELECT
            CASE
                WHEN REGEXP_LIKE(s.nrosuscripcion, '^[0-9]+$')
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
        c.nombre,
        c.d_barrio AS barrio,
        c.ruta_lectura AS ruta,
        CASE
            WHEN UPPER(NVL(c.d_ciclo, ' ')) LIKE '%FACTURACION EN SITIO%'
            THEN 'FENS'
            ELSE 'ESTANDAR'
        END AS tipo_factura,
        c.clave_hija,
        c.d_municipio AS municipio,
        c.d_codigo_area AS area,
        c.direccion AS ubicacion,
        m.marca_medidor,
        m.modelo_medidor,
        m.numero_medidor AS serial_medidor,
        m.medidor_id,
        CASE TO_CHAR(m.componentes)
            WHEN '1' THEN 'Monocuerpo'
            WHEN '2' THEN 'Bicuerpo'
            ELSE NVL(TO_CHAR(m.componentes), 'No Aplica')
        END AS componentes,
        CASE
            WHEN UPPER(TRIM(m.marca_medidor)) IN (
                'ELSTER', 'EXCELEC', 'HEXING', 'INHEMETER', 'NANSEN'
            ) AND TO_CHAR(m.componentes) = '2'
            THEN 'Bicuerpo'
            ELSE 'No aplica'
        END AS bicuerpo,
        m.tipo_medidor,
        m.factor_multiplicacion,
        c.tipo_lectura AS tipo_medida,
        c.tarifa,
        c.d_tarifa,
        c.clase_servicio,
        c.d_clase_servicio,
        c.estrato,
        c.d_estrato,
        c.solucion_consumo,
        c.fecha_cpi,
        fb.fecha_facturacion,
        c.periodicidad_char AS periodicidad,
        c.cantidad_cpi,
        c.solucion_anterior,
        c.promedio AS consumo_promedio,
        nt.nota_terreno,
        c.observacion AS observacion_lectura,
        ol.descripcion AS desc_obs_lectura,
        c.antiguedad_saldo AS antiguedad_pago,
        pg.fecha_ultimo_pago,
        c.saldo_actual AS cartera_vencida,
        pr.fecha_proceso_2273,
        pr.fecha_proceso_2274,
        pr.fecha_proceso_2275,
        pr.fecha_proceso_29,
        pr.fecha_proceso_2261,
        pr.fecha_proceso_2263,
        r.fecha_revision,
        r.motivo_revision,
        r.estado_revision,
        r.comentario_revision,
        CASE r.tipo
            WHEN 9 THEN '09 - NORMALIZACIÓN (ATC y Pérdidas)'
            WHEN 700 THEN '700 - NORMALIZACIÓN AOC'
            WHEN 3 THEN '3 - COMERCIAL'
        END AS tipo_revision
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

clasificacion AS (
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
        END AS nivel_percentil_antiguedad,
        GREATEST(
            CASE
                WHEN p.cantidad_cpi = 1 THEN 1
                WHEN p.cantidad_cpi BETWEEN 2 AND 6 THEN 2
                ELSE 3
            END,