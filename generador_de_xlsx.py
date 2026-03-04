#!/usr/bin/env python3
"""
Servidor D — Generador de XLSX asíncrono para Pluma7
Escucha en puerto 8085, recibe payload de RR, genera XLSX, UPDATE descargas.
Sesión 3/5 del Async Export.

v2: Soporte de agrupación visual (cuenta, tercero, fecha, tipo_doc).
    Una sola query con JOINs. La agrupación es VISUAL (headers + subtotales).
"""

import os
import sys
import argparse
import logging
from datetime import datetime
from decimal import Decimal

from flask import Flask, request, jsonify
import pymysql
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, numbers

# ========== CONFIG (variables de entorno con fallback) ==========
OUTPUT_DIR = os.environ.get("XLSX_OUTPUT_DIR", "/tmp/pluma/descargas")
LOG_DIR = os.environ.get("XLSX_LOG_DIR", "/var/log/python_exports")
DEFAULT_PORT = int(os.environ.get("XLSX_GENERATOR_PORT", "8085"))

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)

logging.basicConfig(
    filename=os.path.join(LOG_DIR, f"generador_{datetime.now().strftime('%Y-%m-%d')}.log"),
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

# También loguear a consola
console = logging.StreamHandler()
console.setLevel(logging.INFO)
logger.addHandler(console)

app = Flask(__name__)

# ========== ESTILOS ==========

HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)

GROUP_HEADER_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
GROUP_HEADER_FONT = Font(bold=True, color="1F3864", size=11)

SUBTOTAL_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
SUBTOTAL_FONT = Font(bold=True, color="375623", size=10)

GRAND_TOTAL_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
GRAND_TOTAL_FONT = Font(bold=True, color="FFFFFF", size=11)

CURRENCY_FORMAT = '#,##0.00'
PROGRESS_INTERVAL = 5000


def convert_value(val):
    """Convierte tipos MySQL a tipos compatibles con openpyxl."""
    if val is None:
        return ""
    if isinstance(val, Decimal):
        return float(val)
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if hasattr(val, 'isoformat'):  # date objects
        return val.strftime("%Y-%m-%d")
    return val


def update_status(db_config, job_id, status, peso=0, ruta=None, error_msg=None,
                  filas_procesadas=None, filas_totales=None):
    """Actualiza la tabla descargas con el nuevo estado."""
    try:
        conn = pymysql.connect(
            host=db_config['host'],
            user=db_config['user'],
            password=db_config['password'],
            database=db_config['database'],
            connect_timeout=5
        )
        cursor = conn.cursor()
        if status == 'LISTO':
            cursor.execute(
                "UPDATE descargas SET status=%s, peso=%s, ruta=%s, filas_procesadas=%s, filas_totales=%s WHERE id=%s",
                (status, peso, ruta, filas_procesadas or 0, filas_totales or 0, job_id)
            )
        elif status == 'PROCESANDO':
            cursor.execute(
                "UPDATE descargas SET status=%s, filas_totales=%s WHERE id=%s",
                (status, filas_totales or 0, job_id)
            )
        elif status == 'PROGRESO':
            cursor.execute(
                "UPDATE descargas SET filas_procesadas=%s WHERE id=%s",
                (filas_procesadas or 0, job_id)
            )
        else:  # ERROR
            cursor.execute(
                "UPDATE descargas SET status=%s, error_msg=%s WHERE id=%s",
                (status, str(error_msg)[:500] if error_msg else None, job_id)
            )
        conn.commit()
        cursor.close()
        conn.close()
        if status != 'PROGRESO':
            logger.info(f"[JOB {job_id}] Status actualizado a {status}")
    except Exception as e:
        logger.error(f"[JOB {job_id}] Error actualizando status: {e}")


def _append_total_row(ws, label, debito, credito, num_cols, fill, font, idx_debito, idx_credito):
    """Escribe una fila de total (subtotal o gran total) en el worksheet."""
    cells = []
    for i in range(num_cols):
        cell = WriteOnlyCell(ws)
        cell.fill = fill
        cell.font = font
        if i == 0:
            cell.value = label
        elif i == idx_debito:
            cell.value = round(debito, 2)
            cell.number_format = CURRENCY_FORMAT
        elif i == idx_credito:
            cell.value = round(credito, 2)
            cell.number_format = CURRENCY_FORMAT
        else:
            cell.value = ""
        cells.append(cell)
    ws.append(cells)


def _append_group_header(ws, label, num_cols):
    """Escribe una fila de header de grupo en el worksheet."""
    cells = []
    for i in range(num_cols):
        cell = WriteOnlyCell(ws)
        cell.fill = GROUP_HEADER_FILL
        cell.font = GROUP_HEADER_FONT
        if i == 0:
            cell.value = label
        else:
            cell.value = ""
        cells.append(cell)
    ws.append(cells)


# ========== ENDPOINT ==========

@app.route('/generar-xlsx', methods=['POST'])
def generar_xlsx():
    """
    Recibe payload de RR y genera XLSX streaming.
    Soporta modo plano y agrupado según group_col_index.
    """
    payload = None
    try:
        payload = request.get_json()
        if not payload:
            return jsonify({"status": "ERROR", "message": "Payload vacío"}), 400

        job_id = payload['jobId']
        token = payload['token']
        client_key = payload.get('client_key', 'default')
        query_sql = payload['query_sql']
        columns = payload['columns']
        group_col_index = payload.get('group_col_index')  # None = plano
        agrupar_por = payload.get('agrupar_por', '')

        db_config = {
            'host': payload['db_host'],
            'user': payload['db_user'],
            'password': payload['db_pass'],
            'database': payload['db_name']
        }

        num_cols = len(columns)

        # Detectar índices de Débito y Crédito dinámicamente desde los headers
        try:
            idx_debito = columns.index('Débito')
            idx_credito = columns.index('Crédito')
        except ValueError:
            # Fallback: las 2 últimas columnas
            idx_debito = num_cols - 2
            idx_credito = num_cols - 1

        modo = f"agrupado por '{agrupar_por}'" if group_col_index is not None else "plano"
        logger.info(f"[JOB {job_id}] Inicio — DB: {db_config['database']} — Key: {client_key} — Modo: {modo} — Columnas: {num_cols} — Débito idx: {idx_debito}, Crédito idx: {idx_credito}")

        # Crear carpeta por cliente
        client_dir = os.path.join(OUTPUT_DIR, client_key)
        os.makedirs(client_dir, exist_ok=True)

        # 1. Conectar a BD tenant
        logger.info(f"[JOB {job_id}] Conectando a {db_config['host']}:{db_config['database']}")
        conn = pymysql.connect(
            host=db_config['host'],
            user=db_config['user'],
            password=db_config['password'],
            database=db_config['database'],
            connect_timeout=10,
        )

        # 2. COUNT total de filas (cursor regular)
        count_cursor = conn.cursor()
        count_cursor.execute(f"SELECT COUNT(*) FROM ({query_sql}) sub")
        total_rows = count_cursor.fetchone()[0]
        count_cursor.close()
        conn.close()
        logger.info(f"[JOB {job_id}] Total filas a procesar: {total_rows}")

        # 3. Marcar como PROCESANDO con filas_totales
        update_status(db_config, job_id, 'PROCESANDO', filas_totales=total_rows)

        # 4. Reconectar con SSCursor para streaming
        conn = pymysql.connect(
            host=db_config['host'],
            user=db_config['user'],
            password=db_config['password'],
            database=db_config['database'],
            connect_timeout=10,
            cursorclass=pymysql.cursors.SSCursor
        )
        cursor = conn.cursor()

        # 5. Ejecutar query (streaming — no carga todo en RAM)
        logger.info(f"[JOB {job_id}] Ejecutando query...")
        cursor.execute(query_sql)

        # 6. Generar XLSX (write_only para streaming)
        filepath = os.path.join(client_dir, f"{job_id}.xlsx")
        logger.info(f"[JOB {job_id}] Generando XLSX...")

        wb = Workbook(write_only=True)
        ws = wb.create_sheet("Auxiliar")

        # Headers con formato
        header_cells = []
        for col_name in columns:
            cell = WriteOnlyCell(ws, value=col_name)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            header_cells.append(cell)
        ws.append(header_cells)

        # ═══ RENDERING: Plano vs Agrupado ═══
        row_count = 0
        grand_debito = 0.0
        grand_credito = 0.0

        if group_col_index is None:
            # ── MODO PLANO: filas de detalle + gran total ──
            for row in cursor:
                converted = [convert_value(v) for v in row]
                ws.append(converted)
                grand_debito += float(converted[idx_debito] or 0)
                grand_credito += float(converted[idx_credito] or 0)
                row_count += 1
                if row_count % PROGRESS_INTERVAL == 0:
                    logger.info(f"[JOB {job_id}] Procesadas {row_count}/{total_rows} filas...")
                    update_status(db_config, job_id, 'PROGRESO', filas_procesadas=row_count)

            # Gran total
            _append_total_row(ws, "TOTAL GENERAL", grand_debito, grand_credito,
                              num_cols, GRAND_TOTAL_FILL, GRAND_TOTAL_FONT, idx_debito, idx_credito)
        else:
            # ── MODO AGRUPADO: single-pass con headers de grupo + subtotales ──
            current_group = None
            group_debito = 0.0
            group_credito = 0.0

            for row in cursor:
                converted = [convert_value(v) for v in row]
                group_value = str(converted[group_col_index] or '')

                # ¿Cambió el grupo?
                if group_value != current_group:
                    # Cerrar grupo anterior con subtotal
                    if current_group is not None:
                        _append_total_row(ws, f"Subtotal: {current_group}", group_debito, group_credito,
                                          num_cols, SUBTOTAL_FILL, SUBTOTAL_FONT, idx_debito, idx_credito)
                        # Fila vacía separadora
                        ws.append([""] * num_cols)

                    # Abrir nuevo grupo
                    current_group = group_value
                    group_debito = 0.0
                    group_credito = 0.0
                    _append_group_header(ws, current_group, num_cols)

                # Escribir fila de detalle
                ws.append(converted)
                d = float(converted[idx_debito] or 0)
                c = float(converted[idx_credito] or 0)
                group_debito += d
                group_credito += c
                grand_debito += d
                grand_credito += c
                row_count += 1

                if row_count % PROGRESS_INTERVAL == 0:
                    logger.info(f"[JOB {job_id}] Procesadas {row_count}/{total_rows} filas...")
                    update_status(db_config, job_id, 'PROGRESO', filas_procesadas=row_count)

            # Cerrar último grupo
            if current_group is not None:
                _append_total_row(ws, f"Subtotal: {current_group}", group_debito, group_credito,
                                  num_cols, SUBTOTAL_FILL, SUBTOTAL_FONT, idx_debito, idx_credito)
                ws.append([""] * num_cols)

            # Gran total
            _append_total_row(ws, "TOTAL GENERAL", grand_debito, grand_credito,
                              num_cols, GRAND_TOTAL_FILL, GRAND_TOTAL_FONT, idx_debito, idx_credito)

        logger.info(f"[JOB {job_id}] Total filas: {row_count}")

        cursor.close()
        conn.close()

        # 7. Guardar XLSX
        logger.info(f"[JOB {job_id}] Guardando en {filepath}...")
        wb.save(filepath)
        peso = os.path.getsize(filepath)
        logger.info(f"[JOB {job_id}] XLSX guardado ({peso} bytes, {row_count} filas)")

        # 8. UPDATE descargas → LISTO
        update_status(db_config, job_id, 'LISTO', peso=peso, ruta=filepath,
                      filas_procesadas=row_count, filas_totales=total_rows)

        logger.info(f"[JOB {job_id}] COMPLETADO")
        return jsonify({"status": "OK", "jobId": job_id, "bytes": peso, "rows": row_count}), 200

    except Exception as e:
        logger.error(f"[JOB {payload.get('jobId', '?') if payload else '?'}] ERROR: {e}")
        # Intentar marcar como ERROR en BD
        if payload:
            db_config = {
                'host': payload.get('db_host', 'localhost'),
                'user': payload.get('db_user', ''),
                'password': payload.get('db_pass', ''),
                'database': payload.get('db_name', '')
            }
            update_status(db_config, payload.get('jobId'), 'ERROR', error_msg=str(e))

        return jsonify({"status": "ERROR", "message": str(e)}), 500


@app.route('/health', methods=['GET'])
def health():
    """Health check."""
    return jsonify({"status": "OK", "time": datetime.now().isoformat()}), 200


if __name__ == '__main__':
    # Argumento CLI opcional: --port PUERTO
    parser = argparse.ArgumentParser(description="Pluma7 XLSX Generator")
    parser.add_argument('--port', type=int, default=DEFAULT_PORT,
                        help=f"Puerto del servidor (default: {DEFAULT_PORT}, env: XLSX_GENERATOR_PORT)")
    args = parser.parse_args()

    port = args.port
    logger.info("=" * 60)
    logger.info(f"Servidor D — Generador XLSX v2 (agrupado) — Puerto {port}")
    logger.info(f"Output dir: {OUTPUT_DIR}")
    logger.info(f"Log dir: {LOG_DIR}")
    logger.info("=" * 60)
    app.run(host='0.0.0.0', port=port, debug=False, threaded=True)
