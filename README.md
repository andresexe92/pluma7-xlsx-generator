# Pluma7 XLSX Generator

Servicio Python que genera archivos Excel (XLSX) de forma asíncrona para los informes contables de Pluma7. Recibe consultas SQL desde la API PHP (RoadRunner), ejecuta la query contra la base de datos del cliente, y produce archivos Excel con formato profesional.

## Arquitectura

```
Frontend React ──POST──> RoadRunner PHP (api2:8082)
                              │
                              ├── INSERT job en tabla `descargas` (status=PENDIENTE)
                              ├── curl async (fire-and-forget) ──> Python Flask :8085
                              │                                        │
                              │                                        ├── SELECT COUNT(*)
                              │                                        ├── UPDATE status=PROCESANDO
                              │                                        ├── SSCursor streaming
                              │                                        ├── openpyxl write_only
                              │                                        ├── UPDATE progreso cada 5000 filas
                              │                                        └── UPDATE status=LISTO + ruta archivo
                              │
                              └── Frontend polling cada 3s ──> GET estado_exportacion
                                                               GET descargar (base64)
```

## Requisitos

- Python 3.10+
- MySQL / MariaDB (accesible desde este servidor)
- systemd (para el servicio)
- Acceso de red al puerto configurado (default: 8085)

## Instalacion rapida

```bash
sudo python3 instalador.py
```

El instalador pregunta la configuración, crea el virtualenv, instala dependencias, configura systemd y verifica con health check. No requiere intervención adicional.

## Instalacion manual

Si se prefiere hacerlo paso a paso:

```bash
# 1. Crear virtualenv
cd /srv/python
python3 -m venv venv

# 2. Instalar dependencias
./venv/bin/pip install -r requirements.txt

# 3. Crear directorios de salida
sudo mkdir -p /tmp/pluma/descargas
sudo mkdir -p /var/log/python_exports
sudo chown www-data:www-data /tmp/pluma/descargas /var/log/python_exports

# 4. Copiar y personalizar el servicio systemd
sudo cp pluma7-xlsx-generator.service /etc/systemd/system/
# Editar el archivo y reemplazar los placeholders {DIRECTORIO}, {PUERTO}, etc.
sudo vi /etc/systemd/system/pluma7-xlsx-generator.service

# 5. Habilitar e iniciar
sudo systemctl daemon-reload
sudo systemctl enable pluma7-xlsx-generator
sudo systemctl start pluma7-xlsx-generator

# 6. Verificar
curl http://localhost:8085/health
```

## Configuracion

Variables de entorno (se pueden definir en el .service o exportar antes de ejecutar):

| Variable | Default | Descripcion |
|----------|---------|-------------|
| `XLSX_GENERATOR_PORT` | `8085` | Puerto del servidor Flask |
| `XLSX_OUTPUT_DIR` | `/tmp/pluma/descargas` | Directorio donde se guardan los XLSX generados |
| `XLSX_LOG_DIR` | `/var/log/python_exports` | Directorio de archivos de log |

Tambien se puede pasar el puerto por CLI:

```bash
./venv/bin/python generador_de_xlsx.py --port 9090
```

## Integracion con PHP (api2)

Agregar al archivo `/var/www/api2/.env`:

```
PYTHON_XLSX_HOST=http://localhost:8085
```

El `Config.php` de api2 lee esta variable con `getenv('PYTHON_XLSX_HOST')` y fallback a `http://localhost:8085`.

## Endpoints

### POST /generar-xlsx

Genera un archivo Excel a partir de una query SQL. Responde inmediatamente con el resultado (el caller PHP no espera — usa fire-and-forget).

**Payload JSON:**

```json
{
    "jobId": 5,
    "token": "a1b2c3d4e5f6...64chars",
    "client_key": "0B109C10A0",
    "query_sql": "SELECT p.fecha, ... FROM pucs p ... ORDER BY p.fecha ASC",
    "columns": ["Fecha", "CC", "Tipo Doc", "Cuenta", "Nombre Cuenta", "Identificacion", "Tercero", "Detalle", "Cod. Unico Interno", "N. Factura", "Debito", "Credito"],
    "group_col_index": null,
    "agrupar_por": "",
    "db_host": "localhost",
    "db_user": "root",
    "db_pass": "password",
    "db_name": "pluma7_11901817"
}
```

**Campos del payload:**

| Campo | Tipo | Descripcion |
|-------|------|-------------|
| `jobId` | int | ID del registro en tabla `descargas` |
| `token` | string | Token unico de 64 chars para descarga segura |
| `client_key` | string | Clave del cliente (para subdirectorio de archivos) |
| `query_sql` | string | Query SQL completa a ejecutar en la BD del cliente |
| `columns` | array | Headers de las columnas del Excel (en orden) |
| `group_col_index` | int/null | Indice de la columna para agrupar (null = modo plano) |
| `agrupar_por` | string | Nombre legible de la agrupacion (ej: "cuenta", "tercero") |
| `db_host` | string | Host de la BD del cliente |
| `db_user` | string | Usuario de la BD |
| `db_pass` | string | Password de la BD |
| `db_name` | string | Nombre de la BD del cliente |

**Respuesta (200):**

```json
{"status": "OK", "jobId": 5, "bytes": 4736712, "rows": 85343}
```

### GET /health

Health check del servicio.

**Respuesta (200):**

```json
{"status": "OK", "time": "2026-03-04T12:18:08.552000"}
```

## Modos de operacion

### Modo plano (`group_col_index: null`)

Escribe todas las filas de detalle seguidas de una fila de TOTAL GENERAL con la suma de Debito y Credito.

### Modo agrupado (`group_col_index: N`)

Agrupa visualmente las filas por el valor de la columna N. Para cada grupo:
1. Header de grupo (fondo azul claro)
2. Filas de detalle
3. Subtotal del grupo (fondo verde)
4. Fila vacia separadora

Al final, TOTAL GENERAL (fondo azul oscuro).

La agrupacion es **visual** — la query ya viene ordenada por la columna de agrupacion. Python solo detecta cuando cambia el valor para insertar headers y subtotales.

## Donde guarda los archivos

```
/tmp/pluma/descargas/
  └── {client_key}/
      ├── 5.xlsx
      ├── 6.xlsx
      └── 7.xlsx
```

Cada cliente tiene su subdirectorio identificado por `client_key` (la `_key` del cliente en master_pluma7). Los archivos se nombran `{jobId}.xlsx`.

La limpieza se hace via cron (diario a las 2 AM): elimina archivos con mas de 7 dias y marca como expirados en BD.

## Logs

Los logs se escriben en dos destinos:
- **Archivo:** `/var/log/python_exports/generador_YYYY-MM-DD.log`
- **Journal:** Visible con `journalctl -u pluma7-xlsx-generator`

Formato del log:
```
2026-03-04 12:20:51,995 - INFO - [JOB 5] Inicio — DB: pluma7_11901817 — Key: 0B109C10A0 — Modo: plano — Columnas: 12
2026-03-04 12:20:52,981 - INFO - [JOB 5] Total filas a procesar: 85343
2026-03-04 12:20:53,004 - INFO - [JOB 5] Status actualizado a PROCESANDO
2026-03-04 12:20:54,057 - INFO - [JOB 5] Generando XLSX...
2026-03-04 12:21:51,841 - INFO - [JOB 5] Total filas: 85343
2026-03-04 12:21:54,467 - INFO - [JOB 5] XLSX guardado (4736712 bytes, 85343 filas)
2026-03-04 12:21:54,490 - INFO - [JOB 5] Status actualizado a LISTO
```

## Comandos utiles

```bash
# Ver estado del servicio
systemctl status pluma7-xlsx-generator

# Ver logs en vivo
journalctl -u pluma7-xlsx-generator -f

# Ver logs del dia
cat /var/log/python_exports/generador_$(date +%Y-%m-%d).log

# Reiniciar servicio
sudo systemctl restart pluma7-xlsx-generator

# Health check
curl http://localhost:8085/health

# Ver archivos generados
ls -lh /tmp/pluma/descargas/
```

## Troubleshooting

### El servicio no arranca

```bash
# Ver los ultimos errores
journalctl -u pluma7-xlsx-generator -n 30 --no-pager

# Causas comunes:
# - Puerto ya en uso: cambiar XLSX_GENERATOR_PORT
# - Permisos: verificar que el usuario (www-data) tiene acceso al directorio
# - Dependencias: activar venv y ejecutar pip install -r requirements.txt
```

### Health check falla

```bash
# Verificar que el servicio esta corriendo
systemctl is-active pluma7-xlsx-generator

# Verificar que el puerto esta escuchando
ss -tlnp | grep 8085
```

### El Excel se genera pero queda en PROCESANDO

Verificar que el servicio Python tiene acceso a la BD del cliente:

```bash
# Probar conexion desde Python
/srv/python/venv/bin/python -c "
import pymysql
conn = pymysql.connect(host='localhost', user='root', password='xxx', database='pluma7_xxx')
print('OK:', conn.get_server_info())
conn.close()
"
```

### Out of Memory en exports muy grandes

El generador usa SSCursor (server-side cursor) + openpyxl write_only para no cargar todo en RAM. Si aun asi hay problemas de memoria, revisar el tamano de la query (millones de filas).

### El archivo Excel esta corrupto

Verificar que el servicio no fue interrumpido durante la escritura. El archivo se escribe completo con `wb.save()` al final — si el proceso muere antes, el archivo queda truncado. Reiniciar el servicio y generar de nuevo.

## Estructura del proyecto

```
/srv/python/
├── generador_de_xlsx.py          ← Aplicacion Flask (el servicio)
├── instalador.py                 ← Script interactivo de instalacion
├── requirements.txt              ← Dependencias con versiones exactas
├── pluma7-xlsx-generator.service ← Template del servicio systemd
├── .gitignore                    ← Exclusiones para git
├── README.md                     ← Este archivo
└── venv/                         ← Virtualenv (excluido de git)
```
