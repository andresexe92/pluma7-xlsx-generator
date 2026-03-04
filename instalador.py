#!/usr/bin/env python3
"""
Instalador interactivo — Pluma7 XLSX Generator
===============================================
Ejecutar con: sudo python3 instalador.py

Este script configura todo lo necesario para que el servicio
generador de archivos Excel funcione como servicio systemd.

Pasos que realiza:
  1. Pregunta configuración (con valores por defecto sensatos)
  2. Crea virtualenv si no existe
  3. Instala dependencias desde requirements.txt
  4. Crea directorios de salida y logs con permisos correctos
  5. Genera el archivo .service de systemd personalizado
  6. Habilita e inicia el servicio
  7. Verifica que todo funciona con health check
  8. Muestra resumen final con comandos útiles
"""

import os
import sys
import subprocess
import shutil
import time
import urllib.request
import json


# ============================================================
# COLORES PARA LA TERMINAL
# ============================================================
class Color:
    """Códigos ANSI para colorear la salida en terminal."""
    VERDE = '\033[92m'
    AMARILLO = '\033[93m'
    ROJO = '\033[91m'
    AZUL = '\033[94m'
    BOLD = '\033[1m'
    RESET = '\033[0m'


def verde(texto):
    return f"{Color.VERDE}{texto}{Color.RESET}"


def amarillo(texto):
    return f"{Color.AMARILLO}{texto}{Color.RESET}"


def rojo(texto):
    return f"{Color.ROJO}{texto}{Color.RESET}"


def azul(texto):
    return f"{Color.AZUL}{texto}{Color.RESET}"


def titulo(texto):
    return f"{Color.BOLD}{Color.AZUL}{texto}{Color.RESET}"


# ============================================================
# FUNCIONES AUXILIARES
# ============================================================

def preguntar(mensaje, default=""):
    """
    Pregunta al usuario con un valor por defecto.
    Si el usuario presiona Enter, se usa el default.
    """
    if default:
        respuesta = input(f"  {mensaje} [{verde(default)}]: ").strip()
        return respuesta if respuesta else default
    else:
        return input(f"  {mensaje}: ").strip()


def ejecutar(comando, descripcion="", check=True):
    """
    Ejecuta un comando del sistema y muestra el resultado.
    Si falla y check=True, detiene el instalador.
    """
    if descripcion:
        print(f"  {amarillo('>')} {descripcion}...")

    resultado = subprocess.run(
        comando, shell=True,
        capture_output=True, text=True
    )

    if resultado.returncode != 0 and check:
        print(f"  {rojo('ERROR:')} {resultado.stderr.strip()}")
        if check:
            sys.exit(1)

    return resultado


def verificar_root():
    """
    Verifica que el script se ejecute como root.
    Necesario para: crear directorios en /var/log, instalar servicio systemd.
    """
    if os.geteuid() != 0:
        print(rojo("\nEste instalador necesita permisos de root."))
        print(f"Ejecutar con: {azul('sudo python3 instalador.py')}\n")
        sys.exit(1)


# ============================================================
# PASO 1: PREGUNTAR CONFIGURACIÓN
# ============================================================

def preguntar_configuracion():
    """
    Solicita al usuario la configuración del servicio.
    Cada opción tiene un valor por defecto sensato para instalación típica.
    """
    print(titulo("\n  Configuración del servicio\n"))

    # Directorio donde está el script (generalmente /srv/python)
    dir_actual = os.path.dirname(os.path.abspath(__file__))

    config = {
        'directorio': preguntar("Directorio de instalación", dir_actual),
        'puerto': preguntar("Puerto del servicio", "8085"),
        'usuario': preguntar("Usuario del sistema para el servicio", "www-data"),
        'output_dir': preguntar("Directorio de salida de XLSX", "/tmp/pluma/descargas"),
        'log_dir': preguntar("Directorio de logs", "/var/log/python_exports"),
    }

    # Validar que el puerto sea numérico
    try:
        int(config['puerto'])
    except ValueError:
        print(rojo(f"\nEl puerto '{config['puerto']}' no es un número válido."))
        sys.exit(1)

    # Validar que el usuario del sistema exista
    resultado = ejecutar(f"id {config['usuario']}", check=False)
    if resultado.returncode != 0:
        print(rojo(f"\nEl usuario '{config['usuario']}' no existe en el sistema."))
        sys.exit(1)

    return config


# ============================================================
# PASO 2: CREAR VIRTUALENV
# ============================================================

def crear_virtualenv(config):
    """
    Crea un virtualenv en el directorio de instalación si no existe.
    Usa el módulo venv de Python 3 (incluido en la stdlib).
    """
    venv_dir = os.path.join(config['directorio'], 'venv')

    if os.path.exists(os.path.join(venv_dir, 'bin', 'python')):
        print(f"  {verde('OK')} Virtualenv ya existe en {venv_dir}")
        return

    print(f"  {amarillo('>')} Creando virtualenv en {venv_dir}...")
    ejecutar(f"python3 -m venv {venv_dir}", "Creando virtualenv")
    # Cambiar owner al usuario del servicio
    ejecutar(f"chown -R {config['usuario']}:{config['usuario']} {venv_dir}",
             "Ajustando permisos del virtualenv")
    print(f"  {verde('OK')} Virtualenv creado")


# ============================================================
# PASO 3: INSTALAR DEPENDENCIAS
# ============================================================

def instalar_dependencias(config):
    """
    Instala las dependencias desde requirements.txt usando pip del virtualenv.
    Usa --quiet para reducir ruido en la salida.
    """
    pip = os.path.join(config['directorio'], 'venv', 'bin', 'pip')
    req = os.path.join(config['directorio'], 'requirements.txt')

    if not os.path.exists(req):
        print(rojo(f"\nNo se encontró {req}"))
        sys.exit(1)

    ejecutar(f"{pip} install --quiet -r {req}", "Instalando dependencias")
    print(f"  {verde('OK')} Dependencias instaladas")


# ============================================================
# PASO 4: CREAR DIRECTORIOS
# ============================================================

def crear_directorios(config):
    """
    Crea los directorios de salida y logs con permisos del usuario del servicio.
    Si ya existen, solo ajusta permisos.
    """
    for nombre, ruta in [('salida XLSX', config['output_dir']),
                         ('logs', config['log_dir'])]:
        os.makedirs(ruta, exist_ok=True)
        ejecutar(f"chown -R {config['usuario']}:{config['usuario']} {ruta}",
                 check=False)
        print(f"  {verde('OK')} Directorio {nombre}: {ruta}")


# ============================================================
# PASO 5: GENERAR E INSTALAR SERVICIO SYSTEMD
# ============================================================

def instalar_servicio(config):
    """
    Lee el template del .service, reemplaza los placeholders con la
    configuración del usuario, y lo instala en /etc/systemd/system/.

    Luego ejecuta daemon-reload, enable y start.
    """
    template_path = os.path.join(config['directorio'], 'pluma7-xlsx-generator.service')
    destino = '/etc/systemd/system/pluma7-xlsx-generator.service'

    if not os.path.exists(template_path):
        print(rojo(f"\nNo se encontró el template: {template_path}"))
        sys.exit(1)

    # Leer template y reemplazar placeholders
    with open(template_path, 'r') as f:
        contenido = f.read()

    contenido = contenido.replace('{DIRECTORIO}', config['directorio'])
    contenido = contenido.replace('{PUERTO}', config['puerto'])
    contenido = contenido.replace('{USUARIO}', config['usuario'])
    contenido = contenido.replace('{OUTPUT_DIR}', config['output_dir'])
    contenido = contenido.replace('{LOG_DIR}', config['log_dir'])

    # Escribir en /etc/systemd/system/
    with open(destino, 'w') as f:
        f.write(contenido)

    print(f"  {verde('OK')} Servicio instalado en {destino}")

    # Recargar systemd, habilitar e iniciar
    ejecutar("systemctl daemon-reload", "Recargando systemd")
    ejecutar("systemctl enable pluma7-xlsx-generator", "Habilitando servicio")
    ejecutar("systemctl restart pluma7-xlsx-generator", "Iniciando servicio")
    print(f"  {verde('OK')} Servicio iniciado")


# ============================================================
# PASO 6: VERIFICAR QUE TODO FUNCIONA
# ============================================================

def verificar_servicio(config):
    """
    Espera unos segundos para que el servicio arranque y luego
    hace un health check HTTP al endpoint /health.
    """
    puerto = config['puerto']
    url = f"http://localhost:{puerto}/health"

    print(f"  {amarillo('>')} Esperando que el servicio arranque...")
    time.sleep(2)

    try:
        resp = urllib.request.urlopen(url, timeout=5)
        data = json.loads(resp.read().decode())
        if data.get('status') == 'OK':
            print(f"  {verde('OK')} Health check exitoso: {url}")
            return True
        else:
            print(f"  {rojo('WARN')} Respuesta inesperada: {data}")
            return False
    except Exception as e:
        print(f"  {rojo('ERROR')} No se pudo conectar a {url}: {e}")
        print(f"  {amarillo('TIP')} Revisar logs con: journalctl -u pluma7-xlsx-generator -n 20")
        return False


# ============================================================
# PASO 7: RESUMEN FINAL
# ============================================================

def mostrar_resumen(config):
    """
    Muestra un resumen de la instalación con comandos útiles
    y recordatorios de configuración.
    """
    puerto = config['puerto']

    print(titulo("\n" + "=" * 60))
    print(titulo("  Instalación completada"))
    print(titulo("=" * 60))

    print(f"""
  {azul('URL del servicio:')}    http://localhost:{puerto}
  {azul('Directorio:')}          {config['directorio']}
  {azul('Salida XLSX:')}         {config['output_dir']}
  {azul('Logs:')}                {config['log_dir']}
  {azul('Usuario:')}             {config['usuario']}

  {titulo('Comandos útiles:')}

    Ver estado:       systemctl status pluma7-xlsx-generator
    Ver logs:         journalctl -u pluma7-xlsx-generator -f
    Reiniciar:        sudo systemctl restart pluma7-xlsx-generator
    Health check:     curl http://localhost:{puerto}/health

  {titulo('Integración con PHP (api2):')}

    Agregar al archivo /var/www/api2/.env:

      PYTHON_XLSX_HOST=http://localhost:{puerto}
""")


# ============================================================
# MAIN — Orquesta todos los pasos
# ============================================================

def main():
    print(titulo("\n" + "=" * 60))
    print(titulo("  Instalador — Pluma7 XLSX Generator"))
    print(titulo("=" * 60))

    # Verificar que se ejecuta como root
    verificar_root()

    # 1. Preguntar configuración
    config = preguntar_configuracion()

    # Mostrar resumen antes de proceder
    print(titulo("\n  Resumen de configuración:\n"))
    print(f"    Directorio:   {config['directorio']}")
    print(f"    Puerto:       {config['puerto']}")
    print(f"    Usuario:      {config['usuario']}")
    print(f"    Salida XLSX:  {config['output_dir']}")
    print(f"    Logs:         {config['log_dir']}")

    respuesta = input(f"\n  ¿Proceder con la instalación? [{verde('S')}/n]: ").strip().lower()
    if respuesta and respuesta != 's':
        print(amarillo("\nInstalación cancelada.\n"))
        sys.exit(0)

    print(titulo("\n  Paso 2: Virtualenv\n"))
    crear_virtualenv(config)

    print(titulo("\n  Paso 3: Dependencias\n"))
    instalar_dependencias(config)

    print(titulo("\n  Paso 4: Directorios\n"))
    crear_directorios(config)

    print(titulo("\n  Paso 5: Servicio systemd\n"))
    instalar_servicio(config)

    print(titulo("\n  Paso 6: Verificación\n"))
    verificar_servicio(config)

    # 7. Resumen
    mostrar_resumen(config)


if __name__ == '__main__':
    main()
