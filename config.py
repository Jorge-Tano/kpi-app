"""
Configuracion de la aplicacion KPI.

Para cambiar cualquier valor, editar directamente este archivo.
No se requieren variables de entorno para uso normal.
"""

import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ── Seguridad ─────────────────────────────────────────────────────────────────
# Cambiar antes de pasar al servidor de la empresa
SECRET_KEY          = os.environ.get('SECRET_KEY',          'kpi-local-secret-dev-only')
SUPERVISOR_PASSWORD = os.environ.get('SUPERVISOR_PASSWORD', 'bfparlo')

# ── Base de datos ─────────────────────────────────────────────────────────────
DB_PATH  = os.environ.get('DB_PATH',  os.path.join(BASE_DIR, 'kpi.db'))
DATA_DIR = os.path.join(BASE_DIR, 'data')

# ── Backups ───────────────────────────────────────────────────────────────────
BACKUP_DIR      = os.path.join(BASE_DIR, 'backups')
BACKUP_INTERVAL = 6 * 3600   # cada 6 horas
MAX_BACKUPS     = 30

# ── Servidor ──────────────────────────────────────────────────────────────────
HOST = '0.0.0.0'
PORT = 5000

# ── Advertencias al arrancar ──────────────────────────────────────────────────
_DEFAULT_SECRET   = 'kpi-local-secret-dev-only'
_DEFAULT_PASSWORD = 'bfparlo'

def print_startup_warnings():
    if SECRET_KEY == _DEFAULT_SECRET:
        print('[config] AVISO: Cambia SECRET_KEY en config.py antes de pasar al servidor.')
    if SUPERVISOR_PASSWORD == _DEFAULT_PASSWORD:
        print('[config] AVISO: Cambia SUPERVISOR_PASSWORD en config.py antes de pasar al servidor.')
