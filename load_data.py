import sqlite3
import openpyxl
import os
import re
import unicodedata
import difflib
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# DB_PATH y DATA_DIR se leen desde config si está disponible,
# con fallback a rutas locales para no romper imports directos.
try:
    import config as _cfg
    DB_PATH  = _cfg.DB_PATH
    DATA_DIR = _cfg.DATA_DIR
except ImportError:
    DB_PATH  = os.path.join(BASE_DIR, 'kpi.db')
    DATA_DIR = os.path.join(BASE_DIR, 'data')

MONTH_NAME_MAP = {
    'enero': 'Jan', 'febrero': 'Feb', 'marzo': 'Mar', 'abril': 'Apr',
    'mayo': 'May', 'junio': 'Jun', 'julio': 'Jul', 'agosto': 'Aug',
    'septiembre': 'Sep', 'octubre': 'Oct', 'noviembre': 'Nov', 'diciembre': 'Dec',
    'january': 'Jan', 'february': 'Feb', 'march': 'Mar', 'april': 'Apr',
    'may': 'May', 'june': 'Jun', 'july': 'Jul', 'august': 'Aug',
    'september': 'Sep', 'october': 'Oct', 'november': 'Nov', 'december': 'Dec',
    'jan': 'Jan', 'feb': 'Feb', 'mar': 'Mar', 'apr': 'Apr',
    'jun': 'Jun', 'jul': 'Jul', 'aug': 'Aug',
    'sep': 'Sep', 'oct': 'Oct', 'nov': 'Nov', 'dec': 'Dec',
}

MONTH_NUM_MAP = {
    1: 'Jan', 2: 'Feb', 3: 'Mar', 4: 'Apr', 5: 'May', 6: 'Jun',
    7: 'Jul', 8: 'Aug', 9: 'Sep', 10: 'Oct', 11: 'Nov', 12: 'Dec',
}

MONTH_ORDER = {
    'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
    'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12,
}


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


# ── SISTEMA DE MIGRACIONES ────────────────────────────────────────────────────
# Para agregar un cambio de esquema en el futuro, simplemente añade una entrada
# al final de esta lista con un ID único y el SQL a ejecutar.
# La próxima vez que arranque la app, se aplicará automáticamente en TODAS las
# instancias de la BD, sin necesidad de correr ningún comando a mano.
#
# Formato: ('ID_UNICO', 'SQL a ejecutar')
# IDs deben ser descriptivos y nunca reutilizarse.
MIGRATIONS = [
    ('001_calidad_indicadores',
     'ALTER TABLE indicadores ADD COLUMN calidad REAL'),

    ('002_tramo_override_cierre',
     'ALTER TABLE cierre_mensual ADD COLUMN tramo_override INTEGER'),

    ('003_tiempo_activo_override_cierre',
     'ALTER TABLE cierre_mensual ADD COLUMN tiempo_activo_override REAL'),

    ('004_calidad_indicadores_cierre',
     'ALTER TABLE indicadores_cierre ADD COLUMN calidad REAL'),

    ('005_tabla_cierre_filtros',
     '''CREATE TABLE IF NOT EXISTS cierre_filtros (
         mes  TEXT    NOT NULL,
         anio INTEGER NOT NULL,
         filtros TEXT,
         updated_at TEXT,
         PRIMARY KEY (mes, anio)
     )'''),

    # ── Agrega nuevas migraciones AQUÍ, al final ──
    # ('006_nombre_columna', 'ALTER TABLE tabla ADD COLUMN nueva_col TIPO'),
]


def _run_migrations(conn):
    """Aplica todas las migraciones pendientes en orden. Seguro de correr múltiples veces."""
    ya_aplicadas = {
        row[0] for row in conn.execute('SELECT id FROM _migraciones').fetchall()
    }
    for migration_id, sql in MIGRATIONS:
        if migration_id in ya_aplicadas:
            continue  # ya fue aplicada antes, saltar
        try:
            conn.execute(sql)
            conn.execute(
                'INSERT INTO _migraciones (id, aplicada_at) VALUES (?, ?)',
                (migration_id, datetime.utcnow().isoformat())
            )
            conn.commit()
            print(f'[DB] Migracion aplicada: {migration_id}')
        except Exception as e:
            # Si falla (ej. columna ya existe por alguna razon), registrar igual
            conn.execute(
                'INSERT OR IGNORE INTO _migraciones (id, aplicada_at) VALUES (?, ?)',
                (migration_id, datetime.utcnow().isoformat())
            )
            conn.commit()
            print(f'[DB] Migracion {migration_id} ya existia o fallo: {e}')


def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS indicadores (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            mes         TEXT    NOT NULL,
            anio        INTEGER NOT NULL,
            equipo      TEXT,
            supervisor  TEXT,
            agente      TEXT    NOT NULL,
            atenciones       INTEGER,
            prom_chat_dia    REAL,
            productividad    REAL,
            tmo              REAL,
            nps              REAL,
            resolutividad    REAL,
            saludo_1min      REAL,
            uso_resumen      REAL,
            cierre_inactividad REAL,
            tiempo_activo    REAL,
            saludo_2min      REAL,
            factor_servicio  REAL,
            espera_saludo_5min REAL,
            peso_atencion    REAL,
            peso_nps         REAL,
            promotor         INTEGER,
            neutro           INTEGER,
            detractor        INTEGER,
            resolutivo       INTEGER,
            no_resolutivo    INTEGER,
            updated_at  TEXT
        );
        CREATE TABLE IF NOT EXISTS nps_detalle (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            mes           TEXT,
            anio          INTEGER,
            fecha_day     INTEGER,
            id_parlo      TEXT,
            agente        TEXT,
            agent_group   TEXT,
            nps           INTEGER,
            nps_type      TEXT,
            resolutividad TEXT,
            supervisor    TEXT,
            opinion       TEXT,
            agent_username TEXT
        );
        CREATE TABLE IF NOT EXISTS tipo_ejecutivo (
            agente  TEXT NOT NULL,
            mes     TEXT NOT NULL,
            anio    INTEGER NOT NULL,
            tipo    TEXT NOT NULL,
            PRIMARY KEY (agente, mes, anio)
        );
        CREATE TABLE IF NOT EXISTS metas (
            tipo    TEXT    NOT NULL,
            mes     TEXT    NOT NULL,
            anio    INTEGER NOT NULL,
            kpi     TEXT    NOT NULL,
            meta    REAL,
            peso    REAL,
            inverso INTEGER DEFAULT 0,
            PRIMARY KEY (tipo, mes, anio, kpi)
        );
        CREATE TABLE IF NOT EXISTS carga_log (
            fuente     TEXT    NOT NULL,
            mes        TEXT    NOT NULL,
            anio       INTEGER NOT NULL,
            updated_at TEXT    NOT NULL,
            registros  INTEGER DEFAULT 0,
            PRIMARY KEY (fuente, mes, anio)
        );
        CREATE TABLE IF NOT EXISTS recontacto (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            mes        TEXT    NOT NULL,
            anio       INTEGER NOT NULL,
            agente     TEXT    NOT NULL,
            pct_rec    REAL,
            cli_unico  INTEGER,
            llamadas   INTEGER,
            updated_at TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_ind_agente_mes
            ON indicadores(agente, mes, anio);
        CREATE INDEX IF NOT EXISTS idx_nps_agente_mes
            ON nps_detalle(agente, mes, anio);
        CREATE INDEX IF NOT EXISTS idx_rec_agente_mes
            ON recontacto(agente, mes, anio);
        CREATE TABLE IF NOT EXISTS nombre_mapping (
            id               INTEGER PRIMARY KEY AUTOINCREMENT,
            fuente           TEXT    NOT NULL,
            mes              TEXT    NOT NULL,
            anio             INTEGER NOT NULL,
            nombre_original  TEXT    NOT NULL,
            nombre_mapeado   TEXT    NOT NULL,
            updated_at       TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_nm_mes_anio
            ON nombre_mapping(fuente, mes, anio);
        CREATE TABLE IF NOT EXISTS tramos_bono (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, anio INTEGER,
            tramo_num INTEGER,
            desde REAL, hasta REAL,
            monto_cop INTEGER,
            UNIQUE(mes, anio, tramo_num)
        );
        CREATE TABLE IF NOT EXISTS cierre_mensual (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            agente TEXT, mes TEXT, anio INTEGER,
            dias_trabajados INTEGER DEFAULT 30,
            estado TEXT DEFAULT 'Vigente',
            monto_calculado INTEGER,
            monto_a_cargar INTEGER,
            updated_at TEXT,
            UNIQUE(agente, mes, anio)
        );
        CREATE TABLE IF NOT EXISTS rut_agente (
            agente TEXT PRIMARY KEY,
            rut TEXT
        );
        CREATE TABLE IF NOT EXISTS indicadores_cierre (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            mes         TEXT    NOT NULL,
            anio        INTEGER NOT NULL,
            equipo      TEXT,
            supervisor  TEXT,
            agente      TEXT    NOT NULL,
            atenciones       INTEGER,
            prom_chat_dia    REAL,
            productividad    REAL,
            tmo              REAL,
            nps              REAL,
            resolutividad    REAL,
            saludo_1min      REAL,
            uso_resumen      REAL,
            cierre_inactividad REAL,
            tiempo_activo    REAL,
            saludo_2min      REAL,
            factor_servicio  REAL,
            espera_saludo_5min REAL,
            peso_atencion    REAL,
            peso_nps         REAL,
            promotor         INTEGER,
            neutro           INTEGER,
            detractor        INTEGER,
            resolutivo       INTEGER,
            no_resolutivo    INTEGER,
            calidad          REAL,
            updated_at  TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_ic_agente_mes ON indicadores_cierre(agente, mes, anio);
        CREATE TABLE IF NOT EXISTS _migraciones (
            id         TEXT PRIMARY KEY,
            aplicada_at TEXT NOT NULL
        );
    ''')
    # Seeds de tramos para Mayo 2026
    conn.executescript('''
        INSERT OR IGNORE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop) VALUES (5, 2026, 1, 95.5, 97.49, 126000);
        INSERT OR IGNORE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop) VALUES (5, 2026, 2, 97.5, 99.49, 189000);
        INSERT OR IGNORE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop) VALUES (5, 2026, 3, 99.5, 101.49, 252000);
        INSERT OR IGNORE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop) VALUES (5, 2026, 4, 101.5, 103.49, 378000);
        INSERT OR IGNORE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop) VALUES (5, 2026, 5, 103.5, 200.0, 504000);
    ''')
    _run_migrations(conn)
    conn.executescript('''
        -- Metas iniciales Antiguo Abril 2026
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'nps',0.75,25,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'tmo',21,15,1);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'resolutividad',0.87,15,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'productividad',9,10,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'cierre_inactividad',0.25,15,1);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'calidad',0.95,10,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'tiempo_activo',0.728,10,0);
        -- Metas iniciales MES1 Abril 2026
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'nps',0.70,25,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'tmo',25,15,1);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'resolutividad',0.80,15,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'productividad',7,10,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'cierre_inactividad',0.38,10,1);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'calidad',0.85,10,0);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'tiempo_activo',0.6552,15,0);
        -- Recontacto Abril 2026
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('Antiguo','Apr',2026,'recontacto',0.22,10,1);
        INSERT OR IGNORE INTO metas (tipo,mes,anio,kpi,meta,peso,inverso) VALUES ('MES1','Apr',2026,'recontacto',0.22,10,1);
    ''')
    conn.commit()
    conn.close()


def calcular_puntaje(kpis_reales, metas_list):
    """
    kpis_reales : dict  {kpi: valor_real}
    metas_list  : list  [{kpi, meta, peso, inverso}, ...]
    Retorna     : {total, detalle: [{kpi, meta, real, cumpl_pct, peso, puntaje_kpi}]}
    """
    detalle   = []
    pendientes = []
    total = 0.0
    for m in metas_list:
        kpi     = m['kpi']
        meta    = float(m['meta'])  if m['meta']  is not None else None
        peso    = float(m['peso'])  if m['peso']  is not None else None
        inverso = int(m['inverso']) if m['inverso'] is not None else 0
        real    = kpis_reales.get(kpi)
        if real is None:
            # KPI has a meta/peso defined but no real value yet — track as pending
            if meta is not None and peso is not None:
                pendientes.append({'kpi': kpi, 'meta': meta, 'peso': peso, 'inverso': inverso})
            continue
        if meta is None or peso is None or meta == 0:
            continue
        real = float(real)
        cumpl = (meta / real) if inverso else (real / meta)
        cumpl = min(cumpl, 1.2)
        pts   = cumpl * peso
        total += pts
        detalle.append({
            'kpi':        kpi,
            'meta':       meta,
            'real':       real,
            'cumpl_pct':  round(cumpl * 100, 1),
            'peso':       peso,
            'puntaje_kpi': round(pts, 2),
        })
    return {'total': round(total, 1), 'detalle': detalle, 'pendientes': pendientes}


def _parse_month(val):
    if val is None:
        return None
    if isinstance(val, int):
        return MONTH_NUM_MAP.get(val)
    if isinstance(val, float):
        return MONTH_NUM_MAP.get(int(val))
    s = str(val).strip().lower()
    try:
        return MONTH_NUM_MAP.get(int(float(s)))
    except (ValueError, TypeError):
        pass
    return MONTH_NAME_MAP.get(s)


def _extract_period(text):
    if not text:
        return None, None
    t = str(text).lower()
    year_m = re.search(r'\b(20\d{2})\b', t)
    anio = int(year_m.group(1)) if year_m else None
    mes = None
    for word, abbr in MONTH_NAME_MAP.items():
        if re.search(r'\b' + re.escape(word) + r'\b', t):
            mes = abbr
            break
    return mes, anio


def _find_header_row(rows):
    for i, row in enumerate(rows[:15]):
        if row and sum(1 for c in row if c and str(c).strip() in ('Agente', 'Equipo', 'Supervisor')) >= 2:
            return i
    return 0


def validate_excel(filepath, tipo):
    """
    Valida un Excel antes de procesarlo.
    Retorna (ok: bool, error: str | None)
    tipos: 'indicadores', 'indicadores_cierre', 'nps', 'calidad', 'recontacto'
    """
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    except Exception as e:
        return False, f"No se pudo abrir el archivo: {e}"

    hojas = wb.sheetnames

    # --- Validar hoja según tipo ---
    if tipo in ('indicadores', 'indicadores_cierre', 'calidad', 'recontacto'):
        if 'Export' not in hojas:
            wb.close()
            return False, (
                f"El archivo no tiene una hoja llamada 'Export'. "
                f"Hojas encontradas: {', '.join(hojas) or '(ninguna)'}."
            )
        ws = wb['Export']
    elif tipo == 'nps':
        ws = wb.active
    else:
        wb.close()
        return False, f"Tipo de archivo desconocido: {tipo}"

    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows or all(all(c is None for c in r) for r in rows[:5]):
        return False, "El archivo está vacío o no tiene datos en las primeras filas."

    # --- Validar columnas mínimas por tipo ---
    REQUIRED = {
        'indicadores':         ['Agente', 'Supervisor', 'Atenciones Agente'],
        'indicadores_cierre':  ['Agente', 'Supervisor'],
        'nps':                 ['Agente', 'NPS', 'Fecha - Month'],
        'calidad':             ['Ejecutivo'],
        'recontacto':          ['ASESOR'],
    }
    required_cols = REQUIRED.get(tipo, [])
    if required_cols:
        # Buscar fila de encabezado en primeras 15 filas
        found_cols = set()
        for row in rows[:15]:
            row_vals = {str(c).strip() for c in row if c is not None}
            for req in required_cols:
                if req in row_vals:
                    found_cols.add(req)
        missing = [c for c in required_cols if c not in found_cols]
        if missing:
            return False, (
                f"Faltan columnas obligatorias: {', '.join(missing)}. "
                f"Verifica que el archivo sea el correcto para este tipo."
            )

    # --- Validar que se puede detectar período ---
    if tipo in ('indicadores', 'indicadores_cierre', 'calidad'):
        periodo_ok = False
        for row in reversed(rows[-15:]):
            for cell in row:
                if cell and isinstance(cell, str) and len(cell) > 10:
                    m, a = _extract_period(cell)
                    if m and a:
                        periodo_ok = True
                        break
            if periodo_ok:
                break
        if not periodo_ok:
            return False, (
                "No se encontró el período (mes/año) en el texto de filtros al final del archivo. "
                "Asegúrate de que el Excel incluya el texto 'Filtros aplicados' con el mes y año."
            )

    return True, None


def peek_mes_anio(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Export']
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    for row in reversed(rows[-15:]):
        for cell in row:
            if cell and isinstance(cell, str) and len(cell) > 10:
                mes, anio = _extract_period(cell)
                if mes and anio:
                    return mes, anio
    return None, None


def load_indicadores(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Export']
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    mes, anio = None, None
    for row in reversed(rows[-15:]):
        for cell in row:
            if cell and isinstance(cell, str) and len(cell) > 10:
                mes, anio = _extract_period(cell)
                if mes and anio:
                    break
        if mes and anio:
            break

    if not mes or not anio:
        raise ValueError(
            "No se pudo detectar mes/año. "
            "Verifica que el texto de filtros al final del Excel contenga el mes y año."
        )

    header_idx = _find_header_row(rows)
    header = rows[header_idx]
    col = {}
    for i, h in enumerate(header):
        if h:
            col[str(h).strip()] = i

    def fval(row, name, default=None):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        v = row[idx]
        if v is None:
            return default
        try:
            return float(v)
        except (ValueError, TypeError):
            return default

    def sval(row, name, default=None):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        v = row[idx]
        return str(v).strip() if v is not None else default

    agentes = []
    now = datetime.now().isoformat()
    skip_words = {'total', 'agente', 'subtotal', 'none', '', 'supervisor', 'equipo'}

    for row in rows[header_idx + 1:]:
        if not row or all(c is None for c in row):
            continue
        agente = sval(row, 'Agente')
        if not agente or agente.lower() in skip_words:
            continue

        agentes.append({
            'mes': mes, 'anio': anio,
            'equipo': sval(row, 'Equipo'),
            'supervisor': sval(row, 'Supervisor'),
            'agente': agente,
            'atenciones': int(fval(row, 'Atenciones Agente', 0) or 0),
            'prom_chat_dia': fval(row, 'Prom. Chat x Día'),
            'productividad': fval(row, 'Productividad'),
            'tmo': fval(row, 'TMO'),
            'nps': fval(row, 'NPS Agente'),
            'resolutividad': fval(row, 'Resolutividad Agente'),
            'saludo_1min': fval(row, 'Saludo 1 Min'),
            'uso_resumen': fval(row, '% Uso Resumen'),
            'cierre_inactividad': fval(row, '% cierre inactividad 2'),
            'tiempo_activo': fval(row, '% Tiempo activo'),
            'saludo_2min': fval(row, 'Saludo 2 Min'),
            'factor_servicio': fval(row, 'Factor Servicio'),
            'espera_saludo_5min': fval(row, 'Espera + Saludo 5 Min'),
            'peso_atencion': fval(row, 'Peso Atención'),
            'peso_nps': fval(row, 'Peso NPS'),
            'promotor': int(fval(row, 'Promotor', 0) or 0),
            'neutro': int(fval(row, 'Neutro', 0) or 0),
            'detractor': int(fval(row, 'Detractor', 0) or 0),
            'resolutivo': int(fval(row, 'Resolutivo', 0) or 0),
            'no_resolutivo': int(fval(row, 'No Resolutivo', 0) or 0),
            'updated_at': now,
        })

    if not agentes:
        raise ValueError(
            "No se encontraron agentes en el archivo. "
            "Verifica que la hoja se llame 'Export' y tenga la estructura correcta."
        )

    conn = get_db()
    try:
        conn.execute('DELETE FROM indicadores WHERE mes=? AND anio=?', (mes, anio))
        conn.executemany('''
            INSERT INTO indicadores (mes, anio, equipo, supervisor, agente, atenciones,
                prom_chat_dia, productividad, tmo, nps, resolutividad, saludo_1min,
                uso_resumen, cierre_inactividad, tiempo_activo, saludo_2min,
                factor_servicio, espera_saludo_5min, peso_atencion, peso_nps,
                promotor, neutro, detractor, resolutivo, no_resolutivo, updated_at)
            VALUES (:mes, :anio, :equipo, :supervisor, :agente, :atenciones,
                :prom_chat_dia, :productividad, :tmo, :nps, :resolutividad, :saludo_1min,
                :uso_resumen, :cierre_inactividad, :tiempo_activo, :saludo_2min,
                :factor_servicio, :espera_saludo_5min, :peso_atencion, :peso_nps,
                :promotor, :neutro, :detractor, :resolutivo, :no_resolutivo, :updated_at)
        ''', agentes)
        conn.execute('''
            INSERT INTO carga_log (fuente, mes, anio, updated_at, registros)
            VALUES ('indicadores', ?, ?, ?, ?)
            ON CONFLICT(fuente, mes, anio) DO UPDATE
              SET updated_at=excluded.updated_at, registros=excluded.registros
        ''', (mes, anio, now, len(agentes)))
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return mes, anio, len(agentes)


def _extract_filtros(rows):
    """
    Busca el bloque 'Filtros aplicados:' al final del Excel y retorna
    las líneas como texto limpio, ej:
    'Month es April\nDay no es 27, 28, 29 o 30\nYear es 2026\n...'
    """
    lines = []
    in_filtros = False
    # Recorre las últimas 40 filas buscando el bloque
    for row in rows[-40:]:
        for cell in row:
            if cell is None:
                continue
            txt = str(cell).strip()
            if not txt:
                continue
            if 'filtros aplicados' in txt.lower():
                in_filtros = True
                # La misma celda puede ya tener contenido útil después de ':'
                after = txt.split(':', 1)[-1].strip()
                if after:
                    lines.append(after)
                continue
            if in_filtros and txt:
                lines.append(txt)
    return '\n'.join(lines) if lines else None


def load_indicadores_cierre(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Export']
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    mes, anio = None, None
    for row in reversed(rows[-15:]):
        for cell in row:
            if cell and isinstance(cell, str) and len(cell) > 10:
                mes, anio = _extract_period(cell)
                if mes and anio:
                    break
        if mes and anio:
            break

    if not mes or not anio:
        raise ValueError(
            "No se pudo detectar mes/año. "
            "Verifica que el texto de filtros al final del Excel contenga el mes y año."
        )

    header_idx = _find_header_row(rows)
    header = rows[header_idx]
    col = {}
    for i, h in enumerate(header):
        if h:
            col[str(h).strip()] = i

    def fval(row, name, default=None):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        v = row[idx]
        if v is None:
            return default
        try:
            return float(v)
        except (ValueError, TypeError):
            return default

    def sval(row, name, default=None):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        v = row[idx]
        return str(v).strip() if v is not None else default

    agentes = []
    now = datetime.now().isoformat()
    skip_words = {'total', 'agente', 'subtotal', 'none', '', 'supervisor', 'equipo'}

    for row in rows[header_idx + 1:]:
        if not row or all(c is None for c in row):
            continue
        agente = sval(row, 'Agente')
        if not agente or agente.lower() in skip_words:
            continue

        agentes.append({
            'mes': mes, 'anio': anio,
            'equipo': sval(row, 'Equipo'),
            'supervisor': sval(row, 'Supervisor'),
            'agente': agente,
            'atenciones': int(fval(row, 'Atenciones Agente', 0) or 0),
            'prom_chat_dia': fval(row, 'Prom. Chat x Día'),
            'productividad': fval(row, 'Productividad'),
            'tmo': fval(row, 'TMO'),
            'nps': fval(row, 'NPS Agente'),
            'resolutividad': fval(row, 'Resolutividad Agente'),
            'saludo_1min': fval(row, 'Saludo 1 Min'),
            'uso_resumen': fval(row, '% Uso Resumen'),
            'cierre_inactividad': fval(row, '% cierre inactividad 2'),
            'tiempo_activo': fval(row, '% Tiempo activo'),
            'saludo_2min': fval(row, 'Saludo 2 Min'),
            'factor_servicio': fval(row, 'Factor Servicio'),
            'espera_saludo_5min': fval(row, 'Espera + Saludo 5 Min'),
            'peso_atencion': fval(row, 'Peso Atención'),
            'peso_nps': fval(row, 'Peso NPS'),
            'promotor': int(fval(row, 'Promotor', 0) or 0),
            'neutro': int(fval(row, 'Neutro', 0) or 0),
            'detractor': int(fval(row, 'Detractor', 0) or 0),
            'resolutivo': int(fval(row, 'Resolutivo', 0) or 0),
            'no_resolutivo': int(fval(row, 'No Resolutivo', 0) or 0),
            'updated_at': now,
        })

    if not agentes:
        raise ValueError(
            "No se encontraron agentes en el archivo. "
            "Verifica que la hoja se llame 'Export' y tenga la estructura correcta."
        )

    filtros_txt = _extract_filtros(rows)

    conn = get_db()
    try:
        conn.execute('DELETE FROM indicadores_cierre WHERE mes=? AND anio=?', (mes, anio))
        conn.executemany('''
            INSERT INTO indicadores_cierre (mes, anio, equipo, supervisor, agente, atenciones,
                prom_chat_dia, productividad, tmo, nps, resolutividad, saludo_1min,
                uso_resumen, cierre_inactividad, tiempo_activo, saludo_2min,
                factor_servicio, espera_saludo_5min, peso_atencion, peso_nps,
                promotor, neutro, detractor, resolutivo, no_resolutivo, updated_at)
            VALUES (:mes, :anio, :equipo, :supervisor, :agente, :atenciones,
                :prom_chat_dia, :productividad, :tmo, :nps, :resolutividad, :saludo_1min,
                :uso_resumen, :cierre_inactividad, :tiempo_activo, :saludo_2min,
                :factor_servicio, :espera_saludo_5min, :peso_atencion, :peso_nps,
                :promotor, :neutro, :detractor, :resolutivo, :no_resolutivo, :updated_at)
        ''', agentes)
        conn.execute('''
            INSERT INTO carga_log (fuente, mes, anio, updated_at, registros)
            VALUES ('indicadores_cierre', ?, ?, ?, ?)
            ON CONFLICT(fuente, mes, anio) DO UPDATE
              SET updated_at=excluded.updated_at, registros=excluded.registros
        ''', (mes, anio, now, len(agentes)))
        if filtros_txt:
            conn.execute('''
                INSERT INTO cierre_filtros (mes, anio, filtros, updated_at)
                VALUES (?, ?, ?, ?)
                ON CONFLICT(mes, anio) DO UPDATE
                  SET filtros=excluded.filtros, updated_at=excluded.updated_at
            ''', (mes, anio, filtros_txt, now))
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return mes, anio, len(agentes)


def load_nps(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        raise ValueError("El archivo NPS está vacío.")

    header = rows[0]
    col = {}
    for i, h in enumerate(header):
        if h:
            col[str(h).strip()] = i

    def gval(row, name, default=None):
        idx = col.get(name)
        if idx is None or idx >= len(row):
            return default
        v = row[idx]
        return v if v is not None else default

    records = []
    month_set = set()

    for row in rows[1:]:
        if not row or all(c is None for c in row):
            continue
        agente = gval(row, 'Agente')
        if not agente:
            continue

        mes = _parse_month(gval(row, 'Fecha - Month'))
        day_raw = gval(row, 'Fecha - Day')
        try:
            day = int(float(day_raw)) if day_raw is not None else None
        except (ValueError, TypeError):
            day = None

        nps_raw = gval(row, 'NPS')
        try:
            nps_int = int(float(nps_raw)) if nps_raw is not None else None
        except (ValueError, TypeError):
            nps_int = None

        if mes:
            month_set.add(mes)

        records.append({
            'mes': mes,
            'fecha_day': day,
            'id_parlo': str(gval(row, 'idParlo', '') or ''),
            'agente': str(agente).strip(),
            'agent_group': str(gval(row, 'agentGroup', '') or ''),
            'nps': nps_int,
            'nps_type': str(gval(row, 'npsType', '') or ''),
            'resolutividad': str(gval(row, 'Resolutividad', '') or ''),
            'supervisor': str(gval(row, 'Supervisor', '') or ''),
            'opinion': str(gval(row, 'Opinion', '') or ''),
            'agent_username': str(gval(row, 'agentUsername', '') or ''),
        })

    # Map each month to a year using indicadores as reference
    conn = get_db()
    month_year_map = {}
    missing = []
    for mes in month_set:
        row_db = conn.execute(
            'SELECT anio FROM indicadores WHERE mes=? ORDER BY anio DESC LIMIT 1', (mes,)
        ).fetchone()
        if row_db:
            month_year_map[mes] = row_db['anio']
        else:
            missing.append(mes)
    conn.close()
    if missing:
        nombres = ', '.join(f"{m} {datetime.now().year}" for m in missing)
        raise ValueError(
            f"Carga primero los indicadores de {nombres} antes de subir el NPS."
        )

    conn = get_db()
    try:
        for mes, anio in month_year_map.items():
            conn.execute('DELETE FROM nps_detalle WHERE mes=? AND anio=?', (mes, anio))

        final_records = []
        for r in records:
            anio = month_year_map.get(r['mes'], datetime.now().year)
            final_records.append({**r, 'anio': anio})

        conn.executemany('''
            INSERT INTO nps_detalle (mes, anio, fecha_day, id_parlo, agente, agent_group,
                nps, nps_type, resolutividad, supervisor, opinion, agent_username)
            VALUES (:mes, :anio, :fecha_day, :id_parlo, :agente, :agent_group,
                :nps, :nps_type, :resolutividad, :supervisor, :opinion, :agent_username)
        ''', final_records)
        now_nps = datetime.now().isoformat()
        for mes_log, anio_log in month_year_map.items():
            cnt = sum(1 for r in final_records if r['mes'] == mes_log)
            conn.execute('''
                INSERT INTO carga_log (fuente, mes, anio, updated_at, registros)
                VALUES ('nps', ?, ?, ?, ?)
                ON CONFLICT(fuente, mes, anio) DO UPDATE
                  SET updated_at=excluded.updated_at, registros=excluded.registros
            ''', (mes_log, anio_log, now_nps, cnt))
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return len(final_records), list(month_year_map.items())


def _normalizar(s):
    """Minúsculas sin tildes ni caracteres especiales, para matching flexible."""
    if not s:
        return ''
    nfkd = unicodedata.normalize('NFKD', str(s))
    return re.sub(r'[^a-z0-9 ]', '', ''.join(c for c in nfkd if not unicodedata.combining(c))).strip()


# ── Fuzzy matching para recontacto ────────────────────────────────────────────

_TILDE_MAP = str.maketrans('áéíóúüñÁÉÍÓÚÜÑ', 'aeiouunAEIOUUN')

def normalize_name(name):
    """
    Normalización para comparación fuzzy:
    1. Minúsculas
    2. Eliminar tildes (á→a, é→e, etc.)
    3. Solo letras y espacios — caracteres no-alfa se ELIMINAN (no se convierten en
       espacio) para que '?' entre letras no parta los tokens (ej: 'Cataño' con ?
       corrupción → 'catao', no 'cata o').
    4. Colapsar espacios múltiples
    """
    if not name:
        return ''
    s = str(name).lower().translate(_TILDE_MAP)
    # Eliminar completamente los no-alpha-no-espacio (sin reemplazar por espacio)
    s = re.sub(r'[^a-z ]', '', s)
    return re.sub(r' +', ' ', s).strip()


def find_best_match(nombre_rec, nombres_ind):
    """
    Busca el nombre de indicadores que mejor coincide con nombre_rec.
    Estrategia (en orden de prioridad):
      1. Coincidencia exacta tras normalizar
      2. difflib con cutoff 0.82
      3. Token subset: todos los tokens del nombre más corto están en el más largo
         (maneja nombres con apellidos extra en cualquier lado)
      4. difflib con cutoff 0.65
    Retorna (nombre_mapeado, es_exacto).
    Si ninguna estrategia resuelve, retorna (nombre_rec, False).
    """
    norm_rec = normalize_name(nombre_rec)
    norm_map = {normalize_name(n): n for n in nombres_ind}
    normed_list = list(norm_map.keys())

    # 1. Exacto tras normalizar
    if norm_rec in norm_map:
        original = norm_map[norm_rec]
        return original, (original == nombre_rec)

    # 2. difflib 0.82 (errores tipográficos leves)
    matches = difflib.get_close_matches(norm_rec, normed_list, n=1, cutoff=0.82)
    if matches:
        resultado = norm_map[matches[0]]
        print(f"  [match 0.82] '{nombre_rec}' -> '{resultado}'")
        return resultado, False

    # 3. Token subset — para nombres con apellidos intermedios extra
    tokens_rec = set(norm_rec.split())
    best, best_score = None, 0
    for norm_ind, nombre_ind in norm_map.items():
        tokens_ind = set(norm_ind.split())
        if not tokens_ind or not tokens_rec:
            continue
        # tokens del más corto ⊆ tokens del más largo
        if tokens_ind.issubset(tokens_rec) or tokens_rec.issubset(tokens_ind):
            score = len(tokens_ind & tokens_rec)
            if score > best_score:
                best_score = score
                best = nombre_ind
    if best:
        print(f"  [match subset ({best_score}t)] '{nombre_rec}' -> '{best}'")
        return best, False

    # 4. difflib 0.65 (fallback para typos más severos)
    matches = difflib.get_close_matches(norm_rec, normed_list, n=1, cutoff=0.65)
    if matches:
        resultado = norm_map[matches[0]]
        print(f"  [match 0.65] '{nombre_rec}' -> '{resultado}'")
        return resultado, False

    # Sin match
    return nombre_rec, False


def rematch_recontacto(mes, anio):
    """
    Re-aplica el fuzzy matching sobre datos de recontacto ya cargados en la DB,
    sin necesidad de re-subir el archivo.
    Retorna (cnt_exacto, cnt_fuzzy, cnt_sin, mappings).
    """
    conn = get_db()
    rec_rows = conn.execute(
        'SELECT id, agente FROM recontacto WHERE mes=? AND anio=?', (mes, anio)
    ).fetchall()
    ind_nombres = [r['agente'] for r in conn.execute(
        'SELECT DISTINCT agente FROM indicadores WHERE mes=? AND anio=?', (mes, anio)
    ).fetchall()]

    cnt_exacto = cnt_fuzzy = cnt_sin = 0
    mappings = []
    now = datetime.now().isoformat()

    try:
        for rec in rec_rows:
            nombre_orig = rec['agente']
            if not ind_nombres:
                cnt_sin += 1
                continue
            nombre_mapeado, es_exacto = find_best_match(nombre_orig, ind_nombres)
            if nombre_mapeado != nombre_orig:
                conn.execute(
                    'UPDATE recontacto SET agente=? WHERE id=?',
                    (nombre_mapeado, rec['id'])
                )
                cnt_fuzzy += 1
                mappings.append((nombre_orig, nombre_mapeado))
            elif nombre_orig in ind_nombres:
                cnt_exacto += 1
            else:
                cnt_sin += 1

        # Actualizar tabla de auditoría
        conn.execute(
            'DELETE FROM nombre_mapping WHERE fuente=? AND mes=? AND anio=?',
            ('recontacto', mes, anio)
        )
        if mappings:
            conn.executemany('''
                INSERT INTO nombre_mapping
                    (fuente, mes, anio, nombre_original, nombre_mapeado, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', [('recontacto', mes, anio, o, m, now) for o, m in mappings])

        conn.commit()
        print(f"  Rematch {mes} {anio}: exacto={cnt_exacto}, fuzzy={cnt_fuzzy}, sin={cnt_sin}")
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return cnt_exacto, cnt_fuzzy, cnt_sin, mappings


def load_calidad(filepath):
    """
    Lee el Excel de Pauta de Calidad (hoja 'Export').
    Columnas relevantes: Ejecutivo, % Nota (decimal 0-1).
    Detecta mes/año desde el texto de filtros al fondo.
    Actualiza la columna `calidad` en la tabla `indicadores`.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Export']
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # Detectar mes/año desde los últimos renglones
    mes, anio = None, None
    for row in reversed(rows[-15:]):
        for cell in row:
            if cell and isinstance(cell, str) and len(cell) > 10:
                mes, anio = _extract_period(cell)
                if mes and anio:
                    break
        if mes and anio:
            break

    if not mes or not anio:
        raise ValueError(
            "No se pudo detectar mes/año en el archivo de calidad. "
            "Verifica que el texto de filtros al final contenga el mes y año."
        )

    # Encontrar fila de encabezado (buscar 'Ejecutivo')
    header_idx = 0
    for i, row in enumerate(rows[:15]):
        if row and any(str(c).strip() == 'Ejecutivo' for c in row if c):
            header_idx = i
            break

    header = rows[header_idx]
    col = {str(h).strip(): i for i, h in enumerate(header) if h}

    idx_ejec  = col.get('Ejecutivo')
    idx_nota  = col.get('% Nota')

    if idx_ejec is None or idx_nota is None:
        raise ValueError("No se encontraron las columnas 'Ejecutivo' y '% Nota' en el archivo.")

    # Leer filas de agentes (excluir totales/subtotales)
    calidad_rows = []
    skip_words = {'total', 'none', '', 'ejecutivo'}
    for row in rows[header_idx + 1:]:
        if not row or all(c is None for c in row):
            continue
        if idx_ejec >= len(row) or row[idx_ejec] is None:
            continue
        nombre = str(row[idx_ejec]).strip()
        if nombre.lower() in skip_words:
            continue
        nota = row[idx_nota] if idx_nota < len(row) else None
        try:
            nota_float = float(nota) if nota is not None else None
        except (ValueError, TypeError):
            nota_float = None
        if nota_float is not None:
            calidad_rows.append({'nombre': nombre, 'calidad': nota_float})

    if not calidad_rows:
        raise ValueError("No se encontraron registros de calidad en el archivo.")

    # Obtener agentes de indicadores para ese período
    conn = get_db()
    ind_rows = conn.execute(
        'SELECT agente FROM indicadores WHERE mes=? AND anio=?', (mes, anio)
    ).fetchall()
    agentes_bd = [r['agente'] for r in ind_rows]

    if not agentes_bd:
        raise ValueError(
            f"No hay indicadores cargados para {mes} {anio}. "
            "Carga primero el archivo de indicadores."
        )

    actualizados = 0
    no_encontrados = []
    mappings = []   # (nombre_original, nombre_mapeado) para auditoría
    now = datetime.now().isoformat()

    try:
        for item in calidad_rows:
            nombre_excel = item['nombre']
            calidad_val  = item['calidad']

            agente_bd, es_exacto = find_best_match(nombre_excel, agentes_bd)

            if agente_bd and agente_bd != nombre_excel:
                mappings.append((nombre_excel, agente_bd))

            # Verificar que el match encontrado realmente existe en la BD
            if agente_bd in agentes_bd:
                conn.execute(
                    'UPDATE indicadores SET calidad=? WHERE agente=? AND mes=? AND anio=?',
                    (calidad_val, agente_bd, mes, anio)
                )
                actualizados += 1
            else:
                no_encontrados.append(nombre_excel)

        conn.execute('''
            INSERT INTO carga_log (fuente, mes, anio, updated_at, registros)
            VALUES ('calidad', ?, ?, ?, ?)
            ON CONFLICT(fuente, mes, anio) DO UPDATE
              SET updated_at=excluded.updated_at, registros=excluded.registros
        ''', (mes, anio, now, actualizados))

        # Guardar mapeos fuzzy para auditoría
        conn.execute(
            'DELETE FROM nombre_mapping WHERE fuente=? AND mes=? AND anio=?',
            ('calidad', mes, anio)
        )
        if mappings:
            conn.executemany('''
                INSERT INTO nombre_mapping (fuente, mes, anio, nombre_original, nombre_mapeado, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', [('calidad', mes, anio, o, m, now) for o, m in mappings])

        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return mes, anio, actualizados, no_encontrados


def load_recontacto(filepath):
    """
    Lee el Excel de Recontacto (hoja 'Export').
    Columnas relevantes: ASESOR, % Rec, Cli Unico, Llamadas.
    Período desde última fila: formato "AÑO_MES es YYYYMM" (ej: 202606 → Jun 2026).
    Nombres en MAYÚSCULAS → str.title() para coincidir con indicadores.
    Upsert: DELETE WHERE mes=? AND anio=? + INSERT.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb['Export']
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # Detectar mes/año desde últimas filas: buscar patrón YYYYMM de 6 dígitos
    mes, anio = None, None
    for row in reversed(rows[-15:]):
        for cell in row:
            if cell and isinstance(cell, str):
                m = re.search(r'\b(20\d{2})(\d{2})\b', str(cell))
                if m:
                    anio = int(m.group(1))
                    mes = MONTH_NUM_MAP.get(int(m.group(2)))
                    if mes and anio:
                        break
            elif cell and isinstance(cell, (int, float)):
                # Puede estar como número entero 202606
                s = str(int(cell))
                m = re.match(r'^(20\d{2})(\d{2})$', s)
                if m:
                    anio = int(m.group(1))
                    mes = MONTH_NUM_MAP.get(int(m.group(2)))
                    if mes and anio:
                        break
        if mes and anio:
            break

    # Fallback: intentar con _extract_period normal
    if not mes or not anio:
        for row in reversed(rows[-15:]):
            for cell in row:
                if cell and isinstance(cell, str) and len(cell) > 5:
                    mes, anio = _extract_period(cell)
                    if mes and anio:
                        break
            if mes and anio:
                break

    if not mes or not anio:
        raise ValueError(
            "No se pudo detectar mes/año en el archivo de recontacto. "
            "Verifica que la última fila contenga el período en formato YYYYMM."
        )

    # Encontrar fila de encabezado con columna ASESOR
    header_idx = 0
    for i, row in enumerate(rows[:15]):
        if row and any(str(c).strip().upper() == 'ASESOR' for c in row if c):
            header_idx = i
            break

    header = rows[header_idx]
    col = {str(h).strip(): i for i, h in enumerate(header) if h}

    idx_asesor   = col.get('ASESOR')
    idx_pct_rec  = col.get('% Rec')
    idx_cli      = col.get('Cli Unico')
    idx_llamadas = col.get('Llamadas')

    if idx_asesor is None or idx_pct_rec is None:
        raise ValueError("No se encontraron las columnas 'ASESOR' y '% Rec' en el archivo.")

    skip_words = {'total', 'none', '', 'asesor'}
    records = []
    now = datetime.now().isoformat()

    for row in rows[header_idx + 1:]:
        if not row or all(c is None for c in row):
            continue
        if idx_asesor >= len(row) or row[idx_asesor] is None:
            continue
        asesor_raw = str(row[idx_asesor]).strip()
        if asesor_raw.lower() in skip_words:
            continue
        # Convertir MAYÚSCULAS a Title Case para coincidir con indicadores
        agente = asesor_raw.title()

        def _get_float(row, idx):
            if idx is None or idx >= len(row) or row[idx] is None:
                return None
            try:
                return float(row[idx])
            except (ValueError, TypeError):
                return None

        def _get_int(row, idx):
            v = _get_float(row, idx)
            return int(v) if v is not None else None

        pct_rec   = _get_float(row, idx_pct_rec)
        cli_unico = _get_int(row, idx_cli)
        llamadas  = _get_int(row, idx_llamadas)

        if pct_rec is not None:
            records.append({
                'mes': mes, 'anio': anio,
                'agente': agente,
                'pct_rec': pct_rec,
                'cli_unico': cli_unico,
                'llamadas': llamadas,
                'updated_at': now,
            })

    if not records:
        raise ValueError("No se encontraron registros de recontacto en el archivo.")

    # ── Fuzzy match contra nombres de indicadores ─────────────────────────────
    conn = get_db()
    ind_nombres = [
        r['agente'] for r in conn.execute(
            'SELECT DISTINCT agente FROM indicadores WHERE mes=? AND anio=?',
            (mes, anio)
        ).fetchall()
    ]
    conn.close()

    cnt_exacto = 0
    cnt_fuzzy  = 0
    cnt_sin    = 0
    mappings   = []  # [(nombre_original, nombre_mapeado)]

    for rec in records:
        nombre_orig = rec['agente']
        if not ind_nombres:
            # Sin indicadores cargados: guardar tal cual
            cnt_sin += 1
            continue

        nombre_mapeado, es_exacto = find_best_match(nombre_orig, ind_nombres)

        if nombre_mapeado == nombre_orig and nombre_orig not in ind_nombres:
            # Sin match alguno
            cnt_sin += 1
        elif es_exacto or nombre_orig == nombre_mapeado:
            cnt_exacto += 1
        else:
            cnt_fuzzy += 1
            mappings.append((nombre_orig, nombre_mapeado))

        rec['agente'] = nombre_mapeado

    print(f"  Recontacto match → exacto: {cnt_exacto}, fuzzy: {cnt_fuzzy}, sin match: {cnt_sin}")

    conn = get_db()
    try:
        conn.execute('DELETE FROM recontacto WHERE mes=? AND anio=?', (mes, anio))
        conn.executemany('''
            INSERT INTO recontacto (mes, anio, agente, pct_rec, cli_unico, llamadas, updated_at)
            VALUES (:mes, :anio, :agente, :pct_rec, :cli_unico, :llamadas, :updated_at)
        ''', records)
        conn.execute('''
            INSERT INTO carga_log (fuente, mes, anio, updated_at, registros)
            VALUES ('recontacto', ?, ?, ?, ?)
            ON CONFLICT(fuente, mes, anio) DO UPDATE
              SET updated_at=excluded.updated_at, registros=excluded.registros
        ''', (mes, anio, now, len(records)))
        # Guardar mapeos fuzzy para auditoría
        conn.execute(
            'DELETE FROM nombre_mapping WHERE fuente=? AND mes=? AND anio=?',
            ('recontacto', mes, anio)
        )
        if mappings:
            conn.executemany('''
                INSERT INTO nombre_mapping (fuente, mes, anio, nombre_original, nombre_mapeado, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', [('recontacto', mes, anio, orig, mapeado, now) for orig, mapeado in mappings])
        conn.commit()
    except Exception:
        conn.rollback()
        conn.close()
        raise
    conn.close()
    return mes, anio, len(records), cnt_fuzzy, mappings


if __name__ == '__main__':
    init_db()
    print(f"DB inicializada en: {DB_PATH}")

    indicadores_file = None
    nps_file = None
    for f in os.listdir(DATA_DIR):
        fl = f.lower()
        if fl.endswith('.xlsx'):
            if fl.startswith('indicadores'):
                indicadores_file = os.path.join(DATA_DIR, f)
            elif fl.startswith('nps') or fl.startswith('data'):
                nps_file = os.path.join(DATA_DIR, f)

    if indicadores_file:
        print(f"Cargando indicadores: {indicadores_file}")
        mes, anio, count = load_indicadores(indicadores_file)
        print(f"  → {count} agentes cargados para {mes} {anio}")
    else:
        print("No se encontró archivo de indicadores en data/")

    if nps_file:
        print(f"Cargando NPS: {nps_file}")
        count, periodos = load_nps(nps_file)
        print(f"  → {count} registros cargados, períodos: {periodos}")
    else:
        print("No se encontró archivo NPS en data/")
