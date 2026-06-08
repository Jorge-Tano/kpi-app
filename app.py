import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

import time
import shutil
import threading
from flask import Flask, render_template, request, jsonify, session, redirect, url_for
import load_data
import config

# ── BACKUP AUTOMÁTICO ────────────────────────────────────────────────────────
BACKUP_DIR      = config.BACKUP_DIR
BACKUP_INTERVAL = config.BACKUP_INTERVAL
MAX_BACKUPS     = config.MAX_BACKUPS

def _do_backup():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    db_src = load_data.DB_PATH
    if not os.path.exists(db_src):
        return
    ts   = time.strftime('%Y%m%d_%H%M%S')
    dest = os.path.join(BACKUP_DIR, f'kpi_{ts}.db')
    shutil.copy2(db_src, dest)
    # Limpiar backups viejos
    backups = sorted(
        [f for f in os.listdir(BACKUP_DIR) if f.startswith('kpi_') and f.endswith('.db')]
    )
    for old in backups[:-MAX_BACKUPS]:
        try:
            os.remove(os.path.join(BACKUP_DIR, old))
        except OSError:
            pass
    print(f'[backup] {dest}')

def _backup_loop():
    # Espera 60 s al arrancar para no chocar con init_db
    time.sleep(60)
    while True:
        try:
            _do_backup()
        except Exception as e:
            print(f'[backup] Error: {e}')
        time.sleep(BACKUP_INTERVAL)

def start_backup_thread():
    # use_reloader arranca el proceso dos veces; solo correr en el proceso hijo
    if os.environ.get('WERKZEUG_RUN_MAIN') == 'true' or not os.environ.get('WERKZEUG_RUN_MAIN'):
        t = threading.Thread(target=_backup_loop, daemon=True, name='backup')
        t.start()

app = Flask(__name__)

# ── Cache en memoria (TTL 5 min) ──────────────────────────────────────────────
_api_cache: dict = {}
CACHE_TTL = 300  # segundos

def _cache_get(key):
    entry = _api_cache.get(key)
    if entry and (time.time() - entry['ts']) < CACHE_TTL:
        return entry['data']
    return None

def _cache_set(key, data):
    _api_cache[key] = {'data': data, 'ts': time.time()}

def _cache_bust():
    """Invalida todo el cache cuando se suben datos nuevos."""
    _api_cache.clear()
app.secret_key = config.SECRET_KEY

# ── Contraseña del panel supervisor ──────────────────────────────────────────
SUPERVISOR_PASSWORD = config.SUPERVISOR_PASSWORD

DATA_DIR = config.DATA_DIR
TEMP_IND = os.path.join(DATA_DIR, '_temp_indicadores.xlsx')
TEMP_IND_CIERRE = os.path.join(DATA_DIR, '_temp_indicadores_cierre.xlsx')
TEMP_NPS = os.path.join(DATA_DIR, '_temp_nps.xlsx')
TEMP_REC = os.path.join(DATA_DIR, '_temp_recontacto.xlsx')

MONTH_ORDER = {
    'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
    'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12,
}


def norm_sup(name):
    if name and isinstance(name, str):
        return name.replace(' - CO', '').strip()
    return name


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/supervisor/login', methods=['GET', 'POST'])
def supervisor_login():
    error = None
    if request.method == 'POST':
        if request.form.get('password') == SUPERVISOR_PASSWORD:
            session['supervisor_ok'] = True
            return redirect(url_for('supervisor'))
        error = 'Contraseña incorrecta'
    return render_template('supervisor_login.html', error=error)


@app.route('/supervisor/logout')
def supervisor_logout():
    session.pop('supervisor_ok', None)
    return redirect(url_for('supervisor_login'))


@app.route('/supervisor')
def supervisor():
    if not session.get('supervisor_ok'):
        return redirect(url_for('supervisor_login'))
    return render_template('supervisor.html')


@app.route('/api/meses')
def api_meses():
    try:
        load_data.init_db()
        conn = load_data.get_db()
        rows = conn.execute(
            'SELECT DISTINCT mes, anio FROM indicadores'
        ).fetchall()
        conn.close()
        result = sorted(
            [{'mes': r['mes'], 'anio': r['anio']} for r in rows],
            key=lambda x: (x['anio'], MONTH_ORDER.get(x['mes'], 0))
        )
        return jsonify(result)
    except Exception:
        return jsonify([])


@app.route('/api/buscar')
def api_buscar():
    q = request.args.get('q', '').strip()
    if len(q) < 2:
        return jsonify([])
    try:
        conn = load_data.get_db()
        rows = conn.execute(
            '''SELECT DISTINCT agente, supervisor, equipo FROM indicadores
               WHERE agente LIKE ? ORDER BY agente LIMIT 20''',
            (f'%{q}%',)
        ).fetchall()
        conn.close()
        return jsonify([{
            'agente': r['agente'],
            'supervisor': norm_sup(r['supervisor']),
            'equipo': r['equipo'],
        } for r in rows])
    except Exception:
        return jsonify([])


@app.route('/api/kpis')
def api_kpis():
    agente = request.args.get('agente', '')
    mes = request.args.get('mes', '')
    anio = request.args.get('anio', '')
    try:
        conn = load_data.get_db()
        row = conn.execute(
            'SELECT * FROM indicadores WHERE agente=? AND mes=? AND anio=?',
            (agente, mes, int(anio))
        ).fetchone()
        if not row:
            conn.close()
            return jsonify({'error': 'Agente no encontrado para ese período'}), 404

        nps_rows = conn.execute(
            '''SELECT nps, nps_type, resolutividad, fecha_day, opinion
               FROM nps_detalle WHERE agente=? AND mes=? AND anio=?
               ORDER BY fecha_day''',
            (agente, mes, int(anio))
        ).fetchall()

        nps_day_rows = conn.execute(
            '''SELECT fecha_day,
                 SUM(CASE WHEN nps_type='Promotor'  THEN 1 ELSE 0 END) as promotores,
                 SUM(CASE WHEN nps_type='Neutro'    THEN 1 ELSE 0 END) as neutros,
                 SUM(CASE WHEN nps_type='Detractor' THEN 1 ELSE 0 END) as detractores,
                 SUM(CASE WHEN resolutividad LIKE '%No%' THEN 1 ELSE 0 END) as no_resolutivos,
                 SUM(CASE WHEN resolutividad NOT LIKE '%No%' AND resolutividad != '' THEN 1 ELSE 0 END) as resolutivos,
                 COUNT(*) as total
               FROM nps_detalle
               WHERE agente=? AND mes=? AND anio=?
               GROUP BY fecha_day ORDER BY fecha_day''',
            (agente, mes, int(anio))
        ).fetchall()

        hist_rows = conn.execute(
            '''SELECT mes, anio, nps, productividad, resolutividad,
                      tmo, cierre_inactividad, tiempo_activo, calidad
               FROM indicadores WHERE agente=?''',
            (agente,)
        ).fetchall()

        rec_row = conn.execute(
            'SELECT pct_rec FROM recontacto WHERE agente=? AND mes=? AND anio=?',
            (agente, mes, int(anio))
        ).fetchone()
        recontacto_val = rec_row['pct_rec'] if rec_row else None

        conn.close()

        nps_by_day = {}
        comments = []
        for n in nps_rows:
            day = n['fecha_day']
            if day is not None:
                if day not in nps_by_day:
                    nps_by_day[day] = []
                if n['nps'] is not None:
                    nps_by_day[day].append(n['nps'])
            opinion = (n['opinion'] or '').strip()
            if opinion:
                comments.append({
                    'nps': n['nps'],
                    'tipo': n['nps_type'],
                    'dia': day,
                    'resolutividad': n['resolutividad'],
                    'opinion': opinion,
                })

        nps_line = sorted([
            {'dia': k, 'nps_avg': round(sum(v) / len(v), 2) if v else 0}
            for k, v in nps_by_day.items()
        ], key=lambda x: x['dia'])

        nps_por_dia = [
            {
                'dia':           r['fecha_day'],
                'promotores':    r['promotores']    or 0,
                'neutros':       r['neutros']       or 0,
                'detractores':   r['detractores']   or 0,
                'resolutivos':   r['resolutivos']   or 0,
                'no_resolutivos':r['no_resolutivos'] or 0,
                'total':         r['total']         or 0,
            }
            for r in nps_day_rows if r['fecha_day'] is not None
        ]

        hist_sorted = sorted(
            hist_rows,
            key=lambda h: (h['anio'], MONTH_ORDER.get(h['mes'], 0))
        )

        # ── Puntaje ───────────────────────────────────────────────────────────
        puntaje_data = None
        tipo_row = conn_p = None
        try:
            conn_p = load_data.get_db()
            tipo_row = conn_p.execute(
                'SELECT tipo FROM tipo_ejecutivo WHERE agente=? AND mes=? AND anio=?',
                (agente, mes, int(anio))
            ).fetchone()
            if tipo_row:
                tipo = tipo_row['tipo']
                metas_rows = conn_p.execute(
                    'SELECT kpi, meta, peso, inverso FROM metas WHERE tipo=? AND mes=? AND anio=?',
                    (tipo, mes, int(anio))
                ).fetchall()
                if metas_rows:
                    kpis_reales = {
                        'nps': row['nps'], 'tmo': row['tmo'],
                        'resolutividad': row['resolutividad'],
                        'productividad': row['productividad'],
                        'cierre_inactividad': row['cierre_inactividad'],
                        'tiempo_activo': row['tiempo_activo'],
                        'calidad': row['calidad'] if 'calidad' in row.keys() else None,
                        'recontacto': recontacto_val,
                    }
                    result = load_data.calcular_puntaje(
                        kpis_reales,
                        [dict(r) for r in metas_rows]
                    )
                    result['tipo'] = tipo
                    puntaje_data = result
        except Exception:
            pass
        finally:
            if conn_p:
                conn_p.close()

        return jsonify({
            'agente': row['agente'],
            'supervisor': norm_sup(row['supervisor']),
            'equipo': row['equipo'],
            'mes': row['mes'],
            'anio': row['anio'],
            'puntaje': puntaje_data,
            'kpis': {
                'atenciones': row['atenciones'],
                'prom_chat_dia': row['prom_chat_dia'],
                'productividad': row['productividad'],
                'tmo': row['tmo'],
                'nps': row['nps'],
                'resolutividad': row['resolutividad'],
                'saludo_1min': row['saludo_1min'],
                'uso_resumen': row['uso_resumen'],
                'cierre_inactividad': row['cierre_inactividad'],
                'tiempo_activo': row['tiempo_activo'],
                'calidad': row['calidad'] if 'calidad' in row.keys() else None,
                'recontacto': recontacto_val,
                'factor_servicio': row['factor_servicio'],
                'promotor': row['promotor'],
                'neutro': row['neutro'],
                'detractor': row['detractor'],
                'resolutivo': row['resolutivo'],
                'no_resolutivo': row['no_resolutivo'],
            },
            'nps_line': nps_line,
            'nps_por_dia': nps_por_dia,
            'comentarios': comments,
            'historico': [{
                'mes': h['mes'], 'anio': h['anio'],
                'nps': h['nps'],
                'productividad': h['productividad'],
                'resolutividad': h['resolutividad'],
                'tmo': h['tmo'],
                'cierre_inactividad': h['cierre_inactividad'],
                'tiempo_activo': h['tiempo_activo'],
                'calidad': h['calidad'] if 'calidad' in h.keys() else None,
            } for h in hist_sorted],
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/agentes')
def api_agentes():
    mes        = request.args.get('mes', '')
    anio       = request.args.get('anio', '')
    sup_filter = request.args.get('supervisor', '').strip()
    source     = request.args.get('source', 'indicadores')  # 'indicadores' o 'cierre'
    tabla      = 'indicadores_cierre' if source == 'cierre' else 'indicadores'
    cache_key  = f"agentes:{mes}:{anio}:{sup_filter}:{source}"
    cached = _cache_get(cache_key)
    if cached is not None:
        return jsonify(cached)
    try:
        conn = load_data.get_db()
        if sup_filter:
            rows = conn.execute(
                f'''SELECT agente, supervisor, equipo, nps, productividad, resolutividad,
                          tiempo_activo, atenciones, tmo, cierre_inactividad, calidad
                   FROM {tabla}
                   WHERE mes=? AND anio=?
                     AND (supervisor=? OR supervisor=? OR supervisor=?)
                   ORDER BY agente''',
                (mes, int(anio), sup_filter,
                 sup_filter + ' - CO',
                 sup_filter.replace(' - CO', ''))
            ).fetchall()
        else:
            rows = conn.execute(
                f'''SELECT agente, supervisor, equipo, nps, productividad, resolutividad,
                          tiempo_activo, atenciones, tmo, cierre_inactividad, calidad
                   FROM {tabla} WHERE mes=? AND anio=? ORDER BY agente''',
                (mes, int(anio))
            ).fetchall()
        # Tipos del período (con herencia del más reciente)
        tipo_rows = conn.execute(
            'SELECT agente, tipo FROM tipo_ejecutivo WHERE mes=? AND anio=?',
            (mes, int(anio))
        ).fetchall()
        tipos_map = {r['agente']: r['tipo'] for r in tipo_rows}

        MES_ORD = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,
                   'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}
        for r in rows:
            nombre = r['agente']
            if nombre not in tipos_map:
                hist = conn.execute(
                    'SELECT tipo, mes, anio FROM tipo_ejecutivo WHERE agente=?', (nombre,)
                ).fetchall()
                if hist:
                    ultimo = sorted(hist,
                        key=lambda x: (x['anio'], MES_ORD.get(x['mes'], 0)),
                        reverse=True)[0]
                    tipos_map[nombre] = ultimo['tipo']

        # Metas del período por tipo (con peso para calcular puntaje)
        metas_rows = conn.execute(
            'SELECT tipo, kpi, meta, peso, inverso FROM metas WHERE mes=? AND anio=?',
            (mes, int(anio))
        ).fetchall()
        metas_por_tipo     = {}   # {tipo: {kpi: {meta, inverso}}}  — para colores
        metas_list_por_tipo = {}  # {tipo: [{kpi,meta,peso,inverso}]} — para puntaje
        for m in metas_rows:
            t = m['tipo']
            if t not in metas_por_tipo:
                metas_por_tipo[t]      = {}
                metas_list_por_tipo[t] = []
            metas_por_tipo[t][m['kpi']] = {'meta': m['meta'], 'inverso': m['inverso']}
            metas_list_por_tipo[t].append(dict(m))

        # Indicadores completos para calcular puntaje
        # Si source=cierre usamos indicadores_cierre, sino indicadores
        kpis_full = conn.execute(
            f'''SELECT agente, nps, tmo, resolutividad, productividad,
                      cierre_inactividad, tiempo_activo, calidad
               FROM {tabla} WHERE mes=? AND anio=?''',
            (mes, int(anio))
        ).fetchall()
        kpis_full_map = {r['agente']: dict(r) for r in kpis_full}

        # Si source=cierre, calidad fallback desde indicadores diario
        if source == 'cierre':
            kpis_diario = conn.execute(
                '''SELECT agente, calidad FROM indicadores WHERE mes=? AND anio=?''',
                (mes, int(anio))
            ).fetchall()
            diario_map = {r['agente']: r['calidad'] for r in kpis_diario}
            for agente, kf in kpis_full_map.items():
                if kf.get('calidad') is None and agente in diario_map:
                    kf['calidad'] = diario_map[agente]

        # Recontacto para el período
        rec_rows = conn.execute(
            'SELECT agente, pct_rec FROM recontacto WHERE mes=? AND anio=?',
            (mes, int(anio))
        ).fetchall()
        rec_map = {r['agente']: r['pct_rec'] for r in rec_rows}

        conn.close()

        result = []
        for r in rows:
            tipo  = tipos_map.get(r['agente'])
            metas = metas_por_tipo.get(tipo, {}) if tipo else {}

            # Calidad con fallback para source=cierre
            calidad_val = r['calidad']
            if source == 'cierre' and calidad_val is None:
                kf_entry = kpis_full_map.get(r['agente'])
                if kf_entry:
                    calidad_val = kf_entry.get('calidad')

            puntaje_total = None
            if tipo and tipo in metas_list_por_tipo:
                kf = kpis_full_map.get(r['agente'])
                if kf:
                    kpis_reales = {
                        'nps': kf['nps'], 'tmo': kf['tmo'],
                        'resolutividad': kf['resolutividad'],
                        'productividad': kf['productividad'],
                        'cierre_inactividad': kf['cierre_inactividad'],
                        'tiempo_activo': kf['tiempo_activo'],
                        'calidad': kf['calidad'],
                        'recontacto': rec_map.get(r['agente']),
                    }
                    puntaje_total = load_data.calcular_puntaje(
                        kpis_reales, metas_list_por_tipo[tipo]
                    )['total']

            result.append({
                'agente': r['agente'],
                'supervisor': norm_sup(r['supervisor']),
                'equipo': r['equipo'],
                'nps': r['nps'],
                'productividad': r['productividad'],
                'resolutividad': r['resolutividad'],
                'tiempo_activo': r['tiempo_activo'],
                'atenciones': r['atenciones'],
                'tmo': r['tmo'],
                'cierre_inactividad': r['cierre_inactividad'],
                'calidad': calidad_val,
                'recontacto': rec_map.get(r['agente']),
                'metas': metas,
                'puntaje': puntaje_total,
            })
        _cache_set(cache_key, result)
        return jsonify(result)
    except Exception:
        return jsonify([])


@app.route('/api/top_ejecutivos')
def api_top_ejecutivos():
    """
    Devuelve top N mejores y peores ejecutivos promediando los últimos `meses` meses.
    Si kpi= está presente (ej. kpi=nps), ordena por ese KPI en lugar del puntaje compuesto.
    """
    n      = int(request.args.get('n', 5))
    meses  = int(request.args.get('meses', 3))
    kpi    = request.args.get('kpi', '').strip()   # si vacío → usa puntaje compuesto
    COLS_VALIDOS = {'nps','productividad','resolutividad','tmo',
                    'tiempo_activo','cierre_inactividad','calidad'}
    if kpi and kpi not in COLS_VALIDOS:
        kpi = ''
    cache_key = f"top:{n}:{meses}:{kpi}"
    cached = _cache_get(cache_key)
    if cached is not None:
        return jsonify(cached)
    try:
        conn = load_data.get_db()

        # 1. Últimos `meses` períodos distintos en indicadores
        periodos = conn.execute(
            '''SELECT DISTINCT mes, anio FROM indicadores
               ORDER BY anio DESC, mes DESC LIMIT ?''',
            (meses,)
        ).fetchall()
        if not periodos:
            conn.close()
            return jsonify({'top': [], 'bottom': [], 'periodos': []})

        periodos = sorted(periodos, key=lambda r: (r['anio'], MONTH_ORDER.get(r['mes'], 0)))

        agente_vals = {}   # agente -> [{mes, anio, valor}]
        agente_info = {}   # agente -> {supervisor, equipo}

        for periodo in periodos:
            mes_p, anio_p = periodo['mes'], periodo['anio']

            ind_rows = conn.execute(
                '''SELECT agente, supervisor, equipo, nps, tmo, resolutividad,
                          productividad, cierre_inactividad, tiempo_activo, calidad
                   FROM indicadores WHERE mes=? AND anio=?''',
                (mes_p, anio_p)
            ).fetchall()

            if kpi:
                for r in ind_rows:
                    ag = r['agente']
                    v  = r[kpi]
                    if ag not in agente_info:
                        agente_info[ag] = {'supervisor': r['supervisor'], 'equipo': r['equipo']}
                    if v is not None:
                        if ag not in agente_vals:
                            agente_vals[ag] = []
                        agente_vals[ag].append({'mes': mes_p, 'anio': anio_p, 'valor': v})
            else:
                metas_rows = conn.execute(
                    'SELECT tipo, kpi, meta, peso, inverso FROM metas WHERE mes=? AND anio=?',
                    (mes_p, anio_p)
                ).fetchall()
                metas_list = {}
                for m in metas_rows:
                    t = m['tipo']
                    if t not in metas_list:
                        metas_list[t] = []
                    metas_list[t].append(dict(m))

                tipos_rows = conn.execute(
                    'SELECT agente, tipo FROM tipo_ejecutivo WHERE mes=? AND anio=?',
                    (mes_p, anio_p)
                ).fetchall()
                tipos_map = {r['agente']: r['tipo'] for r in tipos_rows}

                rec_rows = conn.execute(
                    'SELECT agente, pct_rec FROM recontacto WHERE mes=? AND anio=?',
                    (mes_p, anio_p)
                ).fetchall()
                rec_map = {r['agente']: r['pct_rec'] for r in rec_rows}

                for r in ind_rows:
                    ag   = r['agente']
                    tipo = tipos_map.get(ag)
                    if ag not in agente_info:
                        agente_info[ag] = {'supervisor': r['supervisor'], 'equipo': r['equipo']}
                    if tipo and tipo in metas_list:
                        kpis_dict = {
                            'nps': r['nps'], 'tmo': r['tmo'],
                            'resolutividad': r['resolutividad'],
                            'productividad': r['productividad'],
                            'cierre_inactividad': r['cierre_inactividad'],
                            'tiempo_activo': r['tiempo_activo'],
                            'calidad': r['calidad'],
                            'recontacto': rec_map.get(ag),
                        }
                        pts = load_data.calcular_puntaje(kpis_dict, metas_list[tipo])['total']
                        if ag not in agente_vals:
                            agente_vals[ag] = []
                        agente_vals[ag].append({'mes': mes_p, 'anio': anio_p, 'valor': pts})

        conn.close()

        MES_SHORT = {'Jan':'Ene','Feb':'Feb','Mar':'Mar','Apr':'Abr','May':'May','Jun':'Jun',
                     'Jul':'Jul','Aug':'Ago','Sep':'Sep','Oct':'Oct','Nov':'Nov','Dec':'Dic'}

        # Promediar — mínimo 2 meses de datos
        promedios = []
        for ag, detalle in agente_vals.items():
            if len(detalle) < 2:
                continue
            avg = sum(d['valor'] for d in detalle) / len(detalle)
            promedios.append({
                'agente':      ag,
                'supervisor':  agente_info[ag]['supervisor'],
                'equipo':      agente_info[ag]['equipo'],
                'puntaje_avg': round(avg, 4),
                'meses':       len(detalle),
                'detalle':     [{'mes': d['mes'], 'anio': d['anio'],
                                 'label': MES_SHORT.get(d['mes'], d['mes']),
                                 'valor': round(d['valor'], 4)} for d in detalle],
            })

        inverso = kpi == 'tmo'
        promedios.sort(key=lambda x: x['puntaje_avg'], reverse=not inverso)

        for p in promedios:
            p['puntaje_avg'] = round(p['puntaje_avg'], 1)
            for d in p['detalle']:
                d['valor'] = round(d['valor'], 4)

        result_top = {
            'top':      promedios[:n],
            'bottom':   list(reversed(promedios[-n:])) if len(promedios) >= n else list(reversed(promedios)),
            'periodos': [{'mes': p['mes'], 'anio': p['anio']} for p in periodos],
            'kpi':      kpi,
        }
        _cache_set(cache_key, result_top)
        return jsonify(result_top)
    except Exception as e:
        return jsonify({'error': str(e), 'top': [], 'bottom': []}), 500


@app.route('/api/cierre_filtros')
def api_cierre_filtros():
    mes  = request.args.get('mes', '')
    anio = request.args.get('anio', '')
    if not mes or not anio:
        return jsonify({'filtros': None})
    try:
        conn = load_data.get_db()
        row  = conn.execute(
            'SELECT filtros FROM cierre_filtros WHERE mes=? AND anio=?',
            (mes, int(anio))
        ).fetchone()
        conn.close()
        return jsonify({'filtros': row['filtros'] if row else None})
    except Exception as e:
        return jsonify({'filtros': None, 'error': str(e)})


@app.route('/api/historico')
def api_historico():
    """Devuelve el historial mes a mes de un ejecutivo desde indicadores."""
    agente = request.args.get('agente', '').strip()
    meses_limit = int(request.args.get('meses', 12))
    if not agente:
        return jsonify([])
    try:
        conn = load_data.get_db()
        MES_ORD = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,
                   'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}
        rows = conn.execute(
            '''SELECT mes, anio, nps, productividad, resolutividad, tmo,
                      tiempo_activo, cierre_inactividad, calidad, recontacto, atenciones
               FROM indicadores
               WHERE agente=?
               ORDER BY anio DESC, mes DESC
               LIMIT ?''',
            (agente, meses_limit)
        ).fetchall()
        conn.close()
        # Ordenar cronológicamente
        result = sorted(
            [dict(r) for r in rows],
            key=lambda x: (x['anio'], MES_ORD.get(x['mes'], 0))
        )
        return jsonify(result)
    except Exception as e:
        return jsonify([])


@app.route('/api/alertas')
def api_alertas():
    """
    Compara el mes actual con el mes anterior y devuelve agentes con caída
    significativa en su puntaje compuesto (umbral configurable, default 8 pts).
    También detecta agentes con NPS < 0.60 (zona roja).
    """
    umbral = float(request.args.get('umbral', 8))
    sup_filter = request.args.get('supervisor', '').strip()
    try:
        conn = load_data.get_db()
        MES_ORD = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,
                   'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}

        # Últimos 2 períodos
        periodos = conn.execute(
            'SELECT DISTINCT mes, anio FROM indicadores ORDER BY anio DESC, mes DESC LIMIT 2'
        ).fetchall()
        if len(periodos) < 2:
            conn.close()
            return jsonify({'alertas': [], 'periodo_actual': None, 'periodo_anterior': None})

        periodos = sorted(periodos, key=lambda r: (r['anio'], MES_ORD.get(r['mes'], 0)))
        p_ant = periodos[0]
        p_act = periodos[1]

        def get_puntajes(mes_p, anio_p):
            ind_rows = conn.execute(
                'SELECT agente, supervisor, nps, tmo, resolutividad, productividad, '
                'cierre_inactividad, tiempo_activo, calidad FROM indicadores WHERE mes=? AND anio=?',
                (mes_p, anio_p)
            ).fetchall()
            metas_rows = conn.execute(
                'SELECT tipo, kpi, meta, peso, inverso FROM metas WHERE mes=? AND anio=?',
                (mes_p, anio_p)
            ).fetchall()
            metas_list = {}
            for m in metas_rows:
                t = m['tipo']
                if t not in metas_list:
                    metas_list[t] = []
                metas_list[t].append(dict(m))
            tipos_rows = conn.execute(
                'SELECT agente, tipo FROM tipo_ejecutivo WHERE mes=? AND anio=?',
                (mes_p, anio_p)
            ).fetchall()
            tipos_map = {r['agente']: r['tipo'] for r in tipos_rows}
            rec_rows = conn.execute(
                'SELECT agente, pct_rec FROM recontacto WHERE mes=? AND anio=?',
                (mes_p, anio_p)
            ).fetchall()
            rec_map = {r['agente']: r['pct_rec'] for r in rec_rows}

            result = {}
            for r in ind_rows:
                ag   = r['agente']
                tipo = tipos_map.get(ag)
                if tipo and tipo in metas_list:
                    kd = {'nps': r['nps'], 'tmo': r['tmo'], 'resolutividad': r['resolutividad'],
                          'productividad': r['productividad'], 'cierre_inactividad': r['cierre_inactividad'],
                          'tiempo_activo': r['tiempo_activo'], 'calidad': r['calidad'],
                          'recontacto': rec_map.get(ag)}
                    pts = load_data.calcular_puntaje(kd, metas_list[tipo])['total']
                    result[ag] = {'puntaje': pts, 'nps': r['nps'], 'supervisor': r['supervisor']}
            return result

        pts_ant = get_puntajes(p_ant['mes'], p_ant['anio'])
        pts_act = get_puntajes(p_act['mes'], p_act['anio'])
        conn.close()

        MES_LABEL = {'Jan':'Ene','Feb':'Feb','Mar':'Mar','Apr':'Abr','May':'May','Jun':'Jun',
                     'Jul':'Jul','Aug':'Ago','Sep':'Sep','Oct':'Oct','Nov':'Nov','Dec':'Dic'}

        alertas = []
        for ag, datos_act in pts_act.items():
            if sup_filter:
                sup_norm = norm_sup(datos_act.get('supervisor', '') or '')
                if sup_norm != sup_filter and sup_norm.replace(' - CO','') != sup_filter:
                    continue
            datos_ant = pts_ant.get(ag)
            caida = None
            if datos_ant:
                caida = round(datos_ant['puntaje'] - datos_act['puntaje'], 1)
            nps_rojo = datos_act['nps'] is not None and datos_act['nps'] < 0.60

            if (caida is not None and caida >= umbral) or nps_rojo:
                alertas.append({
                    'agente':    ag,
                    'supervisor': norm_sup(datos_act.get('supervisor', '') or ''),
                    'puntaje_actual':   round(datos_act['puntaje'], 1),
                    'puntaje_anterior': round(datos_ant['puntaje'], 1) if datos_ant else None,
                    'caida':     caida,
                    'nps':       round(datos_act['nps'] * 100, 1) if datos_act['nps'] is not None else None,
                    'nps_rojo':  nps_rojo,
                })

        alertas.sort(key=lambda x: (x['caida'] or 0), reverse=True)

        return jsonify({
            'alertas': alertas,
            'periodo_actual':  {'mes': p_act['mes'], 'anio': p_act['anio'],
                                 'label': f"{MES_LABEL.get(p_act['mes'], p_act['mes'])} {p_act['anio']}"},
            'periodo_anterior': {'mes': p_ant['mes'], 'anio': p_ant['anio'],
                                  'label': f"{MES_LABEL.get(p_ant['mes'], p_ant['mes'])} {p_ant['anio']}"},
        })
    except Exception as e:
        return jsonify({'error': str(e), 'alertas': []}), 500


@app.route('/api/supervisores')
def api_supervisores():
    try:
        conn = load_data.get_db()
        rows = conn.execute(
            'SELECT DISTINCT supervisor FROM indicadores WHERE supervisor IS NOT NULL ORDER BY supervisor'
        ).fetchall()
        conn.close()
        seen, result = set(), []
        for r in rows:
            n = norm_sup(r['supervisor'])
            if n and n not in seen:
                seen.add(n)
                result.append(n)
        return jsonify(sorted(result))
    except Exception:
        return jsonify([])


@app.route('/api/actualizaciones')
def api_actualizaciones():
    try:
        load_data.init_db()
        conn = load_data.get_db()
        rows = conn.execute(
            '''SELECT fuente, mes, anio, updated_at, registros
               FROM carga_log ORDER BY anio DESC, fuente'''
        ).fetchall()
        conn.close()
        # Agrupar: última carga por fuente (sin importar el período)
        ultimas = {}
        for r in rows:
            f = r['fuente']
            if f not in ultimas:
                ultimas[f] = {'fuente': f, 'mes': r['mes'], 'anio': r['anio'],
                              'updated_at': r['updated_at'], 'registros': r['registros']}
        fuentes = ['indicadores', 'nps', 'calidad', 'recontacto', 'indicadores_cierre']
        result = []
        for f in fuentes:
            if f in ultimas:
                result.append(ultimas[f])
            else:
                result.append({'fuente': f, 'mes': None, 'anio': None,
                               'updated_at': None, 'registros': 0})
        return jsonify(result)
    except Exception as e:
        return jsonify([])


@app.route('/api/status')
def api_status():
    try:
        load_data.init_db()
        conn = load_data.get_db()
        meses = conn.execute(
            '''SELECT mes, anio, COUNT(*) as agentes, MAX(updated_at) as updated_at
               FROM indicadores GROUP BY mes, anio'''
        ).fetchall()
        nps_counts = conn.execute(
            'SELECT mes, anio, COUNT(*) as cnt FROM nps_detalle GROUP BY mes, anio'
        ).fetchall()
        calidad_counts = conn.execute(
            'SELECT mes, anio, COUNT(*) as cnt FROM indicadores WHERE calidad IS NOT NULL GROUP BY mes, anio'
        ).fetchall()
        conn.close()
        nps_map = {(r['mes'], r['anio']): r['cnt'] for r in nps_counts}
        cal_map = {(r['mes'], r['anio']): r['cnt'] for r in calidad_counts}
        result = sorted([{
            'mes': r['mes'], 'anio': r['anio'], 'agentes': r['agentes'],
            'nps_registros': nps_map.get((r['mes'], r['anio']), 0),
            'updated_at': r['updated_at'],
            'tiene_calidad': cal_map.get((r['mes'], r['anio']), 0) > 0,
            'calidad_agentes': cal_map.get((r['mes'], r['anio']), 0),
        } for r in meses], key=lambda x: (x['anio'], MONTH_ORDER.get(x['mes'], 0)))
        return jsonify({'meses': result})
    except Exception:
        return jsonify({'meses': []})


def require_supervisor(fn):
    from functools import wraps
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get('supervisor_ok'):
            return jsonify({'ok': False, 'error': 'No autorizado'}), 401
        return fn(*args, **kwargs)
    return wrapper


@app.route('/api/backup/status')
@require_supervisor
def api_backup_status():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    backups = sorted(
        [f for f in os.listdir(BACKUP_DIR) if f.startswith('kpi_') and f.endswith('.db')]
    )
    archivos = []
    for name in reversed(backups):
        path = os.path.join(BACKUP_DIR, name)
        size_kb = round(os.path.getsize(path) / 1024, 1)
        archivos.append({'nombre': name, 'kb': size_kb})
    return jsonify({'total': len(archivos), 'backups': archivos[:10]})


@app.route('/api/backup/now', methods=['POST'])
@require_supervisor
def api_backup_now():
    try:
        _do_backup()
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/upload/indicadores', methods=['POST'])
@require_supervisor
def upload_indicadores():
    load_data.init_db()
    force = request.args.get('force') == '1'

    if 'file' in request.files:
        f = request.files['file']
        if not f.filename.lower().endswith('.xlsx'):
            return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
        os.makedirs(DATA_DIR, exist_ok=True)
        f.save(TEMP_IND)
        ok_v, err_v = load_data.validate_excel(TEMP_IND, 'indicadores')
        if not ok_v:
            return jsonify({'ok': False, 'error': err_v}), 400
    elif not os.path.exists(TEMP_IND):
        return jsonify({'ok': False, 'error': 'No hay archivo temporal disponible.'}), 400

    try:
        mes, anio = load_data.peek_mes_anio(TEMP_IND)
        if not mes or not anio:
            return jsonify({'ok': False, 'error': 'No se pudo detectar mes/año en el archivo.'}), 400

        if not force:
            conn = load_data.get_db()
            existing = conn.execute(
                'SELECT COUNT(*) FROM indicadores WHERE mes=? AND anio=?', (mes, anio)
            ).fetchone()[0]
            conn.close()
            if existing > 0:
                return jsonify({'needs_confirm': True, 'mes': mes, 'anio': anio, 'existing': existing})

        mes, anio, count = load_data.load_indicadores(TEMP_IND)
        _cache_bust()
        return jsonify({'ok': True, 'mes': mes, 'anio': anio, 'agentes_cargados': count})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/upload/indicadores_cierre', methods=['POST'])
@require_supervisor
def upload_indicadores_cierre():
    load_data.init_db()
    force = request.args.get('force') == '1'

    if 'file' in request.files:
        f = request.files['file']
        if not f.filename.lower().endswith('.xlsx'):
            return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
        os.makedirs(DATA_DIR, exist_ok=True)
        f.save(TEMP_IND_CIERRE)
        ok_v, err_v = load_data.validate_excel(TEMP_IND_CIERRE, 'indicadores_cierre')
        if not ok_v:
            return jsonify({'ok': False, 'error': err_v}), 400
    elif not os.path.exists(TEMP_IND_CIERRE):
        return jsonify({'ok': False, 'error': 'No hay archivo temporal disponible.'}), 400

    try:
        mes, anio = load_data.peek_mes_anio(TEMP_IND_CIERRE)
        if not mes or not anio:
            return jsonify({'ok': False, 'error': 'No se pudo detectar mes/año en el archivo.'}), 400

        if not force:
            conn = load_data.get_db()
            existing = conn.execute(
                'SELECT COUNT(*) FROM indicadores_cierre WHERE mes=? AND anio=?', (mes, anio)
            ).fetchone()[0]
            conn.close()
            if existing > 0:
                return jsonify({'needs_confirm': True, 'mes': mes, 'anio': anio, 'existing': existing})

        mes, anio, count = load_data.load_indicadores_cierre(TEMP_IND_CIERRE)
        _cache_bust()
        return jsonify({'ok': True, 'mes': mes, 'anio': anio, 'agentes_cargados': count})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/upload/nps', methods=['POST'])
@require_supervisor
def upload_nps():
    load_data.init_db()
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': 'No se recibió archivo'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.xlsx'):
        return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
    os.makedirs(DATA_DIR, exist_ok=True)
    f.save(TEMP_NPS)
    ok_v, err_v = load_data.validate_excel(TEMP_NPS, 'nps')
    if not ok_v:
        return jsonify({'ok': False, 'error': err_v}), 400
    try:
        count, periodos = load_data.load_nps(TEMP_NPS)
        _cache_bust()
        return jsonify({
            'ok': True, 'registros_cargados': count,
            'periodos': [{'mes': m, 'anio': a} for m, a in periodos],
        })
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/upload/calidad', methods=['POST'])
@require_supervisor
def upload_calidad():
    load_data.init_db()
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': 'No se recibió archivo'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.xlsx'):
        return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
    os.makedirs(DATA_DIR, exist_ok=True)
    tmp_path = os.path.join(DATA_DIR, '_temp_calidad.xlsx')
    f.save(tmp_path)
    ok_v, err_v = load_data.validate_excel(tmp_path, 'calidad')
    if not ok_v:
        return jsonify({'ok': False, 'error': err_v}), 400
    try:
        mes, anio, actualizados, no_encontrados = load_data.load_calidad(tmp_path)
        _cache_bust()
        resp = {'ok': True, 'mes': mes, 'anio': anio, 'actualizados': actualizados}
        if no_encontrados:
            resp['advertencia'] = f"{len(no_encontrados)} agentes no encontrados: {', '.join(no_encontrados[:5])}"
        return jsonify(resp)
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/upload/recontacto', methods=['POST'])
@require_supervisor
def upload_recontacto():
    load_data.init_db()
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': 'No se recibió archivo'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.xlsx'):
        return jsonify({'ok': False, 'error': 'Solo se aceptan archivos .xlsx'}), 400
    os.makedirs(DATA_DIR, exist_ok=True)
    f.save(TEMP_REC)
    ok_v, err_v = load_data.validate_excel(TEMP_REC, 'recontacto')
    if not ok_v:
        return jsonify({'ok': False, 'error': err_v}), 400
    try:
        mes, anio, registros, cnt_fuzzy, mappings = load_data.load_recontacto(TEMP_REC)
        _cache_bust()
        resp = {'ok': True, 'mes': mes, 'anio': anio, 'registros_cargados': registros}
        if cnt_fuzzy:
            resp['advertencia'] = f'{cnt_fuzzy} nombre(s) ajustados por similitud'
        return jsonify(resp)
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/recontacto/rematch', methods=['POST'])
@require_supervisor
def api_recontacto_rematch():
    """Re-aplica fuzzy matching sobre recontacto ya cargado, sin re-subir archivo."""
    load_data.init_db()
    mes  = request.args.get('mes', '')
    anio = request.args.get('anio', '')
    if not mes or not anio:
        return jsonify({'ok': False, 'error': 'Falta mes o anio'}), 400
    try:
        cnt_exacto, cnt_fuzzy, cnt_sin, mappings = load_data.rematch_recontacto(mes, int(anio))
        resp = {
            'ok': True, 'mes': mes, 'anio': int(anio),
            'exacto': cnt_exacto, 'fuzzy': cnt_fuzzy, 'sin_match': cnt_sin,
        }
        if cnt_fuzzy:
            resp['advertencia'] = f'{cnt_fuzzy} nombre(s) ajustados'
        return jsonify(resp)
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/nombre_mapping')
@require_supervisor
def api_nombre_mapping():
    mes    = request.args.get('mes', '')
    anio   = request.args.get('anio', '')
    fuente = request.args.get('fuente', '')   # vacío = todas las fuentes
    try:
        conn = load_data.get_db()
        if fuente:
            rows = conn.execute(
                '''SELECT fuente, nombre_original, nombre_mapeado, updated_at
                   FROM nombre_mapping WHERE fuente=? AND mes=? AND anio=?
                   ORDER BY fuente, nombre_original''',
                (fuente, mes, int(anio))
            ).fetchall()
        else:
            rows = conn.execute(
                '''SELECT fuente, nombre_original, nombre_mapeado, updated_at
                   FROM nombre_mapping WHERE mes=? AND anio=?
                   ORDER BY fuente, nombre_original''',
                (mes, int(anio))
            ).fetchall()
        conn.close()
        return jsonify([{
            'fuente':          r['fuente'],
            'nombre_original': r['nombre_original'],
            'nombre_mapeado':  r['nombre_mapeado'],
            'updated_at':      r['updated_at'],
        } for r in rows])
    except Exception as e:
        return jsonify([])


@app.route('/api/tipos')
def api_tipos():
    return jsonify(['Antiguo', 'MES1', 'MES2'])


@app.route('/api/metas', methods=['GET', 'POST'])
def api_metas():
    if request.method == 'GET':
        mes  = request.args.get('mes', '')
        anio = request.args.get('anio', '')
        tipo = request.args.get('tipo', '')
        try:
            conn = load_data.get_db()
            rows = conn.execute(
                'SELECT kpi, meta, peso, inverso FROM metas WHERE tipo=? AND mes=? AND anio=? ORDER BY kpi',
                (tipo, mes, int(anio))
            ).fetchall()
            conn.close()
            return jsonify([{'kpi': r['kpi'], 'meta': r['meta'],
                             'peso': r['peso'], 'inverso': r['inverso']} for r in rows])
        except Exception as e:
            return jsonify([]), 500
    else:
        if not session.get('supervisor_ok'):
            return jsonify({'ok': False, 'error': 'No autorizado'}), 401
        data = request.get_json()
        try:
            conn = load_data.get_db()
            conn.execute('''
                INSERT INTO metas (tipo, mes, anio, kpi, meta, peso, inverso)
                VALUES (?,?,?,?,?,?,?)
                ON CONFLICT(tipo,mes,anio,kpi) DO UPDATE
                  SET meta=excluded.meta, peso=excluded.peso, inverso=excluded.inverso
            ''', (data['tipo'], data['mes'], int(data['anio']), data['kpi'],
                  float(data['meta']), float(data['peso']), int(data.get('inverso', 0))))
            conn.commit()
            conn.close()
            return jsonify({'ok': True})
        except Exception as e:
            return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/tipo_ejecutivo', methods=['GET', 'POST'])
def api_tipo_ejecutivo():
    if request.method == 'GET':
        mes  = request.args.get('mes', '')
        anio = request.args.get('anio', '')
        try:
            conn = load_data.get_db()
            # Tipos explícitos para este período
            rows = conn.execute(
                'SELECT agente, tipo FROM tipo_ejecutivo WHERE mes=? AND anio=?',
                (mes, int(anio))
            ).fetchall()
            tipos = {r['agente']: r['tipo'] for r in rows}

            # Para agentes sin tipo en este período, heredar el más reciente
            MES_ORD = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,
                       'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}
            agentes = conn.execute(
                'SELECT DISTINCT agente FROM indicadores WHERE mes=? AND anio=?',
                (mes, int(anio))
            ).fetchall()
            for a in agentes:
                nombre = a['agente']
                if nombre not in tipos:
                    hist = conn.execute(
                        'SELECT tipo, mes, anio FROM tipo_ejecutivo WHERE agente=?',
                        (nombre,)
                    ).fetchall()
                    if hist:
                        ultimo = sorted(hist,
                            key=lambda r: (r['anio'], MES_ORD.get(r['mes'], 0)),
                            reverse=True)[0]
                        tipos[nombre] = ultimo['tipo']

            conn.close()
            return jsonify([{'agente': k, 'tipo': v} for k, v in tipos.items()])
        except Exception:
            return jsonify([])
    else:
        if not session.get('supervisor_ok'):
            return jsonify({'ok': False, 'error': 'No autorizado'}), 401
        data = request.get_json()
        try:
            conn = load_data.get_db()
            if not data.get('tipo') or data['tipo'] == 'Sin asignar':
                conn.execute(
                    'DELETE FROM tipo_ejecutivo WHERE agente=? AND mes=? AND anio=?',
                    (data['agente'], data['mes'], int(data['anio']))
                )
            else:
                conn.execute('''
                    INSERT INTO tipo_ejecutivo (agente, mes, anio, tipo)
                    VALUES (?,?,?,?)
                    ON CONFLICT(agente,mes,anio) DO UPDATE SET tipo=excluded.tipo
                ''', (data['agente'], data['mes'], int(data['anio']), data['tipo']))
            conn.commit()
            conn.close()
            return jsonify({'ok': True})
        except Exception as e:
            return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/tramos', methods=['GET', 'POST'])
@require_supervisor
def api_tramos():
    if request.method == 'POST':
        data = request.get_json()
        mes  = int(data.get('mes', 0))
        anio = int(data.get('anio', 0))
        tramos = data.get('tramos', [])
        try:
            conn = load_data.get_db()
            for t in tramos:
                conn.execute('''
                    INSERT OR REPLACE INTO tramos_bono (mes, anio, tramo_num, desde, hasta, monto_cop)
                    VALUES (?, ?, ?, ?, ?, ?)
                ''', (mes, anio, int(t['tramo_num']), float(t['desde']), float(t['hasta']), int(t['monto_cop'])))
            conn.commit()
            conn.close()
            return jsonify({'ok': True})
        except Exception as e:
            return jsonify({'ok': False, 'error': str(e)}), 500
    # GET
    mes  = request.args.get('mes', '')
    anio = request.args.get('anio', '')
    try:
        conn = load_data.get_db()
        rows = []
        if mes and anio:
            rows = conn.execute(
                'SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono WHERE mes=? AND anio=? ORDER BY tramo_num',
                (int(mes), int(anio))
            ).fetchall()
        if not rows:
            # Fallback: tramos más recientes
            rows = conn.execute(
                '''SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono
                   WHERE (mes, anio) IN (
                       SELECT mes, anio FROM tramos_bono ORDER BY anio DESC, mes DESC LIMIT 5
                   ) ORDER BY anio DESC, mes DESC, tramo_num'''
            ).fetchall()
        conn.close()
        return jsonify([{
            'tramo_num': r['tramo_num'],
            'desde': r['desde'],
            'hasta': r['hasta'],
            'monto_cop': r['monto_cop'],
        } for r in rows])
    except Exception as e:
        return jsonify([])


def _calcular_cierre_agente(conn, agente, mes_str, anio_int, tramos):
    """Helper: calcula monto_calculado y monto_a_cargar para un agente."""
    from datetime import datetime as _dt
    # Obtener tipo del agente
    tipo_row = conn.execute(
        'SELECT tipo FROM tipo_ejecutivo WHERE agente=? AND mes=? AND anio=?',
        (agente, mes_str, anio_int)
    ).fetchone()
    tipo = tipo_row['tipo'] if tipo_row else None

    # Leer cierre guardado (antes del cálculo de puntaje para tener estado/overrides)
    cierre_row = conn.execute(
        'SELECT dias_trabajados, estado, tramo_override, tiempo_activo_override FROM cierre_mensual WHERE agente=? AND mes=? AND anio=?',
        (agente, mes_str, anio_int)
    ).fetchone()
    dias_trabajados         = cierre_row['dias_trabajados']         if cierre_row else 30
    estado                  = cierre_row['estado']                  if cierre_row else 'Vigente'
    tramo_override          = cierre_row['tramo_override']          if cierre_row else None
    tiempo_activo_override  = cierre_row['tiempo_activo_override']  if cierre_row else None

    # Calcular puntaje
    puntaje_val = None
    fuente_puntaje = None
    if tipo:
        metas_rows = conn.execute(
            'SELECT kpi, meta, peso, inverso FROM metas WHERE tipo=? AND mes=? AND anio=?',
            (tipo, mes_str, anio_int)
        ).fetchall()
        if metas_rows:
            # Leer KPIs de indicadores_cierre (sin fallback para métricas de volumen)
            ind_row = conn.execute(
                'SELECT nps, tmo, resolutividad, productividad, cierre_inactividad, tiempo_activo, calidad FROM indicadores_cierre WHERE agente=? AND mes=? AND anio=?',
                (agente, mes_str, anio_int)
            ).fetchone()
            if ind_row:
                fuente_puntaje = 'cierre'
                # Calidad: si viene null en cierre, usar la del acumulado
                # (la calidad es una nota, no depende de días trabajados)
                if ind_row['calidad'] is None:
                    cal_row = conn.execute(
                        'SELECT calidad FROM indicadores WHERE agente=? AND mes=? AND anio=?',
                        (agente, mes_str, anio_int)
                    ).fetchone()
                    ind_row = dict(ind_row)
                    ind_row['calidad'] = cal_row['calidad'] if cal_row else None
            rec_row = conn.execute(
                'SELECT pct_rec FROM recontacto WHERE agente=? AND mes=? AND anio=?',
                (agente, mes_str, anio_int)
            ).fetchone()
            if ind_row:
                ta_val = ind_row['tiempo_activo']
                # Back Up: usar tiempo_activo_override si fue ingresado manualmente
                if estado == 'Back Up' and tiempo_activo_override is not None:
                    ta_val = tiempo_activo_override
                kpis_reales = {
                    'nps': ind_row['nps'], 'tmo': ind_row['tmo'],
                    'resolutividad': ind_row['resolutividad'],
                    'productividad': ind_row['productividad'],
                    'cierre_inactividad': ind_row['cierre_inactividad'],
                    'tiempo_activo': ta_val,
                    'calidad': ind_row['calidad'],
                    'recontacto': rec_row['pct_rec'] if rec_row else None,
                }
                result = load_data.calcular_puntaje(kpis_reales, [dict(r) for r in metas_rows])
                puntaje_val = result['total']
            else:
                fuente_puntaje = None

    # Determinar tramo
    tramo_match = None
    monto_calculado = None
    if estado in ('Capacitación', 'Back Up') and tramo_override:
        # Tramo manual elegido por el supervisor
        for t in tramos:
            if t['tramo_num'] == tramo_override:
                tramo_match = t
                break
        if tramo_match:
            monto_calculado = tramo_match['monto_cop']
    elif estado == 'Capacitación' and not tramo_override:
        # Sin override → Tramo 2 por defecto
        for t in tramos:
            if t['tramo_num'] == 2:
                tramo_match = t
                break
        if tramo_match:
            monto_calculado = tramo_match['monto_cop']
    elif puntaje_val is not None:
        for t in sorted(tramos, key=lambda x: x['tramo_num']):
            last = (t['tramo_num'] == max(tr['tramo_num'] for tr in tramos))
            if last:
                if puntaje_val >= t['desde']:
                    tramo_match = t
                    monto_calculado = t['monto_cop']
            else:
                if puntaje_val >= t['desde'] and puntaje_val < t['hasta']:
                    tramo_match = t
                    monto_calculado = t['monto_cop']
                    break

    monto_a_cargar = None
    if monto_calculado is not None:
        monto_a_cargar = round((monto_calculado / 30) * dias_trabajados)

    # RUT
    rut_row = conn.execute('SELECT rut FROM rut_agente WHERE agente=?', (agente,)).fetchone()
    rut = rut_row['rut'] if rut_row else None

    return {
        'agente': agente,
        'rut': rut,
        'tipo': tipo,
        'puntaje': puntaje_val,
        'fuente_puntaje': fuente_puntaje,
        'tramo_num': tramo_match['tramo_num'] if tramo_match else None,
        'tramo_override': tramo_override,
        'estado': estado,
        'dias_trabajados': dias_trabajados,
        'tiempo_activo_override': tiempo_activo_override,
        'monto_calculado': monto_calculado,
        'monto_a_cargar': monto_a_cargar,
    }


@app.route('/api/cierre', methods=['GET', 'POST'])
@require_supervisor
def api_cierre():
    if request.method == 'POST':
        data = request.get_json()
        agente          = data.get('agente', '')
        mes             = data.get('mes', '')
        anio            = int(data.get('anio', 0))
        dias_trabajados        = int(data.get('dias_trabajados', 30))
        estado                 = data.get('estado', 'Vigente')
        tramo_override         = data.get('tramo_override', None)
        tiempo_activo_override = data.get('tiempo_activo_override', None)
        if tramo_override is not None:
            tramo_override = int(tramo_override) if tramo_override else None
        if tiempo_activo_override is not None:
            tiempo_activo_override = float(tiempo_activo_override) if tiempo_activo_override != '' else None
        # Solo aplicar override de tiempo_activo cuando es Back Up
        if estado != 'Back Up':
            tiempo_activo_override = None
        from datetime import datetime as _dt
        now = _dt.now().isoformat()
        try:
            conn = load_data.get_db()
            tramos_rows = conn.execute(
                'SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono WHERE mes=? AND anio=? ORDER BY tramo_num',
                (MONTH_ORDER.get(mes, 0), anio)
            ).fetchall()
            if not tramos_rows:
                tramos_rows = conn.execute(
                    '''SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono
                       WHERE (mes, anio) IN (
                           SELECT mes, anio FROM tramos_bono ORDER BY anio DESC, mes DESC LIMIT 5
                       ) ORDER BY anio DESC, mes DESC, tramo_num'''
                ).fetchall()
            tramos = [dict(r) for r in tramos_rows]
            conn.execute('''
                INSERT INTO cierre_mensual (agente, mes, anio, dias_trabajados, estado, tramo_override, tiempo_activo_override, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(agente, mes, anio) DO UPDATE
                  SET dias_trabajados=excluded.dias_trabajados,
                      estado=excluded.estado,
                      tramo_override=excluded.tramo_override,
                      tiempo_activo_override=excluded.tiempo_activo_override,
                      updated_at=excluded.updated_at
            ''', (agente, mes, anio, dias_trabajados, estado, tramo_override, tiempo_activo_override, now))
            conn.commit()
            info = _calcular_cierre_agente(conn, agente, mes, anio, tramos)
            conn.execute('''
                UPDATE cierre_mensual SET monto_calculado=?, monto_a_cargar=? WHERE agente=? AND mes=? AND anio=?
            ''', (info['monto_calculado'], info['monto_a_cargar'], agente, mes, anio))
            conn.commit()
            conn.close()
            return jsonify(info)
        except Exception as e:
            return jsonify({'ok': False, 'error': str(e)}), 500
    # GET
    mes  = request.args.get('mes', '')
    anio = request.args.get('anio', '')
    if not mes or not anio:
        return jsonify([])
    try:
        anio_int = int(anio)
        conn = load_data.get_db()
        tramos_rows = conn.execute(
            'SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono WHERE mes=? AND anio=? ORDER BY tramo_num',
            (MONTH_ORDER.get(mes, 0), anio_int)
        ).fetchall()
        if not tramos_rows:
            tramos_rows = conn.execute(
                '''SELECT tramo_num, desde, hasta, monto_cop FROM tramos_bono
                   WHERE (mes, anio) IN (
                       SELECT mes, anio FROM tramos_bono ORDER BY anio DESC, mes DESC LIMIT 5
                   ) ORDER BY anio DESC, mes DESC, tramo_num'''
            ).fetchall()
        tramos = [dict(r) for r in tramos_rows]
        agentes_rows = conn.execute(
            'SELECT DISTINCT agente FROM indicadores WHERE mes=? AND anio=?',
            (mes, anio_int)
        ).fetchall()
        result = []
        for a_row in agentes_rows:
            info = _calcular_cierre_agente(conn, a_row['agente'], mes, anio_int, tramos)
            result.append(info)
        has_cierre_file = conn.execute(
            'SELECT COUNT(*) FROM indicadores_cierre WHERE mes=? AND anio=?', (mes, anio_int)
        ).fetchone()[0] > 0
        conn.close()
        return jsonify({'agentes': result, 'has_cierre_file': has_cierre_file})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/upload/ruts', methods=['POST'])
@require_supervisor
def upload_ruts():
    """Importa RUTs/cédulas desde un archivo Excel (.xlsx).
    El archivo debe tener columnas 'Ejecutivo' (o 'Agente') y 'RUT' (o 'Cedula'/'Cédula').
    """
    if 'file' not in request.files:
        return jsonify({'ok': False, 'error': 'No se recibió archivo'}), 400
    file = request.files['file']
    try:
        import openpyxl, io
        wb = openpyxl.load_workbook(io.BytesIO(file.read()), data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            return jsonify({'ok': False, 'error': 'El archivo está vacío'}), 400

        # Detectar fila de encabezado (buscar columnas clave)
        header_idx = 0
        for i, row in enumerate(rows[:10]):
            cells = [str(c).strip().lower() if c else '' for c in row]
            if any(c in ('ejecutivo', 'agente', 'nombre') for c in cells) and \
               any(c in ('rut', 'cedula', 'cédula', 'documento') for c in cells):
                header_idx = i
                break

        header = [str(c).strip().lower() if c else '' for c in rows[header_idx]]

        def find_col(*names):
            for n in names:
                if n in header:
                    return header.index(n)
            return None

        idx_ejec = find_col('ejecutivo', 'agente', 'nombre', 'asesor')
        idx_rut  = find_col('rut', 'cedula', 'cédula', 'documento', 'cc')

        if idx_ejec is None or idx_rut is None:
            return jsonify({'ok': False,
                'error': 'No se encontraron columnas "Ejecutivo" y "RUT" (o similares). '
                         f'Columnas detectadas: {", ".join(c for c in header if c)}'}), 400

        records = []
        for row in rows[header_idx + 1:]:
            if not row or all(c is None for c in row):
                continue
            agente = str(row[idx_ejec]).strip() if idx_ejec < len(row) and row[idx_ejec] else ''
            rut    = str(row[idx_rut]).strip()  if idx_rut  < len(row) and row[idx_rut]  else ''
            # Limpiar formato numérico (ej: 12345678.0 → 12345678)
            if rut.endswith('.0'):
                rut = rut[:-2]
            if agente and rut and agente.lower() not in ('none', 'nan', 'ejecutivo', 'agente'):
                records.append({'agente': agente, 'rut': rut})

        if not records:
            return jsonify({'ok': False, 'error': 'No se encontraron registros válidos en el archivo'}), 400

        conn = load_data.get_db()
        for item in records:
            conn.execute(
                'INSERT OR REPLACE INTO rut_agente (agente, rut) VALUES (?, ?)',
                (item['agente'], item['rut'])
            )
        conn.commit()
        conn.close()
        return jsonify({'ok': True, 'actualizados': len(records)})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


@app.route('/api/rut', methods=['POST'])
@require_supervisor
def api_rut():
    data = request.get_json()
    if not isinstance(data, list):
        return jsonify({'ok': False, 'error': 'Se esperaba una lista [{agente, rut}]'}), 400
    try:
        conn = load_data.get_db()
        for item in data:
            conn.execute(
                'INSERT OR REPLACE INTO rut_agente (agente, rut) VALUES (?, ?)',
                (item.get('agente', ''), item.get('rut', ''))
            )
        conn.commit()
        conn.close()
        return jsonify({'ok': True, 'actualizados': len(data)})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 500


if __name__ == '__main__':
    config.print_startup_warnings()
    load_data.init_db()
    start_backup_thread()
    from waitress import serve
    print(f'[server] Corriendo en http://{config.HOST}:{config.PORT}')
    serve(app, host=config.HOST, port=config.PORT)
