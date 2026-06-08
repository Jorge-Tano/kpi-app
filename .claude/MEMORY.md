# KPI App — Memoria del Proyecto
**Última actualización:** Junio 2026

## Archivos principales
- `app.py` — Flask app, todos los endpoints
- `load_data.py` — Lógica de BD (SQLite), carga Excel, calcular_puntaje
- `templates/index.html` — Vista ejecutivos (ranking + dashboard individual)
- `templates/supervisor.html` — Vista supervisor (uploads, equipo, metas, tipos)
- `templates/supervisor_login.html` — Login supervisor
- `kpi.db` — SQLite database
- `requirements.txt` — flask, openpyxl
- `.claude/MEMORY.md` — Este archivo

## Stack
- Python 3.14 (`py` launcher), Flask, SQLite, openpyxl
- Frontend: HTML/JS vanilla + Chart.js 4.4.1
- Servidor: `py app.py` → http://localhost:5000
- Red local compartida: http://172.31.3.201:5000 (firewall puerto 5000 ya abierto)
- Reiniciar: `Get-Process python* | Stop-Process -Force; Start-Process py -ArgumentList "app.py" -WindowStyle Hidden`

## Base de datos — Tablas
| Tabla | Descripción |
|-------|-------------|
| `indicadores` | KPIs mensuales por agente (incluye cierre_inactividad) |
| `nps_detalle` | ~15k filas detalle NPS |
| `tipo_ejecutivo` | Asignación Antiguo/MES1/MES2 por (agente, mes, anio) |
| `metas` | Metas/pesos/inverso por (tipo, mes, anio, kpi) |
| `carga_log` | Registro de última carga por (fuente, mes, anio) |

## Convenciones de datos
- Mes: 3 letras inglesas — Jan, Feb, Mar, Apr, May, Jun, Jul, Aug, Sep, Oct, Nov, Dec
- `productividad`: escala ch/h (~7–12). Semáforo fijo: ≥8.5 verde, ≥7.0 amarillo
- `nps`: decimal 0–1 (0.75 = 75%). Semáforo fijo: ≥0.75 verde, ≥0.60 amarillo
- `resolutividad`, `tiempo_activo`, `cierre_inactividad`, `calidad`: decimal 0–1, mostrar ×100%
- `tmo`: minutos, inverso (menor es mejor)
- `cierre_inactividad`: inverso (menor es mejor)
- `calidad`: pendiente de integración, siempre real=None → aparece en "pendientes"

## Upsert por período
- `load_indicadores`: DELETE WHERE mes+anio, INSERT, registra en carga_log
- `load_nps`: DELETE WHERE mes+anio por cada mes, INSERT, registra en carga_log
- Mes detectado desde texto de filtros al final del Excel (hoja 'Export')
- NPS requiere que indicadores del mes ya estén cargados

## Flujo upload indicadores (dos pasos)
1. POST `/api/upload/indicadores` con archivo → guarda temp, devuelve `needs_confirm:true` si ya existe
2. POST `/api/upload/indicadores?force=1` (sin archivo) → usa temp guardado

## Autenticación supervisor
- Contraseña: `bfparlo` (env: `SUPERVISOR_PASSWORD`)
- Session Flask: `session['supervisor_ok'] = True`
- Decorator `@require_supervisor` protege endpoints de escritura

## Lógica de colores (semáforo)
### Con meta configurada — `semaphoreMeta(key, v, metas)`
- Normal: real ≥ meta → verde, ≥ 85% meta → amarillo, < 85% → rojo
- Inverso: real ≤ meta → verde, ≤ meta×1.15 → amarillo, > meta×1.15 → rojo
- Sin meta: cae a `semaphore()` con umbrales fijos

### En dashboard individual — `colorPorMeta(puntaje)`
- Usa cumpl_pct del puntaje: ≥99.5 → verde, ≥85 → amarillo, <85 → rojo

## Puntaje mensual — `calcular_puntaje(kpis_reales, metas_list)`
- Retorna `{total, detalle: [{kpi, meta, real, cumpl_pct, peso, puntaje_kpi}], pendientes: [{kpi, meta, peso}]}`
- cumpl = real/meta (o meta/real si inverso), capped at 1.2, × peso
- KPIs con real=None → van a `pendientes` (no suman al total)
- Calidad siempre en pendientes hasta integrar archivo

## Metas iniciales Apr 2026
**Antiguo:** nps=0.75(25), tmo=21(15,inv), resolutividad=0.87(15), productividad=9(10), cierre_inactividad=0.25(15,inv), calidad=0.95(10), tiempo_activo=0.728(10)
**MES1:** nps=0.70(25), tmo=25(15,inv), resolutividad=0.80(15), productividad=7(10), cierre_inactividad=0.38(10,inv), calidad=0.85(10), tiempo_activo=0.6552(15)

## Tipo ejecutivo — herencia automática
- GET `/api/tipo_ejecutivo`: si agente no tiene tipo en el período → hereda el más reciente de períodos anteriores
- Al cambiar select → POST auto-guarda
- Batch: "Asignar todo como Antiguo/MES1"

## Endpoints principales
| Endpoint | Método | Descripción |
|----------|--------|-------------|
| `/api/meses` | GET | Lista períodos disponibles |
| `/api/agentes` | GET | Agentes con KPIs (incl. cierre_inactividad, calidad=None), metas y puntaje |
| `/api/kpis` | GET | Dashboard individual |
| `/api/supervisores` | GET | Lista supervisores |
| `/api/status` | GET | Estado del sistema por período |
| `/api/actualizaciones` | GET | Última carga por fuente (indicadores/nps/calidad) |
| `/api/metas` | GET/POST | Metas por tipo+período (GET filtra por tipo, devuelve array plano) |
| `/api/tipo_ejecutivo` | GET/POST | Tipo de ejecutivo con herencia |
| `/api/upload/indicadores` | POST | Carga indicadores (dos pasos) |
| `/api/upload/nps` | POST | Carga NPS |
| `/api/upload/calidad` | POST | Guarda archivo calidad (pendiente) |

## Vista ejecutivos (index.html)
### Ranking (home view)
- Columnas: Ejecutivo, NPS, Productividad, Resolutividad, T. Activo, TMO, **C. Inactividad**, **Calidad**, Atenciones, Puntaje
- Cada celda KPI muestra: badge con color + sub-texto gris `meta XX.X%` debajo
- Calidad muestra `—` en valor, pero sí muestra la meta si está configurada
- Colores basados en metas reales del agente (`semaphoreMeta`)
- Ordenable por cualquier columna

### Dashboard individual
- Tarjetas KPI ordenadas por **peso de la meta** (mayor primero); sin meta van al final
- Score card: total/100pts, tipo badge, tabla detalle + fila "Pendiente" para calidad
- Histórico: gráfico dual-Y (NPS/Resolutividad izquierda %; Productividad derecha ch/h)
- Widget actualizaciones: chips 📊/⭐/📋 con fecha y dot verde/amarillo/gris

## Vista supervisor (supervisor.html)
### Tabla equipo
- Mismas columnas que ranking + **C. Inactividad** + **Calidad** + Puntaje
- Cada celda con badge + sub-texto meta
- Exportar CSV (descarga con nombre `equipo_May_2026.csv`, BOM UTF-8)

### Sección Metas y Tipos
- Panel tipos: select inline Antiguo/MES1/MES2/Sin asignar, auto-save, batch assign
- Panel metas: KPIs editables (nps, productividad, resolutividad, tmo, cierre_inactividad, tiempo_activo, calidad), guardar, copiar período anterior

### Widget actualizaciones
- Aparece arriba de todo en supervisor
- Se refresca automáticamente al subir archivos

## Preferencias del usuario
- Idioma: **español** — todas las respuestas en español
- Estilo: cambios directos sin preguntar, sin preámbulos
- Recarga sin caché: Ctrl+Shift+R
