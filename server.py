from flask import Flask, request, jsonify, send_from_directory
import openpyxl
import os
import io
import unicodedata
import re
from datetime import datetime

app = Flask(__name__)
GRACE_SECS = 5 * 60

# ── DB ─────────────────────────────────────────────────────────────────────
# Locally: uses SQLite. On Render: uses PostgreSQL via DATABASE_URL.

DATABASE_URL = os.environ.get('DATABASE_URL')

def get_conn():
    if DATABASE_URL:
        import psycopg2
        url = DATABASE_URL.replace('postgres://', 'postgresql://', 1)
        return psycopg2.connect(url)
    else:
        import sqlite3
        conn = sqlite3.connect('historico.db')
        conn.row_factory = sqlite3.Row
        return conn

def is_postgres():
    return bool(DATABASE_URL)

def placeholder(n=1):
    """Returns %s for postgres, ? for sqlite."""
    return '%s' if is_postgres() else '?'

def ph(n=1):
    p = placeholder()
    return ','.join([p] * n)

def init_db():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS attendance (
            name TEXT,
            date TEXT,
            time TEXT,
            PRIMARY KEY (name, date)
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS schedule (
            analyst  TEXT,
            date     TEXT,
            shift    TEXT,
            function TEXT,
            PRIMARY KEY (analyst, date)
        )
    """)
    conn.commit()
    conn.close()

# ── Helpers ─────────────────────────────────────────────────────────────────

def normalize(text):
    if not text: return ''
    nfkd = unicodedata.normalize('NFKD', str(text).strip())
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).lower()

def parse_schedule_time(val):
    if not val: return None
    s = str(val).strip().upper()
    if s == 'DESCANSO':   return 'DESCANSO'
    if s == 'DISPONIBLE': return 'DISPONIBLE'
    m = re.match(r'^(\d{1,2}):(\d{2})', s)
    if m: return {'h': int(m.group(1)), 'm': int(m.group(2))}
    return None

def find_match(sched_name, name_map):
    parts = normalize(sched_name).split()
    best, best_score = None, 0
    for norm_full, orig_full in name_map.items():
        words = norm_full.split()
        score = sum(1 for p in parts if any(
            w == p or w.startswith(p) or p.startswith(w) for w in words))
        if score == len(parts) and score > best_score:
            best, best_score = orig_full, score
    return best

# ── Persistencia ────────────────────────────────────────────────────────────

def load_historico():
    conn = get_conn()
    cur  = conn.cursor()

    cur.execute("SELECT name, date, time FROM attendance")
    attendance = {}
    for row in cur.fetchall():
        name, date, time = row[0], row[1], row[2]
        attendance.setdefault(name, {})[date] = time

    cur.execute("SELECT analyst, function, date, shift FROM schedule")
    schedule = {}
    for row in cur.fetchall():
        analyst, function, date, shift = row[0], row[1], row[2], row[3]
        if analyst not in schedule:
            schedule[analyst] = {'function': function, 'days': {}}
        schedule[analyst]['days'][date] = shift

    conn.close()
    return {'attendance': attendance, 'schedule': schedule}

def upsert_attendance(rows):
    """rows = list of (name, date, time)"""
    if not rows: return
    conn = get_conn()
    cur  = conn.cursor()
    p = placeholder()
    if is_postgres():
        cur.executemany(f"""
            INSERT INTO attendance (name, date, time) VALUES ({p},{p},{p})
            ON CONFLICT (name, date) DO UPDATE
              SET time = LEAST(EXCLUDED.time, attendance.time)
        """, rows)
    else:
        # SQLite: fetch existing then decide
        for name, date, time in rows:
            cur.execute("SELECT time FROM attendance WHERE name=? AND date=?", (name, date))
            existing = cur.fetchone()
            if existing:
                if time < existing[0]:
                    cur.execute("UPDATE attendance SET time=? WHERE name=? AND date=?", (time, name, date))
            else:
                cur.execute("INSERT INTO attendance (name,date,time) VALUES (?,?,?)", (name, date, time))
    conn.commit()
    conn.close()

def upsert_schedule(rows):
    """rows = list of (analyst, date, shift, function)"""
    if not rows: return
    conn = get_conn()
    cur  = conn.cursor()
    p = placeholder()
    if is_postgres():
        cur.executemany(f"""
            INSERT INTO schedule (analyst, date, shift, function) VALUES ({p},{p},{p},{p})
            ON CONFLICT (analyst, date) DO UPDATE
              SET shift = EXCLUDED.shift, function = EXCLUDED.function
        """, rows)
    else:
        cur.executemany("""
            INSERT OR REPLACE INTO schedule (analyst, date, shift, function)
            VALUES (?,?,?,?)
        """, rows)
    conn.commit()
    conn.close()

def clear_db():
    conn = get_conn()
    cur  = conn.cursor()
    cur.execute("DELETE FROM attendance")
    cur.execute("DELETE FROM schedule")
    conn.commit()
    conn.close()

# ── Parseo del Excel ─────────────────────────────────────────────────────────

def parse_and_save(file_bytes):
    wb  = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws1 = wb.worksheets[0]
    ws2 = wb.worksheets[1]

    # Hoja 1 — Face ID
    att_rows = []
    for i, row in enumerate(ws1.iter_rows(values_only=True)):
        if i == 0: continue
        name = row[1]; access_time = row[5]
        if not name or name == 'stranger': continue
        if not isinstance(access_time, datetime): continue
        att_rows.append((name, access_time.date().isoformat(), access_time.strftime('%H:%M:%S')))
    upsert_attendance(att_rows)

    # Hoja 2 — Malla
    rows2      = list(ws2.iter_rows(values_only=True))
    date_row   = rows2[1] if len(rows2) > 1 else []
    sched_dates = [
        v.date().isoformat() if isinstance(v, datetime) else None
        for v in date_row[2:]
    ]

    sched_rows = []
    for row in rows2[2:]:
        if not row[0]: continue
        analyst   = str(row[0]).strip()
        func      = str(row[1]).strip() if row[1] else ''
        for idx, date_iso in enumerate(sched_dates):
            if not date_iso: continue
            cell_val = row[2 + idx] if (2 + idx) < len(row) else None
            if cell_val is not None:
                sched_rows.append((analyst, date_iso, str(cell_val).strip(), func))
    upsert_schedule(sched_rows)

# ── Procesamiento ────────────────────────────────────────────────────────────

def process_historico(hist):
    attendance = hist['attendance']
    schedule   = hist['schedule']
    name_map   = {normalize(k): k for k in attendance}

    max_face_date = None
    for day_map in attendance.values():
        for d in day_map:
            if not max_face_date or d > max_face_date:
                max_face_date = d

    all_dates_set = set()
    for pd in schedule.values():
        for d in pd.get('days', {}):
            if not max_face_date or d <= max_face_date:
                all_dates_set.add(d)
    all_dates = sorted(all_dates_set)

    results = []
    for disp_name, person_data in schedule.items():
        func_label = person_data.get('function', '')
        full_name  = find_match(disp_name, name_map)
        days_result = []

        for date_iso in all_dates:
            cell_val = person_data.get('days', {}).get(date_iso)
            sched    = parse_schedule_time(cell_val)
            info     = {'date': date_iso, 'scheduled': None, 'arrived': None,
                        'status': 'SIN_TURNO', 'diffMs': None}

            if sched == 'DESCANSO':        info['status'] = 'DESCANSO'
            elif sched == 'DISPONIBLE':    info['status'] = 'DISPONIBLE'
            elif not sched:                info['status'] = 'SIN_TURNO'
            else:
                info['scheduled']  = f"{sched['h']:02d}:{sched['m']:02d}"
                arrived_str = (attendance.get(full_name) or {}).get(date_iso) if full_name else None
                if not arrived_str:
                    info['status'] = 'AUSENTE'
                else:
                    info['arrived'] = arrived_str
                    sched_secs  = sched['h'] * 3600 + sched['m'] * 60
                    h, m, s     = map(int, arrived_str.split(':'))
                    arrive_secs = h * 3600 + m * 60 + s
                    diff_ms     = (arrive_secs - sched_secs) * 1000
                    info['diffMs'] = diff_ms
                    info['status'] = 'A_TIEMPO' if (arrive_secs - sched_secs) <= GRACE_SECS else 'TARDE'

            days_result.append(info)

        results.append({'name': disp_name, 'fullName': full_name,
                        'function': func_label, 'days': days_result})

    stats = {s: 0 for s in ('A_TIEMPO','TARDE','AUSENTE','DESCANSO','DISPONIBLE','SIN_TURNO')}
    for p in results:
        for d in p['days']:
            stats[d['status']] += 1

    return {'results': results, 'dates': all_dates, 'stats': stats}

# ── Rutas ────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return send_from_directory('.', 'reporte_asistencia.html')

@app.route('/data')
def get_data():
    hist = load_historico()
    if not hist['attendance'] and not hist['schedule']:
        return jsonify({'empty': True})
    return jsonify(process_historico(hist))

@app.route('/upload', methods=['POST'])
def upload():
    file = request.files.get('file')
    if not file:
        return jsonify({'error': 'No se recibió archivo'}), 400
    try:
        parse_and_save(file.read())
        return jsonify(process_historico(load_historico()))
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/reset', methods=['POST'])
def reset():
    clear_db()
    return jsonify({'ok': True})

@app.route('/info')
def info():
    hist  = load_historico()
    dates = sorted({d for dm in hist['attendance'].values() for d in dm})
    return jsonify({
        'totalPersonas': len(hist['attendance']),
        'totalDias':     len(dates),
        'desde':         dates[0]  if dates else None,
        'hasta':         dates[-1] if dates else None,
    })

# ── Init ─────────────────────────────────────────────────────────────────────

init_db()

if __name__ == '__main__':
    print('=' * 50)
    print('  Control de Asistencia — servidor iniciado')
    print('  Abre http://localhost:5000 en el navegador')
    print('=' * 50)
    app.run(debug=False, port=5000)
