from flask import Flask, request, jsonify, send_from_directory
import openpyxl
import json
import os
import io
import unicodedata
import re
from datetime import datetime

app = Flask(__name__)
HISTORICO_FILE = 'historico.json'
GRACE_SECS = 5 * 60  # 5 minutos

# ── Helpers ────────────────────────────────────────────────────────────────

def normalize(text):
    if not text: return ''
    nfkd = unicodedata.normalize('NFKD', str(text).strip())
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).lower()

def parse_schedule_time(val):
    if not val: return None
    s = str(val).strip().upper()
    if s == 'DESCANSO': return 'DESCANSO'
    if s == 'DISPONIBLE': return 'DISPONIBLE'
    m = re.match(r'^(\d{1,2}):(\d{2})', s)
    if m: return {'h': int(m.group(1)), 'm': int(m.group(2))}
    return None

def find_match(sched_name, name_map):
    parts = normalize(sched_name).split()
    best, best_score = None, 0
    for norm_full, orig_full in name_map.items():
        words = norm_full.split()
        score = sum(
            1 for p in parts
            if any(w == p or w.startswith(p) or p.startswith(w) for w in words)
        )
        if score == len(parts) and score > best_score:
            best, best_score = orig_full, score
    return best

# ── Persistencia ───────────────────────────────────────────────────────────

def load_historico():
    if os.path.exists(HISTORICO_FILE):
        with open(HISTORICO_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {'attendance': {}, 'schedule': {}}

def save_historico(hist):
    with open(HISTORICO_FILE, 'w', encoding='utf-8') as f:
        json.dump(hist, f, ensure_ascii=False, indent=2)

# ── Parseo y merge del Excel ───────────────────────────────────────────────

def parse_and_merge(file_bytes, hist):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws1 = wb.worksheets[0]
    ws2 = wb.worksheets[1]

    # Hoja 1 — Face ID: upsert por (nombre, fecha), conservar el más temprano del día
    for i, row in enumerate(ws1.iter_rows(values_only=True)):
        if i == 0: continue
        name = row[1]
        access_time = row[5]
        if not name or name == 'stranger': continue
        if not isinstance(access_time, datetime): continue

        date_iso  = access_time.date().isoformat()
        time_str  = access_time.strftime('%H:%M:%S')

        person = hist['attendance'].setdefault(name, {})
        # Upsert: guardar solo el registro más temprano del día
        if date_iso not in person or time_str < person[date_iso]:
            person[date_iso] = time_str

    # Hoja 2 — Malla de turno: upsert por (analista, fecha)
    rows2 = list(ws2.iter_rows(values_only=True))
    date_row = rows2[1] if len(rows2) > 1 else []

    sched_dates = []
    for c in range(2, len(date_row)):
        v = date_row[c]
        sched_dates.append(v.date().isoformat() if isinstance(v, datetime) else None)

    for row in rows2[2:]:
        if not row[0]: continue
        disp_name  = str(row[0]).strip()
        func_label = str(row[1]).strip() if row[1] else ''

        entry = hist['schedule'].setdefault(disp_name, {'function': '', 'days': {}})
        entry['function'] = func_label  # actualizar función siempre

        for idx, date_iso in enumerate(sched_dates):
            if not date_iso: continue
            cell_val = row[2 + idx] if (2 + idx) < len(row) else None
            if cell_val is not None:
                entry['days'][date_iso] = str(cell_val).strip()

    return hist

# ── Procesamiento del histórico en resultados para el frontend ─────────────

def process_historico(hist):
    attendance = hist.get('attendance', {})
    schedule   = hist.get('schedule', {})

    name_map = {normalize(k): k for k in attendance}

    # Corte: solo evaluar fechas que tienen datos en Face ID
    max_face_date = None
    for day_map in attendance.values():
        for d in day_map:
            if not max_face_date or d > max_face_date:
                max_face_date = d

    # Fechas a evaluar: las de la malla hasta el corte
    all_dates_set = set()
    for person_data in schedule.values():
        for d in person_data.get('days', {}):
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

            if sched == 'DESCANSO':
                info['status'] = 'DESCANSO'
            elif sched == 'DISPONIBLE':
                info['status'] = 'DISPONIBLE'
            elif not sched:
                info['status'] = 'SIN_TURNO'
            else:
                info['scheduled'] = f"{sched['h']:02d}:{sched['m']:02d}"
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

    stats = {s: 0 for s in ('A_TIEMPO', 'TARDE', 'AUSENTE', 'DESCANSO', 'DISPONIBLE', 'SIN_TURNO')}
    for p in results:
        for d in p['days']:
            stats[d['status']] += 1

    return {'results': results, 'dates': all_dates, 'stats': stats}

# ── Rutas ──────────────────────────────────────────────────────────────────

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
        hist = load_historico()
        hist = parse_and_merge(file.read(), hist)
        save_historico(hist)
        return jsonify(process_historico(hist))
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/reset', methods=['POST'])
def reset():
    if os.path.exists(HISTORICO_FILE):
        os.remove(HISTORICO_FILE)
    return jsonify({'ok': True})

@app.route('/info')
def info():
    hist = load_historico()
    dates = sorted({
        d for day_map in hist['attendance'].values() for d in day_map
    })
    return jsonify({
        'totalPersonas': len(hist['attendance']),
        'totalDias': len(dates),
        'desde': dates[0] if dates else None,
        'hasta': dates[-1] if dates else None,
    })

if __name__ == '__main__':
    print('=' * 50)
    print('  Control de Asistencia — servidor iniciado')
    print('  Abre http://localhost:5000 en el navegador')
    print('=' * 50)
    app.run(debug=False, port=5000)
