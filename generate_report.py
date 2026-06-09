import openpyxl
from datetime import datetime, timedelta, date
import unicodedata
import json
import re

def normalize(text):
    if not text: return ''
    text = str(text).strip()
    nfkd = unicodedata.normalize('NFKD', text)
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).lower()

def parse_schedule_time(cell_value):
    """Returns (start_hour, start_min) or a status string like 'DESCANSO'/'DISPONIBLE'/None"""
    if not cell_value:
        return None
    val = str(cell_value).strip().upper()
    if val == 'DESCANSO':
        return 'DESCANSO'
    if val == 'DISPONIBLE':
        return 'DISPONIBLE'
    # Try patterns: "14:00-22:00", "14:00 - 22:00", "14:00 a 22:00", "6:00 a 14:00"
    match = re.match(r'(\d{1,2}):(\d{2})\s*[-aA]\s*\d', val)
    if match:
        return (int(match.group(1)), int(match.group(2)))
    return None

wb = openpyxl.load_workbook('asistencia.xlsx')
ws1 = wb.worksheets[0]
ws2 = wb.worksheets[1]

# ── Build name map: normalized → original ──────────────────────────────────
sheet1_names = {}
for i, row in enumerate(ws1.iter_rows(values_only=True)):
    if i == 0: continue
    if row[1] and row[1] != 'stranger':
        sheet1_names[normalize(row[1])] = row[1]

def find_full_name(schedule_name):
    norm = normalize(schedule_name)
    parts = norm.split()
    best = None
    best_score = 0
    for full_norm, full_orig in sheet1_names.items():
        full_words = full_norm.split()
        score = 0
        for p in parts:
            for w in full_words:
                if p == w or w.startswith(p) or p.startswith(w):
                    score += 1
                    break
        if score == len(parts) and score > best_score:
            best = full_orig
            best_score = score
    return best

# ── Parse schedule (Sheet 2) ────────────────────────────────────────────────
rows = list(ws2.iter_rows(values_only=True))
header_row = rows[0]   # day-of-week names
date_row   = rows[1]   # actual dates

# dates are in columns 2..9
schedule_dates = []
for c in range(2, len(date_row)):
    val = date_row[c]
    if isinstance(val, datetime):
        schedule_dates.append(val.date())
    else:
        schedule_dates.append(None)

# Build schedule: {full_name: {date: schedule_entry}}
schedule = {}
people_order = []  # preserve display order

for row in rows[2:]:
    raw_name = row[0]
    if not raw_name:
        continue
    function_label = row[1] or ''
    full_name = find_full_name(str(raw_name))
    display_name = str(raw_name).strip()

    entry = {
        'display_name': display_name,
        'full_name': full_name,
        'function': str(function_label).strip(),
        'days': {}
    }
    for idx, d in enumerate(schedule_dates):
        if d is None:
            continue
        col_val = row[2 + idx] if (2 + idx) < len(row) else None
        entry['days'][d] = parse_schedule_time(col_val)

    schedule[display_name] = entry
    people_order.append(display_name)

# ── Parse attendance records (Sheet 1) ─────────────────────────────────────
# For each person (by full_name), for each day, get the EARLIEST access time
attendance = {}  # full_name -> {date -> datetime}

for i, row in enumerate(ws1.iter_rows(values_only=True)):
    if i == 0: continue
    name = row[1]
    access_time = row[5]
    if not name or name == 'stranger': continue
    if not isinstance(access_time, datetime): continue

    d = access_time.date()
    if name not in attendance:
        attendance[name] = {}
    if d not in attendance[name] or access_time < attendance[name][d]:
        attendance[name][d] = access_time

# ── Build result rows ───────────────────────────────────────────────────────
GRACE = timedelta(minutes=10)

all_dates = sorted(set(d for d in schedule_dates if d is not None))

results = []
for disp_name in people_order:
    entry = schedule[disp_name]
    full_name = entry['full_name']
    row_data = {
        'name': disp_name,
        'function': entry['function'],
        'days': []
    }
    for d in all_dates:
        sched = entry['days'].get(d)
        day_info = {'date': d.isoformat(), 'scheduled': None, 'arrived': None, 'status': 'SIN_TURNO'}

        if sched == 'DESCANSO':
            day_info['status'] = 'DESCANSO'
        elif sched == 'DISPONIBLE':
            day_info['status'] = 'DISPONIBLE'
        elif sched is None:
            day_info['status'] = 'SIN_TURNO'
        else:
            h, m = sched
            scheduled_dt = datetime(d.year, d.month, d.day, h, m)
            day_info['scheduled'] = f'{h:02d}:{m:02d}'

            # Find actual arrival
            arrived_dt = None
            if full_name and full_name in attendance:
                arrived_dt = attendance[full_name].get(d)

            if arrived_dt is None:
                day_info['status'] = 'AUSENTE'
            else:
                day_info['arrived'] = arrived_dt.strftime('%H:%M:%S')
                if arrived_dt <= scheduled_dt + GRACE:
                    day_info['status'] = 'A_TIEMPO'
                else:
                    diff = arrived_dt - scheduled_dt
                    mins = int(diff.total_seconds() // 60)
                    secs = int(diff.total_seconds() % 60)
                    day_info['late_by'] = f'{mins}m {secs}s'
                    day_info['status'] = 'TARDE'

        row_data['days'].append(day_info)

    results.append(row_data)

# ── Compute summary stats ───────────────────────────────────────────────────
stats = {'A_TIEMPO': 0, 'TARDE': 0, 'AUSENTE': 0, 'DESCANSO': 0, 'DISPONIBLE': 0, 'SIN_TURNO': 0}
for r in results:
    for d in r['days']:
        stats[d['status']] = stats.get(d['status'], 0) + 1

# ── Generate HTML ───────────────────────────────────────────────────────────
dates_display = [d.strftime('%d/%m') for d in all_dates]
dates_dow = ['Lun','Mar','Mié','Jue','Vie','Sáb','Dom']
day_names = [dates_dow[d.weekday()] for d in all_dates]

data_json = json.dumps({'results': results, 'dates': [d.isoformat() for d in all_dates]}, ensure_ascii=False, default=str)

HTML = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Control de Asistencia</title>
<script src="https://cdn.tailwindcss.com"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
  * {{ font-family: 'Inter', sans-serif; }}
  :root {{
    --radius: 0.5rem;
  }}
  .badge-a-tiempo  {{ background:#dcfce7; color:#16a34a; border:1px solid #86efac; }}
  .badge-tarde     {{ background:#fee2e2; color:#dc2626; border:1px solid #fca5a5; }}
  .badge-ausente   {{ background:#f3f4f6; color:#6b7280; border:1px solid #d1d5db; }}
  .badge-descanso  {{ background:#dbeafe; color:#2563eb; border:1px solid #93c5fd; }}
  .badge-disponible{{ background:#fef3c7; color:#d97706; border:1px solid #fcd34d; }}
  .badge-sin-turno {{ background:#f9fafb; color:#9ca3af; border:1px solid #e5e7eb; }}
  .status-dot {{ width:8px; height:8px; border-radius:50%; display:inline-block; }}
  .dot-a-tiempo  {{ background:#22c55e; }}
  .dot-tarde     {{ background:#ef4444; }}
  .dot-ausente   {{ background:#9ca3af; }}
  .dot-descanso  {{ background:#3b82f6; }}
  .dot-disponible{{ background:#f59e0b; }}
  .card {{ background:white; border:1px solid #e5e7eb; border-radius:0.75rem; box-shadow:0 1px 3px rgba(0,0,0,.07); }}
  .table-container {{ overflow-x:auto; }}
  thead th {{ position:sticky; top:0; background:#f8fafc; z-index:10; }}
  tr:hover td {{ background:#f8fafc; }}
  .pill {{
    display:inline-flex; align-items:center; gap:4px;
    padding:2px 8px; border-radius:9999px; font-size:11px; font-weight:500;
    white-space:nowrap;
  }}
  .animate-in {{ animation: fadeIn .3s ease-out; }}
  @keyframes fadeIn {{ from{{opacity:0;transform:translateY(4px)}} to{{opacity:1;transform:none}} }}
  .tooltip-container {{ position:relative; display:inline-block; }}
  .tooltip-text {{
    visibility:hidden; opacity:0; transition:opacity .15s;
    background:#1e293b; color:white; font-size:11px; border-radius:6px;
    padding:4px 8px; position:absolute; bottom:125%; left:50%; transform:translateX(-50%);
    white-space:nowrap; z-index:50; pointer-events:none;
  }}
  .tooltip-container:hover .tooltip-text {{ visibility:visible; opacity:1; }}
  .filter-btn.active {{ background:#0f172a; color:white; }}
</style>
</head>
<body class="bg-slate-50 min-h-screen p-4 md:p-8">

<div class="max-w-screen-2xl mx-auto animate-in">

  <!-- Header -->
  <div class="mb-8 flex items-start justify-between flex-wrap gap-4">
    <div>
      <div class="flex items-center gap-3 mb-1">
        <div class="w-9 h-9 rounded-lg bg-slate-900 flex items-center justify-center">
          <svg class="w-5 h-5 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24">
            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12l2 2 4-4M7.835 4.697a3.42 3.42 0 001.946-.806 3.42 3.42 0 014.438 0 3.42 3.42 0 001.946.806 3.42 3.42 0 013.138 3.138 3.42 3.42 0 00.806 1.946 3.42 3.42 0 010 4.438 3.42 3.42 0 00-.806 1.946 3.42 3.42 0 01-3.138 3.138 3.42 3.42 0 00-1.946.806 3.42 3.42 0 01-4.438 0 3.42 3.42 0 00-1.946-.806 3.42 3.42 0 01-3.138-3.138 3.42 3.42 0 00-.806-1.946 3.42 3.42 0 010-4.438 3.42 3.42 0 00.806-1.946 3.42 3.42 0 013.138-3.138z"/>
          </svg>
        </div>
        <h1 class="text-2xl font-bold text-slate-900">Control de Asistencia</h1>
      </div>
      <p class="text-slate-500 text-sm ml-12">Semana del 1 al 8 de junio 2026 &nbsp;·&nbsp; Gavela de 10 minutos aplicada</p>
    </div>
    <div class="flex gap-2 flex-wrap" id="filterBtns">
      <button onclick="filterTable('ALL')" class="filter-btn active px-3 py-1.5 rounded-lg text-sm font-medium border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition-colors">Todos</button>
      <button onclick="filterTable('TARDE')" class="filter-btn px-3 py-1.5 rounded-lg text-sm font-medium border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition-colors">Solo tardanzas</button>
      <button onclick="filterTable('AUSENTE')" class="filter-btn px-3 py-1.5 rounded-lg text-sm font-medium border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition-colors">Solo ausentes</button>
    </div>
  </div>

  <!-- KPI Cards -->
  <div class="grid grid-cols-2 md:grid-cols-4 gap-4 mb-8">
    <div class="card p-4">
      <p class="text-xs text-slate-500 font-medium uppercase tracking-wide mb-1">A tiempo</p>
      <p class="text-3xl font-bold text-slate-900">{stats['A_TIEMPO']}</p>
      <div class="mt-2 flex items-center gap-1.5"><span class="status-dot dot-a-tiempo"></span><span class="text-xs text-slate-500">registros puntuales</span></div>
    </div>
    <div class="card p-4">
      <p class="text-xs text-slate-500 font-medium uppercase tracking-wide mb-1">Tarde</p>
      <p class="text-3xl font-bold text-red-600">{stats['TARDE']}</p>
      <div class="mt-2 flex items-center gap-1.5"><span class="status-dot dot-tarde"></span><span class="text-xs text-slate-500">llegadas tardías</span></div>
    </div>
    <div class="card p-4">
      <p class="text-xs text-slate-500 font-medium uppercase tracking-wide mb-1">Ausente</p>
      <p class="text-3xl font-bold text-slate-600">{stats['AUSENTE']}</p>
      <div class="mt-2 flex items-center gap-1.5"><span class="status-dot dot-ausente"></span><span class="text-xs text-slate-500">sin registro</span></div>
    </div>
    <div class="card p-4">
      <p class="text-xs text-slate-500 font-medium uppercase tracking-wide mb-1">Descanso</p>
      <p class="text-3xl font-bold text-blue-600">{stats['DESCANSO']}</p>
      <div class="mt-2 flex items-center gap-1.5"><span class="status-dot dot-descanso"></span><span class="text-xs text-slate-500">días libres</span></div>
    </div>
  </div>

  <!-- Charts row -->
  <div class="grid md:grid-cols-2 gap-6 mb-8">
    <div class="card p-5">
      <h3 class="font-semibold text-slate-800 mb-4">Distribución general</h3>
      <div class="h-48"><canvas id="donutChart"></canvas></div>
    </div>
    <div class="card p-5">
      <h3 class="font-semibold text-slate-800 mb-4">Cumplimiento por día</h3>
      <div class="h-48"><canvas id="barChart"></canvas></div>
    </div>
  </div>

  <!-- Main table -->
  <div class="card">
    <div class="p-5 border-b border-slate-100">
      <div class="flex items-center justify-between flex-wrap gap-3">
        <h2 class="font-semibold text-slate-800">Detalle de marcaciones</h2>
        <div class="flex gap-3 flex-wrap text-xs text-slate-500">
          <span class="flex items-center gap-1.5"><span class="pill badge-a-tiempo">A tiempo</span></span>
          <span class="flex items-center gap-1.5"><span class="pill badge-tarde">Tarde</span></span>
          <span class="flex items-center gap-1.5"><span class="pill badge-ausente">Ausente</span></span>
          <span class="flex items-center gap-1.5"><span class="pill badge-descanso">Descanso</span></span>
        </div>
      </div>
    </div>
    <div class="table-container">
      <table class="w-full text-sm" id="mainTable">
        <thead>
          <tr class="text-left text-xs text-slate-500 font-medium">
            <th class="px-5 py-3 whitespace-nowrap">Analista</th>
            <th class="px-3 py-3 whitespace-nowrap hidden md:table-cell">Función</th>
            {"".join(f'<th class="px-3 py-3 text-center whitespace-nowrap"><div class="font-semibold text-slate-700">{dn}</div><div class="text-slate-400 font-normal">{dd}</div></th>' for dn, dd in zip(day_names, dates_display))}
            <th class="px-4 py-3 text-center whitespace-nowrap">Score</th>
          </tr>
        </thead>
        <tbody id="tableBody" class="divide-y divide-slate-50">
        </tbody>
      </table>
    </div>
  </div>

  <p class="text-center text-xs text-slate-400 mt-6">Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} &nbsp;·&nbsp; Solo se considera el primer registro del día</p>
</div>

<script>
const DATA = {data_json};

const statusLabel = {{
  'A_TIEMPO':  'A tiempo',
  'TARDE':     'Tarde',
  'AUSENTE':   'Ausente',
  'DESCANSO':  'Descanso',
  'DISPONIBLE':'Disponible',
  'SIN_TURNO': '—'
}};
const statusClass = {{
  'A_TIEMPO':  'badge-a-tiempo',
  'TARDE':     'badge-tarde',
  'AUSENTE':   'badge-ausente',
  'DESCANSO':  'badge-descanso',
  'DISPONIBLE':'badge-disponible',
  'SIN_TURNO': 'badge-sin-turno'
}};

let currentFilter = 'ALL';

function buildTable(filter) {{
  const tbody = document.getElementById('tableBody');
  tbody.innerHTML = '';

  DATA.results.forEach(person => {{
    // Apply filter: show row if it has at least one day matching the filter
    if (filter !== 'ALL') {{
      const hasMatch = person.days.some(d => d.status === filter);
      if (!hasMatch) return;
    }}

    const tr = document.createElement('tr');
    tr.className = 'hover:bg-slate-50 transition-colors';

    // Compute score
    const relevant = person.days.filter(d => !['DESCANSO','DISPONIBLE','SIN_TURNO'].includes(d.status));
    const onTime = person.days.filter(d => d.status === 'A_TIEMPO').length;
    const score = relevant.length > 0 ? Math.round(onTime / relevant.length * 100) : null;
    const scoreColor = score === null ? 'text-slate-400' : score >= 80 ? 'text-green-600' : score >= 50 ? 'text-yellow-600' : 'text-red-600';

    let html = `
      <td class="px-5 py-3 whitespace-nowrap">
        <div class="font-medium text-slate-800">${{person.name}}</div>
      </td>
      <td class="px-3 py-3 whitespace-nowrap hidden md:table-cell text-slate-500 text-xs">${{person.function}}</td>
    `;

    person.days.forEach(day => {{
      let tooltip = '';
      if (day.scheduled) tooltip += `Turno: ${{day.scheduled}}`;
      if (day.arrived) tooltip += `${{tooltip ? ' · ' : ''}}Llegó: ${{day.arrived}}`;
      if (day.late_by) tooltip += ` (+${{day.late_by}})`;

      html += `
        <td class="px-3 py-3 text-center">
          <div class="tooltip-container flex justify-center">
            <span class="pill ${{statusClass[day.status] || 'badge-sin-turno'}}">${{statusLabel[day.status] || '—'}}</span>
            ${{tooltip ? `<span class="tooltip-text">${{tooltip}}</span>` : ''}}
          </div>
        </td>`;
    }});

    html += `<td class="px-4 py-3 text-center">
      <span class="font-semibold ${{scoreColor}}">${{score !== null ? score + '%' : '—'}}</span>
    </td>`;

    tr.innerHTML = html;
    tbody.appendChild(tr);
  }});
}}

function filterTable(type) {{
  currentFilter = type;
  document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
  event.currentTarget.classList.add('active');
  buildTable(type);
}}

// ── Charts ──────────────────────────────────────────────────────────────────
function buildDonut() {{
  const counts = {{ A_TIEMPO: 0, TARDE: 0, AUSENTE: 0, DESCANSO: 0 }};
  DATA.results.forEach(p => p.days.forEach(d => {{
    if (counts[d.status] !== undefined) counts[d.status]++;
  }}));
  new Chart(document.getElementById('donutChart'), {{
    type: 'doughnut',
    data: {{
      labels: ['A tiempo', 'Tarde', 'Ausente', 'Descanso'],
      datasets: [{{ data: [counts.A_TIEMPO, counts.TARDE, counts.AUSENTE, counts.DESCANSO],
        backgroundColor: ['#22c55e','#ef4444','#9ca3af','#3b82f6'],
        borderWidth: 0, hoverOffset: 4 }}]
    }},
    options: {{ plugins: {{ legend: {{ position: 'right', labels: {{ boxWidth: 10, font: {{ size: 11 }} }} }} }}, cutout: '70%', maintainAspectRatio: false }}
  }});
}}

function buildBar() {{
  const dates = DATA.dates;
  const onTime = dates.map(d => 0);
  const late   = dates.map(d => 0);
  const absent = dates.map(d => 0);

  DATA.results.forEach(p => p.days.forEach((day, i) => {{
    if (day.status === 'A_TIEMPO') onTime[i]++;
    else if (day.status === 'TARDE') late[i]++;
    else if (day.status === 'AUSENTE') absent[i]++;
  }}));

  const labels = dates.map(d => {{
    const dt = new Date(d + 'T00:00:00');
    return dt.toLocaleDateString('es', {{weekday:'short', day:'numeric'}});
  }});

  new Chart(document.getElementById('barChart'), {{
    type: 'bar',
    data: {{
      labels,
      datasets: [
        {{ label:'A tiempo', data: onTime, backgroundColor:'#22c55e', borderRadius:4 }},
        {{ label:'Tarde',    data: late,   backgroundColor:'#ef4444', borderRadius:4 }},
        {{ label:'Ausente',  data: absent, backgroundColor:'#e5e7eb', borderRadius:4 }}
      ]
    }},
    options: {{
      plugins: {{ legend: {{ labels: {{ boxWidth: 10, font: {{ size: 11 }} }} }} }},
      scales: {{ x: {{ stacked:true, grid:{{ display:false }} }}, y: {{ stacked:true, ticks:{{ stepSize:1 }} }} }},
      maintainAspectRatio: false
    }}
  }});
}}

buildTable('ALL');
buildDonut();
buildBar();
</script>
</body>
</html>"""

with open('reporte_asistencia.html', 'w', encoding='utf-8') as f:
    f.write(HTML)
print('OK - reporte_asistencia.html generado correctamente')
