# Control de Asistencia

Dashboard web para analizar marcaciones de asistencia desde un dispositivo Face ID. Carga un archivo Excel, cruza los registros con la malla de turnos y calcula automáticamente quién llegó a tiempo, tarde o no se presentó.

---

## Requisitos

- Navegador moderno (Chrome, Edge, Firefox)
- Archivo Excel `.xlsx` con dos hojas:
  - **Hoja 1 (`record`)** — exportación del sistema Face ID
  - **Hoja 2 (malla de turno)** — horarios asignados por analista

No requiere instalación ni servidor. Todo corre en el navegador.

---

## Estructura del Excel

### Hoja 1 — `record` (marcaciones Face ID)

| Columna | Descripción |
|---|---|
| ID | Identificador único del dispositivo |
| Name | Nombre completo de la persona |
| Job number | Correo o número de empleado |
| Mask | Indicador de mascarilla |
| Temperature | Temperatura registrada |
| Access Time | Fecha y hora de la marcación |
| Picture | Nombre del archivo de imagen |

> Solo se toma el **primer registro del día** por persona. Los registros duplicados del mismo día se ignoran.

### Hoja 2 — Malla de turno

| Columna | Descripción |
|---|---|
| A | Nombre del analista |
| B | Función / área |
| C en adelante | Un turno por día (una columna por fecha) |

**Formatos de turno aceptados:**

```
14:00-22:00
06:00-14:00
08:00 - 17:00
6:00 a 14:00
14:30 a 22:00
DESCANSO
DISPONIBLE
```

---

## Cómo usar

1. Abrir `reporte_asistencia.html` en el navegador.
2. Arrastrar el archivo Excel al área de carga, o hacer clic para seleccionarlo.
3. El dashboard se genera automáticamente.
4. Usar el dropdown **"Todos los analistas"** para filtrar por persona.
5. Alternar entre las vistas **Detalle** y **Grilla** en la tabla.

---

## Lógica de negocio

### Gavela
Se aplican **5 minutos de tolerancia** sobre la hora de entrada programada.

| Ejemplo | Turno | Llegó | Resultado |
|---|---|---|---|
| Dentro de gavela | 08:00 | 08:04:59 | A tiempo |
| Exactamente en gavela | 08:00 | 08:05:00 | A tiempo |
| Fuera de gavela | 08:00 | 08:05:01 | Tarde |

### Estados posibles

| Estado | Descripción |
|---|---|
| **A tiempo** | Llegó dentro de los 5 minutos de gavela |
| **Tarde** | Llegó después de la gavela |
| **Ausente** | Tenía turno pero no hay registro en Face ID |
| **Descanso** | Día libre según malla |
| **Disponible** | Marcado como disponible en malla |

### Columna "Tarde neto"
Muestra únicamente el tiempo **por encima de la gavela**. Si el turno era a las 08:00 y la persona llegó a las 08:17, el tarde neto es `+12m 0s` (17 - 5 = 12 minutos).

### Corte de datos
El dashboard solo evalúa los días que existen en los registros Face ID. Si la malla cubre hasta el día 8 pero Face ID solo tiene datos hasta el día 5, los días 6, 7 y 8 **no se cuentan como ausencias**.

### Matcheo de nombres
Los nombres en la malla (generalmente abreviados, ej. `"Paola Garcia"`) se cruzan automáticamente con los nombres completos del Face ID (ej. `"Paola Andrea García García"`) usando coincidencia parcial normalizada sin tildes.

---

## Dashboard

### Tarjetas KPI

| Card | Vista todos | Vista analista individual |
|---|---|---|
| Puntualidad | % general | % del analista |
| A Tiempo | Total marcaciones puntuales | Ídem |
| Tardanzas | Total + promedio de minutos | Ídem |
| Ausencias | Total sin registro | Ídem |
| Card 5 | Mejor puntualidad (nombre + %) | Peor tardanza del período |
| Card 6 | Más tardanzas (nombre + %) | Días de descanso |

### Gráficas

| Gráfica | Descripción |
|---|---|
| Distribución | Donut con proporción A tiempo / Tarde / Ausente / Descanso |
| Cumplimiento por día | Barras apiladas por fecha |
| Score por analista | Barras de progreso ordenadas de mayor a menor |
| A tiempo vs Tarde | Barras bicolor por analista, ordenadas por más tardanzas |

### Tabla — Vista Detalle
Filas planas por persona × día. Columnas: Analista, Función, Fecha, Turno, Llegó, Tarde neto, Estado. Ordenable por cualquier columna. Fila de totales al pie.

### Tabla — Vista Grilla
Filas = analistas, columnas = fechas. Cada celda muestra turno programado, hora de llegada y diferencia neta. Columna "Total tarde" por persona. Fila de totales al pie por día y gran total.

---

## Archivos

```
ControlAsistencia/
├── reporte_asistencia.html   # Aplicación completa (standalone)
├── generate_report.py        # Script Python alternativo (genera HTML estático)
├── asistencia.xlsx           # Archivo de ejemplo
└── README.md
```

---

## Dependencias (cargadas desde CDN)

| Librería | Uso |
|---|---|
| [Tailwind CSS](https://tailwindcss.com) | Estilos |
| [Chart.js 4.4](https://www.chartjs.org) | Gráficas |
| [SheetJS (xlsx)](https://sheetjs.com) | Lectura de Excel en el navegador |
| [Inter](https://fonts.google.com/specimen/Inter) | Tipografía |
