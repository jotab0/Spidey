# Generador de PPS2 - Plan de trabajo (UTN FRBA)

Genera el documento PPS2 (plan de trabajo con cronograma Gantt) para la Práctica Profesional Supervisada.

## Argumento

$ARGUMENTS = tema de la nueva PPS (ej: "Implementación de un sistema de automatización de procesos operativos")

## Contexto

- **Alumno:** Juan Martín Barril (legajo 207.821-1)
- **Carrera:** Ingeniería en Sistemas de Información, UTN FRBA
- **Empresa:** INN Studio (agencia de marketing digital, 45+ personas)
- **Supervisora:** Guillermina Vecchione (CEO)
- **Modalidad:** Híbrida (remota L-M-V, presencial M-J en Palermo, CABA)
- **Template base:** `/Users/juanbarril/Proyectos/Proyectos/PPS/docx/PPS2_Juan_Martín_Barril.docx`
- **Salida:** `/Users/juanbarril/Proyectos/Proyectos/Spidey/docx/PPS2_<sufijo>.docx`

## Paso 1: Recopilar información

Usar AskUserQuestion para obtener:
1. **Fechas:** inicio y fin (default: 2 meses, 45 días hábiles x 6 hs = 270 hs)
2. **Nombre de salida:** sufijo para el archivo (ej: `idea5` genera `PPS2_idea5.docx`)
3. **Gantt:** si generar nuevo diagrama o dejar el existente

## Paso 2: Generar contenido

Redactar contenido para el tema `$ARGUMENTS` con tono formal académico:
- 1 objetivo general
- 4 objetivos específicos
- Ámbito, población, ubicación tiempo/espacio
- Fundamentación (por qué se eligió este tema)
- Aportes esperados (profesional y organizacional)
- ~20 tareas para el Gantt distribuidas en 6 fases: Gestión, Análisis, Diseño, Desarrollo, Testing, Implementación y cierre

**Campos fijos (NO cambiar):**
- Áreas de conocimiento: Sistemas y organizaciones, Análisis de sistemas, Diseño de sistemas, Administración de recursos, Gestión de datos
- Metodología: "de campo"
- Tipo: "trabajo práctico"
- Jornada: 6 hs
- Total horas: "45 días x 6 hs. = 270 hs."

## Paso 3: Generar el script Python

Escribir un archivo `gen_pps2.py` en `/Users/juanbarril/Proyectos/Proyectos/Spidey/scripts/` y ejecutarlo con `python3`. NUNCA usar heredocs con comillas.

### Estructura del script

```python
from docx import Document
from docx.oxml.ns import qn
import shutil
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime, timedelta

src = "/Users/juanbarril/Proyectos/Proyectos/PPS/docx/PPS2_Juan_Martín_Barril.docx"
dst = "/Users/juanbarril/Proyectos/Proyectos/Spidey/docx/PPS2_<sufijo>.docx"
shutil.copy2(src, dst)
doc = Document(dst)
```

### Párrafos a modificar

| Párrafo | Contenido | Cómo modificar |
|---------|-----------|----------------|
| P3 | Fecha encabezado | 6 runs: `[0]="Buenos Aires "`, `[1]="[día] "`, `[2]="de"`, `[3]=" [Mes]"`, `[4]=" de 20"`, `[5]="[últimos 2 dígitos]"` |
| P5 | Texto con tema | 11 runs. `runs[10]` = tema en bold. Runs 0-9 son fijos: `[0]="El que suscribe "`, `[1]="Juan Martín Barril"`, `[2]=", alumno de la carrera de "`, `[3]="Ingeniería en Sistemas de Información"`, `[4]=", Legajo Número: "`, `[5]="207.821-1"`, `[6]=", solicita autorización para iniciar la "`, `[7]="Práctica Profesional Supervisada"`, `[8]=" sobre el tema"`, `[9]=" "` |
| P12 | Objetivo general | `runs[0]` = texto completo |
| P15 | Obj. específico 1 | `runs[0]` = texto |
| P16 | Obj. específico 2 | `runs[0]` = texto |
| P17 | Obj. específico 3 | `runs[0]` = texto |
| P18 | Obj. específico 4 | `runs[0]` = texto |
| P21 | Ámbito | `runs[0]` = texto |
| P24 | Población | `runs[0]` = texto |
| P27 | Ubicación tiempo/espacio | `runs[0]` = texto |
| P37 | Fundamentación | `runs[0]` = texto |
| P46 | Aportes | `runs[0]` = texto |
| P49 | Fecha inicio | `runs[0]` = "DD/MM/YYYY" |
| P51 | Fecha fin | `runs[0]` = "DD/MM/YYYY" |
| P54 | Fecha inicio (pie) | `runs[0]="Fecha de inicio:"`, `runs[1]=" "`, `runs[2]="DD/MM/YYYY"` |
| P55 | Fecha fin (pie) | `runs[0]="Fecha de finalización:"`, `runs[1]=" "`, `runs[2]="DD/MM/YYYY"` |
| P56 | Jornada | `runs[0]="Jornada laboral:"`, `runs[1]=" 6 hs."` |
| P57 | Total horas | `runs[0]="Total de horas"`, `runs[1]=": 45 días x 6 hs. = 270 hs. "` |

### Generación del Gantt

```python
tasks_data = [
    # (fase, tarea, "YYYY-MM-DD", "YYYY-MM-DD"),
    # ~20 tareas en 6 fases, fechas continuas sin gaps entre fases
]

phase_colors = {
    "Gestión": "#4472C4",
    "Análisis": "#ED7D31",
    "Diseño": "#FFC000",
    "Desarrollo": "#70AD47",
    "Testing": "#5B9BD5",
    "Implementación\ny cierre del\nproyecto": "#7030A0",
}

fig, ax = plt.subplots(figsize=(10, 8))

# Índice de días hábiles (sin fines de semana)
_d = datetime(YYYY, M, D)  # unos días antes del inicio
_end = datetime(YYYY, M, D)  # unos días después del fin
all_working_days = []
while _d <= _end:
    if _d.weekday() < 5:
        all_working_days.append(_d)
    _d += timedelta(days=1)
date_to_idx = {d: i for i, d in enumerate(all_working_days)}

tasks_data_rev = list(reversed(tasks_data))
for i, (phase, task, start_str, end_str) in enumerate(tasks_data_rev):
    start = datetime.strptime(start_str, "%Y-%m-%d")
    end = datetime.strptime(end_str, "%Y-%m-%d")
    start_idx = date_to_idx[start]
    end_idx = date_to_idx[end]
    duration = end_idx - start_idx + 1
    color = phase_colors.get(phase, "#999999")
    ax.barh(i, duration, left=start_idx, height=0.6, color=color, edgecolor="white", linewidth=0.5)

ax.set_yticks(range(len(tasks_data_rev)))
ax.set_yticklabels([t[1] for t in tasks_data_rev], fontsize=7, fontfamily="sans-serif")
mondays = [d for d in all_working_days if d.weekday() == 0]
ax.set_xticks([date_to_idx[d] for d in mondays])
ax.set_xticklabels([d.strftime("%d/%m") for d in mondays], fontsize=7, rotation=45)
ax.set_xlim(-1, len(all_working_days))
ax.grid(axis="x", alpha=0.3, linestyle="--")
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)

legend_handles = [plt.Rectangle((0,0),1,1, fc=c, label=p.replace("\n"," "))
                  for p, c in phase_colors.items()]
ax.legend(handles=legend_handles, loc="lower right", fontsize=6,
          title="Leyenda de colores por fase", title_fontsize=7)

plt.tight_layout()
gantt_path = "/Users/juanbarril/Proyectos/Proyectos/Spidey/scripts/gantt_<sufijo>.png"
plt.savefig(gantt_path, dpi=200, bbox_inches="tight")
plt.close()
```

### Reemplazo del Gantt en el docx

```python
inline_shape = doc.inline_shapes[0]
blip = inline_shape._inline.graphic.graphicData.find(".//" + qn("a:blip"))
old_rid = blip.get(qn("r:embed"))
image_part = doc.part.rels[old_rid].target_part
with open(gantt_path, "rb") as f:
    image_part._blob = f.read()
image_part._content_type = "image/png"

doc.save(dst)
```

## Paso 4: Verificar

Listar archivos generados y confirmar tamaño razonable.

## Reglas

- NUNCA modificar el template original
- NUNCA usar heredocs con comillas dentro
- Siempre escribir el script como archivo `.py` separado y ejecutar con `python3`
- Los archivos de salida van en `/Users/juanbarril/Proyectos/Proyectos/Spidey/docx/`
- El Gantt se genera con matplotlib y se embebe como inline image
- Fechas del Gantt deben ser días hábiles (lunes a viernes)
- Las fechas entre fases deben ser continuas (sin gaps)
