# Estructura de los .docx de la PPS

Referencia técnica para modificar los documentos con python-docx. Cada documento se abre como `Document(path)` y se accede a los párrafos por índice (`doc.paragraphs[N]`) y a los runs dentro de cada párrafo (`doc.paragraphs[N].runs[M]`).

## PPS1 - Carta de aceptación (PPS1_Juan_Martín_Barril.docx)

Márgenes: L=720090, R=720090, T=900430, B=900430
Header: imagen logo UTN (media/image2.png)
Tabla: 7x6 (firmas Alumno / Supervisor / Representante)

### Párrafos a modificar

| Párrafo | Contenido | Runs a modificar |
|---------|-----------|------------------|
| P5 | Fecha | runs[0]="Buenos Aires ", runs[1]="[día] ", runs[2]="de [mes] de [año]." |

Todo lo demás queda igual (PPS1 no menciona el tema del trabajo).

### Párrafos que NO se modifican

- P1: Título "PRACTICA PROFESIONAL SUPERVISADA"
- P9: Texto principal con empresa, supervisor, alumno, cargo, carrera (todo en bold selectivo)
- P11: Designación supervisor de campo
- P14-P24: Talón de corte

---

## PPS2 - Plan de trabajo (PPS2_Juan_Martín_Barril.docx)

Márgenes: L=1080135, R=915670, T=900430, B=900430
Header: imagen logo UTN (media/image3.png)
Imagen inline: 1 (Gantt chart)
Tabla: 9x6 (firmas Alumno / Docente Evaluador)

### Párrafos a modificar

| Párrafo | Contenido | Cómo modificar |
|---------|-----------|----------------|
| P3 | Fecha encabezado | 6 runs: "Buenos Aires ", "[día] ", "de", " [Mes]", " de 20", "[últimos 2 dígitos]" |
| P5 | Texto con tema | 11 runs. runs[10] = tema en bold. El resto son fijos (nombre, carrera, legajo) |
| P12 | Objetivo general | runs[0] = texto completo |
| P15 | Objetivo específico 1 | runs[0] = texto |
| P16 | Objetivo específico 2 | runs[0] = texto |
| P17 | Objetivo específico 3 | runs[0] = texto |
| P18 | Objetivo específico 4 | runs[0] = texto |
| P21 | Ámbito | runs[0] = texto |
| P24 | Población | runs[0] = texto |
| P27 | Ubicación tiempo/espacio | runs[0] = texto |
| P37 | Fundamentación | runs[0] = texto |
| P46 | Aportes | runs[0] = texto |
| P49 | Fecha inicio | runs[0] = "DD/MM/YYYY" |
| P51 | Fecha fin | runs[0] = "DD/MM/YYYY" |
| P54 | Fecha inicio (pie) | runs[0]="Fecha de inicio:", runs[1]=" ", runs[2]="DD/MM/YYYY" |
| P55 | Fecha fin (pie) | runs[0]="Fecha de finalización:", runs[1]=" ", runs[2]="DD/MM/YYYY" |
| P56 | Jornada | runs[0]="Jornada laboral:", runs[1]=" 6 hs." |
| P57 | Total horas | runs[0]="Total de horas", runs[1]=": 45 días x 6 hs. = 270 hs. " |

### Párrafos que NO se modifican

- P1: Título
- P7: "PLAN DE TRABAJO..."
- P9: "Delimitación del tema" (título)
- P11: "Objetivo general" (título)
- P14: "Objetivos específicos" (título)
- P20: "Ámbito que abarca" (título)
- P23: "Población" (título)
- P26: "Ubicación en el tiempo y en el espacio" (título)
- P29: "Áreas de conocimiento que involucra" (título)
- P30-P34: Las 5 áreas de conocimiento (siempre iguales)
- P36: "Fundamentación" (título)
- P39: "Metodología" (título)
- P40: "La metodología será de campo."
- P42: "Tipo de tema..." (título)
- P43: "Se enmarcará en un tipo de trabajo práctico."
- P45: "Aportes que se espera..." (título)
- P48: "Fecha de inicio" (título)
- P50: "Fecha probable..." (título)
- P52: "Cronograma..." (título)
- P60-P69: Talón de corte

### Reemplazo del Gantt

La imagen inline (inline_shapes[0]) se reemplaza así:

```python
from docx.oxml.ns import qn

inline_shape = doc.inline_shapes[0]
blip = inline_shape._inline.graphic.graphicData.find(".//" + qn("a:blip"))
old_rid = blip.get(qn("r:embed"))
image_part = doc.part.rels[old_rid].target_part
with open(gantt_path, "rb") as f:
    image_part._blob = f.read()
image_part._content_type = "image/png"
```

### Generación del Gantt con matplotlib

```python
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime

# Colores por fase
phase_colors = {
    "Gestión": "#4472C4",
    "Análisis": "#ED7D31",
    "Diseño": "#FFC000",
    "Desarrollo": "#70AD47",
    "Testing": "#5B9BD5",
    "Implementación\ny cierre del\nproyecto": "#7030A0",
}

# tasks_data = [(fase, tarea, "YYYY-MM-DD", "YYYY-MM-DD"), ...]
# IMPORTANTE: las fechas deben ser CONTINUAS entre fases (sin gaps por fines de semana)
# La última tarea de una fase debe terminar el mismo día que empieza la primera de la siguiente

fig, ax = plt.subplots(figsize=(10, 8))
tasks_data_rev = list(reversed(tasks_data))

for i, (phase, task, start_str, end_str) in enumerate(tasks_data_rev):
    start = datetime.strptime(start_str, "%Y-%m-%d")
    end = datetime.strptime(end_str, "%Y-%m-%d")
    duration = (end - start).days + 1
    color = phase_colors.get(phase, "#999999")
    ax.barh(i, duration, left=mdates.date2num(start), height=0.6,
            color=color, edgecolor="white", linewidth=0.5)

ax.set_yticks(range(len(tasks_data_rev)))
ax.set_yticklabels([t[1] for t in tasks_data_rev], fontsize=7)
ax.xaxis.set_major_formatter(mdates.DateFormatter("%d/%m"))
ax.xaxis.set_major_locator(mdates.WeekdayLocator(interval=1))
plt.xticks(fontsize=7, rotation=45)
ax.grid(axis="x", alpha=0.3, linestyle="--")
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)

# Leyenda
legend_handles = [plt.Rectangle((0,0),1,1, fc=c, label=p.replace("\n"," "))
                  for p, c in phase_colors.items()]
ax.legend(handles=legend_handles, loc="lower right", fontsize=6,
          title="Leyenda de colores por fase", title_fontsize=7)

plt.tight_layout()
plt.savefig(gantt_path, dpi=200, bbox_inches="tight")
plt.close()
```

---

## PPS3 - Informe final (PPS3.docx)

Márgenes: L=1080135, R=1080135, T=900430, B=900430
Header: imagen logo UTN (media/image3.png) + imagen adicional (media/image1.gif)
Tablas: 2 (firmas Alumno/Docente + firmas 3 Docentes)
Estilos: Heading 1 (Índice), Heading 2 (secciones principales), Heading 3 (subfases), normal (texto)
Font body: size=152400 (~12pt)

### Estructura de secciones y párrafos

#### Carátula (página 1)

| Párrafo | Contenido | Cómo modificar |
|---------|-----------|----------------|
| P9 | Tema | runs[0]="Tema:", runs[1]=" [tema completo]" |
| P11 | Fecha | runs[0]="Fecha: ", runs[1]="[día] ", runs[2]="de ", runs[3]="[Mes] ", runs[4]="de 2", runs[5]="0[últimos 2]" |

#### Índice (página 2)

P31 = "Índice" (Heading 1). El índice de Google Docs/Notion se autogenera. No modificar.

#### Preliminares (P49-P69)

| Párrafo | Contenido | Notas |
|---------|-----------|-------|
| P49 | "Preliminares" (Heading 2) | No modificar |
| P51 | "Identificación del trabajo" (título bold) | No modificar |
| P53 | Texto identificación del trabajo | runs[0] = texto completo. Mencionar nombre del proyecto, empresa, descripción breve |
| P54 | Objetivo principal del proyecto | runs[0] = texto completo |
| P56 | "Identificación de la organización" (título bold) | No modificar |
| P58-P59 | Texto organización | NO MODIFICAR (misma agencia siempre) |
| P61 | "Identificación del área" (título bold) | No modificar |
| P63 | Texto del área | runs[0] = texto. Mantener estructura de reporte a Dirección |
| P65-P67 | Bullets: Team Leaders, Especialistas, Dirección | NO MODIFICAR (misma estructura) |
| P69 | Modalidad híbrida | NO MODIFICAR |

#### Introducción (P71-P113)

| Párrafo | Contenido | Notas |
|---------|-----------|-------|
| P71 | "Introducción" (Heading 2) | No modificar |
| P74 | "Organización" (título bold) | No modificar |
| P76 | Texto organización | NO MODIFICAR |
| P77 | "Misión" (título bold) | No modificar |
| P79 | Texto misión | NO MODIFICAR |
| P81 | "Visión" (título bold) | No modificar |
| P83 | Texto visión | NO MODIFICAR |
| P85 | "Objetivos" (título bold) | No modificar |
| P87-P91 | Bullets objetivos agencia | NO MODIFICAR |
| P92 | "Contexto" (título bold) | No modificar |
| P94 | Texto contexto | runs[0] = texto completo. Describir situación previa al proyecto |
| P95 | Texto contexto cont. | runs[0] = intro corta, runs[1] = nombre sistema en bold, runs[2] = cierre |
| P97 | "Metodología de trabajo" (título bold) | No modificar |
| P100 | Texto metodología | runs[0] = texto |
| P101 | Texto metodología cont. | runs[0] = texto |
| P103 | "Problemáticas" (título bold) | No modificar |
| P105 | Intro problemáticas | runs[0] = "Las principales problemáticas detectadas fueron:" |
| P107-P112 | 6 bullets de problemáticas | runs[0] = texto de cada una. P112 debe terminar con "\n" |
| P113 | Cierre problemáticas | runs[0] = texto |

#### Desarrollo (P114-P141)

| Párrafo | Contenido | Notas |
|---------|-----------|-------|
| P114 | "Desarrollo" (Heading 2) | No modificar |
| P116 | Intro desarrollo | runs[0] = texto intro estándar |
| P117 | "Primera fase - ..." (Heading 3) | runs[0] = título de la fase |
| P118 | Texto primera fase | runs[0] = párrafo principal |
| P119 | "El relevamiento permitió documentar:" | runs[0] = intro a bullets |
| P120-P124 | 5 bullets de lo relevado | runs[0] = texto. P124 termina con "\n" |
| P127 | Resultado del relevamiento | runs[0] = texto |
| P128 | Prototipo/decisión tecnológica | runs[0] = texto |
| P129 | "Segunda fase - ..." (título bold) | runs[0] = título |
| P130 | Texto segunda fase párrafo 1 | runs[0] = texto |
| P131 | Texto segunda fase párrafo 2 | runs[0] = texto |
| P132 | Texto segunda fase párrafo 3 | runs[0] = texto |
| P133 | Texto segunda fase cierre | runs[0] = texto |
| P134 | "Tercera fase: ..." (título bold) | runs[0] = título |
| P136 | Texto tercera fase | runs[0] = texto completo |
| P138 | "Cuarta fase - ..." (título bold) | runs[0] = título |
| P140 | Texto cuarta fase párrafo 1 | runs[0] = texto |
| P141 | Texto cuarta fase párrafo 2 | runs[0] = texto |

#### Conclusiones (P142-P146)

| Párrafo | Contenido | Notas |
|---------|-----------|-------|
| P142 | "Conclusiones" (Heading 2) | No modificar |
| P143 | Párrafo 1: logros del proyecto | runs[0] = texto |
| P144 | Párrafo 2: impacto personal/profesional | runs[0] = texto |
| P145 | Párrafo 3: interdisciplinariedad | runs[0] = texto |
| P146 | Párrafo 4: cierre/síntesis | runs[0] = texto |

#### Referencias (P148-P154)

| Párrafo | Contenido | Notas |
|---------|-----------|-------|
| P148 | "Referencias" (Heading 2) | No modificar |
| P150 | Referencia 1 texto | runs[0] = '[1] Autor, "Título"...' |
| P151 | Referencia 1 URL | runs[0] = URL (o vacío si es libro) |
| P153 | Referencia 2 texto | runs[0] = '[2] Autor, "Título"...' |
| P154 | Referencia 2 URL | runs[0] = URL (o vacío si es libro) |

---

## PPS4 - Evaluación del supervisor (PPS4.docx)

Márgenes: L=1080135, R=1080135, T=900430, B=900430
Header: imagen logo UTN (media/image3.png + media/image1.gif)
Tablas: 2 (evaluación 15x5 + firmas 7x6)

### Párrafos a modificar

| Párrafo | Contenido | Cómo modificar |
|---------|-----------|----------------|
| P7 | Actividades realizadas | runs[0-1] = labels bold (no tocar), runs[2] = texto actividad |
| P8 | Período | runs[2]="DD", [4]="MM", [6]="YYYY" (inicio), runs[8]="DD", [10]="MM", [12]="YYYY" (fin), runs[13]="." |
| P11 | Observaciones | runs[0]="Observaciones: " (no tocar), runs[1] = texto completo |
| P19 | Fecha talón | runs[0]="Fecha: [día]", [3]=" [mes]", [4]=".de 20", [5]="[últimos 2]" |

### Párrafos que NO se modifican

- P2-P3: Título y subtítulo
- P5: Apellido y nombre (siempre Juan Martín Barril)
- P6: Supervisor (siempre Guillermina Vecchione)
- P9: Horas (mantener "270")
- Tabla 0: Evaluación de desempeño (mantener todo en "Muy bien logrado" = columna [3])
- Tabla 1: Firmas
- P15-P24: Talón de corte (excepto P19 fecha)
