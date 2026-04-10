---
name: gen-pps
description: Genera los 4 documentos de la PPS (PPS1-PPS4) a partir de los templates .docx del cuatrimestre anterior, cambiando solo el contenido. Usar cuando se quiera crear una nueva PPS con un tema distinto.
argument-hint: "[tema de la nueva PPS]"
disable-model-invocation: true
---

# Generador de documentos PPS - UTN FRBA

## Contexto

El usuario es Juan Martín Barril (legajo 207821-1), alumno de Ingeniería en Sistemas de Información en UTN FRBA. Trabaja como Analista en Sistemas en INN Studio, una agencia de marketing digital. Su supervisora de campo es Guillermina Vecchione (CEO).

La PPS requiere 4 formularios .docx con formato estricto de la UTN. Los templates base están en:
- `docx/PPS1_Juan_Martín_Barril.docx` (carta de aceptación de la empresa)
- `docx/PPS2_Juan_Martín_Barril.docx` (plan de trabajo con cronograma Gantt)
- `docx/PPS3.docx` (informe final: preliminares, introducción, desarrollo, conclusiones)
- `docx/PPS4.docx` (evaluación del supervisor de campo)

Todos los paths son relativos a `/Users/juanbarril/Proyectos/Proyectos/PPS/`.

## Instrucciones

Cuando el usuario invoque `/gen-pps [tema]`:

### Paso 1: Recopilar información

Usar AskUserQuestion para obtener:
1. **Fechas**: inicio y fin de la PPS (default: 2 meses, 270 hs, jornada 6 hs)
2. **Nombre de salida**: sufijo para los archivos (ej: `idea4` genera `PPS1_idea4.docx`)
3. **Gantt**: si generar nuevo, mantener el anterior, o dejar vacío
4. **PPS4**: si inventar las observaciones del supervisor o dejar placeholder

### Paso 2: Generar contenido

Redactar todo el contenido nuevo para el tema `$ARGUMENTS` manteniendo el tono y estilo de la PPS anterior (formal académico, primera persona en conclusiones). El contenido debe incluir:

- Objetivo general y 4 objetivos específicos
- Ámbito, población, fundamentación
- Contexto y problemáticas (6 bullets)
- Desarrollo en 4 fases (Gestión y Análisis, Diseño y desarrollo, Pruebas y documentación, Implementación y cierre)
- Conclusiones (4 párrafos: logros, impacto personal, interdisciplinariedad, cierre)
- Referencias (2-3)
- Observaciones del supervisor (si aplica)
- Cronograma con ~20 tareas distribuidas en las 4 fases + gestión + análisis

### Paso 3: Generar los .docx

Crear UN script Python por cada documento (4 scripts: `gen_pps1.py`, `gen_pps2.py`, `gen_pps3.py`, `gen_pps4.py`) y ejecutarlos. NO usar heredocs con comentarios que tengan comillas (causa desync de quote tracking en el shell). Siempre escribir los scripts como archivos .py con la tool Write y ejecutarlos con `python3 <script>.py`.

La estrategia es: copiar el .docx original con `shutil.copy2` y modificar solo el texto de los runs con `python-docx`, preservando formato, márgenes, headers, logos, tablas y talón de corte.

Para los detalles exactos de la estructura de cada documento, ver [docx-structure.md](docx-structure.md).

### Paso 4: Verificar

Listar los archivos generados y verificar que existen con tamaño razonable.

## Reglas importantes

- NUNCA modificar los archivos template originales
- NUNCA usar heredocs (`<< 'EOF'`) con comentarios que tengan comillas dentro
- Siempre escribir scripts .py como archivos separados y ejecutarlos
- Los archivos de salida van en la carpeta `docx/`
- Limpiar los scripts .py temporales al final si el usuario lo pide
- El Gantt se genera con matplotlib y se reemplaza la imagen inline del PPS2
- Las áreas de conocimiento son siempre las mismas: Sistemas y organizaciones, Análisis de sistemas, Diseño de sistemas, Administración de recursos, Gestión de datos
- La metodología siempre es "de campo" y el tipo siempre es "trabajo práctico"
- La modalidad es híbrida: remota L-M-V, presencial M-J, en Palermo CABA
