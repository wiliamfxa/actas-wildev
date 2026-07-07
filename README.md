# Generador de Actas — HENKA

Software que toma **dos archivos**:

1. **Archivo BASE** → la plantilla de Acta (`.docx`). Su diseño (colores,
   bordes, tablas, encabezados fusionados) se conserva **exactamente igual**.
2. **Archivo FUENTE** → de donde se extrae la información (transcripción de
   reunión, minuta, notas, correo — `.docx`, `.txt` o `.md`).

Y genera el Acta ya completada, lista para descargar.

## ¿Cómo funciona?

- `extractor.py`: lee el archivo fuente y usa la API de Gemini para
  convertir el contenido (por ejemplo una transcripción larga y desordenada
  de Teams) en un JSON estructurado: objetivo, lugar, fecha/duración,
  participantes, agenda, temas tratados y riesgos/acciones.
- `filler.py`: abre el archivo base **sin recrearlo**, y solo reemplaza el
  texto dentro de las celdas de las tablas ya existentes. Si hay más
  participantes o más riesgos de los que la plantilla trae por defecto,
  **clona filas nuevas a nivel XML** copiando el formato exacto (bordes,
  fuente, alineación) de la última fila, para que nunca se pierda el diseño.
- `app.py` / `templates/index.html`: interfaz web para seleccionar ambos
  archivos con el navegador.
- `cli.py`: misma funcionalidad por línea de comandos, sin navegador.

## Instalación

```bash
cd acta_filler
python3 -m venv venv
source venv/bin/activate        # en Windows: venv\Scripts\activate
pip install -r requirements.txt
```

Necesitas una API key de Gemini (https://aistudio.google.com/):

```bash
export GEMINI_API_KEY="AQ.Ab..."      # en Windows: set GEMINI_API_KEY=AQ.Ab...
```

## Uso — Interfaz web

```bash
python app.py
```

Abre `http://localhost:5000`, selecciona el archivo base y el archivo
fuente, y descarga el `.docx` generado.

## Uso — Línea de comandos

```bash
python cli.py --base plantilla_acta.docx --source transcripcion.docx --output Acta_final.docx
```

## Adaptar a otra plantilla base

El script está calibrado para el formato de Acta de HENKA (5 tablas: datos
generales, participantes, agenda, temas tratados, riesgos/acciones). Si usas
otra plantilla:

1. Corre `python -c "from docx import Document; d=Document('tu_base.docx'); [print(i, [c.text for c in t.rows[0].cells]) for i,t in enumerate(d.tables)]"`
   para ver cuántas tablas tiene y en qué orden.
2. Ajusta en `filler.py` la función `fill_acta()` con los índices de tabla y
   fila donde empiezan los datos reales (algunas plantillas fusionan las 2
   primeras filas del encabezado — revísalo con la celda `vMerge` en el XML).
3. Ajusta el `SYSTEM_PROMPT` de `extractor.py` si tu plantilla tiene campos
   distintos.

## Notas

- El archivo fuente puede ser mucho más largo que el acta final (p. ej. una
  transcripción de 1 hora): el extractor la resume y sintetiza, no la copia
  literal.
- Si la fuente es muy extensa (>60,000 caracteres aprox.), se conserva el
  inicio y el cierre de la conversación (donde suelen estar el objetivo y
  los acuerdos) y se omite el tramo intermedio, para no exceder límites de
  contexto razonables.
- Junto al `.docx` de salida se guarda un `.json` con los datos extraídos,
  útil para revisar o corregir manualmente antes de compartir el acta.
