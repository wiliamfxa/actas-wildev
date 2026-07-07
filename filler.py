"""
filler.py
----------
Rellena una plantilla de Acta de Reunión (.docx) con datos extraídos,
SIN alterar el diseño original (colores, bordes, fuentes, tamaños de
tabla, encabezados combinados, etc.).

Estrategia:
- Nunca se recrea el documento: se abre el .docx base tal cual y solo
  se modifica el TEXTO dentro de las celdas ya existentes.
- Cuando faltan filas de datos (p. ej. hay 5 participantes pero la
  plantilla solo trae 2 filas vacías), se clona la última fila de datos
  a nivel XML (deepcopy) para heredar exactamente su formato, y luego
  se le pone el texto nuevo.
"""

import copy
from docx import Document
from docx.oxml.ns import qn


# --------------------------------------------------------------------
# Utilidades de bajo nivel
# --------------------------------------------------------------------

def set_cell_text(cell, text):
    """
    Reemplaza el texto de una celda conservando el formato del primer
    'run' existente (fuente, tamaño, color, negrita...). Si la celda
    tiene varios párrafos/runs, se dejan solo el primer párrafo y el
    primer run, y se eliminan los demás para no arrastrar texto viejo.
    """
    text = "" if text is None else str(text).strip()

    paragraphs = cell.paragraphs
    first_p = paragraphs[0]

    # Elimina párrafos extra (por si la celda placeholder tenía saltos de línea)
    for p in paragraphs[1:]:
        p._element.getparent().remove(p._element)

    runs = first_p.runs
    if runs:
        first_run = runs[0]
        first_run.text = text
        # Elimina runs sobrantes conservando el formato del primero
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        first_p.add_run(text)


def clone_row(table, template_row_index):
    """
    Clona (deepcopy) una fila existente de la tabla a nivel XML y la
    agrega al final. Devuelve el objeto Row recién creado, ya con el
    mismo formato/bordes/anchos que la fila plantilla.
    """
    template_tr = table.rows[template_row_index]._tr
    new_tr = copy.deepcopy(template_tr)
    table._tbl.append(new_tr)
    return table.rows[-1]


def clear_row_texts(row):
    for cell in row.cells:
        set_cell_text(cell, "")


def fill_dynamic_table(table, first_data_row_index, items, field_order):
    """
    Rellena una tabla que tiene una o más filas de datos ya presentes
    (usadas como plantilla de formato) y clona filas adicionales si
    'items' trae más registros de los que hay filas disponibles.

    table                : objeto Table de python-docx
    first_data_row_index : índice de la primera fila de datos (no encabezado)
    items                : lista de dicts con los valores a insertar
    field_order           : lista de keys de cada dict, en el orden de columnas
    """
    if not items:
        # No hay datos: se limpia la fila plantilla y se deja en blanco
        if len(table.rows) > first_data_row_index:
            clear_row_texts(table.rows[first_data_row_index])
        return

    available_rows = len(table.rows) - first_data_row_index

    # Clona filas adicionales si hacen falta (a partir de la última fila existente)
    while available_rows < len(items):
        clone_row(table, len(table.rows) - 1)
        available_rows += 1

    for offset, item in enumerate(items):
        row = table.rows[first_data_row_index + offset]
        for col_index, field in enumerate(field_order):
            if col_index < len(row.cells):
                set_cell_text(row.cells[col_index], item.get(field, ""))

    # Si sobran filas vacías de plantilla (más filas que items), se limpian
    total_rows = len(table.rows)
    for extra in range(first_data_row_index + len(items), total_rows):
        clear_row_texts(table.rows[extra])


# --------------------------------------------------------------------
# Relleno principal
# --------------------------------------------------------------------

def fill_acta(base_path: str, data: dict, output_path: str):
    """
    data esperado (todas las claves opcionales, se dejan vacías si faltan):
    {
      "objetivo": str,
      "lugar": str,
      "fecha_hora_duracion": str,
      "elaborado_por": str,
      "participantes": [{"nombre":..., "rol":..., "organizacion":...}, ...],
      "agenda": [{"numero":..., "tema":...}, ...],
      "temas_tratados": [{"numero":..., "descripcion":..., "responsable":...}, ...],
      "problemas_riesgos_acciones": [
          {"tipo":..., "descripcion":..., "responsable":..., "fecha_compromiso":...}, ...
      ]
    }
    """
    doc = Document(base_path)
    tables = doc.tables

    if len(tables) < 5:
        raise ValueError(
            f"Se esperaban 5 tablas en la plantilla base y se encontraron {len(tables)}. "
            "Revisa que el archivo base sea el formato de Acta original de HENKA."
        )

    tabla_info, tabla_participantes, tabla_agenda, tabla_temas, tabla_riesgos = tables[:5]

    # 1) Tabla de información del documento (clave/valor, 4 filas fijas)
    info_map = {
        0: data.get("objetivo", ""),
        1: data.get("lugar", ""),
        2: data.get("fecha_hora_duracion", ""),
        3: data.get("elaborado_por", ""),
    }
    for row_idx, value in info_map.items():
        if row_idx < len(tabla_info.rows):
            set_cell_text(tabla_info.rows[row_idx].cells[1], value)

    # 2) Participantes (encabezado ocupa filas 0-1 fusionadas -> datos desde fila 2)
    fill_dynamic_table(
        tabla_participantes,
        first_data_row_index=2,
        items=data.get("participantes", []),
        field_order=["nombre", "rol", "organizacion"],
    )

    # 3) Agenda (encabezado filas 0-1 -> datos desde fila 2)
    fill_dynamic_table(
        tabla_agenda,
        first_data_row_index=2,
        items=data.get("agenda", []),
        field_order=["numero", "tema"],
    )

    # 4) Temas tratados (encabezado filas 0-1 -> datos desde fila 2)
    fill_dynamic_table(
        tabla_temas,
        first_data_row_index=2,
        items=data.get("temas_tratados", []),
        field_order=["numero", "descripcion", "responsable"],
    )

    # 5) Problemas / riesgos / acciones (encabezado filas 0-1 -> datos desde fila 2)
    fill_dynamic_table(
        tabla_riesgos,
        first_data_row_index=2,
        items=data.get("problemas_riesgos_acciones", []),
        field_order=["tipo", "descripcion", "responsable", "fecha_compromiso"],
    )

    doc.save(output_path)
    return output_path
