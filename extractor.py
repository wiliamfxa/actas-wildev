"""
extractor.py
------------
Lee el archivo FUENTE (puede ser una transcripción de reunión, minuta
suelta, correo, notas, etc. en .docx, .txt o .md) y usa la API de Gemini
para extraer los datos estructurados que necesita el Acta.

Requiere una API key de Gemini:
    export GEMINI_API_KEY="AQ.Ab..."
o pasarla por parámetro / por la interfaz web.
"""

import json
import os
import re
import subprocess
import tempfile
import unicodedata

from google import genai
from google.genai import types

MODEL = "gemini-2.5-flash"

SYSTEM_PROMPT = """Eres un asistente experto en redactar actas de reunión corporativas.
Se te entregará el texto crudo de una fuente (puede ser una transcripción
de una llamada de Teams/Zoom con marcas de tiempo y hablantes, notas,
correos, o una minuta ya escrita).

Tu tarea es EXTRAER y SINTETIZAR la información en el siguiente esquema
JSON exacto. No inventes datos que no estén respaldados por el texto:
si un campo no se puede determinar, usa cadena vacía "" o lista vacía [].
Para "objetivo", "temas_tratados" y "problemas_riesgos_acciones" SÍ debes
sintetizar/resumir en tus propias palabras (no copiar literalmente
fragmentos largos), de forma profesional y concisa, como quedaría en un
acta formal.

Responde ÚNICAMENTE con un objeto JSON válido, sin texto adicional, sin
markdown, sin ```json, con esta forma exacta:

{
  "objetivo": "string: objetivo de la reunión, 1-2 frases",
  "lugar": "string: lugar/modalidad, ej. 'Teams (Remoto)'",
  "fecha_hora_duracion": "string: fecha, hora y duración de la reunión",
  "elaborado_por": "string: quién elabora el acta (si no es explícito, deja vacío)",
  "participantes": [
    {"nombre": "string", "rol": "string (vacío si no se sabe)", "organizacion": "string (vacío si no se sabe)"}
  ],
  "agenda": [
    {"numero": "1", "tema": "string"}
  ],
  "temas_tratados": [
    {"numero": "1", "descripcion": "string: resumen del tema/decisión", "responsable": "string"}
  ],
  "problemas_riesgos_acciones": [
    {"tipo": "Problema | Riesgo | Acción", "descripcion": "string", "responsable": "string", "fecha_compromiso": "string ('por definir' si no se menciona o no se indica una fecha específica)"}
  ]
}
"""


def _docx_to_text(path: str) -> str:
    """Convierte un .docx a texto plano usando python-docx."""
    from docx import Document
    doc = Document(path)
    text_runs = []
    for p in doc.paragraphs:
        if p.text:
            text_runs.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text:
                        text_runs.append(p.text)
    return "\n".join(text_runs)


def load_source_text(source_path: str) -> str:
    ext = os.path.splitext(source_path)[1].lower()
    if ext == ".docx":
        return _docx_to_text(source_path)
    elif ext in (".txt", ".md"):
        with open(source_path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    else:
        raise ValueError(f"Formato de archivo fuente no soportado: {ext}")


def _extract_json(raw: str) -> dict:
    """Limpia la respuesta del modelo por si viene con ```json ... ``` u otro texto."""
    raw = raw.strip()
    raw = re.sub(r"^```(json)?", "", raw).strip()
    raw = re.sub(r"```$", "", raw).strip()
    data = json.loads(raw)
    
    # En caso de que falte la fecha o no sea específica, colocar "por definir"
    if isinstance(data, dict) and "problemas_riesgos_acciones" in data:
        for item in data["problemas_riesgos_acciones"]:
            fecha = item.get("fecha_compromiso", "").strip()
            if not fecha or fecha.lower() in ("", "vacío", "vacío.", "vacía", "none", "null", "undefined"):
                item["fecha_compromiso"] = "por definir"
                
    return data


# ---------------------------------------------------------------------------
# Directorio de participantes (notas.md) + Visión por imagen
# ---------------------------------------------------------------------------

def load_participant_directory(notas_path: str) -> list:
    """
    Carga el directorio de participantes desde notas.xlsx.
    Columnas esperadas: Rol, Frente, Modulo, Integrante, Empresa
    """
    participants = []
    if not notas_path or not os.path.exists(notas_path):
        return participants
    try:
        import openpyxl
        wb = openpyxl.load_workbook(notas_path, data_only=True)
        sheet = wb.active
        for idx, row in enumerate(sheet.iter_rows(values_only=True)):
            if idx == 0 or not row[3]:
                continue
            participants.append({
                "nombre": str(row[3]).strip(),
                "rol": str(row[0]).strip() if row[0] else "",
                "organizacion": str(row[4]).strip() if len(row) > 4 and row[4] else ""
            })
    except Exception as e:
        print(f"Error cargando excel: {e}")
    return participants


def _normalize_name(name: str) -> str:
    """Normaliza un nombre quitando tildes y pasando a minúsculas."""
    nfkd = unicodedata.normalize('NFD', name)
    without_accents = ''.join(c for c in nfkd if unicodedata.category(c) != 'Mn')
    return without_accents.lower().strip()


def _get_initials(name: str) -> list:
    """Genera las posibles combinaciones de iniciales (2 letras) para un nombre."""
    words = _normalize_name(name).split()
    if not words: return []
    first = words[0][0]
    initials = []
    for w in words[1:]:
        if w: initials.append(f"{first}{w[0]}")
    return initials

def _find_in_directory(detected_initials: str, detected_name: str, directory: list) -> dict | None:
    """Busca usando iniciales y nombre parcial visible."""
    detected_norm = _normalize_name(detected_name.replace(".", "").replace("...", ""))
    detected_words = set(detected_norm.split())
    det_ini = detected_initials.lower().strip()

    for p in directory:
        dir_norm = _normalize_name(p["nombre"])
        
        # 1. Validar por iniciales si el modelo extrajo 2 letras
        if len(det_ini) == 2:
            possible_initials = _get_initials(p["nombre"])
            if det_ini not in possible_initials:
                continue  # Descartado porque no coinciden las iniciales de la imagen
                
        # 2. Validar coincidencia de nombre visible (truncado en Teams)
        if detected_norm in dir_norm or dir_norm.startswith(detected_norm):
            return p
            
        # 3. Coincidencia por palabra (ej. "ana tera" -> "ana", "tera")
        dir_words = set(dir_norm.split())
        common = detected_words & dir_words
        # Si comparten al menos una palabra de más de 2 letras
        if any(len(w) > 2 for w in common):
            return p

    return None


def extract_participants_from_image(image_path: str, notas_path: str, api_key: str = None) -> list:
    """
    Usa Gemini Vision para leer los nombres de una captura de pantalla de
    videollamada (Teams/Zoom) o foto de sala. Luego cruza los nombres con
    el directorio de notas.md para obtener rol y organización.
    Devuelve una lista de dicts {nombre, rol, organizacion}.
    """
    import time
    api_key = api_key or os.environ.get("GEMINI_API_KEY")

    with open(image_path, "rb") as f:
        image_bytes = f.read()

    ext = os.path.splitext(image_path)[1].lower()
    mime_map = {".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                ".png": "image/png", ".webp": "image/webp", ".gif": "image/gif"}
    mime_type = mime_map.get(ext, "image/jpeg")

    vision_prompt = (
        "Analiza esta imagen de una videollamada de Teams/Zoom o foto de participantes.\n"
        "Extrae TODOS los participantes visibles. Para cada uno, extrae las letras grandes del círculo (iniciales) y el nombre visible debajo.\n"
        "Responde ÚNICAMENTE con un JSON válido con esta forma exacta (sin markdown):\n"
        '{"participantes": [{"iniciales": "AO", "nombre_visible": "Ana Tera..."}, {"iniciales": "IG", "nombre_visible": "Isabel Ro..."}]}\n'
        "Si no hay nombres, responde: {\"participantes\": []}"
    )

    client = genai.Client(api_key=api_key)
    response = None
    last_error = None

    for model_name in [MODEL, "gemini-1.5-flash"]:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=[
                        types.Part.from_bytes(data=image_bytes, mime_type=mime_type),
                        vision_prompt
                    ],
                )
                break
            except Exception as e:
                last_error = e
                if "503" in str(e) or "UNAVAILABLE" in str(e):
                    time.sleep(2)
                    continue
                raise e
        if response:
            break

    if not response:
        raise last_error or RuntimeError("No se pudo procesar la imagen con Gemini Vision.")

    raw = response.text.strip()
    raw = re.sub(r"^```(json)?", "", raw).strip()
    raw = re.sub(r"```$", "", raw).strip()

    try:
        detected_items = json.loads(raw).get("participantes", [])
    except Exception:
        detected_items = []

    directory = load_participant_directory(notas_path)
    participants = []
    for item in detected_items:
        ini = item.get("iniciales", "")
        nom = item.get("nombre_visible", "")
        if not nom: continue
        
        match = _find_in_directory(ini, nom, directory)
        if match:
            participants.append({
                "nombre": match["nombre"],
                "rol": match["rol"],
                "organizacion": match["organizacion"]
            })
        else:
            participants.append({"nombre": nom.replace("...", ""), "rol": "", "organizacion": ""})

    return participants


def extract_from_source(source_path: str, notas_path: str = None, api_key: str = None) -> dict:
    """
    Extrae el JSON estructurado del archivo fuente usando Gemini.
    Si el texto fuente es muy largo (transcripciones de reuniones de
    1h+ pueden superar tokens razonables), se trunca de forma segura
    dejando inicio y final, que suele concentrar objetivos/cierre/acuerdos.
    """
    api_key = api_key or os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError(
            "No se encontró GEMINI_API_KEY. Define la variable de entorno "
            "o pásala como parámetro / en el formulario web."
        )

    text = load_source_text(source_path)

    # Límite de seguridad ~ 60k caracteres (deja margen amplio de contexto)
    MAX_CHARS = 60000
    if len(text) > MAX_CHARS:
        head = text[: int(MAX_CHARS * 0.7)]
        tail = text[-int(MAX_CHARS * 0.3):]
        text = head + "\n\n[...contenido intermedio omitido por longitud...]\n\n" + tail

    # Inyectar nombres conocidos para mejorar la extracción
    known_names_instruction = ""
    if notas_path:
        directory = load_participant_directory(notas_path)
        if directory:
            names = [p["nombre"] for p in directory]
            known_names_instruction = (
                "\n\nIMPORTANTE: Revisa atentamente la transcripción para buscar a "
                "las siguientes personas. Si alguna de ellas habla o es mencionada en "
                "la reunión, ASEGÚRATE de incluirla en la lista de 'participantes':\n"
                + ", ".join(names)
            )

    final_content = f"Texto fuente:\n\n{text}{known_names_instruction}"

    client = genai.Client(api_key=api_key)

    import time
    response = None
    last_error = None
    
    # Intentamos con varios modelos por si hay límite de cuota (429) o no existe (404)
    models_to_try = [MODEL, "gemini-2.0-flash", "gemini-2.0-flash-lite", "gemini-3.5-flash"]
    
    for model_name in models_to_try:
        for attempt in range(3):  # 3 intentos por modelo
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=final_content,
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        response_mime_type="application/json",
                    ),
                )
                break
            except Exception as e:
                last_error = e
                # Si es un error de alta demanda, esperamos 2 segundos y reintentamos
                if "503" in str(e) or "UNAVAILABLE" in str(e) or "exhausted" in str(e).lower():
                    time.sleep(2)
                    continue
                raise e
        if response:
            break

    if not response:
        raise last_error or RuntimeError("No se pudo obtener respuesta del servidor de Gemini después de varios intentos.")

    raw_text = response.text
    return _extract_json(raw_text)


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        print("Uso: python extractor.py <archivo_fuente> [salida.json]")
        sys.exit(1)
    data = extract_from_source(sys.argv[1])
    out = sys.argv[2] if len(sys.argv) > 2 else "extraido.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"Guardado en {out}")
