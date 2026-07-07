"""
app.py
------
Aplicación web para:
  1) Seleccionar el archivo BASE (plantilla de Acta, .docx, formato original).
  2) Seleccionar el archivo FUENTE (transcripción/minuta/notas de donde
     se extrae la información).
  3) Generar y descargar el Acta ya completada, con el diseño original
     intacto.

Ejecutar:
    export GEMINI_API_KEY="AQ.Ab..."
    python app.py
    -> abrir http://localhost:5000
"""

import os
import uuid
import json
from flask import (
    Flask, request, render_template, send_file, redirect,
    url_for, flash
)
from werkzeug.utils import secure_filename

from extractor import extract_from_source
from filler import fill_acta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")
NOTAS_PATH = os.path.join(BASE_DIR, "notas.xlsx")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

ALLOWED_BASE_EXT = {".docx"}
ALLOWED_SOURCE_EXT = {".docx", ".txt", ".md"}

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET", "dev-secret-cambia-esto")


def _save_upload(file_storage, allowed_ext):
    filename = secure_filename(file_storage.filename)
    ext = os.path.splitext(filename)[1].lower()
    if ext not in allowed_ext:
        raise ValueError(f"Extensión no permitida: {ext}")
    unique_name = f"{uuid.uuid4().hex}_{filename}"
    path = os.path.join(UPLOAD_DIR, unique_name)
    file_storage.save(path)
    return path


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/generar", methods=["POST"])
def generar():
    base_file = request.files.get("base_file")
    source_file = request.files.get("source_file")
    api_key = os.environ.get("GEMINI_API_KEY")

    if not base_file or base_file.filename == "":
        flash("Selecciona el archivo BASE (.docx).")
        return redirect(url_for("index"))
    if not source_file or source_file.filename == "":
        flash("Selecciona el archivo FUENTE.")
        return redirect(url_for("index"))
    if not api_key:
        flash("Falta la API key de Gemini (GEMINI_API_KEY).")
        return redirect(url_for("index"))

    try:
        base_path = _save_upload(base_file, ALLOWED_BASE_EXT)
        source_path = _save_upload(source_file, ALLOWED_SOURCE_EXT)
    except ValueError as e:
        flash(str(e))
        return redirect(url_for("index"))

    try:
        data = extract_from_source(source_path, notas_path=NOTAS_PATH, api_key=api_key)
    except Exception as e:
        flash(f"Error extrayendo información de la fuente: {e}")
        return redirect(url_for("index"))

    from extractor import load_participant_directory, _find_in_directory
    
    # 1. Cruzar los participantes extraídos del texto con el Excel
    directory = load_participant_directory(NOTAS_PATH)
    if "participantes" in data and data["participantes"]:
        for p in data["participantes"]:
            nom = p.get("nombre", "")
            if nom:
                match = _find_in_directory("", nom, directory)
                if match:
                    p["nombre"] = match["nombre"]
                    # Siempre priorizar el Rol y Organización del Excel oficial
                    p["rol"] = match["rol"]
                    p["organizacion"] = match["organizacion"]

    # Si el usuario ingresó un nombre en "Elaborado por", se usa directamente
    elaborado_por = request.form.get("elaborado_por", "").strip()
    if elaborado_por:
        data["elaborado_por"] = elaborado_por

    output_name = f"Acta_completada_{uuid.uuid4().hex[:8]}.docx"
    output_path = os.path.join(OUTPUT_DIR, output_name)

    try:
        fill_acta(base_path, data, output_path)
    except Exception as e:
        flash(f"Error rellenando la plantilla: {e}")
        return redirect(url_for("index"))

    # Guarda también el JSON extraído junto al docx, útil para depurar/ajustar
    with open(output_path + ".json", "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    from datetime import datetime
    date_str = datetime.now().strftime("%d%m%y")
    source_file = request.files.get("source_file")
    original_name = "Reunion"
    if source_file and source_file.filename:
        original_name = os.path.splitext(secure_filename(source_file.filename))[0]
        
    final_name = f"HENKA_Acta_{original_name}_{date_str}.docx"

    return send_file(
        output_path,
        as_attachment=True,
        download_name=final_name,
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
