"""
cli.py
------
Uso por línea de comandos, sin interfaz web.

    export GEMINI_API_KEY="AQ.Ab..."
    python cli.py --base plantilla_acta.docx --source transcripcion.docx --output Acta_final.docx
"""

import argparse
from extractor import extract_from_source
from filler import fill_acta


def main():
    parser = argparse.ArgumentParser(description="Genera un Acta a partir de un archivo base y un archivo fuente.")
    parser.add_argument("--base", required=True, help="Archivo base (.docx) cuyo formato se conserva.")
    parser.add_argument("--source", required=True, help="Archivo fuente (.docx/.txt/.md) de donde se extrae la info.")
    parser.add_argument("--output", required=True, help="Ruta del .docx de salida.")
    parser.add_argument("--api-key", default=None, help="API key de Gemini (o usa GEMINI_API_KEY).")
    args = parser.parse_args()

    print("Extrayendo información de la fuente con Gemini...")
    data = extract_from_source(args.source, api_key=args.api_key)

    print("Rellenando la plantilla base...")
    fill_acta(args.base, data, args.output)

    print(f"Listo -> {args.output}")


if __name__ == "__main__":
    main()
