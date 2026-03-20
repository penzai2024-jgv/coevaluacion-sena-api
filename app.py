from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from copy import copy
import io
import os
from datetime import datetime

app = Flask(__name__)
CORS(app)

TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "lista_de_chequeo_web_2026.xlsx")

CRITERIOS_MAX = [5, 5, 5, 15, 20, 20, 20, 10]

@app.route("/", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "Coevaluacion SENA API"})

@app.route("/generar-excel", methods=["POST"])
def generar_excel():
    try:
        data = request.get_json(force=True)

        nom_eval = data.get("nomEvaluador", "")
        doc_eval = data.get("docEvaluador", "")
        nom_evad = data.get("nomEvaluado", "")
        doc_evad = data.get("docEvaluado", "")
        instructor = data.get("instructor", "Juan Viveros")
        ficha = data.get("ficha", "3140092")
        scores = data.get("scores", [0] * 8)
        observaciones = data.get("observaciones", [""]*8)
        obs_general = data.get("obsGeneral", "")

        total_max = sum(CRITERIOS_MAX)
        total_log = sum(scores)
        pct = (total_log / total_max * 100) if total_max > 0 else 0
        cumple = pct >= 90

        # Cargar el template ORIGINAL — preserva TODOS los estilos, logo, merges, bordes
        wb = load_workbook(TEMPLATE_PATH)
        ws = wb["Web"]

        # ── Fecha ──────────────────────────────────────────
        now = datetime.now()
        ws["C9"] = now.strftime("%d/%m/%Y  %H:%M:%S")
        ws["C9"].number_format = "@"  # texto

        # ── Coevaluador ────────────────────────────────────
        ws["F9"] = nom_eval
        ws["H9"] = doc_eval

        # ── Evaluado ───────────────────────────────────────
        ws["C11"] = nom_evad
        ws["F11"] = doc_evad

        # ── Instructor ─────────────────────────────────────
        ws["C14"] = instructor

        # ── Puntajes logrados (columna E, filas 22–29) ─────
        for i, score in enumerate(scores[:8]):
            ws[f"E{22 + i}"] = float(score)
            ws[f"F{22 + i}"] = observaciones[i] if i < len(observaciones) else ""

        # ── Juicio evaluativo ──────────────────────────────
        ws["D35"] = "X" if cumple  else ""
        ws["D36"] = ""  if cumple  else "X"

        # ── Observación general ────────────────────────────
        if obs_general:
            # Escribir debajo del juicio de valor
            ws["C33"] = obs_general

        # ── Firmas ─────────────────────────────────────────
        ws["C38"] = instructor
        ws["F38"] = nom_eval

        # ── Guardar en memoria y devolver ──────────────────
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        fecha_str = now.strftime("%Y-%m-%d")
        nombre_archivo = f"Lista_Chequeo_{nom_evad.replace(' ','_')}_{fecha_str}.xlsx"

        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=nombre_archivo
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
