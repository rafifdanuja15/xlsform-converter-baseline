import os
import io
import uuid
import logging
import time
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template
from flask_cors import CORS
from werkzeug.utils import secure_filename
from dotenv import load_dotenv

load_dotenv()

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

app = Flask(
    __name__,
    template_folder="../frontend/templates",
    static_folder="../frontend/static",
)
CORS(app)

UPLOAD_FOLDER = Path("./tmp_uploads")
UPLOAD_FOLDER.mkdir(exist_ok=True)

ALLOWED_EXTENSIONS = {"pdf", "doc", "docx"}
MAX_FILE_SIZE = 10 * 1024 * 1024  # 10MB


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/health")
def health():
    return jsonify({"status": "ok", "version": "2.0.0"})


@app.route("/api/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "Tidak ada file di request"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "Tidak ada file yang dipilih"}), 400

    if not allowed_file(file.filename):
        return jsonify({"error": "Format tidak didukung. Gunakan PDF, DOC, atau DOCX."}), 400

    file.seek(0, os.SEEK_END)
    file_size = file.tell()
    file.seek(0)
    if file_size > MAX_FILE_SIZE:
        return jsonify({"error": "File terlalu besar. Maksimal 10MB."}), 400

    filename  = secure_filename(file.filename)
    uid       = str(uuid.uuid4())[:8]
    save_path = UPLOAD_FOLDER / f"{uid}_{filename}"

    try:
        file.save(str(save_path))
        logger.info(f"File disimpan: {save_path} ({file_size:,} bytes)")
        t0 = time.time()

        ext = filename.rsplit(".", 1)[1].lower()

        if ext in ("doc", "docx"):
            # ── Pipeline baru: DOCX → parse → deterministik + LLM minimal ──
            logger.info("Mode: Deka Research DOCX parser")
            try:
                from .docx_parser import parse_questionnaire
                from .json_to_xlsform import convert_json_to_xlsform

                questions = parse_questionnaire(str(save_path))
                parsed = {
                    "_meta": {"source": filename},
                    "questions": questions
                }
                logger.info(f"Parse selesai: {len(questions)} baris")

                xlsx_bytes = convert_json_to_xlsform(parsed)
                llm_skipped = False  # placeholder; tidak dipakai di response saat ini

            except ValueError as e:
                # Bukan format Deka Research → fallback ke LLM pipeline lama
                logger.warning(f"Bukan format Deka: {e} — fallback ke LLM pipeline")
                xlsx_bytes = _llm_pipeline(str(save_path))
                llm_skipped = False

        elif ext == "pdf":
            # PDF tetap pakai LLM pipeline
            logger.info("Mode: LLM pipeline (PDF)")
            xlsx_bytes = _llm_pipeline(str(save_path))

        else:
            return jsonify({"error": "Format tidak didukung"}), 400

        elapsed = time.time() - t0
        logger.info(f"Selesai dalam {elapsed:.1f}s | output {len(xlsx_bytes):,} bytes")

        output_name = filename.rsplit(".", 1)[0] + "_xlsform.xlsx"
        return send_file(
            io.BytesIO(xlsx_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=output_name,
        )

    except ValueError as e:
        logger.error(f"Validation error: {e}")
        return jsonify({"error": str(e)}), 422
    except Exception as e:
        logger.error(f"Konversi gagal: {e}", exc_info=True)
        return jsonify({"error": f"Konversi gagal: {str(e)[:300]}"}), 500
    finally:
        if save_path.exists():
            save_path.unlink()


def _llm_pipeline(file_path: str) -> bytes:
    """Fallback pipeline lama via LLM untuk PDF atau format non-Deka."""
    from .file_parser import parse_uploaded_file
    from .llm_client import call_llm_for_xlsform
    from .xlsform_builder import build_xlsform_from_json

    text = parse_uploaded_file(file_path)
    if not text or len(text.strip()) < 50:
        raise ValueError("Tidak dapat membaca konten file.")

    xlsform_data = call_llm_for_xlsform(text)
    return build_xlsform_from_json(xlsform_data)


if __name__ == "__main__":
    port  = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_ENV", "production") == "development"
    app.run(host="0.0.0.0", port=port, debug=debug)
