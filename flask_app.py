import io
from flask import Flask, request, jsonify, g
from flask_cors import CORS
from flask_httpauth import HTTPTokenAuth
from process_file_hybris_knowledge_vault import extract_pdf_with_inline_images, extract_docx_with_inline_images
app = Flask(__name__)

auth = HTTPTokenAuth(scheme="Bearer")
CORS(app)

API_KEY = ""

@auth.verify_token
def verify_token(token):
    return token == API_KEY


@app.route('/')
def hello_world():
    return 'Hello from Flask!'


@app.route("/upload", methods=["POST"])
@auth.login_required
def upload_pdf():
    g.images = []
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400

        file = request.files["file"]
        if file.filename == "":
            return jsonify({"error": "Empty filename"}), 400

        filename = file.filename.lower()
        file_bytes = io.BytesIO(file.read())

        if filename.endswith(".pdf"):
            print("Procesando archivo PDF...")
            text_result = extract_pdf_with_inline_images(file_bytes, filename)

        elif filename.endswith(".docx"):
            print("Procesando archivo DOCX...")
            text_result = extract_docx_with_inline_images(file_bytes, filename)

        else:
            return jsonify({"error": "Unsupported file type"}), 400

        return jsonify({
            "text": text_result,
            "images": g.images
        })

    except Exception as e:
        # Captura cualquier error inesperado y devuelve el mensaje
        error_message = f"⚠️ Error al procesar el archivo: {str(e)}"
        print(error_message)
        return jsonify({"error": error_message}), 500
