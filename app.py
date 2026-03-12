import os
import tempfile
from flask import Flask, request, jsonify
from sharepoint_service import SharePointService

app = Flask(__name__)

sp_service = SharePointService()


@app.route("/upload", methods=["POST"])
def upload_file():

    try:
        folder_path = request.form.get("folder_path") or request.json.get("folder_path")

        if not folder_path:
            return jsonify({"error": "folder_path is required"}), 400

        # CASE 1: multipart/form-data
        if "file" in request.files:

            file = request.files["file"]

            if file.filename == "":
                return jsonify({"error": "No selected file"}), 400

            temp_dir = tempfile.gettempdir()
            temp_path = os.path.join(temp_dir, file.filename)

            file.save(temp_path)

            result = sp_service.upload_file(temp_path, folder_path)

            os.remove(temp_path)

            return jsonify(result), 200

        # CASE 2: JSON request with local file path
        elif request.json and "file_path" in request.json:

            file_path = request.json["file_path"]

            result = sp_service.upload_file(file_path, folder_path)

            return jsonify(result), 200

        else:
            return jsonify({
                "error": "Provide either multipart file or file_path in JSON"
            }), 400

    except FileNotFoundError as e:
        return jsonify({"error": str(e)}), 404

    except Exception as e:
        return jsonify({
            "error": "Upload failed",
            "details": str(e)
        }), 500


@app.route("/health")
def health():
    return {"status": "running"}


if __name__ == "__main__":
    app.run(debug=True)