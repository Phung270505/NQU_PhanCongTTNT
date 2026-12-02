"""Cổng HTTP cho Vercel, dùng chung các hàm đọc tệp và lập bảng với bản cục bộ."""

from flask import Flask, Response, jsonify, request

from gui_ttnt import get_asset, handle_upload


app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 4_500_000


@app.after_request
def response_headers(response):
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response


@app.errorhandler(413)
def upload_too_large(_error):
    return jsonify(error="Tệp vượt giới hạn tải lên 4,5 MB của bản web."), 413


@app.get("/")
@app.get("/app.js")
@app.get("/style.css")
@app.get("/mau_phan_cong.xlsx")
def serve_interface():
    try:
        content, mime, filename = get_asset(request.path)
    except FileNotFoundError:
        return jsonify(error="Không tìm thấy tệp."), 404
    except ImportError:
        return jsonify(error="Máy chủ cần cài thư viện trong requirements.txt."), 503
    response = Response(content, content_type=mime)
    if filename:
        response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    return response


@app.post("/api/<operation>")
def upload(operation):
    origin = request.headers.get("Origin")
    if origin not in (None, request.host_url.rstrip("/"), f"https://{request.host}"):
        return jsonify(error="Hãy mở và sử dụng giao diện từ cùng địa chỉ web."), 403
    result, status = handle_upload(f"/api/{operation}", request.args.to_dict(flat=False),
                                   request.get_data(), request.headers, timeout=120)
    return jsonify(result), status
