"""Giao diện cục bộ để tạo khung phân công TTNT từ tệp Excel."""

import argparse
import base64
from dataclasses import replace
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
import json
import math
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from urllib.parse import parse_qs, urlsplit
import webbrowser
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

from openpyxl.utils.exceptions import InvalidFileException

from nhap_bang_tuan import WeeklySheet, read_input, weekly_template, weekly_workbook
from nhap_pdf import read_school_pdf
from phan_cong_ttnt import GROUPS, integer, make_report, plan_assignments, read_rulebase, summarize_plan
from trich_xuat_openai import FILE_TYPES, check_loads, extract_schedule


ROOT = Path(__file__).resolve().parent
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_UPLOAD = 12 * 1024 * 1024
UPLOAD_ROUTES = {"/api/phan-cong", "/api/kiem-tra-tep", "/api/trich-xuat", "/api/doc-pdf"}
ASSETS = {
    "/": ("gui/index.html", "text/html; charset=utf-8"),
    "/style.css": ("gui/style.css", "text/css; charset=utf-8"),
    "/app.js": ("gui/app.js", "text/javascript; charset=utf-8"),
}


def target_shares(query):
    mode = query.get("mode", [""])
    if mode == ["auto"]:
        return None
    if mode != ["custom"]:
        raise ValueError("Chọn một chế độ phân công hợp lệ.")

    weights = {}
    for code, label in GROUPS.items():
        try:
            [raw] = query.get(code, [])
            value = float(raw)
            if not math.isfinite(value) or not 0 <= value <= 100:
                raise ValueError
        except ValueError as error:
            raise ValueError(f"Tỷ lệ của nhóm {label} phải nằm trong khoảng từ 0 đến 100.") from error
        weights[code] = value
    total = sum(weights.values())
    if total == 0:
        raise ValueError("Ít nhất một nhóm cần có tỷ lệ lớn hơn 0.")
    return {code: weight / total for code, weight in weights.items()}


def import_data(data, periods):
    source = BytesIO(data)
    with ZipFile(source) as archive:
        if sum(item.file_size for item in archive.infolist()) > 80 * 1024 * 1024:
            raise ValueError("Nội dung giải nén của tệp Excel quá lớn.")
    source.seek(0)
    return read_input(source, periods)


def inspect_input(data):
    periods = read_rulebase()
    imported = import_data(data, periods)
    count = sum(len(names) for names in imported.classrooms.values())
    if not isinstance(imported, WeeklySheet):
        groups = []
        for code, name in GROUPS.items():
            teachers = [key for key, teacher in imported.teachers.items() if teacher.group == code]
            groups.append({"code": code, "name": name, "teachers": len(teachers),
                           "periods": sum(imported.existing[key] for key in teachers)})
        return {"kind": "template", "class_count": count, "teaching_unit": "year", "staff_groups": groups}
    staff = []
    for code, row in imported.teaching_totals().items():
        missing = row["teachers"] - row["complete"]
        staff.append({"code": code, "name": GROUPS[code], "teachers": row["teachers"],
                      "periods": float(row["periods"]) if row["complete"] or row["periods"] else None,
                      "partial_load": bool(missing)})
    return {"kind": "weekly", "sheet": imported.name, "class_count": count, "teaching_unit": "week",
            "recognized_teachers": len(imported.teachers),
            "unknown_teachers": imported.unknown_teachers, "has_teacher": imported.has_teacher_column,
            "staff_groups": staff, "incomplete_teachers": sum(not teacher.complete for teacher in imported.teachers),
            "multi_group_teachers": sum(len(teacher.group_shares) > 1 for teacher in imported.teachers),
            "unnamed_rows": imported.unnamed_rows}


def prepare_extraction(rows, warnings):
    workbook = None
    if rows:
        data_rows = [
            (row["teacher"], row["subject"] or "Môn/hoạt động chưa rõ", ", ".join(row["classes"]),
             row["class_count"], row["per_class_week"], row["periods_week"], row["source"])
            for row in rows
        ]
        workbook = base64.b64encode(weekly_workbook(data_rows, normalized_data=True)).decode("ascii")
    return {"rows": rows, "warnings": warnings, "workbook": workbook}


def extract_input(data, extension, key, *, timeout=240):
    return prepare_extraction(*extract_schedule(data, extension, key, timeout=timeout))


def approved_alternatives(imported, periods, query):
    extra = {}
    for choice in query.get("confirm", []):
        code, _, group = choice.partition(":")
        if code not in periods or group not in periods[code].alternatives:
            raise ValueError("Có lựa chọn dạy thay ngoài rulebase.")
        if imported.confirmed.get((code, group)) is False:
            raise ValueError(f"Tệp đầu vào đã loại nhóm {GROUPS[group]} ở tiết {code}.")
        extra[code, group] = True
    return extra


def weekly_school(imported, query, extra):
    method = query.get("quota_mode")
    if method == ["suggested"]:
        return imported.suggested_parameters(extra)
    if method == ["weekly"]:
        return imported.to_school(weeks=query.get("weeks", [None])[0], weekly_limit=query.get("weekly_limit", [None])[0], confirmations=extra), None
    if method == ["group"]:
        quotas = {code: integer(query.get(f"quota_{code}", [None])[0], "Quỹ TTNT", name) for code, name in GROUPS.items()}
        return imported.to_school(quotas=quotas, confirmations=extra), None
    raise ValueError("Chọn cách xác định quỹ tiết TTNT cho bảng theo tuần.")


def create_plan(data, shares, query=None):
    periods = read_rulebase()
    imported = import_data(data, periods)
    query = dict(query or {})
    extra = approved_alternatives(imported, periods, query)
    if isinstance(imported, WeeklySheet):
        query.setdefault("quota_mode", ["suggested"])
        school, workload_shares = weekly_school(imported, query, extra)
    else:
        school, workload_shares = replace(imported, confirmed={**imported.confirmed, **extra}), None
    flex = query.get("flex", ["yes"]) == ["yes"]
    records, quotas, _ = plan_assignments(school, periods, shares if shares is not None else workload_shares,
                                         propose_alternatives=flex, prioritize_ratio=shares is not None)
    estimated = isinstance(imported, WeeklySheet) and query.get("quota_mode") == ["suggested"]
    hard_quotas = None if estimated else quotas
    report = summarize_plan(records, periods, school.confirmed, shares, hard_quotas)
    if shares is None:
        report["advice"].insert(0, "Tự cân bằng ưu tiên nhóm chuyên môn theo từng tiết, sau đó mới xét tải dạy.")
    if estimated:
        message = ("Đề xuất theo tải đã đọc. Trường cần chốt quỹ tiết trước khi triển khai."
                   if imported.teachers else "Đề xuất theo nội dung bài. Trường cần xác nhận đội ngũ và quỹ tiết theo nhóm.")
        report["advice"].insert(0, message)
    encoded = None
    if report["assigned"] == report["total"]:
        with TemporaryDirectory() as directory:
            output = Path(directory) / "phan_cong_ttnt.xlsx"
            make_report(output, records, periods, report)
            encoded = base64.b64encode(output.read_bytes()).decode("ascii")

    return {
        "classes": report["classes"], "total": report["total"], "assigned": report["assigned"],
        "overview": [{key: row[key] for key in ("grade", "title", "group", "note")} for row in report["rows"]],
        "advice": report["advice"], "pending": report["pending"],
        "shared_capacity": school.shared_limits is not None,
        "groups": [
            {"code": code, "name": name, "periods": group["periods"], "pending": group["pending"],
             "alternative_periods": group["alternative_periods"],
             "quota": hard_quotas[code] if hard_quotas is not None else None,
             "actual": 100 * group["actual"] if group["actual"] is not None else None,
             "target": 100 * group["target"] if group["target"] is not None else None}
            for code, name in GROUPS.items()
            for group in (report["groups"][code],)
        ],
        "workbook": encoded,
    }


def get_asset(route):
    if route == "/mau_phan_cong.xlsx":
        return weekly_template(), EXCEL_MIME, "mau_phan_cong_tuan.xlsx"
    if route not in ASSETS:
        raise FileNotFoundError(route)
    filename, mime = ASSETS[route]
    return (ROOT / filename).read_bytes(), mime, None


def handle_upload(route, query, data, headers, *, timeout=240):
    if route not in UPLOAD_ROUTES:
        return {"error": "Không tìm thấy chức năng này."}, HTTPStatus.NOT_FOUND
    extraction = route == "/api/trich-xuat"
    pdf = route == "/api/doc-pdf"
    accepted = FILE_TYPES.values() if extraction else ("application/pdf",) if pdf else (EXCEL_MIME,)
    mime = headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
    if mime not in (*accepted, "application/octet-stream"):
        message = ("Hãy chọn PDF, Excel, Word, tệp văn bản hoặc ảnh được hỗ trợ." if extraction
                   else "Hãy chọn một tệp PDF." if pdf else "Hãy chọn một tệp Excel .xlsx.")
        return {"error": message}, HTTPStatus.UNSUPPORTED_MEDIA_TYPE
    if not data:
        return {"error": "Tệp tải lên trống."}, HTTPStatus.BAD_REQUEST
    try:
        if route == "/api/kiem-tra-tep":
            answer = inspect_input(data)
        elif pdf:
            parsed = read_school_pdf(data)
            answer = None
            if parsed is not None:
                rows, warnings = parsed
                answer = prepare_extraction(rows, warnings + check_loads(rows))
        elif extraction:
            extension = query.get("dinh_dang", [""])[0]
            key = headers.get("X-OpenAI-Key")
            answer = extract_input(data, extension, key, timeout=timeout)
        else:
            answer = create_plan(data, target_shares(query), query)
    except (BadZipFile, InvalidFileException, KeyError, ParseError):
        message = ("Không đọc được tệp tài liệu đã chọn." if extraction or pdf
                   else "Không đọc được tệp Excel. Hãy dùng tệp .xlsx theo mẫu hoặc chọn trích xuất bằng OpenAI.")
        return {"error": message}, HTTPStatus.BAD_REQUEST
    except ValueError as error:
        return {"error": str(error)}, HTTPStatus.BAD_REQUEST
    except (OSError, RuntimeError, ImportError) as error:
        return {"error": str(error)}, HTTPStatus.SERVICE_UNAVAILABLE
    return answer, HTTPStatus.OK


class TTNTHandler(BaseHTTPRequestHandler):
    def is_local(self):
        host = self.headers.get("Host")
        port = self.server.server_port
        return host in (f"127.0.0.1:{port}", f"localhost:{port}")

    def respond(self, payload, mime, status=HTTPStatus.OK, filename=None):
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(payload)

    def respond_json(self, payload, status=HTTPStatus.OK):
        self.respond(json.dumps(payload, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8", status)

    def do_GET(self):
        if not self.is_local():
            self.send_error(HTTPStatus.FORBIDDEN)
            return
        try:
            asset, mime, filename = get_asset(urlsplit(self.path).path)
        except FileNotFoundError:
            self.send_error(HTTPStatus.NOT_FOUND)
        except ImportError:
            self.respond_json({"error": "Cần cài thư viện trong requirements.txt."}, HTTPStatus.SERVICE_UNAVAILABLE)
        else:
            self.respond(asset, mime, filename=filename)

    def do_POST(self):
        host = self.headers.get("Host")
        if not self.is_local() or self.headers.get("Origin") not in (None, f"http://{host}"):
            self.send_error(HTTPStatus.FORBIDDEN)
            return
        url = urlsplit(self.path)
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if length <= 0:
            self.respond_json({"error": "Tệp tải lên trống."}, HTTPStatus.BAD_REQUEST)
            return
        if length > MAX_UPLOAD:
            self.respond_json({"error": "Tệp vượt giới hạn tải lên 12 MB."}, HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
            return
        data = self.rfile.read(length)
        query = parse_qs(url.query, keep_blank_values=True)
        answer, status = handle_upload(url.path, query, data, self.headers)
        self.respond_json(answer, status)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    parser = argparse.ArgumentParser(description="Mở giao diện phân công TTNT trên máy này.")
    parser.add_argument("--port", type=int, default=0, help="Cổng localhost (mặc định chọn cổng trống).")
    parser.add_argument("--no-browser", action="store_true", help="Chỉ in địa chỉ, để tự mở trình duyệt.")
    args = parser.parse_args()
    with ThreadingHTTPServer(("127.0.0.1", args.port), TTNTHandler) as server:
        url = f"http://127.0.0.1:{server.server_port}"
        print(f"Mở giao diện tại {url}. Nhấn Ctrl+C để dừng.", flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
