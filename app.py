"""
app.py — Web tool nội bộ: upload hoá đơn Volvo (PDF) -> điền vào template hợp đồng DHK.
Luồng: parse (deterministic) -> validate bằng SUB TOTAL -> điền INVOICE VOLVO -> tải xlsx.

Chạy dev:   python app.py
Chạy prod:  gunicorn -w 2 -b 127.0.0.1:8000 app:app
"""
import io
import os
import shutil
import sys
import tempfile
import uuid
from pathlib import Path
from flask import (Flask, request, render_template, send_file,
                   redirect, url_for, flash, abort, jsonify)
from werkzeug.utils import secure_filename

import volvo_parser as vp
import invoice_filler as filler

IS_FROZEN = getattr(sys, "frozen", False)
BUNDLE_DIR = Path(sys._MEIPASS) if IS_FROZEN else Path(__file__).resolve().parent
BASE = Path(sys.executable).resolve().parent if IS_FROZEN else BUNDLE_DIR
DATA = BASE / "data"
TEMPLATE_DIR = DATA / "template"
DEFAULT_TEMPLATE = TEMPLATE_DIR / "template.xlsx"
IS_VERCEL = bool(os.environ.get("VERCEL"))
OUT_DIR = Path(tempfile.gettempdir()) / "volvo_outputs" if IS_VERCEL else DATA / "outputs"

if IS_VERCEL:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
else:
    for d in (TEMPLATE_DIR, OUT_DIR):
        d.mkdir(parents=True, exist_ok=True)
    bundled_tpl = BUNDLE_DIR / "data" / "template" / "template.xlsx"
    if not DEFAULT_TEMPLATE.exists() and bundled_tpl.exists():
        shutil.copy2(bundled_tpl, DEFAULT_TEMPLATE)

app = Flask(__name__, template_folder=str(BUNDLE_DIR / "templates"))
app.secret_key = os.environ.get("SECRET_KEY", "doi-secret-key-nay")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25MB/request


def template_ready():
    return DEFAULT_TEMPLATE.exists()


def _parse_and_validate(pdf_stream, filename):
    """Parse and validate a PDF stream, returning (parsed, result_dict)."""
    name = secure_filename(filename) or "file.pdf"
    if not name.lower().endswith(".pdf"):
        return None, {"name": name, "ok": False, "msg": "Không phải PDF."}
    try:
        parsed = vp.parse(pdf_stream)
    except Exception:
        return None, {
            "name": name,
            "ok": False,
            "msg": "Lỗi xử lý: PDF không đọc được (file hỏng hoặc là scan ảnh, không có lớp text).",
        }
    ok, msg, _ = vp.validate(parsed)
    meta = parsed["meta"]
    if not ok:
        return None, {
            "name": name,
            "ok": False,
            "msg": msg,
            "invoice_no": meta.get("invoice_no"),
            "lines": len(parsed["lines"]),
        }
    inv = meta.get("invoice_no") or Path(name).stem
    return parsed, {
        "name": name,
        "ok": True,
        "msg": msg,
        "invoice_no": inv,
        "lines": len(parsed["lines"]),
        "subtotal": meta.get("subtotal"),
        "freight": meta.get("freight"),
        "total": meta.get("total_incl"),
        "out_name": f"HD_{inv}.xlsx",
    }


def _resolve_template_source():
    """Return uploaded template stream if provided, otherwise DEFAULT_TEMPLATE path."""
    tpl_file = request.files.get("template")
    if tpl_file and tpl_file.filename:
        if not tpl_file.filename.lower().endswith(".xlsx"):
            raise ValueError("Template phải là file .xlsx hợp lệ.")
        return io.BytesIO(tpl_file.read())
    if not template_ready():
        raise ValueError("Chưa có template mặc định.")
    return str(DEFAULT_TEMPLATE)


@app.get("/")
def index():
    return render_template("index.html", template_ready=template_ready(), is_vercel=IS_VERCEL)


@app.post("/template")
def set_template():
    if IS_VERCEL:
        flash("Trên Vercel không hỗ trợ lưu template mặc định lâu dài (read-only). Hãy cập nhật data/template/template.xlsx trong repo hoặc chọn template kèm theo khi xử lý.", "error")
        return redirect(url_for("index"))
    f = request.files.get("template")
    if not f or not f.filename.lower().endswith(".xlsx"):
        flash("Cần file .xlsx hợp lệ.", "error")
        return redirect(url_for("index"))
    f.save(DEFAULT_TEMPLATE)
    flash("Đã lưu template mặc định.", "ok")
    return redirect(url_for("index"))


@app.post("/api/validate")
def api_validate():
    f = request.files.get("pdf")
    if not f or not f.filename:
        return jsonify({"ok": False, "msg": "Thiếu file PDF."}), 400
    _, res = _parse_and_validate(io.BytesIO(f.read()), f.filename)
    return jsonify(res)


@app.post("/api/export")
def api_export():
    f = request.files.get("pdf")
    if not f or not f.filename:
        return jsonify({"ok": False, "msg": "Thiếu file PDF."}), 400
    try:
        tpl_source = _resolve_template_source()
        parsed, res = _parse_and_validate(io.BytesIO(f.read()), f.filename)
        if not res["ok"]:
            return jsonify(res), 400
        out_buf = io.BytesIO()
        filler.fill(parsed, tpl_source, out_buf)
        out_buf.seek(0)
        return send_file(
            out_buf,
            as_attachment=True,
            download_name=res["out_name"],
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        return jsonify({"ok": False, "msg": f"Lỗi xử lý: {e}"}), 400


@app.post("/process")
def process():
    if not template_ready() and "template" not in request.files:
        flash("Chưa có template. Upload template trước.", "error")
        return redirect(url_for("index"))

    # template: ưu tiên file gửi kèm, không thì dùng mặc định
    tpl_file = request.files.get("template")
    if tpl_file and tpl_file.filename.lower().endswith(".xlsx"):
        tpl_path = OUT_DIR / f"_tpl_{uuid.uuid4().hex}.xlsx"
        tpl_file.save(tpl_path)
    else:
        tpl_path = DEFAULT_TEMPLATE

    pdfs = [f for f in request.files.getlist("pdfs") if f and f.filename]
    if not pdfs:
        flash("Chưa chọn file PDF.", "error")
        return redirect(url_for("index"))

    token = uuid.uuid4().hex
    job_dir = OUT_DIR / token
    job_dir.mkdir(parents=True, exist_ok=True)

    results = []
    for f in pdfs:
        name = secure_filename(f.filename)
        if not name.lower().endswith(".pdf"):
            results.append({"name": name, "ok": False, "msg": "Không phải PDF."})
            continue
        pdf_path = job_dir / name
        f.save(pdf_path)
        try:
            try:
                parsed = vp.parse(str(pdf_path))
            except Exception:
                raise ValueError("PDF không đọc được (file hỏng hoặc là scan ảnh, không có lớp text).")
            ok, msg, calc = vp.validate(parsed)
            meta = parsed["meta"]
            if not ok:
                results.append({"name": name, "ok": False, "msg": msg,
                                "invoice_no": meta.get("invoice_no"),
                                "lines": len(parsed["lines"])})
                continue
            inv = meta.get("invoice_no") or Path(name).stem
            out_name = f"HD_{inv}.xlsx"
            info = filler.fill(parsed, str(tpl_path), str(job_dir / out_name))
            results.append({
                "name": name, "ok": True, "msg": msg,
                "invoice_no": inv, "lines": info["n"],
                "subtotal": meta.get("subtotal"), "freight": info["freight"],
                "total": meta.get("total_incl"),
                "download": url_for("download", token=token, fname=out_name),
            })
        except Exception as e:
            results.append({"name": name, "ok": False, "msg": f"Lỗi xử lý: {e}"})
        finally:
            try:
                pdf_path.unlink()
            except OSError:
                pass

    if tpl_path != DEFAULT_TEMPLATE:
        try:
            tpl_path.unlink()
        except OSError:
            pass

    return render_template("result.html", results=results)


@app.get("/download/<token>/<path:fname>")
def download(token, fname):
    safe = secure_filename(fname)
    path = OUT_DIR / token / safe
    if not path.exists():
        abort(404)
    return send_file(path, as_attachment=True, download_name=safe)


@app.errorhandler(413)
def too_large(e):
    flash("File quá lớn (giới hạn 25MB).", "error")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)
