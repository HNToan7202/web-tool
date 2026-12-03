"""
volvo_parser.py — Bóc hoá đơn Volvo Group (PDF có text layer).
Deterministic, không AI. Neo theo chữ 'VOP' nên chịu được PO.NO có dấu cách.

parse(pdf_path) -> dict:
    lines : list[dict]  (order_no, orig_no, part, desc, qty, price, tx, origin)
    meta  : dict        (invoice_no, inv_date, year, ddmm, subtotal, freight, total_incl)
"""
import re
import pdfplumber


def _to_float(s):
    return float(s.replace(",", ""))


def parse_lines(pages_text):
    rows = []
    for text in pages_text:
        for raw in text.split("\n"):
            line = raw.strip()
            if not re.match(r"^\d{5,7}\s", line) or " VOP " not in line:
                continue
            left, right = line.split(" VOP ", 1)
            lt, rt = left.split(), right.split()
            if len(lt) < 2 or len(rt) < 6:
                continue
            qty, price = rt[-5], rt[-4]
            if not re.match(r"^\d+$", qty):
                continue
            try:
                price_f = float(price)
            except ValueError:
                continue
            rows.append({
                "order_no": int(lt[0]),
                "orig_no": int(lt[1]),
                "part": "VOP " + rt[0],
                "desc": " ".join(rt[1:-5]),
                "qty": int(qty),
                "price": price_f,
                "tx": int(rt[-2]),
                "origin": rt[-1],
            })
    return rows


def parse_meta(pages_text):
    full = "\n".join(pages_text)
    meta = {"invoice_no": None, "inv_date": None, "year": None, "ddmm": None,
            "subtotal": None, "freight": None, "total_incl": None}

    # Số invoice: dòng header chứa 'DAP'/'CFR'... (delivery terms), 6 số đầu sau khi bỏ space
    for line in pages_text[0].split("\n")[:14]:
        if re.search(r"\b(DAP|CFR|FOB|CIF|EXW)\b", line):
            m = re.search(r"\d{6}", line.replace(" ", ""))
            if m:
                meta["invoice_no"] = m.group()
                break

    # Ngày: YY-MM-DD
    m = re.search(r"\b(\d{2})-(\d{2})-(\d{2})\b", full)
    if m:
        yy, mm, dd = m.groups()
        meta["inv_date"] = f"{yy}-{mm}-{dd}"
        meta["year"] = 2000 + int(yy)
        meta["ddmm"] = f"{dd}/{mm}"

    # Tổng tiền
    for key, pat in [
        ("subtotal", r"GOODS VALUE\s+([\d.,]+)"),
        ("freight", r"FREIGHT\s*\(FC\s*\d+\)\s+([\d.,]+)"),
        ("total_incl", r"INVOICE\s+INCL\.?GST\s+([\d.,]+)"),
    ]:
        mm2 = re.search(pat, full)
        if mm2:
            meta[key] = _to_float(mm2.group(1))
    # dự phòng subtotal từ 'SUB TOTAL :'
    if meta["subtotal"] is None:
        mm3 = re.search(r"SUB\s*TOTAL\s*:?\s*([\d.,]+)", full)
        if mm3:
            meta["subtotal"] = _to_float(mm3.group(1))
    return meta


def parse(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        pages_text = [(p.extract_text() or "") for p in pdf.pages]
    lines = parse_lines(pages_text)
    meta = parse_meta(pages_text)
    return {"lines": lines, "meta": meta}


def validate(parsed):
    """Đối chiếu Σ(qty*price) với SUB TOTAL in trên hoá đơn. Trả (ok, msg, calc_sum)."""
    lines, meta = parsed["lines"], parsed["meta"]
    calc = round(sum(l["qty"] * l["price"] for l in lines), 2)
    sub = meta.get("subtotal")
    if not lines:
        return False, "Không bóc được dòng nào — PDF có thể là scan ảnh hoặc sai mẫu.", calc
    if sub is None:
        return False, f"Không đọc được SUB TOTAL để đối chiếu (đã bóc {len(lines)} dòng, tổng {calc}).", calc
    if abs(calc - sub) > 0.01:
        return False, f"LỆCH: tổng dòng = {calc} ≠ SUB TOTAL = {sub}. Không ghi file.", calc
    return True, f"OK: {len(lines)} dòng, tổng {calc} = SUB TOTAL {sub}.", calc


if __name__ == "__main__":
    import sys, json
    p = parse(sys.argv[1])
    print("META:", json.dumps(p["meta"], ensure_ascii=False))
    ok, msg, _ = validate(p)
    print("VALIDATE:", ok, "|", msg)
