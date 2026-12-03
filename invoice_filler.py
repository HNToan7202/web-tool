"""
invoice_filler.py — Ghi dữ liệu bóc được vào sheet 'INVOICE VOLVO'.
Dùng VỚI template đã chạy fix_chain (downstream tới 90 dòng).

Tối ưu cho môi trường serverless: chỉ parse & ghi lại đúng 2 sheet XML
('INVOICE VOLVO' và 'Mr LEE'), copy nguyên các sheet dữ liệu lớn
('GÍA VOLVO', 'THUẾ SUẤT', ...) không qua openpyxl để chạy trong vài chục ms.
"""
import re
import zipfile
import xml.etree.ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL)

SHEET = "INVOICE VOLVO"
DHK_SHEET = "DHK"
MR_LEE_SHEET = "Mr LEE"
START = 3
CAP_END = 78                 # theo vùng VLOOKUP $A$3:$E$78 ở sheet DHK
COLS = list("ABCDEFGHIJKLMN")

A_F = 'IF(B{r}="","",COUNT($B$3:B{r}))'
E_F = 'IF(B{r}="","",VALUE(MID(D{r},4,10)))'
L_F = '_xlfn.IFNA(VLOOKUP(E{r},\'GÍA VOLVO\'!$B$5:$E$997902,4,0),"")'
M_F = 'IF(E{r}="","",VLOOKUP(E{r},\'GÍA VOLVO\'!$B$6:$J$997902,9,0))'
N_F = 'IF(M{r}="ST","PCS",IF(A{r}="","","SET"))'


def _qn(tag):
    return f"{{{NS_MAIN}}}{tag}"


def _col_num(col):
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def _split_ref(ref):
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    return (m.group(1), int(m.group(2))) if m else ("", 0)


def _find_sheet_paths(zf):
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
    paths = {}
    for s in wb_root.findall(f".//{_qn('sheet')}"):
        name = s.attrib.get("name")
        rid = s.attrib.get(f"{{{NS_REL}}}id")
        if name and rid in rmap:
            t = rmap[rid].lstrip("/")
            paths[name] = t if t.startswith("xl/") else f"xl/{t}"
    return paths


def _get_or_create_row(sheet_data, r_idx):
    for row in sheet_data.findall(_qn("row")):
        if int(row.attrib.get("r", 0)) == r_idx:
            return row
    row = ET.Element(_qn("row"), {"r": str(r_idx)})
    # chèn đúng thứ tự dòng
    rows = sheet_data.findall(_qn("row"))
    for i, existing in enumerate(rows):
        if int(existing.attrib.get("r", 0)) > r_idx:
            sheet_data.insert(i, row)
            return row
    sheet_data.append(row)
    return row


def _get_or_create_cell(row, col, r_idx):
    ref = f"{col}{r_idx}"
    target_idx = _col_num(col)
    cells = row.findall(_qn("c"))
    for i, c in enumerate(cells):
        c_ref = c.attrib.get("r", "")
        if c_ref == ref:
            return c
        c_col, _ = _split_ref(c_ref)
        if c_col and _col_num(c_col) > target_idx:
            nc = ET.Element(_qn("c"), {"r": ref})
            row.insert(i, nc)
            return nc
    nc = ET.Element(_qn("c"), {"r": ref})
    row.append(nc)
    return nc


def _clear_cell_content(c):
    for ch in list(c):
        c.remove(ch)
    c.attrib.pop("t", None)


def _set_formula(c, formula, style=None):
    _clear_cell_content(c)
    if style is not None:
        c.attrib["s"] = style
    f_el = ET.SubElement(c, _qn("f"))
    f_el.text = formula


def _set_number(c, val, style=None):
    _clear_cell_content(c)
    if style is not None:
        c.attrib["s"] = style
    if val is not None:
        c.attrib["t"] = "n"
        v_el = ET.SubElement(c, _qn("v"))
        v_el.text = str(val)


def _set_string(c, text, style=None):
    _clear_cell_content(c)
    if style is not None:
        c.attrib["s"] = style
    if text is not None:
        c.attrib["t"] = "inlineStr"
        is_el = ET.SubElement(c, _qn("is"))
        t_el = ET.SubElement(is_el, _qn("t"))
        t_el.text = str(text)


def _extract_styles_and_orig(sheet_data):
    row_map = {int(r.attrib.get("r", 0)): r for r in sheet_data.findall(_qn("row"))}
    data_style = {}
    if START in row_map:
        for c in row_map[START].findall(_qn("c")):
            col, _ = _split_ref(c.attrib.get("r", ""))
            if col in COLS and "s" in c.attrib:
                data_style[col] = c.attrib["s"]

    orig = None
    for r_idx in range(START, 250):
        row = row_map.get(r_idx)
        if row is None:
            continue
        for c in row.findall(_qn("c")):
            if c.attrib.get("r") == f"I{r_idx}":
                f_el = c.find(_qn("f"))
                if f_el is not None and f_el.text:
                    if f_el.text.replace(" ", "").upper().startswith("SUM("):
                        orig = r_idx
                        break
        if orig:
            break

    def _cell_style(r_idx, col):
        row = row_map.get(r_idx)
        if row is not None:
            for c in row.findall(_qn("c")):
                if c.attrib.get("r") == f"{col}{r_idx}":
                    return c.attrib.get("s")
        return None

    if orig:
        s_sum = _cell_style(orig, "I") or data_style.get("I")
        s_frt = _cell_style(orig + 1, "I") or data_style.get("I")
        s_tot = _cell_style(orig + 2, "I") or data_style.get("I")
    else:
        s_sum = s_frt = s_tot = data_style.get("I")
    return data_style, (s_sum, s_frt, s_tot)


def _parse_preserving_ns(xml_bytes):
    head = xml_bytes[:4096].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns(?::([A-Za-z0-9_.-]+))?=["\']([^"\']+)["\']', head):
        ET.register_namespace(prefix or "", uri)
    return ET.fromstring(xml_bytes)


def _serialize_preserving_ns(root, orig_bytes):
    head = orig_bytes[:4096].decode("utf-8", errors="ignore")
    orig_ns = re.findall(r'xmlns(?::[A-Za-z0-9_.-]+)?=["\'][^"\']+["\']', head)
    xml_str = ET.tostring(root, encoding="unicode")
    end_idx = xml_str.find(">")
    open_tag = xml_str[:end_idx]
    missing = [d for d in orig_ns if d.split("=")[0] + "=" not in open_tag]
    if missing:
        xml_str = open_tag + " " + " ".join(missing) + xml_str[end_idx:]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml_str).encode("utf-8")


def _patch_invoice_sheet(xml_bytes, lines, meta):
    root = _parse_preserving_ns(xml_bytes)
    sheet_data = root.find(_qn("sheetData"))
    if sheet_data is None:
        raise ValueError(f"Sheet '{SHEET}' thiếu sheetData.")

    n = len(lines)
    end = START + n - 1
    data_style, (s_sum, s_frt, s_tot) = _extract_styles_and_orig(sheet_data)

    # xoá sạch vùng dữ liệu + tổng cũ (A..O, rows 4..CAP_END+3)
    clear_cols = set(COLS)
    for row in sheet_data.findall(_qn("row")):
        r_idx = int(row.attrib.get("r", 0))
        if START <= r_idx <= CAP_END + 3:
            for c in row.findall(_qn("c")):
                col, _ = _split_ref(c.attrib.get("r", ""))
                if col in clear_cols:
                    _clear_cell_content(c)

    # cột A phủ hết cap (dòng trống -> "")
    for r in range(START, CAP_END + 1):
        row = _get_or_create_row(sheet_data, r)
        c_a = _get_or_create_cell(row, "A", r)
        _set_formula(c_a, A_F.format(r=r), data_style.get("A"))

    # ghi dữ liệu
    for i, it in enumerate(lines):
        r = START + i
        row = _get_or_create_row(sheet_data, r)
        _set_number(_get_or_create_cell(row, "B", r), it["order_no"], data_style.get("B"))
        _set_number(_get_or_create_cell(row, "C", r), it["orig_no"], data_style.get("C"))
        _set_string(_get_or_create_cell(row, "D", r), it["part"], data_style.get("D"))
        _set_formula(_get_or_create_cell(row, "E", r), E_F.format(r=r), data_style.get("E"))
        _set_string(_get_or_create_cell(row, "F", r), it["desc"], data_style.get("F"))
        _set_number(_get_or_create_cell(row, "G", r), it["qty"], data_style.get("G"))
        _set_number(_get_or_create_cell(row, "H", r), it["price"], data_style.get("H"))
        _set_formula(_get_or_create_cell(row, "I", r), f"G{r}*H{r}", data_style.get("I"))
        _set_number(_get_or_create_cell(row, "J", r), it["tx"], data_style.get("J"))
        _set_string(_get_or_create_cell(row, "K", r), it["origin"], data_style.get("K"))
        _set_formula(_get_or_create_cell(row, "L", r), L_F.format(r=r), data_style.get("L"))
        _set_formula(_get_or_create_cell(row, "M", r), M_F.format(r=r), data_style.get("M"))
        _set_formula(_get_or_create_cell(row, "N", r), N_F.format(r=r), data_style.get("N"))

    # 3 dòng tổng NGAY SAU dữ liệu
    r_sum = _get_or_create_row(sheet_data, end + 1)
    _set_formula(_get_or_create_cell(r_sum, "I", end + 1), f"SUM(I{START}:I{end})", s_sum)

    r_frt = _get_or_create_row(sheet_data, end + 2)
    _set_number(_get_or_create_cell(r_frt, "I", end + 2), meta.get("freight"), s_frt)

    r_tot = _get_or_create_row(sheet_data, end + 3)
    _set_formula(_get_or_create_cell(r_tot, "I", end + 3), f"I{end+2}+I{end+1}", s_tot)

    # header (row 1)
    r1 = _get_or_create_row(sheet_data, 1)
    if meta.get("invoice_no"):
        c_f1 = _get_or_create_cell(r1, "F", 1)
        _set_number(c_f1, int(meta["invoice_no"]), c_f1.attrib.get("s"))
    if meta.get("ddmm"):
        c_g1 = _get_or_create_cell(r1, "G", 1)
        _set_string(c_g1, meta["ddmm"], c_g1.attrib.get("s"))
    if meta.get("year"):
        c_j1 = _get_or_create_cell(r1, "J", 1)
        _set_number(c_j1, meta["year"], c_j1.attrib.get("s"))

    return _serialize_preserving_ns(root, xml_bytes)


def _patch_freight_ref_cell(xml_bytes, col, row_idx, freight_row):
    root = _parse_preserving_ns(xml_bytes)
    sheet_data = root.find(_qn("sheetData"))
    if sheet_data is None:
        return xml_bytes
    row = _get_or_create_row(sheet_data, row_idx)
    cell = _get_or_create_cell(row, col, row_idx)
    _set_formula(cell, f"'{SHEET}'!I{freight_row}", cell.attrib.get("s"))
    return _serialize_preserving_ns(root, xml_bytes)


def fill(parsed, template_path, out_path):
    lines, meta = parsed["lines"], parsed["meta"]
    n = len(lines)
    cap = CAP_END - START + 1
    if n > cap:
        raise ValueError(f"Hoá đơn {n} dòng vượt sức chứa ({cap}). Cần nâng cap.")
    end = START + n - 1

    with zipfile.ZipFile(template_path, "r") as zin:
        sheet_paths = _find_sheet_paths(zin)
        if SHEET not in sheet_paths:
            raise ValueError(f"Template thiếu sheet '{SHEET}'")
        inv_path = sheet_paths[SHEET]
        dhk_path = sheet_paths.get(DHK_SHEET)
        lee_path = sheet_paths.get(MR_LEE_SHEET)

        inv_xml = _patch_invoice_sheet(zin.read(inv_path), lines, meta)
        dhk_xml = _patch_freight_ref_cell(zin.read(dhk_path), "H", 32, end + 2) if dhk_path else None
        lee_xml = _patch_freight_ref_cell(zin.read(lee_path), "H", 102, end + 2) if lee_path else None

        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/calcChain.xml":
                    continue
                elif item.filename == inv_path:
                    zout.writestr(item, inv_xml)
                elif dhk_path and item.filename == dhk_path:
                    zout.writestr(item, dhk_xml)
                elif lee_path and item.filename == lee_path:
                    zout.writestr(item, lee_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))

    return {
        "n": n,
        "freight": meta.get("freight"),
        "sum_cell": f"I{end+1}",
        "freight_cell": f"I{end+2}",
        "total_cell": f"I{end+3}",
        "invoice_no": meta.get("invoice_no"),
    }
