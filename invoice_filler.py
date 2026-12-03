"""
invoice_filler.py — Ghi dữ liệu bóc được vào sheet 'INVOICE VOLVO'.
Dùng VỚI template đã chạy fix_chain (downstream tới 90 dòng).

Bố cục: dữ liệu rows 4..(3+n); rồi 3 dòng tổng NGAY SAU dữ liệu:
  I[end+1] = SUM tiền hàng | I[end+2] = phí vận chuyển | I[end+3] = tổng thanh toán
Cột A dùng COUNT (dòng trống ra ""). Cập nhật Mr LEE!H102 trỏ đúng ô cước.
KHÔNG đụng VIETTIN / CONTRACT (đã có link động).
"""
from copy import copy
from openpyxl import load_workbook

SHEET = "INVOICE VOLVO"
START = 4
CAP_END = 93                 # dòng dữ liệu tối đa (90 item)
COLS = list("ABCDEFGHIJKLMNO")

A_F = "=IF(B{r}=\"\",\"\",COUNT($B$4:B{r}))"
E_F = "=IF(B{r}=\"\",\"\",VALUE(MID(D{r},4,10)))"
L_F = "=_xlfn.IFNA(VLOOKUP(E{r},'GÍA VOLVO'!$B$6:$E$997903,4,0),\"\")"
N_F = "=IF(E{r}=\"\",\"\",VLOOKUP(E{r},'GÍA VOLVO'!$B$7:$J$997903,9,0))"
O_F = "=IF(N{r}=\"ST\",\"PCS\",IF(A{r}=\"\",\"\",\"SET\"))"


def fill(parsed, template_path, out_path):
    lines, meta = parsed["lines"], parsed["meta"]
    n = len(lines)
    cap = CAP_END - START + 1
    if n > cap:
        raise ValueError(f"Hoá đơn {n} dòng vượt sức chứa ({cap}). Cần nâng cap.")
    end = START + n - 1

    wb = load_workbook(template_path)
    if SHEET not in wb.sheetnames:
        raise ValueError(f"Template thiếu sheet '{SHEET}'")
    ws = wb[SHEET]

    data_style = {c: copy(ws[f"{c}{START}"]._style) for c in COLS}

    # bắt style 3 dòng tổng từ vị trí tổng gốc trong template (dò =SUM( ở cột I)
    orig = None
    for r in range(START, 250):
        v = ws.cell(row=r, column=9).value
        if isinstance(v, str) and v.replace(" ", "").upper().startswith("=SUM("):
            orig = r
            break
    if orig:
        s_sum = copy(ws.cell(row=orig, column=9)._style)
        s_frt = copy(ws.cell(row=orig + 1, column=9)._style)
        s_tot = copy(ws.cell(row=orig + 2, column=9)._style)
    else:
        s_sum = s_frt = s_tot = copy(ws.cell(row=START, column=9)._style)

    # xoá sạch vùng dữ liệu + tổng cũ (A..O, rows 4..CAP_END+3)
    for r in range(START, CAP_END + 4):
        for c in range(1, 16):
            ws.cell(row=r, column=c).value = None

    # cột A phủ hết cap (dòng trống -> "")
    for r in range(START, CAP_END + 1):
        ws[f"A{r}"] = A_F.format(r=r)
        ws[f"A{r}"]._style = data_style["A"]

    # ghi dữ liệu
    for i, it in enumerate(lines):
        r = START + i
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = it["order_no"], it["orig_no"], it["part"]
        ws[f"E{r}"] = E_F.format(r=r)
        ws[f"F{r}"], ws[f"G{r}"], ws[f"H{r}"] = it["desc"], it["qty"], it["price"]
        ws[f"I{r}"] = f"=G{r}*H{r}"
        ws[f"J{r}"], ws[f"K{r}"] = it["tx"], it["origin"]
        ws[f"L{r}"] = L_F.format(r=r)
        ws[f"N{r}"] = N_F.format(r=r)
        ws[f"O{r}"] = O_F.format(r=r)
        for c in COLS:
            ws[f"{c}{r}"]._style = data_style[c]

    # 3 dòng tổng NGAY SAU dữ liệu
    ws[f"I{end+1}"] = f"=SUM(I{START}:I{end})"        # tiền hàng
    ws[f"I{end+1}"]._style = s_sum
    ws[f"I{end+2}"] = meta.get("freight")             # phí vận chuyển
    ws[f"I{end+2}"]._style = s_frt
    ws[f"I{end+3}"] = f"=I{end+2}+I{end+1}"           # tổng thanh toán
    ws[f"I{end+3}"]._style = s_tot

    # Mr LEE!H102 (Air freight) trỏ đúng ô cước
    wb["Mr LEE"]["H102"] = f"='INVOICE VOLVO'!I{end+2}"

    # header
    if meta.get("invoice_no"):
        ws["F1"] = int(meta["invoice_no"])
    if meta.get("ddmm"):
        ws["G1"] = meta["ddmm"]
    if meta.get("year"):
        ws["J1"] = meta["year"]

    wb.save(out_path)
    return {"n": n, "freight": meta.get("freight"),
            "sum_cell": f"I{end+1}", "freight_cell": f"I{end+2}", "total_cell": f"I{end+3}",
            "invoice_no": meta.get("invoice_no")}
