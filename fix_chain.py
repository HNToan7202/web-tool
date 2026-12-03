"""
fix_chain.py — Vá downstream của template hợp đồng DHK (chỉ Mr LEE / VIETTIN / CONTRACT).
KHÔNG đụng INVOICE VOLVO (filler lo). Mở rộng chuỗi tới 90 dòng line item.
- Mr LEE: kéo dài line-item 6..95, nới range tra cứu $39 -> $93.
- VIETTIN: nới range tổng K6:K93 -> K6:K95.
- CONTRACT: nới VIETTIN $78 -> $95, tổng SUM(I24:I83) -> SUM(I24:I113),
            ô cước (I117) liên kết động = 'Mr LEE'!H102 (luôn bằng cước hoá đơn).
"""
from copy import copy
from openpyxl import load_workbook

CAP_END = 93
LEE_FIRST, LEE_LAST = 6, 95
LEE_COLS = list("ABCDEFGHIJKMNO")  # L để trống giống template gốc


def lee_row_formulas(r):
    iv = r - 2
    return {
        "A": f"='INVOICE VOLVO'!A{iv}",
        "B": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$E${CAP_END},5,0))",
        "C": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$F${CAP_END},6,0))",
        "D": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$K${CAP_END},11,0))",
        "E": f"=IF(B{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$O${CAP_END},15,0))",
        "F": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$G${CAP_END},7,0))",
        "G": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$H${CAP_END},8,0))",
        "H": f"=IF(A{r}=\"\",\"\",F{r}*G{r})",
        "I": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$L${CAP_END},12,0))",
        "J": f"=IF(A{r}=\"\",\"\",ROUND(G{r}+(3.5%*I{r}),2))",
        "K": f"=IF(A{r}=\"\",\"\",(F{r}*J{r}))",
        "M": f"=IF(A{r}=\"\",\"\",ROUND(J{r}+L{r},2))",
        "N": f"=IF(A{r}=\"\",\"\",F{r}*M{r})",
        "O": f"=IF(A{r}=\"\",\"\",VLOOKUP(A{r},'INVOICE VOLVO'!$A$4:$B${CAP_END},2,0))",
    }


def _col(letter):
    return ord(letter) - 64


def fix(path):
    wb = load_workbook(path)

    # ---- Mr LEE: kéo dài 6..95 + nới range ----
    lee = wb["Mr LEE"]
    styles = {c: copy(lee.cell(row=33, column=_col(c))._style) for c in LEE_COLS}
    for r in range(LEE_FIRST, LEE_LAST + 1):
        fx = lee_row_formulas(r)
        for c in LEE_COLS:
            cell = lee.cell(row=r, column=_col(c))
            if r <= 33 and isinstance(cell.value, str):
                cell.value = cell.value.replace("$39", f"${CAP_END}")
            else:
                cell.value = fx[c]
                cell._style = styles[c]

    # ---- VIETTIN: nới range tổng ----
    vt = wb["VIETTIN"]
    for r in range(100, 120):
        v = vt.cell(row=r, column=11).value
        if isinstance(v, str) and "SUM(K6:K" in v:
            vt.cell(row=r, column=11).value = v.replace("K6:K93", "K6:K95")

    # ---- CONTRACT: nới range + tổng + link cước ----
    ct = wb["CONTRACT"]
    for r in range(24, 115):
        for c in range(1, 12):
            v = ct.cell(row=r, column=c).value
            if isinstance(v, str) and "$78" in v and "VIETTIN" in v:
                ct.cell(row=r, column=c).value = v.replace("$78", "$95")
    for r in range(110, 120):
        v = ct.cell(row=r, column=9).value
        if isinstance(v, str) and "SUM(I24:I83)" in v:
            ct.cell(row=r, column=9).value = v.replace("SUM(I24:I83)", "SUM(I24:I113)")
    ct["I117"] = "='Mr LEE'!H102"      # cước = cước hoá đơn (động)

    wb.save(path)
    return "downstream fixed"


if __name__ == "__main__":
    import sys
    print(fix(sys.argv[1]))
