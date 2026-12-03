# Volvo Invoice → Hợp đồng DHK (web tool)

Upload PDF hoá đơn Volvo → tự bóc dòng → đối chiếu SUB TOTAL → điền vào sheet
`INVOICE VOLVO` của template hợp đồng → tải file `.xlsx` về.

Bóc dữ liệu **deterministic** (pdfplumber + quy tắc, KHÔNG OCR/AI). Mỗi file được
validate bằng chính SUB TOTAL in trên hoá đơn — lệch là báo lỗi, không xuất file.

## Cấu trúc

```
app.py             Flask app (routes: /, /template, /process, /download)
volvo_parser.py    Bóc line item + meta (số invoice, ngày, SUB TOTAL, cước) + validate()
invoice_filler.py  Ghi INVOICE VOLVO + block tổng + header. KHÔNG đụng Mr LEE/VIETTIN/CONTRACT
templates/         index.html, result.html
data/template/     template.xlsx mặc định (upload qua web mục "Template")
data/outputs/      file kết quả tạm
requirements.txt
```

## Chạy thử (local)

```bash
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt
python app.py            # http://localhost:5000
```

Lần đầu: mở web → mục **Template** → upload file hợp đồng làm mặc định. Sau đó chỉ cần thả PDF.

## Deploy production (VPS + Nginx)

Hợp với môi trường FastPanel/Nginx có sẵn.

```bash
# 1. Mã nguồn + venv
cd /var/www/volvo-tool
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt

# 2. Chạy bằng gunicorn (cổng nội bộ)
gunicorn -w 2 -b 127.0.0.1:8000 app:app
```

**systemd** — `/etc/systemd/system/volvo-tool.service`:

```ini
[Unit]
Description=Volvo Invoice Tool
After=network.target

[Service]
User=www-data
WorkingDirectory=/var/www/volvo-tool
Environment="SECRET_KEY=DOI-CHUOI-NGAU-NHIEN"
ExecStart=/var/www/volvo-tool/venv/bin/gunicorn -w 2 -b 127.0.0.1:8000 app:app
Restart=always

[Install]
WantedBy=multi-user.target
```

```bash
systemctl enable --now volvo-tool
```

**Nginx** reverse proxy (thêm vào server block / vhost trong FastPanel):

```nginx
location / {
    proxy_pass http://127.0.0.1:8000;
    proxy_set_header Host $host;
    proxy_set_header X-Real-IP $remote_addr;
    client_max_body_size 25m;
}
```

> Tool cho cả team dùng — nên đặt sau Basic Auth / VPN / IP allowlist của Nginx,
> vì nó nhận upload và trả file hợp đồng nội bộ.

## Validate (luật chống sai)

`Σ(qty × price)` của các dòng bóc được phải khớp `SUB TOTAL` (= GOODS VALUE) in trên
hoá đơn. Khớp → xuất file. Lệch → báo lỗi đỏ, KHÔNG xuất. Đây là chốt chặn chống
sai part number / đơn giá.

## GIỚI HẠN cần biết — sheet downstream

Tool chỉ ghi `INVOICE VOLVO`. Các sheet `Mr LEE / VIETTIN / CONTRACT` trong template
được dựng tay với **số dòng cố định** theo một hoá đơn cũ:

| Sheet     | Sức chứa hiện tại | Ghi chú |
|-----------|-------------------|---------|
| Mr LEE    | ~28 dòng          | hết dòng công thức ở row 33 |
| VIETTIN   | ~94 dòng          | đủ rộng |
| CONTRACT  | tổng `SUM(I24:I83)` cap 60 dòng | mapping không đều (nhảy `VIETTIN!A131`), có số-thành-chữ thủ công |

→ Với hoá đơn **> ~28 dòng**, `INVOICE VOLVO` đã đúng & đủ, nhưng các sheet hợp đồng
chỉ tự nhảy tới mức sức chứa trên. Cần **nâng capacity downstream một lần** (mở rộng
dòng công thức + sửa range tổng + xử lý số-thành-chữ) — việc này nên làm thủ công có
kiểm chứng vì là tài liệu hợp đồng pháp lý, không để tool tự sửa unattended.

## Thêm nhà cung cấp khác

Layout khác Volvo → viết thêm 1 parser kiểu `volvo_parser.py` (đầu ra cùng schema
`lines` + `meta`), rồi chọn parser theo loại file. `invoice_filler.py` dùng lại nguyên.
# web-tool
