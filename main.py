# main.py — Combined PDF, 2 invoices per A4 page, fixed QR.jpg
# -*- coding: utf-8 -*-

import os, sys, math, argparse, datetime as dt
import pandas as pd
from io import BytesIO

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import utils
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import black, lightgrey

# ====================== Utils ======================
def format_currency_vnd(value):
    """Chuyển số -> '1.234.567 ₫' (không dựa locale)."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        value = 0
    if isinstance(value, str):
        v = value.strip().replace(" ", "").replace(".", "").replace(",", "")
        if v == "":
            value = 0
        else:
            try:
                value = int(v)
            except:
                try:
                    value = int(float(v))
                except:
                    value = 0
    try:
        value = int(round(float(value)))
    except:
        value = 0
    return f"{value:,}".replace(",", ".") + " ₫"

def load_image_keep_ratio(path, width=None, height=None):
    """Đọc ảnh và trả về (ImageReader, w, h) theo tỉ lệ."""
    if not path or not os.path.isfile(path):
        return None, 0, 0
    img = utils.ImageReader(path)
    iw, ih = img.getSize()
    if width and height:
        r = min(width/iw, height/ih); return img, iw*r, ih*r
    if width:
        r = width/iw; return img, iw*r, ih*r
    if height:
        r = height/ih; return img, iw*r, ih*r
    return img, iw, ih

def register_unicode_fonts(font_regular, font_bold=None):
    """Đăng ký font Unicode (TTF) để hiển thị tiếng Việt."""
    if not os.path.isfile(font_regular):
        print(f"[LỖI] Không tìm thấy font: {font_regular}", file=sys.stderr); sys.exit(1)
    reg = "VI-Regular"; pdfmetrics.registerFont(TTFont(reg, font_regular))
    if font_bold and os.path.isfile(font_bold):
        bold = "VI-Bold"; pdfmetrics.registerFont(TTFont(bold, font_bold))
    else:
        bold = reg
    return reg, bold

def read_csv_lenient(csv_path):
    """Đọc CSV UTF-8/UTF-8-SIG, fill NaN -> ''."""
    try:
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
    except UnicodeDecodeError:
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8")
    return df.fillna("")

def ensure_issue_date(df):
    """Nếu thiếu IssueDate, điền ngày hôm nay (YYYY-MM-DD)."""
    today = dt.date.today().isoformat()
    if "IssueDate" not in df.columns:
        df["IssueDate"] = today
    else:
        df["IssueDate"] = df["IssueDate"].apply(lambda x: x.strip() if str(x).strip() else today)
    return df

def get_items_from_row(row, max_items=8):
    """Đọc các cặp Item{n}Desc/Item{n}Amount từ 1 dòng CSV."""
    items = []
    for i in range(1, max_items+1):
        d = str(row.get(f"Item{i}Desc", "")).strip()
        a = str(row.get(f"Item{i}Amount", "")).strip()
        if d or a:
            items.append((d, a))
    return items

# ====================== Drawing helpers ======================
def draw_wrapped(c, text, x, y, max_width, font_name, font_size, leading_mm=5.0):
    """In text xuống dòng khi vượt max_width. Trả về y mới."""
    if not text: return y
    words, line = text.split(), ""
    for w in words:
        t = (line + " " + w).strip()
        if c.stringWidth(t, font_name, font_size) <= max_width:
            line = t
        else:
            c.drawString(x, y, line); y -= leading_mm * mm; line = w
    if line:
        c.drawString(x, y, line); y -= leading_mm * mm
    return y

def draw_dashes(c, x1, x2, y):
    """Kẻ đường kẻ đứt đoạn."""
    c.setDash(3, 3); c.setLineWidth(0.5); c.line(x1, y, x2, y); c.setDash()

# ====================== Invoice block ======================
def draw_invoice_block(c, row, font_reg, font_bold, x_left, x_right, y_top, block_height, logo_path=None):
    """
    Vẽ 1 hóa đơn gọn trong khung chiều cao block_height, bắt đầu từ y_top.
    Không gọi showPage() tại đây.
    """
    inner = 10 * mm
    xL, xR = x_left + inner, x_right - inner
    y = y_top - inner

    # Khung nhẹ bao toàn bộ block
    c.setLineWidth(0.25)
    c.rect(x_left+2*mm, y_top - block_height + 2*mm, (x_right - x_left) - 4*mm, block_height - 4*mm, stroke=1, fill=0)

    # Logo (tùy chọn)
    title_x = xL
    if logo_path and os.path.isfile(logo_path):
        img, w, h = load_image_keep_ratio(logo_path, height=14*mm)
        if img:
            c.drawImage(img, xL, y - h + 2*mm, width=w, height=h, mask="auto")
            title_x = xL + w + 6*mm

    # Tiêu đề
    c.setFont(font_bold, 16)
    c.drawString(title_x, y, "THÔNG BÁO THU TIỀN HỌC TIẾNG ANH")
    y -= 6*mm

    # Phụ đề (đợt)
    c.setFont(font_reg, 10.5)
    period = str(row.get("PeriodTitle", "")).strip()  # "(ĐỢT 1 – TỪ 14/6 ĐẾN 15/9/2025)"
    if period:
        c.drawString(title_x, y, period); y -= 9*mm
    else:
        y -= 5*mm

    # Dòng "Họ và tên..." + "Lớp:"
    name = str(row.get("Name","")).strip()
    clazz = str(row.get("Class","")).strip()
    c.setFont(font_reg, 11.5)
    if name:
        c.drawString(xL, y, "Họ và tên học sinh:")
        c.setFont(font_bold, 11.5)
        c.drawString(xL + c.stringWidth("Họ và tên học sinh: ", font_reg, 11.5), y, name.upper())
        c.setFont(font_reg, 11.5)
    else:
        c.drawString(xL, y, "Họ và tên học sinh: (trống)")
    if clazz:
        c.setFont(font_bold, 11.5)
        c.drawRightString(xR, y, f"Lớp: {clazz}")
        c.setFont(font_reg, 11.5)
    y -= 10*mm

    # "Nội dung thu:"
    c.setFont(font_bold, 12); c.drawString(xL, y, "Nội dung thu:"); y -= 7*mm

    # Liệt kê các item, canh phải số tiền
    items = get_items_from_row(row)
    if not items:  # fallback nếu không khai báo Item*
        course = str(row.get("Course","")).strip()
        amount = str(row.get("Amount","")).strip()
        items = [(f"Tiền học: {course}" if course else "Tiền học", amount)]

    c.setFont(font_reg, 11)
    bullet = "▪ "
    for desc, amount in items:
        c.drawString(xL + 5*mm, y, bullet + (desc or "Mục phí"))
        if amount:
            c.drawRightString(xR, y, format_currency_vnd(amount))
        y -= 7*mm

    # Ô TỔNG
    y -= 3*mm
    c.setFont(font_bold, 12.5)
    c.drawString(xL, y, "TỔNG SỐ TIỀN PHẢI NỘP:")
    # Tính tổng nếu chưa cung cấp TotalAmount
    total = str(row.get("TotalAmount", "")).strip()
    if not total:
        s = 0
        for _, a in items:
            try: s += int(str(a).replace(".", "").replace(",", "").strip() or 0)
            except: pass
        total = s
    total_str = format_currency_vnd(total)
    box_w = c.stringWidth(total_str, font_bold, 12.5) + 14
    box_h = 14
    x_box = xR - box_w; y_box = y + 3
    c.setFillColor(lightgrey); c.roundRect(x_box, y_box, box_w, box_h, 2.5, stroke=0, fill=1)
    c.setFillColor(black); c.setFont(font_bold, 12.5)
    c.drawRightString(xR - 6, y + 5, total_str)
    y -= 14*mm

    # "Hình thức thu:"
    c.setFont(font_bold, 12); c.drawString(xL, y, "Hình thức thu:"); y -= 7*mm
    c.setFont(font_reg, 11)
    c.drawString(xL + 5*mm, y, bullet + "Phụ huynh có thể nộp trực tiếp tại lớp"); y -= 6.5*mm

    bank = str(row.get("BankName","Vietcombank")).strip()
    acc  = str(row.get("BankAccount","")).strip()
    prefix = "Phụ huynh có thể chuyển khoản qua số tài khoản: "
    c.drawString(xL + 5*mm, y, bullet + prefix)
    if acc:
        x_after = xL + 5*mm + c.stringWidth(bullet + prefix, font_reg, 11)
        c.setFont(font_bold, 11); c.drawString(x_after, y, acc); c.setFont(font_reg, 11)
        tail = f" ({bank}) hoặc quét mã QR bên cạnh:"
        c.drawString(x_after + c.stringWidth(acc + " ", "VI-Bold", 11), y, tail)
    y -= 15*mm  # chừa chỗ QR

    # === QR cố định từ file QR.jpg cùng thư mục ===
    qr_path = os.path.join(os.path.dirname(__file__), "QR.jpg")
    if os.path.isfile(qr_path):
        qr_img, qw, qh = utils.ImageReader(qr_path), 34*mm, 34*mm
        c.drawImage(qr_img, xR - qw, y + 6*mm, width=qw, height=qh, mask="auto")
        c.setLineWidth(0.5); c.rect(xR - qw, y + 6*mm, qw, qh, stroke=1, fill=0)

    # "Thời hạn thu:"
    c.setFont(font_bold, 12); c.drawString(xL, y, "Thời hạn thu:"); y -= 7*mm
    c.setFont(font_reg, 11)
    deadline = str(row.get("Deadline","")).strip()
    line1 = "Các phụ huynh hoàn thành giúp GV trước ngày "
    c.drawString(xL + 5*mm, y, bullet + line1)
    if deadline:
        x_after = xL + 5*mm + c.stringWidth(bullet + line1, font_reg, 11)
        c.setFont(font_bold, 11); c.drawString(x_after, y, deadline); c.setFont(font_reg, 11)
    y -= 6.5*mm

    phone = str(row.get("Phone","")).strip()
    if phone:
        c.drawString(xL + 5*mm, y, bullet + f"Mọi ý kiến phụ huynh vui lòng liên hệ qua số điện thoại: {phone}")
        y -= 7*mm

    # Đường kẻ đứt đoạn cuối block
    y_sep = (y_top - block_height) + 10*mm
    draw_dashes(c, x_left + 2*mm, x_right - 2*mm, y_sep)

# ====================== Generator (2-up) ======================
def generate_combined_two_per_page(csv_path, out_pdf, font_regular, font_bold=None, logo=None):
    font_reg, font_bold_name = register_unicode_fonts(font_regular, font_bold)
    df = read_csv_lenient(csv_path)
    df.columns = [c.strip() for c in df.columns]
    df = ensure_issue_date(df)

    c = canvas.Canvas(out_pdf, pagesize=A4)
    page_w, page_h = A4
    page_margin = 14 * mm
    gutter = 6 * mm
    content_h = page_h - 2*page_margin
    block_h = (content_h - gutter) / 2.0
    x_left, x_right = page_margin, page_w - page_margin

    rows = list(df.to_dict("records"))
    for i, row in enumerate(rows):
        pos = i % 2
        if pos == 0:
            y_top = page_h - page_margin
            draw_invoice_block(c, row, font_reg, font_bold_name, x_left, x_right, y_top, block_h, logo_path=logo)
            if i == len(rows)-1:
                c.showPage()
        else:
            y_top = page_h - page_margin - block_h - gutter
            draw_invoice_block(c, row, font_reg, font_bold_name, x_left, x_right, y_top, block_h, logo_path=logo)
            c.showPage()

    c.save()
    print(f"✓ Combined PDF saved: {out_pdf}")

# ====================== CLI ======================
def parse_args():
    p = argparse.ArgumentParser(description="Thông báo thu tiền học – 2 hóa đơn mỗi trang A4, file PDF duy nhất (QR cố định).")
    p.add_argument("--csv", required=True, help="Đường dẫn CSV (UTF-8/UTF-8-SIG).")
    p.add_argument("--combined-out", default="invoices_combined.pdf", help="Tên file PDF đầu ra.")
    p.add_argument("--font", required=True, help="Font Unicode .ttf (ví dụ: fonts/DejaVuSans.ttf).")
    p.add_argument("--font-bold", default=None, help="Font đậm .ttf (tùy chọn).")
    p.add_argument("--logo", default=None, help="Logo PNG/JPG (tùy chọn).")
    return p.parse_args()

def main():
    args = parse_args()
    generate_combined_two_per_page(
        csv_path=args.csv,
        out_pdf=args.combined_out,
        font_regular=args.font,
        font_bold=args.font_bold,
        logo=args.logo
    )

if __name__ == "__main__":
    main()
