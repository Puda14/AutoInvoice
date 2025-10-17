# main.py — Xuất .DOCX: 2 phiếu/trang, thiết kế mới
# -*- coding: utf-8 -*-

import os
import argparse
import datetime as dt
import pandas as pd
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.table import _Cell

# Import các biến cấu hình từ file config.py
from config import *

# ========== CÁC HÀM HỖ TRỢ (HELPERS) ==========

def fmt_money(v):
    """Định dạng số thành chuỗi tiền tệ (vd: 1200000 -> '1.200.000 VNĐ')."""
    try:
        n = int(float(str(v).replace(".", "").replace(",", "")))
    except (ValueError, TypeError):
        n = 0
    return f"{n:,}".replace(",", ".") + " VNĐ"

def read_data(file_path):
    """Đọc dữ liệu từ file Excel hoặc CSV một cách linh hoạt."""
    filename, extension = os.path.splitext(file_path)
    if extension in ['.xlsx', '.xls']:
        return pd.read_excel(file_path, dtype=str).fillna("")
    elif extension == '.csv':
        try:
            return pd.read_csv(file_path, dtype=str, encoding="utf-8-sig").fillna("")
        except UnicodeDecodeError:
            return pd.read_csv(file_path, dtype=str, encoding="utf-8").fillna("")
    else:
        raise ValueError("File không được hỗ trợ. Vui lòng sử dụng file .xlsx hoặc .csv")

def items_from_row(row, max_items=8):
    """Trích xuất danh sách các khoản thu từ một dòng dữ liệu."""
    items = []
    for i in range(1, max_items + 1):
        desc = row.get(f"Item{i}Desc", "")
        amount = row.get(f"Item{i}Amount", "")
        if str(desc).strip() or str(amount).strip():
            items.append((str(desc).strip(), str(amount).strip()))
    # Nếu không có item nào, lấy item mặc định từ cột "Amount"
    if not items:
        items.append(("Tiền học", str(row.get("Amount", "")).strip()))
    return items

def p_format(p, font_name='Arial', size=None, bold=False, italic=False, align=None, space_after=0, space_before=0):
    """Hàm tiện ích để định dạng một đoạn văn bản (paragraph)."""
    if align is not None:
        p.alignment = align
    fmt = p.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    for run in p.runs:
        font = run.font
        font.name = font_name
        if size is not None:
            font.size = Pt(size)
        font.bold = bold
        font.italic = italic

# ========== CÁC HÀM DỰNG GIAO DIỆN (LAYOUT BUILDERS) ==========

def create_header(cell, row_data):
    """Tạo phần đầu (header) của phiếu thu."""
    p_org = cell.add_paragraph()
    p_org.add_run(f"{ORG_NAME}\n").bold = True
    p_org.add_run(f"{ORG_ADDRESS}\nHotline: {ORG_PHONE}")
    p_format(p_org, size=9, space_after=6)
    
    period = str(row_data.get("PeriodTitle", "")).strip()
    
    # Sử dụng bảng để căn chỉnh Tiêu đề và Ngày tháng
    table = cell.add_table(rows=1, cols=2)
    table.columns[0].width = Mm(120)
    table.columns[1].width = Mm(50)
    c1, c2 = table.rows[0].cells
    
    p1 = c1.paragraphs[0]
    p1.add_run(INVOICE_TITLE).bold = True
    p_format(p1, size=16, align=WD_ALIGN_PARAGRAPH.LEFT)
    
    p2 = c2.paragraphs[0]
    if period:
        p2.add_run(f"{period}\n").italic = True
    p2.add_run(f"Ngày: {dt.datetime.now().strftime('%d/%m/%Y')}")
    p_format(p2, size=10, align=WD_ALIGN_PARAGRAPH.RIGHT)

def create_student_info(cell, row_data):
    """Tạo phần thông tin học sinh."""
    cell.add_paragraph("THÔNG TIN HỌC SINH").runs[0].bold = True
    p = cell.add_paragraph()
    p.paragraph_format.left_indent = Mm(4)
    p.add_run("Kính gửi phụ huynh em: ")
    p.add_run(f'{str(row_data.get("Name", "...")).strip()}').bold = True
    p.add_run(f'\nLớp: ')
    p.add_run(f'{str(row_data.get("Class", "...")).strip()}').bold = True
    p_format(p, space_after=8)

def create_items_table(cell, row_data):
    """Tạo bảng chi tiết các khoản thu."""
    cell.add_paragraph("CHI TIẾT HỌC PHÍ").runs[0].bold = True
    
    items = items_from_row(row_data)
    total = sum(int(str(a).replace(".", "").replace(",", "") or 0) for _, a in items)
    
    table = cell.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    table.autofit = False
    table.allow_autofit = False
    table.columns[0].width = Mm(130)
    table.columns[1].width = Mm(40)

    # Dòng tiêu đề của bảng
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "NỘI DUNG"
    hdr_cells[1].text = "SỐ TIỀN"
    for c in hdr_cells:
        p_format(c.paragraphs[0], bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Các dòng chi tiết khoản thu
    for desc, amt in items:
        row_cells = table.add_row().cells
        row_cells[0].text = desc
        row_cells[1].text = fmt_money(amt)
        p_format(row_cells[0].paragraphs[0])
        p_format(row_cells[1].paragraphs[0], align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Dòng tổng cộng
    total_cells = table.add_row().cells
    total_cells[0].text = "TỔNG CỘNG"
    total_cells[1].text = fmt_money(total)
    p_format(total_cells[0].paragraphs[0], bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    p_format(total_cells[1].paragraphs[0], bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)

def create_payment_info(cell, row_data, qr_path):
    """Tạo phần thông tin thanh toán và mã QR."""
    cell.add_paragraph() # Tạo khoảng trống
    cell.add_paragraph("THÔNG TIN THANH TOÁN").runs[0].bold = True
    
    table = cell.add_table(rows=1, cols=2)
    table.autofit = False
    table.allow_autofit = False
    table.columns[0].width = Mm(120)
    table.columns[1].width = Mm(50)
    
    left, right = table.rows[0].cells
    left.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # Nội dung bên trái: Hướng dẫn chuyển khoản
    name = str(row_data.get("Name", "")).strip()
    class_name = str(row_data.get("Class", "")).strip()
    period_short = str(row_data.get("PeriodShort", "dot 1")).strip()
    
    transfer_note = TRANSFER_NOTE.format(name=name, className=class_name, period=period_short)
    
    p_note = left.add_paragraph("Vui lòng chuyển khoản với nội dung:\n")
    p_note.add_run(transfer_note).bold = True
    p_format(p_note, size=10, space_after=5)
    
    bank = row_data.get("BankName") or DEFAULT_BANK_NAME
    acc = row_data.get("BankAccount") or DEFAULT_BANK_ACCOUNT
    owner = row_data.get("BankOwner") or DEFAULT_BANK_OWNER
    branch = row_data.get("BankBranch") or DEFAULT_BANK_BRANCH
    
    p_bank = left.add_paragraph(f"Ngân hàng: {bank} - {branch}\n")
    p_bank.add_run(f"Số tài khoản: ").bold = True
    p_bank.add_run(f"{acc}\n")
    p_bank.add_run(f"Chủ tài khoản: ").bold = True
    p_bank.add_run(f"{owner}")
    p_format(p_bank, size=11)
    
    # Nội dung bên phải: Mã QR
    if os.path.isfile(qr_path):
        p_qr = right.paragraphs[0]
        p_qr.add_run().add_picture(qr_path, width=Mm(32))
        p_qr.alignment = WD_ALIGN_PARAGRAPH.CENTER

def create_footer(cell, row_data):
    """Tạo phần chân trang (footer) và lời nhắn."""
    deadline = row_data.get("Deadline") or DEFAULT_DEADLINE
    phone = row_data.get("Phone") or DEFAULT_CONTACT_PHONE
    
    cell.add_paragraph() # Tạo khoảng trống
    p = cell.add_paragraph(f"Hạn nộp trước ngày {deadline}.\n")
    p.add_run(f"Mọi thắc mắc vui lòng liên hệ: {phone}. Trân trọng cảm ơn!")
    p_format(p, size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)

# ========== HÀM DỰNG FILE DOCX CHÍNH ==========
def build_doc(data_path, out_docx, qr_filename):
    """Hàm chính để đọc dữ liệu và tạo file DOCX."""
    df = read_data(data_path)
    doc = Document()

    # Cài đặt toàn cục cho tài liệu (lề, font chữ)
    sec = doc.sections[0]
    sec.page_height = Mm(297)
    sec.page_width = Mm(210)
    sec.top_margin = Mm(15); sec.bottom_margin = Mm(15)
    sec.left_margin = Mm(20); sec.right_margin = Mm(20)

    # Đặt font chữ mặc định là Arial
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Arial"
    font.size = Pt(11)
    rpr = style.element.rPr
    rpr.rFonts.set(qn("w:eastAsia"), "Arial")

    qr_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), qr_filename)

    for i, row in df.iterrows():
        # Dùng một bảng lớn làm "container" để chứa toàn bộ nội dung của một phiếu thu.
        # Điều này giúp kiểm soát layout và đảm bảo phiếu thu không bị vỡ khi sang trang.
        container_table = doc.add_table(rows=1, cols=1)
        container_table.style = 'Table Grid'
        container_cell = container_table.rows[0].cells[0]
        
        # 1. Tạo Header
        create_header(container_cell, row)
        # 2. Tạo thông tin học sinh
        create_student_info(container_cell, row)
        # 3. Tạo bảng chi tiết học phí
        create_items_table(container_cell, row)
        # 4. Tạo thông tin thanh toán
        create_payment_info(container_cell, row, qr_path)
        # 5. Tạo footer
        create_footer(container_cell, row)
        
        # Xử lý phân cách và ngắt trang để có 2 phiếu/trang
        is_last_item = (i == len(df) - 1)
        if not is_last_item:
            if (i + 1) % 2 == 1:
                # Sau phiếu lẻ, thêm đường kẻ phân cách
                p = doc.add_paragraph("—" * 25 + " ✂ " + "—" * 25)
                p_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=6)
            else:
                # Sau phiếu chẵn, ngắt sang trang mới
                doc.add_page_break()

    doc.save(out_docx)
    print(f"✅ Đã tạo thành công file: {out_docx}")

# ========== COMMAND-LINE INTERFACE ==========
def main():
    """Hàm xử lý tham số dòng lệnh và gọi hàm build_doc."""
    parser = argparse.ArgumentParser(
        description="Tạo phiếu báo học phí từ file Excel/CSV (2 phiếu/trang).",
        formatter_class=argparse.RawTextHelpFormatter
    )
    parser.add_argument("datapath", help="Đường dẫn tới file data.xlsx hoặc data.csv.")
    parser.add_argument("--out", default="PhieuBaoHocPhi.docx", help="Tên file .docx đầu ra. Mặc định: PhieuBaoHocPhi.docx")
    parser.add_argument("--qr", default="QR.jpg", help="Tên file ảnh mã QR. Mặc định: QR.jpg")
    
    args = parser.parse_args()
    build_doc(args.datapath, args.out, qr_filename=args.qr)

if __name__ == "__main__":
    main()