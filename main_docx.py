# python main_docx.py --csv students.csv --out invoices_compact.docx --qr QR.jpg

# main2.py — Xuất .DOCX: 1 phiếu = nửa trang A4 (2 phiếu/trang)
# -*- coding: utf-8 -*-

import os, argparse, datetime as dt
import pandas as pd
from docx import Document
from docx.shared import Pt, Mm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ========== Helpers ==========
EMU_PER_INCH = 914400.0
TWIPS_PER_MM = 56.6929133858  # 1 mm ~ 56.69 twips

def emu_to_inches(x):  # x có thể là int hoặc Length
    return int(x) / EMU_PER_INCH

def fmt_money(v):
    s = str(v or "").strip().replace(" ", "").replace(",", "").replace(".", "")
    try:
        n = int(float(s)) if s else 0
    except:
        n = 0
    return f"{n:,}".replace(",", ".")

def read_csv(csv_path):
    try:
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
    except UnicodeDecodeError:
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8")
    return df.fillna("")

def items_from_row(row, max_items=8):
    items = []
    for i in range(1, max_items + 1):
        d = row.get(f"Item{i}Desc", "")
        a = row.get(f"Item{i}Amount", "")
        if str(d).strip() or str(a).strip():
            items.append((str(d).strip(), str(a).strip()))
    if not items:
        items = [("Tiền học", str(row.get("Amount", "")).strip())]
    return items

def add_tbl_cell_margins(tbl, top=0, left=80, bottom=0, right=80):
    pr = tbl._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    pr.append(mar)

def set_table_indent_mm(tbl, indent_mm):
    pr = tbl._tbl.tblPr
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(int(indent_mm * TWIPS_PER_MM)))
    ind.set(qn("w:type"), "dxa")
    pr.append(ind)

def set_table_col_widths(table, left_in, right_in):
    try: table.allow_autofit = False
    except: pass
    for r in table.rows:
        r.cells[0].width = Inches(left_in)
        r.cells[1].width = Inches(right_in)

def p_format(p, size=None, bold=None, italic=None, align=None, before=0, after=0, indent_mm=None):
    fmt = p.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after  = Pt(after)
    if indent_mm is not None:
        fmt.left_indent = Mm(indent_mm)
    if align is not None:
        p.alignment = align
    for run in p.runs:
        if size is not None:  run.font.size = Pt(size)
        if bold is not None:  run.bold = bold
        if italic is not None:run.italic = italic

# ========== Builder ==========
def build_doc(csv_path, out_docx, qr_filename="QR.jpg"):
    df = read_csv(csv_path)
    doc = Document()

    # Lề trang
    sec = doc.sections[0]
    sec.top_margin = Mm(14); sec.bottom_margin = Mm(14)
    sec.left_margin = Mm(16); sec.right_margin = Mm(16)

    # Font mặc định
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    st._element.rPr.rFonts.set(qn("w:ascii"), "Arial")
    st._element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")
    st.font.size = Pt(13)

    # Bề ngang khả dụng (inches)
    inner_in = emu_to_inches(sec.page_width) - emu_to_inches(sec.left_margin) - emu_to_inches(sec.right_margin)

    # Tham số bố cục
    INDENT_MM   = 4           # lùi nội dung
    AMOUNT_W_IN = 1.15        # bề rộng cột số tiền (~29 mm)
    QR_W_IN     = 1.25        # bề rộng cột QR (~32 mm)

    for i, row in df.iterrows():
        # ===== Tiêu đề =====
        p = doc.add_paragraph("THÔNG BÁO THU TIỀN HỌC TIẾNG ANH")
        p.runs[0].bold = True; p.runs[0].font.size = Pt(20)
        p_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, after=1)

        sub = str(row.get("PeriodTitle", "(ĐỢT 1 – TỪ 14/6 ĐẾN 15/9/2025)")).strip()
        if sub:
            p2 = doc.add_paragraph(sub)
            p2.runs[0].italic = True; p2.runs[0].bold = False; p2.runs[0].font.size = Pt(14)
            p_format(p2, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)

        # ===== Họ tên / Lớp =====
        tbl_info = doc.add_table(rows=1, cols=2)
        add_tbl_cell_margins(tbl_info, left=60, right=60)
        set_table_col_widths(tbl_info, inner_in*0.68, inner_in*0.32)
        cL, cR = tbl_info.rows[0].cells

        pL = cL.paragraphs[0]
        pL.add_run("Họ và tên học sinh: ")
        rname = pL.add_run(str(row.get("Name","")).strip() or "...")
        rname.bold = True  # muốn nghiêng thêm: rname.italic = True
        p_format(pL)

        pR = cR.paragraphs[0]; pR.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pR.add_run("Lớp: ")
        pR.add_run(str(row.get("Class","")).strip() or "...").bold = True
        p_format(pR)

        # ===== Nội dung thu =====
        head = doc.add_paragraph("Nội dung thu:"); head.runs[0].bold = True
        p_format(head, after=1)

        tbl_items = doc.add_table(rows=0, cols=2)
        add_tbl_cell_margins(tbl_items, left=60, right=60)
        set_table_indent_mm(tbl_items, INDENT_MM)
        set_table_col_widths(tbl_items, inner_in - AMOUNT_W_IN - INDENT_MM/25.4, AMOUNT_W_IN)

        items = items_from_row(row)
        for desc, amt in items:
            cells = tbl_items.add_row().cells
            p_desc = cells[0].paragraphs[0]; p_desc.add_run("▪ " + (desc or "Mục phí")); p_format(p_desc)
            p_amt  = cells[1].paragraphs[0]; p_amt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_amt.add_run(fmt_money(amt)).bold = True; p_format(p_amt)

        total = str(row.get("TotalAmount","")).strip()
        if not total:
            s = 0
            for _, a in items:
                try: s += int(str(a).replace(".","").replace(",","") or 0)
                except: pass
            total = s

        gap = doc.add_paragraph()
        p_format(gap, before=0, after=0) 

        tbl_total = doc.add_table(rows=1, cols=2)
        add_tbl_cell_margins(tbl_total, left=60, right=60)
        set_table_indent_mm(tbl_total, INDENT_MM)
        set_table_col_widths(tbl_total, inner_in - AMOUNT_W_IN - INDENT_MM/25.4, AMOUNT_W_IN)

        cL, cR = tbl_total.rows[0].cells

        # Nhãn bên trái
        p_lab = cL.paragraphs[0]
        p_lab.add_run("TỔNG SỐ TIỀN PHẢI NỘP:").bold = True
        p_format(p_lab, after=0)

        # Số tiền bên phải (căn phải + highlight)
        p_val = cR.paragraphs[0]
        p_val.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rv = p_val.add_run(fmt_money(total))
        rv.bold = True
        rv.font.highlight_color = WD_COLOR_INDEX.GRAY_25
        p_format(p_val, after=0)

        # ===== Hình thức thu + QR =====
        doc.add_paragraph()
        hpay = doc.add_paragraph("Hình thức thu:"); hpay.runs[0].bold = True; p_format(hpay, after=1)

        tbl_pay = doc.add_table(rows=1, cols=2)
        add_tbl_cell_margins(tbl_pay, left=60, right=60)
        set_table_indent_mm(tbl_pay, INDENT_MM)
        set_table_col_widths(tbl_pay, inner_in - QR_W_IN - INDENT_MM/25.4, QR_W_IN)
        row_pay = tbl_pay.rows[0]
        row_pay.height = Mm(36)  # 36 mm ~ cao hơn QR một chút để có “room” căn giữa
        row_pay.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        row_pay.cells[1].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        left, right = tbl_pay.rows[0].cells
        p1 = left.paragraphs[0]; p1.add_run("▪ Phụ huynh có thể nộp trực tiếp tại lớp"); p_format(p1)
        p2 = left.add_paragraph(); p2.add_run("▪ Phụ huynh có thể chuyển khoản qua số tài khoản: ")
        acc  = (row.get("BankAccount") or "1013275514").strip()
        bank = (row.get("BankName") or "Vietcombank").strip()
        p2.add_run(acc).bold = True; p_format(p2)
        p3 = left.add_paragraph(f"(Ngân hàng {bank}) hoặc quét mã QR bên cạnh:"); p_format(p3, size=12)

        qr_path = os.path.join(os.path.dirname(__file__), qr_filename)
        if os.path.isfile(qr_path):
            pqr = right.paragraphs[0]; pqr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run_pic = pqr.add_run(); run_pic.add_picture(qr_path, width=Mm(30))
            p_format(pqr)

        # ===== Thời hạn thu =====
        hdl = doc.add_paragraph("Thời hạn thu:"); hdl.runs[0].bold = True; p_format(hdl, after=1)
        deadline = (row.get("Deadline") or "1/9/2025").strip()
        phone    = (row.get("Phone") or "0366.86.5754").strip()
        p4 = doc.add_paragraph(f"▪ Các phụ huynh hoàn thành giúp GV trước ngày {deadline}"); p_format(p4, indent_mm=INDENT_MM)
        p5 = doc.add_paragraph(f"▪ Mọi ý kiến phụ huynh vui lòng liên hệ qua số điện thoại: {phone}"); p_format(p5, indent_mm=INDENT_MM)

        # ===== Đường kẻ ngắn & 2 phiếu/trang =====
        sep = doc.add_paragraph("".ljust(32, "—")); p_format(sep, align=WD_ALIGN_PARAGRAPH.CENTER, size=12, before=4, after=2)
        if (i + 1) % 2 == 0 and i < len(df) - 1:
            doc.add_page_break()

    doc.save(out_docx)
    print(f"✓ Đã tạo: {out_docx}")

# ========== CLI ==========
def parse_args():
    ap = argparse.ArgumentParser(description="Xuất file .docx phiếu thu (2 phiếu/trang).")
    ap.add_argument("--csv", required=True, help="Đường dẫn CSV (UTF-8).")
    ap.add_argument("--out", default="invoices_compact.docx", help="Tên file .docx đầu ra.")
    ap.add_argument("--qr", default="QR.jpg", help="Tên file ảnh QR (cùng thư mục).")
    return ap.parse_args()

def main():
    args = parse_args()
    build_doc(args.csv, args.out, qr_filename=args.qr)

if __name__ == "__main__":
    main()
