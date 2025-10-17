# -*- coding: utf-8 -*-
# Minimal AutoInvoice: 2 hóa đơn / trang A4, QR, tham số cơ bản
import os, argparse, pandas as pd
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

EMU_PER_INCH = 914400.0

def money(v):
    s = str(v or "").strip().replace(" ", "").replace(",", "").replace(".", "")
    try: n = int(float(s)) if s else 0
    except: n = 0
    return f"{n:,}".replace(",", ".")

def read_csv(path):
    try: df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    except UnicodeDecodeError: df = pd.read_csv(path, dtype=str, encoding="utf-8")
    return df.fillna("")

def items_from_row(row, max_items=10):
    items=[]
    for i in range(1, max_items+1):
        d,a=row.get(f"Item{i}Desc",""),row.get(f"Item{i}Amount","")
        if str(d).strip() or str(a).strip(): items.append((str(d).strip(), str(a).strip()))
    return items or [("Tiền học", str(row.get("Amount","")).strip())]

def set_borders(tbl, top=None):
    b = OxmlElement("w:tblBorders")
    def edge(tag,val):
        e=OxmlElement(f"w:{tag}")
        if val: e.set(qn("w:val"),"single"); e.set(qn("w:sz"),str(val)); e.set(qn("w:color"),"auto")
        else:   e.set(qn("w:val"),"none")
        return e
    for t in ("top","left","bottom","right","insideH","insideV"):
        b.append(edge(t, 4 if (top and t=="top") else None))
    tbl._tbl.tblPr.append(b)

def divider(doc):
    t=doc.add_table(rows=1, cols=1); set_borders(t, top=True); t.alignment=WD_TABLE_ALIGNMENT.CENTER

def build(csv_path, out_docx, qr_img, title, subtitle, bank_name, bank_acc, phone, deadline, font):
    df = read_csv(csv_path)
    doc = Document()

    # Trang A4, lề nhỏ để vừa nửa trang
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Mm(10), Mm(10), Mm(14), Mm(14)

    # Base font
    st = doc.styles["Normal"]; st.font.name = font
    st._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    st._element.rPr.rFonts.set(qn("w:ascii"), font)
    st._element.rPr.rFonts.set(qn("w:hAnsi"), font)
    st.font.size = Pt(12)

    for i,row in df.iterrows():
        # Header
        p=doc.add_paragraph(title); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs: r.bold=True; r.font.size=Pt(18)
        sub = str(row.get("PeriodTitle","") or subtitle).strip()
        if sub:
            p2=doc.add_paragraph(sub); p2.alignment=WD_ALIGN_PARAGRAPH.CENTER
            for r in p2.runs: r.italic=True; r.font.size=Pt(12)

        # Họ tên / Lớp
        name = str(row.get("Name","...")).strip() or "..."
        cls  = str(row.get("Class","...")).strip() or "..."
        p3=doc.add_paragraph()
        p3.add_run("Họ và tên học sinh: "); rn=p3.add_run(name); rn.bold=True
        p3.add_run("   —   Lớp: "); rc=p3.add_run(cls); rc.bold=True

        # Items
        it_tbl = doc.add_table(rows=1, cols=2)
        it_tbl.columns[0].width = it_tbl.columns[1].width  # best effort
        hL,hR = it_tbl.rows[0].cells
        hL.text="Nội dung thu"; hR.text="Số tiền"
        hR.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.RIGHT
        set_borders(it_tbl, top=True)

        items = items_from_row(row)
        total = str(row.get("TotalAmount","")).strip()
        if not total:
            ssum=0
            for _,a in items:
                try: ssum += int(str(a).replace(".","").replace(",","") or 0)
                except: pass
            total = ssum

        for d,a in items:
            r=it_tbl.add_row().cells
            r[0].text = f"• {d or 'Mục phí'}"
            r[1].paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.RIGHT
            r[1].text = money(a)

        # Tổng
        tot_tbl=doc.add_table(rows=1, cols=2)
        tot_tbl.rows[0].cells[0].text="TỔNG SỐ TIỀN PHẢI NỘP:"
        p_tot = tot_tbl.rows[0].cells[1].paragraphs[0]
        p_tot.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        run = p_tot.add_run(money(total)); run.bold=True; run.font.highlight_color=WD_COLOR_INDEX.GRAY_25

        # Hình thức thu + QR
        p4=doc.add_paragraph(); p4.add_run("Hình thức thu:").bold=True
        bullets = [
            "Phụ huynh có thể nộp trực tiếp tại lớp",
            f"Phụ huynh có thể chuyển khoản qua số tài khoản: {row.get('BankAccount') or bank_acc}",
            f"(Ngân hàng {row.get('BankName') or bank_name}) hoặc quét mã QR bên cạnh"
        ]
        for b in bullets: doc.add_paragraph(f"• {b}")
        if os.path.isfile(str(row.get("QRPath") or qr_img)):
            pq = doc.add_paragraph(); pq.alignment=WD_ALIGN_PARAGRAPH.RIGHT
            pq.add_run().add_picture(str(row.get("QRPath") or qr_img), width=Mm(30))

        # Deadline + liên hệ
        doc.add_paragraph("Thời hạn thu:").runs[0].bold=True
        doc.add_paragraph(f"• Các phụ huynh hoàn thành giúp GV trước ngày {row.get('Deadline') or deadline}")
        doc.add_paragraph(f"• Mọi ý kiến phụ huynh vui lòng liên hệ qua số: {row.get('Phone') or phone}")

        # Ngăn cách 2 phiếu / trang
        if i % 2 == 0 and i < len(df)-1:
            divider(doc)                 # kẻ giữa nửa trang
        if i % 2 == 1 and i < len(df)-1:
            doc.add_page_break()         # sang trang mới sau phiếu thứ 2

    doc.save(out_docx)
    print(f"✓ Đã tạo: {out_docx}")

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Xuất .docx (2 hóa đơn / trang A4).")
    ap.add_argument("--csv", required=True)
    ap.add_argument("--out", default="invoices_v2.docx")
    ap.add_argument("--qr", default="QR.jpg")
    ap.add_argument("--title", default="THÔNG BÁO THU TIỀN HỌC TIẾNG ANH")
    ap.add_argument("--subtitle", default="")
    ap.add_argument("--bank-name", dest="bank_name", default="Vietcombank")
    ap.add_argument("--bank-acc", dest="bank_acc", default="1013275514")
    ap.add_argument("--phone", default="0366.86.5754")
    ap.add_argument("--deadline", default="1/9/2025")
    ap.add_argument("--font", default="Arial")
    args = ap.parse_args()
    build(args.csv, args.out, args.qr, args.title, args.subtitle,
          args.bank_name, args.bank_acc, args.phone, args.deadline, args.font)
