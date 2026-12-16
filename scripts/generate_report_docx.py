r"""
scripts/generate_report_docx.py
-------------------------------
Tạo báo cáo đồ án chi tiết định dạng Microsoft Word (.docx) tuân thủ đúng
Mẫu báo cáo Đồ án môn học của Trường Đại học Sư phạm - Đại học Đà Nẵng, Khoa Tin học:
  - Font chữ: Times New Roman, cỡ chữ 13pt, giãn dòng 1.35, căn đều hai bên
  - Lề trang: Top 3 cm, Bottom 2 cm, Left 3 cm, Right 2 cm
  - Trang bìa 1 trang có khung viền chuẩn quy định
  - Cấu trúc đúng mẫu:
      MỤC LỤC
      MỞ ĐẦU (không quá 1 trang)
      CHƯƠNG 1: CƠ SỞ LÝ THUYẾT (1.1 -> 1.1.1..., 1.2 -> 1.2.1..., ...)
      CHƯƠNG 2: PHÁT BIỂU VẤN ĐỀ (2.1 -> 2.1.1..., 2.2 -> 2.2.1..., ...)
      CHƯƠNG 3: KẾT QUẢ VÀ ỨNG DỤNG (3.1 -> 3.1.1..., 3.2 -> 3.2.1..., ...)
      KẾT LUẬN
      TÀI LIỆU THAM KHẢO
      PHỤ LỤC (Hướng dẫn cài đặt & Chương trình minh họa 1..4)
  - Nhúng toàn bộ 9 biểu đồ thực nghiệm từ data/reports/ và số liệu thực tế từ models/metrics.json

Chạy: .\venv\Scripts\python.exe scripts/generate_report_docx.py
"""

import os
import json

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

import pandas as pd
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPORTS_DIR = os.path.join(BASE_DIR, "data", "reports")
MODELS_DIR = os.path.join(BASE_DIR, "models")
DOCS_DIR = os.path.join(BASE_DIR, "docs")
LOGO_PATH = os.path.join(DOCS_DIR, "logo_ued.png")
OUTPUT_DOCX = os.path.join(DOCS_DIR, "BAO_CAO_DO_AN.docx")


def set_run_font(run, name="Times New Roman", size=13, bold=False, italic=False, color=None):
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)
    rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    else:
        run.font.color.rgb = RGBColor(0, 0, 0)


def configure_styles(doc):
    """Định dạng chuẩn Times New Roman 13pt màu đen cho toàn bộ Normal và Heading 1..3."""
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor(0, 0, 0)

    for lvl, sz, before, after, italic in [
        (1, 15, 12, 10, False),
        (2, 13, 10, 4, False),
        (3, 13, 6, 3, False),
    ]:
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Times New Roman"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.italic = italic
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.line_spacing = 1.35
        st.paragraph_format.keep_with_next = True


def add_p(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT, size=13,
          bold=False, italic=False, space_before=0, space_after=6,
          line_spacing=1.35, first_indent_cm=1.0, color=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if first_indent_cm and align == WD_ALIGN_PARAGRAPH.LEFT:
        pf.first_line_indent = Cm(first_indent_cm)
    if text:
        r = p.add_run(text)
        set_run_font(r, size=size, bold=bold, italic=italic, color=color)
    return p


def add_formula(doc, formula_text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.25
    r = p.add_run(formula_text)
    set_run_font(r, size=13, bold=True, italic=False)
    return p


def add_bullet(doc, text, bold_prefix=""):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.left_indent = Cm(0.5)
    pf.space_before = Pt(0)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.35
    r_dash = p.add_run("- ")
    set_run_font(r_dash, size=13, bold=False, italic=False)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        set_run_font(rb, size=13, bold=True, italic=False)
    r = p.add_run(text)
    set_run_font(r, size=13, bold=False, italic=False)
    return p


def add_chapter(doc, label_and_title, center=True):
    """Thêm tiêu đề cấp Chương / Mở đầu / Kết luận / Tài liệu tham khảo / Phụ lục (Heading 1)."""
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(label_and_title)
    set_run_font(r, size=15, bold=True, italic=False)
    return p


def add_h2(doc, title):
    """Thêm mục cấp 2: 1.1, 1.2, 2.1... (Heading 2)."""
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(title)
    set_run_font(r, size=13, bold=True, italic=False)
    return p


def add_h3(doc, title):
    """Thêm mục cấp 3: 1.1.1, 1.1.2... (Heading 3)."""
    p = doc.add_paragraph(style="Heading 3")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(title)
    set_run_font(r, size=13, bold=True, italic=False)
    return p


def add_table_styled(doc, caption, headers, rows, col_widths=None, left_cols=(0,)):
    if caption:
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(3)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        set_run_font(rc, size=12, bold=True)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = table.rows[0].cells
    for j, h in enumerate(headers):
        hdr_cells[j].text = ""
        p = hdr_cells[j].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(h)
        set_run_font(r, size=12, bold=True)
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="E8EEF5"/>')
        hdr_cells[j]._tc.get_or_add_tcPr().append(shading)

    for i, row in enumerate(rows):
        cells = table.rows[i + 1].cells
        for j, val in enumerate(row):
            cells[j].text = ""
            p = cells[j].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_cols else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.2
            r = p.add_run(str(val))
            set_run_font(r, size=12)

    if col_widths:
        for row in table.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Cm(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return table


def add_figure(doc, filename, caption, width_cm=13.8):
    img_path = os.path.join(REPORTS_DIR, filename)
    if not os.path.exists(img_path):
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    set_run_font(rc, size=12, italic=False)


def add_code_block(doc, code_text):
    for chunk in code_text.splitlines():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.left_indent = Cm(0.4)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.08
        r = p.add_run(chunk if chunk else " ")
        r.font.name = "Consolas"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(20, 20, 20)
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F6F8"/>')
        p._p.get_or_add_pPr().append(shd)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(6)


def set_cover_border(section):
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        '<w:top w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:left w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '<w:right w:val="single" w:sz="12" w:space="24" w:color="000000"/>'
        '</w:pgBorders>'
    )
    sectPr.append(pgBorders)


def clear_section_border(section):
    sectPr = section._sectPr
    for child in list(sectPr):
        if child.tag.endswith("pgBorders"):
            sectPr.remove(child)


def add_page_number_footer(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("Trang ")
    set_run_font(r1, size=11)

    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    r_pg = p.add_run()
    set_run_font(r_pg, size=11)
    r_pg._r.append(fldChar1)
    r_pg._r.append(instrText)
    r_pg._r.append(fldChar2)
    r_pg._r.append(fldChar3)


def add_toc_with_preview(doc, toc_entries):
    """
    Chèn trường TOC tự động của Word kèm danh sách hiển thị sẵn giữa separate và end,
    để khi mở file đã thấy đầy đủ mục lục và nhấn F9 sẽ tự động điền số trang chính xác.
    """
    first_p = doc.add_paragraph()
    first_p.paragraph_format.space_after = Pt(2)
    r_begin = first_p.add_run()
    r_begin._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))
    r_begin._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls("w")))
    r_begin._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))

    for idx, (lvl, title) in enumerate(toc_entries):
        p = first_p if idx == 0 else doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.left_indent = Cm((lvl - 1) * 0.75)
        pf.space_before = Pt(3 if lvl == 1 else 1)
        pf.space_after = Pt(2 if lvl == 1 else 1)
        pf.line_spacing = 1.2
        r = p.add_run(title)
        set_run_font(r, size=13 if lvl == 1 else 12.5, bold=(lvl == 1), italic=False)

    end_p = doc.add_paragraph()
    end_p.paragraph_format.space_after = Pt(4)
    r_end = end_p.add_run()
    r_end._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def build_report():
    with open(os.path.join(MODELS_DIR, "metrics.json"), encoding="utf-8") as f:
        metrics = json.load(f)

    exp_df = pd.read_csv(os.path.join(REPORTS_DIR, "experiment_results.csv"))

    tm = metrics["test_metrics"]
    pc = metrics["per_class"]
    ds = metrics["dataset"]
    bp = metrics["best_params"]
    vm = metrics["val_metrics"]
    mi = metrics["model_info"]
    cm = metrics["confusion_matrix"]

    doc = Document()
    configure_styles(doc)

    # ═══════════════════════════════════════════════════════════════════════
    # TRANG BÌA (Section 0 - đúng 1 trang, có khung viền)
    # ═══════════════════════════════════════════════════════════════════════
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(3.0)
    sec0.bottom_margin = Cm(2.0)
    sec0.left_margin = Cm(3.0)
    sec0.right_margin = Cm(2.0)
    set_cover_border(sec0)

    add_p(doc, "ĐẠI HỌC ĐÀ NẴNG", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, space_after=2, first_indent_cm=0)
    add_p(doc, "TRƯỜNG ĐẠI HỌC SƯ PHẠM", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, space_after=2, first_indent_cm=0)
    add_p(doc, "KHOA TIN HỌC", align=WD_ALIGN_PARAGRAPH.CENTER, size=15, bold=True, space_after=2, first_indent_cm=0)
    add_p(doc, "---", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, space_after=10, first_indent_cm=0)

    if os.path.exists(LOGO_PATH):
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(2)
        p_logo.paragraph_format.space_after = Pt(12)
        p_logo.add_run().add_picture(LOGO_PATH, width=Cm(3.4))

    add_p(doc, "ĐỒ ÁN MÔN HỌC", align=WD_ALIGN_PARAGRAPH.CENTER, size=20, bold=True, space_before=6, space_after=16, first_indent_cm=0)
    add_p(doc, "ĐỀ TÀI", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, space_after=8, first_indent_cm=0)
    add_p(
        doc,
        "XÂY DỰNG HỆ THỐNG PHÁT HIỆN TIN TỨC GIẢ TIẾNG VIỆT\n"
        "SỬ DỤNG THUẬT TOÁN TF-IDF KẾT HỢP MULTINOMIAL NAIVE BAYES",
        align=WD_ALIGN_PARAGRAPH.CENTER, size=16, bold=True, space_after=30, line_spacing=1.3, first_indent_cm=0
    )

    p_info = doc.add_paragraph()
    p_info.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_info.paragraph_format.left_indent = Cm(3.2)
    p_info.paragraph_format.line_spacing = 1.45
    p_info.paragraph_format.space_after = Pt(42)
    for idx_line, (lbl, val) in enumerate([
        ("Sinh viên thực hiện: ", "Nguyễn Đình Minh Đạt"),
        ("Lớp: ", "24CNTT2"),
        ("Giảng viên hướng dẫn: ", "Lê Thị Thanh Bình"),
    ]):
        r1 = p_info.add_run(lbl)
        set_run_font(r1, size=14, bold=True)
        suffix = "\n" if idx_line < 2 else ""
        r2 = p_info.add_run(val + suffix)
        set_run_font(r2, size=14, bold=False)

    add_p(doc, "Đà Nẵng – 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=False, space_before=18, space_after=0, first_indent_cm=0)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 1: NỘI DUNG BÁO CÁO (Bỏ khung viền bìa, đánh số trang footer)
    # ═══════════════════════════════════════════════════════════════════════
    sec1 = doc.add_section()
    sec1.page_width = Cm(21.0)
    sec1.page_height = Cm(29.7)
    sec1.top_margin = Cm(3.0)
    sec1.bottom_margin = Cm(2.0)
    sec1.left_margin = Cm(3.0)
    sec1.right_margin = Cm(2.0)
    clear_section_border(sec1)
    add_page_number_footer(sec1)

    # ── MỤC LỤC ──
    add_p(doc, "MỤC LỤC", align=WD_ALIGN_PARAGRAPH.CENTER, size=15, bold=True, space_after=10, first_indent_cm=0)
    toc_preview = [
        (1, "MỞ ĐẦU"),
        (1, "CHƯƠNG 1  CƠ SỞ LÝ THUYẾT"),
        (2, "1.1 TỔNG QUAN VỀ TIN TỨC GIẢ VÀ BÀI TOÁN PHÁT HIỆN TIN GIẢ TỰ ĐỘNG"),
        (3, "1.1.1 Khái niệm, đặc điểm và phân loại tin tức giả trên không gian mạng"),
        (3, "1.1.2 Thực trạng tin tức giả tiếng Việt và thách thức trong kiểm chứng tự động"),
        (3, "1.1.3 Mô hình hóa bài toán dưới góc độ Học máy có giám sát"),
        (2, "1.2 XỬ LÝ NGÔN NGỮ TỰ NHIÊN ĐỐI VỚI VĂN BẢN TIẾNG VIỆT"),
        (3, "1.2.1 Đặc thù ngôn ngữ học của tiếng Việt"),
        (3, "1.2.2 Bài toán tách từ tiếng Việt (Word Segmentation) và thư viện Underthesea"),
        (3, "1.2.3 Chuẩn hóa bảng mã Unicode NFC và bảo toàn từ phủ định"),
        (2, "1.3 PHƯƠNG PHÁP BIỂU DIỄN VĂN BẢN VÀ TRÍCH XUẤT ĐẶC TRƯNG TF-IDF"),
        (3, "1.3.1 Mô hình Túi từ (Bag-of-Words) và mô hình N-gram"),
        (3, "1.3.2 Cơ sở toán học của TF, IDF, Sublinear TF và chuẩn hóa L2"),
        (3, "1.3.3 Ví dụ minh họa tính toán từng bước vector TF-IDF tiếng Việt"),
        (2, "1.4 THUẬT TOÁN PHÂN LOẠI MULTINOMIAL NAIVE BAYES"),
        (3, "1.4.1 Định lý Bayes và giả định độc lập có điều kiện"),
        (3, "1.4.2 Mô hình phân phối đa thức và kỹ thuật làm mịn Laplace/Lidstone"),
        (3, "1.4.3 Huấn luyện và suy luận trong không gian Log-Probability"),
        (2, "1.5 CÁC ĐỘ ĐO ĐÁNH GIÁ HIỆU NĂNG MÔ HÌNH PHÂN LOẠI"),
        (3, "1.5.1 Ma trận nhầm lẫn (Confusion Matrix)"),
        (3, "1.5.2 Accuracy, Precision, Recall, F1-score và tiêu chí F1-macro"),
        (1, "CHƯƠNG 2  PHÁT BIỂU VẤN ĐỀ"),
        (2, "2.1 PHÁT BIỂU BÀI TOÁN VÀ YÊU CẦU KỸ THUẬT"),
        (3, "2.1.1 Đặc tả đầu vào, đầu ra và mục tiêu hệ thống"),
        (3, "2.1.2 Ràng buộc kỹ thuật và nguyên tắc chống rò rỉ dữ liệu (Data Leakage)"),
        (2, "2.2 KHẢO SÁT VÀ KHÁM PHÁ BỘ DỮ LIỆU ViFN V2 (EDA)"),
        (3, "2.2.1 Nguồn gốc, cấu trúc và phân bố nhãn ban đầu"),
        (3, "2.2.2 Thống kê đặc trưng độ dài văn bản theo từng lớp"),
        (3, "2.2.3 Phát hiện dữ liệu trùng lặp nội bộ và rò rỉ dữ liệu chéo"),
        (2, "2.3 THIẾT KẾ QUY TRÌNH TIỀN XỬ LÝ VÀ PHÂN CHIA TẬP DỮ LIỆU"),
        (3, "2.3.1 Thuật toán tiền xử lý 7 bước thống nhất trong src/preprocess.py"),
        (3, "2.3.2 Kết quả khử trùng lặp, phân tích độ lệch lớp và chia tập 70/15/15"),
        (2, "2.4 THIẾT KẾ QUY TRÌNH HUẤN LUYỆN VÀ KIẾN TRÚC HỆ THỐNG"),
        (3, "2.4.1 Không gian lưới 90 cấu hình tham số và thuật toán Grid Search"),
        (3, "2.4.2 Kiến trúc tách biệt luồng huấn luyện Offline và suy luận Web Flask"),
        (1, "CHƯƠNG 3  KẾT QUẢ VÀ ỨNG DỤNG"),
        (2, "3.1 KẾT QUẢ THỰC NGHIỆM HUẤN LUYỆN VÀ TỐI ƯU THAM SỐ"),
        (3, "3.1.1 Kết quả tìm kiếm lưới 90 cấu hình trên tập Validation"),
        (3, "3.1.2 Phân tích sâu ảnh hưởng của alpha, min_df, ngram_range và max_features"),
        (2, "3.2 KẾT QUẢ ĐÁNH GIÁ ĐỘC LẬP TRÊN TẬP KIỂM TRA (TEST SET)"),
        (3, "3.2.1 Đánh giá tổng quan và đánh giá chi tiết theo từng lớp"),
        (3, "3.2.2 Phân tích từ vựng đặc trưng học được và nguyên nhân dự đoán sai"),
        (2, "3.3 XÂY DỰNG ỨNG DỤNG WEB PHÂN TÍCH TIN TỨC VÀ KIỂM THỬ"),
        (3, "3.3.1 Thiết kế giao diện Web Flask, API /analyze và giải thích từ khóa TF-IDF"),
        (3, "3.3.2 Thực nghiệm kiểm tra trên bộ 10 mẫu tin thực tế"),
        (3, "3.3.3 Kiểm thử phần mềm tự động với Pytest (17 Test Cases)"),
        (1, "KẾT LUẬN"),
        (1, "TÀI LIỆU THAM KHẢO"),
        (1, "PHỤ LỤC"),
        (2, "Chương trình minh họa 1. Module tiền xử lý văn bản tiếng Việt (src/preprocess.py)"),
        (2, "Chương trình minh họa 2. Module huấn luyện và tối ưu Grid Search (src/train.py)"),
        (2, "Chương trình minh họa 3. Module suy luận và giải thích từ khóa (src/predict.py)"),
        (2, "Chương trình minh họa 4. Backend Flask phục vụ giao diện phân tích (app/routes.py)"),
    ]
    add_toc_with_preview(doc, toc_preview)
    add_p(
        doc,
        "(Hướng dẫn cập nhật số trang tự động trong Word: Nhấn chuột phải vào vùng Mục lục → chọn Update Field → Update entire table, hoặc nhấn Ctrl + A rồi nhấn phím F9.)",
        align=WD_ALIGN_PARAGRAPH.LEFT, size=11, italic=False, color=RGBColor(90, 90, 90), first_indent_cm=0
    )
    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # MỞ ĐẦU (Đúng quy định mẫu: ngắn gọn, súc tích, KHÔNG QUÁ 1 TRANG)
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "MỞ ĐẦU")
    add_p(
        doc,
        "Trong kỷ nguyên chuyển đổi số, mạng xã hội và các nền tảng truyền thông trực tuyến đã trở thành kênh tiếp nhận tin tức chủ đạo của người dân. "
        "Tuy nhiên, tốc độ lan truyền nhanh chóng cùng khả năng đăng tải tự do cũng kéo theo sự gia tăng mạnh mẽ của tin tức giả (Fake News), "
        "tin sai sự thật và nội dung giật tít câu tương tác, gây ảnh hưởng tiêu cực đến nhận thức cộng đồng, uy tín tổ chức và trật tự xã hội. "
        "Đối với tiếng Việt, việc xây dựng công cụ hỗ trợ sàng lọc tin giả tự động có tốc độ phản hồi nhanh, nhẹ và có khả năng giải thích rõ ràng là bài toán mang ý nghĩa khoa học và thực tiễn thiết thực."
    )
    add_p(
        doc,
        "Mục tiêu của đồ án là nghiên cứu và xây dựng hoàn chỉnh hệ thống tự động phân loại tin tức tiếng Việt thành hai lớp Tin thật (nhãn 0) và Tin giả (nhãn 1) "
        "dựa trên sự kết hợp giữa phương pháp trích xuất đặc trưng văn bản TF-IDF (Term Frequency – Inverse Document Frequency) và thuật toán phân loại xác suất Multinomial Naive Bayes. "
        "Đồ án tập trung giải quyết bài toán bằng thuật toán Học máy truyền thống chuẩn mực, kiểm soát nghiêm ngặt hiện tượng rò rỉ dữ liệu (Data Leakage), "
        "đồng thời triển khai mô hình thành ứng dụng Web trực quan trên nền tảng Flask."
    )
    add_p(
        doc,
        f"Kết quả đạt được của đồ án bao gồm: (1) Khảo sát bộ dữ liệu ViFN V2 ({ds['total_raw']:,} mẫu gốc), phát hiện và xử lý triệt để 608 mẫu trùng lặp (trong đó có 156 mẫu rò rỉ giữa các tập gốc), "
        f"xây dựng tập dữ liệu sạch gồm {ds['total_clean']:,} mẫu độc lập chia theo tỷ lệ chuẩn 70% Train – 15% Validation – 15% Test; "
        f"(2) Thử nghiệm Grid Search trên 90 cấu hình tham số, tìm ra mô hình tối ưu đạt F1-macro {vm['f1_macro']:.4f} trên tập Validation và đạt Accuracy {tm['accuracy']*100:.2f}%, "
        f"Precision (macro) {tm['precision']:.4f}, F1-macro {tm['f1_macro']:.4f} trên tập Test độc lập ({ds['test_size']} mẫu), trong đó Precision lớp Tin giả đạt {pc['1']['precision']*100:.2f}%; "
        "(3) Xây dựng hoàn chỉnh ứng dụng Web phân tích tin tức kèm giải thích trọng số từ khóa TF-IDF và vượt qua 17/17 kịch bản kiểm thử tự động bằng Pytest."
    )
    add_p(
        doc,
        "Ngoài phần Mở đầu, Kết luận, Tài liệu tham khảo và Phụ lục, nội dung chính của báo cáo được tổ chức thành 3 chương: "
        "Chương 1 trình bày cơ sở lý thuyết về tin tức giả, xử lý ngôn ngữ tự nhiên tiếng Việt, phương pháp TF-IDF, thuật toán Multinomial Naive Bayes và các độ đo đánh giá; "
        "Chương 2 phát biểu bài toán, phân tích khám phá dữ liệu ViFN V2, thiết kế quy trình tiền xử lý 7 bước, phân chia dữ liệu chống rò rỉ và kiến trúc hệ thống; "
        "Chương 3 trình bày chi tiết kết quả thực nghiệm 90 cấu hình, phân tích lỗi trên tập Test, ứng dụng Web Flask và kết quả kiểm thử phần mềm."
    )
    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # CHƯƠNG 1: CƠ SỞ LÝ THUYẾT
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "CHƯƠNG 1  CƠ SỞ LÝ THUYẾT")

    add_h2(doc, "1.1 TỔNG QUAN VỀ TIN TỨC GIẢ VÀ BÀI TOÁN PHÁT HIỆN TIN GIẢ TỰ ĐỘNG")

    add_h3(doc, "1.1.1 Khái niệm, đặc điểm và phân loại tin tức giả trên không gian mạng")
    add_p(
        doc,
        "Trong lĩnh vực truyền thông số và khai phá dữ liệu văn bản, tin tức giả (Fake News) được định nghĩa là những nội dung được trình bày dưới hình thức tin tức "
        "nhưng chứa thông tin sai sự thật một cách có chủ đích và có thể kiểm chứng là sai, được tạo ra nhằm đánh lừa người đọc để trục lợi kinh tế (quảng cáo, câu lượt xem), "
        "thao túng tâm lý đám đông hoặc gây tổn hại uy tín cá nhân, tổ chức [6]. Khác với sai sót báo chí vô ý (nhầm lẫn số liệu và sau đó đính chính công khai), "
        "tin tức giả thường được thiết kế có chủ ý để kích thích cảm xúc mạnh như phẫn nộ, sợ hãi, hiếu kỳ hoặc thương cảm quá mức."
    )
    add_p(
        doc,
        "Xét về mặt hình thái ngôn ngữ và mục đích phát tán trên mạng xã hội, các nội dung tin giả thường xuất hiện dưới bốn nhóm phổ biến:"
    )
    add_bullet(doc, "Nội dung hoàn toàn hư cấu, không có bất kỳ cơ sở thực tế nào, thường dựng lên các câu chuyện gia đình éo le, bí mật động trời hoặc sự kiện kỳ lạ để thu hút bình luận và chia sẻ.", "Tin bịa đặt hoàn toàn (Fabricated Content): ")
    add_bullet(doc, "Sử dụng tiêu đề hoặc lời dẫn phóng đại, giật gân, cắt xén một phần sự thật hoặc bóp méo bối cảnh làm người đọc hiểu sai hoàn toàn bản chất sự việc.", "Tin giật tít sai lệch (Clickbait & Misleading Content): ")
    add_bullet(doc, "Mạo danh nguồn tin báo chí chính thống, chuyên gia hoặc người nổi tiếng để tăng độ tin cậy giả tạo cho thông tin chưa kiểm chứng.", "Tin mạo danh nguồn (Imposter Content): ")
    add_bullet(doc, "Đặt một hình ảnh hoặc sự kiện có thật trong quá khứ vào một bối cảnh thời gian, địa điểm mới nhằm dẫn dắt dư luận theo hướng sai lệch.", "Tin sai bối cảnh (False Context): ")

    add_h3(doc, "1.1.2 Thực trạng tin tức giả tiếng Việt và thách thức trong kiểm chứng tự động")
    add_p(
        doc,
        "Tại Việt Nam, với hàng chục triệu người dùng mạng xã hội thường xuyên trên Facebook, TikTok, YouTube và Zalo, tin giả lan truyền dưới nhiều biến tướng tinh vi. "
        "Thực tế khảo sát dữ liệu mạng xã hội tiếng Việt cho thấy nhiều trang tin rác sử dụng lối hành văn khẩu ngữ, thiếu dấu chấm câu chuẩn mực, lồng ghép lời kêu gọi tương tác "
        "(như \"xem chi tiết dưới bình luận\", \"nghe mà không ai dám tin\") và thậm chí cố tình viết sai dấu thanh hoặc viết tắt (ví dụ: \"chi tiêt\", \"xot xa\", \"ngươi\", \"clp\") "
        "nhằm vượt qua bộ lọc kiểm duyệt từ khóa tự động của các nền tảng mạng xã hội."
    )
    add_p(
        doc,
        "Việc kiểm chứng thủ công bởi đội ngũ biên tập viên đảm bảo độ chính xác cao nhưng tốn nhiều thời gian và không thể theo kịp tốc độ xuất bản hàng nghìn bài đăng mỗi phút. "
        "Do đó, việc ứng dụng Học máy và Xử lý ngôn ngữ tự nhiên để xây dựng lớp sàng lọc tự động ban đầu đóng vai trò quan trọng giúp cảnh báo sớm cho người đọc trước các nội dung có dấu hiệu bất thường về mặt ngôn từ."
    )

    add_h3(doc, "1.1.3 Mô hình hóa bài toán dưới góc độ Học máy có giám sát")
    add_p(
        doc,
        "Dưới góc độ Học máy có giám sát (Supervised Machine Learning), bài toán phát hiện tin tức giả dựa trên nội dung văn bản được phát biểu hình thức như một bài toán phân loại nhị phân (Binary Text Classification). "
        "Gọi X là không gian toàn bộ các văn bản tin tức tiếng Việt và Y = {0, 1} là tập nhãn phân loại, trong đó y = 0 biểu thị lớp Tin thật (Real News) và y = 1 biểu thị lớp Tin giả (Fake News). "
        "Cho trước tập dữ liệu huấn luyện D = {(d_1, y_1), (d_2, y_2), ..., (d_N, y_N)} với d_i ∈ X và y_i ∈ Y, mục tiêu là xây dựng ánh xạ trích xuất đặc trưng Φ: X → R^M "
        "(biến đổi văn bản thành vector số M chiều bằng TF-IDF) và học hàm phân loại xác suất f_θ: R^M → Y (bằng Multinomial Naive Bayes) sao cho sai số tổng quát hóa trên các văn bản mới chưa từng gặp là nhỏ nhất."
    )

    add_h2(doc, "1.2 XỬ LÝ NGÔN NGỮ TỰ NHIÊN ĐỐI VỚI VĂN BẢN TIẾNG VIỆT")

    add_h3(doc, "1.2.1 Đặc thù ngôn ngữ học của tiếng Việt")
    add_p(
        doc,
        "Tiếng Việt thuộc loại hình ngôn ngữ đơn lập, phân tích tính và có thanh điệu. Khác căn bản với tiếng Anh hay tiếng Pháp — nơi mỗi từ (word) được phân tách trực tiếp bởi khoảng trắng — "
        "trong tiếng Việt, khoảng trắng chỉ dùng để ngăn cách các âm tiết (syllables / tiếng), không phải ranh giới từ vựng. Một từ tiếng Việt có thể là từ đơn một âm tiết (\"tin\", \"báo\", \"nhà\") "
        "hoặc từ ghép, từ láy gồm hai đến bốn âm tiết (\"chính phủ\", \"kiểm chứng\", \"choáng váng\", \"áp thấp nhiệt đới\")."
    )
    add_p(
        doc,
        "Nếu áp dụng trực tiếp bộ tách từ theo khoảng trắng của tiếng Anh cho câu \"Chính phủ thông báo kế hoạch mới\", máy tính sẽ cắt thành các âm tiết rời rạc [\"chính\", \"phủ\", \"thông\", \"báo\", \"kế\", \"hoạch\", \"mới\"]. "
        "Khi đó âm tiết \"báo\" trong \"thông báo\" bị nhập nhằng hoàn toàn với \"tờ báo\" hay \"con báo\", còn âm tiết \"phủ\" bị trộn lẫn giữa \"chính phủ\" và \"che phủ\". "
        "Sự nhập nhằng ranh giới từ này làm giảm đáng kể chất lượng biểu diễn đặc trưng của mô hình phân loại văn bản nếu không có bước tách từ tiếng Việt chuyên biệt."
    )

    add_h3(doc, "1.2.2 Bài toán tách từ tiếng Việt (Word Segmentation) và thư viện Underthesea")
    add_p(
        doc,
        "Tách từ tiếng Việt (Vietnamese Word Segmentation) là quá trình xác định ranh giới từ vựng thực sự trong chuỗi âm tiết và liên kết các âm tiết thuộc cùng một từ ghép bằng ký tự gạch dưới \"_\". "
        "Trong đồ án này, hệ thống sử dụng thư viện mã nguồn mở Underthesea [3] — bộ công cụ NLP tiếng Việt phổ biến được huấn luyện trên kho ngữ liệu tiếng Việt chuẩn bằng mô hình trường ngẫu nhiên có điều kiện (CRF - Conditional Random Fields). "
        "Khi đưa câu văn qua hàm word_tokenize(..., format=\"text\"), các từ ghép được gom nhóm chính xác thành một token duy nhất, ví dụ: \"chính_phủ việt_nam thông_báo kế_hoạch phát_triển kinh_tế mới\", "
        "giúp bộ trích xuất đặc trưng TF-IDF nắm bắt trọn vẹn đơn vị ngữ nghĩa của từ tiếng Việt."
    )

    add_h3(doc, "1.2.3 Chuẩn hóa bảng mã Unicode NFC và bảo toàn từ phủ định")
    add_p(
        doc,
        "Một thách thức kỹ thuật đặc thù khác khi xử lý tiếng Việt trên máy tính là sự tồn tại song song của hai chuẩn biểu diễn Unicode: "
        "chuẩn dựng sẵn NFC (Normalization Form Canonical Composition — mỗi ký tự có dấu như \"ế\" là 1 mã codepoint duy nhất U+1EBF) "
        "và chuẩn tổ hợp NFD (Normalization Form Canonical Decomposition — ký tự \"ế\" được ghép từ chữ \"ê\" cộng dấu sắc rời). "
        "Mặc dù hiển thị trên màn hình giống hệt nhau, hai chuỗi NFC và NFD có dãy byte hoàn toàn khác nhau; nếu không đưa toàn bộ văn bản về chuẩn NFC bằng unicodedata.normalize(\"NFC\", text), "
        "một từ tiếng Việt có thể bị tách thành hai mục từ khác nhau trong từ điển TF-IDF."
    )
    add_p(
        doc,
        "Đặc biệt, trong bài toán phát hiện tin giả, đồ án tuân thủ nguyên tắc bảo toàn ngữ nghĩa: tuyệt đối không xóa dấu tiếng Việt (vì \"tin giả\" khác \"tin gia\", \"bão lũ\" khác \"bao lu\") "
        "và không loại bỏ danh sách từ dừng (stopwords) một cách máy móc. Nhiều bộ stopwords tiếng Việt trên mạng chứa các từ phủ định và tình thái từ như \"không\", \"chưa\", \"chẳng\", \"bị\", \"được\", \"tin_đồn\". "
        "Việc xóa từ \"không\" trong mệnh đề \"Thông tin này không có cơ sở\" sẽ biến câu thành \"Thông tin này có cơ sở\", làm đảo ngược hoàn toàn nhãn ngữ nghĩa của văn bản."
    )

    add_h2(doc, "1.3 PHƯƠNG PHÁP BIỂU DIỄN VĂN BẢN VÀ TRÍCH XUẤT ĐẶC TRƯNG TF-IDF")

    add_h3(doc, "1.3.1 Mô hình Túi từ (Bag-of-Words) và mô hình N-gram")
    add_p(
        doc,
        "Các thuật toán Học máy thống kê không thể tính toán trực tiếp trên chuỗi ký tự thô mà yêu cầu đầu vào là các vector trong không gian số thực có số chiều cố định. "
        "Mô hình Túi từ (Bag-of-Words - BoW) giải quyết vấn đề này bằng cách xây dựng một tập từ điển V = {t_1, t_2, ..., t_{|V|}} gồm toàn bộ các token duy nhất trích xuất từ tập huấn luyện, "
        "sau đó biểu diễn mỗi văn bản d thành một vector thưa (sparse vector) có kích thước |V|. Để mở rộng khả năng ghi nhận trật tự từ cục bộ, kỹ thuật N-gram xét các chuỗi gồm n token liên tiếp nhau: "
        "Unigram (n = 1) xét từng từ độc lập (sau khi đã nối từ ghép bằng Underthesea), còn Bigram (n = 2) xét từng cặp hai từ đi liền nhau (ví dụ: \"không có\", \"bất_ngờ phát_hiện\")."
    )
    add_p(
        doc,
        "Tuy nhiên, nếu chỉ đếm số lần xuất hiện thuần túy (CountVectorizer), các hư từ xuất hiện ở hầu hết mọi văn bản (như \"là\", \"và\", \"của\", \"những\", \"trong\") sẽ có tần suất rất lớn "
        "và lấn át các từ khóa thực sự mang thông tin phân biệt giữa tin thật và tin giả. Phương pháp TF-IDF được đề xuất để khắc phục triệt để hạn chế này [7]."
    )

    add_h3(doc, "1.3.2 Cơ sở toán học của TF, IDF, Sublinear TF và chuẩn hóa L2")
    add_p(
        doc,
        "Phương pháp TF-IDF (Term Frequency – Inverse Document Frequency) xác định mức độ quan trọng của một từ (hoặc n-gram) t đối với văn bản d nằm trong tập văn bản huấn luyện D gồm N văn bản "
        "thông qua tích của hai đại lượng thống kê bổ trợ nhau:"
    )
    add_p(
        doc,
        "1. Tần suất từ dưới tuyến tính (Sublinear Term Frequency - TF): Gọi tf(t, d) là số lần từ t xuất hiện trong văn bản d. "
        "Trong thực tế, một bài báo dài lặp lại một từ 20 lần không có nghĩa là bài báo đó liên quan đến từ đó gấp 20 lần so với một bài ngắn nhắc từ đó 1 lần. "
        "Do đó, đồ án sử dụng biến thể làm mịn logarit (sublinear_tf = True trong Scikit-learn [2]):"
    )
    add_formula(doc, "TF_sublinear(t, d) = 1 + ln(tf(t, d))   nếu tf(t, d) > 0 ;   ngược lại = 0")
    add_p(
        doc,
        "2. Nghịch đảo tần suất văn bản (Inverse Document Frequency - IDF): Gọi df(t) là số lượng văn bản trong tập huấn luyện D có chứa từ t. "
        "Để tránh phép chia cho 0 và đảm bảo những từ xuất hiện trong toàn bộ N văn bản không bị triệt tiêu hoàn toàn về 0, Scikit-learn sử dụng công thức IDF có làm mịn:"
    )
    add_formula(doc, "IDF(t) = ln((1 + N) / (1 + df(t))) + 1")
    add_p(
        doc,
        "3. Trọng số TF-IDF và chuẩn hóa L2 (Euclidean Normalization): Trọng số thô của từ t trong văn bản d là w_raw(t, d) = TF_sublinear(t, d) × IDF(t). "
        "Sau cùng, để loại bỏ sự thiên lệch giữa bài báo dài (nhiều từ) và bài báo ngắn (ít từ), vector đặc trưng của mỗi văn bản d được chuẩn hóa theo chuẩn L2 sao cho độ dài hình học của mọi vector văn bản đều bằng 1:"
    )
    add_formula(doc, "w(t_i, d) = w_raw(t_i, d) / sqrt( ∑_{k=1..|V|} [w_raw(t_k, d)]^2 )")

    add_h3(doc, "1.3.3 Ví dụ minh họa tính toán từng bước vector TF-IDF tiếng Việt")
    add_p(
        doc,
        "Để làm rõ bản chất toán học của thuật toán, xét một tập huấn luyện thu nhỏ gồm N = 3 văn bản đã qua tách từ Underthesea: "
        "d_1 = \"cảnh_sát thông_báo kết_quả là thông_báo đúng\" (Tin thật); "
        "d_2 = \"tin_đồn thất_thiệt là thông_tin sai\" (Tin giả); "
        "d_3 = \"cảnh_sát bác_bỏ tin_đồn là bịa_đặt\" (Tin thật). "
        "Xét hai từ tiêu biểu trong văn bản d_1 là hư từ phổ biến t_A = \"là\" và danh từ đặc trưng t_B = \"thông_báo\":"
    )
    add_bullet(doc, "Từ \"là\" xuất hiện 1 lần trong d_1 nên TF_sublinear(\"là\", d_1) = 1 + ln(1) = 1,000. Từ \"là\" xuất hiện ở cả 3/3 văn bản (df = 3) nên IDF(\"là\") = ln((1+3)/(1+3)) + 1 = ln(1) + 1 = 1,000. Suy ra trọng số thô w_raw(\"là\", d_1) = 1,000 × 1,000 = 1,000.", "Đối với hư từ t_A = \"là\": ")
    add_bullet(doc, "Từ \"thông_báo\" xuất hiện 2 lần trong d_1 nên TF_sublinear(\"thông_báo\", d_1) = 1 + ln(2) ≈ 1,693. Từ \"thông_báo\" chỉ xuất hiện ở 1/3 văn bản (df = 1) nên IDF(\"thông_báo\") = ln((1+3)/(1+1)) + 1 = ln(2) + 1 ≈ 1,693. Suy ra trọng số thô w_raw(\"thông_báo\", d_1) = 1,693 × 1,693 ≈ 2,866.", "Đối với từ khóa t_B = \"thông_báo\": ")
    add_p(
        doc,
        "Như vậy, nhờ cơ chế kết hợp TF dưới tuyến tính và IDF, từ khóa đặc trưng \"thông_báo\" nhận trọng số cao gấp gần 2,87 lần so với hư từ phổ biến \"là\", "
        "giúp bộ phân loại ở giai đoạn sau tập trung đúng vào các từ mang giá trị phân biệt lớp."
    )

    add_h2(doc, "1.4 THUẬT TOÁN PHÂN LOẠI MULTINOMIAL NAIVE BAYES")

    add_h3(doc, "1.4.1 Định lý Bayes và giả định độc lập có điều kiện")
    add_p(
        doc,
        "Multinomial Naive Bayes (MNB) là thuật toán phân loại học máy sinh (Generative Classifier) dựa trên định lý xác suất Bayes, "
        "được chứng minh có hiệu quả vượt trội về cả độ chính xác lẫn tốc độ tính toán trên các bài toán phân loại văn bản nhiều chiều [8]. "
        "Với một văn bản d được biểu diễn bởi vector đặc trưng w = (w_1, w_2, ..., w_{|V|}) và tập lớp C = {0, 1}, xác suất hậu nghiệm để văn bản d thuộc lớp c ∈ C được xác định theo định lý Bayes:"
    )
    add_formula(doc, "P(c | d) = [ P(c) × P(d | c) ] / P(d)")
    add_p(
        doc,
        "Vì mẫu số P(d) là hằng số giống nhau đối với cả lớp c = 0 và c = 1 khi xét cùng một văn bản đầu vào d, quy tắc phân loại MAP (Maximum A Posteriori) chỉ cần tìm lớp c tối đa hóa tử số P(c) × P(d | c). "
        "Để việc ước lượng phân phối đồng thời P(d | c) = P(w_1, w_2, ..., w_{|V|} | c) khả thi trên không gian hàng nghìn từ vựng mà không cần lượng dữ liệu khổng lồ theo hàm mũ, "
        "thuật toán đưa ra giả định \"ngây thơ\" (Naive Assumption): các từ trong văn bản xuất hiện độc lập có điều kiện với nhau khi đã biết nhãn lớp c."
    )

    add_h3(doc, "1.4.2 Mô hình phân phối đa thức và kỹ thuật làm mịn Laplace/Lidstone")
    add_p(
        doc,
        "Trong mô hình đa thức (Multinomial Model), khả năng sinh văn bản d từ lớp c tỷ lệ thuận với tích lũy thừa các xác suất xuất hiện từ P(t_i | c) theo trọng số đặc trưng w_i (trong triển khai thực tế của Scikit-learn, MNB mở rộng tự nhiên cho các trọng số thực không âm TF-IDF [2]):"
    )
    add_formula(doc, "P(c | d) ∝ P(c) × ∏_{i=1..|V|} [ P(t_i | c) ]^{w_i}")
    add_p(
        doc,
        "Hai nhóm tham số của mô hình được học trực tiếp từ tập huấn luyện như sau:"
    )
    add_p(
        doc,
        "1. Xác suất tiên nghiệm của lớp (Class Prior): P(c) = N_c / N_train, trong đó N_c là số mẫu văn bản thuộc lớp c và N_train là tổng số mẫu của tập huấn luyện."
    )
    add_p(
        doc,
        "2. Xác suất có điều kiện của từ theo lớp kèm làm mịn Lidstone/Laplace: Gọi W_{c, i} = ∑_{d ∈ D_c} w(t_i, d) là tổng trọng số TF-IDF của từ t_i trong toàn bộ các văn bản huấn luyện thuộc lớp c, "
        "và W_c = ∑_{k=1..|V|} W_{c, k} là tổng trọng số của mọi từ trong từ điển ở lớp c. Nếu một từ t_i xuất hiện ở lớp Tin thật nhưng chưa từng xuất hiện ở lớp Tin giả trong tập Train (W_{1, i} = 0), "
        "ước lượng tần suất thông thường sẽ cho P(t_i | c=1) = 0, kéo toàn bộ tích xác suất của lớp Tin giả về 0 bất chấp mọi từ khác trong bài. "
        "Để khắc phục hiện tượng xác suất không (Zero-Probability Problem), tham số làm mịn α > 0 (Laplace smoothing khi α = 1, Lidstone smoothing khi 0 < α < 1) được cộng vào tử số:"
    )
    add_formula(doc, "P(t_i | c) = ( W_{c, i} + α ) / ( W_c + α × |V| )")
    add_p(
        doc,
        "Việc lựa chọn giá trị α phù hợp đóng vai trò điều chuẩn (regularization) cực kỳ quan trọng: α quá nhỏ dễ gây quá khớp (overfitting) vào các từ hiếm trong tập Train, "
        "ngược lại α quá lớn sẽ kéo mọi xác suất P(t_i | c) tiến gần về phân phối đều 1/|V|, làm mờ nhạt đặc trưng của lớp thiểu số."
    )

    add_h3(doc, "1.4.3 Huấn luyện và suy luận trong không gian Log-Probability")
    add_p(
        doc,
        "Trên máy tính số thực dấu phẩy động (IEEE 754 floating-point), mỗi xác suất P(t_i | c) là một số rất nhỏ (ví dụ ~10^{-4}). "
        "Khi nhân liên tiếp hàng trăm xác suất nhỏ trong một bài báo dài, kết quả sẽ nhỏ hơn ngưỡng biểu diễn tối thiểu của kiểu float64 (~2,2 × 10^{-308}) và bị làm tròn về 0 — "
        "gây ra lỗi tràn số dưới (Numerical Underflow). Do hàm logarit tự nhiên ln(x) là hàm đồng biến nghiêm ngặt trên (0, +∞), thuật toán chuyển toàn bộ phép nhân sang phép cộng tuyến tính trong không gian logarit:"
    )
    add_formula(doc, "score(c, d) = ln P(c) + ∑_{i=1..|V|} w_i × ln P(t_i | c)")
    add_p(
        doc,
        "Nhãn dự đoán là lớp đạt điểm logarit cao nhất: y_hat = argmax_{c ∈ {0, 1}} score(c, d). "
        "Để trả về xác suất dự đoán trực quan trong đoạn [0, 1] cho giao diện người dùng (hàm predict_proba), hệ thống áp dụng phép biến đổi chuẩn hóa Log-Sum-Exp an toàn số học: "
        "P(c | d) = exp(score(c, d) - M) / ∑_{k ∈ {0,1}} exp(score(k, d) - M), với M = max_{k} score(k, d). "
        "Nhờ cấu trúc cộng tuyến tính trên ma trận thưa (sparse matrix dot product), độ phức tạp thời gian huấn luyện chỉ là O(N_train × L_avg) và suy luận cho một bài viết mới chỉ là O(L_doc), đạt tốc độ phản hồi tức thì tính bằng mili-giây."
    )

    add_h2(doc, "1.5 CÁC ĐỘ ĐO ĐÁNH GIÁ HIỆU NĂNG MÔ HÌNH PHÂN LOẠI")

    add_h3(doc, "1.5.1 Ma trận nhầm lẫn (Confusion Matrix)")
    add_p(
        doc,
        "Trong bài toán phát hiện tin giả với quy ước lớp 0 là Tin thật (Negative) và lớp 1 là Tin giả (Positive), kết quả dự đoán trên tập kiểm tra được tổng hợp vào Ma trận nhầm lẫn kích thước 2 × 2 gồm bốn thành phần cơ sở:"
    )
    add_table_styled(
        doc,
        "Bảng 1.1: Cấu trúc Ma trận nhầm lẫn (Confusion Matrix) cho bài toán phát hiện tin giả",
        ["Nhãn thực tế \\ Nhãn dự đoán", "Dự đoán: Tin thật (0)", "Dự đoán: Tin giả (1)"],
        [
            ["Thực tế: Tin thật (0)", "TN (True Negative): Tin thật được nhận diện đúng là Tin thật", "FP (False Positive): Tin thật bị cảnh báo nhầm thành Tin giả"],
            ["Thực tế: Tin giả (1)", "FN (False Negative): Tin giả bị bỏ lọt, đoán nhầm là Tin thật", "TP (True Positive): Tin giả được phát hiện chính xác là Tin giả"],
        ],
        col_widths=[4.6, 5.7, 5.7],
        left_cols=(0, 1, 2)
    )

    add_h3(doc, "1.5.2 Accuracy, Precision, Recall, F1-score và tiêu chí F1-macro")
    add_p(
        doc,
        "Từ bốn đại lượng trong Ma trận nhầm lẫn, hệ thống đánh giá mô hình toàn diện qua năm chỉ số chuẩn:"
    )
    add_bullet(doc, "Accuracy = (TP + TN) / (TP + TN + FP + FN). Đo tỷ lệ phân loại đúng tổng thể trên toàn tập dữ liệu. Tuy nhiên, khi dữ liệu mất cân bằng lớp (ví dụ 70% Tin thật, 30% Tin giả), một mô hình đoán tất cả đều là Tin thật vẫn đạt Accuracy 70% dù không bắt được tin giả nào.", "Độ chính xác tổng thể (Accuracy): ")
    add_bullet(doc, "Với lớp c, Precision_c đo tỷ lệ mẫu thực sự thuộc lớp c trong tổng số mẫu mà mô hình dự đoán là lớp c. Riêng với lớp Tin giả (1), Precision_1 = TP / (TP + FP) cao đồng nghĩa với việc khi hệ thống phát cảnh báo \"Tin giả\" thì cảnh báo đó rất đáng tin cậy, ít vu oan cho báo chí chính thống.", "Độ chuẩn xác theo lớp (Precision): ")
    add_bullet(doc, "Với lớp c, Recall_c đo tỷ lệ mẫu thuộc lớp c được mô hình phát hiện thành công trên tổng số mẫu thực tế của lớp đó. Với lớp Tin giả (1), Recall_1 = TP / (TP + FN) phản ánh khả năng không bỏ lọt tin giả.", "Độ phủ / Độ nhạy theo lớp (Recall): ")
    add_bullet(doc, "F1_c = 2 × (Precision_c × Recall_c) / (Precision_c + Recall_c). Là trung bình điều hòa giữa Precision và Recall, chỉ đạt giá trị cao khi cả hai chỉ số thành phần cùng cao.", "Điểm F1 theo từng lớp (F1-score): ")
    add_bullet(doc, "F1_macro = (F1_0 + F1_1) / 2. Khác với F1-weighted (nhân trọng số theo số lượng mẫu nên thiên vị lớp đa số), F1-macro coi trọng vai trò của lớp Tin giả và lớp Tin thật ngang bằng nhau (50% - 50%). Vì vậy, đồ án sử dụng F1-macro làm hàm mục tiêu chính để chọn mô hình tối ưu.", "Trung bình vĩ mô F1-macro: ")

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # CHƯƠNG 2: PHÁT BIỂU VẤN ĐỀ
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "CHƯƠNG 2  PHÁT BIỂU VẤN ĐỀ")

    add_h2(doc, "2.1 PHÁT BIỂU BÀI TOÁN VÀ YÊU CẦU KỸ THUẬT")

    add_h3(doc, "2.1.1 Đặc tả đầu vào, đầu ra và mục tiêu hệ thống")
    add_p(
        doc,
        "Bài toán đặt ra cho đồ án là thiết kế và hiện thực hóa một hệ thống phần mềm hoàn chỉnh từ khâu xử lý dữ liệu thô, huấn luyện mô hình Học máy cho đến giao diện Web phục vụ người dùng cuối với đặc tả rõ ràng:"
    )
    add_bullet(doc, "Một đoạn văn bản hoặc bài viết tin tức tiếng Việt dạng thô (có thể chứa chữ hoa, chữ thường, dấu câu, ký tự Unicode chưa chuẩn hóa, thẻ HTML hoặc đường dẫn URL khi sao chép từ trang web), có độ dài hợp lệ từ 10 đến 10.000 ký tự.", "Đầu vào (Input): ")
    add_bullet(doc, "(1) Nhãn phân loại dự đoán: Tin thật (0) hoặc Tin giả (1); (2) Cặp xác suất hậu nghiệm P(Tin thật | d) và P(Tin giả | d) có tổng bằng 100%; (3) Mức độ tin cậy diễn giải theo ngưỡng thống kê (Cao / Trung bình / Thấp) kèm khuyến nghị kiểm chứng; (4) Danh sách tối đa 10 từ khóa có trọng số TF-IDF cao nhất trong bài viết giúp giải thích cơ sở tính toán của mô hình.", "Đầu ra (Output): ")

    add_h3(doc, "2.1.2 Ràng buộc kỹ thuật và nguyên tắc chống rò rỉ dữ liệu (Data Leakage)")
    add_p(
        doc,
        "Để đảm bảo tính trung thực khoa học của đồ án thuật toán, hệ thống đặt ra bốn ràng buộc nghiêm ngặt trong suốt vòng đời phát triển:"
    )
    add_bullet(doc, "Toàn bộ khả năng phân loại phải xuất phát từ thuật toán TF-IDF kết hợp Multinomial Naive Bayes tự huấn luyện trên dữ liệu thực tế; tuyệt đối không sử dụng mô hình ngôn ngữ lớn, Deep Learning (PhoBERT) hay gọi API trí tuệ nhân tạo bên ngoài.", "Ràng buộc thuật toán cốt lõi: ")
    add_bullet(doc, "Không được tồn tại bất kỳ văn bản trùng lặp nào nằm đồng thời ở tập Huấn luyện (Train) và tập Kiểm chứng (Validation) hoặc tập Kiểm tra (Test). Bộ trích xuất từ điển TfidfVectorizer chỉ được phép gọi hàm fit_transform() duy nhất trên tập Train; tập Validation và Test chỉ được gọi transform().", "Ràng buộc chống rò rỉ dữ liệu (Zero Data Leakage): ")
    add_bullet(doc, "Tập huấn luyện và luồng dự đoán trực tuyến trên ứng dụng Web phải gọi chung duy nhất một hàm tiền xử lý preprocess_text() nhằm triệt tiêu hiện tượng sai lệch đặc trưng giữa lúc học và lúc chạy thực tế.", "Ràng buộc đồng nhất tiền xử lý (No Train-Serving Skew): ")
    add_bullet(doc, "Không tự ý chỉnh sửa nhãn gốc của bộ dữ liệu, không sinh dữ liệu nhân tạo để đẩy cao chỉ số đánh giá; tập Test chỉ được đánh giá độc lập ở bước cuối cùng sau khi đã chốt siêu tham số.", "Ràng buộc tính khách quan thực nghiệm: ")

    add_h2(doc, "2.2 KHẢO SÁT VÀ KHÁM PHÁ BỘ DỮ LIỆU ViFN V2 (EDA)")

    add_h3(doc, "2.2.1 Nguồn gốc, cấu trúc và phân bố nhãn ban đầu")
    add_p(
        doc,
        "Đồ án sử dụng bộ dữ liệu công khai tiếng Việt ViFN - Vietnamese Fake News Datasets Ver2 [1], được lưu trữ nguyên bản trong thư mục data_raw/ gồm hai tệp CSV mã hóa UTF-8 là train_data.csv và val_data.csv. "
        "Mỗi tệp gồm đúng 2 cột thuộc tính: content (kiểu chuỗi văn bản tiếng Việt) và label (kiểu số nguyên nhận giá trị 0 cho Tin thật và 1 cho Tin giả). "
        "Module khám phá dữ liệu src/eda.py được xây dựng để kiểm tra toàn diện chất lượng dữ liệu trước khi đưa vào tiền xử lý. Kết quả thống kê ban đầu được tổng hợp tại Bảng 2.1:"
    )
    add_table_styled(
        doc,
        "Bảng 2.1: Thống kê cấu trúc và phân bố nhãn của bộ dữ liệu gốc ViFN V2",
        ["Tệp dữ liệu gốc", "Tổng số dòng", "Giá trị thiếu (Null)", "Tin thật (Nhãn 0)", "Tin giả (Nhãn 1)", "Trùng lặp nội bộ"],
        [
            ["data_raw/train_data.csv", "2.001", "0", "996 (49,8%)", "1.005 (50,2%)", "419 mẫu"],
            ["data_raw/val_data.csv", "501", "0", "255 (50,9%)", "246 (49,1%)", "33 mẫu"],
            ["Tổng hợp (gộp thô)", "2.502", "0", "1.251 (50,0%)", "1.251 (50,0%)", "608 mẫu (gồm trùng chéo)"],
        ],
        col_widths=[4.2, 2.2, 2.3, 2.5, 2.5, 2.3],
        left_cols=(0,)
    )
    add_p(
        doc,
        "Nhìn vào số liệu bề mặt ở Bảng 2.1, bộ dữ liệu gốc có vẻ hoàn toàn lý tưởng với 0 giá trị null và tỷ lệ hai lớp cân bằng tuyệt đối 50,0% – 50,0% (1.251 Tin thật và 1.251 Tin giả trên tổng số 2.502 dòng), "
        "được trực quan hóa rõ nét qua Hình 2.1 và Hình 2.2 dưới đây."
    )
    add_figure(doc, "01_label_distribution.png", "Hình 2.1: Phân bố số lượng mẫu theo nhãn trên hai tệp dữ liệu gốc")
    add_figure(doc, "03_label_pie_combined.png", "Hình 2.2: Tỷ lệ phần trăm nhãn tổng hợp trên toàn bộ 2.502 mẫu ban đầu", width_cm=9.5)

    add_h3(doc, "2.2.2 Thống kê đặc trưng độ dài văn bản theo từng lớp")
    add_p(
        doc,
        "Tiếp theo, hệ thống khảo sát phân bố độ dài văn bản (tính theo số ký tự và số âm tiết phân tách bởi khoảng trắng) riêng biệt cho từng lớp để lựa chọn ngưỡng tiền xử lý và cấu hình chuẩn hóa vector phù hợp. "
        "Số liệu thống kê chi tiết được trình bày trong Bảng 2.2 và minh họa qua Hình 2.3, Hình 2.4:"
    )
    add_table_styled(
        doc,
        "Bảng 2.2: Thống kê độ dài văn bản theo ký tự và âm tiết trên hai lớp dữ liệu gốc",
        ["Nhóm dữ liệu", "Số mẫu", "Min (ký tự)", "Max (ký tự)", "Trung bình (ký tự)", "Trung vị (ký tự)", "Độ lệch chuẩn", "Số âm tiết TB"],
        [
            ["Tin thật (Nhãn 0)", "1.251", "8", "5.350", "316,9", "132,0", "483,1", "71,6"],
            ["Tin giả (Nhãn 1)", "1.251", "4", "3.176", "215,7", "133,0", "286,4", "50,0"],
            ["Toàn bộ dữ liệu", "2.502", "4", "5.350", "266,3", "133,0", "400,2", "60,8"],
        ],
        col_widths=[3.0, 1.5, 1.7, 1.8, 2.1, 2.0, 1.9, 2.0],
        left_cols=(0,)
    )
    add_p(
        doc,
        "Bảng 2.2 cho thấy hai phát hiện quan trọng về đặc trưng dữ liệu: Thứ nhất, giá trị trung vị (median) của cả hai lớp gần như tương đương nhau (~132–133 ký tự, tương ứng khoảng 30–31 âm tiết), "
        "phản ánh phần lớn mẫu trong ViFN V2 là các đoạn điểm tin ngắn hoặc bài đăng mạng xã hội. Thứ hai, lớp Tin thật có độ dài trung bình lớn hơn đáng kể so với Tin giả (316,9 ký tự so với 215,7 ký tự) "
        "và có đuôi phân phối kéo dài tới 5.350 ký tự (các bài báo chính thống trích dẫn đầy đủ nhiều đoạn), dẫn đến độ lệch chuẩn cao (483,1). "
        "Sự chênh lệch độ dài này khẳng định việc bật tham số sublinear_tf = True kết hợp chuẩn hóa L2 trong TF-IDF là hoàn toàn cần thiết để mô hình phân loại dựa vào tỷ trọng ngữ nghĩa của từ thay vì bị thiên lệch bởi độ dài bài viết. "
        "Đồng thời, sự xuất hiện của các dòng cực ngắn (4–8 ký tự, không đủ cấu thành một mệnh đề tin tức có nghĩa) là cơ sở để đặt ngưỡng lọc độ dài tối thiểu MIN_TEXT_LENGTH = 10 ký tự."
    )
    add_figure(doc, "02_text_length_distribution.png", "Hình 2.3: Biểu đồ Histogram và Boxplot phân bố độ dài văn bản theo nhãn")
    add_figure(doc, "04_length_stats_by_label.png", "Hình 2.4: Đối chiếu các đại lượng thống kê độ dài giữa lớp Tin thật và Tin giả", width_cm=12.5)

    add_h3(doc, "2.2.3 Phát hiện dữ liệu trùng lặp nội bộ và rò rỉ dữ liệu chéo")
    add_p(
        doc,
        "Điểm phát hiện quan trọng nhất của giai đoạn EDA nằm ở bước kiểm tra trùng lặp nội dung (duplicated content check) và giao tập giữa train_data.csv với val_data.csv:"
    )
    add_bullet(doc, "Trong 2.001 dòng của train_data.csv có tới 419 dòng có nội dung trùng khớp hoàn toàn với dòng khác trong cùng tệp (chỉ còn 1.582 văn bản duy nhất).", "Trùng lặp nội bộ tập Train gốc: ")
    add_bullet(doc, "Trong 501 dòng của val_data.csv có 33 dòng trùng lặp nội bộ (còn 468 văn bản duy nhất).", "Trùng lặp nội bộ tập Validation gốc: ")
    add_bullet(doc, "Khi lấy phép giao tập hợp set(train_df['content']) ∩ set(val_df['content']), phát hiện chính xác 156 văn bản xuất hiện đồng thời ở cả hai tệp (chiếm hơn 31% quy mô tập val_data.csv!).", "Rò rỉ dữ liệu chéo nghiêm trọng (Cross-Split Leakage): ")
    add_p(
        doc,
        "Nếu người nghiên cứu không kiểm tra mà sử dụng trực tiếp train_data.csv để huấn luyện và val_data.csv để báo cáo kết quả, gần một phần ba tập đánh giá thực chất là các câu đã học thuộc lòng từ tập huấn luyện, "
        "khiến các chỉ số Accuracy và F1 bị thổi phồng sai bản chất. Hơn nữa, việc một mẫu tin giả bị nhân bản nhiều lần trong tập Train sẽ làm sai lệch ước lượng xác suất tiên nghiệm P(c) cũng như trọng số tần suất từ P(t_i | c) của Multinomial Naive Bayes. "
        "Do đó, phương án kỹ thuật bắt buộc là hợp nhất toàn bộ 2.502 mẫu, thực hiện chuẩn hóa tiền xử lý, khử trùng lặp triệt để trên văn bản sạch rồi mới tiến hành chia lại thành 3 tập Train / Validation / Test độc lập."
    )

    add_h2(doc, "2.3 THIẾT KẾ QUY TRÌNH TIỀN XỬ LÝ VÀ PHÂN CHIA TẬP DỮ LIỆU")

    add_h3(doc, "2.3.1 Thuật toán tiền xử lý 7 bước thống nhất trong src/preprocess.py")
    add_p(
        doc,
        "Module src/preprocess.py được thiết kế độc lập và cung cấp hàm chuẩn preprocess_text(text, tokenize=True) thực thi tuần tự 7 bước biến đổi tiền định. "
        "Bảng 2.3 minh họa trực quan quá trình một câu văn thô chứa nhiễu HTML, ký tự thực thể, đường dẫn web và từ phủ định được làm sạch qua từng bước:"
    )
    add_table_styled(
        doc,
        "Bảng 2.3: Minh họa từng bước biến đổi văn bản qua pipeline tiền xử lý trong src/preprocess.py",
        ["Bước xử lý", "Hàm thực thi", "Ví dụ trạng thái văn bản sau xử lý"],
        [
            ["Đầu vào thô", "raw_text", "\"<p>TIN SỐC &amp; LẠ: https://abc.vn Không có bằng chứng xác nhận!   </p>\""],
            ["1. Chuẩn hóa Unicode", "normalize_unicode()", "Đưa toàn bộ ký tự tiếng Việt tổ hợp (NFD) về chuẩn dựng sẵn NFC thống nhất"],
            ["2. Chuyển chữ thường", "text.lower()", "\"<p>tin sốc &amp; lạ: https://abc.vn không có bằng chứng xác nhận!   </p>\""],
            ["3. Xóa thẻ HTML/script", "remove_html_tags()", "\" tin sốc &amp; lạ: https://abc.vn không có bằng chứng xác nhận!    \""],
            ["4. Giải mã HTML entity", "decode_html_entities()", "\" tin sốc & lạ: https://abc.vn không có bằng chứng xác nhận!    \""],
            ["5. Xóa URL và Email", "remove_urls_and_emails()", "\" tin sốc & lạ:   không có bằng chứng xác nhận!    \""],
            ["6. Chuẩn hóa khoảng trắng", "normalize_whitespace()", "\"tin sốc & lạ: không có bằng chứng xác nhận!\""],
            ["7. Tách từ Underthesea", "tokenize_vietnamese()", "\"tin sốc & lạ : không có bằng_chứng xác_nhận !\""],
        ],
        col_widths=[3.6, 3.8, 8.6],
        left_cols=(0, 1, 2)
    )
    add_p(
        doc,
        "Quan sát kết quả ở Bước 7 của Bảng 2.3: các thẻ rác <p>, thực thể &amp; và liên kết https://abc.vn đã bị loại bỏ sạch, trong khi từ phủ định \"không\", toàn bộ dấu thanh tiếng Việt "
        "và các từ ghép hai âm tiết \"bằng_chứng\", \"xác_nhận\" được kết nối chính xác thành đơn vị từ vựng hoàn chỉnh. Khi xử lý ở cấp độ bảng dữ liệu qua hàm preprocess_dataframe(), "
        "module còn kiểm tra tính hợp lệ của cột dữ liệu, ép kiểu và lọc chỉ giữ nhãn thuộc tập {0, 1}, loại bỏ các văn bản có độ dài sau làm sạch dưới 10 ký tự và khử trùng lặp trên cột content_clean."
    )

    add_h3(doc, "2.3.2 Kết quả khử trùng lặp, phân tích độ lệch lớp và chia tập 70/15/15")
    add_p(
        doc,
        "Kịch bản scripts/prepare_data.py thực hiện hợp nhất train_data.csv (2.001 mẫu) và val_data.csv (501 mẫu) thành 2.502 mẫu, sau đó chạy qua preprocess_dataframe() (thời gian thực thi thực tế khoảng 4,6 giây cho toàn bộ quá trình làm sạch và tách từ Underthesea). "
        "Kết quả ghi nhận: loại bỏ 2 mẫu rỗng/quá ngắn sau tiền xử lý và loại bỏ chính xác 608 mẫu trùng lặp, thu được tập dữ liệu sạch gồm 1.892 mẫu duy nhất."
    )
    add_p(
        doc,
        "Một hiện tượng rất đáng chú ý xuất hiện sau bước khử trùng lặp: trong 608 mẫu bị trùng có tới 607 mẫu thuộc lớp Tin giả (các bài tin giả trên mạng xã hội trong dataset gốc bị sao chép lại nhiều lần), "
        "khiến phân bố nhãn thực sự của các văn bản độc lập chuyển từ trạng thái cân bằng bề mặt (50% – 50%) sang trạng thái chênh lệch lớp thực tế: 1.249 mẫu Tin thật (66,01%) và 643 mẫu Tin giả (33,99%). "
        "Để bảo toàn chính xác tỷ lệ 66,01% / 33,99% này trên mọi tập con, hệ thống sử dụng hàm train_test_split của Scikit-learn với tham số stratify = label và hạt giống cố định random_state = 42 qua hai bước chia (70% Train và 30% Temp; sau đó chia đôi Temp thành 15% Validation và 15% Test). "
        "Kết quả phân chia thực tế lưu tại data/processed/ được trình bày trong Bảng 2.4:"
    )
    add_table_styled(
        doc,
        "Bảng 2.4: Thống kê phân bố các tập dữ liệu sạch sau khi khử trùng lặp và chia Stratified 70/15/15",
        ["Tập dữ liệu", "Tệp lưu trữ", "Tổng số mẫu", "Tin thật (0)", "Tin giả (1)", "Tỷ lệ Tin giả", "Tỷ trọng tập"],
        [
            ["Tập Huấn luyện (Train)", "data/processed/train.csv", "1.324", "874", "450", "33,99%", "69,98% (~70%)"],
            ["Tập Kiểm chứng (Val)", "data/processed/val.csv", "284", "187", "97", "34,15%", "15,01% (~15%)"],
            ["Tập Kiểm tra (Test)", "data/processed/test.csv", "284", "188", "96", "33,80%", "15,01% (~15%)"],
            ["Toàn bộ dữ liệu sạch", "3 tệp độc lập", "1.892", "1.249", "643", "33,99%", "100,00%"],
        ],
        col_widths=[3.4, 3.6, 1.8, 1.8, 1.7, 1.8, 1.9],
        left_cols=(0, 1)
    )
    add_p(
        doc,
        "Ngay sau bước phân chia, kịch bản tự động kiểm tra giao tập trên toàn bộ văn bản sạch của ba tập và xác nhận: "
        "|Train ∩ Val| = 0 mẫu, |Train ∩ Test| = 0 mẫu, |Val ∩ Test| = 0 mẫu — chứng minh hệ thống đã triệt tiêu 100% hiện tượng rò rỉ dữ liệu."
    )

    add_h2(doc, "2.4 THIẾT KẾ QUY TRÌNH HUẤN LUYỆN VÀ KIẾN TRÚC HỆ THỐNG")

    add_h3(doc, "2.4.1 Không gian lưới 90 cấu hình tham số và thuật toán Grid Search")
    add_p(
        doc,
        "Do hiệu năng của mô hình phụ thuộc chặt chẽ vào cách xây dựng không gian từ vựng TF-IDF cũng như mức độ làm mịn xác suất của Multinomial Naive Bayes, "
        "module src/train.py thiết lập quy trình tìm kiếm lưới toàn diện (Exhaustive Grid Search) trên tập Validation với 4 siêu tham số trọng tâm:"
    )
    add_table_styled(
        doc,
        "Bảng 2.5: Không gian lưới siêu tham số thử nghiệm trong module src/train.py",
        ["Thành phần", "Tên tham số", "Tập giá trị thử nghiệm", "Ý nghĩa kỹ thuật trong mô hình"],
        [
            ["TfidfVectorizer", "max_features", "[5000, 10000, 20000]", "Giới hạn số lượng đặc trưng từ vựng có tần suất cao nhất được giữ lại"],
            ["TfidfVectorizer", "ngram_range", "[(1, 1), (1, 2)]", "Thử nghiệm chỉ dùng từ đơn/từ ghép (1,1) so với kết hợp thêm cặp từ (1,2)"],
            ["TfidfVectorizer", "min_df", "[1, 2, 3]", "Ngưỡng số văn bản tối thiểu mà một từ phải xuất hiện để lọc bỏ lỗi chính tả hiếm"],
            ["TfidfVectorizer", "sublinear_tf", "True (cố định)", "Áp dụng thang đo 1 + ln(tf) để giảm tác động của từ lặp lại nhiều lần"],
            ["MultinomialNB", "alpha", "[0.1, 0.3, 0.5, 1.0, 2.0]", "Hệ số làm mịn Lidstone/Laplace chống xác suất 0 và điều chuẩn mô hình"],
        ],
        col_widths=[3.0, 2.6, 3.6, 6.8],
        left_cols=(0, 1, 2, 3)
    )
    add_p(
        doc,
        "Tổng số tổ hợp mô hình được huấn luyện và kiểm định là 3 × 2 × 3 × 5 = 90 cấu hình. Với mỗi tổ hợp tham số TF-IDF (18 tổ hợp), bộ vectorizer chỉ gọi fit_transform(X_train) trên 1.324 mẫu Train, "
        "sau đó biến đổi X_val bằng transform(X_val), rồi huấn luyện lần lượt 5 mô hình MultinomialNB ứng với 5 mức alpha. Mô hình đạt chỉ số F1-macro cao nhất trên 284 mẫu Validation được chọn làm mô hình tối ưu "
        "và đóng gói lưu xuống đĩa bằng thư viện Joblib với mức nén compress = 3 tại thư mục models/ (tfidf_vectorizer.joblib và nb_model.joblib)."
    )

    add_h3(doc, "2.4.2 Kiến trúc tách biệt luồng huấn luyện Offline và suy luận Web Flask")
    add_p(
        doc,
        "Toàn bộ mã nguồn dự án được tổ chức theo kiến trúc phân tầng rõ ràng, tách biệt hoàn toàn giữa luồng Huấn luyện & Đánh giá ngoại tuyến (Offline ML Pipeline) "
        "và luồng Phục vụ dự đoán trực tuyến trên Web (Online Web Inference). Việc tách biệt này giúp ứng dụng Web khởi động tức thì (chỉ nạp tệp .joblib có tổng dung lượng dưới 100 KB vào bộ nhớ RAM một lần duy nhất khi mở server) "
        "mà không bao giờ phải huấn luyện lại mô hình khi người dùng gửi yêu cầu. Chức năng cụ thể của từng module trong cấu trúc thư mục dự án được mô tả tại Bảng 2.6:"
    )
    add_table_styled(
        doc,
        "Bảng 2.6: Phân rã chức năng các module chính trong kiến trúc dự án FakeNewsDetection",
        ["Phân hệ", "Đường dẫn tệp", "Nhiệm vụ và chức năng chi tiết"],
        [
            ["Dữ liệu & Kịch bản", "scripts/prepare_data.py", "Hợp nhất dữ liệu thô, gọi tiền xử lý, khử 608 mẫu trùng, chia tập 70/15/15 và kiểm tra chống rò rỉ"],
            ["ML Pipeline", "src/eda.py", "Thống kê mô tả dữ liệu gốc, phân tích cân bằng lớp, in mẫu minh họa và xuất 4 biểu đồ EDA (.png)"],
            ["ML Pipeline", "src/preprocess.py", "Định nghĩa quy trình tiền xử lý 7 bước và tách từ Underthesea dùng chung cho cả Train và Web"],
            ["ML Pipeline", "src/train.py", "Thực thi Grid Search 90 cấu hình trên Validation, xuất bảng CSV thực nghiệm, biểu đồ và lưu .joblib"],
            ["ML Pipeline", "src/evaluate.py", "Đánh giá độc lập mô hình tốt nhất trên tập Test, xuất Confusion Matrix, biểu đồ xác suất và metrics.json"],
            ["ML Inference", "src/predict.py", "Quản lý nạp mô hình vào RAM, dự đoán văn bản mới, diễn giải độ tin cậy và trích xuất Top 10 từ khóa TF-IDF"],
            ["Web Backend", "main.py, app/__init__.py", "Điểm khởi chạy và Application Factory khởi tạo Flask, cấu hình bảo mật (tắt debug mặc định) và nạp model"],
            ["Web API & UI", "app/routes.py, templates/, static/", "Phục vụ giao diện phân tích tinh gọn (GET /) và REST API phân tích văn bản (POST /analyze)"],
            ["Đảm bảo chất lượng", "tests/test_pipeline.py, test_app.py", "Bộ 17 kịch bản kiểm thử tự động Pytest kiểm tra toàn bộ pipeline ML, xử lý ngoại lệ và API Flask"],
        ],
        col_widths=[3.0, 4.4, 8.6],
        left_cols=(0, 1, 2)
    )

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # CHƯƠNG 3: KẾT QUẢ VÀ ỨNG DỤNG
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "CHƯƠNG 3  KẾT QUẢ VÀ ỨNG DỤNG")

    add_h2(doc, "3.1 KẾT QUẢ THỰC NGHIỆM HUẤN LUYỆN VÀ TỐI ƯU THAM SỐ")

    add_h3(doc, "3.1.1 Kết quả tìm kiếm lưới 90 cấu hình trên tập Validation")
    add_p(
        doc,
        "Thực thi module src/train.py trên môi trường Python 3.13.2 (Windows), toàn bộ quá trình tìm kiếm lưới 90 cấu hình hoàn tất chỉ trong 2,3 giây — minh chứng rõ nét cho ưu thế tốc độ vượt trội của cặp thuật toán TF-IDF và Multinomial Naive Bayes. "
        "Toàn bộ 90 dòng kết quả được lưu đầy đủ tại tệp data/reports/experiment_results.csv. Bảng 3.1 trích xuất các cấu hình đạt hiệu năng cao nhất đối chiếu với các cấu hình suy giảm hiệu năng ở cuối bảng xếp hạng:"
    )

    selected_rows = []
    for idx_r in [0, 1, 2, 4, 5, 8, 85, 87, 89]:
        r = exp_df.iloc[idx_r]
        selected_rows.append([
            int(r["max_features"]),
            str(r["ngram_range"]),
            int(r["min_df"]),
            f"{r['alpha']:.1f}",
            f"{r['accuracy']:.4f}",
            f"{r['precision']:.4f}",
            f"{r['recall']:.4f}",
            f"{r['f1_macro']:.4f}",
            f"{r['f1_fake']:.4f}",
        ])

    add_table_styled(
        doc,
        "Bảng 3.1: Đối chiếu các cấu hình tiêu biểu trong 90 thử nghiệm Grid Search trên tập Validation (284 mẫu)",
        ["max_feat", "ngram", "min_df", "alpha", "Accuracy", "Precision", "Recall", "F1-macro", "F1 (Tin giả)"],
        selected_rows,
        col_widths=[1.8, 1.7, 1.5, 1.4, 1.9, 1.9, 1.8, 2.0, 2.0],
        left_cols=()
    )
    add_p(
        doc,
        f"Kết quả thực nghiệm cho thấy mức đỉnh hiệu năng trên tập Validation đạt F1-macro = {vm['f1_macro']:.4f} (Accuracy = {vm['accuracy']*100:.2f}%, Precision = {vm['precision']:.4f}, Recall = {vm['recall']:.4f}, F1 lớp Tin giả = 0.8495). "
        f"Theo thứ tự quét lưới tiền định của thuật toán max(), hệ thống chọn cấu hình tối ưu gọn nhẹ nhất đạt đỉnh này là: max_features = {bp['max_features']:,}, ngram_range = {bp['ngram_range']}, min_df = {bp['min_df']}, alpha = {bp['alpha']}. "
        f"Với ngưỡng lọc min_df = 3 trên 1.324 văn bản huấn luyện, số lượng từ vựng thực tế thỏa mãn điều kiện xuất hiện từ 3 văn bản trở lên là {mi['vocab_size']:,} từ (nhỏ hơn trần 5.000 từ, giải thích vì sao khi giữ min_df = 3 và ngram_range = (1, 1) thì max_features = 5.000, 10.000 hay 20.000 đều hội tụ về cùng một bộ từ điển 2.618 đặc trưng)."
    )
    add_figure(doc, "05_top_configs_f1.png", "Hình 3.1: Biểu đồ so sánh Top 20 cấu hình đạt điểm F1-macro cao nhất trên tập Validation")

    add_h3(doc, "3.1.2 Phân tích sâu ảnh hưởng của alpha, min_df, ngram_range và max_features")
    add_p(
        doc,
        "Phân tích đối chiếu số liệu trong Bảng 3.1 và đường cong thực nghiệm ở Hình 3.2 cho phép rút ra ba quy luật quan trọng về hành vi của thuật toán:"
    )
    add_bullet(doc, "Đây là siêu tham số có tác động mạnh nhất. Khi tăng alpha từ 0,1 lên 2,0, F1-macro sụt giảm nghiêm trọng (đặc biệt ở cấu hình cuối bảng với max_features = 20.000, ngram = (1, 2), min_df = 1, alpha = 2,0: F1-macro rơi xuống chỉ còn 0,4296 và F1 lớp Tin giả sụp đổ còn 0,0600 dù Accuracy vẫn ở mức 66,90%). Nguyên nhân toán học là do tập Train có độ lệch lớp (874 Tin thật so với 450 Tin giả, nên log-prior lớp Tin thật là -0,4153 cao hơn đáng kể so với -1,0792 của lớp Tin giả) và kích thước từ điển |V| lớn. Khi cộng lượng làm mịn lớn α × |V| vào mẫu số của công thức P(t_i | c), phân phối từ vựng của lớp ít mẫu (Tin giả) bị san phẳng mạnh về phân phối đều, khiến điểm hậu nghiệm bị chi phối bởi xác suất tiên nghiệm P(c) và mô hình có xu hướng đoán hầu hết mẫu thành Tin thật. Ngược lại, mức làm mịn nhỏ alpha = 0,1 bảo toàn sắc nét tỷ lệ xác suất từ đặc trưng của lớp Tin giả.", "Ảnh hưởng quyết định của hệ số làm mịn alpha: ")
    add_bullet(doc, "Việc nâng min_df từ 1 lên 3 giúp loại bỏ hàng nghìn từ nhiễu chỉ xuất hiện đơn lẻ 1–2 lần (tên riêng ngẫu nhiên, từ viết dính lỗi gõ phím), giúp giảm kích thước không gian đặc trưng còn 2.618 từ cốt lõi, vừa tăng tốc độ tính toán vừa giữ ổn định hiệu năng ngay cả khi alpha tăng nhẹ.", "Vai trò lọc nhiễu của ngưỡng tần suất tối thiểu min_df: ")
    add_bullet(doc, "Do bước tiền xử lý đã sử dụng Underthesea để nối các từ ghép tiếng Việt đa âm tiết thành một token duy nhất (ví dụ \"chính_phủ\", \"áp_thấp_nhiệt_đới\", \"choáng_váng\"), bản thân cấu hình unigram ngram_range = (1, 1) trên văn bản đã tách từ tiếng Việt thực chất đã mang thông tin tương đương bigram/trigram ở cấp độ âm tiết, nên đạt hiệu quả tương đương cấu hình (1, 2) nhưng tiết kiệm gần một nửa kích thước mô hình.", "Sự tương tác giữa tách từ tiếng Việt và ngram_range: ")
    add_figure(doc, "06_alpha_vs_metrics.png", "Hình 3.2: Sự biến thiên của F1-macro, Accuracy, Precision và Recall khi thay đổi tham số alpha", width_cm=12.5)

    add_h2(doc, "3.2 KẾT QUẢ ĐÁNH GIÁ ĐỘC LẬP TRÊN TẬP KIỂM TRA (TEST SET)")

    add_h3(doc, "3.2.1 Đánh giá tổng quan và đánh giá chi tiết theo từng lớp")
    add_p(
        doc,
        "Sau khi cố định mô hình tốt nhất từ tập Validation, module src/evaluate.py nạp hai tệp models/tfidf_vectorizer.joblib và models/nb_model.joblib để thực hiện đánh giá duy nhất một lần trên tập Test độc lập gồm 284 mẫu (188 mẫu Tin thật và 96 mẫu Tin giả). "
        "Các chỉ số đánh giá tổng quan và chi tiết từng lớp được ghi nhận chính xác tại Bảng 3.2 và Bảng 3.3:"
    )
    add_table_styled(
        doc,
        "Bảng 3.2: Kết quả các độ đo đánh giá tổng quan trên tập kiểm tra độc lập (Test Set, n = 284)",
        ["Độ đo đánh giá", "Giá trị đạt được", "Ý nghĩa đánh giá thực nghiệm"],
        [
            ["Accuracy", f"{tm['accuracy']:.4f} ({tm['accuracy']*100:.2f}%)", "Dự đoán chính xác 247 / 284 bài viết hoàn toàn mới trong tập Test"],
            ["Precision (macro)", f"{tm['precision']:.4f} ({tm['precision']*100:.2f}%)", "Độ chuẩn xác trung bình không trọng số đạt mức cao trên cả hai lớp"],
            ["Recall (macro)", f"{tm['recall']:.4f} ({tm['recall']*100:.2f}%)", "Độ phủ trung bình vĩ mô giữa hai lớp Tin thật và Tin giả"],
            ["F1-macro", f"{tm['f1_macro']:.4f}", "Chỉ số cân bằng tổng hợp công bằng giữa lớp đa số và lớp thiểu số"],
            ["F1-weighted", f"{tm['f1_weighted']:.4f}", "Chỉ số F1 có tính đến tỷ trọng mẫu thực tế của từng lớp trong tập Test"],
        ],
        col_widths=[3.8, 3.6, 8.6],
        left_cols=(0, 2)
    )
    add_table_styled(
        doc,
        "Bảng 3.3: Kết quả đánh giá chi tiết riêng biệt cho lớp Tin thật (0) và lớp Tin giả (1) trên tập Test",
        ["Lớp phân loại", "Precision", "Recall", "F1-score", "Số mẫu (Support)", "Số mẫu đoán đúng"],
        [
            ["Lớp 0: Tin thật (Real News)", f"{pc['0']['precision']:.4f} (85,45%)", f"{pc['0']['recall']:.4f} (96,81%)", f"{pc['0']['f1_score']:.4f}", str(pc["0"]["support"]), f"{cm[0][0]} / {pc['0']['support']}"],
            ["Lớp 1: Tin giả (Fake News)", f"{pc['1']['precision']:.4f} (91,55%)", f"{pc['1']['recall']:.4f} (67,71%)", f"{pc['1']['f1_score']:.4f}", str(pc["1"]["support"]), f"{cm[1][1]} / {pc['1']['support']}"],
        ],
        col_widths=[4.2, 2.5, 2.5, 2.0, 2.3, 2.5],
        left_cols=(0,)
    )
    add_p(
        doc,
        "Ma trận nhầm lẫn trên Hình 3.3 và biểu đồ cột so sánh trên Hình 3.4 làm nổi bật đặc tính vận hành rất đáng giá của hệ thống trong ứng dụng kiểm chứng tin tức: "
        "Đối với lớp Tin thật (188 mẫu), mô hình nhận diện đúng tới 182 mẫu (Recall = 96,81%) và chỉ cảnh báo nhầm 6 mẫu thành Tin giả (tỷ lệ báo động giả False Positive Rate cực thấp, chỉ 3,19%). "
        "Đồng thời, Precision của lớp Tin giả đạt tới 91,55% (65/71 mẫu bị mô hình gắn nhãn Tin giả thực sự là Tin giả) — nghĩa là khi hệ thống đã đưa ra cảnh báo một bài viết là Tin giả thì độ tin cậy của cảnh báo đó rất cao."
    )
    add_figure(doc, "07_confusion_matrix.png", "Hình 3.3: Ma trận nhầm lẫn (Confusion Matrix) của mô hình trên tập Test (284 mẫu)", width_cm=11.0)
    add_figure(doc, "08_metrics_by_class.png", "Hình 3.4: Biểu đồ đối chiếu Precision, Recall và F1-score theo từng lớp trên tập Test", width_cm=12.5)

    add_h3(doc, "3.2.2 Phân tích từ vựng đặc trưng học được và nguyên nhân dự đoán sai")
    add_p(
        doc,
        "Để hiểu sâu cơ chế ra quyết định bên trong mô hình hộp trắng (white-box) Multinomial Naive Bayes, ta khảo sát độ chênh lệch log-xác suất Δ(t) = ln P(t | Tin giả) - ln P(t | Tin thật) trên bộ từ điển 2.618 từ đã học:"
    )
    add_bullet(doc, "Các token có tỷ số nghiêng mạnh nhất về lớp Tin giả (Δ từ +3,46 đến +4,08) bao gồm cả nhóm từ vựng giật gân/đời tư (\"cưới\", \"thiếu_nữ\", \"tượng_đài\", \"quan_chức\", \"tăng_giá\", \"sát_hại\") lẫn nhóm từ viết sai dấu/viết tắt đặc trưng của các trang rác lách kiểm duyệt Facebook như \"tiêt\" (chi tiết), \"xot\" (xót xa), \"ngươi\" (người), \"clp\" (clip). Điều này chứng tỏ mô hình đã tự động học được \"dấu vân tay ngôn ngữ\" thực tế của tin rác mạng xã hội.", "Nhóm từ đặc trưng nghiêng về lớp Tin giả: ")
    add_bullet(doc, "Các token nghiêng mạnh nhất về lớp Tin thật (Δ từ -2,78 đến -4,16) bao gồm các thuật ngữ thời sự - hành chính - khí tượng chính xác (\"đường_sắt\", \"khắc_phục\", \"dự_kiến\", \"áp_thấp_nhiệt_đới\", \"yagi\", \"phong_châu\") cùng các nhãn nguồn báo chí xuất hiện cuối bài trong tập ViFN V2 (\"vtcnews\", \"socialnews\", \"hoithocuocsong\").", "Nhóm từ đặc trưng nghiêng về lớp Tin thật: ")
    add_figure(doc, "09_probability_distribution.png", "Hình 3.5: Phân bố xác suất dự đoán P(Tin giả | d) trên các mẫu Tin thật và Tin giả thực tế của tập Test", width_cm=13.8)
    add_p(
        doc,
        "Quan sát biểu đồ phân bố xác suất ở Hình 3.5 và 37 trường hợp phân loại sai trên tổng số 284 mẫu Test (gồm 6 ca False Positive và 31 ca False Negative, tương ứng Recall lớp Tin giả đạt 67,71%), có thể chỉ ra ba nguyên nhân cốt lõi:"
    )
    add_p(
        doc,
        "Thứ nhất, sự mất cân bằng mẫu tự nhiên sau khi khử trùng lặp (874 Tin thật so với 450 Tin giả trong tập Train) tạo ra độ lệch tiên nghiệm P(Tin thật) ≈ 0,66 so với P(Tin giả) ≈ 0,34. "
        "Khi một bài tin giả ngắn chứa nhiều từ trung tính hoặc từ mới nằm ngoài từ điển 2.618 từ (Out-Of-Vocabulary), tổng trọng số bằng chứng từ vựng ∑ w_i ln P(t_i | c) nhỏ không đủ vượt qua ngưỡng chênh lệch tiên nghiệm ban đầu nên bị kéo về lớp Tin thật (tạo thành cụm cột bên trái ngưỡng 0,5 ở biểu đồ phải của Hình 3.5). "
        "Thứ hai, một số tin giả tinh vi nhại lại văn phong bản tin thời sự chính thống (sử dụng số liệu, tên địa danh hành chính) mà mô hình Túi từ TF-IDF không kiểm chứng được tính xác thực thực tế bên ngoài văn bản. "
        "Thứ ba, ngược lại, 6 mẫu Tin thật bị đoán nhầm thành Tin giả là các bài báo đời sống - pháp luật có tiêu đề cảm thán hoặc kể chuyện gần giống văn phong mạng xã hội."
    )

    add_h2(doc, "3.3 XÂY DỰNG ỨNG DỤNG WEB PHÂN TÍCH TIN TỨC VÀ KIỂM THỬ")

    add_h3(doc, "3.3.1 Thiết kế giao diện Web Flask, API /analyze và giải thích từ khóa TF-IDF")
    add_p(
        doc,
        "Nhằm đưa mô hình Học máy vào sử dụng thực tế trực quan, đồ án xây dựng ứng dụng Web trên nền tảng Flask (khởi chạy qua main.py) với triết lý giao diện tập trung, tinh gọn trên một trang phân tích duy nhất (GET /), "
        "loại bỏ các chi tiết rườm rà để người dùng thao tác kiểm chứng nhanh chóng trên cả máy tính lẫn điện thoại di động (sử dụng lưới responsive Bootstrap 5)."
    )
    add_p(
        doc,
        "Luồng xử lý chi tiết khi người dùng kiểm tra một bài viết diễn ra qua các bước chặt chẽ:"
    )
    add_bullet(doc, "Giao diện cung cấp ô nhập văn bản lớn hỗ trợ đếm ký tự theo thời gian thực (tối đa 10.000 ký tự), nút Xóa nội dung, hai nút nạp nhanh Mẫu tin giả / Mẫu tin thật để trình diễn tức thì và nút Phân tích. Mã JavaScript (app/static/js/app.js) gửi yêu cầu bất đồng bộ Fetch API dạng JSON tới endpoint POST /analyze mà không làm tải lại trang.", "Tương tác phía trình duyệt (Frontend): ")
    add_bullet(doc, "Tại app/routes.py và src/predict.py, máy chủ kiểm tra kiểu dữ liệu chuỗi, từ chối văn bản rỗng hoặc quá ngắn (< 10 ký tự, trả mã HTTP 400), chặn văn bản vượt quá 10.000 ký tự và giới hạn kích thước gói tin HTTP tối đa 1 MB (MAX_CONTENT_LENGTH). Chế độ debug mặc định được tắt (debug = False) để không bao giờ phơi bày stacktrace nội bộ ra phía người dùng. Phía giao diện sử dụng thuộc tính DOM textContent thay vì innerHTML khi hiển thị từ khóa nhằm ngăn chặn hoàn toàn lỗ hổng tấn công XSS (Cross-Site Scripting).", "Kiểm soát an toàn và bảo mật (Security & Validation): ")
    add_bullet(doc, "Hệ thống phân biệt rạch ròi giữa nhãn phân loại, xác suất toán học của mô hình và mức độ tin cậy diễn giải theo 3 bậc dựa trên xác suất lớp chiến thắng p_max = max(P_real, P_fake): Mức \"Cao\" khi p_max ≥ 0,80; mức \"Trung bình\" khi 0,60 ≤ p_max < 0,80; và mức \"Thấp\" khi p_max < 0,60. Giao diện luôn hiển thị thông điệp lưu ý rõ ràng rằng xác suất này phản ánh mức độ khớp thống kê từ vựng chứ không khẳng định chân lý tuyệt đối, đồng thời trích xuất Top 10 từ khóa có điểm TF-IDF lớn nhất trong bài kèm điểm số cụ thể để người dùng hiểu rõ những từ nào đóng góp chính vào vector đặc trưng của bài viết.", "Cơ chế diễn giải độ tin cậy và giải thích từ khóa TF-IDF: ")

    add_h3(doc, "3.3.2 Thực nghiệm kiểm tra trên bộ 10 mẫu tin thực tế")
    add_p(
        doc,
        "Để phục vụ trình diễn trực tiếp và kiểm chứng khả năng hoạt động trên dữ liệu thực tế đa dạng chủ đề, đồ án xây dựng tệp mau_kiem_tra.txt gồm 10 văn bản (5 mẫu Tin thật và 5 mẫu Tin giả) trích từ tập đánh giá độc lập (hoàn toàn không nằm trong train.csv). "
        "Kết quả chạy kiểm tra thực tế cả 10 mẫu qua hệ thống được tổng hợp tại Bảng 3.4:"
    )
    add_table_styled(
        doc,
        "Bảng 3.4: Kết quả kiểm tra thực tế trên bộ 10 mẫu tin độc lập (tệp mau_kiem_tra.txt)",
        ["Mã mẫu", "Nhãn gốc", "Nội dung tóm tắt của bài viết kiểm tra", "Nhãn dự đoán", "P(Tin thật)", "P(Tin giả)", "Độ tin cậy"],
        [
            ["Mẫu 1", "Tin thật (0)", "Quốc lộ 279 qua Lai Châu sụt lún do mưa lớn kéo dài", "Tin thật", "99,69%", "0,31%", "Cao"],
            ["Mẫu 2", "Tin thật (0)", "Sạt lở đất đá trên đèo Tà Pứa, huyện Đức Linh, Bình Thuận", "Tin thật", "99,11%", "0,89%", "Cao"],
            ["Mẫu 3", "Tin thật (0)", "Thảm thực vật trên vịnh Hạ Long trơ trụi sau bão Yagi", "Tin thật", "98,47%", "1,53%", "Cao"],
            ["Mẫu 4", "Tin thật (0)", "Camera đo tốc độ phạt nguội đường Phạm Văn Bạch, Hà Nội", "Tin thật", "97,64%", "2,36%", "Cao"],
            ["Mẫu 5", "Tin thật (0)", "Trại thực nghiệm giống thủy sản Xuân Phổ (Hà Tĩnh) bỏ hoang", "Tin thật", "92,51%", "7,49%", "Cao"],
            ["Mẫu 6", "Tin giả (1)", "Chàng trai 24 tuổi chụp ảnh cưới với cụ bà 85 tuổi gây xôn xao", "Tin giả", "4,43%", "95,57%", "Cao"],
            ["Mẫu 7", "Tin giả (1)", "Tin đồn nghệ sĩ tiết lộ luật ngầm 17 năm, dẫn dụ xem bình luận", "Tin giả", "9,91%", "90,09%", "Cao"],
            ["Mẫu 8", "Tin giả (1)", "Câu chuyện hư cấu đạp xe 50 km vay tiền nhập học bị đuổi", "Tin giả", "11,01%", "88,99%", "Cao"],
            ["Mẫu 9", "Tin giả (1)", "Thiên nhân cảm ứng và thiên tượng dị thường báo trước diệt vong", "Tin giả", "15,33%", "84,67%", "Cao"],
            ["Mẫu 10", "Tin giả (1)", "Tin giật tít chồng mang chuối xanh và trứng ra chôn dưới đất", "Tin giả", "5,98%", "94,02%", "Cao"],
        ],
        col_widths=[1.6, 2.2, 5.5, 2.0, 1.6, 1.6, 1.5],
        left_cols=(0, 1, 2)
    )

    add_h3(doc, "3.3.3 Kiểm thử phần mềm tự động với Pytest (17 Test Cases)")
    add_p(
        doc,
        "Chất lượng mã nguồn của toàn bộ hệ thống được kiểm chứng tự động bằng framework Pytest qua 17 kịch bản kiểm thử đơn vị và kiểm thử tích hợp chia làm hai tệp tests/test_pipeline.py (10 kịch bản) và tests/test_app.py (7 kịch bản). "
        "Khi thực thi lệnh .\\venv\\Scripts\\pytest.exe -v tests/, toàn bộ 17/17 bài kiểm thử đều vượt qua thành công (100% PASSED) như thống kê chi tiết tại Bảng 3.5:"
    )
    add_table_styled(
        doc,
        "Bảng 3.5: Danh mục và kết quả thực thi 17 kịch bản kiểm thử tự động bằng Pytest",
        ["STT", "Tệp kiểm thử", "Tên hàm Test Case", "Nội dung kiểm chứng kỹ thuật", "Kết quả"],
        [
            ["1", "test_pipeline.py", "test_load_raw_data", "Đọc đúng kích thước 2.001 mẫu Train, 501 mẫu Val và đủ 2 cột", "PASSED"],
            ["2", "test_pipeline.py", "test_load_raw_data_missing_file", "Bắt đúng ngoại lệ FileNotFoundError khi thiếu tệp CSV gốc", "PASSED"],
            ["3", "test_pipeline.py", "test_preprocess_text_preserves_accents...", "Xóa sạch HTML/URL/entity nhưng giữ nguyên dấu và từ phủ định", "PASSED"],
            ["4", "test_pipeline.py", "test_preprocess_empty_and_non_string", "Xử lý an toàn đầu vào rỗng, toàn khoảng trắng hoặc None", "PASSED"],
            ["5", "test_pipeline.py", "test_preprocess_dataframe_filters...", "Tự động lọc bỏ nhãn sai (99), dòng rỗng và dòng trùng lặp", "PASSED"],
            ["6", "test_pipeline.py", "test_preprocess_dataframe_invalid...", "Ném ngoại lệ ValueError khi thiếu cột hoặc nhãn sai kiểu dữ liệu", "PASSED"],
            ["7", "test_pipeline.py", "test_train_save_and_load_model", "Huấn luyện, đóng gói Joblib và tải lại dự đoán nhất quán", "PASSED"],
            ["8", "test_pipeline.py", "test_load_model_missing_directory", "Bắt ngoại lệ FileNotFoundError khi chưa có tệp mô hình .joblib", "PASSED"],
            ["9", "test_pipeline.py", "test_predict_text_valid_vietnamese", "Dự đoán tiếng Việt có dấu, tổng xác suất = 1, trả Top từ khóa", "PASSED"],
            ["10", "test_pipeline.py", "test_predict_text_empty_and_short", "Trả thông báo lỗi rõ ràng khi văn bản rỗng hoặc dưới 10 ký tự", "PASSED"],
            ["11", "test_app.py", "test_index_renders_and_responsive_meta", "Trang chủ GET / trả mã 200, đủ ô nhập, nút mẫu và thẻ viewport", "PASSED"],
            ["12", "test_app.py", "test_removed_and_unknown_pages_404", "Các đường dẫn không tồn tại trả đúng trang lỗi HTTP 404", "PASSED"],
            ["13", "test_app.py", "test_analyze_valid_text", "API POST /analyze trả JSON mã 200 đầy đủ nhãn, xác suất, từ khóa", "PASSED"],
            ["14", "test_app.py", "test_analyze_empty_text", "API POST /analyze từ chối văn bản rỗng với mã HTTP 400", "PASSED"],
            ["15", "test_app.py", "test_analyze_short_text", "API POST /analyze từ chối văn bản quá ngắn với mã HTTP 400", "PASSED"],
            ["16", "test_app.py", "test_analyze_too_long_text", "API POST /analyze chặn văn bản > 10.000 ký tự với mã HTTP 400", "PASSED"],
            ["17", "test_app.py", "test_analyze_when_model_not_loaded", "API trả mã HTTP 503 an toàn khi giả lập trạng thái thiếu mô hình", "PASSED"],
        ],
        col_widths=[1.1, 2.6, 4.4, 6.2, 1.7],
        left_cols=(1, 2, 3)
    )

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # KẾT LUẬN
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "KẾT LUẬN")
    add_p(
        doc,
        "Qua quá trình nghiên cứu cơ sở lý thuyết, khảo sát dữ liệu thực tế, thiết kế thuật toán và triển khai phần mềm, đồ án \"Xây dựng hệ thống phát hiện tin tức giả tiếng Việt sử dụng thuật toán TF-IDF kết hợp Multinomial Naive Bayes\" đã hoàn thành toàn diện các mục tiêu đề ra với những kết quả cụ thể sau:"
    )
    add_bullet(doc, "Đã làm chủ và trình bày hệ thống cơ sở toán học của phương pháp trích xuất đặc trưng văn bản Sublinear TF-IDF chuẩn hóa L2 kết hợp thuật toán phân loại xác suất Multinomial Naive Bayes trong không gian logarit và kỹ thuật tách từ tiếng Việt bằng Underthesea.", "Về mặt lý thuyết và thuật toán: ")
    add_bullet(doc, "Đã thực hiện khám phá dữ liệu chuyên sâu trên bộ dữ liệu ViFN V2 (2.502 mẫu ban đầu), phát hiện kịp thời 608 mẫu trùng lặp (bao gồm 156 mẫu rò rỉ trực tiếp giữa tập Train và Validation gốc). Hệ thống đã xây dựng pipeline tiền xử lý 7 bước bảo toàn dấu tiếng Việt và từ phủ định, chuẩn hóa thành 1.892 mẫu độc lập và phân chia Stratified 70/15/15 (1.324 Train / 284 Val / 284 Test) đảm bảo 0% rò rỉ dữ liệu.", "Về mặt xử lý dữ liệu khoa học: ")
    add_bullet(doc, f"Đã thực nghiệm Grid Search trên 90 cấu hình tham số, xác định được bộ tham số tối ưu (max_features = {bp['max_features']:,}, ngram_range = {bp['ngram_range']}, min_df = {bp['min_df']}, alpha = {bp['alpha']}, từ điển {mi['vocab_size']:,} từ) đạt F1-macro {vm['f1_macro']:.4f} trên tập Validation. Trên tập Test độc lập, mô hình đạt Accuracy {tm['accuracy']*100:.2f}%, F1-macro {tm['f1_macro']:.4f}, đặc biệt đạt Recall {pc['0']['recall']*100:.2f}% ở lớp Tin thật và Precision {pc['1']['precision']*100:.2f}% ở lớp Tin giả.", "Về mặt kết quả thực nghiệm: ")
    add_bullet(doc, "Đã đóng gói mô hình thành ứng dụng Web Flask giao diện tinh gọn, trực quan, tốc độ phản hồi mili-giây, cung cấp thanh xác suất trực quan, diễn giải mức độ tin cậy thống kê cùng Top 10 từ khóa TF-IDF giải thích kết quả, đồng thời vượt qua 100% (17/17) kịch bản kiểm thử tự động bằng Pytest.", "Về mặt ứng dụng và kiểm thử phần mềm: ")
    add_p(
        doc,
        "Bên cạnh các kết quả đạt được, đề tài cũng thẳng thắn nhìn nhận một số hạn chế khách quan: (1) Quy mô tập dữ liệu sau khử trùng lặp còn khá khiêm tốn (1.892 mẫu) và tồn tại độ lệch lớp (66% Tin thật – 34% Tin giả), khiến Recall của lớp Tin giả mới dừng ở mức 67,71%; "
        "(2) Một số mẫu Tin thật trong dữ liệu gốc chứa tên cơ quan báo chí ở cuối bài tạo ra đặc trưng tắt (shortcut feature); "
        "(3) Biểu diễn Túi từ TF-IDF và giả định độc lập từ của Naive Bayes chưa phân tích được ngữ cảnh sâu, câu châm biếm hoặc mâu thuẫn logic thực tế ngoài văn bản."
    )
    add_p(
        doc,
        "Hướng phát triển tiếp theo của đề tài là mở rộng thu thập và cân bằng kho dữ liệu tin tức giả tiếng Việt đa lĩnh vực (loại bỏ nhãn nguồn báo chí để buộc mô hình học thuần túy trên văn phong và nội dung), "
        "kết hợp bổ sung các đặc trưng hình thái văn bản (tỷ lệ dấu chấm than, chữ in hoa, từ khóa giật tít) và đối sánh thực nghiệm mở rộng với các mô hình phân loại tuyến tính như Logistic Regression hoặc Linear SVM có trọng số cân bằng lớp (class_weight = 'balanced')."
    )

    # ═══════════════════════════════════════════════════════════════════════
    # TÀI LIỆU THAM KHẢO
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "TÀI LIỆU THAM KHẢO")
    refs = [
        "1. Huỳnh Tuấn, Bộ dữ liệu ViFN - Vietnamese Fake News Datasets Ver2, GitHub Repository: https://github.com/huynhtuan0106/ViFN-Vietnamese_Fake_New_Datasets_Ver2",
        "2. Pedregosa, F. et al. (2011), \"Scikit-learn: Machine Learning in Python\", Journal of Machine Learning Research, 12, pp. 2825–2830. Tài liệu trực tuyến (TfidfVectorizer & MultinomialNB): https://scikit-learn.org/stable/",
        "3. Vũ Anh, Underthesea - Vietnamese NLP Toolkit (Word Tokenization), GitHub Repository: https://github.com/undertheseanlp/underthesea",
        "4. Pallets Projects, Flask Web Development Framework Documentation (v3.1): https://flask.palletsprojects.com/",
        "5. McKinney, W. & Pandas Development Team, Pandas & NumPy Official Documentation: https://pandas.pydata.org/ ; https://numpy.org/",
        "6. Shu, K., Sliva, A., Wang, S., Tang, J., & Liu, H. (2017), \"Fake News Detection on Social Media: A Data Mining Perspective\", ACM SIGKDD Explorations Newsletter, 19(1), pp. 22–36.",
        "7. Manning, C. D., Raghavan, P., & Schütze, H. (2008), Introduction to Information Retrieval, Cambridge University Press (Chapter 6: Scoring, Term Weighting, and the Vector Space Model; Chapter 13: Text Classification and Naive Bayes): https://nlp.stanford.edu/IR-book/",
        "8. McCallum, A., & Nigam, K. (1998), \"A Comparison of Event Models for Naive Bayes Text Classification\", AAAI-98 Workshop on Learning for Text Categorization, pp. 41–48.",
    ]
    for ref in refs:
        add_p(doc, ref, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=5, first_indent_cm=0)

    doc.add_page_break()

    # ═══════════════════════════════════════════════════════════════════════
    # PHỤ LỤC (Đúng mẫu: Hướng dẫn cài đặt + Các Chương trình minh họa)
    # ═══════════════════════════════════════════════════════════════════════
    add_chapter(doc, "PHỤ LỤC")

    add_p(
        doc,
        "Hướng dẫn cài đặt môi trường và vận hành toàn bộ hệ thống trên Windows PowerShell:",
        align=WD_ALIGN_PARAGRAPH.LEFT, bold=True, space_after=4, first_indent_cm=0
    )
    add_code_block(
        doc,
        "# 1. Di chuyển vào thư mục dự án và tạo/kích hoạt môi trường ảo Python\n"
        "cd D:\\NAM3\\Do_an_chuyen_nganh\\FakeNewsDetection\n"
        "python -m venv venv\n"
        ".\\venv\\Scripts\\Activate.ps1\n"
        "pip install -r requirements.txt\n\n"
        "# 2. Thực thi tuần tự pipeline Khám phá -> Tiền xử lý -> Huấn luyện -> Đánh giá\n"
        ".\\venv\\Scripts\\python.exe src/eda.py\n"
        ".\\venv\\Scripts\\python.exe scripts/prepare_data.py\n"
        ".\\venv\\Scripts\\python.exe src/train.py\n"
        ".\\venv\\Scripts\\python.exe src/evaluate.py\n\n"
        "# 3. Chạy bộ 17 kịch bản kiểm thử tự động Pytest\n"
        ".\\venv\\Scripts\\pytest.exe -v tests/\n\n"
        "# 4. Khởi chạy ứng dụng Web Flask (mở trình duyệt tại http://127.0.0.1:5000)\n"
        ".\\venv\\Scripts\\python.exe main.py"
    )

    illustrations = [
        ("Chương trình minh họa 1. Module tiền xử lý văn bản tiếng Việt (src/preprocess.py)", os.path.join(BASE_DIR, "src", "preprocess.py")),
        ("Chương trình minh họa 2. Module huấn luyện và tối ưu Grid Search (src/train.py)", os.path.join(BASE_DIR, "src", "train.py")),
        ("Chương trình minh họa 3. Module suy luận và giải thích từ khóa (src/predict.py)", os.path.join(BASE_DIR, "src", "predict.py")),
        ("Chương trình minh họa 4. Backend Flask phục vụ giao diện phân tích (app/routes.py)", os.path.join(BASE_DIR, "app", "routes.py")),
    ]
    for title, fpath in illustrations:
        add_h2(doc, title)
        with open(fpath, encoding="utf-8") as src_f:
            code_content = src_f.read().strip()
        add_code_block(doc, code_content)

    os.makedirs(DOCS_DIR, exist_ok=True)
    try:
        doc.save(OUTPUT_DOCX)
        print(f"Da tao bao cao chi tiet thanh cong: {OUTPUT_DOCX}")
    except PermissionError:
        alt_docx = os.path.join(DOCS_DIR, "BAO_CAO_DO_AN_CHUAN.docx")
        doc.save(alt_docx)
        print(
            f"Tep '{OUTPUT_DOCX}' dang mo trong Word nen da xuat ban moi tai: {alt_docx}"
        )


if __name__ == "__main__":
    build_report()
