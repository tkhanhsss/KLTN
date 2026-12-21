"""Rewrite Mở đầu, Chương 1 (mở rộng cơ sở lý luận & tổng quan nghiên cứu dạng văn xuôi),
Chương 2 (mở rộng chiều sâu khảo sát, thiết kế kiến trúc, ETL & kiểm thử),
Chương 3 (sơ thảo), Kết luận và Tài liệu tham khảo directly into
`docs/report/mau-bao-cao-chuan.docx` while preserving 100% of the user's
Cover Page (logo, school/student info), TOC/TOF/TOT fields, and Abbreviations table.

Writing style: natural, rigorous, calm Vietnamese academic prose (clear sentences,
coherent paragraphs, clean scannable tables, zero AI bold-colon bullet templates,
zero hype phrasing).

Strictly uses ONLY existing Word styles in the template:
  CTDT-H0, CTDT-H1, CTDT-H2, CTDT-H3, CTDT-Text, CTDT-Bullet1, CTDT-Bullet2,
  CTDT-Bang, CTDT-Hinh, CTDT-NumerRef, Normal, Table Grid
"""

from __future__ import annotations

import argparse
from pathlib import Path
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parent.parent
REPORT_DOCX = ROOT / "docs" / "report" / "mau-bao-cao-chuan.docx"
FIG_DIR = ROOT / "docs" / "figures"

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def add_h0(doc: Document, title: str, page_break_before: bool = False):
    p = doc.add_paragraph(title, style="CTDT-H0")
    p.paragraph_format.keep_with_next = True
    if page_break_before:
        p.paragraph_format.page_break_before = True
    return p


def add_h1(doc: Document, title: str, page_break_before: bool = True):
    # CTDT-H1 auto-prepends "CHƯƠNG N. "
    p = doc.add_paragraph(title, style="CTDT-H1")
    p.paragraph_format.keep_with_next = True
    if page_break_before:
        p.paragraph_format.page_break_before = True
    return p


def add_h2(doc: Document, title: str):
    # CTDT-H2 auto-prepends "X.Y "
    p = doc.add_paragraph(title, style="CTDT-H2")
    p.paragraph_format.keep_with_next = True
    return p


def add_h3(doc: Document, title: str):
    # CTDT-H3 auto-prepends "X.Y.Z "
    p = doc.add_paragraph(title, style="CTDT-H3")
    p.paragraph_format.keep_with_next = True
    return p


def add_subhead(doc: Document, title: str):
    """Subheading inside MỞ ĐẦU / KẾT LUẬN using native CTDT-Text (bold, no indent), no invented style."""
    p = doc.add_paragraph(style="CTDT-Text")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    return p


def add_text(doc: Document, text: str):
    p = doc.add_paragraph(style="CTDT-Text")
    p.add_run(text)
    return p


def add_bullet(doc: Document, text: str, level: int = 2):
    """Clean plain bullet (without repetitive bold-colon prefix)."""
    style_name = "CTDT-Bullet1" if level == 1 else "CTDT-Bullet2"
    p = doc.add_paragraph(style=style_name)
    p.add_run(text)
    return p


def add_figure(doc: Document, img_path: Path, caption_text: str, width_cm: float = 15.8) -> None:
    p_img = doc.add_paragraph(style="CTDT-Text")
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Cm(0)
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Cm(width_cm))
    # CTDT-Hinh auto-prepends "Hình N "; template convention starts text with "- "
    doc.add_paragraph(f"- {caption_text}", style="CTDT-Hinh")


def remove_cell_shading(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for shd in list(tcPr.findall(qn("w:shd"))):
        tcPr.remove(shd)


def set_cell_margins(cell, top=55, bottom=55, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in list(tcPr.findall(qn("w:tcMar"))):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_width_exact(cell, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(round(width_cm * 566.9291))))
    tcW.set(qn("w:type"), "dxa")


def add_styled_table(
    doc: Document,
    caption_text: str | None,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    col_aligns: list[str] | None = None,
) -> None:
    """Create a clean Table Grid using pure CTDT-Text (13pt, indent=0) and zero cell shading."""
    if caption_text is not None:
        p_cap = doc.add_paragraph(caption_text, style="CTDT-Bang")
        p_cap.paragraph_format.keep_with_next = True

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    ctdt_text = doc.styles["CTDT-Text"]

    hdr_row = table.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))

    for idx, text in enumerate(headers):
        cell = hdr_row.cells[idx]
        set_cell_width_exact(cell, col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=55, bottom=55, left=70, right=70)
        remove_cell_shading(cell)
        p = cell.paragraphs[0]
        p.style = ctdt_text
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.bold = True

    align_map = {
        "L": WD_ALIGN_PARAGRAPH.LEFT,
        "C": WD_ALIGN_PARAGRAPH.CENTER,
        "R": WD_ALIGN_PARAGRAPH.RIGHT,
        "J": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    aligns = col_aligns or ["L"] * len(headers)

    for r_i, r_vals in enumerate(rows):
        row = table.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_total = bool(r_vals and str(r_vals[0]).startswith("Tổng"))
        for c_i, val in enumerate(r_vals):
            cell = row.cells[c_i]
            set_cell_width_exact(cell, col_widths_cm[c_i])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=45, bottom=45, left=70, right=70)
            remove_cell_shading(cell)
            p = cell.paragraphs[0]
            p.style = ctdt_text
            p.alignment = align_map.get(aligns[c_i], WD_ALIGN_PARAGRAPH.LEFT)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(1.5)
            r = p.add_run(str(val))
            if is_total:
                r.bold = True


def enable_update_fields_on_open(doc: Document) -> None:
    settings = doc.settings.element
    existing = settings.find(qn("w:updateFields"))
    if existing is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)
    else:
        existing.set(qn("w:val"), "true")


def build_report(source_docx: Path, output_docx: Path) -> None:
    # Open the current report directly so Page 1 (user's APD cover/logo/info),
    # TOC, TOF, TOT, and Abbreviations table remain 100% preserved
    doc = Document(str(source_docx))
    body = doc.element.body
    children = list(body)

    idx_mo_dau = None
    for i, el in enumerate(children):
        if el.tag.endswith("}p"):
            txt = "".join(t.text or "" for t in el.findall(f".//{{{NS_W}}}t")).strip()
            if txt == "MỞ ĐẦU":
                idx_mo_dau = i
                break
    assert idx_mo_dau is not None, "Anchor paragraph 'MỞ ĐẦU' not found"

    # Remove everything from MỞ ĐẦU onward, keeping trailing body <w:sectPr>
    for el in children[idx_mo_dau:]:
        if not el.tag.endswith("}sectPr"):
            body.remove(el)

    # =========================================================================
    # MỞ ĐẦU
    # =========================================================================
    add_h0(doc, "MỞ ĐẦU")

    add_subhead(doc, "1. Lý do chọn đề tài")
    add_text(
        doc,
        "Trong bối cảnh thương mại quốc tế cạnh tranh ngày càng cao, dữ liệu tờ khai hải quan trở thành nguồn thông tin khách quan giúp doanh nghiệp theo dõi dòng chảy xuất khẩu. Từ nguồn dữ liệu này, doanh nghiệp có thể nắm bắt quy mô kim ngạch, cơ cấu thị trường, nhóm mặt hàng chủ lực cũng như năng lực mua hàng của từng đối tác nhập khẩu. Tuy nhiên, trên thực tế nhiều đơn vị vẫn tổng hợp dữ liệu hải quan thủ công bằng bảng tính, gây mất thời gian và khó duy trì định nghĩa chỉ tiêu thống nhất qua các kỳ báo cáo.",
    )
    add_text(
        doc,
        "Khảo sát bộ dữ liệu tờ khai hải quan xuất khẩu ngành hàng tiêu dùng nhanh (FMCG) nhóm rau quả chế biến thuộc Chương 20 HS trong giai đoạn từ 03/02/2026 đến 31/08/2026 cho thấy nhiều vấn đề chất lượng đáng chú ý. Tập dữ liệu gồm 101.977 dòng hàng trên 36.684 tờ khai, với tổng kim ngạch khai báo đạt 1.368,59 triệu USD. Tên nhà nhập khẩu xuất hiện dưới 5.734 cách viết khác nhau, trong đó có nhiều biến thể dấu câu, hậu tố doanh nghiệp và các giao dịch khách lẻ tại sân bay. Bên cạnh đó, dữ liệu còn có 7.453 dòng khuyết tên quốc gia nhập khẩu, 14.885 dòng ghi nhận giao dịch trong nước, 58.048 dòng mã số thuế bị mất chữ số 0 ở đầu và 7.912 dòng đơn vị tính bị ghi nhầm từ thùng carton sang barrel.",
    )
    add_text(
        doc,
        "Đáng chú ý hơn, rà soát chi tiết phát hiện 623 dòng có bất thường nghiêm trọng về đơn giá và trị giá USD. Nhóm bản ghi này chỉ chiếm 0,61% tổng số dòng nhưng làm chênh lệch tới 92,15 triệu USD, tương đương 6,73% tổng kim ngạch khai báo, khiến xu hướng tăng trưởng tháng 2 và tháng 5/2026 bị sai lệch rõ rệt nếu phân tích trực tiếp từ dữ liệu thô. Xuất phát từ yêu cầu chuẩn hóa nền tảng dữ liệu trước khi khai thác báo cáo quản trị, đề tài “Xây dựng Customer & Market Data Mart cho hoạt động xuất khẩu FMCG Việt Nam nhóm rau quả chế biến từ dữ liệu hải quan giai đoạn tháng 02–08/2026” được thực hiện theo định hướng Kỹ thuật dữ liệu (Data Engineering).",
    )

    add_subhead(doc, "2. Mục tiêu nghiên cứu")
    add_text(
        doc,
        "Mục tiêu tổng quát của khóa luận là thiết kế, xây dựng và kiểm chứng hệ thống Customer & Market Data Mart từ dữ liệu hải quan xuất khẩu Chương 20 HS giai đoạn tháng 02 đến tháng 08/2026. Hệ thống nhằm chuẩn hóa dữ liệu theo mô hình đa chiều, hỗ trợ cập nhật tăng dần theo tháng, bảo đảm tính nhất quán qua đối soát tự động và phục vụ phân tích thị trường, sản phẩm cùng khách hàng nhập khẩu.",
    )
    add_text(doc, "Để thực hiện mục tiêu trên, khóa luận tập trung vào năm nhiệm vụ cụ thể:")
    add_bullet(doc, "Khảo sát toàn diện cấu trúc, độ phủ và lượng hóa các nhóm lỗi tồn tại trong bộ dữ liệu nguồn 101.977 dòng.")
    add_bullet(doc, "Thiết kế kiến trúc lưu trữ ba tầng (Raw, Staging, Mart) và lược đồ hình sao (Star Schema) theo phương pháp Kimball, xác định rõ mức chi tiết dữ liệu (Grain) và hệ thống khóa thay thế.")
    add_bullet(doc, "Xây dựng quy trình ETL cục bộ bằng Python, Parquet và DuckDB để nạp phân vùng theo tháng, chuẩn hóa danh mục, ẩn danh doanh nghiệp xuất khẩu và gắn cờ chất lượng kép.")
    add_bullet(doc, "Thiết lập bộ kiểm thử tự động bằng Pytest và SQL gồm kiểm tra chất lượng dữ liệu, đối soát ba tầng, kiểm thử tái chạy lũy đẳng, sáu kịch bản kiểm thử lỗi chủ đích và đo hiệu năng truy vấn.")
    add_bullet(doc, "Xây dựng hệ thống năm chỉ tiêu phân tích chuẩn, trực quan hóa trên Power BI Desktop và minh họa ứng dụng cho doanh nghiệp sản xuất gia công (OEM) nước ép trái cây nhóm HS 2009 vào thị trường Hoa Kỳ.")

    add_subhead(doc, "3. Câu hỏi nghiên cứu")
    add_text(
        doc,
        "Khóa luận xoay quanh ba câu hỏi nghiên cứu có thể kiểm chứng bằng bằng chứng kỹ thuật và số liệu thực nghiệm. Thứ nhất, Customer & Market Data Mart cần được tổ chức theo kiến trúc phân tầng, mức chi tiết dữ liệu và quy trình ETL theo tháng như thế nào để biến đổi dữ liệu hải quan thô sang trạng thái chuẩn hóa và có thể tái chạy an toàn. Thứ hai, hệ thống quy tắc kiểm tra chất lượng, kiểm thử lỗi chủ đích và đối soát tự động giúp phát hiện khuyết tật dữ liệu, minh bạch chênh lệch giữa số liệu khai báo gốc với số liệu phân tích sạch và cải thiện tốc độ truy vấn ra sao. Thứ ba, từ hạ tầng Data Mart đã xây dựng, năm chỉ tiêu phân tích cung cấp những góc nhìn thực tiễn nào về cơ cấu thị trường, mức độ tập trung (HHI) và nhóm khách hàng nhập khẩu trọng điểm.",
    )

    add_subhead(doc, "4. Đối tượng, phạm vi và bảo mật dữ liệu")
    add_text(
        doc,
        "Đối tượng nghiên cứu của đề tài là quy trình thiết kế mô hình dữ liệu đa chiều, xây dựng luồng xử lý ETL phân vùng theo tháng, cơ chế kiểm soát chất lượng dữ liệu và hệ thống chỉ tiêu phân tích thị trường, khách hàng xuất khẩu. Phạm vi triển khai được giới hạn cụ thể như sau:",
    )
    add_bullet(doc, "Về mặt hàng: tập trung vào nhóm chế phẩm từ rau, quả và hạt thuộc Chương 20 HS, gồm 85 mã HS 8 chữ số nằm trong 9 nhóm HS 4 chữ số từ 2001 đến 2009.")
    add_bullet(doc, "Về thời gian: khóa cứng bảy tháng có dữ liệu đầy đủ từ ngày 03/02/2026 đến ngày 31/08/2026, tách thành bảy phân vùng tháng từ 2026-02 đến 2026-08.")
    add_bullet(doc, "Về công nghệ: sử dụng ngăn xếp công cụ mã nguồn mở cục bộ gồm Python 3.13 (quản lý môi trường bằng uv), PyArrow/Parquet, DuckDB, Pytest và Power BI Desktop; không mở rộng sang cụm xử lý phân tán trên đám mây hay mô hình học máy dự báo nhằm bảo đảm chiều sâu kỹ thuật trong khung thời gian khóa luận.")
    add_text(
        doc,
        "Về đạo đức và bảo mật dữ liệu, nguồn dữ liệu do đơn vị thực tập cung cấp phục vụ mục đích nghiên cứu học thuật. Toàn bộ thông tin nhận diện doanh nghiệp xuất khẩu Việt Nam (mã số thuế, tên, địa chỉ, số điện thoại) được ẩn danh tại tầng Staging và Mart thành mã định danh EXP_0001 đến EXP_1254. Tên nhà nhập khẩu nước ngoài được đơn vị thực tập cho phép hiển thị nhằm phục vụ phân tích đối tác. Tệp dữ liệu gốc và cơ sở dữ liệu đầy đủ bị chặn khỏi kho mã nguồn Git thông qua tệp .gitignore; thay vào đó, kho mã đi kèm tập mẫu 525 dòng đã ẩn danh để hỗ trợ chạy kiểm chứng độc lập. Các kết quả phân tích chỉ phản ánh phạm vi bảy tháng nghiên cứu, không khái quát cho kim ngạch quốc gia cả năm.",
    )

    add_subhead(doc, "5. Phương pháp nghiên cứu")
    add_text(
        doc,
        "Khóa luận kết hợp nghiên cứu tài liệu và thực nghiệm kỹ thuật. Trước hết, đề tài kế thừa khung lý thuyết về kho dữ liệu và mô hình hóa đa chiều của Inmon [1] và Kimball [2], khung quản trị chất lượng dữ liệu DAMA-DMBOK [3], nguyên tắc xây dựng hệ thống dữ liệu tin cậy của Kleppmann [4], phương pháp hợp nhất thực thể của Christen [7] và danh mục mã HS theo Thông tư 31/2022/TT-BTC [12]. Trên nền tảng đó, nghiên cứu triển khai thực nghiệm thiết kế kho dữ liệu DuckDB, viết mã SQL và Python, kiểm chứng tự động bằng Pytest và đo thời gian xử lý thực tế trước khi khai thác năm chỉ tiêu trên Power BI Desktop.",
    )

    add_subhead(doc, "6. Kết cấu báo cáo")
    add_text(doc, "Ngoài phần Mở đầu, Kết luận và kiến nghị cùng Tài liệu tham khảo, nội dung chuyên môn của khóa luận được tổ chức thành ba chương:")
    add_bullet(doc, "Chương 1: Cơ sở lý luận và tổng quan nghiên cứu. Trình bày nền tảng về kho dữ liệu, Data Mart, mô hình đa chiều Star Schema, quy trình ETL, quản lý chất lượng dữ liệu, đặc thù dữ liệu hải quan Chương 20 HS và tổng quan các nghiên cứu liên quan.")
    add_bullet(doc, "Chương 2: Thiết kế và xây dựng Customer & Market Data Mart. Trình bày kết quả khảo sát dữ liệu nguồn, thiết kế kiến trúc ba tầng, mô hình Star Schema, quy trình nạp dữ liệu phân vùng theo tháng và kết quả kiểm thử chất lượng, đối soát ba tầng.")
    add_bullet(doc, "Chương 3: Đánh giá Data Mart và ứng dụng phân tích thị trường, khách hàng. Trình bày kết quả đo hiệu năng Benchmark, phân tích năm chỉ tiêu kinh doanh, định hướng trực quan hóa Dashboard Power BI và tình huống minh họa thị trường Hoa Kỳ nhóm HS 2009.")

    # =========================================================================
    # CHƯƠNG 1. CƠ SỞ LÝ LUẬN VÀ TỔNG QUAN NGHIÊN CỨU
    # =========================================================================
    add_h1(doc, "CƠ SỞ LÝ LUẬN VÀ TỔNG QUAN NGHIÊN CỨU")

    # 1.1
    add_h2(doc, "Tổng quan về kho dữ liệu và Data Mart")

    add_h3(doc, "Khái niệm Data Warehouse và Data Mart")
    add_text(
        doc,
        "Trong hệ thống thông tin của tổ chức và doanh nghiệp, dữ liệu thường được sinh ra từ các hệ thống xử lý giao dịch trực tuyến (Online Transaction Processing – OLTP) như phần mềm bán hàng, kế toán, quản trị nguồn lực doanh nghiệp hay hệ thống khai báo hải quan điện tử. Các hệ thống OLTP được tối ưu để ghi nhận nhanh, chính xác và đồng thời từng giao dịch đơn lẻ với số lượng bản ghi thao tác nhỏ, cấu trúc bảng chuẩn hóa cao nhằm hạn chế dư thừa dữ liệu và tránh xung đột cập nhật. Tuy nhiên, khi doanh nghiệp cần thực hiện các truy vấn phân tích phức tạp như tổng hợp hàng trăm nghìn dòng giao dịch lịch sử qua nhiều tháng, so sánh cơ cấu thị trường hay đánh giá năng lực mua hàng của hàng nghìn đối tác, việc truy vấn trực tiếp trên cơ sở dữ liệu tác nghiệp vừa gây chậm trễ, vừa ảnh hưởng đến hiệu năng vận hành của hệ thống chính.",
    )
    add_text(
        doc,
        "Để giải quyết mâu thuẫn giữa yêu cầu ghi nhận giao dịch và yêu cầu phân tích lịch sử, kiến trúc hệ thống xử lý phân tích trực tuyến (Online Analytical Processing – OLAP) và kho dữ liệu (Data Warehouse) đã ra đời. Kho dữ liệu là một không gian lưu trữ tách biệt, chuyên phục vụ việc tích hợp dữ liệu từ một hoặc nhiều nguồn khác nhau và tối ưu hóa cho các truy vấn đọc, tổng hợp, lọc đa chiều [1], [2]. Sự khác biệt căn bản giữa hai môi trường OLTP và OLAP được hệ thống hóa tại Bảng 1.",
    )

    add_styled_table(
        doc,
        "So sánh đặc trưng hệ thống xử lý giao dịch (OLTP) và hệ thống phân tích (OLAP)",
        ["Tiêu chí so sánh", "Hệ thống tác nghiệp (OLTP)", "Hệ thống phân tích / Kho dữ liệu (OLAP)"],
        [
            ["Mục tiêu chính", "Ghi nhận và xử lý nhanh các nghiệp vụ phát sinh hằng ngày (thêm, sửa, xóa từng bản ghi).", "Tổng hợp, tra cứu lịch sử, phát hiện xu hướng và hỗ trợ ra quyết định quản trị."],
            ["Mô hình dữ liệu", "Mô hình quan hệ chuẩn hóa cao (3NF) để giảm dư thừa và bảo đảm toàn vẹn giao dịch.", "Mô hình đa chiều (Star Schema, Snowflake) có phi chuẩn hóa kiểm soát nhằm tối ưu đọc."],
            ["Phạm vi thời gian", "Chủ yếu lưu dữ liệu hiện hành hoặc lịch sử ngắn hạn để giữ bảng nhẹ.", "Lưu chuỗi lịch sử dài theo ngày, tháng, quý, năm phục vụ so sánh liên kỳ."],
            ["Đặc điểm truy vấn", "Truy vấn ngắn, chạm ít dòng nhưng tần suất ghi đồng thời rất cao.", "Truy vấn quét lượng dòng lớn, nhiều phép nhóm (GROUP BY), cộng dồn và nối bảng chiều."],
            ["Cơ chế cập nhật", "Cập nhật liên tục theo thời gian thực ngay khi phát sinh giao dịch.", "Cập nhật định kỳ theo lô (theo ngày, tuần hoặc tháng) qua quy trình ETL có kiểm soát."],
        ],
        col_widths_cm=[3.3, 6.6, 6.7],
        col_aligns=["L", "L", "L"],
    )

    add_text(
        doc,
        "Theo định nghĩa kinh điển của Bill Inmon [1] và được tổng hợp trong khung tri thức quản trị dữ liệu DAMA-DMBOK [3], một kho dữ liệu hoàn chỉnh hội tụ bốn đặc trưng cốt lõi. Thứ nhất là tính hướng chủ đề (Subject-Oriented), nghĩa là dữ liệu được sắp xếp xoay quanh các chủ thể quản trị cốt lõi như khách hàng, thị trường, sản phẩm hay nhà cung cấp, thay vì tổ chức phân tán theo từng màn hình ứng dụng tác nghiệp. Thứ hai là tính tích hợp (Integrated), thể hiện qua việc đồng nhất quy ước đặt tên, kiểu dữ liệu, đơn vị đo lường và bảng mã danh mục từ các nguồn rời rạc về một chuẩn duy nhất trước khi đưa vào lưu trữ phân tích.",
    )
    add_text(
        doc,
        "Thứ ba là tính biến thiên theo thời gian (Time-Variant), tức là mọi bản ghi sự kiện trong kho dữ liệu đều gắn liền với một mốc thời gian xác định để phản ánh trạng thái lịch sử và cho phép phân tích xu hướng tăng trưởng qua các kỳ. Thứ tư là tính bất biến (Non-Volatile), nghĩa là dữ liệu sau khi đã đi qua bước làm sạch, kiểm chứng và nạp vào kho sẽ không bị người dùng cuối chỉnh sửa hay xóa bỏ tùy tiện trong quá trình khai thác; mọi thay đổi chỉ diễn ra theo chu kỳ nạp có kiểm soát và có nhật ký kiểm toán đi kèm.",
    )
    add_text(
        doc,
        "Trong kiến trúc kho dữ liệu, Data Mart được hiểu là một phân khu lưu trữ hướng chủ đề có phạm vi gọn hơn, được thiết kế chuyên biệt để phục vụ trực tiếp một bộ phận nghiệp vụ hoặc một nhóm bài toán phân tích xác định như kinh doanh, tiếp thị, chuỗi cung ứng hay xuất nhập khẩu [2]. Xét theo mối quan hệ với kho dữ liệu tổng thể, tài liệu chuyên ngành thường chia Data Mart thành ba dạng: Data Mart phụ thuộc (Dependent Data Mart, trích xuất từ kho dữ liệu doanh nghiệp trung tâm), Data Mart độc lập (Independent Data Mart, xây dựng trực tiếp từ dữ liệu nguồn tác nghiệp hoặc dữ liệu bên ngoài để giải quyết nhanh bài toán ưu tiên) và Data Mart lai (Hybrid Data Mart, kết hợp cả nguồn từ kho trung tâm lẫn tệp dữ liệu ngoài doanh nghiệp).",
    )
    add_text(
        doc,
        "Trong phạm vi khóa luận, Customer & Market Data Mart thuộc mô hình Data Mart độc lập hướng chủ đề, được xây dựng trực tiếp từ dữ liệu tờ khai hải quan xuất khẩu Chương 20 HS do đơn vị thực tập cung cấp. Thiết kế này vừa giúp giải quyết trọng tâm bài toán theo dõi thị trường, mặt hàng và nhà nhập khẩu trong khung thời gian khóa luận, vừa tuân thủ quy ước bảng chiều chuẩn để sẵn sàng tích hợp vào kho dữ liệu lớn hơn của doanh nghiệp trong tương lai.",
    )

    add_h3(doc, "Vai trò của Data Mart trong hoạt động phân tích và hỗ trợ ra quyết định")
    add_text(
        doc,
        "Đối với hoạt động xuất khẩu có nguồn dữ liệu hải quan biến động theo từng tháng và tồn tại nhiều nhiễu nghiệp vụ, Data Mart đóng vai trò cầu nối thiết yếu giữa lớp dữ liệu thô và lớp báo cáo quản trị. Vai trò đầu tiên và quan trọng nhất là thiết lập một nguồn chân lý thống nhất (Single Source of Truth) cho toàn bộ chỉ tiêu phân tích. Khi các định nghĩa về kim ngạch gốc, kim ngạch sạch, cách đếm số tờ khai duy nhất hay phân loại thị trường quốc tế được cố định trong tầng lưu trữ, mọi báo cáo ở các phòng ban khác nhau đều trích xuất ra cùng một kết quả nhất quán, chấm dứt tình trạng sai lệch số liệu khi từng cá nhân tự tổng hợp trên bảng tính rời rạc.",
    )
    add_text(
        doc,
        "Thứ hai, Data Mart tách bạch hoàn toàn công đoạn kỹ thuật xử lý dữ liệu phức tạp khỏi công cụ trực quan hóa (Business Intelligence – BI). Thay vì phải lặp lại các thao tác lọc khách lẻ, gộp biến thể tên công ty nhập khẩu, khôi phục mã số thuế hay kiểm tra bất thường đơn giá mỗi khi cập nhật báo cáo tháng mới trong Power BI hoặc Excel, toàn bộ quy tắc này được tự động hóa một lần duy nhất trong quy trình ETL. Nhờ đó, bộ phận phân tích kinh doanh có thể tập trung thời gian vào việc diễn giải thị trường và tìm kiếm khách hàng mục tiêu thay vì xử lý dữ liệu thủ công.",
    )
    add_text(
        doc,
        "Thứ ba, nhờ cấu trúc đa chiều tối ưu cho đọc và các bảng tổng hợp sẵn theo kỳ, Data Mart đáp ứng tốt các thao tác tương tác trực quan như lọc theo khu vực địa lý, khoan sâu từ nhóm mã HS 4 chữ số xuống mã 8 chữ số hoặc đối chiếu hành vi mua hàng của từng đối tác B2B với độ trễ phản hồi chỉ tính bằng mili-giây. Cuối cùng, Data Mart bảo đảm năng lực truy vết nguồn gốc dữ liệu (Data Lineage) và khả năng kiểm toán: bất kỳ con số tổng hợp nào trên biểu đồ đều có thể lần ngược về từng dòng hàng chi tiết trong bảng sự kiện và đối chiếu khớp với tệp dữ liệu nguồn ban đầu.",
    )

    add_h3(doc, "Các cách tiếp cận xây dựng kho dữ liệu – Inmon và Kimball")
    add_text(
        doc,
        "Trong lịch sử phát triển của kỹ thuật kho dữ liệu, hai trường phái thiết kế kiến trúc có ảnh hưởng sâu rộng nhất là cách tiếp cận từ trên xuống (Top-down) do Bill Inmon đề xuất trong kiến trúc Corporate Information Factory (CIF) [1] và cách tiếp cận từ dưới lên (Bottom-up) do Ralph Kimball hệ thống hóa trong kiến trúc Dimensional Data Warehouse Bus [2]. Cả hai phương pháp đều hướng tới mục tiêu cuối cùng là cung cấp dữ liệu tích hợp, tin cậy cho phân tích quản trị, nhưng khác nhau rõ rệt ở trình tự triển khai, cấu trúc mô hình trung tâm và chi phí khởi tạo.",
    )
    add_text(
        doc,
        "Theo trường phái Inmon, doanh nghiệp cần thiết kế và xây dựng trước một kho dữ liệu tập trung toàn tổ chức (Enterprise Data Warehouse – EDW) theo mô hình quan hệ chuẩn hóa dạng chuẩn ba (3NF) nhằm làm lớp tích hợp chuẩn mực và tránh dư thừa dữ liệu trên quy mô toàn doanh nghiệp. Sau khi lớp EDW ổn định, dữ liệu mới tiếp tục được trích xuất và chuyển đổi thành các Data Mart phụ thuộc cho từng phòng ban. Ngược lại, trường phái Kimball ưu tiên xây dựng trực tiếp các Data Mart đa chiều (Star Schema) bám sát từng quy trình nghiệp vụ cốt lõi có giá trị kinh doanh trước, sau đó liên kết các Data Mart với nhau thông qua ma trận Bus (Enterprise Data Warehouse Bus Matrix) và các bảng chiều dùng chung (Conformed Dimensions) như thời gian, sản phẩm, thị trường và khách hàng [2], [5]. Những điểm khác biệt trọng yếu giữa hai phương pháp được đối chiếu tại Bảng 2.",
    )

    add_styled_table(
        doc,
        "So sánh phương pháp tiếp cận xây dựng kho dữ liệu Inmon và Kimball",
        ["Tiêu chí", "Phương pháp Inmon (Top-down)", "Phương pháp Kimball (Bottom-up)"],
        [
            ["Trình tự triển khai", "Xây dựng kho dữ liệu doanh nghiệp (EDW) chuẩn hóa trước, sau đó mới trích xuất các Data Mart phụ thuộc.", "Xây dựng trực tiếp từng Data Mart theo chủ đề nghiệp vụ ưu tiên, liên kết dần qua các bảng chiều dùng chung."],
            ["Mô hình dữ liệu lõi", "Mô hình quan hệ chuẩn hóa cao (3NF) ở lớp EDW để tối ưu tích hợp và giảm dư thừa toàn doanh nghiệp.", "Mô hình đa chiều (Star Schema gồm bảng Fact và Dimension) tối ưu trực tiếp cho truy vấn phân tích và BI."],
            ["Thời gian và chi phí", "Chu kỳ triển khai dài, đòi hỏi thiết kế tổng thể toàn tổ chức và nguồn lực đầu tư lớn trước khi có báo cáo đầu tiên.", "Triển khai nhanh theo từng vòng lặp gọn, sớm bàn giao giá trị phân tích và dễ kiểm chứng theo từng giai đoạn."],
            ["Hiệu năng khai thác BI", "Truy vấn trực tiếp tầng 3NF cần nhiều phép nối bảng phức tạp; thường phải bổ sung thêm một lớp nạp sang Data Mart.", "Ít phép nối bảng, dễ hiểu với người phân tích và tương thích trực tiếp với Power BI cùng CSDL hướng cột như DuckDB."],
            ["Khả năng mở rộng", "Kiểm soát tính nhất quán toàn tổ chức chặt chẽ nhưng thay đổi cấu trúc ban đầu khá tốn công.", "Mở rộng linh hoạt bằng cách bổ sung bảng Fact mới dùng chung các bảng Dimension đã chuẩn hóa."],
            ["Mức độ phù hợp đề tài", "Cồng kềnh so với phạm vi một chủ đề phân tích xuất khẩu Chương 20 HS trong thời gian khóa luận.", "Phù hợp để xây Customer & Market Data Mart gọn nhẹ, minh bạch và sẵn sàng mở rộng sang các nhóm hàng khác."],
        ],
        col_widths_cm=[3.2, 6.7, 6.7],
        col_aligns=["L", "L", "L"],
    )

    add_text(
        doc,
        "Đối chiếu các tiêu chí tại Bảng 2 với bối cảnh thực tế của doanh nghiệp xuất khẩu quy mô vừa và nhỏ tại Việt Nam cũng như phạm vi một khóa luận tốt nghiệp, hướng tiếp cận Kimball kết hợp kiến trúc lưu trữ ba tầng Raw – Staging – Mart thể hiện nhiều ưu thế rõ rệt. Cách làm này cho phép tập trung nguồn lực vào việc xử lý sâu chất lượng dữ liệu hải quan, xây dựng mô hình hình sao thân thiện với Power BI Desktop và vẫn bảo lưu khả năng mở rộng bằng các bảng chiều chuẩn (như dim_date, dim_market, dim_product) nếu doanh nghiệp bổ sung thêm dữ liệu của các chương HS nông sản chế biến khác [2], [5].",
    )

    # 1.2
    add_h2(doc, "Mô hình dữ liệu đa chiều")

    add_h3(doc, "Khái niệm mô hình dữ liệu đa chiều")
    add_text(
        doc,
        "Mô hình dữ liệu đa chiều (Dimensional Modeling) là phương pháp thiết kế cấu trúc dữ liệu chuyên biệt cho bài toán phân tích, đặt mục tiêu kép là giúp người dùng nghiệp vụ dễ dàng nắm bắt cấu trúc dữ liệu và giúp hệ quản trị cơ sở dữ liệu thực thi các truy vấn tổng hợp với tốc độ cao [2]. Khác với mô hình quan hệ chuẩn hóa 3NF vốn tách nhỏ thông tin thành hàng chục bảng liên kết dây chuyền để phục vụ ghi dữ liệu an toàn, mô hình đa chiều tổ chức thông tin thành hai nhóm thành phần rõ ràng là thước đo định lượng (Measures/Facts) và ngữ cảnh phân tích (Dimensions).",
    )
    add_text(
        doc,
        "Trong mô hình này, mỗi sự kiện kinh doanh có thể được quan sát giống như một điểm nằm trong không gian nhiều chiều. Đối với hoạt động xuất khẩu rau quả chế biến, một dòng hàng khai báo hải quan đồng thời gắn với chiều thời gian (ngày, tháng, quý), chiều thị trường nhập khẩu (quốc gia, khu vực địa lý, phạm vi quốc tế hay nội địa), chiều sản phẩm (mã HS 8 chữ số, 6 chữ số, 4 chữ số), chiều khách hàng nhập khẩu và chiều doanh nghiệp xuất khẩu. Cách biểu diễn trực quan này cho phép hệ thống BI hỗ trợ mượt mà năm phép toán phân tích OLAP kinh điển:",
    )
    add_bullet(doc, "Phép cắt lát (Slice): cố định một giá trị trên một chiều để quan sát toàn bộ dữ liệu theo các chiều còn lại, ví dụ chỉ xem hoạt động xuất khẩu trong tháng 05/2026 hoặc chỉ xem riêng nhóm nước ép trái cây HS 2009.")
    add_bullet(doc, "Phép lọc khối (Dice): áp đồng thời nhiều điều kiện lọc trên nhiều chiều, ví dụ chọn thị trường Hoa Kỳ kết hợp nhóm sản phẩm HS 2009 và nhóm khách hàng B2B định danh để phục vụ bài toán sàng lọc đối tác.")
    add_bullet(doc, "Phép cuộn lên (Roll-up): tổng hợp dữ liệu từ mức chi tiết lên mức khái quát cao hơn theo phân cấp chiều, chẳng hạn gộp kim ngạch từ 85 mã HS 8 chữ số lên 9 nhóm HS 4 chữ số hoặc từ 167 quốc gia lên 11 khu vực địa lý.")
    add_bullet(doc, "Phép khoan sâu (Drill-down): đi ngược từ tổng quan xuống mức chi tiết hơn để tìm nguyên nhân biến động, ví dụ từ tổng kim ngạch tăng đột biến tháng 5 khoan xuống từng ngày giao dịch và phát hiện cụm lỗi đơn giá ngày 03/05.")
    add_bullet(doc, "Phép xoay chiều (Pivot): hoán đổi các chiều trên hàng và cột của bảng tổng hợp để so sánh chéo, chẳng hạn so sánh cơ cấu 9 nhóm HS4 qua từng tháng từ 2026-02 đến 2026-08.")

    add_h3(doc, "Mô hình Star Schema – bảng Fact và bảng Dimension")
    add_text(
        doc,
        "Lược đồ hình sao (Star Schema) là hiện thực hóa vật lý tiêu chuẩn của mô hình dữ liệu đa chiều [2]. Trong Star Schema, một bảng sự kiện trung tâm (Fact Table) chứa các khóa ngoại kết nối trực tiếp theo quan hệ một–nhiều với các bảng chiều (Dimension Tables) bao quanh, tạo nên hình dáng giống một ngôi sao khi biểu diễn trên sơ đồ thực thể liên kết. Mọi phép truy vấn phân tích trên Star Schema đều chỉ cần đi qua một bước nối trực tiếp từ bảng Fact tới các bảng Dimension liên quan, tránh được các chuỗi nối sâu nhiều cấp.",
    )
    add_text(
        doc,
        "Theo phân loại của Kimball [2], bảng Fact được chia thành ba loại chính gồm bảng sự kiện giao dịch (Transaction Fact Table, ghi nhận từng sự kiện phát sinh tại một thời điểm cụ thể như một dòng hàng trên tờ khai hải quan), bảng sự kiện chụp nhanh định kỳ (Periodic Snapshot Fact Table, ghi nhận trạng thái tồn kho hoặc số dư cuối mỗi tháng) và bảng sự kiện tích lũy (Accumulating Snapshot Fact Table, theo dõi tiến trình nhiều mốc của một quy trình như đặt hàng – giao hàng – thanh toán). Với đặc thù mỗi dòng tờ khai hải quan ghi nhận một sự kiện xuất khẩu đã hoàn tất tại ngày đăng ký, Transaction Fact Table là cấu trúc phù hợp nhất cho khóa luận.",
    )
    add_text(
        doc,
        "Các chỉ số định lượng lưu trên bảng Fact được phân chia theo tính chất cộng gộp thành ba nhóm: thước đo cộng gộp hoàn toàn (Additive Measures, có thể cộng tổng hợp lệ trên mọi chiều như trị giá USD khai báo và khối lượng chuẩn kg), thước đo bán cộng gộp (Semi-additive Measures, chỉ cộng trên một số chiều nhất định như số dư tài khoản không cộng qua thời gian) và thước đo không cộng gộp (Non-additive Measures, như đơn giá USD hoặc tỷ giá hối đoái — không được cộng trực tiếp mà phải tính lại từ tỷ số tổng trị giá chia tổng số lượng). Ngoài ra, những mã chứng từ hoặc thuộc tính giao dịch không đủ phức tạp để tách thành bảng chiều riêng — như số tờ khai, điều kiện giao hàng (Incoterms), phương thức vận tải, phương thức thanh toán — thường được lưu trực tiếp trên bảng Fact dưới dạng chiều suy biến (Degenerate Dimensions).",
    )
    add_text(
        doc,
        "Trong thực tế thiết kế, một biến thể khác của mô hình đa chiều là lược đồ bông tuyết (Snowflake Schema), trong đó các bảng chiều tiếp tục bị chuẩn hóa tách thành nhiều bảng con theo từng cấp phân cấp (chẳng hạn tách bảng sản phẩm thành bảng HS8 nối tới bảng HS6 rồi nối tiếp tới bảng HS4, hoặc tách quốc gia nối tới bảng khu vực). Sự khác biệt giữa Star Schema và Snowflake Schema được đối chiếu cụ thể tại Bảng 3.",
    )

    add_styled_table(
        doc,
        "So sánh lược đồ hình sao (Star Schema) và lược đồ bông tuyết (Snowflake Schema)",
        ["Tiêu chí", "Lược đồ hình sao (Star Schema)", "Lược đồ bông tuyết (Snowflake Schema)"],
        [
            ["Cấu trúc bảng chiều", "Phi chuẩn hóa có kiểm soát: lưu gọn các cấp phân cấp trong cùng một bảng Dimension.", "Chuẩn hóa tiếp bảng Dimension thành nhiều bảng con liên kết theo từng cấp phân cấp."],
            ["Độ phức tạp câu truy vấn", "Câu lệnh SQL ngắn gọn, chỉ nối một cấp trực tiếp giữa Fact và Dimension.", "Câu lệnh SQL dài hơn, phải nối dây chuyền qua nhiều bảng chiều trung gian."],
            ["Hiệu năng truy vấn OLAP", "Rất nhanh nhờ ít phép nối; phù hợp tối ưu với công cụ lưu trữ cột như DuckDB và Power BI VertiPaq.", "Chậm hơn khi phân tích đa cấp do phát sinh thêm chi phí nối bảng ở mỗi truy vấn."],
            ["Dung lượng lưu trữ", "Tốn thêm một phần nhỏ dung lượng lặp nhãn ở bảng chiều (nhưng bảng chiều thường rất nhỏ so với bảng Fact).", "Tiết kiệm không gian lưu trữ trên các bảng chiều nếu hệ thống có chiều khổng lồ nhiều triệu dòng."],
            ["Tính dễ hiểu với BI", "Thân thiện với người phân tích và trực tiếp tương thích khuyến nghị chuẩn của Power BI.", "Mô hình quan hệ rối mắt hơn, dễ gây nhầm lẫn chiều lọc khi thiết lập quan hệ BI."],
        ],
        col_widths_cm=[3.3, 6.7, 6.6],
        col_aligns=["L", "L", "L"],
    )

    add_text(
        doc,
        "Một khía cạnh lý thuyết quan trọng khác của bảng chiều là cách xử lý sự thay đổi thuộc tính theo thời gian (Slowly Changing Dimensions – SCD) [2]. Phương pháp SCD loại 1 ghi đè trực tiếp giá trị mới khi cần chuẩn hóa hoặc sửa lỗi chính tả, trong khi SCD loại 2 tạo thêm phiên bản bản ghi mới kèm khoảng thời gian hiệu lực để bảo lưu lịch sử biến động thuộc tính. Trong phạm vi dữ liệu khóa cứng bảy tháng (02–08/2026) với yêu cầu hợp nhất biến thể tên nhà nhập khẩu về một tên hiển thị thống nhất và cập nhật số biến thể nguồn, chiến lược SCD loại 1 kết hợp cơ chế cấp mới tăng dần khóa thay thế vừa đáp ứng đúng yêu cầu phân tích, vừa giữ mô hình gọn nhẹ và tránh phình to bảng chiều không cần thiết.",
    )

    add_h3(doc, "Grain và nguyên tắc xác định mức độ chi tiết dữ liệu")
    add_text(
        doc,
        "Để xây dựng mô hình đa chiều chặt chẽ, Kimball đề xuất quy trình thiết kế bốn bước tuần tự [2]: bước một là lựa chọn quy trình nghiệp vụ cần mô hình hóa (hoạt động xuất khẩu hàng hóa theo tờ khai hải quan Chương 20 HS); bước hai là khai báo rõ ràng mức độ chi tiết dữ liệu (Grain); bước ba là xác định tập hợp các bảng chiều gắn với mức chi tiết đó; và bước bốn là xác định các thước đo định lượng đặt trong bảng Fact. Trong bốn bước này, việc xác định Grain đóng vai trò quyết định vì mọi thiết kế bảng chiều, khóa ngoại và công thức KPI phía sau đều phụ thuộc trực tiếp vào tuyên bố Grain.",
    )
    add_text(
        doc,
        "Nguyên tắc cốt lõi khi khai báo Grain là luôn lựa chọn mức chi tiết nguyên tử nhất có sẵn trong dữ liệu nguồn và tuyệt đối không trộn lẫn hai mức tổng hợp khác nhau trong cùng một bảng Fact [2]. Trên chứng từ hải quan xuất khẩu, một tờ khai có thể chứa từ một đến hàng chục dòng hàng khác nhau về mã HS, quy cách đóng gói, đơn vị tính và đơn giá. Nếu gom tổng trước lên mức tờ khai, kho dữ liệu sẽ đánh mất thông tin chi tiết theo mã HS 8 chữ số và không thể phân tích cơ cấu sản phẩm hay lọc chính xác từng dòng bất thường đơn giá. Vì vậy, Grain chuẩn của bảng sự kiện phải được cố định ở mức một dòng hàng chi tiết trên tờ khai hải quan xuất khẩu.",
    )
    add_text(
        doc,
        "Việc tuân thủ kỷ luật Grain còn giúp phòng tránh hai lỗi kinh điển trong phân tích dữ liệu là nhân bản dòng (Join Fan-out) và đếm trùng lô hàng (Double Counting). Cụ thể, khi người phân tích nối bảng mức dòng hàng với một bảng phụ không đảm bảo tính duy nhất ở khóa nối, trị giá USD sẽ bị nhân đôi hoặc nhân ba một cách âm thầm. Tương tự, vì một tờ khai có thể trải trên nhiều dòng hàng, để xác định đúng số lượng lô hàng xuất khẩu (số tờ khai), các truy vấn SQL và thước đo DAX bắt buộc sử dụng phép đếm duy nhất COUNT(DISTINCT declaration_no) thay vì phép đếm tổng số dòng COUNT(*).",
    )

    add_h3(doc, "Khóa thay thế, khóa tự nhiên và quan hệ giữa các bảng")
    add_text(
        doc,
        "Trong hệ thống dữ liệu nguồn, các đối tượng nghiệp vụ thường được định danh bằng khóa tự nhiên (Natural Key hoặc Business Key) như mã số thuế doanh nghiệp, mã HS 8 chữ số hay chuỗi tên công ty nhập khẩu. Tuy nhiên, thực tiễn xây dựng kho dữ liệu chỉ ra năm bất cập lớn nếu dùng trực tiếp khóa tự nhiên làm khóa chính và khóa ngoại nối bảng trong Star Schema [2]. Thứ nhất, khóa tự nhiên dạng chuỗi văn bản dài (như tên công ty nhập khẩu dài hàng chục ký tự) làm phình kích thước bảng Fact và tăng chi phí so sánh chuỗi khi thực hiện phép nối. Thứ hai, dữ liệu nguồn rất dễ phát sinh lỗi định dạng như bảng tính Excel tự cắt chữ số 0 ở đầu mã số thuế hoặc cùng một đối tác xuất hiện nhiều biến thể dấu câu.",
    )
    add_text(
        doc,
        "Thứ ba, khi nguồn dữ liệu có thay đổi mã nghiệp vụ hoặc sáp nhập thực thể, việc dùng khóa tự nhiên khiến cấu trúc liên kết trong kho dữ liệu bị lệ thuộc trực tiếp vào hệ thống nguồn. Thứ tư, đối với các thực thể cần bảo mật danh tính như doanh nghiệp xuất khẩu Việt Nam, khóa tự nhiên là mã số thuế không được phép lộ diện ở tầng trình bày BI. Thứ năm, dữ liệu thực tế thường tồn tại các dòng bị khuyết giá trị ở một số trường phân loại (như khuyết tên quốc gia nhập khẩu); nếu nối bảng bằng khóa tự nhiên có giá trị NULL, phép nối trong (INNER JOIN) sẽ làm rơi mất dòng doanh thu và phá vỡ kết quả đối soát tổng.",
    )
    add_text(
        doc,
        "Khóa thay thế (Surrogate Key) dạng số nguyên (như customer_sk, exporter_sk, market_sk, product_sk và khóa ngày nguyên YYYYMMDD cho dim_date) giải quyết trọn vẹn cả năm vấn đề trên. Kho dữ liệu tự cấp phát và quản lý khóa thay thế một cách ổn định qua các kỳ nạp, dùng số nguyên ngắn gọn giúp tối ưu bộ nhớ và tốc độ nối bảng, cho phép ẩn danh hoàn toàn mã số thuế gốc và đặc biệt cho phép tạo sẵn bản ghi mặc định UNKNOWN mang mã -1 trong mỗi bảng chiều. Nhờ quy ước bản ghi -1 kết hợp hàm dự phòng COALESCE(..., -1) khi nạp bảng Fact, mọi dòng hàng đều có khóa ngoại hợp lệ và đảm bảo 100% tính toàn vẹn tham chiếu.",
    )

    # 1.3
    add_h2(doc, "Quy trình ETL và quản lý chất lượng dữ liệu")

    add_h3(doc, "Tổng quan quy trình Extract – Transform – Load")
    add_text(
        doc,
        "Quy trình tích hợp dữ liệu đảm nhận nhiệm vụ đưa dữ liệu từ trạng thái thô, rời rạc tại nguồn sang trạng thái sạch, chuẩn hóa và sẵn sàng cho phân tích. Trong kỹ thuật dữ liệu hiện đại, tồn tại hai mô hình tổ chức luồng xử lý phổ biến là ETL truyền thống (Extract – Transform – Load, biến đổi dữ liệu tại máy chủ trung gian trước khi nạp vào kho) và ELT (Extract – Load – Transform, nạp dữ liệu thô nguyên trạng vào tầng tiếp nhận của kho dữ liệu trước rồi tận dụng sức mạnh xử lý SQL của chính động cơ cơ sở dữ liệu để biến đổi sang các tầng sạch hơn) [5]. Với sự phát triển của các cơ sở dữ liệu phân tích hướng cột hiệu năng cao như DuckDB [9], cách tiếp cận kết hợp nạp nhanh tệp Parquet vào tầng Raw rồi thực thi toàn bộ phép biến đổi bằng SQL ở tầng Staging và Mart mang lại tính minh bạch cao, dễ kiểm thử và tận dụng tối đa khả năng xử lý vector hóa.",
    )
    add_text(
        doc,
        "Kiến trúc lưu trữ phân thành ba lớp tách biệt Raw – Staging – Mart trong khóa luận có sự tương đồng trực tiếp với mô hình kiến trúc Medallion (Bronze – Silver – Gold) phổ biến trong các nền tảng kỹ thuật dữ liệu hiện đại [5]:",
    )
    add_bullet(doc, "Tầng Raw (tương đương lớp Bronze): tiếp nhận tệp dữ liệu nguồn định kỳ theo từng tháng sau khi qua bước kiểm tra hợp đồng cột bắt buộc, lưu nguyên trạng toàn bộ giá trị gốc kèm các trường siêu dữ liệu truy vết (kỳ báo cáo, tên tệp nguồn, số thứ tự dòng và thời điểm nạp) nhằm bảo đảm khả năng tái xử lý bất cứ lúc nào mà không cần đọc lại tệp Excel ban đầu.")
    add_bullet(doc, "Tầng Staging (tương đương lớp Silver): triển khai tập trung toàn bộ quy tắc làm sạch, chuẩn hóa kiểu dữ liệu, hợp nhất thực thể khách hàng, ẩn danh doanh nghiệp xuất khẩu, quy đổi đơn vị khối lượng chuẩn và tính toán các cờ cảnh báo chất lượng dữ liệu.")
    add_bullet(doc, "Tầng Mart (tương đương lớp Gold): nạp dữ liệu đã chuẩn hóa vào lược đồ hình sao gồm năm bảng chiều và bảng sự kiện chi tiết, đồng thời xây dựng các bảng tổng hợp sẵn và khung nhìn nghiệp vụ phục vụ trực tiếp cho các chỉ tiêu quản trị và công cụ Power BI Desktop.")
    add_text(
        doc,
        "Song song với tổ chức ba tầng, việc lựa chọn định dạng tệp lưu trữ trung gian Apache Parquet và cơ sở dữ liệu nhúng DuckDB mang lại lợi ích hiệu năng rõ rệt [9]. Khác với bảng tính Excel hay tệp văn bản CSV lưu dữ liệu theo hàng và thường làm sai lệch kiểu dữ liệu số/chuỗi, Parquet lưu trữ theo cột kèm siêu dữ liệu kiểu dữ liệu chặt chẽ, đạt tỷ lệ nén cao và cho phép cơ sở dữ liệu chỉ đọc đúng những cột cần thiết. Khi kết hợp với DuckDB — một hệ quản trị OLAP hướng cột chạy trực tiếp trong tiến trình ứng dụng không cần cài đặt máy chủ độc lập — toàn bộ quy trình biến đổi và tổng hợp hàng trăm nghìn dòng có thể hoàn tất trong vài giây ngay trên máy tính cá nhân với mức tiêu thụ bộ nhớ rất thấp.",
    )

    add_h3(doc, "Các phương pháp làm sạch và chuẩn hóa dữ liệu")
    add_text(
        doc,
        "Dữ liệu hành chính và khai báo hải quan trong thực tế hiếm khi đạt trạng thái lý tưởng ngay ở đầu vào, do phát sinh từ nhiều doanh nghiệp, đại lý hải quan và phần mềm khai báo khác nhau [3], [8]. Vì vậy, tầng Staging cần phối hợp năm nhóm kỹ thuật làm sạch chuyên biệt nhằm nâng cao độ tin cậy phân tích mà không làm sai lệch bản chất sự kiện gốc.",
    )
    add_text(
        doc,
        "Thứ nhất là chuẩn hóa văn bản và hợp nhất thực thể (Entity Resolution). Trong dữ liệu thương mại, cùng một công ty nhập khẩu thường bị ghi chép với nhiều biến thể về chữ hoa/thường, khoảng trắng, dấu chấm phẩy hay cách viết tắt hậu tố pháp lý (như CO., LTD., COMPANY LIMITED, LLC, L.L.C.). Theo phân loại của Christen [7], có hai hướng hợp nhất thực thể chính là tiếp cận dựa trên luật chuẩn hóa xác định (Rule-based Normalization kết hợp bảng ánh xạ kiểm soát) và tiếp cận đối sánh mờ dựa trên độ tương đồng chuỗi hoặc xác suất (Probabilistic / Fuzzy Matching). Trong bài toán xếp hạng đối tác B2B xuất khẩu, sai lầm gộp nhầm hai pháp nhân độc lập (giảm độ chính xác – Precision) gây hậu quả nghiêm trọng hơn việc còn sót một vài biến thể quá khác biệt. Do đó, phương pháp chuẩn hóa chuỗi bằng biểu thức chính quy kết hợp bảng ánh xạ có kiểm duyệt mang lại độ an toàn, tính giải trình và khả năng lặp lại cao hơn.",
    )
    add_text(
        doc,
        "Thứ hai là xử lý giá trị khuyết thiếu, giá trị đại diện (Sentinel Values) và lỗi kiểu dữ liệu từ bảng tính. Các hệ thống xuất tệp Excel thường sinh ra ngày mặc định năm 1900–1901 khi trường ngày hợp đồng bị trống, dùng ký tự '0' thay cho giá trị không áp dụng ở cột tiền tệ hoặc phương thức thanh toán, và tự động cắt chữ số 0 đứng đầu của mã số thuế dạng chuỗi số. Quy trình làm sạch cần nhận diện chính xác từng dạng lỗi để khôi phục định dạng chuẩn (ví dụ đệm số 0 về 10 hoặc 13 ký tự cho mã số thuế) hoặc chuyển các giá trị giả về NULL/UNKNOWN rõ ràng thay vì để lọt vào phép tính toán hay phân nhóm.",
    )
    add_text(
        doc,
        "Thứ ba là chuẩn hóa đơn vị đo lường theo nguyên tắc bảo toàn đại lượng vật lý. Khi tập dữ liệu có nhiều đơn vị tính thương mại khác nhau (kg, tấn, lbs, hộp, gói, túi, thùng, chai, barrel), quy trình ETL chỉ được phép thực hiện quy đổi toán học sang đơn vị khối lượng chuẩn (kg) đối với các đơn vị cùng đại lượng khối lượng có hệ số chính xác tuyệt đối (1 tấn = 1.000 kg; 1 lbs = 0,45359237 kg). Mọi đơn vị đóng gói không rõ quy cách trọng lượng tịnh hoặc đơn vị có dấu hiệu ánh xạ nhầm phải được giữ nguyên ở trường đơn vị gốc, tuyệt đối không áp hệ số ước lượng chủ quan làm sai lệch sản lượng.",
    )
    add_text(
        doc,
        "Thứ tư là chiến lược xử lý giá trị ngoại lệ (Outliers / Anomalies) bằng cơ chế gắn cờ chất lượng thay vì xóa cứng bản ghi. Trong kế toán và kiểm toán dữ liệu thương mại, việc tự ý loại bỏ dòng dữ liệu lỗi ngay từ khâu nạp sẽ phá vỡ khả năng đối chiếu tổng kim ngạch với tệp hải quan gốc. Giải pháp chuẩn mực trong kỹ thuật dữ liệu là phân tách hai mức cờ: cờ cảnh báo mềm (Soft Flag) ghi nhận các sai lệch nhẹ để tham khảo kiểm toán và cờ bất thường nghiêm trọng (Hard Flag) khoanh vùng các bản ghi gây méo mó thống kê rõ rệt, từ đó tạo ra một cờ tổng hợp giúp người dùng chuyển đổi linh hoạt giữa phạm vi báo cáo gốc (Reported) và phạm vi phân tích sạch (Clean Analytical).",
    )
    add_text(
        doc,
        "Thứ năm là bảo vệ quyền riêng tư và ẩn danh hóa dữ liệu nhạy cảm bằng kỹ thuật giả danh hóa (Pseudonymization) [3]. Đối với thông tin định danh doanh nghiệp xuất khẩu Việt Nam cần bảo mật, mã số thuế sau khi chuẩn hóa được đưa qua hàm băm mật mã một chiều SHA-256 kết hợp chuỗi muối bí mật (Salted Hash) để ngăn chặn việc dò ngược danh tính bằng bảng tra cứu sẵn (Rainbow Table), sau đó ánh xạ sang mã giả danh tuần tự (như EXP_0001, EXP_0002) khi đưa sang tầng Mart. Cách làm này vừa đảm bảo không lộ thông tin cá nhân/doanh nghiệp, vừa duy trì được khả năng đếm số doanh nghiệp xuất khẩu duy nhất và theo dõi tần suất xuất khẩu nhất quán qua các kỳ.",
    )

    add_h3(doc, "Nạp dữ liệu theo kỳ và kiểm soát dữ liệu trùng lặp")
    add_text(
        doc,
        "Trong vận hành thực tế, dữ liệu xuất khẩu phát sinh và được bàn giao nối tiếp theo từng kỳ tháng. Đồng thời, trong vòng đời hệ thống luôn xuất hiện nhu cầu chạy lại một tháng đã nạp trước đó do đơn vị cung cấp bổ sung tờ khai điều chỉnh, cập nhật bảng ánh xạ khách hàng hoặc khắc phục sự cố gián đoạn giữa chừng. Xét về chiến lược nạp dữ liệu, các hệ thống kho dữ liệu thường cân nhắc bốn phương án: nạp lại toàn bộ từ đầu (Full Refresh), chỉ chèn nối tiếp (Append-only), cập nhật hoặc chèn theo từng dòng (Upsert/Merge) và xóa–nạp lại cô lập theo phân vùng (Partitioned Delete–Insert) [4], [5].",
    )
    add_text(
        doc,
        "Phương án Full Refresh đơn giản nhưng lãng phí tài nguyên khi dữ liệu tích lũy dài theo nhiều năm; phương án Append-only nhanh nhưng rất dễ gây nhân đôi dữ liệu nếu vô tình chạy lại cùng một tệp tháng. Trong khi đó, cơ chế Partitioned Delete–Insert theo kỳ tháng kết hợp tính lũy đẳng (Idempotency) và giao dịch nguyên tử ACID được Kleppmann đánh giá là giải pháp tin cậy hàng đầu cho các đường ống xử lý dữ liệu theo lô [4]. Tính lũy đẳng bảo đảm rằng việc thực thi quy trình nạp một kỳ tháng một lần hay lặp lại nhiều lần đều dẫn về cùng một trạng thái dữ liệu đích duy nhất, không phát sinh bản ghi trùng và không làm sai lệch khóa thay thế đã cấp cho các tháng khác.",
    )
    add_text(
        doc,
        "Để cơ chế nạp phân vùng vận hành an toàn tuyệt đối, quy trình cần đi kèm ba thiết chế bảo vệ. Đầu tiên là lớp kiểm tra hợp đồng cấu trúc đầu vào sớm (Fail-Fast Schema Validation) nhằm đối chiếu danh sách cột bắt buộc của tệp nguồn trước khi mở giao dịch; nếu tệp bị thiếu cột hoặc sai cấu trúc, hệ thống dừng ngay lập tức mà không chạm vào kho dữ liệu. Tiếp theo, toàn bộ thao tác xóa phân vùng cũ, nạp dữ liệu mới qua Raw – Staging – Mart và kiểm tra chất lượng được gói trọn trong một giao dịch nguyên tử (Transaction); bất kỳ vi phạm nào đều kích hoạt cơ chế quay lui (Rollback) để bảo toàn nguyên vẹn trạng thái ổn định trước đó. Cuối cùng, bảng quản lý tệp (File Manifest) lưu trữ mã băm SHA-256 của tệp nguồn, số dòng, tổng trị giá, thời điểm nạp đầu tiên, thời điểm nạp gần nhất và số lần nạp (load_count), kết hợp bảng nhật ký thực thi (Pipeline Runs) giúp quản trị viên nắm rõ lịch sử vận hành và nhanh chóng khoanh vùng nguyên nhân nếu có lỗi.",
    )

    add_h3(doc, "Các tiêu chí đánh giá và kiểm tra chất lượng dữ liệu")
    add_text(
        doc,
        "Theo khung quản trị DAMA-DMBOK [3] và nghiên cứu nền tảng về chất lượng dữ liệu của Wang và Strong [6], chất lượng dữ liệu không chỉ gói gọn ở việc không có lỗi chính tả mà là mức độ dữ liệu đáp ứng đúng mục đích sử dụng (Fitness for Use), được đo lường qua sáu chiều tiêu chuẩn:",
    )
    add_bullet(doc, "Tính đầy đủ (Completeness): tỷ lệ bản ghi không bị khuyết giá trị NULL hoặc rỗng tại các trường thông tin trọng yếu phục vụ nhận diện và tính toán.")
    add_bullet(doc, "Tính hợp lệ (Validity): mức độ dữ liệu tuân thủ đúng miền giá trị, kiểu dữ liệu và quy ước định dạng chuẩn (chẳng hạn mã HS Chương 20 phải gồm đúng 8 chữ số bắt đầu bằng '20', trị giá và số lượng phải là số dương).")
    add_bullet(doc, "Tính duy nhất (Uniqueness): bảo đảm không tồn tại bản ghi trùng lặp khóa chính tại bảng Fact cũng như không có khóa nghiệp vụ trùng lặp tại các bảng Dimension.")
    add_bullet(doc, "Tính nhất quán (Consistency): bảo đảm cùng một đối tượng hoặc cùng một tổng số liệu phải khớp nhau giữa các bảng và các tầng lưu trữ khác nhau (Raw, Staging, Fact và các bảng tổng hợp Mart).")
    add_bullet(doc, "Tính toàn vẹn tham chiếu (Referential Integrity): bảo đảm 100% giá trị khóa ngoại trong bảng Fact đều tìm thấy bản ghi khóa chính tương ứng trong các bảng Dimension liên kết, không tồn tại khóa ngoại mồ côi.")
    add_bullet(doc, "Tính hợp lý về thời gian (Timeliness / Temporal Validity): bảo đảm các mốc thời gian nằm trong khoảng logic hợp lệ (không còn ngày giả năm 1900–1901 và kiểm soát được trường hợp ngày hợp đồng nằm sau ngày đăng ký tờ khai).")
    add_text(
        doc,
        "Để biến sáu tiêu chí lý thuyết trên thành rào chắn kỹ thuật hoạt động tự động, hệ thống Data Engineering triển khai song song hai cơ chế kiểm chứng. Thứ nhất là đối soát nguồn–đích tự động (Source-to-Target Reconciliation) sau mỗi đợt nạp, so sánh đồng thời số lượng dòng và tổng trị giá USD xuyên suốt các tầng với yêu cầu chênh lệch dòng bằng 0 và sai số tổng trị giá nhỏ hơn ngưỡng làm tròn 0,01 USD. Thứ hai là kiểm thử lỗi chủ đích (Fault Injection Testing): thay vì chỉ chạy kiểm thử trên dữ liệu sạch, kỹ sư dữ liệu chủ động tạo ra các tập dữ liệu hỏng có gắn nhãn cụ thể (xóa cột bắt buộc, chèn mã HS sai chương, chèn trị giá âm/NULL, nạp lặp tệp tháng, mô phỏng lỗi JOIN nhân dòng) để chứng minh hệ thống kiểm soát đạt khả năng phát hiện lỗi thực chất và kích hoạt Rollback đúng như thiết kế.",
    )

    # 1.4
    add_h2(doc, "Dữ liệu hải quan và các chỉ tiêu phân tích hoạt động xuất khẩu")

    add_h3(doc, "Tổng quan dữ liệu xuất khẩu và hệ thống mã HS")
    add_text(
        doc,
        "Trong thương mại quốc tế tại Việt Nam, mỗi lô hàng đưa ra nước ngoài hoặc đưa vào khu chế xuất đều phải thực hiện thủ tục khai báo điện tử trên hệ thống hải quan thông quan tự động (VNACCS/VCIS). Theo chuẩn thống kê thương mại hàng hóa quốc tế IMTS 2010 của Liên Hợp Quốc [10], dữ liệu tờ khai hải quan là nguồn dữ liệu hành chính có độ bao phủ và tính khách quan cao nhất để theo dõi luồng hàng hóa xuất nhập khẩu thực tế. Về mặt cấu trúc dữ liệu, mỗi tờ khai gồm hai phần gắn kết: phần thông tin chung của lô hàng (số tờ khai 12 chữ số, ngày đăng ký, chi cục hải quan, loại hình xuất khẩu, mã số thuế và thông tin doanh nghiệp xuất khẩu, đối tác nhập khẩu, nước đến, điều kiện giao hàng, phương thức vận chuyển, đồng tiền và phương thức thanh toán, thông tin hợp đồng) và phần chi tiết từng dòng hàng (mã HS 8 chữ số, mô tả hàng hóa, xuất xứ, thuế suất, đơn vị tính, số lượng, đơn giá nguyên tệ, đơn giá USD và trị giá USD).",
    )
    add_text(
        doc,
        "Một đặc điểm nghiệp vụ quan trọng khi phân tích dữ liệu tờ khai xuất khẩu là ảnh hưởng của điều kiện giao hàng quốc tế (Incoterms) tới trị giá và đơn giá khai báo [10]. Trên cùng một lô sản phẩm, giao dịch theo điều kiện EXW (giao tại xưởng) hoặc FCA thường có đơn giá khai báo thấp hơn điều kiện FOB (giao lên tàu tại cảng xuất) và càng thấp hơn điều kiện CIF hoặc CFR (đã cộng thêm cước vận tải biển quốc tế và bảo hiểm hàng hóa). Vì vậy, dù tổng trị giá USD là thước đo quy mô kim ngạch tiêu chuẩn, người phân tích vẫn cần lưu giữ trường điều kiện giao hàng trên bảng Fact và thận trọng khi so sánh trực tiếp đơn giá giữa các thị trường hay đối tác sử dụng điều kiện giao hàng khác nhau.",
    )
    add_text(
        doc,
        "Để phân loại hàng hóa thống nhất giữa các quốc gia, Tổ chức Hải quan Thế giới ban hành Hệ thống hài hòa mô tả và mã hóa hàng hóa (Harmonized System – HS) [11], và tại Việt Nam được nội luật hóa trong Danh mục hàng hóa xuất khẩu, nhập khẩu ban hành kèm theo Thông tư 31/2022/TT-BTC của Bộ Tài chính [12]. Hệ thống mã HS tổ chức theo cấu trúc cây phân cấp chặt chẽ gồm bốn cấp: Chương (2 chữ số đầu, đại diện cho ngành hàng lớn), Nhóm (4 chữ số, gọi là HS4), Phân nhóm (6 chữ số chuẩn quốc tế, gọi là HS6) và Mã hàng chi tiết quốc gia (8 chữ số, gọi là HS8). Riêng Chương 20 HS bao phủ toàn bộ nhóm chế phẩm từ rau, quả, quả hạch hoặc các phần khác của cây — nhóm mặt hàng có giá trị gia tăng cao hơn nông sản tươi nhờ qua công đoạn chế biến sâu, đóng lon, sấy khô, tẩm đường hoặc ép nước. Danh mục chín nhóm HS 4 chữ số thuộc Chương 20 HS được hệ thống hóa tại Bảng 4.",
    )

    add_styled_table(
        doc,
        "Danh mục chín nhóm hàng HS 4 chữ số thuộc Chương 20 HS theo Thông tư 31/2022/TT-BTC",
        ["Mã HS4", "Tên nhóm hàng hóa (Tiếng Việt)", "Nhóm sản phẩm tiêu biểu trong xuất khẩu FMCG Việt Nam"],
        [
            ["2001", "Rau, quả, quả hạch chế biến hoặc bảo quản bằng giấm hoặc axit axetic", "Dưa chuột bao tử ngâm giấm, cà chua bi, rau củ muối chua đóng lọ xuất khẩu."],
            ["2002", "Cà chua đã chế biến hoặc bảo quản theo cách khác trừ bằng giấm", "Cà chua đóng hộp nguyên quả, sốt và bột cà chua cô đặc."],
            ["2003", "Nấm và nấm cục đã chế biến hoặc bảo quản theo cách khác", "Nấm rơm, nấm mỡ đóng hộp hoặc đóng lọ bảo quản nhiệt."],
            ["2004", "Rau khác đã chế biến hoặc bảo quản, đông lạnh", "Khoai lang chế biến, đậu nành Nhật, rau củ hỗn hợp sơ chế cấp đông."],
            ["2005", "Rau khác đã chế biến hoặc bảo quản, không đông lạnh", "Măng đóng hộp, ngô ngọt đóng lon, rong biển và snack rau củ ăn liền."],
            ["2006", "Rau, quả, quả hạch và vỏ quả bảo quản bằng đường (sấy tẩm, tráng đường)", "Trái cây sấy dẻo tẩm đường (xoài, mít, vỏ bưởi, gừng, dừa sấy tẩm)."],
            ["2007", "Mứt, thạch trái cây, mứt cam chanh, bột nghiền và bột nhão quả/hạt", "Puree chanh dây, puree xoài, mứt trái cây và nhân bánh công nghiệp."],
            ["2008", "Quả, quả hạch và các phần ăn được khác của cây chế biến/bảo quản khác", "Hạt điều rang muối/tẩm vị, hạt mắc ca chế biến, trái cây đóng lon, trái cây sấy khô."],
            ["2009", "Nước ép trái cây, quả hạch (kể cả hèm nho và nước dừa) và nước ép rau", "Nước dừa đóng lon/hộp giấy, nước ép dứa, chanh dây, nha đam, nước ép hỗn hợp OEM."],
        ],
        col_widths_cm=[1.9, 7.6, 7.1],
        col_aligns=["C", "L", "L"],
    )

    add_text(
        doc,
        "Trong chuỗi giá trị xuất khẩu ngành thực phẩm và đồ uống Việt Nam, hai nhóm 2008 và 2009 đóng vai trò động lực tăng trưởng chủ đạo. Các doanh nghiệp trong nước không chỉ xuất khẩu dưới thương hiệu riêng mà còn tham gia sâu vào chuỗi cung ứng sản xuất gia công theo đơn đặt hàng (Original Equipment Manufacturer – OEM / Private Label) cho các nhà phân phối và chuỗi bán lẻ tại Hoa Kỳ, châu Âu, Đông Á và Úc. Do đó, khả năng bóc tách dữ liệu hải quan theo từng mã HS 8 chữ số và xác định chính xác các nhà nhập khẩu B2B đang đặt mua đều đặn là nhu cầu thiết yếu của công tác phát triển thị trường.",
    )

    add_h3(doc, "Các chỉ tiêu phân tích hoạt động xuất khẩu")
    add_text(
        doc,
        "Dựa trên chuẩn phân tích thương mại quốc tế và mục tiêu nghiệp vụ của Customer & Market Data Mart, bức tranh vĩ mô về quy mô, nhịp độ tăng trưởng và cơ cấu xuất khẩu được lượng hóa thông qua ba chỉ tiêu nền tảng sau:",
    )
    add_bullet(doc, "Tổng kim ngạch xuất khẩu (KPI-01): tổng giá trị bằng đồng USD của tất cả các dòng hàng thuộc Chương 20 HS trong một kỳ báo cáo hoặc lát cắt lọc. Điểm khác biệt về mặt kỹ thuật của khóa luận là theo dõi song song hai biến thể: Kim ngạch khai báo gốc (Reported Export Value = tổng reported_usd_value trên toàn bộ bản ghi, phục vụ đối soát kiểm toán) và Kim ngạch phân tích sạch (Clean Export Value = tổng reported_usd_value chỉ tính trên các dòng có is_analytical_valid = TRUE, loại trừ tác động méo mó từ các dòng lỗi đơn giá nghiêm trọng).")
    add_bullet(doc, "Tốc độ tăng trưởng theo tháng – MoM% (KPI-02): đo lường mức thay đổi tương đối của kim ngạch tháng t so với tháng liền trước (t - 1) theo công thức MoM_t (%) = [(Kim ngạch_t - Kim ngạch_{t-1}) / Kim ngạch_{t-1}] × 100%. Khi diễn giải MoM% tại Việt Nam, người phân tích cần lưu ý hiệu ứng nền thấp vào tháng có kỳ nghỉ Tết Nguyên đán (tháng 2/2026) cũng như tránh để các cụm lỗi đơn giá tạo ra đỉnh giả hoặc đáy giả giữa các tháng.")
    add_bullet(doc, "Tỷ trọng thị trường và cơ cấu sản phẩm (KPI-03): đo lường phần trăm đóng góp của từng thị trường quốc tế (KPI-03a) hoặc từng nhóm mã HS4/HS8 (KPI-03b) trên tổng kim ngạch sạch tương ứng, kèm theo hai chỉ số tỷ lệ tập trung nhóm dẫn đầu là CR5 (tổng thị phần của 5 thị trường lớn nhất) và CR10 (tổng thị phần của 10 thị trường lớn nhất). Khi không áp bộ lọc loại trừ, tổng tỷ trọng của toàn bộ các nhóm bắt buộc đạt 100,00% trong sai số làm tròn ±0,01%.")

    add_h3(doc, "Chỉ số Herfindahl–Hirschman Index (HHI) trong đánh giá mức độ tập trung thị trường")
    add_text(
        doc,
        "Bên cạnh các chỉ số tỷ trọng đơn giản như CR5 hay CR10 vốn chỉ phản ánh tổng phần đóng góp của một vài thị trường đứng đầu mà bỏ qua sự chênh lệch phân bố bên trong nhóm dẫn đầu, chỉ số Herfindahl–Hirschman (HHI) là thước đo tổng hợp được sử dụng rộng rãi trong kinh tế học công nghiệp và nghiên cứu thương mại quốc tế để đánh giá mức độ tập trung hoặc đa dạng hóa của danh mục thị trường [13]. Nếu gọi s_i (đơn vị phần trăm, từ 0 đến 100) là thị phần kim ngạch của thị trường quốc tế thứ i trong tổng số N thị trường xuất khẩu, chỉ số HHI được tính bằng tổng bình phương thị phần của tất cả N thị trường: HHI = Σ (s_i)^2 (với i chạy từ 1 đến N).",
    )
    add_text(
        doc,
        "Vì mỗi thị phần được bình phương trước khi cộng, chỉ số HHI đặt trọng số lớn hơn đáng kể cho các thị trường có tỷ trọng cao và nhận giá trị trong khoảng từ 10.000/N (phân bố đồng đều tuyệt đối) đến 10.000 (phụ thuộc độc quyền 100% vào một thị trường duy nhất). Theo hướng dẫn phân loại tham chiếu của Bộ Tư pháp và Ủy ban Thương mại Liên bang Hoa Kỳ (U.S. DOJ & FTC, 2023) [13], mức độ tập trung được chia thành ba vùng rõ rệt: HHI nhỏ hơn 1.500 phản ánh cấu trúc thị trường phân tán tốt, ít rủi ro phụ thuộc đơn cực; HHI từ 1.500 đến 2.500 phản ánh mức độ tập trung trung bình cần theo dõi cân đối danh mục; và HHI lớn hơn 2.500 cảnh báo mức độ tập trung cao, tiềm ẩn rủi ro lớn nếu thị trường trọng điểm thay đổi chính sách thuế quan hoặc hàng rào kỹ thuật.",
    )
    add_text(
        doc,
        "Trong thực hành phân tích, việc kết hợp đồng thời HHI với CR5 và CR10 mang lại góc nhìn đầy đủ hơn: một ngành hàng có thể sở hữu HHI thấp dưới 1.500 do có tới ba hoặc bốn thị trường trụ cột ngang sức nhau thay vì một thị trường áp đảo, nhưng đồng thời vẫn có CR5 trên 55% cho thấy nhóm năm thị trường lõi đóng vai trò dẫn dắt chính. Một nguyên tắc kỹ thuật bắt buộc khi tính HHI từ dữ liệu tờ khai hải quan là phải lọc bỏ các dòng giao dịch nội địa (như xuất khẩu tại chỗ, doanh nghiệp chế xuất mang tên nước đích 'Viet Nam') và các dòng khuyết quốc gia ('UNKNOWN') khỏi cả tử số lẫn mẫu số để chỉ số phản ánh trung thực cơ cấu xuất khẩu quốc tế.",
    )

    add_h3(doc, "Các chỉ tiêu phân tích khách hàng doanh nghiệp")
    add_text(
        doc,
        "Trong thương mại xuất khẩu B2B, giá trị thương mại của một đối tác nhập khẩu không chỉ nằm ở tổng kim ngạch cộng dồn một lần mà còn thể hiện qua tính ổn định của đơn hàng, quy mô trung bình mỗi lô và mức độ đa dạng mặt hàng thu mua. Tuy nhiên, việc phân tích trực tiếp trên dữ liệu hải quan thô thường vấp phải hai rào cản: thứ nhất là sự hiện diện của các dòng bán lẻ miễn thuế tại sân bay hoặc hành khách xuất cảnh tuy có số lượng dòng lớn nhưng không phải đối tác thương mại B2B; thứ hai là hiện tượng nhiều tập đoàn thương mại toàn cầu đặt trụ sở ký hợp đồng tại một trung tâm trung chuyển (như Singapore hay Hồng Kông) nhưng điều phối hàng hóa tới hàng chục quốc gia tiêu thụ khác nhau.",
    )
    add_text(
        doc,
        "Sau khi tầng Staging hoàn tất hợp nhất tên đối tác (Entity Resolution) và tách riêng nhóm khách hàng B2B định danh (is_identifiable = TRUE), chỉ tiêu KPI-05 đánh giá năng lực của từng nhà nhập khẩu thông qua hệ thống bốn thước đo bổ trợ nhau theo tinh thần phân tích giá trị khách hàng B2B: (1) Tổng kim ngạch sạch phản ánh sức mua tổng thể của đối tác trong giai đoạn nghiên cứu; (2) Số lượng tờ khai duy nhất và số tháng có phát sinh giao dịch phản ánh tần suất và mức độ gắn kết ổn định; (3) Kim ngạch bình quân trên mỗi tờ khai (tính bằng tổng kim ngạch sạch chia cho số tờ khai sạch duy nhất) phản ánh quy mô cỡ lô hàng trung bình, giúp phân biệt nhà mua sỉ container lớn với đơn vị mua lẻ thử nghiệm; và (4) Số nhóm mã HS4 cùng số thị trường đích nhận hàng phản ánh độ rộng danh mục sản phẩm và phạm vi mạng lưới phân phối của đối tác.",
    )

    # 1.5 - PROSE LITERATURE REVIEW (NO TABLE, PER FEEDBACK!)
    add_h2(doc, "Tổng quan các nghiên cứu liên quan và khoảng trống nghiên cứu")

    add_h3(doc, "Tổng quan các nghiên cứu về kho dữ liệu, chất lượng dữ liệu và phân tích thương mại")
    add_text(
        doc,
        "Để xây dựng nền tảng học thuật và kỹ thuật vững chắc cho khóa luận, nghiên cứu đã tiến hành tổng quan các công trình khoa học, tài liệu chuyên khảo và quy chuẩn quốc tế thuộc ba mảng kiến thức giao thoa gồm: kiến trúc kho dữ liệu và hệ thống xử lý dữ liệu tin cậy; quản trị chất lượng dữ liệu và hợp nhất thực thể; cuối cùng là chuẩn mực thống kê thương mại quốc tế và ứng dụng phân tích dữ liệu hải quan.",
    )
    add_text(
        doc,
        "Ở nhóm nghiên cứu thứ nhất về kiến trúc kho dữ liệu và kỹ thuật hệ thống dữ liệu, công trình đặt nền móng của Bill Inmon (2005) trong cuốn Building the Data Warehouse [1] đã định hình khái niệm kho dữ liệu với bốn đặc tính kinh điển (hướng chủ đề, tích hợp, biến thiên theo thời gian và bất biến), đồng thời xây dựng mô hình Corporate Information Factory theo cách tiếp cận chuẩn hóa từ trên xuống. Dù mô hình của Inmon đảm bảo tính thống nhất dữ liệu chặt chẽ trên quy mô tập đoàn lớn, nhiều nghiên cứu thực nghiệm về sau chỉ ra rằng chi phí đầu tư ban đầu cao và thời gian triển khai kéo dài khiến mô hình này khó khả thi đối với các dự án phân tích chuyên đề hoặc doanh nghiệp quy mô vừa và nhỏ. Khắc phục hạn chế đó, Ralph Kimball và Margy Ross (2013) trong công trình The Data Warehouse Toolkit [2] đã hoàn thiện phương pháp mô hình hóa đa chiều theo hướng từ dưới lên, cung cấp quy trình thiết kế bốn bước, kiến trúc lược đồ hình sao (Star Schema), nguyên tắc khai báo Grain nguyên tử, hệ thống khóa thay thế và cách quản lý các chiều biến đổi chậm. Bộ nguyên lý của Kimball đến nay vẫn là chuẩn mực cốt lõi trong thiết kế Data Mart phục vụ công cụ BI hiện đại.",
    )
    add_text(
        doc,
        "Mở rộng từ thiết kế lược đồ sang năng lực vận hành tin cậy của đường ống xử lý dữ liệu, Martin Kleppmann (2017) trong tác phẩm Designing Data-Intensive Applications [4] đã hệ thống hóa sâu sắc các nguyên lý nền tảng về giao dịch nguyên tử (ACID), xử lý dữ liệu theo lô (Batch Processing), tính lũy đẳng khi tái chạy và cơ chế phục hồi sau sự cố. Tiếp nối tinh thần thực tiễn đó, Joe Reis và Matt Housley (2022) trong Fundamentals of Data Engineering [5] đã xây dựng khung vòng đời kỹ thuật dữ liệu hiện đại, nhấn mạnh nguyên tắc lựa chọn công cụ tương xứng với quy mô dữ liệu và bài toán nghiệp vụ thay vì lạm dụng các hạ tầng phân tán phức tạp khi chưa cần thiết. Ở tầng động cơ cơ sở dữ liệu phân tích, công trình của Mark Raasveldt và Hannes Mühleisen (2019) công bố tại hội nghị quốc tế SIGMOD [9] đã giới thiệu DuckDB — hệ quản trị cơ sở dữ liệu OLAP hướng cột chạy trực tiếp trong tiến trình ứng dụng với cơ chế thực thi vector hóa và khả năng đọc ghi trực tiếp định dạng Parquet. Sự ra đời của DuckDB mở ra hướng triển khai kho dữ liệu cục bộ tốc độ cao, chi phí bằng không và rất phù hợp cho phân tích dữ liệu quy mô từ hàng trăm nghìn đến hàng chục triệu bản ghi.",
    )
    add_text(
        doc,
        "Ở nhóm nghiên cứu thứ hai về quản trị chất lượng dữ liệu, hợp nhất thực thể và kiểm chứng quy trình ETL, nghiên cứu kinh điển của Richard Wang và Diane Strong (1996) trên tạp chí Journal of Management Information Systems [6] đã thay đổi cách tiếp cận truyền thống khi chứng minh chất lượng dữ liệu không chỉ giới hạn ở độ chính xác thuần túy mà bao gồm đa chiều thuộc bốn nhóm: nội tại, ngữ cảnh, biểu diễn và khả năng tiếp cận. Trên nền tảng đó, Carlo Batini và Monica Scannapieco (2016) trong chuyên khảo Data and Information Quality [8] đã hệ thống hóa các phương pháp đo lường định lượng chất lượng dữ liệu cũng như kỹ thuật phát hiện sai lệch và làm sạch dữ liệu có cấu trúc. Ở góc độ quản trị vận hành tổng thể trong tổ chức, Hiệp hội Quản trị Dữ liệu Quốc tế thông qua bộ tiêu chuẩn DAMA-DMBOK phiên bản hai (DAMA International, 2017) [3] đã chuẩn hóa sáu chiều kiểm soát chất lượng cốt lõi, quy trình quản trị siêu dữ liệu, truy vết nguồn gốc dữ liệu và các nguyên tắc bảo mật thông tin định danh nhạy cảm (PII).",
    )
    add_text(
        doc,
        "Đi sâu vào bài toán chuẩn hóa tên đối tác trong dữ liệu thương mại, chuyên khảo Data Matching của Peter Christen (2012) [7] đã phân tích toàn diện quy trình hợp nhất thực thể (Entity Resolution) qua các bước tiền xử lý chuỗi, phân khối, đối sánh và phân loại bản ghi trùng. Công trình của Christen chỉ rõ sự đánh đổi cốt lõi giữa độ chính xác (Precision) và độ bao phủ (Recall): các thuật toán đối sánh mờ tự động có thể tăng tỷ lệ phát hiện biến thể nhưng dễ gộp nhầm hai thực thể độc lập nếu tên gần giống nhau. Nhận định này là cơ sở phương pháp luận trực tiếp giúp khóa luận lựa chọn giải pháp chuẩn hóa xác định theo quy tắc kết hợp bảng ánh xạ kiểm soát để bảo vệ tính chính xác khi hợp nhất tên các công ty nhập khẩu B2B.",
    )
    add_text(
        doc,
        "Ở nhóm nghiên cứu và quy chuẩn thứ ba liên quan đến dữ liệu thương mại quốc tế và phân tích thị trường xuất khẩu, bộ hướng dẫn phương pháp thống kê thương mại hàng hóa quốc tế IMTS 2010 của Cục Kinh tế và Xã hội Liên Hợp Quốc (UN DESA, 2011) [10] đã thiết lập chuẩn mực quốc tế về việc sử dụng hồ sơ tờ khai hải quan làm nguồn dữ liệu gốc, đồng thời lưu ý rõ các vấn đề phương pháp luận như sự khác biệt định giá giữa điều kiện FOB và CIF, phân loại đối tác thương mại theo quốc gia đích và xử lý giao dịch tái xuất hoặc khu chế xuất. Về hệ thống phân loại hàng hóa, Danh mục hệ thống hài hòa phiên bản 2022 của Tổ chức Hải quan Thế giới [11] cùng Thông tư 31/2022/TT-BTC của Bộ Tài chính Việt Nam [12] cung cấp cấu trúc phân cấp chuẩn cho 9 nhóm mã HS 4 chữ số thuộc Chương 20, làm căn cứ pháp lý để xây dựng bảng chiều sản phẩm nhất quán. Để lượng hóa rủi ro phụ thuộc thị trường, hướng dẫn đánh giá mức độ tập trung thị trường bằng chỉ số Herfindahl–Hirschman (HHI) của Bộ Tư pháp và Ủy ban Thương mại Liên bang Hoa Kỳ (U.S. DOJ & FTC, 2023) [13] cung cấp công thức tính chuẩn và ba ngưỡng phân loại (< 1.500, 1.500–2.500 và > 2.500) được áp dụng rộng rãi trong nghiên cứu cơ cấu xuất khẩu.",
    )
    add_text(
        doc,
        "Tại Việt Nam, các nghiên cứu và thực hành ứng dụng Business Intelligence vào dữ liệu xuất nhập khẩu nông sản – thực phẩm trong những năm gần đây chủ yếu tập trung vào khía cạnh mô tả xu hướng thị trường ở cấp vĩ mô (dựa trên số liệu tổng hợp theo tháng hoặc theo quý từ Tổng cục Hải quan) hoặc trực quan hóa trực tiếp các tệp Excel báo cáo lên Power BI. Những hướng tiếp cận này giúp trả lời nhanh bức tranh tổng quan theo ngành hàng nhưng ít đi sâu vào bài toán kỹ thuật dữ liệu ở mức chi tiết từng dòng tờ khai hải quan như chuẩn hóa hàng nghìn biến thể tên nhà nhập khẩu nước ngoài, xử lý xung đột đơn vị tính thương mại, cô lập ngoại lệ đơn giá hay xây dựng cơ chế nạp tăng trưởng lũy đẳng theo tháng.",
    )

    add_h3(doc, "Khoảng trống nghiên cứu và định hướng triển khai của đề tài")
    add_text(
        doc,
        "Tổng hợp ba nhóm nghiên cứu và khảo sát thực tiễn khai thác dữ liệu hải quan tại các doanh nghiệp xuất khẩu quy mô vừa và nhỏ cho thấy ba khoảng trống rõ rệt cần được giải quyết đồng bộ. Khoảng trống thứ nhất nằm ở khâu kiến trúc và vận hành thực tế: phần lớn báo cáo xuất khẩu tại doanh nghiệp hiện vẫn dựa trên tệp bảng tính phẳng nạp trực tiếp vào công cụ trực quan hóa, thiếu lớp lưu trữ phân tầng chuẩn hóa và thiếu cơ chế quản lý phân vùng theo tháng, dẫn đến khó kiểm soát bản ghi trùng lặp, khó bảo toàn định nghĩa chỉ tiêu và tốn nhiều công sức thủ công mỗi khi cập nhật kỳ dữ liệu mới.",
    )
    add_text(
        doc,
        "Khoảng trống thứ hai nằm ở mức độ xử lý các khuyết tật dữ liệu tinh vi mang đặc thù dữ liệu hải quan Việt Nam. Ngay cả những tập dữ liệu đã qua sơ chế ban đầu vẫn tiềm ẩn nhiều dạng sai lệch phức tạp như cụm ngoại lệ đơn giá làm đội kim ngạch hàng chục triệu USD, lỗi ánh xạ đơn vị tính từ thùng carton sang đơn vị thể tích barrel, hiện tượng mất số 0 ở đầu mã số thuế, ngày hợp đồng giả năm 1900–1901 và tình trạng trộn lẫn giao dịch khách lẻ sân bay với khách hàng B2B quốc tế. Nếu không thiết kế tầng Staging bài bản kèm chiến lược gắn cờ kép (bảo toàn đối soát gốc nhưng lọc sạch cho phân tích), các kết luận kinh doanh rút ra từ Dashboard có nguy cơ bị sai lệch nghiêm trọng.",
    )
    add_text(
        doc,
        "Khoảng trống thứ ba nằm ở khâu kiểm chứng kỹ thuật và khả năng tái lập trong các đề tài ứng dụng kho dữ liệu. Nhiều hệ thống phân tích chỉ dừng lại ở bản thiết kế lược đồ và hình ảnh biểu đồ cuối cùng mà thiếu bộ kiểm thử tự động hồi quy, thiếu thực nghiệm kiểm thử lỗi chủ đích (Fault Injection) để chứng minh khả năng phát hiện lỗi thực sự của quy trình kiểm soát chất lượng, thiếu đo đạc hiệu năng định lượng giữa dữ liệu thô và Data Mart, đồng thời thiếu cơ chế bảo mật ẩn danh kết hợp tập dữ liệu mẫu để người đánh giá có thể chạy kiểm chứng độc lập trên môi trường sạch.",
    )
    add_text(
        doc,
        "Từ ba khoảng trống nêu trên, khóa luận xác định định hướng triển khai xuyên suốt là xây dựng hoàn chỉnh một Customer & Market Data Mart theo chuẩn Kỹ thuật dữ liệu với ngăn xếp gọn nhẹ Python, Parquet, DuckDB và Pytest. Đề tài đóng góp đồng thời ở cả ba mặt: thiết kế mô hình đa chiều Star Schema tách bạch các thực thể phù hợp dữ liệu hải quan Chương 20 HS; cài đặt đường ống ETL phân vùng lũy đẳng có kiểm soát chất lượng kép, ẩn danh doanh nghiệp Việt Nam và đối soát tự động ba tầng; cùng hệ thống kiểm thử tự động gồm sáu kịch bản tiêm lỗi chủ đích, thực nghiệm Benchmark và tập mẫu 525 dòng ẩn danh sẵn sàng tái lập độc lập.",
    )

    # 1.6 Kết chương 1
    add_h2(doc, "Kết chương")
    add_text(
        doc,
        "Chương 1 đã hệ thống hóa đầy đủ cơ sở lý thuyết về kho dữ liệu, Data Mart, đối chiếu môi trường OLTP/OLAP và làm rõ lý do lựa chọn phương pháp tiếp cận Kimball kết hợp kiến trúc ba tầng cho bài toán dữ liệu xuất khẩu. Chương cũng phân tích sâu nguyên lý mô hình dữ liệu đa chiều, Star Schema, mức chi tiết dữ liệu Grain, khóa thay thế, quy trình ETL phân vùng lũy đẳng, sáu chiều chất lượng dữ liệu theo DAMA-DMBOK cùng đặc thù cấu trúc tờ khai hải quan Chương 20 HS và năm chỉ tiêu thương mại cốt lõi. Qua phần tổng quan các công trình nghiên cứu liên quan và nhận diện ba khoảng trống thực tiễn, Chương 1 đã xác lập khung phương pháp luận trực tiếp cho quá trình khảo sát, thiết kế và xây dựng hệ thống ở Chương 2.",
    )

    # =========================================================================
    # CHƯƠNG 2. THIẾT KẾ VÀ XÂY DỰNG CUSTOMER & MARKET DATA MART
    # =========================================================================
    add_h1(doc, "THIẾT KẾ VÀ XÂY DỰNG CUSTOMER & MARKET DATA MART")

    # 2.1
    add_h2(doc, "Khảo sát dữ liệu nguồn và xác định yêu cầu nghiệp vụ")

    add_h3(doc, "Giới thiệu nguồn dữ liệu và cấu trúc dữ liệu")
    add_text(
        doc,
        "Dữ liệu đầu vào của khóa luận là tập dữ liệu tờ khai hải quan xuất khẩu nhóm hàng chế phẩm từ rau, quả và hạt thuộc Chương 20 HS do đơn vị thực tập cung cấp (tệp data_20_X_T2_T8_2026.xlsx, dung lượng 19,49 MB, đi kèm tệp từ điển mô tả cấu trúc trường dữ liệu). Phạm vi thời gian được khóa cứng trong bảy tháng đầy đủ từ ngày 03/02/2026 đến ngày 31/08/2026, nhằm đảm bảo tính liên tục theo kỳ tháng và tránh tình trạng dữ liệu thiếu ngày ở tháng biên.",
    )
    add_text(
        doc,
        "Tệp nguồn được tổ chức dưới dạng một bảng phẳng duy nhất gồm 101.977 dòng hàng trên 36.684 tờ khai hải quan duy nhất (mật độ trung bình 2,78 dòng hàng trên mỗi tờ khai và tờ khai lớn nhất chứa tới 100 dòng hàng), với 33 cột thông tin nghiệp vụ. Toàn bộ 33 cột gốc được chia thành năm nhóm thuộc tính chính và đối chiếu giữa kiểu dữ liệu mô tả trong từ điển gốc với kiểu dữ liệu chuẩn hóa khi nạp vào DuckDB tại Bảng 5.",
    )

    add_styled_table(
        doc,
        "Phân nhóm cấu trúc 33 cột dữ liệu nguồn và chuẩn hóa kiểu dữ liệu vào DuckDB",
        ["Nhóm thông tin", "Số cột", "Các cột tiêu biểu trong tệp nguồn", "Kiểu từ điển gốc → Kiểu chuẩn hóa DuckDB"],
        [
            ["1. Thời gian & Chứng từ", "7", "Năm, Tháng, Ngày, Số tờ khai, Tờ khai, Số hợp đồng, Ngày hợp đồng.", "Số tờ khai gốc ghi INT dễ tràn số 32-bit → ép VARCHAR; chuẩn hóa Ngày/Ngày HĐ sang chuỗi ISO và kiểu DATE."],
            ["2. Pháp nhân & Địa lý", "8", "MST/Tên/Địa chỉ/SĐT Cty xuất khẩu; Tên/Địa chỉ Cty nhập khẩu; Tên nuớc xuất khẩu; Tên nước nhập khẩu.", "MST gốc ghi INT làm mất số 0 đầu → ép VARCHAR và LPAD 10/13 ký tự; giữ nguyên tên cột gốc ở Raw dù sai chính tả dấu."],
            ["3. Hàng hóa & Mã HS", "5", "HS code, Mã sản phẩm, Tên sản phẩm, Xuất xứ, Thuế suất XNK.", "HS code gốc ghi INT → ép VARCHAR 8 ký tự để bảo toàn định dạng; Thuế suất XNK dùng kiểu DOUBLE."],
            ["4. Định lượng, Giá & Tiền tệ", "8", "Đơn vị tính, Số Lượng, Đơn giá Nguyên tệ, Đơn giá khai báo(USD), Trị giá USD, Nguyên tệ, Tỷ giá nguyên tệ, Tỷ giá USD.", "Các cột số lượng, đơn giá, trị giá và tỷ giá chuẩn hóa sang DOUBLE; Đơn vị tính và Nguyên tệ lưu VARCHAR."],
            ["5. Giao nhận & Hải quan", "5", "Mã phương thức thanh toán, Điều kiện giao hàng, Phương tiện vận chuyển, Chi cục hải quan, Loại hình.", "Toàn bộ lưu dạng VARCHAR và chuẩn hóa các ký tự '0' hoặc chuỗi trống về nhãn UNKNOWN ở tầng Staging."],
        ],
        col_widths_cm=[3.2, 1.5, 5.9, 6.0],
        col_aligns=["L", "C", "L", "L"],
    )

    add_text(
        doc,
        "Qua đối chiếu cấu trúc tại Bảng 5, nghiên cứu phát hiện hai điểm bất cập kỹ thuật ngay ở tệp từ điển mô tả ban đầu. Thứ nhất, từ điển gốc định nghĩa các trường định danh dài như mã số thuế (9 đến 13 chữ số), số tờ khai (12 chữ số) và mã HS (8 chữ số) bằng kiểu số nguyên (INT), điều này vừa gây tràn miền giá trị số nguyên 32-bit, vừa là nguyên nhân trực tiếp khiến bảng tính Excel tự cắt bỏ chữ số 0 ở đầu mã số thuế. Thứ hai, tiêu đề cột “Tên nuớc xuất khẩu” bị sai vị trí dấu chính tả tiếng Việt so với cột “Tên nước nhập khẩu”. Do đó, tầng Raw giữ nguyên cấu trúc tên cột gốc để đảm bảo truy vết nguyên trạng nhưng ép toàn bộ các trường mã định danh sang kiểu chuỗi văn bản (VARCHAR) ngay từ bước đọc tệp.",
    )
    add_text(
        doc,
        "Về phân bố khối lượng theo thời gian, kịch bản khảo sát tự động src/split_monthly.py đã thống kê số dòng hàng, số tờ khai duy nhất, tổng trị giá USD khai báo và khoảng ngày hợp lệ của từng tháng trong giai đoạn nghiên cứu. Kết quả chi tiết được tổng hợp tại Bảng 6.",
    )

    add_styled_table(
        doc,
        "Quy mô dữ liệu hải quan xuất khẩu Chương 20 HS theo kỳ tháng (02–08/2026)",
        ["Kỳ tháng", "Số dòng hàng", "Số tờ khai duy nhất", "Tổng trị giá USD khai báo", "Tỷ trọng (%)", "Khoảng ngày tờ khai"],
        [
            ["2026-02", "11.026", "4.416", "148.818.791,02", "10,87%", "03/02/2026 – 28/02/2026"],
            ["2026-03", "14.692", "6.250", "172.454.570,87", "12,60%", "01/03/2026 – 31/03/2026"],
            ["2026-04", "14.769", "6.319", "185.344.470,65", "13,54%", "01/04/2026 – 30/04/2026"],
            ["2026-05", "15.142", "6.601", "275.084.653,89", "20,10%", "01/05/2026 – 31/05/2026"],
            ["2026-06", "14.791", "6.464", "183.728.765,48", "13,42%", "01/06/2026 – 30/06/2026"],
            ["2026-07", "15.765", "6.634", "200.303.200,95", "14,64%", "01/07/2026 – 31/07/2026"],
            ["2026-08", "15.792", "6.634", "202.854.078,33", "14,82%", "01/08/2026 – 31/08/2026"],
            ["Tổng cộng", "101.977", "36.684", "1.368.588.531,19", "100,00%", "03/02/2026 – 31/08/2026"],
        ],
        col_widths_cm=[2.2, 2.2, 2.4, 3.9, 2.1, 3.8],
        col_aligns=["C", "R", "R", "R", "R", "C"],
    )

    add_text(
        doc,
        "Số liệu tại Bảng 6 cho thấy quy mô dòng hàng phân bố khá ổn định từ tháng 3 đến tháng 8 (dao động khoảng 14.692 đến 15.792 dòng mỗi tháng trên 6.250 đến 6.634 tờ khai), riêng tháng 2 có số lượng thấp hơn (11.026 dòng) do trùng kỳ nghỉ Tết Nguyên đán. Tuy nhiên, một tín hiệu bất thường lộ rõ ngay ở bảng tổng hợp thô là tổng trị giá khai báo tháng 5 tăng vọt lên 275,08 triệu USD (chiếm tới 20,10% tổng 7 tháng) dù số dòng hàng chỉ nhỉnh hơn tháng 4 chưa tới 3%. Hiện tượng này đặt ra yêu cầu bắt buộc phải kiểm tra sâu chất lượng đơn giá và trị giá ở bước tiếp theo.",
    )

    add_h3(doc, "Đánh giá chất lượng và các vấn đề tồn tại trong dữ liệu")
    add_text(
        doc,
        "Mặc dù tệp mô tả dữ liệu ban đầu đặt tên bảng là clean_20_X_T2_T8_2026, kết quả quét định lượng toàn bộ 101.977 dòng bằng chương trình khảo sát cho thấy dữ liệu nguồn vẫn tồn tại chín nhóm khuyết tật ảnh hưởng trực tiếp tới mô hình dữ liệu và độ chính xác của chỉ số phân tích. Toàn bộ chín nhóm lỗi kèm quy mô đo đếm và hướng xử lý tương ứng được tổng hợp tại Bảng 7.",
    )

    add_styled_table(
        doc,
        "Các nhóm lỗi dữ liệu phát hiện qua khảo sát nguồn (101.977 dòng) và hướng xử lý",
        ["STT", "Nhóm lỗi dữ liệu", "Quy mô phát hiện", "Biểu hiện chính và quy tắc xử lý"],
        [
            ["1", "Bất thường đơn giá và trị giá USD", "623 dòng (0,61%); lệch 92,15 triệu USD", "616 dòng có đơn giá gốc lệch trên 10 lần so với đơn giá USD (tập trung ngày 03/05 tại khách lẻ sân bay TSN, cộng thêm 57,44 triệu USD) và 1 dòng tháng 2 trị giá 34,12 triệu USD (1.445 USD/kg). Xử lý: giữ nguyên trị giá gốc để đối soát, gắn cờ lọc phạm vi phân tích sạch."],
            ["2", "Phân mảnh tên nhà nhập khẩu", "5.734 tên thô; gộp 351 nhóm còn 5.323 thực thể", "Cùng một đối tác có nhiều cách viết dấu câu và hậu tố (ví dụ STAR SNACKS xuất hiện dưới 3 biến thể với tổng 30,32 triệu USD). Xử lý: chuẩn hóa chuỗi bằng Regex kết hợp bảng ánh xạ kiểm soát."],
            ["3", "Nhãn khách lẻ và hành khách", "17 mẫu tên; 10.652 dòng", "Gồm 13 nhãn bán lẻ sân bay (8.682 dòng) và 4 nhãn hành khách xuất cảnh (1.970 dòng). Xử lý: gắn loại khách hàng phi định danh (is_identifiable = FALSE); tránh lọc nhầm công ty thật có từ 'RETAIL'."],
            ["4", "Thiếu quốc gia đích và giao dịch nội địa", "7.453 dòng trống; 14.885 dòng 'Viet Nam'", "Phát sinh từ bán lẻ sân bay và xuất tại chỗ/DNCX; đồng thời có 480 đối tác nhận hàng tại từ 2 nước trở lên. Xử lý: tách riêng bảng dim_market và phân loại phạm vi thị trường."],
            ["5", "Nhầm đơn vị tính 'Thể tích (barrel)'", "24 đơn vị tính; 7.912 dòng barrel (7,76%)", "Đối chiếu mô tả hàng cho thấy nhãn 'barrel' thực chất là lỗi ánh xạ từ thùng carton (snack, dưa chuột lọ). Xử lý: không quy đổi sang lít; chỉ quy đổi kg, tấn, lbs sang khối lượng chuẩn (19.966 dòng, phủ 58,24% kim ngạch)."],
            ["6", "MST bị mất số 0 đầu và trùng tên", "58.048 dòng (722 MST 9 số, 36 MST 12 số)", "Excel lưu MST dạng số nên làm mất số 0 đầu; có 3 MST mang 2 tên viết khác nhau. Xử lý: bổ sung số 0 đầu về đúng 10/13 ký tự, băm SHA-256 làm khóa và ẩn danh thành EXP_0001..1254."],
            ["7", "Ngày hợp đồng giả (năm 1900–1901)", "12.163 dòng (11,93%); 248 ngày sau TK; 20 dòng > 2026", "Dùng ngày mặc định 1900-12-30 / 1901-01-30 của Excel thay cho giá trị rỗng. Xử lý: chuyển về NULL nếu ngoài giai đoạn 2020–2026 và bật cờ cảnh báo."],
            ["8", "Chuỗi '0' thay cho giá trị rỗng", "10.525 Số HĐ; 1.321 Thanh toán; 89 Nguyên tệ", "Làm nhiễu thống kê khi phân nhóm theo phương thức thanh toán hoặc tiền tệ. Xử lý: chuẩn hóa chuỗi '0' và chuỗi rỗng về UNKNOWN hoặc NULL."],
            ["9", "Thiếu số thứ tự dòng hàng gốc", "16.812 dòng trùng 4 trường; 4 dòng trùng 7 trường", "Một tờ khai có thể có nhiều dòng cùng mã HS và tên hàng nên không dùng tổ hợp cột nghiệp vụ làm khóa chính. Xử lý: đánh số thứ tự dòng trong từng tệp tháng để tạo khóa thay thế duy nhất."],
        ],
        col_widths_cm=[1.3, 3.4, 3.5, 8.4],
        col_aligns=["C", "L", "L", "L"],
    )

    add_text(
        doc,
        "Đi sâu phân tích nhóm lỗi nghiêm trọng nhất là bất thường đơn giá và trị giá USD (nhóm 1 tại Bảng 7), dữ liệu nguồn có 10.175 dòng khai nguyên tệ là USD nhưng đơn giá nguyên tệ lệch quá 1% so với đơn giá khai báo USD (tổng trị giá 183,55 triệu USD). Trong số này, 623 dòng rơi vào nhóm bất thường nghiêm trọng với tổng tác động chênh lệch lên tới 92,15 triệu USD (chiếm 6,73% tổng kim ngạch toàn tập dù chỉ chiếm 0,61% số dòng). Nguyên nhân trực tiếp tập trung ở hai cụm điển hình: cụm giao dịch khách lẻ tại sân bay Tân Sơn Nhất ngày 03/05/2026 bị nhân sai tỷ giá/đơn giá làm đội kim ngạch tháng 5 thêm 57,44 triệu USD, và một dòng hàng đơn lẻ trong tháng 2/2026 khai trị giá 34,12 triệu USD với đơn giá lên tới 1.445 USD/kg. Nếu tự ý xóa các bản ghi này, kho dữ liệu sẽ không còn khớp đối soát với tệp nguồn; ngược lại nếu giữ nguyên không gắn cờ thì tốc độ tăng trưởng tháng 5 sẽ bị phóng đại sai lệch lên +48,42%.",
    )
    add_text(
        doc,
        "Ở khía cạnh nhận diện đối tác nhập khẩu (nhóm 2 và 3), dữ liệu gốc ghi nhận 5.734 chuỗi tên công ty nhập khẩu khác nhau. Kiểm tra chi tiết cho thấy nhiều đối tác lớn bị phân mảnh thành 2 đến 3 cách viết khác nhau do dấu chấm, dấu phẩy hoặc viết tắt hậu tố pháp lý, chẳng hạn STAR SNACKS xuất hiện dưới ba biến thể (STAR SNACKS CO.,LLC; STAR SNACKS CO LLC; STAR SNACKS CO., LLC), hay OLAM INTERNATIONAL LIMITED, SAM'S (SHANGHAI) INVESTMENT CO. LTD., H2COCO PTY LTD và FENGLE FOODS đều có từ hai đến ba biến thể. Đồng thời, trong số các tên chứa từ khóa liên quan tới bán lẻ, khảo sát phát hiện có doanh nghiệp thương mại B2B hợp pháp mang từ 'RETAIL' trong tên công ty (như chi nhánh thuộc nhóm MITSUI RETAIL). Phát hiện này cho thấy quy tắc lọc khách lẻ tuyệt đối không được chặn cứng theo từ khóa tiếng Anh 'RETAIL', mà phải nhắm chính xác vào các cụm từ khách lẻ sân bay và hành khách xuất cảnh bằng tiếng Việt hoặc từ 'PASSENGER'.",
    )
    add_text(
        doc,
        "Ở khía cạnh đơn vị tính và địa lý (nhóm 4 và 5), tập dữ liệu chứa 24 loại đơn vị tính khác nhau. Đối chiếu mô tả tên sản phẩm của 7.912 dòng mang nhãn 'Thể tích (barrel)' cho thấy hàng hóa thực tế là snack rau củ, mứt hoặc dưa chuột lọ đóng theo thùng carton — đây là lỗi ánh xạ tự động từ đơn vị 'thùng' tiếng Việt sang 'barrel' (thùng phi 159 lít) trong khâu chuẩn bị dữ liệu đầu vào. Việc giữ nguyên đơn vị gốc và chỉ quy đổi chính xác 19.966 dòng thuộc ba đơn vị khối lượng chắc chắn (kg, tấn, lbs — chiếm 58,24% tổng kim ngạch) giúp tránh sai lệch nghiêm trọng về sản lượng. Tương tự, việc phát hiện 14.885 dòng mang nước nhập khẩu là 'Viet Nam' (trị giá 87,98 triệu USD, chủ yếu là xuất tại chỗ vào doanh nghiệp chế xuất và bán lẻ sân bay), 7.453 dòng bị trống nước đích (11,13 triệu USD) cùng 480 đối tác giao nhận hàng tại từ hai quốc gia trở lên là căn cứ định lượng thuyết phục để tách riêng chiều thị trường và chiều khách hàng trong Star Schema.",
    )

    add_h3(doc, "Xác định yêu cầu nghiệp vụ")
    add_text(
        doc,
        "Từ mục tiêu đề tài và kết quả khảo sát dữ liệu nguồn, hệ thống Customer & Market Data Mart được xác định theo ba nhóm yêu cầu cốt lõi gồm yêu cầu về chỉ tiêu phân tích hai phạm vi, yêu cầu chức năng của đường ống dữ liệu và yêu cầu phi chức năng về hiệu năng, bảo mật và khả năng tái lập.",
    )
    add_text(
        doc,
        "Về nguyên tắc báo cáo chỉ tiêu, hệ thống áp dụng chuẩn hai phạm vi số liệu song song. Phạm vi khai báo gốc (Reported Scope, đủ 101.977 dòng) được dùng để đối soát số lượng dòng và tổng kim ngạch USD giữa các tầng Raw, Staging, Fact và Mart nhằm bảo đảm tính minh bạch kiểm toán. Phạm vi phân tích sạch (Clean Analytical Scope, lọc theo điều kiện is_analytical_valid = TRUE) được dùng để tính xu hướng tăng trưởng tháng, tỷ trọng thị trường, cơ cấu sản phẩm, chỉ số tập trung HHI và xếp hạng đối tác B2B. Hợp đồng năm chỉ tiêu quản trị (KPI Contract) của Data Mart được chuẩn hóa tại Bảng 8.",
    )

    add_styled_table(
        doc,
        "Từ điển chỉ số quản trị (KPI Contract) của Customer & Market Data Mart",
        ["Mã KPI", "Tên chỉ tiêu", "Cách tính chuẩn", "Bảng nguồn chính", "Nguyên tắc kiểm soát"],
        [
            ["KPI-01", "Tổng kim ngạch xuất khẩu (USD)", "Tổng reported_usd_value cho phạm vi gốc; tổng có điều kiện is_analytical_valid cho phạm vi sạch.", "fact_export_line và mart_market_monthly", "Đối soát tổng gốc theo tháng khớp 100% với tầng Raw (lệch < 0,01 USD)."],
            ["KPI-02", "Tăng trưởng theo tháng (MoM%)", "Tỷ lệ thay đổi kim ngạch tháng hiện tại so với tháng liền trước theo report_month.", "mart_market_monthly", "Tính song song hai phạm vi để thấy rõ tác động của lỗi tháng 2 và tháng 5."],
            ["KPI-03", "Tỷ trọng thị trường và sản phẩm", "Tỷ lệ kim ngạch từng quốc gia, khu vực hoặc nhóm HS trên tổng kim ngạch hợp lệ.", "mart_market_monthly", "Tổng tỷ trọng toàn bộ các nhóm khi không lọc đạt 100,00% (±0,01%)."],
            ["KPI-04", "Chỉ số tập trung thị trường (HHI)", "Tổng bình phương thị phần quốc tế (%) trên thang 0–10.000, kèm CR5 và CR10.", "mart_market_monthly (phạm vi quốc tế)", "Loại trừ Viet Nam (nội địa) và UNKNOWN khỏi mẫu số quốc tế."],
            ["KPI-05", "Quy mô và tần suất khách hàng B2B", "Kim ngạch sạch, số tờ khai duy nhất, giá trị bình quân/tờ khai và số tháng hoạt động.", "mart_customer_summary (khách định danh)", "Đếm lô hàng bằng COUNT DISTINCT số tờ khai, không dùng COUNT(*)."],
        ],
        col_widths_cm=[1.7, 2.7, 4.4, 4.4, 3.4],
        col_aligns=["C", "L", "L", "L", "L"],
    )

    add_text(doc, "Về mặt kỹ thuật, hệ thống cần đáp ứng năm yêu cầu chức năng chính:")
    add_bullet(doc, "Tự động tách tệp nguồn thành các phân vùng Parquet theo từng kỳ tháng kèm tệp kê khai mã băm SHA-256 và báo cáo khảo sát định lượng dữ liệu thô.")
    add_bullet(doc, "Thực thi toàn bộ luồng nạp Raw – Staging – Mart bằng một câu lệnh dòng lệnh duy nhất (CLI), hỗ trợ nạp trọn bộ nhiều tháng hoặc nạp lại riêng một tháng chỉ định.")
    add_bullet(doc, "Tự động chuẩn hóa danh mục HS Chương 20, ánh xạ đầy đủ 169 giá trị thị trường đích, hợp nhất biến thể tên nhà nhập khẩu, khôi phục số 0 đầu MST và ẩn danh doanh nghiệp xuất khẩu Việt Nam.")
    add_bullet(doc, "Tự động chạy bộ quy tắc kiểm tra chất lượng dữ liệu, đối soát số dòng và tổng kim ngạch qua ba tầng, ghi nhật ký vào bảng quản trị và chủ động quay lui giao dịch khi có vi phạm.")
    add_bullet(doc, "Tự động xuất các bảng tầng Mart ra định dạng Parquet và CSV sẵn sàng kết nối cho Power BI Desktop, đồng thời tổng hợp báo cáo kết quả 5 KPI và tình huống minh họa Hoa Kỳ HS 2009.")

    add_text(doc, "Bên cạnh yêu cầu chức năng, đề tài thiết lập bốn yêu cầu phi chức năng bắt buộc nhằm đảm bảo tính chuẩn mực của một hệ thống Kỹ thuật dữ liệu:")
    add_bullet(doc, "Tính lũy đẳng và độ ổn định: chạy lại một kỳ tháng bất kỳ nhiều lần phải cho ra kết quả khớp tuyệt đối, không sinh bản ghi trùng và không làm biến đổi khóa thay thế của các kỳ đã nạp trước.")
    add_bullet(doc, "Hiệu năng cục bộ: hoàn tất nạp toàn bộ 7 tháng (101.977 dòng) dưới 30 giây trên máy tính cá nhân và rút ngắn rõ rệt độ trễ truy vấn 5 KPI trên tầng Mart so với bảng phẳng Raw.")
    add_bullet(doc, "Bảo mật thông tin doanh nghiệp: 0% thông tin định danh thật của doanh nghiệp xuất khẩu Việt Nam xuất hiện tại tầng Mart và trong kho mã nguồn công khai.")
    add_bullet(doc, "Tính tái lập độc lập: quản lý môi trường và phiên bản thư viện nhất quán bằng pyproject.toml và uv.lock, đi kèm tập mẫu 525 dòng ẩn danh để bất kỳ ai cũng chạy kiểm chứng được toàn bộ quy trình ETL và bộ kiểm thử trên máy sạch mà không cần tệp Excel gốc.")

    # 2.2
    add_h2(doc, "Thiết kế kiến trúc và mô hình dữ liệu")

    add_h3(doc, "Kiến trúc tổng thể Raw – Staging – Mart")
    add_text(
        doc,
        "Hệ thống Customer & Market Data Mart được tổ chức theo kiến trúc lưu trữ ba tầng trong cơ sở dữ liệu DuckDB cục bộ (warehouse/kltn_export.duckdb), đi kèm một schema quản trị siêu dữ liệu và danh mục tham chiếu (schema meta). Cách tách biệt này bảo đảm mọi quy tắc nghiệp vụ, bảng danh mục tham chiếu (config/*.csv) và mã biến đổi SQL (sql/01 đến sql/05) đều được quản lý theo phiên bản rõ ràng, dễ kiểm tra độc lập từng tầng mà không pha trộn lẫn lộn logic điều phối với dữ liệu. Luồng dữ liệu tổng thể từ tệp nguồn đến tầng phân tích và kiểm thử được minh họa tại Hình 1.",
    )

    add_figure(
        doc,
        FIG_DIR / "fig1_architecture_3layers.png",
        "Kiến trúc xử lý dữ liệu ba tầng (Raw – Staging – Mart) của hệ thống Customer & Market Data Mart",
        width_cm=15.8,
    )

    add_text(doc, "Mỗi schema trong cơ sở dữ liệu DuckDB đảm nhiệm một vai trò độc lập nhằm dễ kiểm soát, đối soát và bảo trì:")
    add_bullet(doc, "Schema meta: lưu ba bảng danh mục tham chiếu được đồng bộ tự động từ thư mục config (ref_hs20 chứa 9 nhóm HS4 Chương 20, ref_market_region chứa ánh xạ 169 giá trị tên quốc gia/khu vực và ref_customer_mapping chứa các quy tắc hợp nhất đối tác kiểm duyệt) cùng ba bảng nhật ký kiểm toán vận hành (file_manifest, pipeline_runs và reconciliation_log).")
    add_bullet(doc, "Schema raw: lưu nguyên trạng 33 cột nguồn từ bảy tệp Parquet tháng vào bảng raw.export_declarations kèm bảy cột siêu dữ liệu truy vết gồm số dòng Excel gốc, hai cột ngày chuẩn ISO, kỳ tháng report_month, số thứ tự dòng trong tháng source_month_row_num, tên tệp nguồn và thời điểm nạp.")
    add_bullet(doc, "Schema staging: bảng staging.stg_export_lines là lớp xử lý trung gian duy nhất chứa toàn bộ quy tắc làm sạch bằng SQL thuần gồm tạo khóa thay thế dòng hàng, khôi phục số 0 đầu MST và băm SHA-256 có muối, hợp nhất tên khách hàng, chuẩn hóa quốc gia, phân cấp mã HS, quy đổi khối lượng chuẩn kg và tính năm cờ chất lượng dữ liệu.")
    add_bullet(doc, "Schema mart: tổ chức dữ liệu phục vụ phân tích theo lược đồ hình sao gồm bảng sự kiện fact_export_line, năm bảng chiều chuẩn hóa, hai bảng tổng hợp sẵn phục vụ tăng tốc truy vấn và một khung nhìn chuyên biệt cho bài toán nước ép xuất sang Hoa Kỳ.")

    add_h3(doc, "Thiết kế mô hình Star Schema")
    add_text(
        doc,
        "Mô hình lược đồ hình sao của Customer & Market Data Mart được thể hiện trực quan tại Hình 2. Thiết kế này bao gồm một bảng sự kiện trung tâm mart.fact_export_line liên kết theo quan hệ một–nhiều với năm bảng chiều độc lập gồm dim_date, dim_customer, dim_exporter, dim_market và dim_product. Mỗi quyết định phân tách bảng chiều đều dựa trực tiếp trên bằng chứng định lượng thu được ở bước khảo sát dữ liệu nguồn.",
    )

    add_figure(
        doc,
        FIG_DIR / "fig2_star_schema_erd.png",
        "Lược đồ hình sao (Star Schema / ERD) của Customer & Market Data Mart xuất khẩu rau quả chế biến Chương 20 HS",
        width_cm=15.8,
    )

    add_text(
        doc,
        "Thứ nhất, bảng dim_market (169 bản ghi gồm 167 thị trường quốc tế, 1 thị trường nội địa Viet Nam và 1 bản ghi mặc định UNKNOWN mã -1) được tách độc lập khỏi bảng dim_customer (5.323 bản ghi). Cơ sở thực chứng là có tới 480 đối tác nhập khẩu giao nhận hàng tới từ hai quốc gia đích trở lên, tiêu biểu như OLAM INTERNATIONAL LIMITED nhận hàng tại 36 thị trường sạch (37 thị trường tổng) hay ALL MARKET SINGAPORE PTE. LTD. đặt trụ sở tại Singapore nhưng nhập nước ép giao trực tiếp vào Hoa Kỳ. Nếu gộp thuộc tính quốc gia vào bảng khách hàng sẽ làm chia cắt một thực thể đối tác thành nhiều bản ghi rời rạc và gây sai lệch khi xếp hạng khách hàng toàn cầu.",
    )
    add_text(
        doc,
        "Thứ hai, bảng dim_customer lưu 5.323 thực thể gồm 5.305 khách hàng B2B định danh, 13 nhãn bán lẻ sân bay, 4 nhãn hành khách xuất cảnh và 1 bản ghi UNKNOWN (-1). Bảng sử dụng khóa nghiệp vụ duy nhất customer_norm_key sau bước hợp nhất thực thể, chọn tên hiển thị customer_display_name theo cách viết có tổng trị giá USD lớn nhất (hoặc tên chuẩn trong bảng customer_mapping.csv), đồng thời lưu kèm thuộc tính customer_type, cờ is_identifiable và biến đếm raw_variant_count giúp người dùng theo dõi trực tiếp số biến thể tên gốc đã được gộp.",
    )
    add_text(
        doc,
        "Thứ ba, bảng dim_product được thiết kế ở cấp hạt mã HS 8 chữ số gồm 85 mã Chương 20 cùng 1 bản ghi UNKNOWN (-1) (tổng 86 bản ghi), lưu gọn toàn bộ phân cấp HS8, HS6, HS4, tên nhóm hàng tiếng Việt và tiếng Anh theo Thông tư 31/2022/TT-BTC cùng cờ boolean is_juice_hs2009. Do dữ liệu gốc chứa tới 30.570 chuỗi mô tả hàng hóa tự do và 77.560 dòng ghi mã sản phẩm là 'Không xác định', việc cố định bảng chiều sản phẩm theo mã HS 8 chữ số giúp giữ bảng chiều gọn gàng, ổn định và không phình to theo mô tả văn bản tự do; phần mô tả sản phẩm chi tiết vẫn được bảo toàn trên bảng Fact để tra cứu khi cần.",
    )
    add_text(
        doc,
        "Thứ tư, bảng dim_exporter lưu 1.254 doanh nghiệp xuất khẩu Việt Nam cùng 1 bản ghi UNKNOWN (-1) (tổng 1.255 bản ghi). Khóa nghiệp vụ sử dụng chuỗi băm SHA-256 dài 64 ký tự của mã số thuế đã đệm đủ số 0 đầu kèm muối bảo mật, hiển thị ở tầng phân tích bằng mã giả danh tuần tự từ EXP_0001 đến EXP_1254 cùng biến đếm số cách viết tên gốc (raw_name_variant_count). Toàn bộ thông tin nhạy cảm gồm MST thật, tên công ty, địa chỉ và số điện thoại doanh nghiệp Việt Nam bị loại bỏ hoàn toàn khỏi tầng Mart.",
    )
    add_text(
        doc,
        "Thứ năm, bảng dim_date bao phủ 210 ngày liên tục từ 03/02/2026 đến 31/08/2026, sử dụng khóa ngày dạng số nguyên thông minh YYYYMMDD (ví dụ 20260503) kèm đầy đủ các thuộc tính năm, quý, tháng, nhãn kỳ year_month (YYYY-MM), ngày trong tháng, thứ trong tuần theo chuẩn ISO (1 đến 7) và cờ cuối tuần is_weekend. Nhờ thiết kế này, các công thức so sánh cùng kỳ và tăng trưởng MoM% trong cả SQL lẫn DAX của Power BI đều vận hành chuẩn xác.",
    )

    add_h3(doc, "Xác định Grain và nguyên tắc thiết kế bảng Fact")
    add_text(
        doc,
        "Mức độ chi tiết (Grain) của bảng trung tâm mart.fact_export_line là một dòng hàng chi tiết trên tờ khai hải quan xuất khẩu, chứa đúng 101.977 bản ghi khớp tỷ lệ 1:1 với bảng tầng Raw và Staging. Một thách thức kỹ thuật cụ thể phát hiện trong quá trình khảo sát là tệp hải quan nguồn không có cột số thứ tự dòng hàng trong tờ khai, trong khi thực tế có tới 16.812 dòng trùng tổ hợp bốn trường (số tờ khai, mã HS, mã sản phẩm, tên sản phẩm) và thậm chí 4 dòng trùng đồng thời cả bảy trường thông tin chính. Do đó, phương án băm tổ hợp các cột thuộc tính nghiệp vụ để làm khóa chính sẽ thất bại do sinh trùng khóa.",
    )
    add_text(
        doc,
        "Để giải quyết triệt để bài toán định danh dòng hàng mà vẫn giữ được tính lũy đẳng khi chạy lại từng tháng, kịch bản tách tệp tháng gán cố định cột số thứ tự dòng source_month_row_num trong mỗi tệp Parquet tháng. Tại tầng Staging, khóa chính đại diện export_line_sk được tính theo công thức xác định SHA256(report_month || '|' || source_month_row_num). Cơ chế này bảo đảm 100% tính duy nhất trên toàn bộ 101.977 dòng, giữ nguyên giá trị khóa khi nạp lại bất kỳ tháng nào và cho phép truy vết thẳng về đúng vị trí dòng trong tệp tháng nguồn.",
    )
    add_text(
        doc,
        "Các cột trong bảng mart.fact_export_line được tổ chức rõ ràng theo bốn nhóm chức năng: nhóm khóa chính và năm khóa ngoại nối tới năm bảng chiều (áp dụng hàm dự phòng COALESCE(..., -1) để không bao giờ để lọt NULL làm rơi bản ghi khi nối); nhóm thuộc tính giao dịch suy biến (Degenerate Dimensions như report_month, declaration_no, declaration_full, contract_date, export_type, customs_office, incoterms, transport_mode, payment_method, currency_code, origin_country và product_description); nhóm thước đo định lượng (raw_quantity, std_weight_kg, unit_price_orig, unit_price_usd, reported_usd_value và implied_orig_usd_value); cuối cùng là nhóm cờ quản lý chất lượng và đơn vị tính (is_weight_convertible, is_mislabeled_barrel_flag, dq_price_mismatch_flag, dq_severe_price_anomaly_flag, dq_invalid_contract_date_flag, dq_mst_padded_flag và cờ tổng hợp is_analytical_valid).",
    )

    add_h3(doc, "Thiết kế các bảng dữ liệu tổng hợp và khung nhìn phục vụ phân tích")
    add_text(
        doc,
        "Mặc dù DuckDB và Power BI có thể truy vấn trực tiếp bảng sự kiện 101.977 dòng khá nhanh, việc xây dựng thêm lớp tổng hợp sẵn (Pre-aggregated Mart Tables) mang lại hai lợi ích quan trọng là cố định hóa cách tính các chỉ số phức tạp (như đếm số tờ khai duy nhất hay tổng hợp xuyên suốt bảy tháng theo khách hàng) và rút ngắn thời gian phản hồi truy vấn xuống còn vài mili-giây. Tầng Mart triển khai hai bảng tổng hợp vật lý và một khung nhìn chuyên đề được làm mới tự động trong tệp sql/04_mart_fact_and_views.sql:",
    )
    add_bullet(doc, "Bảng mart.mart_market_monthly (6.387 dòng): tổng hợp ở mức hạt kỳ tháng × thị trường × mã HS8 × cờ is_analytical_valid, lưu sẵn số dòng hàng, số tờ khai duy nhất, kim ngạch gốc, kim ngạch sạch và tổng khối lượng chuẩn kg. Bảng được cập nhật cô lập theo phân vùng report_month và phục vụ trực tiếp cho KPI-01, KPI-02, KPI-03 và KPI-04.")
    add_bullet(doc, "Bảng mart.mart_customer_summary (5.322 dòng): tổng hợp xuyên suốt toàn bộ các tháng đang có trong kho theo từng thực thể khách hàng (khóa chính customer_sk), tính sẵn số dòng, số tờ khai gốc và sạch, tổng kim ngạch sạch, kim ngạch bình quân mỗi tờ khai, khối lượng chuẩn kg, số thị trường quốc tế nhận hàng, số nhóm mã HS4, số tháng hoạt động cùng ngày giao dịch đầu tiên và gần nhất để phục vụ KPI-05.")
    add_bullet(doc, "Khung nhìn mart.vw_case_study_usa_juice: lọc sẵn lát cắt giao dịch xuất khẩu sang Hoa Kỳ (market_name_std = 'United States of America') thuộc nhóm nước ép trái cây HS 2009 (is_juice_hs2009 = TRUE) và nối đầy đủ năm bảng chiều để phục vụ phân tích tình huống doanh nghiệp OEM ở Chương 3.")

    add_h3(doc, "Xây dựng Data Dictionary và cấu trúc kho dữ liệu")
    add_text(
        doc,
        "Từ điển dữ liệu (Data Dictionary) giúp chuẩn hóa cách hiểu chung giữa nhóm kỹ thuật dữ liệu và nhóm phân tích kinh doanh về tên bảng, quy mô bản ghi, khóa chính và ý nghĩa từng cột dữ liệu. Bảng 9 tổng hợp tám bảng vật lý cốt lõi thuộc tầng Mart kèm số lượng bản ghi thực tế sau khi nạp trọn vẹn bảy tháng.",
    )

    add_styled_table(
        doc,
        "Cấu trúc Data Dictionary các bảng cốt lõi thuộc tầng Mart (schema mart)",
        ["Tên bảng", "Số dòng", "Khóa chính / Duy nhất", "Nhóm trường thông tin và chỉ số chính"],
        [
            ["fact_export_line", "101.977", "PK: export_line_sk", "5 khóa ngoại nối tới bảng chiều; thông tin tờ khai, hợp đồng, Incoterms, vận tải, thanh toán; chỉ số số lượng, khối lượng kg, đơn giá, trị giá USD; các cờ chất lượng dữ liệu và is_analytical_valid."],
            ["dim_date", "210", "PK: date_sk (YYYYMMDD)", "Ngày đầy đủ (DATE), năm, quý, tháng, ngày trong tháng, thứ trong tuần ISO, nhãn YYYY-MM và cờ cuối tuần."],
            ["dim_customer", "5.323", "PK: customer_sk; UK: customer_norm_key", "Tên hiển thị chuẩn hóa, loại khách hàng (B2B, khách lẻ sân bay, hành khách, UNKNOWN), cờ định danh và số biến thể tên gốc."],
            ["dim_exporter", "1.255", "PK: exporter_sk; UK: tax_id_hash", "Mã giả danh EXP_0001..1254 (hoặc EXP_UNKNOWN), mã băm SHA-256 của MST và số biến thể tên gốc; không chứa thông tin định danh thật."],
            ["dim_market", "169", "PK: market_sk; UK: market_name_std", "Tên quốc gia chuẩn hóa, phạm vi thị trường (quốc tế, nội địa/DNCX, UNKNOWN) và phân nhóm 11 khu vực địa lý."],
            ["dim_product", "86", "PK: product_sk; UK: hs_code_8", "Mã HS 8 số, 6 số, 4 số (2001–2009), tên nhóm HS4 tiếng Việt và tiếng Anh theo Thông tư 31/2022/TT-BTC, cờ nhóm nước ép HS 2009."],
            ["mart_market_monthly", "6.387", "Tổ hợp tháng × thị trường × HS8 × cờ sạch", "Số dòng hàng, số tờ khai duy nhất, kim ngạch gốc, kim ngạch sạch, khối lượng chuẩn kg kèm nhãn thị trường và sản phẩm."],
            ["mart_customer_summary", "5.322", "PK: customer_sk", "Số dòng, số tờ khai (gốc và sạch), kim ngạch sạch, bình quân USD/tờ khai, khối lượng kg, số thị trường, số nhóm HS4 và số tháng giao dịch."],
        ],
        col_widths_cm=[4.5, 1.8, 3.8, 6.5],
        col_aligns=["L", "R", "L", "L"],
    )

    add_text(
        doc,
        "Nhằm làm rõ hơn chi tiết kỹ thuật tại trung tâm lược đồ hình sao, Bảng 10 trình bày đặc tả 32 cột của bảng sự kiện mart.fact_export_line theo từng nhóm vai trò, kiểu dữ liệu SQL trong DuckDB và ràng buộc toàn vẹn tương ứng.",
    )

    add_styled_table(
        doc,
        "Đặc tả chi tiết các nhóm trường thông tin của bảng sự kiện mart.fact_export_line",
        ["Nhóm cột", "Danh sách cột (32 cột)", "Kiểu dữ liệu & Ràng buộc", "Vai trò trong truy vấn và kiểm soát"],
        [
            ["Khóa chính", "export_line_sk", "VARCHAR PRIMARY KEY", "Mã băm SHA-256 xác định từ kỳ tháng và số dòng, đảm bảo duy nhất 100%."],
            ["Khóa ngoại chiều (5 cột)", "date_sk, customer_sk, exporter_sk, market_sk, product_sk", "INTEGER NOT NULL", "Liên kết 1–nhiều tới 5 bảng Dimension; dùng mặc định -1 nếu khuyết thông tin."],
            ["Thuộc tính chứng từ (12 cột)", "report_month, declaration_no, declaration_full, contract_date, export_type, customs_office, incoterms, transport_mode, payment_method, currency_code, origin_country, product_description", "VARCHAR / DATE (report_month, declaration_no NOT NULL)", "Cung cấp chiều suy biến để lọc loại hình, điều kiện giao hàng, đếm tờ khai duy nhất và khoanh vùng phân vùng tháng."],
            ["Định lượng & Đơn vị (7 cột)", "raw_uom, raw_quantity, std_weight_kg, is_weight_convertible, is_mislabeled_barrel_flag, unit_price_orig, unit_price_usd", "DOUBLE / VARCHAR / BOOLEAN", "Lưu số lượng gốc, khối lượng chuẩn kg (chỉ quy đổi kg/tấn/lbs), cờ bảo vệ nhãn barrel và cặp đơn giá đối chiếu."],
            ["Trị giá USD (2 cột)", "reported_usd_value, implied_orig_usd_value", "DOUBLE (NOT NULL cho reported_usd_value)", "Thước đo cộng gộp cốt lõi cho đối soát gốc và kiểm tra giá trị quy đổi theo đơn giá nguyên tệ."],
            ["Cờ chất lượng (5 cột)", "dq_price_mismatch_flag, dq_severe_price_anomaly_flag, dq_invalid_contract_date_flag, dq_mst_padded_flag, is_analytical_valid", "BOOLEAN NOT NULL", "Tách bạch minh bạch giữa phạm vi Reported và phạm vi Clean Analytical mà không xóa bản ghi nguồn."],
        ],
        col_widths_cm=[2.5, 5.7, 3.8, 4.6],
        col_aligns=["L", "L", "L", "L"],
    )

    add_text(
        doc,
        "Bên cạnh các bảng phân tích nghiệp vụ ở schema mart, hệ thống duy trì ba bảng quản trị siêu dữ liệu và nhật ký kiểm toán thuộc schema meta nhằm đảm bảo khả năng quan sát (Observability) trong suốt quá trình vận hành đường ống dữ liệu. Cấu trúc chi tiết ba bảng quản trị được trình bày tại Bảng 11.",
    )

    add_styled_table(
        doc,
        "Cấu trúc ba bảng quản trị siêu dữ liệu và kiểm toán trong schema meta",
        ["Tên bảng quản trị", "Khóa chính", "Các trường theo dõi chính", "Mục đích quản trị vận hành"],
        [
            ["meta.file_manifest", "report_month", "file_name, file_sha256, row_count, reported_usd_sum, status, first_loaded_at, last_loaded_at, load_count.", "Theo dõi dấu vết tệp từng tháng, kiểm chứng mã băm tệp nguồn và ghi nhận số lần nạp lại lũy đẳng."],
            ["meta.pipeline_runs", "run_id (UUID)", "started_at, finished_at, duration_sec, mode, target_months, status, rows_loaded, error_message.", "Lưu lịch sử mọi lần chạy ETL (thành công hoặc lỗi), thời lượng thực thi và thông báo lỗi nếu Rollback."],
            ["meta.reconciliation_log", "run_id + report_month", "raw_rows, staging_rows, fact_rows, mart_rows, raw_usd, staging_usd, fact_usd, mart_usd, row_diff, usd_diff, reconcile_status.", "Lưu bằng chứng đối soát định lượng số dòng và tổng kim ngạch USD xuyên suốt ba tầng sau từng lần nạp."],
        ],
        col_widths_cm=[4.6, 3.1, 4.6, 4.3],
        col_aligns=["L", "L", "L", "L"],
    )

    # 2.3
    add_h2(doc, "Xây dựng quy trình ETL")

    add_h3(doc, "Lựa chọn công cụ và môi trường triển khai")
    add_text(
        doc,
        "Bám sát nguyên tắc lựa chọn công cụ phù hợp quy mô bài toán của Reis và Housley [5], hệ thống sử dụng ngăn xếp công cụ mã nguồn mở cục bộ gọn nhẹ nhưng đáp ứng đầy đủ các chuẩn mực kỹ thuật dữ liệu hiện đại. Ngôn ngữ Python 3.13 đóng vai trò lớp điều phối luồng xử lý qua giao diện dòng lệnh (src/cli.py), đọc tham số tập trung từ tệp cấu hình (config/pipeline_config.yaml), tách dữ liệu theo tháng và chạy thực nghiệm đo hiệu năng. Toàn bộ môi trường ảo và phiên bản thư viện được quản lý đồng nhất bằng công cụ uv thông qua tệp khai báo dự án pyproject.toml, tệp khóa phiên bản Python (.python-version) và tệp khóa phụ thuộc uv.lock, cho phép tái lập chính xác cùng một môi trường chạy trên mọi máy tính chỉ với một lệnh uv sync.",
    )
    add_text(
        doc,
        "Thư viện PyArrow chuyển đổi tệp Excel nguồn (19,49 MB) sang bảy tệp Parquet nén hướng cột (tổng dung lượng khoảng 8,3 MB, tiết kiệm hơn 57% dung lượng lưu trữ), giúp rút ngắn đáng kể thời gian đọc và bảo toàn nguyên vẹn kiểu dữ liệu chuỗi cho mã số thuế, số tờ khai và mã HS. Ở tầng kho dữ liệu, DuckDB 2.0.1 đóng vai trò hệ quản trị OLAP hướng cột chạy trực tiếp trong tiến trình [9], hỗ trợ đầy đủ SQL phân tích, hàm băm mật mã SHA-256, biểu thức chính quy, giao dịch nguyên tử ACID và xuất trực tiếp bảng tầng Mart ra tệp Parquet. So với việc cài đặt hệ quản trị máy chủ quan hệ truyền thống như PostgreSQL, DuckDB không yêu cầu vận hành dịch vụ nền hay cấu hình kết nối mạng, đặc biệt tối ưu cho bài toán đọc quét cột trên quy mô hàng trăm nghìn đến hàng chục triệu dòng và dễ dàng chuyển đổi các tệp SQL sang PostgreSQL khi doanh nghiệp mở rộng lên nhiều người dùng truy vấn đồng thời.",
    )
    add_text(
        doc,
        "Khung kiểm thử Pytest 9.2.0 tự động hóa toàn bộ 11 kịch bản kiểm tra chất lượng, đối soát, lũy đẳng và tiêm lỗi chủ đích. Ở tầng trình bày, Power BI Desktop kết nối trực tiếp vào chín tệp Parquet xuất sẵn tại thư mục data/mart_exports, loại bỏ sự phụ thuộc vào trình điều khiển ODBC bên thứ ba. Toàn bộ mã nguồn và tài liệu dự án được tổ chức theo cấu trúc thư mục tách biệt gồm config, data (raw_source, raw_monthly, sample, mart_exports), sql, src, scripts, tests, warehouse, bi, reports và docs. Tệp .gitignore chặn triệt để tệp Excel nguồn, tệp Parquet tháng thật và kho DuckDB cục bộ khỏi Git; đồng thời kho mã nguồn kèm sẵn tập mẫu 525 dòng ẩn danh tại data/sample/export_sample_anon.parquet để người kiểm tra chạy tái lập độc lập bằng lệnh uv run kltn-etl run-sample và uv run pytest.",
    )

    add_h3(doc, "Thiết kế quy trình nạp dữ liệu theo tháng")
    add_text(
        doc,
        "Nhằm mô phỏng sát quy trình vận hành thực tế khi dữ liệu hải quan được bàn giao định kỳ vào cuối mỗi tháng, kịch bản src/split_monthly.py thực hiện khâu tiền phân vùng từ tệp Excel gốc. Thay vì dùng trình đọc bảng tính mặc định vốn dễ tự ép mã số thuế thành số thực hoặc làm lệch định dạng ngày, kịch bản đọc trực tiếp luồng XML bên trong gói tệp .xlsx để bảo toàn chính xác giá trị chuỗi gốc, chuẩn hóa ngày tờ khai và ngày hợp đồng sang định dạng ISO, gán cố định số thứ tự dòng trong từng tháng (source_month_row_num) và ghi ra bảy tệp Parquet tháng từ export_2026_02.parquet đến export_2026_08.parquet.",
    )
    add_text(
        doc,
        "Song song với việc tách bảy tệp tháng, src/split_monthly.py tạo ra ba sản phẩm hỗ trợ quan trọng: tệp monthly_manifest.json ghi nhận tên tệp, số dòng, tổng trị giá USD và mã băm SHA-256 của từng phân vùng; báo cáo khảo sát định lượng reports/raw_data_profile.md (và .json) làm bằng chứng đầu vào cho thiết kế Staging; cuối cùng là tập dữ liệu mẫu 525 dòng ẩn danh (lấy mẫu phân tầng 75 dòng mỗi tháng với hạt giống ngẫu nhiên cố định seed = 42, thay toàn bộ thông tin doanh nghiệp Việt Nam bằng nhãn giả định) phục vụ kiểm chứng tái lập trên máy sạch.",
    )
    add_text(
        doc,
        "Toàn bộ thao tác vận hành kho dữ liệu được đóng gói thành giao diện dòng lệnh một bước trong src/cli.py (khai báo sẵn lệnh rút gọn kltn-etl trong pyproject.toml). Năm lệnh điều phối chính cùng mục đích và đầu ra tương ứng được trình bày tại Bảng 12.",
    )

    add_styled_table(
        doc,
        "Danh mục năm lệnh điều phối quy trình ETL qua giao diện dòng lệnh CLI",
        ["Lệnh CLI (uv run kltn-etl ...)", "Chức năng thực thi chính", "Đầu ra tạo lập / Cập nhật"],
        [
            ["run-all [--months ...]", "Nạp tuần tự đủ 07 phân vùng tháng (hoặc danh sách tháng chỉ định), chạy kiểm tra DQ, đối soát ba tầng, xuất tệp BI và sinh báo cáo KPI.", "warehouse/kltn_export.duckdb, data/mart_exports/ (09 Parquet + 03 CSV) và reports/kpi_summary.{md,json}."],
            ["run-month --month YYYY-MM", "Chạy nạp lại riêng một phân vùng tháng theo cơ chế Delete–Insert lũy đẳng, cập nhật Dimension/Summary và làm mới tệp xuất BI.", "Cập nhật phân vùng tháng tương ứng, tăng load_count trong meta.file_manifest mà không sinh trùng dòng."],
            ["run-sample", "Chạy trọn vẹn quy trình ETL ba tầng trên tập mẫu 525 dòng ẩn danh mà không cần tệp Excel gốc, in kết quả 7 quy tắc DQ.", "warehouse/kltn_sample.duckdb phục vụ kiểm chứng tái lập trên máy sạch."],
            ["export-bi", "Xuất lại toàn bộ 09 tệp Parquet, 03 tệp CSV tầng Mart và tính lại báo cáo tổng hợp 5 KPI từ kho dữ liệu hiện có.", "Làm mới data/mart_exports/ và reports/kpi_summary.{md,json}."],
            ["status", "Truy vấn trực tiếp meta.file_manifest và 10 bản ghi gần nhất trong meta.pipeline_runs để giám sát trạng thái vận hành.", "Hiển thị bảng trạng thái 7 phân vùng tháng, SHA-256, load_count và lịch sử chạy trên màn hình dòng lệnh."],
        ],
        col_widths_cm=[3.7, 6.0, 6.9],
        col_aligns=["L", "L", "L"],
    )

    add_h3(doc, "Chuẩn hóa và xử lý dữ liệu tại tầng Staging")
    add_text(
        doc,
        "Toàn bộ quy tắc làm sạch, chuẩn hóa danh mục, hợp nhất thực thể, ẩn danh hóa và gắn cờ chất lượng được tách bạch bằng mã SQL thuần trong tệp sql/02_staging_transform.sql, tổ chức theo cấu trúc các biểu thức bảng chung (CTE) nối tiếp nhau từ base → normalized → enriched. Cách cấu trúc phân đoạn này giúp dễ đọc, dễ bảo trì và có thể kiểm tra kết quả từng bước biến đổi độc lập. Sáu nhóm quy tắc xử lý chính cùng kết quả thực tế đo được trên toàn bộ 101.977 dòng được tổng hợp tại Bảng 13.",
    )

    add_styled_table(
        doc,
        "Các nhóm quy tắc chuẩn hóa và gắn cờ chất lượng tại tầng Staging",
        ["Nhóm xử lý", "Trường áp dụng", "Quy tắc biến đổi trong SQL", "Kết quả trên 101.977 dòng"],
        [
            ["1. Khóa dòng và thời gian", "Kỳ tháng, số dòng, Ngày, Ngày HĐ", "Tạo export_line_sk bằng SHA-256(tháng + dòng); ép ngày sang DATE và date_sk; đổi ngày hợp đồng ngoài 2020–2026 về NULL.", "101.977 khóa duy nhất; xử lý sạch 12.163 ngày giả 1900–1901 và 20 ngày sau 2026."],
            ["2. Chuẩn hóa và ẩn danh Exporter", "MST và Tên Cty xuất khẩu", "Bổ sung số 0 đầu cho MST 9 số (thành 10) và 12 số (thành 13); băm SHA-256 có muối làm khóa; không đưa PII sang Mart.", "Khôi phục số 0 đầu cho 58.048 dòng; hợp nhất 3 MST trùng tên thành 1.254 mã EXP."],
            ["3. Hợp nhất tên nhà nhập khẩu", "Tên Cty nhập khẩu", "Chuẩn hóa chữ hoa, bỏ dấu câu, thống nhất hậu tố pháp lý bằng 9 bước Regex; đối chiếu bảng customer_mapping.csv; gắn cờ khách lẻ.", "Giảm 5.734 tên thô xuống 5.323 thực thể (gộp 351 nhóm trùng); tách đúng 17 nhãn khách lẻ."],
            ["4. Chuẩn hóa thị trường và mã HS", "Tên nước nhập khẩu, HS code", "Ánh xạ 169 giá trị tên nước qua bảng ref_market_region để gán phạm vi và khu vực; cắt HS4/HS6 và nối bảng ref_hs20.", "Ánh xạ đủ 100% (0 nước bị sót); tách rõ 167 thị trường quốc tế, Viet Nam và UNKNOWN."],
            ["5. Đơn vị tính và chuỗi '0'", "Đơn vị tính, Số lượng, Tiền tệ, Thanh toán", "Chỉ quy đổi kg, tấn, lbs sang std_weight_kg; gắn cờ bảo vệ nhãn 'barrel'; chuyển chuỗi '0' và rỗng về UNKNOWN/NULL.", "Quy đổi chuẩn 19.966 dòng (58,24% kim ngạch); không quy đổi nhầm 7.912 dòng barrel."],
            ["6. Gắn cờ đơn giá kép", "Nguyên tệ, Đơn giá gốc, Đơn giá USD, Trị giá", "Giữ nguyên trị giá gốc; gắn cờ lệch nhẹ (>1% khi tiền tệ là USD) và cờ bất thường nặng (>10x, <0,1x, >100 USD/kg hoặc >5 triệu USD/dòng).", "Ghi nhận 10.175 dòng lệch nhẹ và khoanh vùng chính xác 623 dòng lỗi nặng (92,15 triệu USD)."],
        ],
        col_widths_cm=[2.8, 2.8, 6.2, 4.8],
        col_aligns=["L", "L", "L", "L"],
    )

    add_text(
        doc,
        "Trong sáu nhóm biến đổi tại Bảng 13, có ba cơ chế kỹ thuật được thiết kế đặc biệt cẩn trọng để tránh sai sót âm thầm trên dữ liệu hải quan thực tế. Thứ nhất, ở nhóm hợp nhất thực thể khách hàng (Entity Resolution), biểu thức SQL áp dụng chuỗi chín bước REGEXP_REPLACE lồng nhau để chuyển chữ in hoa, thay thế mọi ký tự không phải chữ–số bằng khoảng trắng, đồng nhất các hậu tố pháp lý phổ biến (COMPANY LIMITED thành CO LTD, PRIVATE LIMITED thành PTE LTD, CORPORATION thành CORP, INCORPORATED thành INC, LIMITED thành LTD, L L C và CO LLC thành LLC) và nén khoảng trắng thừa để tạo khóa chuẩn tự động norm_key_auto. Khóa này sau đó được nối trái (LEFT JOIN) với bảng meta.ref_customer_mapping (nạp từ config/customer_mapping.csv) để xử lý những trường hợp biến thể đặc thù cần kiểm duyệt thủ công. Song song đó, quy tắc phân loại customer_type chỉ gắn nhãn PASSENGER cho các mẫu chứa '(HANH KHACH|HÀNH KHÁCH|PASSENGER)' và RETAIL_AIRPORT cho '(KHACH LE|KHÁCH LẺ|KHACH DI QUOC TE)', bảo đảm không lọc nhầm các tập đoàn B2B thật có chữ 'RETAIL' trong tên.",
    )
    add_text(
        doc,
        "Thứ hai, ở nhóm ẩn danh doanh nghiệp xuất khẩu, câu lệnh CASE kiểm tra độ dài chuỗi MST gốc: nếu dài 9 ký tự sẽ đệm số 0 về 10 ký tự (MST trụ sở chính), nếu dài 12 ký tự sẽ đệm số 0 về 13 ký tự (MST chi nhánh) và bật cờ dq_mst_padded_flag = TRUE. Sau đó, MST chuẩn hóa được ghép với tham số muối bảo mật ($anon_salt, đọc từ biến môi trường KLTN_ANON_SALT hoặc giá trị phát triển cục bộ trong cấu hình) rồi băm bằng hàm sha256($anon_salt || '|' || mst_std) để tạo khóa duy nhất exporter_tax_id_hash. Nhờ vậy, ba doanh nghiệp có cùng MST nhưng viết khác nhau ở tên tiếng Việt tự động gom về một khóa duy nhất mà không làm lộ danh tính thật sang tầng Mart.",
    )
    add_text(
        doc,
        "Thứ ba, ở nhóm gắn cờ chất lượng đơn giá, hệ thống tách rõ hai ngưỡng định lượng khai báo trong config/pipeline_config.yaml. Cờ cảnh báo mềm dq_price_mismatch_flag được bật khi đơn vị nguyên tệ là USD và chênh lệch tuyệt đối giữa đơn giá nguyên tệ với đơn giá USD vượt ngưỡng lớn nhất giữa 0,01 USD và 1% đơn giá. Cờ bất thường nghiêm trọng dq_severe_price_anomaly_flag được bật khi thỏa mãn ít nhất một trong ba điều kiện: tỷ số giữa đơn giá USD và đơn giá nguyên tệ (với dòng khai USD) lớn hơn 10 lần hoặc nhỏ hơn 0,1 lần; đơn giá quy đổi vượt quá 100 USD/kg đối với dòng tính theo kg; hoặc trị giá một dòng hàng đơn lẻ vượt quá 5 triệu USD. Cuối cùng, cờ phân tích sạch được xác định trực tiếp bằng phép phủ định is_analytical_valid = NOT dq_severe_price_anomaly_flag.",
    )

    add_h3(doc, "Nạp dữ liệu vào các bảng Dimension, Fact và Data Mart")
    add_text(
        doc,
        "Khi vận hành nạp tăng dần theo từng kỳ tháng vào mô hình Star Schema, một rủi ro kỹ thuật dễ gặp phải là làm xáo trộn các khóa thay thế (Surrogate Key) đã cấp ở những tháng trước. Nếu xóa trắng và sinh lại toàn bộ bảng chiều sau mỗi lần nạp tháng mới, thứ tự khóa nguyên có thể thay đổi và làm lệch toàn bộ liên kết khóa ngoại trên các tháng cũ của bảng Fact. Để bảo đảm tính bất biến của khóa thay thế, tệp sql/03_mart_dimensions.sql cài đặt thuật toán cập nhật chiều tăng dần (Incremental Dimension Upsert) theo ba bước chặt chẽ.",
    )
    add_text(
        doc,
        "Bước một bảo đảm các bản ghi mặc định UNKNOWN mang mã -1 luôn tồn tại trong bốn bảng dim_customer, dim_exporter, dim_market và dim_product thông qua lệnh INSERT OR IGNORE. Bước hai xác định khóa nguyên lớn nhất hiện có của mỗi bảng chiều (COALESCE(MAX(CASE WHEN sk > 0 THEN sk ELSE 0 END), 0)), chỉ lọc ra những thực thể chưa từng xuất hiện trong bảng chiều và cấp khóa mới nối tiếp bằng công thức max_sk + ROW_NUMBER() OVER (ORDER BY business_key). Riêng với dim_customer, khi một khóa chuẩn customer_norm_key xuất hiện dưới nhiều cách viết trong cùng tháng, hệ thống dùng hàm cửa sổ ROW_NUMBER() sắp xếp theo tổng trị giá USD giảm dần để chọn tên hiển thị đại diện phổ biến nhất; với dim_exporter, mã giả danh được định dạng tự động theo mẫu 'EXP_' || LPAD(CAST(sk AS VARCHAR), 4, '0'). Bước ba thực hiện câu lệnh UPDATE để làm mới cột đếm số biến thể tên gốc (raw_variant_count và raw_name_variant_count) trên toàn bộ các tháng đang lưu tại Staging.",
    )
    add_text(
        doc,
        "Sau khi cả năm bảng chiều đã cập nhật hoàn chỉnh, tệp sql/04_mart_fact_and_views.sql tiến hành xóa đúng phân vùng WHERE report_month = $report_month trong mart.fact_export_line và chèn lại dữ liệu tháng hiện hành bằng phép nối trái (LEFT JOIN) từ staging.stg_export_lines tới bốn bảng chiều đối tượng, bọc hàm COALESCE(..., -1) cho từng khóa ngoại. Tiếp đó, bảng tổng hợp mart_market_monthly được xóa và nạp lại cô lập theo phân vùng report_month, còn bảng tổng hợp xuyên tháng mart_customer_summary cùng khung nhìn vw_case_study_usa_juice được làm mới đồng bộ để phản ánh đúng số liệu tích lũy mới nhất.",
    )

    add_h3(doc, "Xây dựng cơ chế nạp tăng dần, quản lý Manifest và chạy lại lũy đẳng")
    add_text(
        doc,
        "Luồng nạp mỗi kỳ tháng trong src/etl_pipeline.py được bảo vệ qua ba lớp kiểm soát liên tiếp như minh họa tại Hình 3. Lớp bảo vệ đầu tiên là kiểm tra cấu trúc cột bắt buộc (Pre-ingestion Fail-Fast Schema Validation): trước khi mở giao dịch với cơ sở dữ liệu, hệ thống đọc phần tiêu đề lược đồ của tệp Parquet và đối chiếu với danh sách 33 cột nguồn chuẩn cùng cột siêu dữ liệu kỳ tháng; nếu thiếu bất kỳ cột nào, ngoại lệ SchemaValidationError lập tức được phát sinh để dừng quy trình mà không tác động tới dữ liệu hiện có trong kho.",
    )
    add_text(
        doc,
        "Lớp bảo vệ thứ hai là giao dịch nguyên tử (Atomic Transaction): toàn bộ chuỗi thao tác nạp Raw (Delete–Insert theo tháng), biến đổi Staging, cập nhật tăng dần năm bảng Dimension, nạp Fact, làm mới bảng Mart, thực thi bảy quy tắc kiểm tra chất lượng và chạy đối soát ba tầng đều nằm trọn trong một khối BEGIN TRANSACTION. Lớp bảo vệ thứ ba là cổng kiểm soát chất lượng và quản lý dấu vết tệp: giao dịch chỉ được xác nhận hoàn tất (COMMIT) và cập nhật bảng meta.file_manifest (lưu mã băm SHA-256 của tệp Parquet, số dòng, tổng trị giá USD, cập nhật thời điểm last_loaded_at và tăng bộ đếm load_count lên 1 nếu tháng đó đã từng nạp trước đây) khi 100% quy tắc chất lượng và đối soát đạt trạng thái PASS. Ngược lại, nếu bất kỳ quy tắc nghiêm ngặt nào không đạt, hệ thống lập tức thực thi ROLLBACK để hủy bỏ hoàn toàn thay đổi của phân vùng đang chạy, giữ nguyên vẹn trạng thái sạch của các tháng cũ và ghi nhận thông tin lỗi vào bảng meta.pipeline_runs.",
    )

    add_figure(
        doc,
        FIG_DIR / "fig3_etl_idempotency_flow.png",
        "Quy trình nạp phân vùng theo tháng, kiểm soát Manifest và cơ chế tái chạy lũy đẳng (Delete–Insert) kèm đối soát",
        width_cm=15.8,
    )

    # 2.4
    add_h2(doc, "Kiểm tra chất lượng và đối soát dữ liệu")

    add_h3(doc, "Bộ quy tắc kiểm thử chất lượng dữ liệu tự động (DQ-01 đến DQ-04)")
    add_text(
        doc,
        "Thay vì rà soát dữ liệu một cách cảm tính sau khi xây biểu đồ, hệ thống nhúng trực tiếp bộ quy tắc kiểm tra chất lượng tự động (DQ-01 đến DQ-04) vào cả hàm run_dq_checks trong đường ống ETL lẫn bộ kiểm thử hồi quy Pytest. Mỗi quy tắc gắn với một chiều chất lượng cụ thể trong khung DAMA-DMBOK [3], quy định rõ logic kiểm tra SQL và ngưỡng chấp nhận vi phạm bằng 0. Đặc tả đầy đủ các quy tắc cùng kết quả kiểm chứng thực tế trên cả kho đầy đủ 101.977 dòng và tập mẫu 525 dòng được trình bày tại Bảng 14.",
    )

    add_styled_table(
        doc,
        "Đặc tả bộ quy tắc kiểm thử chất lượng dữ liệu tự động (DQ-01 đến DQ-04)",
        ["Mã quy tắc", "Chiều DAMA-DMBOK", "Điều kiện kiểm tra tự động trong SQL / Pytest", "Kết quả đo (Full / Mẫu)"],
        [
            ["DQ-01a", "Tính đầy đủ (Completeness)", "Không có giá trị NULL tại 6 trường trọng yếu: export_line_sk, date_sk, declaration_no, report_month, reported_usd_value và raw_quantity.", "PASS (0 / 0 vi phạm)"],
            ["DQ-01b", "Tính hợp lệ (Validity)", "100% mã HS tại bảng dim_product (trừ bản ghi -1) khớp biểu thức chính quy ^20[0-9]{6}$ (đúng 8 chữ số thuộc Chương 20).", "PASS (0 / 0 vi phạm)"],
            ["DQ-02a", "Tính duy nhất (Uniqueness)", "Số lượng khóa chính duy nhất COUNT(DISTINCT export_line_sk) bằng đúng tổng số dòng COUNT(*) của bảng fact_export_line.", "PASS (0 / 0 vi phạm)"],
            ["DQ-02b", "Toàn vẹn tham chiếu", "Kiểm tra nối trái từ fact_export_line tới đủ 5 bảng Dimension (dim_date, dim_customer, dim_exporter, dim_market, dim_product): 0 khóa ngoại mồ côi.", "PASS (0 / 0 vi phạm)"],
            ["DQ-03a", "Tính hợp lệ nghiệp vụ", "Mọi dòng hàng trong fact_export_line có reported_usd_value > 0 và raw_quantity > 0.", "PASS (0 / 0 vi phạm)"],
            ["DQ-03b", "Hợp lý thời gian", "Không còn ngày hợp đồng giả năm 1900–1901 hoặc ngày ngoài phạm vi [2020-01-01, 2026-12-31] tại trường contract_date của bảng Fact.", "PASS (0 / 0 vi phạm)"],
            ["DQ-03c", "An toàn đơn vị tính", "0 bản ghi mang nhãn raw_uom = 'Thể tích (barrel)' bị quy đổi sang std_weight_kg hoặc gắn is_weight_convertible = TRUE.", "PASS (0 / 0 vi phạm)"],
            ["DQ-04", "Tuân thủ bảo mật PII", "Mọi bản ghi hợp lệ trong dim_exporter mang mã định dạng ^EXP_[0-9]{4,}$ và mã băm SHA-256 dài 64 ký tự; không lưu tên/MST thật.", "PASS (0 / 0 vi phạm)"],
        ],
        col_widths_cm=[1.9, 3.1, 7.9, 3.7],
        col_aligns=["C", "L", "L", "C"],
    )

    add_text(
        doc,
        "Ngoài tám kiểm tra cốt lõi tại Bảng 14, bài kiểm thử toàn kho (test_full_warehouse_dq_and_reconciliation) còn kiểm tra bổ sung hai ràng buộc thực tiễn rất quan trọng: đảm bảo 0 quốc gia rơi vào nhóm chưa ánh xạ khu vực ('Other / Unmapped') trong dim_market và đảm bảo 0 doanh nghiệp B2B có chữ 'RETAIL' trong tên bị phân loại nhầm thành khách lẻ phi định danh.",
    )

    add_h3(doc, "Kiểm tra toàn vẹn liên kết khóa ngoại và tính lũy đẳng")
    add_text(
        doc,
        "Tính toàn vẹn liên kết khóa ngoại giữa bảng Fact với năm bảng Dimension cùng khả năng chạy lại lũy đẳng (ETL-01) được kiểm chứng chặt chẽ ở hai cấp độ. Ở cấp độ kiểm thử tự động trong tests/test_dq_and_reconciliation.py, kịch bản test_sample_etl_01_idempotency thực hiện nạp toàn bộ tập mẫu 525 dòng lần thứ nhất, ghi lại trạng thái gồm số dòng Fact, tổng kim ngạch USD và số lượng bản ghi của bốn bảng chiều đối tượng, sau đó chạy nạp lại lần thứ hai trên cùng cơ sở dữ liệu đó. Kết quả xác nhận mọi chỉ số trước và sau lần chạy lại khớp nhau tuyệt đối (sai số USD dưới 10^-6), không phát sinh bất kỳ bản ghi trùng lặp nào và giá trị load_count tối thiểu trong meta.file_manifest tăng lên từ 2 trở lên.",
    )
    add_text(
        doc,
        "Ở cấp độ vận hành thực tế trên đầy đủ bảy tháng dữ liệu nguồn, sau khi hoàn tất lệnh nạp toàn bộ từ 2026-02 đến 2026-08 (tổng thời gian 8,74 giây cho 101.977 dòng), hệ thống được chạy nạp lại riêng tháng 2026-05 bằng lệnh run-month --month 2026-05 (hoàn tất trong 3,49 giây). Tra cứu nhật ký từ lệnh status trên bảng meta.file_manifest xác nhận phân vùng 2026-05 giữ nguyên chính xác 15.142 dòng hàng và tổng trị giá khai báo 275.084.653,89 USD, tăng load_count lên 2 trong khi sáu phân vùng còn lại giữ nguyên load_count = 1 và hoàn toàn không bị tác động.",
    )

    add_h3(doc, "Đối soát định lượng 3 tầng và kiểm thử lỗi chủ đích (Fault Injection)")
    add_text(
        doc,
        "Sau mỗi kỳ nạp tháng, hàm đối soát nguồn–đích tự động (_reconcile_month) thực hiện so sánh đồng thời số dòng và tổng trị giá USD khai báo xuyên suốt bốn điểm kiểm soát: raw.export_declarations, staging.stg_export_lines, mart.fact_export_line và bảng tổng hợp mart.mart_market_monthly (cùng tổng kiểm tra trên mart.mart_customer_summary trong bộ kiểm thử REC-01). Kết quả đối soát trích xuất trực tiếp từ bảng meta.reconciliation_log trên toàn bộ bảy tháng được tổng hợp tại Bảng 15.",
    )

    add_styled_table(
        doc,
        "Kết quả đối soát số dòng và tổng trị giá USD qua 3 tầng trên cả 07 tháng (02–08/2026)",
        ["Kỳ tháng", "Số dòng (Raw = Staging = Mart)", "Tổng USD Raw", "Tổng USD Mart", "Chênh dòng / USD", "Kết quả"],
        [
            ["2026-02", "11.026", "148.818.791,02", "148.818.791,02", "0 / 0,0000", "PASS"],
            ["2026-03", "14.692", "172.454.570,87", "172.454.570,87", "0 / 0,0000", "PASS"],
            ["2026-04", "14.769", "185.344.470,65", "185.344.470,65", "0 / 0,0000", "PASS"],
            ["2026-05", "15.142", "275.084.653,89", "275.084.653,89", "0 / 0,0000", "PASS"],
            ["2026-06", "14.791", "183.728.765,48", "183.728.765,48", "0 / 0,0000", "PASS"],
            ["2026-07", "15.765", "200.303.200,95", "200.303.200,95", "0 / 0,0000", "PASS"],
            ["2026-08", "15.792", "202.854.078,33", "202.854.078,33", "0 / 0,0000", "PASS"],
            ["Tổng cộng", "101.977", "1.368.588.531,19", "1.368.588.531,19", "0 / 0,0000", "7/7 PASS"],
        ],
        col_widths_cm=[2.3, 2.5, 3.8, 3.8, 2.4, 1.9],
        col_aligns=["C", "R", "R", "R", "C", "C"],
    )

    add_text(
        doc,
        "Bảng 15 khẳng định toàn bộ 101.977 dòng hàng và 1.368.588.531,19 USD kim ngạch khai báo được bảo toàn tuyệt đối qua cả ba tầng lưu trữ với chênh lệch dòng bằng 0 và chênh lệch giá trị bằng 0,0000 USD trên 7/7 tháng. Tuy nhiên, việc các kiểm tra đạt trạng thái PASS trên dữ liệu thật mới chỉ chứng minh dữ liệu hợp lệ, chưa đủ để chứng minh bản thân mã kiểm thử có đủ độ nhạy khi hệ thống gặp lỗi thực tế. Do đó, đề tài thiết kế thêm sáu kịch bản kiểm thử lỗi chủ đích có gắn nhãn (Fault Injection) trong tệp tests/test_fault_injection.py nhằm chủ động tạo ra các lỗi điển hình trong kỹ thuật dữ liệu và kiểm chứng phản ứng phòng vệ của hệ thống. Kết quả thực nghiệm sáu kịch bản được trình bày tại Bảng 16.",
    )

    add_styled_table(
        doc,
        "Kết quả thực nghiệm 06 kịch bản kiểm thử lỗi chủ đích (Fault Injection – Pytest)",
        ["Mã Test", "Tình huống lỗi giả lập", "Phản ứng kỳ vọng của hệ thống", "Kết quả kiểm chứng"],
        [
            ["FT-01", "Xóa cột bắt buộc 'HS code' ở tệp tháng 3 khi tháng 2 đã nạp xong.", "Dừng ngay trước khi mở giao dịch (Fail-Fast) và giữ nguyên dữ liệu tháng 2.", "PASS: dừng tại bước kiểm tra cấu trúc; giữ nguyên 75/75 dòng mẫu tháng 2."],
            ["FT-02", "Chèn 5 bản ghi mang mã HS ngoài Chương 20 ('08013200').", "Chế độ nghiêm ngặt từ chối nạp và Rollback; quy tắc DQ-01b bắt đủ 5/5 lỗi.", "PASS: chặn nạp thành công và phát hiện đủ 5/5 bản ghi vi phạm."],
            ["FT-03", "Chèn 5 bản ghi có trị giá USD âm, bằng 0 hoặc NULL.", "Từ chối nạp và Rollback; quy tắc DQ-03a phát hiện đủ 5/5 bản ghi lỗi.", "PASS: chặn nạp thành công và phát hiện đủ 5/5 vi phạm."],
            ["FT-04", "Nạp lặp lại cùng một tệp tháng 5 hai lần liên tiếp.", "Cơ chế Delete–Insert không sinh bản ghi trùng; tăng load_count lên 2.", "PASS: 0 bản ghi trùng; tổng USD không đổi; load_count = 2."],
            ["FT-05", "Cố ý chèn lỗi nhân dòng vào bảng mart_market_monthly.", "Hàm đối soát REC-01 phát hiện lệch số dòng và tổng USD, trả về FAIL.", "PASS: phát hiện ngay sai lệch doanh thu nhân bản và báo FAIL."],
            ["FT-06", "Chèn MST giả định 9 số bị mất số 0 đầu ('999000123') và 3 cách viết khác nhau của 'STAR SNACKS'.", "Tự động khôi phục số 0 đầu MST và gom 3 biến thể về 1 mã khách hàng.", "PASS: hợp nhất đúng thành 1 exporter_sk và 1 customer_sk (3 biến thể)."],
        ],
        col_widths_cm=[1.7, 4.9, 5.1, 5.0],
        col_aligns=["C", "L", "L", "L"],
    )

    add_text(
        doc,
        "Sáu kịch bản tại Bảng 16 kiểm chứng trực tiếp những điểm yếu phổ biến nhất của một hệ thống kho dữ liệu. Kịch bản FT-01 chứng minh khả năng bảo vệ tính liên tục của kho dữ liệu khi tệp đầu vào tháng mới bị thay đổi cấu trúc đột ngột. Các kịch bản FT-02 và FT-03 chứng minh cơ chế chặn lỗi hai lớp (vừa từ chối nạp ở chế độ nghiêm ngặt kèm Rollback, vừa định lượng chính xác 5/5 số dòng vi phạm ở chế độ kiểm toán). Kịch bản FT-05 mô phỏng trực tiếp lỗi đột biến doanh thu do JOIN nhiều–nhiều (fan-out) — một trong những lỗi nguy hiểm nhất khi viết truy vấn tổng hợp — và xác nhận hàm đối soát bắt ngay trạng thái FAIL. Cuối cùng, FT-06 kiểm chứng đồng thời hai quy tắc chuẩn hóa đặc thù của dữ liệu hải quan là phục hồi số 0 đầu mã số thuế và hợp nhất ba biến thể tên của cùng một khách hàng.",
    )
    add_text(
        doc,
        "Khi thực thi lệnh uv run pytest trên môi trường đầy đủ, toàn bộ 11 bài kiểm thử (gồm 5 bài kiểm thử chuẩn và 6 kịch bản lỗi chủ đích) đều đạt trạng thái PASSED trong khoảng 5,7 đến 7,0 giây. Trong trường hợp giảng viên hoặc người đánh giá chạy kiểm thử trên máy sạch không có tệp Excel gốc, hệ thống tự động chạy thành công 10 bài kiểm thử trên tập mẫu ẩn danh và chủ động bỏ qua có thông báo rõ ràng (1 skipped) đối với bài kiểm thử kho đầy đủ, bảo đảm tính tái lập liền mạch.",
    )

    add_h3(doc, "Tổng hợp đánh giá mức độ tin cậy của dữ liệu sau quy trình ETL")
    add_text(
        doc,
        "Các kết quả kiểm thử và đối soát tại Chương 2 cho thấy Customer & Market Data Mart đáp ứng đầy đủ các tiêu chuẩn tin cậy đặt ra ở giai đoạn thiết kế. Hệ thống bảo toàn trọn vẹn 101.977 dòng hàng và 1.368,59 triệu USD kim ngạch khai báo qua cả ba tầng với sai lệch bằng 0 trên 7/7 tháng. Danh mục 169 giá trị quốc gia đích và 85 mã HS Chương 20 được chuẩn hóa 100%; 5.734 cách viết tên nhà nhập khẩu được gom gọn còn 5.323 thực thể, tách riêng 17 nhãn khách lẻ mà không lọc nhầm doanh nghiệp thương mại. Đồng thời, toàn bộ 1.254 doanh nghiệp xuất khẩu Việt Nam đã được ẩn danh an toàn và 623 dòng bất thường đơn giá (92,15 triệu USD) được khoanh vùng rõ bằng cờ is_analytical_valid.",
    )
    add_text(
        doc,
        "Tuy vậy, quá trình kiểm tra cũng ghi nhận hai giới hạn khách quan bắt nguồn từ bản chất dữ liệu khai báo cần lưu ý khi phân tích ở Chương 3. Thứ nhất, đơn vị khối lượng chuẩn kg chỉ quy đổi an toàn trên 19.966 dòng (phủ 58,24% tổng kim ngạch), còn các dòng khai theo hộp, túi, thùng hay nhãn barrel bị ánh xạ nhầm vẫn giữ nguyên đơn vị gốc nên không thể tính đơn giá bình quân theo kg cho toàn tập dữ liệu. Thứ hai, quy trình hợp nhất tên nhà nhập khẩu ưu tiên độ chính xác (Precision) để tránh gộp nhầm hai pháp nhân độc lập, do đó một số công ty con có tên hoàn toàn khác biệt với tập đoàn mẹ vẫn được giữ thành thực thể riêng trừ khi được bổ sung có kiểm duyệt vào bảng ánh xạ customer_mapping.csv.",
    )

    # 2.5 Kết chương 2
    add_h2(doc, "Kết chương")
    add_text(
        doc,
        "Chương 2 đã trình bày hoàn chỉnh quá trình khảo sát định lượng dữ liệu nguồn, xác định yêu cầu nghiệp vụ và hợp đồng chỉ tiêu, thiết kế kiến trúc lưu trữ ba tầng Raw – Staging – Mart, mô hình lược đồ hình sao cùng từ điển dữ liệu chi tiết và triển khai quy trình ETL phân vùng theo tháng bằng Python, Parquet và DuckDB. Kết quả đối soát 7/7 tháng không có sai lệch, kiểm chứng thành công tính lũy đẳng khi tái chạy phân vùng 2026-05 và vượt qua 11/11 bài kiểm thử tự động (trong đó phát hiện đủ 6/6 kịch bản lỗi chủ đích) xác nhận nền tảng Data Mart đã đạt độ tin cậy cao để bước sang đánh giá hiệu năng và khai thác phân tích kinh doanh tại Chương 3.",
    )

    # =========================================================================
    # CHƯƠNG 3. ĐÁNH GIÁ DATA MART VÀ ỨNG DỤNG PHÂN TÍCH THỊ TRƯỜNG, KHÁCH HÀNG
    # =========================================================================
    add_h1(doc, "ĐÁNH GIÁ DATA MART VÀ ỨNG DỤNG PHÂN TÍCH THỊ TRƯỜNG, KHÁCH HÀNG")

    # 3.1
    add_h2(doc, "Đánh giá kết quả xây dựng Data Mart")

    add_h3(doc, "Đánh giá mô hình dữ liệu, độ ổn định ETL và khả năng tái lập")
    add_text(
        doc,
        "Sau khi hoàn thiện toàn bộ bảy phân vùng tháng từ 2026-02 đến 2026-08, mô hình lược đồ hình sao tại tầng Mart đáp ứng đầy đủ các chiều truy vấn nghiệp vụ đặt ra. Việc tách độc lập năm bảng chiều giúp người phân tích dễ dàng lát cắt dữ liệu theo thời gian, 167 thị trường quốc tế, 85 mã HS Chương 20 và 5.305 khách hàng B2B định danh mà không phát sinh nhân bản số liệu khi nối bảng.",
    )
    add_text(
        doc,
        "Về độ ổn định và khả năng tái lập, toàn bộ quy trình từ tách tệp tháng, nạp dữ liệu, chạy kiểm thử chất lượng đến xuất tệp cho Power BI đều vận hành trọn gói bằng giao diện dòng lệnh trên môi trường cục bộ quản lý bởi uv. Kết quả thực nghiệm xác nhận hệ thống đạt tỷ lệ đối soát khớp 100% trên 7/7 tháng, vượt qua 11/11 bài kiểm thử Pytest (trong đó phát hiện đủ 6/6 kịch bản lỗi chủ đích) và có thể tái lập độc lập bằng tập mẫu 525 dòng ẩn danh mà không cần tệp hải quan gốc.",
    )

    add_h3(doc, "Đánh giá hiệu năng xử lý và khả năng mở rộng (Benchmark)")
    add_text(
        doc,
        "Để đánh giá tính khả thi của kiến trúc Python, Parquet và DuckDB khi mở rộng quy mô dữ liệu, đề tài thực hiện kịch bản đo khả năng mở rộng (BM-01) theo ba mốc tăng dần từ 1 tháng, 3 tháng đến đủ 7 tháng. Các chỉ tiêu gồm thời gian nạp, thông lượng xử lý, dung lượng tệp DuckDB và bộ nhớ đỉnh phía Python được tổng hợp tại Bảng 17.",
    )

    add_styled_table(
        doc,
        "Kết quả đo khả năng mở rộng quy trình ETL theo quy mô dữ liệu (BM-01)",
        ["Kịch bản", "Số dòng nạp", "Thời gian (giây)", "Thông lượng (dòng/giây)", "DuckDB (MB)", "RAM Python (MB)"],
        [
            ["1 tháng (T2)", "11.026", "0,95", "11.641", "15,76", "2,00"],
            ["3 tháng (T2–T4)", "40.487", "2,83", "14.307", "48,76", "2,03"],
            ["7 tháng (T2–T8)", "101.977", "8,52", "11.973", "95,26", "2,04"],
        ],
        col_widths_cm=[3.8, 2.3, 2.5, 3.2, 2.4, 2.4],
        col_aligns=["L", "R", "R", "R", "R", "R"],
    )

    add_text(
        doc,
        "Số liệu tại Bảng 17 cho thấy thời gian xử lý tăng gần như tuyến tính theo số dòng dữ liệu, hoàn tất đủ bảy tháng (101.977 dòng) trong 8,52 giây với thông lượng trung bình gần 12.000 dòng mỗi giây. Đáng chú ý, bộ nhớ đỉnh phía Python giữ ổn định quanh mức 2,04 MB dù quy mô dữ liệu tăng hơn chín lần, do toàn bộ phép biến đổi và tổng hợp đều được thực thi trực tiếp trong nhân hướng cột của DuckDB.",
    )
    add_text(
        doc,
        "Song song với đó, kịch bản BM-02 so sánh thời gian phản hồi trung vị (qua 10 lần lặp cho mỗi truy vấn) của năm chỉ tiêu quản trị trên ba lớp lưu trữ: bảng phẳng Raw, mô hình Star Schema và bảng tổng hợp tầng Mart. Kết quả đo đạc được trình bày tại Bảng 18.",
    )

    add_styled_table(
        doc,
        "So sánh độ trễ truy vấn 05 chỉ tiêu giữa Raw phẳng, Star Schema và Mart tổng hợp (BM-02)",
        ["Truy vấn KPI", "Raw phẳng (ms)", "Star Schema (ms)", "Mart tổng hợp (ms)", "Tăng tốc (Raw → Mart)"],
        [
            ["KPI-01 & 02: Kim ngạch và MoM% theo tháng", "8,73", "5,72", "3,05", "2,9 lần"],
            ["KPI-03a: Top 15 thị trường quốc tế", "15,79", "5,17", "2,67", "5,9 lần"],
            ["KPI-03b: Cơ cấu sản phẩm theo nhóm HS4", "12,19", "4,34", "2,33", "5,2 lần"],
            ["KPI-04: Chỉ số tập trung thị trường (HHI)", "15,55", "4,75", "2,41", "6,5 lần"],
            ["KPI-05: Top 15 khách hàng B2B định danh", "78,80", "26,87", "2,33", "33,8 lần"],
        ],
        col_widths_cm=[6.2, 2.5, 2.6, 2.7, 2.6],
        col_aligns=["L", "R", "R", "R", "R"],
    )

    add_text(
        doc,
        "Kết quả tại Bảng 18 khẳng định lợi ích rõ rệt của thiết kế đa chiều và bảng tổng hợp sẵn. Mọi truy vấn KPI trên tầng Mart đều phản hồi trong khoảng 2,3 đến 3,1 mili-giây, nhanh hơn từ 2,9 lần đến 33,8 lần so với truy vấn trực tiếp trên dữ liệu thô. Mức cải thiện lớn nhất ghi nhận ở KPI-05 (giảm từ 78,80 ms xuống 2,33 ms) do tránh được việc lặp lại các biểu thức chính quy chuẩn hóa tên khách hàng mỗi lần truy vấn.",
    )

    # 3.2
    add_h2(doc, "Phân tích thị trường và khách hàng xuất khẩu rau quả chế biến")

    add_h3(doc, "Diễn biến kim ngạch và tốc độ tăng trưởng theo tháng (KPI-01 và KPI-02)")
    add_text(
        doc,
        "Trong giai đoạn từ tháng 02 đến tháng 08/2026, tổng kim ngạch xuất khẩu khai báo gốc đạt 1.368.588.531,19 USD (1.368,59 triệu USD). Sau khi áp dụng cờ phân tích sạch (is_analytical_valid = TRUE) để loại trừ 623 bản ghi bất thường đơn giá nghiêm trọng, tổng kim ngạch phân tích sạch đạt 1.276.437.476,25 USD (1.276,44 triệu USD), chênh lệch 92,15 triệu USD (6,73%). Diễn biến từng tháng giữa hai phạm vi được đối chiếu tại Bảng 19.",
    )

    add_styled_table(
        doc,
        "Diễn biến kim ngạch và tăng trưởng tháng giai đoạn 02–08/2026 (Gốc và Sạch)",
        ["Kỳ tháng", "Kim ngạch gốc (triệu USD)", "Kim ngạch sạch (triệu USD)", "Lệch bất thường (triệu USD)", "MoM gốc (%)", "MoM sạch (%)"],
        [
            ["2026-02", "148,82", "114,70", "34,12", "—", "—"],
            ["2026-03", "172,45", "172,45", "0,00", "+15,88%", "+50,35%"],
            ["2026-04", "185,34", "185,03", "0,31", "+7,47%", "+7,29%"],
            ["2026-05", "275,08", "217,64", "57,44", "+48,42%", "+17,63%"],
            ["2026-06", "183,73", "183,65", "0,08", "-33,21%", "-15,62%"],
            ["2026-07", "200,30", "200,21", "0,09", "+9,02%", "+9,02%"],
            ["2026-08", "202,85", "202,75", "0,11", "+1,27%", "+1,27%"],
            ["Tổng cộng", "1.368,59", "1.276,44", "92,15", "—", "—"],
        ],
        col_widths_cm=[2.3, 3.0, 3.0, 3.1, 2.6, 2.6],
        col_aligns=["C", "R", "R", "R", "R", "R"],
    )

    add_text(
        doc,
        "Bảng 19 minh họa rõ giá trị của cơ chế gắn cờ chất lượng kép. Nếu chỉ nhìn dữ liệu gốc, kim ngạch tháng 5/2026 tăng vọt +48,42% rồi giảm sâu -33,21% vào tháng 6. Tuy nhiên, phần lớn biến động này bắt nguồn từ cụm lỗi đơn giá ngày 03/05 (57,44 triệu USD) và một dòng đơn lẻ tháng 2 (34,12 triệu USD). Khi chuyển sang phạm vi sạch, xu hướng tăng trưởng thực chất ổn định hơn nhiều: phục hồi mạnh sau kỳ nghỉ Tết (+50,35% vào tháng 3), đạt đỉnh nhẹ vào tháng 5 (217,64 triệu USD, +17,63%) và duy trì ổn định quanh mốc 200 triệu USD vào tháng 7 và tháng 8.",
    )

    add_h3(doc, "Cơ cấu thị trường và mức độ tập trung xuất khẩu (KPI-03 và KPI-04)")
    add_text(
        doc,
        "Loại trừ các dòng giao dịch nội địa (Viet Nam) và khuyết quốc gia (UNKNOWN), hoạt động xuất khẩu quốc tế ghi nhận 167 thị trường đang hoạt động với tổng kim ngạch sạch đạt 1.234,37 triệu USD. Chỉ số tập trung thị trường quốc tế HHI đạt 924,90 trên thang 10.000, nằm rõ dưới ngưỡng 1.500 theo phân loại tham chiếu [13]. Kết quả này cho thấy danh mục thị trường xuất khẩu rau quả chế biến của Việt Nam trong giai đoạn nghiên cứu có độ phân tán tương đối tốt và chưa bị phụ thuộc cực đoan vào một quốc gia duy nhất.",
    )
    add_text(
        doc,
        "Tuy vậy, kim ngạch vẫn tập trung đáng kể vào nhóm thị trường trọng điểm khi năm thị trường dẫn đầu chiếm 59,50% (CR5) và mười thị trường dẫn đầu chiếm 75,54% (CR10) tổng kim ngạch quốc tế. Danh sách mười thị trường nhập khẩu lớn nhất được tổng hợp tại Bảng 20.",
    )

    add_styled_table(
        doc,
        "Top 10 thị trường nhập khẩu quốc tế dẫn đầu giai đoạn 02–08/2026 (phạm vi sạch)",
        ["Hạng", "Thị trường", "Khu vực", "Kim ngạch sạch (triệu USD)", "Tỷ trọng (%)"],
        [
            ["1", "China", "East Asia", "221,95", "17,98%"],
            ["2", "United States of America", "North America", "212,38", "17,21%"],
            ["3", "Singapore", "Southeast Asia", "155,25", "12,58%"],
            ["4", "Japan", "East Asia", "72,44", "5,87%"],
            ["5", "South Korea", "East Asia", "72,39", "5,86%"],
            ["6", "Australia", "Oceania", "48,67", "3,94%"],
            ["7", "Hong Kong", "East Asia", "44,81", "3,63%"],
            ["8", "Taiwan", "East Asia", "43,06", "3,49%"],
            ["9", "Germany", "Europe", "30,75", "2,49%"],
            ["10", "Netherlands", "Europe", "30,69", "2,49%"],
        ],
        col_widths_cm=[1.5, 5.2, 3.4, 4.0, 2.5],
        col_aligns=["C", "L", "L", "R", "R"],
    )

    add_text(
        doc,
        "Cấu trúc tại Bảng 20 cho thấy ba trụ cột lớn nhất là Trung Quốc (17,98%), Hoa Kỳ (17,21%) và Singapore (12,58%). Trong đó, sự xuất hiện của Singapore ở vị trí thứ ba phản ánh vai trò trung tâm thương mại trung chuyển của khu vực, nơi nhiều tập đoàn nông sản quốc tế đặt trụ sở ký hợp đồng nhập khẩu trước khi phân phối sang các thị trường tiêu thụ cuối.",
    )

    add_h3(doc, "Cơ cấu sản phẩm xuất khẩu theo nhóm mã HS Chương 20")
    add_text(
        doc,
        "Phân tích theo chín nhóm mã HS 4 chữ số thuộc Chương 20 cho thấy mức độ tập trung rất cao vào hai nhóm hàng chủ lực. Nhóm 2008 (quả, hạt chế biến gồm hạt điều rang, trái cây sấy) dẫn đầu với 688,52 triệu USD sạch trên 43.992 dòng hàng, chiếm 53,94% tổng kim ngạch. Đứng thứ hai là nhóm 2009 (nước ép trái cây, nước dừa và nước ép rau) đạt 400,51 triệu USD sạch trên 25.485 dòng hàng, chiếm 31,38%.",
    )
    add_text(
        doc,
        "Tính chung, hai nhóm 2008 và 2009 đóng góp tới 85,32% tổng kim ngạch sạch của toàn Chương 20. Bảy nhóm hàng còn lại có quy mô nhỏ hơn nhiều, bao gồm nhóm 2005 (rau chế biến không đông lạnh, 3,47%), nhóm 2006 (rau quả bảo quản bằng đường, 3,23%), nhóm 2007 (mứt và bột nghiền trái cây, 3,19%), nhóm 2004 (rau chế biến đông lạnh, 2,71%), nhóm 2001 (rau quả ngâm giấm, 1,80%), cùng hai nhóm nấm (2003, 0,23%) và cà chua chế biến (2002, 0,04%).",
    )

    add_h3(doc, "Phân tích khách hàng nhập khẩu doanh nghiệp B2B (KPI-05)")
    add_text(
        doc,
        "Sau bước hợp nhất tên đối tác và tách biệt khách lẻ, tầng Mart ghi nhận 5.305 thực thể khách hàng B2B định danh, tạo ra 1.272,14 triệu USD kim ngạch sạch (tương đương 99,66% tổng kim ngạch sạch). Trong khi đó, 17 mẫu tên khách lẻ tại sân bay và hành khách xuất cảnh tuy chiếm 10.652 dòng hàng nhưng chỉ đóng góp 4,30 triệu USD sạch sau khi loại bỏ cụm lỗi đơn giá ngày 03/05. Mười nhà nhập khẩu B2B lớn nhất được tổng hợp tại Bảng 21.",
    )

    add_styled_table(
        doc,
        "Top 10 nhà nhập khẩu B2B định danh giai đoạn 02–08/2026 (sau hợp nhất thực thể)",
        ["STT", "Nhà nhập khẩu B2B", "Số tờ khai", "Kim ngạch sạch (triệu USD)", "BQ / tờ khai (nghìn USD)", "Số tháng"],
        [
            ["1", "OLAM INTERNATIONAL LIMITED", "2.585", "328,36", "127,02", "7"],
            ["2", "SAM'S (SHANGHAI) INVESTMENT CO. LTD.", "209", "41,79", "199,96", "7"],
            ["3", "STAR SNACKS CO. LLC", "305", "30,32", "99,42", "7"],
            ["4", "HK GOLDLAND DEVELOPMENT LIMITED", "53", "22,53", "425,14", "5"],
            ["5", "FLAGFOOD AG", "86", "19,88", "231,12", "7"],
            ["6", "REHENG INTERNATIONAL PTE. LTD", "277", "17,46", "63,02", "7"],
            ["7", "CHAMGOEUL CO., LTD.", "79", "14,41", "182,43", "7"],
            ["8", "OLDE THOMPSON LLC", "119", "14,33", "120,39", "7"],
            ["9", "NATURAL RAW C PTY LTD", "353", "12,87", "36,45", "7"],
            ["10", "TROPIKAL GLOBAL L.L.C - FZ", "97", "10,18", "104,93", "7"],
        ],
        col_widths_cm=[1.2, 6.4, 2.1, 2.7, 2.6, 1.7],
        col_aligns=["C", "L", "R", "R", "R", "C"],
    )

    add_text(
        doc,
        "Số liệu tại Bảng 21 phản ánh hai nhóm hành vi mua hàng nổi bật. Nhóm thứ nhất là các tập đoàn thương mại toàn cầu có tần suất giao dịch rất cao và mạng lưới đa quốc gia, tiêu biểu như OLAM INTERNATIONAL LIMITED với 2.585 tờ khai trải rộng trên 36 thị trường. Nhóm thứ hai là các nhà phân phối hoặc chuỗi bán lẻ chuyên biệt theo từng thị trường với cỡ lô hàng bình quân lớn (từ 100 đến hơn 400 nghìn USD mỗi tờ khai) và duy trì đặt hàng đều đặn cả bảy tháng, như SAM'S (SHANGHAI), STAR SNACKS CO. LLC hay OLDE THOMPSON LLC.",
    )

    # 3.3
    add_h2(doc, "Xây dựng Dashboard Power BI và tình huống minh họa thực tiễn")

    add_h3(doc, "Thiết kế Dashboard phân tích thị trường và khách hàng trên Power BI Desktop")
    add_text(
        doc,
        "Để chuyển hóa kết quả của tầng Mart thành công cụ tra cứu trực quan cho người dùng quản trị, hệ thống đã xuất tự động chín tệp Parquet chuẩn hóa tại thư mục data/mart_exports làm nguồn kết nối trực tiếp cho Power BI Desktop. Mô hình dữ liệu trên Power BI kế thừa nguyên vẹn lược đồ hình sao một–nhiều cùng bộ thước đo DAX tương ứng với năm chỉ tiêu đã chuẩn hóa tại Bảng 8.",
    )
    add_text(
        doc,
        "Bố cục Dashboard được thiết kế gồm ba trang chuyên đề: trang Tổng quan thị trường và sản phẩm (hiển thị thẻ KPI gốc và sạch, biểu đồ xu hướng MoM%, xếp hạng thị trường, chỉ số HHI và cơ cấu nhóm HS4); trang Phân tích khách hàng B2B (xếp hạng đối tác định danh, tần suất tờ khai, cỡ lô bình quân và bộ lọc theo khu vực/mã HS); và trang Tình huống doanh nghiệp OEM nước ép vào Hoa Kỳ. Hình ảnh giao diện trực quan chi tiết sẽ được hoàn thiện và bổ sung trực tiếp vào báo cáo sau khi kết thúc bước trình bày trên Power BI Desktop.",
    )

    add_h3(doc, "Ứng dụng minh họa cho doanh nghiệp OEM nước ép nhóm HS 2009 vào Hoa Kỳ")
    add_text(
        doc,
        "Nhằm minh họa cách khai thác thực tế Data Mart trong quyết định mở rộng thị trường, đề tài xét tình huống một doanh nghiệp sản xuất gia công (OEM) nước ép trái cây Việt Nam thuộc nhóm HS 2009 nghiên cứu thâm nhập thị trường Hoa Kỳ. Truy vấn trực tiếp khung nhìn vw_case_study_usa_juice cho thấy lát cắt Hoa Kỳ – HS 2009 gồm 5.357 dòng hàng trên 2.184 tờ khai, đạt kim ngạch sạch 81,53 triệu USD với sự tham gia của 260 nhà nhập khẩu B2B định danh.",
    )
    add_text(
        doc,
        "Về cấu trúc sản phẩm, nhu cầu nhập khẩu nước ép tại Hoa Kỳ tập trung rất cao vào hai mã HS 8 chữ số là 20098999 (đạt 65,73 triệu USD trên 3.956 dòng hàng, chiếm 80,62%) và 20098920 (đạt 10,16 triệu USD trên 853 dòng hàng, chiếm 12,46%). Tính riêng hai mã này đã chiếm 93,08% toàn bộ lát cắt, theo sau là các nhóm nước ép dứa và hỗn hợp như 20094900 (1,75 triệu USD), 20099099 (1,68 triệu USD) và 20094100 (1,33 triệu USD).",
    )
    add_text(
        doc,
        "Về danh sách khách hàng tiềm năng, Data Mart cho phép sàng lọc nhanh nhóm nhà nhập khẩu có quy mô lớn và tần suất ổn định tại thị trường Hoa Kỳ, dẫn đầu là OLDE THOMPSON LLC (14,33 triệu USD, 119 tờ khai), ADVANCED BUSINESS STRATEGIES LLC (6,85 triệu USD, 275 tờ khai), VINUT USA LLC (5,25 triệu USD, 106 tờ khai), ALL MARKET SINGAPORE PTE. LTD. (3,87 triệu USD, 52 tờ khai) và ITI TROPICALS (3,41 triệu USD, 14 tờ khai). Kết quả này cũng cho thấy rõ lợi ích của việc tách bảng dim_market khỏi dim_customer: một số pháp nhân đặt trụ sở tại Singapore nhưng nhập khẩu nước ép giao trực tiếp vào Hoa Kỳ vẫn được nhận diện đầy đủ thay vì bị bỏ sót.",
    )

    # 3.4 Kết chương 3
    add_h2(doc, "Kết chương")
    add_text(
        doc,
        "Chương 3 đã đánh giá toàn diện hệ thống Customer & Market Data Mart cả về hiệu năng kỹ thuật lẫn giá trị phân tích kinh doanh. Thực nghiệm Benchmark xác nhận thời gian nạp bảy tháng chỉ mất 8,52 giây và tốc độ truy vấn trên tầng Mart nhanh hơn từ 2,9 đến 33,8 lần so với dữ liệu thô. Từ nền tảng dữ liệu sạch, năm chỉ tiêu cốt lõi đã làm rõ xu hướng tăng trưởng thực chất, cấu trúc 167 thị trường (HHI = 924,90), hai nhóm hàng chủ lực (2008 và 2009) cùng danh sách đối tác B2B trọng điểm cho bài toán nước ép vào thị trường Hoa Kỳ.",
    )

    # =========================================================================
    # KẾT LUẬN VÀ KIẾN NGHỊ
    # =========================================================================
    add_h0(doc, "KẾT LUẬN VÀ KIẾN NGHỊ", page_break_before=True)

    add_subhead(doc, "1. Kết luận")
    add_text(
        doc,
        "Khóa luận đã hoàn thành mục tiêu thiết kế, xây dựng và kiểm chứng hệ thống Customer & Market Data Mart phục vụ phân tích hoạt động xuất khẩu FMCG Việt Nam nhóm rau quả chế biến Chương 20 HS trong giai đoạn tháng 02 đến tháng 08/2026. Toàn bộ ba câu hỏi nghiên cứu đặt ra ở phần Mở đầu đã được giải đáp bằng sản phẩm chạy thực tế và bằng chứng định lượng.",
    )
    add_text(
        doc,
        "Thứ nhất, hệ thống được tổ chức theo kiến trúc ba tầng Raw – Staging – Mart với lược đồ hình sao gồm bảng sự kiện fact_export_line (mức chi tiết một dòng hàng tờ khai, 101.977 bản ghi) và năm bảng chiều chuẩn hóa. Cơ chế nạp phân vùng theo tháng kết hợp Delete–Insert trong giao dịch nguyên tử và bảng quản lý Manifest cho phép cập nhật tăng dần và tái chạy an toàn mà không làm trùng lặp dữ liệu.",
    )
    add_text(
        doc,
        "Thứ hai, bộ kiểm thử tự động Pytest và SQL (11/11 bài kiểm thử đạt, phát hiện đủ 6/6 kịch bản lỗi chủ đích) cùng cơ chế đối soát ba tầng (chênh lệch bằng 0 trên cả bảy tháng) đã minh bạch hóa khoản chênh lệch 92,15 triệu USD do 623 bản ghi bất thường đơn giá gây ra, đồng thời rút ngắn độ trễ truy vấn KPI từ 2,9 đến 33,8 lần. Thứ ba, hệ thống năm chỉ tiêu phân tích cung cấp bức tranh rõ nét về cơ cấu 167 thị trường quốc tế (HHI = 924,90; CR5 = 59,50%), hai nhóm hàng chủ lực HS 2008 và 2009 (chiếm 85,32%) và danh sách đối tác B2B tiềm năng trong tình huống minh họa nước ép xuất sang Hoa Kỳ.",
    )

    add_subhead(doc, "2. Hạn chế của đề tài")
    add_text(doc, "Bên cạnh các kết quả đạt được, nghiên cứu ghi nhận bốn hạn chế khách quan cần lưu ý khi diễn giải và vận dụng số liệu:")
    add_bullet(doc, "Phạm vi thời gian khóa cứng trong bảy tháng (02–08/2026) chưa bao phủ trọn chu kỳ 12 tháng, do đó chưa thể đánh giá đầy đủ tính mùa vụ cuối năm hoặc so sánh cùng kỳ năm trước.")
    add_bullet(doc, "Sự đa dạng về đơn vị tính thương mại (nhiều lô hàng khai theo hộp, gói, thùng và nhãn barrel bị ánh xạ nhầm) khiến khối lượng quy chuẩn kg chỉ phủ 58,24% tổng kim ngạch, chưa cho phép tính đơn giá bình quân theo kg trên toàn tập dữ liệu.")
    add_bullet(doc, "Trị giá và đơn giá khai báo chịu ảnh hưởng của điều kiện giao hàng quốc tế khác nhau (FOB, CIF, FCA, EXW), do đó cần thận trọng khi so sánh trực tiếp đơn giá giữa các thị trường hoặc đối tác.")
    add_bullet(doc, "Quy trình hợp nhất thực thể khách hàng ưu tiên độ chính xác để tránh gộp nhầm hai pháp nhân độc lập, nên một số công ty con có tên hoàn toàn khác biệt với tập đoàn mẹ vẫn cần được bổ sung thủ công vào bảng ánh xạ.")

    add_subhead(doc, "3. Hướng phát triển")
    add_text(doc, "Từ nền tảng kiến trúc đã kiểm chứng, đề tài đề xuất bốn hướng mở rộng phù hợp trong giai đoạn tiếp theo:")
    add_bullet(doc, "Bổ sung bảng quy đổi quy cách đóng gói chuẩn của doanh nghiệp để nâng độ phủ khối lượng chuẩn kg và xây dựng dải đơn giá tham chiếu phát hiện bất thường chính xác hơn.")
    add_bullet(doc, "Hoàn thiện bộ Dashboard tương tác trên Power BI Desktop kèm cơ chế làm mới định kỳ khi phát sinh tệp hải quan các tháng mới.")
    add_bullet(doc, "Khi quy mô dữ liệu tăng lên nhiều năm và cần nhiều phòng ban truy vấn đồng thời, có thể giữ nguyên mô hình Star Schema và chuyển lớp thực thi các tệp SQL sang hệ quản trị máy chủ như PostgreSQL hoặc ClickHouse.")
    add_bullet(doc, "Mở rộng kiến trúc Data Mart sang các chương HS nông sản chế biến khác và tích hợp thêm chỉ tiêu theo dõi mức độ duy trì giao dịch của khách hàng B2B theo quý.")

    # =========================================================================
    # TÀI LIỆU THAM KHẢO (STYLE CTDT-NumerRef)
    # =========================================================================
    add_h0(doc, "TÀI LIỆU THAM KHẢO", page_break_before=True)
    refs = [
        "Inmon, W. H. (2005). Building the Data Warehouse (4th ed.). John Wiley & Sons.",
        "Kimball, R., & Ross, M. (2013). The Data Warehouse Toolkit: The Definitive Guide to Dimensional Modeling (3rd ed.). John Wiley & Sons.",
        "DAMA International. (2017). DAMA-DMBOK: Data Management Body of Knowledge (2nd ed.). Technics Publications.",
        "Kleppmann, M. (2017). Designing Data-Intensive Applications: The Big Ideas Behind Reliable, Scalable, and Maintainable Systems. O'Reilly Media.",
        "Reis, J., & Housley, M. (2022). Fundamentals of Data Engineering: Plan and Build Robust Data Systems. O'Reilly Media.",
        "Wang, R. Y., & Strong, D. M. (1996). Beyond Accuracy: What Data Quality Means to Data Consumers. Journal of Management Information Systems, 12(4), 5–33.",
        "Christen, P. (2012). Data Matching: Concepts and Techniques for Record Linkage, Entity Resolution, and Duplicate Detection. Springer.",
        "Batini, C., & Scannapieco, M. (2016). Data and Information Quality: Dimensions, Principles and Techniques. Springer.",
        "Raasveldt, M., & Mühleisen, H. (2019). DuckDB: An Embeddable Analytical Database. Proceedings of the 2019 International Conference on Management of Data (SIGMOD '19), 1981–1984. https://duckdb.org",
        "United Nations Department of Economic and Social Affairs (UN DESA). (2011). International Merchandise Trade Statistics: Concepts and Definitions 2010 (IMTS 2010). United Nations Publications.",
        "World Customs Organization. (2022). Harmonized System Nomenclature 2022 Edition – Chapter 20: Preparations of vegetables, fruit, nuts or other parts of plants.",
        "Bộ Tài chính. (2022). Thông tư số 31/2022/TT-BTC ngày 08/6/2022 ban hành Danh mục hàng hóa xuất khẩu, nhập khẩu Việt Nam.",
        "U.S. Department of Justice & Federal Trade Commission. (2023). Merger Guidelines – Herfindahl-Hirschman Index (HHI) Market Concentration Thresholds.",
    ]
    for ref in refs:
        doc.add_paragraph(ref, style="CTDT-NumerRef")

    enable_update_fields_on_open(doc)
    doc.save(str(output_docx))
    print(f"SUCCESS: Rewrote report in clean academic prose at {output_docx}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Build KLTN Word report from template.")
    parser.add_argument(
        "--output",
        type=Path,
        default=REPORT_DOCX,
        help="Output DOCX path (defaults to docs/report/mau-bao-cao-chuan.docx).",
    )
    args = parser.parse_args()
    build_report(source_docx=REPORT_DOCX, output_docx=args.output)


if __name__ == "__main__":
    main()
