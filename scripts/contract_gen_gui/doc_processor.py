from docx import Document
from docx.shared import RGBColor
from utils import doc_so_thanh_chu, dinh_dang_ngay, dinh_dang_tien

def replace_placeholders(doc, mapping):
    """Thay thế thẻ placeholder và áp dụng định dạng ĐẬM + MÀU ĐỎ."""
    def apply_red_bold(run, text):
        run.text = text
        run.bold = True
        run.font.color.rgb = RGBColor(255, 0, 0)

    def process_paragraph(p):
        for key, val in mapping.items():
            placeholder = f"{{{key}}}"
            if placeholder in p.text:
                if p.text.strip() == placeholder:
                    p.text = ""
                    run = p.add_run(str(val))
                    apply_red_bold(run, str(val))
                else:
                    full_text = p.text
                    p.text = ""
                    parts = full_text.split(placeholder)
                    for i, part in enumerate(parts):
                        if part:
                            p.add_run(part)
                        if i < len(parts) - 1:
                            new_run = p.add_run(str(val))
                            apply_red_bold(new_run, str(val))

    for p in doc.paragraphs:
        process_paragraph(p)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    process_paragraph(p)

def tao_mapping_du_lieu(row, default_gia="2,500,000", default_coc="2,500,000", default_so_nguoi="1"):
    # Đọc từ Excel
    gia_excel = str(row.get('Giá phòng', '') or row.get('Giá Phòng', '')).strip()
    coc_excel = str(row.get('Tiền cọc', '') or row.get('Tiền Cọc', '')).strip()
    so_nguoi_excel = str(row.get('Số người', '') or row.get('Số Người', '')).strip()

    # Lấy giá trị thô
    raw_gia = gia_excel if gia_excel else default_gia
    raw_coc = coc_excel if coc_excel else default_coc
    so_nguoi = so_nguoi_excel if so_nguoi_excel else default_so_nguoi

    # Định dạng dấu phẩy hàng ngàn
    gia_phong_formatted = dinh_dang_tien(raw_gia, phan_cach=",")
    tien_coc_formatted = dinh_dang_tien(raw_coc, phan_cach=",")

    return {
        'PHONG': str(row.get('Phòng', '')).strip(),
        'HO_TEN': str(row.get('Họ Tên', '')).strip(),
        'NGAY_SINH': dinh_dang_ngay(row.get('Birthday', '')),
        'CCCD': str(row.get('Số CCCD', '')).strip(),
        'NGAY_CAP': dinh_dang_ngay(row.get('Ngày cấp', '')),
        'NOI_CAP': str(row.get('Nơi cấp', '')).strip(),
        'THUONG_TRU': str(row.get('Nơi đăng ký thường trú', '')).strip(),
        'SDT': str(row.get('SĐT', '')).strip(),
        'GIA_PHONG': gia_phong_formatted,
        'GIA_PHONG_CHU': doc_so_thanh_chu(raw_gia),
        'TIEN_COC': tien_coc_formatted,
        'TIEN_COC_CHU': doc_so_thanh_chu(raw_coc),
        'SO_NGUOI': so_nguoi
    }

def xuat_hop_dong(docx_path, row, default_gia, default_coc, default_so_nguoi):
    doc = Document(docx_path)
    mapping = tao_mapping_du_lieu(row, default_gia, default_coc, default_so_nguoi)
    replace_placeholders(doc, mapping)
    return doc, mapping