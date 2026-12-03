import os
import re
import pandas as pd
from docx import Document
from docx.shared import RGBColor
from num2words import num2words

# 1. Định dạng ngày tháng về dạng DD/MM/YYYY
def format_date(val):
    if not val or pd.isna(val):
        return ""
    val_str = str(val).strip()
    val_clean = val_str.split()[0]
    
    try:
        # Đổi dayfirst=True để nhận diện đúng DD/MM/YYYY
        parsed_dt = pd.to_datetime(val_clean, dayfirst=True)
        return parsed_dt.strftime('%d/%m/%Y')
    except Exception:
        return val_clean

# 2. Chuyển đổi số thành chữ tiếng Việt
def amount_to_words(val):
    try:
        clean_val = str(val).split('.')[0].replace(',', '')
        val_int = int(clean_val)
        words = num2words(val_int, lang='vi').capitalize()
        return words
    except Exception:
        return str(val)

# 3. Format số tiền hiển thị (vd: 3000000 -> 3,000,000)
def format_currency(val):
    try:
        clean_val = str(val).split('.')[0].replace(',', '')
        val_int = int(clean_val)
        return f"{val_int:,.0f}"
    except Exception:
        return str(val)

# 4. Lấy tên chính (First Name) từ Họ Tên đầy đủ
def extract_first_name(full_name):
    if not full_name or pd.isna(full_name):
        return "NguoiThue"
    name_parts = str(full_name).strip().split()
    return name_parts[-1] if name_parts else "NguoiThue"

# 5. Thay thế placeholder: CHỈ ĐỊNH DẠNG ĐỎ & BOLD CHO PHẦN DỮ LIỆU ĐƯỢC ĐIỀN
def replace_placeholders_in_paragraph(paragraph, replacements):
    found_keys = [k for k in replacements.keys() if k in paragraph.text]
    if not found_keys:
        return

    full_text = paragraph.text
    
    for run in paragraph.runs:
        run.text = ""

    pattern = "(" + "|".join(map(re.escape, replacements.keys())) + ")"
    parts = re.split(pattern, full_text)

    for part in parts:
        if not part:
            continue
        new_run = paragraph.add_run(part)
        if part in replacements:
            new_run.text = replacements[part]
            new_run.bold = True
            new_run.font.color.rgb = RGBColor(255, 0, 0)

def generate_contract(template_path, data, output_path):
    doc = Document(template_path)
    
    # Làm sạch số người và phòng (triệt tiêu .0)
    so_nguoi_raw = str(data.get('Số người', '')).strip()
    so_nguoi_clean = so_nguoi_raw.split('.')[0] if '.' in so_nguoi_raw else so_nguoi_raw

    phong_raw = str(data.get('Phòng', '')).strip()
    phong_clean = phong_raw.split('.')[0] if '.' in phong_raw else phong_raw
    
    # Xử lý CCCD
    cccd_raw = str(data.get('Số CCCD', '')).strip().split('.')[0]
    cccd_clean = cccd_raw.zfill(12) if len(cccd_raw) == 11 else cccd_raw

    gia_phong_val = data.get('Giá phòng', '')
    tien_coc_val = data.get('Tiền cọc', '')
    
    replacements = {
        "{HO_TEN}": str(data.get('Họ Tên', '')).strip(),
        "{NGAY_SINH}": format_date(data.get('Birthday', '')),
        "{CCCD}": cccd_clean,
        "{NGAY_CAP}": format_date(data.get('Ngày cấp', '')),
        "{NOI_CAP}": str(data.get('Nơi cấp', '')).strip(),
        "{THUONG_TRU}": str(data.get('Nơi đăng ký thường trú', '')).strip(),
        "{PHONG}": phong_clean,
        "{SO_NGUOI}": so_nguoi_clean,
        "{GIA_PHONG}": format_currency(gia_phong_val),
        "{GIA_PHONG_CHU}": amount_to_words(gia_phong_val),
        "{TIEN_COC}": format_currency(tien_coc_val),
        "{TIEN_COC_CHU}": amount_to_words(tien_coc_val),
    }

    for p in doc.paragraphs:
        replace_placeholders_in_paragraph(p, replacements)
        
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_placeholders_in_paragraph(p, replacements)

    doc.save(output_path)
    print(f" Saved: {output_path}")

def main():
    excel_file = "TT_CCCD.xlsx"
    template_file = "template_auto.docx"

    if not os.path.exists(excel_file):
        print(f"Lỗi: Không tìm thấy file '{excel_file}' trong thư mục hiện tại.")
        return
    if not os.path.exists(template_file):
        print(f"Lỗi: Không tìm thấy file template '{template_file}' trong thư mục hiện tại.")
        return

    # Đọc Excel với kiểu chuỗi
    df = pd.read_excel(excel_file, dtype=str)
    contracts = df.to_dict(orient="records")

    print(f"Đã tải {len(contracts)} bản ghi từ {excel_file}:\n")
    for idx, c in enumerate(contracts):
        phong = str(c.get('Phòng', '')).strip().split('.')[0]
        print(f"  [{idx + 1}] Phòng {phong} - {c.get('Họ Tên')}")

    print("\nTÙY CHỌN XUẤT HỢP ĐỒNG:")
    print("  - Xuất 1 hợp đồng      : Nhập STT (vd: 1)")
    print("  - Xuất nhiều hợp đồng  : Nhập STT cách nhau bởi dấu phẩy (vd: 1, 3, 4)")
    print("  - Xuất tất cả          : Nhập 'all'")
    
    choice = input("\nNhập lựa chọn của bạn: ").strip()

    os.makedirs("output_contracts", exist_ok=True)

    if choice.lower() == 'all':
        target_indices = list(range(len(contracts)))
    else:
        try:
            target_indices = [int(i.strip()) - 1 for i in choice.split(',') if i.strip().isdigit()]
        except ValueError:
            print("Đầu vào không hợp lệ.")
            return

    for idx in target_indices:
        if 0 <= idx < len(contracts):
            item = contracts[idx]
            phong = str(item.get('Phòng', '')).strip().split('.')[0]
            first_name = extract_first_name(item.get('Họ Tên'))
            filename = f"output_contracts/{phong}_{first_name}.docx"
            generate_contract(template_file, item, filename)
        else:
            print(f" Vị trí [{idx + 1}] vượt quá danh sách.")

if __name__ == "__main__":
    main()