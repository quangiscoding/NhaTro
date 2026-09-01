import os
from docx import Document
from docx.shared import RGBColor

def make_text_black_in_paragraph(paragraph):
    for run in paragraph.runs:
        # Nếu run có thiết lập màu chữ
        if run.font.color is not None:
            # Chuyển về màu đen RGB (0, 0, 0)
            run.font.color.rgb = RGBColor(0, 0, 0)

def convert_doc_to_black(file_path):
    doc = Document(file_path)
    
    # 1. Chuyển màu chữ trong các đoạn văn bản chính
    for p in doc.paragraphs:
        make_text_black_in_paragraph(p)
        
    # 2. Chuyển màu chữ trong các bảng (nếu có)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    make_text_black_in_paragraph(p)
                    
    # 3. Chuyển màu chữ trong Header & Footer (nếu có)
    for section in doc.sections:
        for p in section.header.paragraphs:
            make_text_black_in_paragraph(p)
        for p in section.footer.paragraphs:
            make_text_black_in_paragraph(p)

    doc.save(file_path)
    print(f" Đã chuyển toàn bộ chữ về MÀU ĐEN: {file_path}")

def main():
    current_dir = os.getcwd()
    docx_files = [f for f in os.listdir(current_dir) if f.endswith('.docx') and not f.startswith('~$')]

    if not docx_files:
        print("Không tìm thấy file Word (.docx) nào trong thư mục hiện tại.")
        return

    print(f"Tìm thấy {len(docx_files)} file Word trong thư mục:")
    for f in docx_files:
        print(f"  - {f}")

    confirm = input("\nBạn có chắc chắn muốn chuyển TẤT CẢ chữ trong các file trên về MÀU ĐEN? (y/n): ").strip().lower()
    if confirm != 'y':
        print("Đã hủy thao tác.")
        return

    for file_name in docx_files:
        file_path = os.path.join(current_dir, file_name)
        try:
            convert_doc_to_black(file_path)
        except Exception as e:
            print(f" Lỗi khi xử lý file {file_name}: {e}")

if __name__ == "__main__":
    main()