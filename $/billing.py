import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from PIL import Image, ImageDraw, ImageFont

def find_table_range(ws):
    """
    Tự động tìm vị trí bảng dữ liệu dựa vào ô chứa chữ 'Tháng' và dòng chứa 'Số phòng'.
    """
    title_text = ""
    header_row_idx = None

    # Tìm ô tiêu đề và dòng chứa 'Số phòng'
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            val = str(cell.value or '').strip()
            if "tháng" in val.lower() and not title_text:
                title_text = str(cell.value).strip()
            if val == "Số phòng" and header_row_idx is None:
                header_row_idx = cell.row

    if not header_row_idx:
        raise ValueError("Không tìm thấy cột 'Số phòng' trong sheet đã chọn!")

    if not title_text:
        title_text = "Tháng 10 - 2026"

    # Lấy toàn bộ dữ liệu sheet dưới dạng danh sách các dòng
    data = list(ws.iter_rows(values_only=True))
    header_row = data[header_row_idx - 1]

    # Tìm vị trí cột 'Số phòng'
    start_col = None
    for idx, val in enumerate(header_row):
        if str(val or '').strip() == "Số phòng":
            start_col = idx
            break

    if start_col is None:
        raise ValueError("Không xác định được cột 'Số phòng'.")

    # Bảng gồm 9 cột: Số phòng, Tiền phòng, Số đầu, Số cuối, Tiêu thụ, Thành tiền (điện), Số người, Thành tiền (nước), Tổng
    num_cols = 9
    end_col = start_col + num_cols

    rooms_data = []
    current_row = header_row_idx  # Dòng dữ liệu bắt đầu sau header

    while current_row < len(data):
        row_vals = data[current_row][start_col:end_col]
        first_val = str(row_vals[0] or '').strip()

        # Dừng khi gặp dòng Sum, Check hoặc dòng trống
        if first_val.lower() in ['sum', 'check', 'tổng', ''] or all(v is None for v in row_vals):
            break

        rooms_data.append(row_vals)
        current_row += 1

    return title_text, rooms_data

def format_val(val):
    """Định dạng số có dấu phẩy phân cách hàng nghìn."""
    if val is None:
        return ""
    try:
        num = float(val)
        if num.is_integer():
            return f"{int(num):,}"
        return f"{num:,.2f}"
    except (ValueError, TypeError):
        return str(val)

def draw_bill_image(title_text, room_row, output_path):
    """
    Vẽ ảnh hóa đơn bằng Pillow (PIL) với màu sắc và khung bảng chuẩn nét.
    """
    # Định nghĩa kích thước ô (pixels)
    col_widths = [120, 150, 120, 120, 120, 150, 120, 150, 160]
    img_width = sum(col_widths)
    
    row_heights = [60, 40, 40, 45]  # Chiều cao: Tiêu đề, Nhóm header, Header chi tiết, Dữ liệu
    img_height = sum(row_heights)

    # Tạo canvas ảnh trắng
    img = Image.new('RGB', (img_width, img_height), color='white')
    draw = ImageDraw.Draw(img)

    # Load font chữ (Dùng Segoe UI Bold có sẵn trên Windows)
    try:
        font_title = ImageFont.truetype("segoeuib.ttf", 26)
        font_header = ImageFont.truetype("segoeuib.ttf", 15)
        font_data = ImageFont.truetype("segoeuib.ttf", 16)
    except IOError:
        font_title = font_header = font_data = ImageFont.load_default()

    # Định nghĩa màu sắc
    c_title_bg = (254, 243, 204)  # #FFF2CC (Vàng nhạt)
    c_group_bg = (226, 239, 218)  # #E2EFDA (Xanh lá nhạt)
    c_orange_bg = (252, 228, 214) # #FCE4D6 (Cam nhạt)
    c_yellow_bg = (255, 255, 0)   # #FFFF00 (Vàng đậm)
    c_border = (120, 120, 120)    # Màu viền ô

    # 1. Dòng tiêu đề chính (Tháng ...)
    draw.rectangle([0, 0, img_width, row_heights[0]], fill=c_title_bg, outline=c_border, width=1)
    draw.text((img_width / 2, row_heights[0] / 2), title_text, fill='black', font=font_title, anchor='mm')

    # 2. Dòng 2: Nhóm Header (Phòng, Điện, Nước và phí quản lý, Tổng)
    y_start = row_heights[0]
    y_end = y_start + row_heights[1]
    
    group_headers = [
        ("Phòng", 0, 2),
        ("Điện", 2, 6),
        ("Nước và phí quản lý", 6, 8),
        ("Tổng", 8, 9)
    ]
    
    for text, start_c, end_c in group_headers:
        x1 = sum(col_widths[:start_c])
        x2 = sum(col_widths[:end_c])
        draw.rectangle([x1, y_start, x2, y_end], fill=c_group_bg, outline=c_border, width=1)
        draw.text(((x1 + x2) / 2, (y_start + y_end) / 2), text, fill='black', font=font_header, anchor='mm')

    # 3. Dòng 3: Header chi tiết
    y_start = y_end
    y_end = y_start + row_heights[2]
    headers = ["Số phòng", "Tiền phòng", "Số đầu", "Số cuối", "Tiêu thụ", "Thành tiền", "Số người", "Thành tiền", "Tổng"]
    
    for i, h in enumerate(headers):
        x1 = sum(col_widths[:i])
        x2 = x1 + col_widths[i]
        draw.rectangle([x1, y_start, x2, y_end], fill=c_title_bg, outline=c_border, width=1)
        draw.text(((x1 + x2) / 2, (y_start + y_end) / 2), h, fill='black', font=font_header, anchor='mm')

    # 4. Dòng 4: Dữ liệu phòng
    y_start = y_end
    y_end = y_start + row_heights[3]
    
    for i in range(9):
        x1 = sum(col_widths[:i])
        x2 = x1 + col_widths[i]
        
        # Chọn màu nền ô dữ liệu
        if i in [1, 5, 7]:      # Tiền phòng, Thành tiền điện, Thành tiền nước
            bg = c_orange_bg
        elif i == 8:            # Tổng
            bg = c_yellow_bg
        else:
            bg = (255, 255, 255)

        draw.rectangle([x1, y_start, x2, y_end], fill=bg, outline=c_border, width=1)
        
        # Lấy văn bản đã format
        txt = format_val(room_row[i])
        draw.text(((x1 + x2) / 2, (y_start + y_end) / 2), txt, fill='black', font=font_data, anchor='mm')

    # Lưu ảnh chất lượng cao
    img.save(output_path, quality=95)

class ExcelToBillApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Xuất Hóa Đơn Tiền Phòng - Excel")
        self.root.geometry("480x250")
        self.root.resizable(False, False)

        self.file_path = ""
        self.wb = None

        tk.Label(root, text="CHƯƠNG TRÌNH XUẤT HÓA ĐƠN PHÒNG", font=("Arial", 12, "bold")).pack(pady=10)

        # Khung 1: Chọn file Excel (Sửa lỗi px -> padx ở đây)
        btn_frame = tk.Frame(root)
        btn_frame.pack(fill="x", padx=20, pady=5)
        
        self.btn_select_file = tk.Button(
            btn_frame, text="1. Chọn File Excel...", command=self.load_excel, 
            bg="#4CAF50", fg="white", font=("Arial", 10, "bold")
        )
        self.btn_select_file.pack(side="left")

        self.lbl_file_name = tk.Label(btn_frame, text="Chưa chọn file", fg="gray", anchor="w")
        self.lbl_file_name.pack(side="left", padx=10)

        # Khung 2: Chọn sheet
        sheet_frame = tk.Frame(root)
        sheet_frame.pack(fill="x", padx=20, pady=10)

        tk.Label(sheet_frame, text="2. Chọn Sheet:", font=("Arial", 10)).pack(side="left")
        self.cbo_sheets = ttk.Combobox(sheet_frame, state="readonly", width=30)
        self.cbo_sheets.pack(side="left", padx=10)

        # Khung 3: Nút xuất ảnh
        self.btn_export = tk.Button(
            root, text="3. XUẤT ẢNH TIỀN PHÒNG", command=self.export_images, 
            bg="#2196F3", fg="white", font=("Arial", 11, "bold"), state="disabled"
        )
        self.btn_export.pack(pady=15)

    def load_excel(self):
        file_selected = filedialog.askopenfilename(
            title="Chọn file Excel",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if not file_selected:
            return

        try:
            self.file_path = file_selected
            self.wb = openpyxl.load_workbook(self.file_path, data_only=True)
            
            sheet_names = self.wb.sheetnames
            self.cbo_sheets['values'] = sheet_names
            if sheet_names:
                self.cbo_sheets.current(0)

            self.lbl_file_name.config(text=os.path.basename(file_selected), fg="black")
            self.btn_export.config(state="normal")
            messagebox.showinfo("Thông báo", f"Tải file thành công! Có {len(sheet_names)} sheet.")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể đọc file Excel:\n{str(e)}")

    def export_images(self):
        selected_sheet = self.cbo_sheets.get()
        if not selected_sheet:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn sheet!")
            return

        save_dir = filedialog.askdirectory(title="Chọn thư mục lưu ảnh hóa đơn")
        if not save_dir:
            return

        try:
            ws = self.wb[selected_sheet]
            title_text, rooms_data = find_table_range(ws)

            count = 0
            for room in rooms_data:
                room_no = str(room[0]).strip()
                if not room_no:
                    continue

                # Tên file ảnh theo phòng (VD: Phong_103.png)
                filename = f"Phong_{room_no}.png"
                output_path = os.path.join(save_dir, filename)

                draw_bill_image(title_text, room, output_path)
                count += 1

            messagebox.showinfo("Thành công", f"Đã xuất xong {count} ảnh phòng vào thư mục:\n{save_dir}")

        except Exception as e:
            messagebox.showerror("Lỗi khi xuất ảnh", f"Chi tiết lỗi: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToBillApp(root)
    root.mainloop()