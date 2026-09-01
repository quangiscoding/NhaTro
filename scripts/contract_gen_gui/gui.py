import os
import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from doc_processor import xuat_hop_dong
from utils import dinh_dang_tien

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

class HopDongApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Công Cụ Tự Động Xuất Hợp Đồng Thuê Trọ")
        self.geometry("620x670")
        self.resizable(True, True)

        self.excel_path = ""
        self.docx_path = ""
        self.df = None

        self._init_ui()

    def _init_ui(self):
        self.title_label = ctk.CTkLabel(self, text="QUẢN LÝ XUẤT HỢP ĐỒNG THUÊ TRỌ", font=ctk.CTkFont(size=18, weight="bold"))
        self.title_label.pack(pady=15)

        # Frame Excel
        self.frame_excel = ctk.CTkFrame(self)
        self.frame_excel.pack(fill="x", padx=20, pady=6)
        ctk.CTkButton(self.frame_excel, text="1. Chọn File Excel Danh Sách", command=self.chon_excel).pack(side="left", padx=10, pady=10)
        self.lbl_excel = ctk.CTkLabel(self.frame_excel, text="Chưa chọn file...", text_color="gray")
        self.lbl_excel.pack(side="left", padx=10)

        # Frame Word
        self.frame_docx = ctk.CTkFrame(self)
        self.frame_docx.pack(fill="x", padx=20, pady=6)
        ctk.CTkButton(self.frame_docx, text="2. Chọn File Word Mẫu", command=self.chon_docx).pack(side="left", padx=10, pady=10)
        self.lbl_docx = ctk.CTkLabel(self.frame_docx, text="Chưa chọn file...", text_color="gray")
        self.lbl_docx.pack(side="left", padx=10)

        # Frame Cấu hình Tiền Phòng / Tiền Cọc / Số người
        self.frame_tien = ctk.CTkFrame(self)
        self.frame_tien.pack(fill="x", padx=20, pady=6)

        ctk.CTkLabel(self.frame_tien, text="Giá thuê (VNĐ):", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=8, pady=8, sticky="w")
        self.entry_gia_phong = ctk.CTkEntry(self.frame_tien, width=130)
        self.entry_gia_phong.grid(row=0, column=1, padx=5, pady=8)
        self.entry_gia_phong.insert(0, "2,500,000")

        ctk.CTkLabel(self.frame_tien, text="Tiền cọc (VNĐ):", font=ctk.CTkFont(weight="bold")).grid(row=0, column=2, padx=8, pady=8, sticky="w")
        self.entry_tien_coc = ctk.CTkEntry(self.frame_tien, width=130)
        self.entry_tien_coc.grid(row=0, column=3, padx=5, pady=8)
        self.entry_tien_coc.insert(0, "2,500,000")

        ctk.CTkLabel(self.frame_tien, text="Số người ở:", font=ctk.CTkFont(weight="bold")).grid(row=1, column=0, padx=8, pady=8, sticky="w")
        self.entry_so_nguoi = ctk.CTkEntry(self.frame_tien, width=130)
        self.entry_so_nguoi.grid(row=1, column=1, padx=5, pady=8)
        self.entry_so_nguoi.insert(0, "1")

        # Select Client
        self.frame_khach = ctk.CTkFrame(self)
        self.frame_khach.pack(fill="x", padx=20, pady=6)
        ctk.CTkLabel(self.frame_khach, text="Chọn Khách Thuê:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=10, pady=(8, 0))
        
        # Gán sự kiện command=self.khi_doi_khach
        self.combo_khach = ctk.CTkComboBox(self.frame_khach, width=560, values=[], command=self.khi_doi_khach)
        self.combo_khach.pack(padx=10, pady=8)

        # Action Buttons
        ctk.CTkButton(self, text="📄 XUẤT HỢP ĐỒNG KHÁCH ĐƯỢC CHỌN", fg_color="#2b8a3e", hover_color="#216a30", height=45, font=ctk.CTkFont(size=13, weight="bold"), command=self.xuat_don).pack(fill="x", padx=20, pady=(15, 5))
        ctk.CTkButton(self, text="📁 XUẤT TOÀN BỘ DANH SÁCH (HÀNG LOẠT)", fg_color="#1864ab", hover_color="#124b80", height=45, font=ctk.CTkFont(size=13, weight="bold"), command=self.xuat_tat_ca).pack(fill="x", padx=20, pady=5)

    def chon_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if path:
            self.excel_path = path
            self.lbl_excel.configure(text=os.path.basename(path), text_color="#2b8a3e")
            try:
                self.df = pd.read_excel(path, dtype=str).fillna("")
                self.df.columns = self.df.columns.str.strip()
                danh_sach = [f"Phòng {str(row.get('Phòng', '')).strip()} - {str(row.get('Họ Tên', '')).strip()} (CCCD: {str(row.get('Số CCCD', '')).strip()})" for _, row in self.df.iterrows()]
                self.combo_khach.configure(values=danh_sach)
                if danh_sach:
                    self.combo_khach.set(danh_sach[0])
                    self.khi_doi_khach(danh_sach[0])
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể đọc file Excel:\n{e}")

    def chon_docx(self):
        path = filedialog.askopenfilename(filetypes=[("Word Files", "*.docx")])
        if path:
            self.docx_path = path
            self.lbl_docx.configure(text=os.path.basename(path), text_color="#2b8a3e")

    def khi_doi_khach(self, choice=None):
        """Cập nhật các ô Entry tiền & số người khi người dùng đổi khách trong ComboBox."""
        if self.df is None or not choice:
            return
        try:
            selected_index = self.combo_khach._values.index(choice)
            row = self.df.iloc[selected_index]

            gia_excel = str(row.get('Giá phòng', '') or row.get('Giá Phòng', '')).strip()
            coc_excel = str(row.get('Tiền cọc', '') or row.get('Tiền Cọc', '')).strip()
            so_nguoi_excel = str(row.get('Số người', '') or row.get('Số Người', '')).strip()

            # Xóa & Điền lại Giá Phòng
            if gia_excel:
                self.entry_gia_phong.delete(0, 'end')
                self.entry_gia_phong.insert(0, dinh_dang_tien(gia_excel, ","))

            # Xóa & Điền lại Tiền Cọc
            if coc_excel:
                self.entry_tien_coc.delete(0, 'end')
                self.entry_tien_coc.insert(0, dinh_dang_tien(coc_excel, ","))

            # Xóa & Điền lại Số Người
            if so_nguoi_excel:
                self.entry_so_nguoi.delete(0, 'end')
                self.entry_so_nguoi.insert(0, so_nguoi_excel)
        except Exception:
            pass

    def xuat_don(self):
        if not self.excel_path or not self.docx_path:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn cả File Excel và File Word mẫu!")
            return

        idx = self.combo_khach.get()
        if not idx:
            messagebox.showwarning("Chưa chọn", "Vui lòng chọn một khách hàng!")
            return

        selected_index = self.combo_khach._values.index(idx)
        row = self.df.iloc[selected_index]

        try:
            doc, mapping = xuat_hop_dong(
                self.docx_path, row,
                self.entry_gia_phong.get().strip(),
                self.entry_tien_coc.get().strip(),
                self.entry_so_nguoi.get().strip()
            )
            save_path = filedialog.asksaveasfilename(
                defaultextension=".docx",
                initialfile=f"HD_Phong_{mapping['PHONG']}_{mapping['HO_TEN'].replace(' ', '_')}.docx",
                filetypes=[("Word Files", "*.docx")]
            )
            if save_path:
                doc.save(save_path)
                messagebox.showinfo("Thành công", f"Đã xuất hợp đồng thành công:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra:\n{e}")

    def xuat_tat_ca(self):
        if not self.excel_path or not self.docx_path:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn cả File Excel và File Word mẫu!")
            return

        save_dir = filedialog.askdirectory(title="Chọn thư mục chứa tất cả Hợp đồng")
        if not save_dir:
            return

        try:
            count = 0
            for _, row in self.df.iterrows():
                doc, mapping = xuat_hop_dong(
                    self.docx_path, row,
                    self.entry_gia_phong.get().strip(),
                    self.entry_tien_coc.get().strip(),
                    self.entry_so_nguoi.get().strip()
                )
                file_path = os.path.join(save_dir, f"HD_Phong_{mapping['PHONG']}_{mapping['HO_TEN'].replace(' ', '_')}.docx")
                doc.save(file_path)
                count += 1
            messagebox.showinfo("Hoàn thành", f"Đã xuất thành công toàn bộ {count} file hợp đồng vào thư mục:\n{save_dir}")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra khi xuất hàng loạt:\n{e}")