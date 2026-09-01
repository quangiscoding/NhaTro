import pandas as pd
from num2words import num2words

def dinh_dang_ngay(val):
    """Ép kiểu dữ liệu ngày tháng bất kỳ về chuẩn DD/MM/YYYY."""
    if not val or pd.isna(val):
        return ""
    val_str = str(val).strip()
    if not val_str:
        return ""
    try:
        dt = pd.to_datetime(val_str, dayfirst=True, errors='coerce')
        if pd.notna(dt):
            return dt.strftime('%d/%m/%Y')
    except Exception:
        pass
    return val_str

def dinh_dang_tien(so_chuoi, phan_cach=","):
    """
    Thêm dấu phân cách hàng ngàn cho chuỗi số.
    Ví dụ: '2500000' -> '2,500,000'
    """
    if not so_chuoi or pd.isna(so_chuoi):
        return ""
    val_str = str(so_chuoi).strip()
    # Loại bỏ các ký tự không phải số
    so_sach = "".join(filter(str.isdigit, val_str))
    if not so_sach:
        return val_str
    try:
        so_int = int(so_sach)
        # Định dạng phân cách hàng ngàn bằng dấu phẩy
        formatted = f"{so_int:,}"
        if phan_cach == ".":
            formatted = formatted.replace(",", ".")
        return formatted
    except Exception:
        return val_str

def doc_so_thanh_chu(so_chuoi):
    """Chuyển chuỗi số thành chữ tiếng Việt."""
    try:
        so_sach = "".join(filter(str.isdigit, str(so_chuoi)))
        if not so_sach:
            return ""
        so_int = int(so_sach)
        return num2words(so_int, lang='vi').capitalize()
    except Exception:
        return str(so_chuoi)