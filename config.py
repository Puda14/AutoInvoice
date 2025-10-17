# config.py
# -*- coding: utf-8 -*-

# =================================================
# THÔNG TIN TRUNG TÂM / ĐƠN VỊ
# Sửa các thông tin dưới đây cho phù hợp
# =================================================

ORG_NAME = "TRUNG TÂM ANH NGỮ SUPERSTAR"
ORG_ADDRESS = "Số 123 Đường ABC, Phường XYZ, Quận Hoàn Kiếm, Hà Nội"
ORG_PHONE = "0987.654.321"
INVOICE_TITLE = "PHIẾU BÁO HỌC PHÍ"

# =================================================
# THÔNG TIN THANH TOÁN & LIÊN HỆ (Mặc định)
# Các thông tin này có thể được ghi đè bởi dữ liệu trong file Excel/CSV
# =================================================

DEFAULT_BANK_NAME = "Vietcombank"
DEFAULT_BANK_ACCOUNT = "1013275514"
DEFAULT_BANK_OWNER = "NGUYEN VAN A"
DEFAULT_BANK_BRANCH = "PGD Trần Quang Khải"
DEFAULT_CONTACT_PHONE = "0366.86.5754"

# Hạn nộp mặc định
DEFAULT_DEADLINE = "01/09/2025"

# =================================================
# NỘI DUNG CHUYỂN KHOẢN (Tự động tạo)
# Các biến {name}, {className}, {period} sẽ được tự động thay thế
# =================================================
TRANSFER_NOTE = "{name} - {className} - nop hoc phi {period}"