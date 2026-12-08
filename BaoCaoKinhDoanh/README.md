# Báo cáo tổng thể doanh thu 511 theo nhà hàng

**File báo cáo:** `BaoCao_TongThe_511.xlsx` (tạo tự động từ sheet `511` của `4MFB_Reconcile báo cáo 2026.xlsx`).

| Sheet | Nội dung |
|---|---|
| Tổng quan | KPI, doanh thu từng nhà hàng theo năm, tăng trưởng cùng kỳ, tỷ trọng, lũy kế + biểu đồ |
| Theo tháng | Doanh thu từng nhà hàng qua từng tháng, cộng cả năm |
| Lũy kế | Cộng dồn từ đầu năm và cộng dồn liên tục từ T01/2025 + biểu đồ |
| Tỷ trọng | % đóng góp của từng nhà hàng mỗi tháng + biểu đồ cơ cấu |
| Thức ăn - Nước uống | Cơ cấu thức ăn / nước uống theo nhà hàng |
| Kiểm tra dữ liệu | Các ô sai / cần rà soát trong file gốc |
| Dữ liệu | Bảng phẳng (Năm, Tháng, Nhà hàng, Thức ăn, Nước uống, Tổng) để lọc / Pivot |

## Cập nhật hằng tháng
1. Nhập số tháng mới vào sheet `511` như bình thường (thêm cột tháng, thêm dòng POS mới nếu có).
2. **Đóng file Excel** (cả file nguồn lẫn file báo cáo cũ).
3. Tạo lại báo cáo:

### Trên Windows (bấm đúp)
- Bấm đúp vào **`TaoBaoCao511.bat`**. Báo cáo được tạo và tự mở ra.
- Muốn dùng file nguồn khác thì kéo-thả file Excel đó vào `TaoBaoCao511.bat`.
- Lần đầu cần cài Python từ https://www.python.org/downloads/, nhớ tick **"Add python.exe to PATH"**. Thư viện `openpyxl` sẽ được file .bat tự cài.

### Chạy bằng lệnh
```bash
python3 tao_bao_cao_511.py "4MFB_Reconcile báo cáo 2026.xlsx" BaoCao_TongThe_511.xlsx
```
Cần Python 3 và thư viện `openpyxl` (`pip install openpyxl`).
