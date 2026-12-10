# Báo cáo tổng thể doanh thu theo nhà hàng (511 – 521 – DT thuần)

**File báo cáo:** `BaoCao_TongThe_511.xlsx` (tạo tự động từ sheet `511` và `521` của `4MFB_Reconcile báo cáo 2026.xlsx`).

**DT thuần = Doanh thu 511 − Giảm trừ 521** (Marketing, Nhân sự, Online, hàng trả lại). Sheet 521 chỉ có số từ T12/2025, nên DT thuần chỉ tính từ tháng đó. Đơn vị tính: đồng (VND).

| Sheet | Nội dung |
|---|---|
| Tổng quan | KPI 511 và 521; bảng 1: doanh thu 511 theo nhà hàng (năm, cùng kỳ, tỷ trọng, lũy kế); bảng 2: 511 − 521 = DT thuần năm hiện tại + biểu đồ |
| Theo tháng | Doanh thu 511 từng nhà hàng qua từng tháng, cộng cả năm |
| 521 theo tháng | Giảm trừ 521 từng nhà hàng qua từng tháng + giảm trừ theo loại (Marketing / Nhân sự / Online) |
| DT thuần theo tháng | 511 − 521 từng nhà hàng qua từng tháng + biểu đồ 511 / 521 / DT thuần |
| % Giảm trừ | Tỷ lệ 521 / 511 từng nhà hàng mỗi tháng (tô đỏ ≥ 10%, vàng 6–10%) |
| Lũy kế | Cộng dồn từ đầu năm và cộng dồn liên tục từ T01/2025 + biểu đồ |
| Tỷ trọng | % đóng góp của từng nhà hàng mỗi tháng + biểu đồ cơ cấu |
| Thức ăn - Nước uống | Cơ cấu thức ăn / nước uống theo nhà hàng |
| Kiểm tra dữ liệu | Các ô sai / cần rà soát trong sheet 511 và 521 của file gốc |
| Dữ liệu | Bảng phẳng (Năm, Tháng, Nhà hàng, Thức ăn, Nước uống, 511, 521 theo loại, DT thuần) để lọc / Pivot |

## Cập nhật hằng tháng
1. Nhập số tháng mới vào sheet `511` và `521` như bình thường (thêm cột tháng, thêm cột/dòng POS mới nếu có). Sheet 521 chỉ cần giữ đúng mẫu: dòng tiêu đề `Tháng N`, dòng dưới là `POS1`/`POS001`… và cột `TỔNG`.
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
