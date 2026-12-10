# Báo cáo tổng thể doanh thu theo nhà hàng (511 – 521 – DT thuần)

**File báo cáo:** `BaoCao_TongThe_511.xlsx` (tạo tự động từ sheet `511` và `521` của `4MFB_Reconcile báo cáo 2026.xlsx`; giảm trừ 521 năm 2025 bổ sung từ `4MFB_Reconcile báo cáo Tháng 12.2025 _ Hồng.xlsx`).

**DT thuần = Doanh thu 511 − Giảm trừ 521** (Marketing, Nhân sự, Online, hàng trả lại). Đơn vị tính: đồng (VND).

**Nhiều file nguồn:** file chính là `4MFB_Reconcile báo cáo 2026.xlsx`. Các file `*Reconcile*.xlsx` khác trong cùng thư mục được dùng để bổ sung sheet 521 cho những tháng file chính chưa có (hiện là T01–T11/2025). Tháng nào có ở cả hai file thì dùng số file chính và đối chiếu; lệch sẽ báo trong sheet "Kiểm tra dữ liệu". T01–T04/2025 chỉ có số tổng giảm trừ (chưa tách Marketing / Nhân sự) nên xếp vào loại "Chưa tách loại".

| Sheet | Nội dung |
|---|---|
| Tổng quan | 3 hàng KPI (511 / 521 / 511 − 521) và 3 bảng theo nhà hàng xếp chồng: 1. Doanh thu 511 (năm, cùng kỳ, tăng trưởng, tỷ trọng, lũy kế), 2. Giảm trừ 521 (tách Marketing / Nhân sự / Online, % 521/511), 3. DT thuần 511 − 521 (năm trước, cùng kỳ, tăng trưởng) + biểu đồ |
| Theo tháng | Cùng cột tháng, xếp chồng: 1. Doanh thu 511 → 2. Giảm trừ 521 (kèm 521 theo loại) → 3. DT thuần 511 − 521, kèm biểu đồ toàn hệ thống |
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
