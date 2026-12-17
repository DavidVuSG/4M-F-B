# Dự toán doanh thu – tiền thu 131 (tháng & năm)

Hai script Python, cùng thư mục này:

| Script | Bấm đúp | Kết quả | Tham số user nhập |
|---|---|---|---|
| `du_toan_doanh_thu.py` – theo dõi theo ngày + dự toán **cả tháng** | `Chay_DuToan.bat` | `BaoCao_DuToan_DoanhThu.xlsx` | `ThamSo_DuToan.xlsx` |
| `du_toan_nam.py` – dự toán **cả năm sau** (vd 2027) theo tháng | `Chay_DuToan_Nam.bat` | `BaoCao_DuToan_Nam.xlsx` | `ThamSo_DuToan_Nam.xlsx` |

Chỉ tiêu: **TR** = 5111 − 521 (chiết khấu, trả lại, giảm giá); **131** = TR + VAT (= "Tổng thanh toán" MISA);
**Tiền thu** = tiền về 131 qua Tiền mặt (1111), CK ACB, SMP (thẻ).

Cần Python 3 + `pandas`, `openpyxl` (`pip install pandas openpyxl`).

---

## 1. Dữ liệu cần chuẩn bị

Tất cả để **trong thư mục `Du Toan DOANH THU`** (trừ file 511 ở `BaoCaoKinhDoanh`). Xuất từ MISA ra Excel, giữ nguyên mẫu, **không sửa tên cột**.

| # | File (tên phải bắt đầu như sau) | Xuất từ MISA | Kỳ cần | Dùng cho | Bắt buộc? |
|---|---|---|---|---|---|
| 1 | `So_chi_tiet_ban_hang.xlsx` | Bán hàng → Sổ chi tiết bán hàng | Tháng đang chạy, từ ngày 1 tới ngày gần nhất | Tháng (số thực tế) | **Có** |
| 2 | `So_chi_tiet_ban_hang*.xlsx` khác, vd `So_chi_tiet_ban_hang (19).xlsx` | như #1 | **≥ 2 tháng trước** (đang có T10–T11/2026) | Tháng (TB 4 tuần cùng thứ, phát hiện ngày sự kiện); Năm (hệ số thứ) | Nên có |
| 3 | `So_tien_gui_ngan_hang*.xlsx` | Ngân hàng → Sổ tiền gửi ngân hàng | Từ đầu năm tới ngày gần nhất (tối thiểu 8 tuần) | Tiền thu CK ACB, SMP | Không có thì bỏ phần tiền thu |
| 4 | `So_ke_toan_chi_tiet_quy_tien_mat*.xlsx` | Quỹ → Sổ kế toán chi tiết quỹ tiền mặt (TK 1111) | như #3 | Tiền thu tiền mặt | như #3 |
| 5 | `../BaoCaoKinhDoanh/BaoCao_TongThe_511.xlsx`, sheet `Dữ liệu` | Không xuất MISA – tạo bằng `BaoCaoKinhDoanh/TaoBaoCao511.bat` từ `4MFB_Reconcile báo cáo 2026.xlsx` | Từ T01/2025 tới tháng gần nhất đã khoá | Năm | **Có** (cho dự toán năm) |

### Cột bắt buộc trong từng file (dòng tiêu đề nằm trong 15 dòng đầu, có ô "Ngày hạch toán")

- **Sổ chi tiết bán hàng:** `Ngày hạch toán`, `Số chứng từ`, `Mã đơn vị kinh doanh` (POS001…), `Tên đơn vị kinh doanh`, `Tên thống kê`,
  `Doanh số bán`, `Chiết khấu`, `Giá trị trả lại`, `Giá trị giảm giá`, `Thuế GTGT`, `Tổng thanh toán`.
- **Sổ tiền gửi:** `Ngày hạch toán`, `Số chứng từ` (dạng `NTTK/ACB/...`, `NTTK/SMP/...`), `Diễn giải` (có mã `POS0xx`), `TK đối ứng` (131…), `Thu`.
- **Sổ quỹ tiền mặt:** `Ngày hạch toán`, `Diễn giải` (có mã `POS0xx`), `TK đối ứng` (131…), `Số phát sinh` (cột Nợ = thu).
- **BaoCao_TongThe_511.xlsx / Dữ liệu:** `Năm`, `Tháng`, `Mã`, `Nhà hàng`, `Doanh thu 511`, `Giảm trừ 521`.

Lưu ý:
- Nhiều file sổ bán hàng trùng ngày → script lấy file có ngày cuối mới nhất. Upload thêm file cứ để chung thư mục.
- Dòng tiền không có mã `POS0xx` trong Diễn giải sẽ không chia được cho POS.
- Ngày tiền về: tiền mặt, SMP về trong ngày bán; CK ACB thứ 7 về 50% trong ngày, còn lại + chủ nhật dồn sang thứ 2.
  Chưa tính ngày nghỉ lễ ngân hàng (1/1, Tết).

---

## 2. Chạy hằng ngày – dự toán tháng

1. Xuất lại **Sổ chi tiết bán hàng** tháng đang chạy → ghi đè `So_chi_tiet_ban_hang.xlsx`.
2. (Nếu theo dõi tiền thu) xuất lại **Sổ tiền gửi** và **Sổ quỹ tiền mặt** → ghi đè 2 file #3, #4.
3. Mở `ThamSo_DuToan.xlsx`, sửa ô nền vàng nếu cần (mục 4).
4. Bấm đúp `Chay_DuToan.bat` (khoảng 40 giây) → mở `BaoCao_DuToan_DoanhThu.xlsx`.

Sheet kết quả: `Tong quan`, `Thu tien 131`, `Theo ngay` (dòng vàng = dự toán), `Theo POS`, `Theo nhom hang`,
`Lich su & backtest`, `Doi chieu` (so với dòng "Tổng cộng" MISA – phải lệch 0).

**Sang tháng mới:** đổi tên sổ tháng cũ thành `So_chi_tiet_ban_hang (thang MM).xlsx` để làm lịch sử,
**xoá `ThamSo_DuToan.xlsx`** (script tự tạo mẫu mới đúng ngày của tháng – nếu không xoá, tham số tháng cũ vẫn áp vào tháng mới).

## 3. Dự toán năm

1. Cập nhật `BaoCaoKinhDoanh/BaoCao_TongThe_511.xlsx` (bấm `BaoCaoKinhDoanh/TaoBaoCao511.bat` sau khi nhập số tháng mới vào file Reconcile).
2. Chạy dự toán tháng trước (mục 2) – nếu tháng đang chạy chưa có trong file 511, script năm lấy số dự toán tháng từ `BaoCao_DuToan_DoanhThu.xlsx`.
3. Sửa `ThamSo_DuToan_Nam.xlsx` nếu cần (mục 4) → bấm `Chay_DuToan_Nam.bat`.

Sheet kết quả: `Tong quan`, `Theo thang`, `Theo POS` (511 từng cửa hàng × tháng), `POS_TK131` (từng cửa hàng × tháng: 131 phát sinh, thu tiền mặt / CK ACB / SMP, tổng thu, 131 còn lại; cần sổ tiền gửi + sổ quỹ), `Phan tich`.

Năm dự toán = năm sau năm có số liệu cuối. ⚠ Chạy vào tháng 1 (khi báo cáo tháng đã là T01) script sẽ hiểu sang năm kế tiếp – kiểm tra tiêu đề báo cáo.

## 4. Tham số (ô nền vàng; gõ `10%` hay `10` đều là 10%; để trống = mặc định)

**`ThamSo_DuToan.xlsx` (tháng)**
- `Chung`: tăng trưởng chung, kế hoạch TR tháng, số tuần lịch sử lấy TB (mặc định 4), kịch bản + xác suất (mặc định Thấp −5% 25%, Cơ sở 0% 50%, Cao +10% 25%; tối đa 5).
- `TheoNgay`: tăng trưởng riêng từng ngày (Noel, 31/12, ngày mưa…).
- `TheoPOS`: tăng trưởng riêng từng POS, % chiết khấu dự kiến.

**`ThamSo_DuToan_Nam.xlsx` (năm)**
- `Chung`: VAT (đang 8% – sửa 10% nếu năm sau không còn giảm thuế), số tháng lấy mức nền (6), % 521 chung, kế hoạch TR năm, kịch bản.
- `TheoThang`: tăng trưởng thêm từng tháng (vd tăng giá bán).
- `TheoPOS`: tăng trưởng, % 521, tháng đóng cửa.
- `CuaHangMoi`: tên, tháng khai trương, doanh thu ổn định/tháng (tháng khai trương tính 50%).

## 5. Phương pháp (tóm tắt)

- **Tháng:** 5111 mỗi ngày còn lại từng POS = TB 4 ngày cùng thứ gần nhất (bỏ ngày sự kiện: doanh số chuỗi > 1,4 lần trung vị cùng thứ) × các hệ số tăng trưởng;
  521, VAT theo tỷ lệ lũy kế tháng từng POS; 131 = 5111 − 521 + VAT. Backtest T10–T11: sai số cả tháng ~3,7%.
  Ngày sự kiện (20/10, 24/11…) **không** nằm trong dự toán cơ sở → nhập ở sheet `TheoNgay`.
- **Năm:** mức nền 6 tháng gần nhất từng POS (bỏ yếu tố mùa vụ) × hệ số mùa vụ tháng × ngày quy đổi (T7/CN ≈ 1,6) × tăng trưởng; không ngoại suy xu hướng. Backtest 6 tháng ~7,6%.
- **Tiền thu:** 131 × tỷ lệ thu từng kênh từng POS (tháng: 8 tuần gần nhất; năm: 6 tháng) rồi dời theo ngày tiền về.
