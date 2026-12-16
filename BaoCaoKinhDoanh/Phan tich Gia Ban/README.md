# Phân tích tình hình tăng giá bán qua các tháng

Trả lời câu hỏi: **tháng rồi có tăng giá bán không, nếu tăng thì tăng nhóm nào, món nào, áp dụng từ ngày nào, doanh thu tăng thêm bao nhiêu.**

**Đầu vào:** file *Sổ chi tiết bán hàng* xuất từ MISA (cùng mẫu `SoBH.xlsx`). Một file có thể chứa 1 hoặc nhiều tháng.
Script đọc cột theo **tên** (Ngày hạch toán, Mã hàng, Tên hàng, ĐVT, Số lượng bán, Đơn giá, Doanh số bán,
Mã đơn vị kinh doanh, Tên thống kê…), nên file có thêm/bớt cột vẫn đọc được.

**Kết quả:** `BaoCao_PhanTichGiaBan.xlsx`

| Sheet | Nội dung |
|---|---|
| Tổng quan | Mỗi tháng: doanh số, số món tăng/giảm giá, % tăng giá bình quân, DT tăng thêm. Kèm **tóm tắt bằng lời** (nhóm nào, món nào, giá cũ → giá mới, từ ngày nào), có thể dán thẳng vào báo cáo |
| Theo nhóm | Theo Tên thống kê từng tháng: doanh số, số món tăng/giảm, % tăng giá bình quân, DT tăng thêm + biểu đồ |
| Món đổi giá | Từng món đổi giá: giá cũ/mới, %, ngày áp dụng, số NH áp dụng, NH chưa đổi (kèm giá), SL, DT, DT tăng thêm |
| Chi tiết theo NH | Cùng nội dung nhưng tách từng nhà hàng (ngày áp dụng ở từng NH) |
| Bảng giá theo tháng | Mỗi món: Đơn giá – SL bán – Doanh số qua từng tháng (giống cách làm tay), ô đỏ/xanh = giá tăng/giảm so với tháng trước |
| Giá giữa các NH | Món có giá khác nhau giữa các nhà hàng (tháng cuối) |
| Giá lẻ trong tháng | Bill lẻ tẻ bán giá khác giá chuẩn, xen kẽ giá chuẩn (vd. Bún tươi 11.000 trong khi giá chuẩn 13.000, Đậu hủ phô mai 36.000 / 39.000). **Không phải đổi giá**, nên kiểm tra nhập giá trên POS |
| Cùng tên khác mã | Món cùng tên nhưng là mã hàng khác, giá khác (vd. Combo nấm 69.000 mã 310400514 / 99.000 mã 310401434 – menu riêng POS007) |
| Ghi chú | File/tháng đã dùng, cách tính |

## Cách tính (tóm tắt)
- So sánh theo **từng món tại từng nhà hàng** (giá có thể khác nhau giữa NH, ví dụ POS007 Ching Hong).
- Giá mỗi ngày = đơn giá bán nhiều nhất trong ngày. Giá lạ chỉ 1 ngày rồi quay lại giá cũ (hoặc chỉ có ở ngày cuối dữ liệu)
  được bỏ qua, trừ khi đó là giá chủ đạo của món trên toàn hệ thống trong tháng. Các bill giá lạ được liệt kê ở sheet *Giá lẻ trong tháng*.
- Pivot làm tay theo Mã hàng + Đơn giá sẽ thấy 2 dòng giá cho các món có bill giá lẻ hoặc cùng tên khác mã; báo cáo tách riêng 2 trường hợp này để không nhầm là tăng/giảm giá.
- **Giá cũ** = giá ngày bán gần nhất trước tháng; **giá mới** = giá ngày bán cuối tháng. Khác nhau ⇒ đổi giá.
  Đổi giá giữa tháng (vd. 06/11) vẫn phát hiện được kể cả khi chỉ có file 1 tháng.
- **DT tăng thêm (thực tế)** = (giá mới − giá cũ) × SL đã bán ở giá mới. **Tác động cả tháng** = (giá mới − giá cũ) × toàn bộ SL tháng.
- **% tăng giá bình quân** = chỉ số giá Paasche: Σ(giá mới × SL) / Σ(giá cũ × SL) − 1, không bị ảnh hưởng do khách gọi món đắt/rẻ nhiều hơn.
- Doanh số nhóm cộng theo Tên thống kê của từng dòng (khớp lọc tay). Món bị gắn 2 nhóm trong cùng tháng thì tính vào nhóm chiếm doanh số lớn nhất khi đếm món đổi giá.
- Đơn giá trong sổ là giá **chưa VAT, trước chiết khấu**.

## Cập nhật hằng tháng
1. Xuất *Sổ chi tiết bán hàng* tháng mới từ MISA, bỏ vào thư mục này (tên tuỳ ý, vd. `SoBH_T12.xlsx`).
   **Giữ lại file tháng trước** để so sánh được giá cuối tháng trước với tháng này (nếu đổi giá đúng ngày 01 thì cần file tháng trước mới thấy).
   Nếu 2 file cùng có một tháng, script lấy file có nhiều dòng hơn cho tháng đó, không cộng trùng.
2. Đóng file Excel, bấm đúp **`PhanTichGiaBan.bat`** (hoặc kéo-thả các file sổ vào file .bat). Báo cáo tự mở.

### Chạy bằng lệnh
```bash
python phan_tich_gia_ban.py                                   # mọi file .xlsx trong thư mục này
python phan_tich_gia_ban.py SoBH_T10.xlsx SoBH_T11.xlsx -o BaoCao_PhanTichGiaBan.xlsx
```
Cần Python 3 và `openpyxl`. Các file tên bắt đầu bằng `BaoCao_` được bỏ qua khi đọc.

## Kết quả kỳ T10 – T11/2026
Báo cáo hiện tại tạo từ `SoBH.xlsx` (T10–T11/2026) trong thư mục này. Đã chạy thử thêm sổ 01–14/12/2026: không đổi giá.
- **T11/2026 có tăng giá**: 8 món đồ uống đóng lon/chai, áp dụng từ **06/11/2026** ở 8/9 nhà hàng (POS007 không đổi). Không có món giảm giá.
  - Nhóm LON, CHAI: Pepsi, 7 Up, Sting dâu, Trà Olong Core, Trà Olong Đào 25.000 → 32.000 (+28%); Aquafina 22.000 → 25.000 (+13,6%).
  - Nhóm LON CHAI SẴN: Pepsi không calo 29.000 → 32.000 (POS007); Soda 25.000 → 32.000.
  - DT tăng thêm thực tế T11 ≈ 22,9 triệu; ≈ 27,3 triệu/tháng nếu lượng bán giữ nguyên (≈ 0,38% doanh số).
- T10/2026: không đổi giá.
- Bill giá lẻ (không phải đổi giá): Bún tươi Thủ Đức 11.000 (10 phần/T10–T11), Đậu hủ phô mai 36.000 (12 phần), Núi bò hoa tuyết 219.000, Bạch tuộc 39.000 (mỗi món 1 bill).
