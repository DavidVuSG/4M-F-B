# Dự toán nhanh theo ngày – TK 131, TK 511

1. Bỏ sổ chi tiết bán hàng MISA (`So_chi_tiet_ban_hang*.xlsx`) vào thư mục này. Sổ ở thư mục cha cũng được đọc.
   Muốn lấy số cùng kỳ năm ngoái từ sổ thì bỏ thêm sổ có các ngày đó.
2. Mở `ThamSo.xlsx` (ô vàng), sửa rồi lưu và đóng:
   - Sheet `ThamSo`: mỗi dòng 1 ngày cần dự toán; ngày tham chiếu (trống = cùng ngày năm trước); % tăng/giảm từng POS (−10% = giảm 10%).
   - Sheet `SoThamChieu`: số 131 tự nhập cho ngày dự toán. **Có nhập thì ưu tiên hơn sổ**; muốn lấy từ sổ thì xoá ô.
3. Bấm đúp `Chay_DuToan_Nhanh.bat` → mở `BaoCao_DuToan_Nhanh.xlsx` (đóng file cũ trước khi chạy).

Cách tính:
- **131** = số tham chiếu × (1 + %). Số tham chiếu lấy theo thứ tự: số nhập tay → sổ đúng ngày tham chiếu → ước.
- **Ước** (POS không có số) = TB 4 ngày cùng thứ gần nhất × mức tăng giảm của các POS có số ngày đó.
- **511** = 131 ÷ (1 + %VAT) ÷ (1 − %521), tỷ lệ từng POS theo 28 ngày bán gần nhất. **521** = 511 × %521.
- Sheet `Nguon` ghi mỗi ô lấy số từ đâu.

Số đang điền sẵn (31/12/2026 – 03/01/2027): POS001–006 là 131 thực tế cùng ngày năm ngoái;
**POS007–009 là số ước**, không phải thực tế.
