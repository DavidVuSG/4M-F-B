# Quy tắc báo cáo Alacarte + Combo & Buffet (script Python)

Script: `bao_cao_combo_buffet.py` (+ `chay_bao_cao_combo_buffet.bat`). Đặt chung thư mục với `*SoBH*.xlsx`, `*SoVT*.xlsx`, `DanhMuc_BHXK.xlsx` (dùng chung với script BHXK). Kết quả: `BaoCao_Alacarte_ComboBuffet_T<MM.YYYY>.xlsx`.

## Alacarte
- Nguồn: MISA Sổ chi tiết bán hàng (SoBH), chỉ dòng **Đơn giá > 0**.
- Gom theo POS (Mã đơn vị kinh doanh) + Mã thống kê + Mã hàng → Số lượng bán, Doanh số bán.
- Tên hàng ưu tiên tên trong DanhMuc (tên KAS), không có thì lấy tên MISA.

## Combo & Buffet
- **Mã cha** = mã có `Loại THCP` trong DanhMuc, hoặc Mã thống kê BUFFET/COMBO trên SoBH, hoặc mã THCP trên SoVT có món con và tên chứa COMBO/BUFFET/VÉ/SET.
- **Nhóm** = cột `Master` trong DanhMuc; mã cha không có Master thì tự làm Master.
- **Dòng cha**: SL bán + Giá trị lấy từ SoBH (đơn giá > 0), theo từng POS.
- **Dòng con**: SoVT (Xuất kho bán hàng), Mã đối tượng THCP thuộc nhóm, Mã hàng ≠ Mã THCP (dòng 0đ đi kèm); gom theo Mã hàng.
- **Món 0đ gắn theo chứng từ** (mới): dòng SoVT 0đ không có THCP là mã cha có bán — gồm món "THCP là chính nó" (gạo, hấp hương...), THCP tặng kèm không có dòng bán (999901709 PANNA COTTA - Tặng khi dùng combo), hàng tặng/KM (999901691, 999901385...) — được lần theo số chứng từ SoBH ghi trong Diễn giải SoVT (`Xuất kho bán COMBO, BUFFET của chứng từ P1029417`; không có thì theo phiếu xuất gốc `PXK...` bỏ đuôi `.1`).
  - Đơn có combo/buffet **món chính** (Loại THCP = THCP/THCP_A) → gắn vào nhóm đó; vé buffet tráng miệng / set panna (Loại Vé Buffet / Panna) chỉ nhận món vốn có trong nhóm.
  - Đơn có bán `311200206 LẨU / NGƯỜI` → nồi lẩu 0đ (tên bắt đầu "LẨU") là của Alacarte, không gắn combo.
  - Đơn có nhiều nhóm combo → ưu tiên combo món chính, rồi nhóm vốn có món đó, rồi nhóm doanh số lớn nhất.
  - Gộp vào dòng con cùng mã; ô Mã/Tên tô vàng + ghi chú số lượng gắn theo chứng từ.
  - Mã combo món chính tự xuất 0đ (vd BUFFET 349K - Mua 1 tặng 1) không tính là món con.
  - Cấu hình đầu file: `LOAI_MON_CHINH`, `DI_KEM_ALACARTE`, `GAN_HANG_TANG_VAO_COMBO` (False = hàng tặng/KM để ở KiemTra).
- Mỗi nhóm kết thúc bằng dòng "Tổng cộng món ăn" (SUM các dòng con). Nhóm sắp theo tên Master (A→Z tiếng Việt).
- Khác file T10 cũ: SL dòng cha trước đây = tổng SL xuất theo THCP (gồm cả món con); nay = SL bán thực tế trên SoBH.

## Sheet Alacarte_0d_DiKem (mới)
- Món 0đ "THCP là chính nó" trong đơn **không** có combo món chính: lẩu đi kèm LẨU / NGƯỜI, gạo / hấp hương đi kèm món hấp Alacarte. Gom theo POS + Mã thống kê + Mã hàng (chỉ số lượng, doanh số = 0).

## Sheet KiemTra
- Đối chiếu tổng doanh số SoBH vs Alacarte.
- Mã cha mới chưa khai `Loại THCP` (kèm Master gợi ý) → bổ sung DanhMuc rồi chạy lại.
- Nhóm có bán mà không có món con / có món con mà không có dòng bán.
- Tổng món 0đ gắn theo chứng từ, số dòng trong đơn nhiều nhóm combo, tổng món 0đ đi kèm Alacarte.
- THCP phiếu quà tặng / KM (vd 999901385, 999901691) **ngoài đơn combo** không đưa vào Combo/Buffet.
