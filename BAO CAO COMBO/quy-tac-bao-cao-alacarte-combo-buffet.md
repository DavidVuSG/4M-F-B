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
- Mỗi nhóm kết thúc bằng dòng "Tổng cộng món ăn" (SUM các dòng con). Nhóm sắp theo tên Master (A→Z tiếng Việt).
- Khác file T10 cũ: SL dòng cha trước đây = tổng SL xuất theo THCP (gồm cả món con); nay = SL bán thực tế trên SoBH.

## Sheet SoVT_NgoaiReport
- Liệt kê **mọi mã trên SoVT (Xuất kho bán hàng) không đưa vào sheet Report Combo Buffet**. Sheet Report Combo Buffet giữ nguyên, không đổi.
- Bố cục giống Report: mỗi POS một cột số lượng, có Tổng SL. Các mục:
  - **I.** Món 0đ có THCP là chính nó, trong đơn không có combo/buffet món chính: lẩu đi kèm LẨU / NGƯỜI, gạo, hấp hương...
  - **II.** Món 0đ có THCP là chính nó, trong đơn có combo/buffet món chính (Loại THCP = THCP/THCP_A). Xếp theo combo của đơn để tham khảo, không cộng vào Report.
    - Tìm đơn theo số chứng từ SoBH ghi trong Diễn giải SoVT (`... của chứng từ P1029417`). Không có thì theo phiếu xuất gốc `PXK...` (bỏ đuôi `.1`).
    - Đơn có `311200206 LẨU / NGƯỜI` thì nồi lẩu 0đ tính cho mục I.
  - **III.** Hàng tặng / KM 0đ (THCP phiếu quà tặng, KM, hàng tặng), xếp theo THCP.
  - **IV.** Chính mã combo/buffet tự xuất 0đ (vé buffet tặng...).
  - **V.** Món có giá bán (Alacarte): số lượng xuất kho; doanh số xem sheet Alacarte.
  - **VI.** Dòng không có Mã đối tượng THCP (khăn lạnh...).
- Cấu hình ở đầu file: `LOAI_MON_CHINH`, `DI_KEM_ALACARTE`.

## Sheet KiemTra
- Đối chiếu tổng doanh số SoBH vs Alacarte.
- Mã cha mới chưa khai `Loại THCP` (kèm Master gợi ý) → bổ sung DanhMuc rồi chạy lại.
- Nhóm có bán mà không có món con / có món con mà không có dòng bán.
- Tổng từng mục I–VI và đối chiếu: Tổng SL xuất kho SoVT = SL món con trên Report + SoVT_NgoaiReport.
- THCP phiếu quà tặng / KM (vd 999901385, 999901691) không đưa vào Combo/Buffet.
