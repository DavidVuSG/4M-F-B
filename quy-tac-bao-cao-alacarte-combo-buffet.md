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

## Sheet KiemTra
- Đối chiếu tổng doanh số SoBH vs Alacarte.
- Mã cha mới chưa khai `Loại THCP` (kèm Master gợi ý) → bổ sung DanhMuc rồi chạy lại.
- Nhóm có bán mà không có món con / có món con mà không có dòng bán.
- THCP phiếu quà tặng / KM (vd 999901385, 999901691) không đưa vào Combo/Buffet.
