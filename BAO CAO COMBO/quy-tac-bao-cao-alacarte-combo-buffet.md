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

## Sheet MonDiKem_0d
- Món **0đ** trên SoVT (phiếu xuất dạng `.1`) **không có trong sheet Report Combo Buffet**. Report giữ nguyên.
- Món có đơn giá đã nằm trong sheet Alacarte nên không đưa vào đây.
- Bố cục y như Report: mỗi POS có 2 cột (Số lượng bán, Giá trị), dòng cha tô vàng, cuối nhóm có "Tổng cộng món ăn".
  - **I.** Món 0đ đi kèm Alacarte, THCP là chính nó: lẩu đi kèm LẨU / NGƯỜI, gạo, hấp hương... Chỉ có số lượng.
  - **II.** Món 0đ có THCP là chính nó nằm trong đơn Combo/Buffet. Dòng nhóm là combo của đơn; giá trị combo xem ở Report.
    - Đơn được tìm theo số chứng từ SoBH ghi trong Diễn giải SoVT (`... của chứng từ P1029417`). Không có thì theo phiếu xuất gốc `PXK...`.
    - Đơn có `311200206 LẨU / NGƯỜI` thì nồi lẩu 0đ tính cho mục I.
  - **III.** Mã khuyến mãi / quà tặng **có giá** trên SoBH, kèm món tặng 0đ ở phiếu `.1`. Xử lý giống combo:
    - Dòng cha là mã KM (vd 999901385 BÒ TƯƠI CAM LỘ - Phiếu quà tặng), lấy SL bán và Giá trị từ SoBH.
    - Dòng con là món tặng (vd 310101619 NẠC CỔ BÒ SỐT MẬT DỪA NƯỚC), lấy SL từ SoVT.
- Mã combo/buffet tự xuất 0đ (vé tặng) chỉ được đếm ở KiemTra.
- Cấu hình ở đầu file: `LOAI_MON_CHINH`, `DI_KEM_ALACARTE`.

## Sheet KiemTra
- Đối chiếu tổng doanh số SoBH vs Alacarte.
- Mã cha mới chưa khai `Loại THCP` (kèm Master gợi ý) → bổ sung DanhMuc rồi chạy lại.
- Nhóm có bán mà không có món con / có món con mà không có dòng bán.
- Tổng từng mục I–III và đối chiếu: Tổng SL dòng 0đ trên SoVT = món con trên Report + MonDiKem_0d + mã combo tự xuất 0đ.
- THCP phiếu quà tặng / KM (vd 999901385, 999901691) không đưa vào Combo/Buffet.
