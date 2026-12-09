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
- Món **0đ** trên SoVT (phiếu xuất `.1`) **không có trong Report Combo Buffet**. Món có đơn giá đã nằm ở sheet Alacarte nên không đưa vào.
- Bố cục y như Report: mỗi POS có 2 cột Số lượng bán + Giá trị, dòng cha tô vàng, cuối nhóm có "Tổng cộng món ăn".
  - **I. Món 0đ đi kèm Alacarte:** THCP là chính nó, đơn không có combo. Gồm lẩu đi kèm LẨU / NGƯỜI, gạo, hấp hương... Chỉ có số lượng.
  - **II. Mã khuyến mãi / quà tặng có giá + món tặng 0đ:** xử lý giống combo.
    - Dòng cha là mã KM trên SoBH, lấy SL và Giá trị (vd 999901385 BÒ TƯƠI CAM LỘ - Phiếu quà tặng).
    - Dòng con là món tặng ở phiếu `.1` (vd 310101619 NẠC CỔ BÒ SỐT MẬT DỪA NƯỚC).

## Món 0đ THCP là chính nó nhưng xuất trong đơn combo
- Ví dụ: đơn COMBO HẢI VỊ, các món khác có THCP = COMBO HẢI VỊ, riêng HẤP HƯƠNG lại ghi THCP = HẤP HƯƠNG.
- Đơn được tìm theo số chứng từ SoBH ghi trong Diễn giải SoVT (`... của chứng từ P1029417`). Đơn có `LẨU / NGƯỜI` thì nồi lẩu 0đ thuộc mục I.
- Mặc định: không đưa vào báo cáo, chỉ đếm ở KiemTra. Report giữ y bản cũ.
- Chạy `python bao_cao_combo_buffet.py --gop-mon-0d` để gộp các món này vào Report, dưới combo của đơn (ô vàng, có ghi chú). File ra có đuôi `_GopMon0d`.

## Sheet KiemTra
- Đối chiếu tổng doanh số SoBH vs Alacarte.
- Mã cha mới chưa khai `Loại THCP` (kèm Master gợi ý) → bổ sung DanhMuc rồi chạy lại.
- Nhóm có bán mà không có món con / có món con mà không có dòng bán.
- Tổng từng mục I–III và đối chiếu: Tổng SL dòng 0đ trên SoVT = món con trên Report + MonDiKem_0d + mã combo tự xuất 0đ.
- THCP phiếu quà tặng / KM (vd 999901385, 999901691) không đưa vào Combo/Buffet.
