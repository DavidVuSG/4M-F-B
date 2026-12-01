# Quy tắc nhập sao kê ACB → MISA

## Danh mục theo POS
| POS | TK ACB | TK Nợ NTTK | TK tiền mặt | TK SmartPay | TK NVK | KH / Khoản mục |
|---|---|---|---|---|---|---|
| POS001 | 317806688 | 11212.P1 | 11112.P1 | 11213.P1 | 6417.P1 | KH_LEP01 / POS001_11 |
| POS002 | 327806688 | 11212.P2 | 11112.P2 | 11213.P2 | 6417.P2 | KH_LEP02 / POS002_11 |
| POS003 | 337806688 | 11212.P3 | 11112.P3 | 11213.P3 | 6417.P3 | KH_LEP03 / POS003_11 |
| POS004 | 347806688 | 11212.P4 | 11112.P4 | 11213.P4 | 6417.P4 | KH_LEP04 / POS004_11 |
| POS005 | 357806688 | 11212.P5 | 11112.P5 | 11213.P5 | 6417.P5 | KH_LEP05 / POS005_11 |
| POS006 | 367806688 | 11212.P6 | 11112.P6 | 11213.P6 | 6417.P6 | KH_LEP06 / POS006_11 |
| POS007 (Chinghong) | 817806688 | **11212.CH** | 11112.P7 | 11213.P7 | 6417.P7 | KH_LEP07 / POS007_11 |
| POS008 | 377806688 | 11212.P8 | 11112.P8 | 11213.P8 | 6417.P8 | KH_LEP08 / POS008_11 |
| POS009 (Vinhomes GP) | 397806688 | 11212.P9 | 11112.P9 | 11213.P9 | 6417.P9 | KH_LEP09 / POS009_11 |

**3 hình thức thanh toán (tên thống nhất):** **CK** = QR → tiền về ACB · **SMP** = cà thẻ Visa/Master/Napas → tiền về SmartPay, SmartPay chuyển về ACB 317806688 · **DTTM** = tiền mặt, POS nộp vào ACB.

## Cách chạy trên máy công ty (Windows, Python 3.13, pandas 2.x)
Thư mục mỗi kỳ (vd `T11.2026\2. Tra soat\Tra soát ngày 11-15.11.2026`) chứa 5 file đúng tên: **KAS, ACB, SMP, SMP_CK, MaThongKe** (.xlsx) + `doi_chieu.py` + 2 file .bat:
- `Chay_DoiChieu.bat` → `KetQua_DoiChieu.xlsx`.
- `Tao_Import.bat` → hỏi Từ ngày / Đến ngày (Enter = kỳ của KAS) → hỏi **số bắt đầu chứng từ** của từng loại → KetQua_DoiChieu + IMPORT_TK / IMPORT_SMP / IMPORT_DTTM.
- File ACB của user có thêm cột **Hình thức, POS, Bill, Ghi chú** (user tự điền). Script dùng cột **Bill** cho dòng CK không ghi mã bill (vd 810.640 ngày 10/11 → P2028843).
- MaThongKe của user là bản v2 đã xoá sheet HuongDan và cột "Mã SMP khác" → script không bắt buộc cột đó.

## MaThongKe_v2 (viết lại 16/11/2026)
File cũ: 1 sheet "MaThongKe" nhiều bảng đặt cạnh nhau (A:G hàng hóa, K:P POS doanh thu, R:T / V:X / Z:AB nhóm combo-THCP-vé buffet, AE:AW POS tiền thu, AY:AZ hình thức TT), cột ẩn, định dạng tới dòng 1.048.555 (~9,6 MB), 3 named range lỗi #REF!.
File mới (~52 KB), mỗi sheet 1 Excel Table: **POS / tblPOS** (Mã POS, Mã đơn vị, Tên POS (KAS), Mã chi nhánh KAS, Mã SmartPay, Mã/Tên KH, STK ACB, Tên TK NH, TK tiền gửi (CK), TK tiền mặt, TK SmartPay, Khoản mục thu, TK doanh thu 5111.Px, TK chiết khấu 52111.Px, TK chi phí voucher 6417.Px) · **TaiKhoanNH** (9 TK POS + 42152157 = 11212.MA, 307806688 = 11212.ONLINE) · **HangSo** (HOS_15, DM0011, SmartPay_00000231, 9800000231, 317806688, 11212.P1, 131, lý do thu/chi) · **HinhThucTT** · **HangHoa** (614 mã, gộp cột Loại combo/THCP, Thuộc mã THCP, Vé buffet tráng miệng).
Điểm dữ liệu user cần kiểm tra: mã thống kê 'COMBO ' (12) khác 'COMBO' (6), 'NẤM ', 'TÚI XÁCH ' có khoảng trắng cuối; 37 tên hàng có khoảng trắng thừa. Macro / VLOOKUP cũ trỏ vào MaThongKe!AE:AT phải sửa nếu dùng file mới.

## 3 file import MISA (quy tắc theo file mẫu 10/11/2026)
{yymm} = năm-tháng của ngày hạch toán (vd 2611), P0x = P01…P09, {n} = số do user nhập số bắt đầu (xem mục "Số chứng từ").

| File / sheet | Lấy dòng nào | Ngày hạch toán = ngày CT | Số CT | Hạch toán |
|---|---|---|---|---|
| IMPORT_TK / NTTK | **Toàn bộ** tiền CK vào trên sao kê ACB (có mã bill và không mã bill), theo **ngày hiệu lực** — tổng mỗi ngày = tổng CK trên sao kê | Ngày hiệu lực (text dd/mm/yyyy) | `NTTK/ACB/P0x/{yymm}/{n}` | Nợ 11212.Px / Có 131 |
| IMPORT_SMP / NTTK (SMP) | Mỗi GD trong SMP_CK của đợt chuyển, theo **Ngay CK** | Ngay CK (date) | `NTTK/SMP/P0x/{yymm}/{n}` — một số cho mỗi Ngay CK | Nợ 11213.Px / Có 131, Nộp vào TK SmartPay_00000231 |
| IMPORT_SMP / CTNB_SMP | Tổng theo POS của đợt Ngay CK (bỏ POS = 0) | Ngay CK | `CTNB/SMP/{yymm}/{nn}` (2 chữ số) | Nợ 11212.P1 / Có 11213.Px, TK đi SmartPay_00000231 → đến 317806688, KM HOS_15, lý do "SmartPay chuyển tiền ngày  dd.mm.yyyy" (2 dấu cách) |
| IMPORT_DTTM / PTTM_MISA | Bill DTTM theo **ngày bán** | Ngày bán | `PT/P0x/{yymm}/{n}` | Nợ 11112.Px / Có '131' (text) |
| IMPORT_DTTM / PCTM_MISA | Dòng nộp tiền mặt trên ACB theo **ngày hiệu lực** | Ngày hiệu lực (text) | `PC/P0x/{yymm}/{n}` | Nợ 11212.Px / Có 11112.Px, KM HOS_15, "POS00x nộp tiền bán hàng ngày {ngày bán}" |

### Số chứng từ (chốt 16/11/2026)
- **Số bắt đầu do USER nhập** vì phụ thuộc số đang có trên MISA. Tiền tố, POSX, key tháng script tự lấy.
- `Tao_Import.bat` hỏi 5 số bắt đầu: NTTK ACB, NTTK SMP, CTNB SMP, PT, PC. Mỗi câu có số gợi ý, **Enter = dùng gợi ý**.
- **Cùng ngày → cùng số cho mọi POS.** Ngày đầu của kỳ = số bắt đầu, mỗi ngày sau +1 (ngày tính theo: hiệu lực với NTTK ACB / PC, Ngay CK với NTTK SMP / CTNB, ngày bán với PT). POS không có dữ liệu ngày nào thì bỏ qua số đó. Sang tháng mới hỏi lại số bắt đầu.
- Số đã dùng lưu ở `SoCT_da_dung.json` trong thư mục kỳ. Lần chạy sau (kể cả ở thư mục kỳ khác cùng thư mục cha) gợi ý = số cuối lần trước + 1; chạy lại cùng kỳ gợi ý đúng số đã dùng. Chưa có lịch sử thì gợi ý theo lịch (ACB / PC: STT ngày T2–T7 trong tháng; PT: ngày bán; CTNB: STT đợt chuyển).
- Chạy không hỏi: `doi_chieu.py --import 11/11/2026 15/11/2026 --so ACB=9,SMP=10,CTNB=8,PT=11,PC=9`.
- Macro VBA `TaoSoChungTu` (sheet SoCT) vẫn dùng được cho file làm tay; quy tắc giống nhau (số bắt đầu + tăng theo ngày hạch toán).
- Còn phải kiểm trên MISA: file mẫu 10/11 có 2 bộ số khác nhau cho PT (/7 và /10) và PC (/7 và /8).

- **NTTK ACB lấy theo sao kê**: sao kê có ngày hiệu lực nào trong khoảng thì lấy ngày đó (kể cả ngày cuối chỉ có một phần — script cảnh báo để lần sau không nhập trùng). Không bỏ dòng nào: user đối chiếu bằng tổng cột "Hình thức = CK" trên file ACB theo ngày hiệu lực (11/11 = 93.877.700, 12/11 = 82.935.669, 13/11 = 91.940.468, 14/11 = 86.910.844 — khớp).
- CK không ghi mã bill: bill lấy theo thứ tự (1) cột **Bill** user điền trong file ACB, (2) bill gợi ý (cùng POS, đúng số tiền, gần giờ đóng bill), (3) "Thu tiền chuyển khoản chưa xác định bill". Vẫn đưa vào NTTK; dòng (2) và (3) liệt kê ở sheet "Can xac nhan". Mẫu 01–09/11 user cũng tự gán bill cho các dòng "CK khong co ma Bill".
- Kiểm 11–14/11: 365 dòng NTTK, bill khớp 100% với cột Bill user tự điền.
- Diễn giải "Thu tiền bán hàng POS00x (ACB) ngày {hiệu lực}" / "Thu tiền bill Pxxxxxxx", lý do "Thu tiền khách hàng (không theo hóa đơn)". CK vào nhầm TK POS khác: Nộp vào TK / TK Nợ / Mã KM / Số CT theo **TK nhận tiền**; Mã đơn vị / Mã đối tượng / Mã thống kê theo **POS của bill**.
- Bill KAS ghi tiền mặt nhưng tiền về CK theo mã bill → đi NTTK ACB, không lập PTTM.
- NVK (voucher thẻ thành viên, Nợ 6417.Px / Có 131, KM DM0011) làm riêng.

## Đối chiếu tiền thu — `doi_chieu.py` (theo POS)
File kết quả: **Tong quan** (kết luận nhanh, bảng POS × ngày ✓ / chờ / số lệch, tổng theo ngày) → **Can xu ly** → **Theo POS** (ngày × POS × CK / SMP / DTTM) → **Chi tiet bill** → **SMP ve ACB** → **Tien chua khop**. Khung POS × hình thức học từ "BÁO CÁO DOANH THU POS" của đồng nghiệp; kiểm 11–12/11 khớp 311/311 bill.

| Hình thức | Nguồn tiền về | Khoá khớp | Cấp đối soát |
|---|---|---|---|
| CK | ACB, dòng tiền vào có mã bill (hoặc cột Bill user điền) | Mã `P\d{7}` (chặn ký tự liền trước/sau, tránh bắt nhầm `ZP2631…`) | Từng bill |
| SMP | Export SMP, cột Mô tả, GD "Thành công" | Mã bill (không phân biệt hoa/thường) | Từng bill |
| SMP về ACB | SMP_CK "Ngay CK" ↔ `SMP THANH TOAN GIAO DICH 9800000231 ddmmyyyy` trên TK 317806688 | Ngày CK | Từng đợt chuyển |
| DTTM | ACB, dòng nộp tiền | POS theo số TK + ngày bán đọc từ nội dung | Tổng tiền mặt KAS của POS/ngày |

- Hình thức bill: có trên SMP theo mã bill → SMP; có trên ACB hoặc KAS ghi CK → CK; còn lại → DTTM.
- KAS không tách thẻ (cột Credit Card/ATM = 0). Voucher thẻ thành viên ở cột "Tiền thẻ VIP" (đã trừ khỏi CK).
- Mã chi nhánh KAS → POS: POS001 = P1, POSL002…POSL006 = P2…P6, CHINGHONG001 = P7, POSL007 = P8, POSL008 = P9. Mã SMP: 4MFB1=P1, 4MFB3=P2, 4MFB6=P3, 4MFB4=P4, 4MPXL=P5, 4MPVT=P6, 4MFB7=P7, 4MFB8=P8, 4MFB9=P9 (SMP_CK có lúc ghi `CN9`).
- SMP chuyển về ACB đúng tổng "Số tiền thực trả" của đợt (không trừ phí). Đợt = GD có Ngày Quyết Toán (~23:15) ngày D → chuyển ngày làm việc kế tiếp (T6, T7, CN dồn sang T2); quá hạn mà ACB chưa có → "QUÁ HẠN".
- Ngày bán = ngày mở bill (ngày trong cột "Giờ vào" nếu có; bill qua đêm KAS ghi "Ngày" = ngày đóng bill).
- Ngày bán trong nội dung nộp tiền có nhiều dạng (`11.11.26`, `1111`, `DT1211`, `121126`, `10/11`); bỏ cặp số có tháng ngoài kỳ.
- Kết quả POS/ngày lấy từ từng bill (chỉ "Đủ" khi không bill nào lệch → tránh bù trừ).
