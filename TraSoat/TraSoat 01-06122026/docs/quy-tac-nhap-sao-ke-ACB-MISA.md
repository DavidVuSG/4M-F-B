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

**3 hình thức thanh toán (tên thống nhất):** **CK** = QR → tiền về ACB · **SMP** = cà thẻ Visa/Master/Napas → tiền về SmartPay, SmartPay chuyển về ACB 317806688 · **DTTM** = tiền mặt, POS cộng dồn theo ngày rồi nộp vào ACB. Ngoài ra bill **Free** (Test, R&D, KOC) không thu tiền — user tự ghi chú trên KAS khi cần, không cần theo dõi kỹ.

## NGUYÊN TẮC GHI NHẬN TIỀN THU (chốt 02/12/2026)
**SMP và DTTM bản chất y chang nhau**: thu tiền khách qua 1 TK trung gian rồi mới chuyển về ACB → **2 phiếu**. Phiếu **thu khách (Có 131) theo NGÀY BÁN** (= ngày KAS); phiếu **chuyển về ACB theo ngày tiền vào ACB**. CK tiền vào thẳng ACB → 1 phiếu theo ngày hiệu lực.

| Hình thức | Thu khách (Có 131) – **ngày bán** | TK trung gian | Chuyển về ACB – **ngày tiền vào** |
|---|---|---|---|
| DTTM | **PTTM** Nợ 11112.Px — tiền mặt KAS | 11112.Px (tiền mặt POS chưa nộp) | **PCTM** Nợ 11212.Px / Có 11112.Px — ACB Hình thức DTTM, ngày hiệu lực |
| SMP | **NTTK SMP** Nợ 11213.Px — **SMP.xlsx** (GD Thành công, Số tiền thực trả) | 11213.Px (tiền cà thẻ SmartPay còn giữ) | **CTNB SMP** Nợ 11212.P1 / Có 11213.Px — **SMP_CK.xlsx**, Ngày CK |
| CK | **NTTK ACB** Nợ 11212.Px — ACB Hình thức CK, **ngày hiệu lực** | — | — |

- Ngày bán của GD cà thẻ = ngày cà thẻ; **cà trước 6h sáng → hôm trước** (bill qua đêm, giống PTTM theo ngày mở bill). Kiểm T11/2026: khớp ngày bán KAS **1.592/1.592** GD.
- Kiểm: NTTK/SMP user nhập tay 01–08/11 = tổng SMP.xlsx theo ngày bán, **khớp 100% từng ngày** (01/11 = 115.991.818 … 08/11 = 126.181.200).
- Số tiền NTTK SMP lấy theo **tiền thực cà thẻ** (để 11213 về 0 khi SmartPay chuyển hết), có thể lệch tổng bill KAS (T11: 15/30 ngày khớp, cả tháng SMP > KAS ~23,2 tr: cà 2 lần, Mô tả sai mã bill, KAS ghi CK/TM mà khách cà thẻ…) → xử lý ở bước đối trừ bill.
- Số dư 11112 / 11213 phải về ~0 sau 1–2 ngày; treo lâu = ngày có vấn đề.
- **Cần sửa trên MISA**: NTTK/SMP từ 09/11/2026 đang ghi theo Ngày CK (cùng ngày CTNB, vài ngày 2 số: 18/11 /15 + /19…) → xoá NTTK/SMP (đối ứng 131) từ 09/11, xuất lại sổ tiền gửi, chạy lại import kỳ 09–30/11. CTNB SMP giữ nguyên.

## Cách chạy trên máy công ty (Windows, Python 3.13, pandas 2.x)
Cấu trúc thư mục của user (T11.2026):
- `1. Sao ke\ACB\` — 9 file sao kê ACB (tên gốc `<STK>_SAOKE_TK_<tu>-<den>.xlsx`) + **bản chép** MaThongKe.xlsx + `gop_saoke.py` + `Gop_SaoKe.bat` → ra **ACB.xlsx** (tích luỹ cả tháng).
- `1. Sao ke\SMP\` — file mail SmartPay (tên trên máy user: `SMARTNET_9800000231_HOTPOT RESKI_Thanh toan dd.mm.yyyy.xlsx`, có dấu cách) + bản chép MaThongKe.xlsx + `gop_smpck.py` + `Gop_SMPCK.bat` → ra **SMP_CK.xlsx** (tích luỹ cả tháng).
- `2. Tra soat\Tra soát ngày …\` — KAS, ACB, SMP, SMP_CK, MaThongKe (.xlsx) + script đối soát + import.

Thứ tự mỗi kỳ:
1. `Gop_SaoKe.bat` → ACB.xlsx; điền cột Bill dòng tô vàng **trong file ở `1. Sao ke\ACB`** (chạy lại chỉ giữ chỉnh sửa trong file nằm cạnh script).
2. `Gop_SMPCK.bat` → SMP_CK.xlsx.
3. Chép ACB.xlsx, SMP_CK.xlsx (+ KAS, SMP xuất từ portal) sang thư mục tra soát → chạy đối soát.
4. Chạy import → hỏi Từ ngày / Đến ngày → hỏi **số bắt đầu chứng từ** → IMPORT_TK / IMPORT_SMP / IMPORT_DTTM + KiemTra_Import.
5. Trên MISA: import phiếu thu (1 dòng tổng / phiếu) rồi **đối trừ chứng từ bằng tay** (khách KH_LEPxx, TK 131: NTTK/…, PT/… ↔ bill bán hàng Pxxxxxxx từ import BHXK).

- File KAS nên phủ tới ngày cuối của sao kê.
- MaThongKe sửa thì cập nhật cả các bản chép.
- File ACB.xlsx có cột **Hình thức, POS, Bill, Ghi chú**; script ưu tiên cột Hình thức user điền (CK / DTTM / SMP) và cột Bill cho dòng CK không ghi mã bill.
- MaThongKe của user là bản v2 đã xoá sheet HuongDan và cột "Mã SMP khác" → script không bắt buộc cột đó.
- Mục đích đối chiếu: mỗi bill KAS đã bán → đã thu tiền chưa (đủ / thiếu / 0đ). Bill Free: user ghi chú trên KAS nếu cần (vd "KOC").

### `gop_saoke.py` (18/11/2026, file riêng)
- Đọc mọi file `*SAOKE*.xlsx` trong thư mục chạy hoặc thư mục con `SaoKe`; STK lấy từ dòng "Số tài khoản" đầu sao kê; dữ liệu từ dòng sau tiêu đề "Ngày hiệu lực".
- Kiểm tổng gửi / tổng rút từng file với dòng tổng đầu sao kê; báo TK trong MaThongKe bị thiếu sao kê; bỏ dòng trùng (cùng STK + Số GD).
- Hình thức / POS / Bill / Ghi chú: chép y logic VBA (rút: CTNB / FACEBOOK / TIKTOK / Phí ngân hàng / CHI KHAC; gửi: SMP / CK có mã bill / DTTM (từ khoá NOP, DTHU, DTTM, DT+số…, ghi "Ca x") / CK không mã bill). Ghi chú: nhiều mã bill, bill khác POS, trùng bill. STK → POS lấy từ MaThongKe.xlsx sheet POS.
- Nếu thư mục đã có ACB.xlsx: dòng đã có (cùng STK + Số GD) giữ nguyên 4 cột user đã sửa; chỉ dòng mới điền tự động (tô xanh cột Hình thức). Dòng CK không mã bill chưa điền Bill tô vàng.
- Ghi đúng dạng cũ: dòng 1 SUBTOTAL, dòng 2 tiêu đề, dữ liệu từ dòng 3, sắp theo STK rồi Số GD.

### `gop_smpck.py` (18/11/2026, file riêng)
- Đọc mọi file `.xlsx` có tên chứa `SMARTNET` hoặc `Thanh toan` / `Thanh_toan`. Sheet "Chi tiết GD" (dữ liệu), sheet "Total" (Ngày thanh toán, Số tiền SmartNet thanh toán, Phí dịch vụ). Ngày chuyển khoản = "Ngày thanh toán" sheet Total. Bỏ dòng trùng theo "Mã giao dịch thanh toán".
- Kiểm tổng thực trả và phí từng file với sheet Total; báo ngày T2–T6 không có file.
- Cột ra (sheet SMARTPAY): **Mã POS | Mã bill | Ngày chuyển khoản | Ngày phát sinh giao dịch | Mô tả | Số tiền đơn hàng | Số tiền thực trả | Phí dịch vụ | Ghi chú** + 2 cột cuối **Mã chi nhánh, Ngay CK (text dd.mm.yyyy)** (script đọc → không xoá, không đổi tên).
- Mã bill = `P\d{7}` trong Mô tả; user sửa tay cột Mã bill khi Mô tả gõ sai (vd Mô tả p3951629 → Mã bill P3051629); script đọc **Mã bill trước**, không có mới lấy Mô tả.
- **Ngay CK = ngày trên file mail SmartPay** (ngày thanh toán sheet Total), kể cả khi tiền về ACB ngày khác (vd mail 14/11, tiền về ACB 16/11) → CTNB SMP ghi theo Ngay CK; khớp dòng SMP THANH TOAN trên ACB theo **số tiền** (trong 5 ngày).
- SMP_CK: cột "Ngày phát sinh giao dịch" có ô bị Excel đảo ngày/tháng → **không dùng để khớp**; khớp GD cà thẻ ↔ SMP_CK theo **mã bill + số tiền** (T11: 1.586/1.592).

## MaThongKe_v2 (viết lại 16/11/2026)
File mới (~52 KB), mỗi sheet 1 Excel Table: **POS / tblPOS** (Mã POS, Mã đơn vị, Tên POS (KAS), Mã chi nhánh KAS, Mã SmartPay, Mã/Tên KH, STK ACB, Tên TK NH, TK tiền gửi (CK), TK tiền mặt, TK SmartPay, Khoản mục thu, TK doanh thu 5111.Px, TK chiết khấu 52111.Px, TK chi phí voucher 6417.Px) · **TaiKhoanNH** (9 TK POS + 42152157 = 11212.MA, 307806688 = 11212.ONLINE) · **HangSo** (HOS_15, DM0011, SmartPay_00000231, 9800000231, 317806688, 11212.P1, 131, lý do thu/chi) · **HinhThucTT** · **HangHoa** (614 mã).
Điểm dữ liệu user cần kiểm tra: mã thống kê 'COMBO ' (12) khác 'COMBO' (6), 'NẤM ', 'TÚI XÁCH ' có khoảng trắng cuối; 37 tên hàng có khoảng trắng thừa.

## Import MISA — `tao_import_doanh_thu.py` (bản đang dùng, sửa SMP 02/12/2026)
Dùng cùng `doi_soat_doanh_thu.py` và các hàm chung trong `tao_import.py` (mẫu cột, số chứng từ, sổ MISA, file kiểm tra). Cần: KAS, ACB, SMP, **SMP_CK**, MaThongKe (+ So_tien_gui_ngan_hang*, So_nhat_ky_thu_tien* / So_ke_toan_chi_tiet_quy_tien_mat* xuất từ MISA).
1 dòng tổng / phiếu (POS × ngày), không chia bill.

| Phiếu | 1 dòng = | Lấy từ | Ngày | Hạch toán |
|---|---|---|---|---|
| NTTK ACB | POS (TK nhận) × ngày | ACB Hình thức = CK, trừ lãi | Hiệu lực | Nợ 11212.Px / Có 131 |
| Lãi ACB | 1 dòng / TK | ACB "LAI NHAP VON" → `NTTK/ACB/yymm/00N` | Hiệu lực | Nợ 11212.Px / Có 515 |
| PCTM | POS × ngày | ACB Hình thức = DTTM | Hiệu lực | Nợ 11212.Px / Có 11112.Px |
| PTTM | POS × ngày bán | Tiền mặt KAS (đối soát), ngày mở bill | Ngày bán | Nợ 11112.Px / Có 131 |
| **NTTK SMP** | POS × **ngày bán** | **SMP.xlsx** GD Thành công, Số tiền thực trả | **Ngày bán** | Nợ 11213.Px / Có 131 |
| **CTNB SMP** | POS × **Ngày CK** | **SMP_CK.xlsx** | **Ngày CK** | Nợ 11212.P1 / Có 11213.Px, đi SmartPay_00000231 → 317806688 |

- Số CT: cùng ngày cùng số mọi POS, ngày sau +1; gợi ý = số lớn nhất trên sổ MISA cùng tháng + 1, user nhập/Enter. `--tu --den --so ACB=,PC=,PT=,SMP=,CTNB=` chạy không hỏi.
- Chặn trùng: ngày đã có phiếu trên sổ MISA → bỏ qua (NTTK SMP: phiếu NTTK/SMP đối ứng 131; CTNB SMP: CTNB/SMP đối ứng 11213.* — vì số NTTK/SMP, CTNB/SMP còn dùng cho chuyển ACB → MBBank, chiết khấu, lãi MB).
- Ngày chưa đủ → để lần sau: NTTK ACB / PC: ngày hiệu lực cuối khi sao kê chưa chốt (GD cuối < 17h); NTTK SMP: ngày bán cuối khi SMP.xlsx xuất trước 22h.
- **KiemTra_Import** có thêm dòng **"11213 cuối kỳ"** theo POS = GD cà thẻ (ngày bán ≤ Đến ngày) chưa nằm trong đợt SMP_CK nào (Ngày CK ≤ Đến ngày), khớp mã bill + số tiền → phải bằng số dư 11213 trên MISA. Kiểm 30/11/2026: ~42,5 tr (chủ yếu cà thẻ 29–30/11, SmartPay chuyển đợt 01/12) + vài GD Mô tả không có mã bill.
- Kiểm 02/12 (chạy với module đối soát giả lập, phần SMP): NTTK SMP 09–30/11 = 22 ngày, tổng theo ngày = SMP.xlsx theo ngày bán; CTNB 30/11 = 213.368.720 khớp dòng SMP THANH TOAN trên ACB.
- Bản trước (bỏ): NTTK SMP theo Ngày CK (tao_import.py 25/11) hoặc theo ngày hiệu lực dòng SMP THANH TOAN chia POS theo ngày quyết toán (tao_import_doanh_thu.py trước 02/12).

### Số chứng từ (chốt 16/11/2026)
- **Số bắt đầu do USER nhập** vì phụ thuộc số đang có trên MISA. Tiền tố, POSX, key tháng script tự lấy.
- **Cùng ngày → cùng số cho mọi POS.** Ngày đầu của kỳ = số bắt đầu, mỗi ngày sau +1 (ngày tính theo: hiệu lực với NTTK ACB / PC, **ngày bán với PT và NTTK SMP**, Ngay CK với CTNB). POS không có dữ liệu ngày nào thì bỏ qua số đó. Sang tháng mới hỏi lại số bắt đầu.
- Macro VBA `TaoSoChungTu` (sheet SoCT) vẫn dùng được cho file làm tay.
- **NTTK ACB lấy theo sao kê**: tổng mỗi ngày = tổng cột "Hình thức = CK" trên file ACB theo ngày hiệu lực.
- Lý do thu "Thu tiền khách hàng (không theo hóa đơn)"; diễn giải "Thu tiền bán hàng POS00x (ACB|SMP|TM) ngày dd/mm/yyyy". CK vào nhầm TK POS khác: Nộp vào TK / TK Nợ / Mã KM / Số CT theo **TK nhận tiền**; Mã đơn vị / Mã đối tượng / Mã thống kê theo **POS của bill**.
- Bill KAS ghi tiền mặt nhưng tiền về CK theo mã bill → đi NTTK ACB, không lập PTTM.
- NVK (voucher thẻ thành viên, Nợ 6417.Px / Có 131, KM DM0011) làm riêng.

## Đối soát thu tiền (trung tâm là BILL KAS, làm lại 25/11/2026)
Câu hỏi chính: mỗi bill KAS đã bán cho khách → đã thu tiền chưa, thu bằng gì. File kết quả: **Tong quan** → **Can xu ly** (lọc theo Nhóm, cột vàng ghi kết quả) → **Chi tiet bill** → **Tien mat** (POS × ngày bán) → **SMP ve ACB** → **Tien ve chua khop**.

| Hình thức | Xác định | Đối soát |
|---|---|---|
| SMP | Bill có trên file xuất SMP hoặc SMP_CK (SMP_CK ưu tiên cột **Mã bill**) | Từng bill; SMP → ACB 317806688 theo đợt, khớp **số tiền** |
| CK | Bill có tiền CK trên ACB (mã bill trong nội dung hoặc cột Bill user điền); hoặc KAS ghi CK | Từng bill |
| DTTM | Còn lại = tiền mặt, POS cộng dồn theo ngày bán, nộp 1 lần / theo ca | Tổng POS / ngày bán: tiền mặt KAS vs tiền POS nộp |
| Free | Ghi chú KAS có KOC / TEST / R&D / FREE / MARKETING và không có tiền về, hoặc bill 0đ | Không thu; không đưa vào Can xu ly |

Trạng thái bill: Đã thu đủ · Đủ – lệch nhỏ (≤ 1.000đ) · Thu thiếu · Thu dư · Chưa thu · Chờ sao kê · Trước kỳ sao kê · Free – không thu. DTTM theo ngày: Đã thu đủ / Đủ – lệch nhỏ / POS nộp thiếu / POS nộp dư / Chờ sao kê.

Tự xử lý: bill KAS ghi CK không có tiền CK mà tiền mặt POS nộp dư đúng bằng bill → DTTM; dòng nộp đọc lệch ngày, ngày kề bên bù đúng số → chuyển ngày; đọc ngày bán trong nội dung nộp tiền (`111`, `11126`, `7112026`, `21 11`, `DT1211`, `11.11.26`…, 0–6 ngày trước ngày GD; nộp rạng sáng < 6h → hôm trước; không ghi ngày → nộp trước 12h = hôm trước).

- KAS không tách thẻ (cột Credit Card/ATM = 0). Voucher thẻ thành viên ở cột "Tiền thẻ VIP". Phải thu = Chuyển khoản + Tiền khách trả = Tổng thanh toán − Tiền thẻ VIP.
- Mã chi nhánh KAS → POS: POS001 = P1, POSL002…POSL006 = P2…P6, CHINGHONG001 = P7, POSL007 = P8, POSL008 = P9. Mã SMP: 4MFB1=P1, 4MFB3=P2, 4MFB6=P3, 4MFB4=P4, 4MPXL=P5, 4MPVT=P6, 4MFB7=P7, 4MFB8=P8, 4MFB9=P9 (SMP_CK có lúc ghi `CN9`).
- SMP chuyển về ACB đúng tổng "Số tiền thực trả" của đợt (không trừ phí). GD quyết toán (~23:15) ngày D → chuyển ngày làm việc kế tiếp (T6, T7, CN dồn sang T2).
- Ngày bán = ngày mở bill (ngày trong cột "Giờ vào" nếu có; bill qua đêm KAS ghi "Ngày" = ngày đóng bill).
