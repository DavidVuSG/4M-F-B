# Sao kê 4M: đối soát doanh thu KAS và import thu tiền vào MISA

Người dùng: **Vũ**, kế toán doanh thu 4M F&B. Trả lời bằng **tiếng Việt**, ngắn gọn, chia bước rõ ràng, dùng bảng, có kết luận đóng khung.

## Quy tắc làm việc (bắt buộc)

1. **Không sửa code đã duyệt khi chưa hỏi.** Các file đã duyệt: `doi_soat_doanh_thu.py`, `tao_import_doanh_thu.py`, `gop/*.py`.
   - Khi cần sửa: nêu lý do, đưa đoạn diff ngắn, **chờ Vũ đồng ý** rồi mới sửa.
   - Sửa ít dòng nhất có thể, không refactor và không đổi tên cột hay sheet đầu ra.
   - Khi Vũ gửi traceback kèm script để sửa lỗi thì được sửa luôn, chỉ sửa đúng chỗ gây lỗi.
2. **Khi Vũ chỉ giải thích quy tắc thì không gửi code ngay.** Tóm tắt lại để xác nhận đã hiểu, rồi hỏi có cần sửa script không.
3. **Vũ muốn kết quả, không cần xem quá trình.** Khi Vũ nói "gửi kết quả thôi", chạy script hoặc phân tích rồi trả về con số hay file, không dán code.
4. **Không xoá hoặc sửa phiếu MISA đã đối soát.** Lệch ở kỳ cũ thì **bổ sung phiếu** (phương án B), không làm lại cả kỳ.
5. File gốc trong `data/` là dữ liệu thật: chỉ đọc. File kết quả do script ghi ra (`KetQua_DoiSoat.xlsx`, `IMPORT_*.xlsx`, `KiemTra_Import*.xlsx`).
6. Sau mỗi lần sửa code đã duyệt, ghi một dòng vào `docs/lich-su-sua.md`.

## Cách chạy

Máy công ty: Windows, Python 3.13 bản MS Store, pandas 2.x và openpyxl. Không được cài phần mềm ngoài.

```bat
:: 1) Đối soát: cần KAS.xlsx, ACB.xlsx, SMP.xlsx trong thư mục kỳ
py doi_soat_doanh_thu.py "data\T12.2026\01-06"

:: 2) Import MISA: cần thêm SMP_CK.xlsx, MaThongKe.xlsx và sổ MISA (nếu có)
py tao_import_doanh_thu.py "data\T12.2026\01-06" --tu 01/12/2026 --den 06/12/2026 --so ACB=1,PC=1,PT=1,SMP=1,CTNB=1,MB=1
```

- Hai script nhận **thư mục kỳ** làm tham số đầu. Nếu không truyền, script đọc thư mục chứa nó.
- `tao_import_doanh_thu.py` tìm `MaThongKe.xlsx` **trong thư mục kỳ**. `Chay_*.bat` tự chép bản ở gốc repo vào nếu thư mục kỳ chưa có.
- Khi Claude chạy hộ thì **luôn truyền đủ `--tu --den --so`** để script không dừng lại hỏi (input). Số bắt đầu chứng từ **phải hỏi Vũ**, vì nó phụ thuộc số đang có trên MISA. Gợi ý = số lớn nhất trên sổ MISA cùng tháng + 1.
- Nếu `KetQua_DoiSoat.xlsx` đang mở trong Excel thì script dừng. Báo Vũ đóng file.

## File đầu vào (mỗi kỳ một thư mục `data/<T.MM.YYYY>/<dd-dd>/`)

| File | Nguồn | Ghi chú |
|---|---|---|
| `KAS.xlsx` | Xuất bill từ KAS (CRM) | header dòng 4; nên phủ tới ngày cuối sao kê |
| `ACB.xlsx` | `gop/gop_saoke.py` gộp 9 sao kê | dòng 1 SUBTOTAL, dòng 2 tiêu đề, ô A2 phải là `STK`; cột Hình thức / POS / Bill / Ghi chú do Vũ sửa |
| `SMP.xlsx` | Portal SmartPay | GD "Thành công", "Số tiền thực trả"; bỏ GD **sau ngày cuối kỳ** trước khi chạy |
| `SMP_CK.xlsx` | `gop/gop_smpck.py` gộp mail SmartPay | cột "Ngày phát sinh giao dịch" có ô bị đảo ngày/tháng, **không dùng để khớp** |
| `MaThongKe.xlsx` | Bản gốc ở gốc repo | sheet POS, HangSo… sửa thì sửa bản gốc |
| `So_tien_gui_ngan_hang*.xlsx`, `So_ke_toan_chi_tiet_quy_tien_mat*.xlsx`, `So_nhat_ky_thu_tien*.xlsx` | Xuất từ MISA | để gợi ý số CT và bỏ qua ngày đã nhập |

## Quy tắc nghiệp vụ (chốt 02/12/2026), chi tiết ở `docs/quy-tac-nhap-sao-ke-ACB-MISA.md`

**SMP và DTTM có bản chất giống nhau**: tiền đi qua một TK trung gian nên mỗi khoản có **2 phiếu**.
- Phiếu **thu khách (Có 131)** ghi theo **ngày bán**.
- Phiếu **chuyển về ACB** ghi theo **ngày tiền vào**.
- CK vào thẳng ACB nên chỉ có 1 phiếu.

| Phiếu | 1 dòng = | Nguồn | Ngày | Hạch toán |
|---|---|---|---|---|
| NTTK ACB | POS (TK nhận) × ngày | ACB Hình thức CK, trừ lãi | hiệu lực | Nợ 11212.Px / Có 131 |
| Lãi ACB | 1 dòng / TK | ACB "LAI NHAP VON" | hiệu lực | Nợ 11212.Px / Có 515 |
| PCTM | POS × ngày | ACB Hình thức DTTM | hiệu lực | Nợ 11212.Px / Có 11112.Px |
| PTTM | POS × ngày bán | tiền mặt KAS (sheet Tien mat) | ngày bán | Nợ 11112.Px / Có 131 |
| NTTK SMP | POS × ngày bán | SMP.xlsx, GD Thành công, Số tiền thực trả | ngày bán | Nợ 11213.Px / Có 131 |
| CTNB SMP | POS × Ngày CK | SMP_CK.xlsx | Ngày CK | Nợ 11212.P1 / Có 11213.Px (SmartPay_00000231 → 317806688) |
| CTNB MB | 1 dòng sao kê | ACB tiền rút ra, Hình thức CTNB ("… - MB" → MBBANK, "- MAR" → MARKETING, hoặc ghi MBBANK/MARKETING ở cột Ghi chú) | hiệu lực | Nợ 11211.HO (MB 2250488888) hoặc 11212.MA (42152157) / Có 11212.Px; số `CTNB/YYMM/NN` mỗi dòng 1 số; file `IMPORT_CTNB_MB_*.xlsx`; `--so MB=n` |

- **Ngày bán.** GD cà thẻ trước 6h sáng tính cho hôm trước (`GIO_CHOT = 6` trong import). Bill KAS lấy giờ Close − 5h (`GIO_CHOT = 5` trong đối soát).
- **Số chứng từ.**
  - Mẫu: `NTTK/SMP/P0x/YYMM/N`, `NTTK/ACB/…`, `PT/…`, `PC/…`, `CTNB/SMP/…`.
  - **Cùng ngày thì mọi POS dùng cùng số**; ngày sau +1. POS nào không có dữ liệu ngày đó thì bỏ qua số đó.
  - Sang tháng mới thì hỏi lại số bắt đầu.
- **Một dòng tổng cho mỗi phiếu**, không chia theo bill. Bill được ghép trên MISA bằng **đối trừ chứng từ** (KH_LEPxx, TK 131).
- **Diễn giải**: "Thu tiền bán hàng POS00x (ACB|SMP|TM) ngày dd/mm/yyyy". **Lý do thu**: "Thu tiền khách hàng (không theo hóa đơn)".
- **CK vào nhầm TK của POS khác.**
  - Nộp vào TK, TK Nợ, Mã KM, Số CT: theo **TK nhận tiền**.
  - Mã đơn vị, Mã đối tượng, Mã thống kê: theo **POS của bill**.
- **Khớp GD cà thẻ với SMP_CK** theo **mã bill + số tiền**.
  - Regex mã bill: `(?<![A-Z0-9])(P\d{7})(?!\d)`.
  - Dòng SMP "GD Đang xử lý" có TT thanh toán trống là **cà lại** (retry), loại khỏi tổng.
- **Kiểm tra số dư.** Số dư 11112.Px và 11213.Px phải về khoảng 0 sau 1–2 ngày. Dòng "11213 cuối kỳ" trong KiemTra_Import phải bằng số dư 11213 trên MISA.

### Danh mục POS

| POS | STK ACB | TK tiền gửi | TK tiền mặt | TK SmartPay | KH / Khoản mục | Mã KAS | Mã SMP |
|---|---|---|---|---|---|---|---|
| P1 | 317806688 | 11212.P1 | 11112.P1 | 11213.P1 | KH_LEP01 / POS001_11 | POS001 | 4MFB1 |
| P2 | 327806688 | 11212.P2 | 11112.P2 | 11213.P2 | KH_LEP02 / POS002_11 | POSL002 | 4MFB3 |
| P3 | 337806688 | 11212.P3 | 11112.P3 | 11213.P3 | KH_LEP03 / POS003_11 | POSL003 | 4MFB6 |
| P4 | 347806688 | 11212.P4 | 11112.P4 | 11213.P4 | KH_LEP04 / POS004_11 | POSL004 | 4MFB4 |
| P5 | 357806688 | 11212.P5 | 11112.P5 | 11213.P5 | KH_LEP05 / POS005_11 | POSL005 | 4MPXL |
| P6 | 367806688 | 11212.P6 | 11112.P6 | 11213.P6 | KH_LEP06 / POS006_11 | POSL006 | 4MPVT |
| P7 Chinghong | 817806688 | **11212.CH** | 11112.P7 | 11213.P7 | KH_LEP07 / POS007_11 | CHINGHONG001 | 4MFB7 |
| P8 | 377806688 | 11212.P8 | 11112.P8 | 11213.P8 | KH_LEP08 / POS008_11 | POSL007 | 4MFB8 |
| P9 Vinhomes GP | 397806688 | 11212.P9 | 11112.P9 | 11213.P9 | KH_LEP09 / POS009_11 | POSL008 | 4MFB9 / CN9 |

Hằng số: HOS_15, DM0011 (NVK voucher, làm riêng), SmartPay_00000231 / 9800000231, 131.

## Kiểm không sót bill (08/12/2026)

- Hình thức trên KAS **chỉ tham khảo**, hình thức thật theo sao kê (CK = ACB, SMP = SMP.xlsx, DTTM = tiền mặt POS nộp).
- Mỗi bill KAS phải nằm đúng 1 chỗ: CK / SMP / TM / **Không thu** (Marketing, KOC, R&D, khách nợ). Xem sheet **Doi chieu bill** trong KiemTra_Import: dòng "Chênh lệch" phải ≈ 0, "Bill SÓT" phải = 0.
- Bill marketing lấy từ ghi chú KAS **và** sheet Note (Type MARKETING) của báo cáo làm tay `*BAO CAO DOANH THU*.xlsx` đặt trong thư mục kỳ.
- **PTTM và NTTK SMP (thu khách, Có 131) theo ngày bill KAS** = ngày bán (ngày mở bill, như sheet ngày của báo cáo làm tay; bill qua đêm KAS ghi ngày đóng ở cột "Ngày" vẫn tính ngày mở). GD cà thẻ lấy ngày của bill nó gắn vào. Script tự quét từ đầu tháng của `--tu` khi có sổ MISA của loại phiếu đó, nên `--tu` (theo NTTK ACB) không làm rơi ngày cũ.
- Cần **Sổ tiền gửi TK 112 tổng hợp mọi tài khoản** (có 11213.Px) để kiểm NTTK SMP đã nhập; chỉ có sổ TK 317806688 thì NTTK SMP trước `--tu` báo "CHƯA KIỂM ĐƯỢC".
- Ngày đã nhập MISA mà thiếu (bill đổi hình thức sang tiền mặt, bill qua đêm) → script tạo **phiếu bổ sung** PT, không sửa phiếu cũ.
- Sheet **Bill ngoai KAS**: dòng "KAS XUẤT THIẾU" → xuất lại KAS rồi chạy lại.

## Đọc file KetQua_DoiSoat.xlsx

Thứ tự sheet: Tong quan → **Can xu ly** (lọc theo Nhóm) → Chi tiet bill → Bill dac biet → DoiTru CK / DoiTru TM / DoiTru SMP (để đối trừ trên MISA) → Tien mat (POS × ngày bán) → ACB khac (CTNB, phí, quảng cáo).

Khi Vũ hỏi "phiếu X là dòng nào": tra sheet DoiTru tương ứng theo **POS + ngày bán**. Phiếu NTTK/SMP cũ (T11, từ 09/11) ghi theo Ngày CK nên có thể lệch 1–2 ngày so với ngày bán.

## Lỗi đã gặp

| Lỗi | Nguyên nhân | Cách xử lý |
|---|---|---|
| `KeyError: 'STK'` | Ô A2 của ACB.xlsx bị ghi đè | Gõ lại `STK` vào A2 |
| `KeyError: 'Close'` trong `goi_y_smp` | SMP.xlsx có GD sau ngày cuối KAS nên không có bill gợi ý; lọc pandas bằng Series rỗng không phải bool | Đã vá 07/12 (`.astype(bool)` + `if c.empty`) |
| File đang mở | Excel đang khoá KetQua_DoiSoat.xlsx | Đóng file, chạy lại |
