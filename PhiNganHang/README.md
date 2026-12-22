# UNC phí ngân hàng – thẻ Facebook ADS (ACB)

Mỗi dòng sao kê `... GD TAI FACEBK ... ST <số tiền>VND ...`:
**Số tiền rút ra = ST (tiền ADS) + phí ngân hàng** → phí = Rút ra − ST.
Script lấy phần phí, ghép với hóa đơn phí trên bảng kê ACB (cùng số tiền, ngày HĐ từ ngày hiệu lực đến +7 ngày,
lấy HĐ sớm nhất chưa dùng), tách tiền trước thuế / GTGT 10% và ghi ra đúng mẫu `UNC_PHINGANHANG.xlsx`.

| TK ACB | Dùng cho | TK Có |
|---|---|---|
| 317806688 | ADS cho HR (tuyển dụng) | 11212.P1 |
| 42152157 | ADS cho Marketing | 11212.MA |

Nợ 64236 · Khoản mục HOS_03.6 · Đối tượng / NCC NH_ACB · Mã đơn vị = Mã thống kê: HOS_NS (HR), HOS_MA (Marketing) · Thuế 1331 · Nhóm HHDV mua vào 1.
Sửa nội dung / khoản mục / đơn vị ở khối `TAI_KHOAN` đầu file `tao_unc_phi_fb.py`.

## Cách chạy
Bỏ vào cùng thư mục với script rồi bấm đúp `Tao_UNC_PhiFB.bat`:
- `ACB.xlsx` (file gộp sao kê, có cột STK) và/hoặc sao kê gốc `*SAOKE*.xlsx`
- `BangKeHoaDon*.xlsx` hoặc `BangKe*.txt` copy từ web ACB (nên có cả tháng sau để ghép phí cuối tháng)
- *(tuỳ chọn)* `UNC_PHINGANHANG*.xlsx` hoặc file `IMPORT_UNC_PHI_FB*.xlsx` lần trước – HĐ nào đã có thì giữ số cũ (vẫn ra trong file import), số mới nối tiếp → chạy lại số không đổi
- *(tuỳ chọn)* `MaThongKe.xlsx` – sheet TaiKhoanNH: TK MISA, Mã đơn vị, Mã thống kê theo STK (HR 317806688 = HOS_NS, Marketing 42152157 = HOS_MA)
- *(tuỳ chọn)* `So_tien_gui_ngan_hang*.xlsx` – sổ MISA, lấy số UNC lớn nhất để gợi ý số tiếp theo

Script hỏi Từ ngày / Đến ngày (ngày hiệu lực) và số UNC bắt đầu (Enter = gợi ý).
Chạy không hỏi: `python tao_unc_phi_fb.py [THU_MUC] --tu 01/11/2026 --den 30/11/2026 --so 40`

Ra `IMPORT_UNC_PHI_FB_<tu>-<den>.xlsx`:
- **UNC** – import MISA (1 dòng / hóa đơn phí), ngày hạch toán = ngày hóa đơn, số `UNC/ACB/yymm/n`.
- **KiemTra** – từng dòng FACEBK: tiền rút, tiền ADS, phí, HĐ ghép, số CT, trạng thái.
  Dòng tô đỏ = **Chưa có hóa đơn** (thường phí cuối tháng, HĐ nằm ở bảng kê tháng sau) → chạy lại khi có bảng kê mới.

# UNC phí SMS Banking ACB (`--loai sms`)

Dòng sao kê `THU PHI DICH VU SMS BANKING SO DIEN THOAI <sđt> KY mm/yyyy` (bất kỳ TK POS nào): cả số tiền là phí.
Script ghép với hóa đơn cùng số tiền (ngày HĐ từ ngày hiệu lực đến +7 ngày), tách thuế 10%, ghi `IMPORT_UNC_PHI_SMS_<tu>-<den>.xlsx`
theo đúng cách đã hạch toán SMS T11/2026 (UNC/ACB/2611/1 → /10; chạy lại T11 khớp 10/10 với sổ MISA):

- Nội dung: `Thanh toán phí dịch vụ SMS ACB tháng mm/yyyy - <sđt>`; Diễn giải thuế: `Thuế GTGT - …`
- Nợ 64236 · Có = TK MISA của STK bị trừ phí (sheet **TaiKhoanNH** của `MaThongKe.xlsx`)
- Khoản mục, Mã đơn vị, Mã thống kê, Mã đối tượng / NCC: sheet **HangSo** của `MaThongKe.xlsx`, các dòng `Phí SMS - …`
  (hiện là HOS_03.6 / HOS_KT / HOS_KT / NCC_ACB). Thiếu MaThongKe thì dùng giá trị mặc định trong script.
- Số chứng từ `UNC/ACB/yymm/n` nối tiếp số lớn nhất trên `So_tien_gui_ngan_hang*.xlsx` và các file `IMPORT_UNC_PHI_*.xlsx` trong thư mục.

Chạy: bấm đúp `Tao_UNC_PhiSMS.bat` (thư mục cần ACB.xlsx gộp hoặc `*SAOKE*.xlsx`, bảng kê `BangKe*.xlsx` hoặc `.txt` copy từ web ACB,
`So_tien_gui_ngan_hang*.xlsx`, `MaThongKe.xlsx`). Sao kê để ở thư mục khác thì thêm `--saoke <thư mục>`:
`python tao_unc_phi_fb.py --loai sms --saoke ..\TraSoat\SaoKe\ACB --tu 01/12/2026 --den 14/12/2026`

## UNC thanh toán tiền quảng cáo Facebook / TikTok (`tao_unc_ads.py`)
Script riêng, dùng chung hàm đọc sao kê với `tao_unc_phi_fb.py` (để 2 file cùng thư mục).
Mỗi dòng `GD TAI FACEBK` / `9PAY*TIKTOK ADS` → 1 UNC số tiền = **ST** (tiền quảng cáo), ngày = ngày hiệu lực,
nội dung ghi ngày giao dịch trên thẻ. Phần phí ngân hàng làm riêng bằng `Tao_UNC_PhiFB.bat`.

- Cách hạch toán (mã đối tượng, TK Nợ 331, khoản mục, đơn vị, mã thống kê, nội dung): sheet **ADS** của `MaThongKe.xlsx`.
- Dòng đã có trên `So_tien_gui_ngan_hang*.xlsx` (cùng TK, ngày, số tiền, đối ứng 331) → bỏ qua.
- Số UNC nối tiếp số lớn nhất trên sổ MISA và các file `IMPORT_UNC_*.xlsx`.

Bấm đúp `Tao_UNC_ADS.bat` → ra `IMPORT_UNC_ADS_<từ>-<đến>.xlsx`.
