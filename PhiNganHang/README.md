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
- `BangKeHoaDon*.xlsx` (mỗi sheet 1 tháng – nên có cả tháng sau để ghép phí cuối tháng)
- *(tuỳ chọn)* `UNC_PHINGANHANG*.xlsx` hoặc file `IMPORT_UNC_PHI_FB*.xlsx` lần trước – HĐ nào đã có thì giữ số cũ (vẫn ra trong file import), số mới nối tiếp → chạy lại số không đổi
- *(tuỳ chọn)* `MaThongKe.xlsx` – sheet TaiKhoanNH: TK MISA, Mã đơn vị, Mã thống kê theo STK (HR 317806688 = HOS_NS, Marketing 42152157 = HOS_MA)
- *(tuỳ chọn)* `So_tien_gui_ngan_hang*.xlsx` – sổ MISA, lấy số UNC lớn nhất để gợi ý số tiếp theo

Script hỏi Từ ngày / Đến ngày (ngày hiệu lực) và số UNC bắt đầu (Enter = gợi ý).
Chạy không hỏi: `python tao_unc_phi_fb.py [THU_MUC] --tu 01/11/2026 --den 30/11/2026 --so 40`

Ra `IMPORT_UNC_PHI_FB_<tu>-<den>.xlsx`:
- **UNC** – import MISA (1 dòng / hóa đơn phí), ngày hạch toán = ngày hóa đơn, số `UNC/ACB/yymm/n`.
- **KiemTra** – từng dòng FACEBK: tiền rút, tiền ADS, phí, HĐ ghép, số CT, trạng thái.
  Dòng tô đỏ = **Chưa có hóa đơn** (thường phí cuối tháng, HĐ nằm ở bảng kê tháng sau) → chạy lại khi có bảng kê mới.
