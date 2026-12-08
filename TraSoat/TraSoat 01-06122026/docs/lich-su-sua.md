# Lịch sử sửa code đã duyệt

| Ngày | File | Sửa gì | Vì sao |
|---|---|---|---|
| 02/12/2026 | tao_import_doanh_thu.py | NTTK SMP theo ngày bán (SMP.xlsx); CTNB SMP theo Ngày CK (SMP_CK.xlsx); thêm dòng "11213 cuối kỳ" | Chốt quy tắc SMP giống DTTM |
| 07/12/2026 | doi_soat_doanh_thu.py | `goi_y_smp`: thêm `.astype(bool)` và `if c.empty: return ""` (2 dòng) | `KeyError: 'Close'` khi GD SMP không có bill KAS nào để gợi ý (SMP.xlsx có GD 07/12, KAS tới 06/12) |
| 08/12/2026 | doi_soat_doanh_thu.py | Trạng thái mới "Không thu (Marketing/KOC)": bill không có tiền về + ghi chú KAS khớp KOC/MKT/R&D **hoặc** nằm trong sheet Note (Type MARKETING) của `*BAO CAO DOANH THU*.xlsx` (`bill_marketing`). CK 2 dòng cùng mã bill làm bill thu dư → tự chuyển dòng sau sang bill cùng POS, cùng tiền, mã lệch ≤ 2 (P3052322 ×2 → P3052340) | KAS chỉ tham khảo, hình thức theo sao kê; bill marketing không phải lỗi |
| 08/12/2026 | tao_import_doanh_thu.py | Ngày đã có trên MISA: không bỏ cả ngày mà so từng POS → thiếu > 1.000đ tạo **phiếu bổ sung** PT (và NTTK SMP nếu sổ có TK 11213). Thêm sheet **Doi chieu bill** (1 bill = 1 dòng: CK / SMP / TM / Không thu + số phiếu; kiểm phải thu = tổng) và **Bill ngoai KAS** (tiền về có mã bill nhưng KAS không có → KAS xuất thiếu) vào KiemTra_Import | Import thiếu bill: P3052200, P2029536, P2029538 (KAS ghi CK, thực tế tiền mặt), P5030336 (bill qua đêm) rơi vì ngày đã nhập |
| 08/12/2026 | tao_import_doanh_thu.py | Thêm phiếu **CTNB MB** (ACB → MBBank / Marketing) từ dòng rút ra Hình thức CTNB trên ACB.xlsx → `IMPORT_CTNB_MB_*.xlsx`, chặn trùng theo sổ tiền gửi (ngày + số tiền), số `--so MB=n`. Kiểm 01–07/12: 20 phiếu, 1.479.206.728, khớp 100% file CTNB_MB_06122026 làm tay | Bỏ làm tay file CTNB_MB |
| 08/12/2026 | tao_import_doanh_thu.py | **Thu khách (PTTM, NTTK SMP) theo ngày bill KAS, không bỏ sót bill**: NTTK SMP lấy ngày bán của bill mà GD cà thẻ gắn vào (GD không có bill mới lấy giờ cà thẻ). "Từ ngày" của PTTM / NTTK SMP không theo NTTK ACB nữa: có sổ MISA của loại đó thì quét từ đầu tháng, ngày đã nhập chỉ bổ sung phần thiếu. Đọc mọi file `So_tien_gui_ngan_hang*.xlsx` (để thêm sổ TK 112 tổng hợp có 11213). Không có sổ 11213 → cảnh báo NTTK SMP trước `--tu` chưa kiểm được | Chạy 04–06 bị rơi NTTK SMP 01–03 (105,7 tr) và PT bổ sung 02–03 |

## Việc treo / đã thống nhất

- T11/2026: NTTK/SMP từ 09/11 đã ghi theo Ngày CK trên MISA và **đã đối soát, không xoá**. Bổ sung phiếu NTTK/SMP/P0x/2611/27 ngày 27/11 (34.951.190). Tổng tháng đúng; số dư từng ngày 09–26/11 vẫn theo Ngày CK.
- Bỏ `tao_import.py` (bản 25/11, NTTK SMP theo Ngày CK). Thay bằng `tao_import_doanh_thu.py`.
