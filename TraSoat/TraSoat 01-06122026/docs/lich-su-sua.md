# Lịch sử sửa code đã duyệt

| Ngày | File | Sửa gì | Vì sao |
|---|---|---|---|
| 02/12/2026 | tao_import_doanh_thu.py | NTTK SMP theo ngày bán (SMP.xlsx); CTNB SMP theo Ngày CK (SMP_CK.xlsx); thêm dòng "11213 cuối kỳ" | Chốt quy tắc SMP giống DTTM |
| 07/12/2026 | doi_soat_doanh_thu.py | `goi_y_smp`: thêm `.astype(bool)` và `if c.empty: return ""` (2 dòng) | `KeyError: 'Close'` khi GD SMP không có bill KAS nào để gợi ý (SMP.xlsx có GD 07/12, KAS tới 06/12) |

## Việc treo / đã thống nhất

- T11/2026: NTTK/SMP từ 09/11 đã ghi theo Ngày CK trên MISA và **đã đối soát, không xoá**. Bổ sung phiếu NTTK/SMP/P0x/2611/27 ngày 27/11 (34.951.190). Tổng tháng đúng; số dư từng ngày 09–26/11 vẫn theo Ngày CK.
- Bỏ `tao_import.py` (bản 25/11, NTTK SMP theo Ngày CK). Thay bằng `tao_import_doanh_thu.py`.
