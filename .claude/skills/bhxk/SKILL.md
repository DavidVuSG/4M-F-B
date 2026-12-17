---
name: bhxk
description: Dùng khi làm việc với ImportBH (bhxk.py, DanhMuc_BHXK.xlsx, file IMPORT_BHXK / KetQua_BHXK, số PXK, Diễn giải, Lý do xuất, THCP, combo, món ăn sáng) của 4M F&B - sửa script, cập nhật danh mục, kiểm thử hồi quy trước khi push.
---

# BHXK – script tạo file import Bán hàng / Xuất kho MISA

Trả lời user bằng **tiếng Việt**. Đọc thêm `HANDOFF.md` cùng thư mục: lịch sử, quyết định, số liệu.

## Cấu trúc
- Mỗi ngày một thư mục `ImportBH/<dd.mm.yyyy>/`, gồm:
  - đầu vào: `SalesSummaryByInvoiceReport.xlsx` (KAS), `Invoice.xlsx` (HĐĐT), `GiftCardUse.xlsx`, `DanhMuc_BHXK.xlsx`, `SoPXK_da_dung.json`, `bhxk.py`, `Tao_BHXK.bat`;
  - đầu ra: `<ddmmyyyy>_IMPORT_BHXK.xlsx` (sheet ImportBH_GOC, ImportXK_GOC), `KetQua_BHXK.xlsx` (sheet TongQuan, CanXuLy, CheckTHCP, BillGop_THCP, TachKhoanMuc, DieuChinh, DoiChieuHD, Data).
- Chạy: `python bhxk.py <thư mục kỳ> --pxk <số đầu>`. Không có `--pxk` thì script hỏi; chạy không tương tác thì dùng số gợi ý.
- `bhxk.py` mới nhất là bản trong thư mục kỳ mới nhất (hiện **1.9** ở `ImportBH/16.12.2026/`). Bắt đầu một kỳ mới thì chép bản mới nhất sang thư mục kỳ đó.
- Phiên bản ghi ở `PHIEN_BAN` đầu file. Sửa script thì tăng số phiên bản và ghi ngày.

## Quy tắc bắt buộc (lời user)
1. "ưu tiên phát triển từ v1.7, nếu v1.8 làm sai sót mà phần cũ đã có thì v1.8 bị reject". Từ 17/12/2026, baseline là **bản user đã chấp nhận gần nhất**: v1.9 sau khi PR #45 merge.
2. "sai thì thay thế chứ": chỗ nào bản mới sai mà bản cũ đã đúng thì thay phần sai (sửa lại, hoặc lấy lại logic cũ cho phần đó). Không bỏ cả phiên bản.
3. "tui không tin v1.8 đã làm đúng, bạn kiểm thử nhé": **trước khi push** bất kỳ thay đổi `bhxk.py` nào, chạy kiểm thử hồi quy (mục dưới) trên **mọi kỳ có trong repo**. Báo cho user bảng: kỳ, sheet, cột khác.
4. Không lưu DanhMuc bằng openpyxl: nó làm mất 3 ô chọn sẵn (data validation x14) ở HangHoa, cột J, M, P. Dùng `scripts/danhmuc_xml.py`.
5. User cho phép tự sửa danh mục: "bạn có quyền sửa lại DanhMucHangHoá bạn cứ thoải mái".

## Kiểm thử hồi quy (bắt buộc trước khi push)
```bash
git show origin/main:ImportBH/<kỳ mới nhất>/bhxk.py > <scratch>/bhxk_cu.py
python .claude/skills/bhxk/scripts/kiemthu_bhxk.py --cu <scratch>/bhxk_cu.py --moi ImportBH/<kỳ>/bhxk.py \
    --ky $(ls ImportBH | grep -E '^[0-9]{2}\.[0-9]{2}\.[0-9]{4}$') --out <scratch>/kt
```
- Mỗi bản chạy trong thư mục riêng, cùng `--pxk` (lấy `dau` trong json của kỳ). Kết quả so **từng ô** (giá trị, kiểu, định dạng số) và so **theo khóa** (tổng SL theo bill + mã hàng, bill nào đổi).
- Chỉ các cột dự định được khác. Còn khác ở chỗ khác là lỗi: sửa trước khi push.
- Khi đổi DanhMuc làm tách hoặc dời dòng: dùng `--dm-moi` (cùng một script), rồi đọc phần `[theo khóa]`. Tổng SL theo (bill, mã hàng) không được đổi.
- Kỳ 10/12 dùng `--pxk 10.12.2026=11289`: file json trong thư mục đó là của kỳ 09/12 (dữ liệu cũ).
- Mỗi kỳ chạy vài phút. Chạy nền với `run_in_background`, đừng chạy hai lượt trên cùng một thư mục `--out`.
- Bài học: một lần v1.8 chèn comment `#` vào giữa dòng code, làm mất cột K–N (Tên hàng, ĐVT, Số lượng, Đơn giá) ở ImportXK_GOC, vì chỉ kiểm cột mới thêm. Luôn so toàn bộ.

## Sửa DanhMuc (`scripts/danhmuc_xml.py`)
```bash
S=.claude/skills/bhxk/scripts/danhmuc_xml.py; DM=ImportBH/<kỳ>/DanhMuc_BHXK.xlsx
python $S $DM $DM dat  --ma 323302027 J="Vé Buffet" L=323302027 M=x      # sửa ô dòng HangHoa
python $S $DM $DM them A=310602004 B="COMBO CHINGHONG" C="ĂN SÁNG" D=155 E=6321 F=1551 J=THCP
python $S $DM $DM combo --tu ImportBH/<kỳ>/productOption.xlsx --cha 310602000 999902024 --ghi-chu "..."
```
- Các cột HangHoa: A Mã KAS, B Tên hàng, C Mã thống kê, D Mã kho, E TK giá vốn, F TK kho, G VAT, H Mã MISA, I ĐVT MISA, J Loại THCP (THCP / THCP_A / Vé Buffet / Riêng), K Master, L Mã THCP gán sẵn, M Vé buffet tráng miệng (x), N Ghi chú, O Mã khoản mục KM, P Type (ALACARTE / COMBO, BUFFET).
- File KAS: `productOption.xlsx` = **DANH SÁCH COMBO** (mã cha → món con, dùng cho sheet Combo). `productCombo.xlsx` = danh sách option combo.
- Combo mới: thêm vào sheet Combo, và ghi Loại THCP = THCP. Combo khuyến mãi ("- Hàng khuyến mãi"): Loại THCP = THCP, Master = mã combo gốc.
- Sheet HuongDan trong DanhMuc giải thích thứ tự gán THCP (bước 1–7). Đọc khi sửa logic THCP.
- Sửa Loại THCP / Master thì nhắc user chép DanhMuc sang thư mục `BAO CAO COMBO`.
- Sau khi sửa: mở lại bằng openpyxl để kiểm, so các ô cũ không đổi, đếm `<x14:dataValidation ` trong sheet HangHoa (phải còn 3).

## Nghiệp vụ đã chốt
- **Số PXK:** gợi ý = số cuối của kỳ liền trước (theo ngày) + 1. Thứ tự đánh số: ngày → POS (theo thứ tự xuất hiện trong KAS) → thứ tự bill. Chạy lại cùng kỳ, cùng bộ bill thì giữ số cũ.
- **ImportXK_GOC:** cột I "Số chứng từ kèm theo" = mã bill. Cột Z "Lý do xuất" = `Xuất kho bán <Type> của chứng từ  <bill>` (2 dấu cách trước mã bill).
- **Bán ăn sáng (1.9):** bill nào có Kênh bán = `KHU ĂN SÁNG` (CaiDat "Kênh bán ăn sáng", nhiều giá trị cách nhau bằng `;`) thì:
  - Diễn giải (BQ, ImportBH_GOC): `Bán hàng ăn sáng theo bill P7007230`. Không ghi cho bill gộp HĐ hoặc HĐ thay thế, vì kế toán tự gõ.
  - Lý do xuất: `Xuất kho bán Ăn sáng <Type theo từng dòng> của chứng từ  P7007230`.
- Bill gộp HĐ và HĐ thay thế: script chỉ nhắc trong CanXuLy, kế toán tự gõ Diễn giải.

## Git
- Làm trên nhánh phát triển của phiên, push rồi mở PR vào `main`. User tự merge. Không force-push.
- Sau khi PR merge, kiểm lại `main` có đúng commit cuối không: đã có lần PR merge ở commit trước bản sửa lỗi.
