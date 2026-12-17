# active-memory handoff: BHXK – script import Bán hàng / Xuất kho (4M F&B)

**Handoff #1** · 2026-12-17 · Lineage: #1 (2026-12-17): sửa gợi ý số PXK + thêm mã bill vào cột I (v1.8), thêm bán ăn sáng + khai combo ăn sáng trong DanhMuc (v1.9, PR #45 đã merge); đóng gói skill `.claude/skills/bhxk/`

## 0. Instructions for Claude (read first)

You are continuing work from a previous chat. That chat is gone; this file is the complete context and the source of truth.

1. Read this whole file before replying.
2. Follow sections 3 (Style), 4 (Hard rules) and 5 (Corrections) in every reply, for the rest of this chat. They override your defaults.
3. Use the values in section 8 exactly. Never round, re-estimate, or "correct" them.
4. Do not suggest anything listed in section 7 (Changed / rejected) again unless the user brings it up.
5. Code word: None active. If the user types /amcodeword, start every reply with the phrase they choose (default "Yes Boss!").
6. Your first reply: at most 5 lines covering the goal, the current state, and the next step (section 11). Mention any files from section 13 that were not attached. Ask the questions in section 12 if there are any. End with "Ready to continue with <next step>?" Then wait for the user's go.

## 1. Mission
- **Goal:** Duy trì và phát triển `bhxk.py`. Script này đọc KAS (`SalesSummaryByInvoiceReport.xlsx`), `Invoice.xlsx`, `GiftCardUse.xlsx` và `DanhMuc_BHXK.xlsx`, rồi tạo file import MISA `<ddmmyyyy>_IMPORT_BHXK.xlsx` (sheet ImportBH_GOC, ImportXK_GOC) và `KetQua_BHXK.xlsx`.
- **Done looks like:** File import đúng, phần đã đúng ở bản trước không bị hỏng; PR được user merge vào `main`.
- **Why it matters / context:** Kế toán doanh thu F&B chạy hằng ngày, mỗi ngày một thư mục `ImportBH/<dd.mm.yyyy>/`.

## 2. About the user (as relevant to this work)
- Kế toán F&B (4M F&B), chạy script trên Windows qua `Tao_BHXK.bat` trong thư mục `M:\4MFNB\2. 4M F&B\5. DOANH THU\3. NguyenVu\1.Daily\T12.2026\<dd.mm.yyyy>` (Python 3.13).
- Tải file lên repo GitHub `DavidVuSG/4M-F-B` bằng "Add files via upload" trên nhánh `main`. Import vào MISA.
- Kiểm tra kết quả rất kỹ; không tin bản mới nếu chưa kiểm thử.

## 3. Style & communication
- **Language:** Trả lời bằng tiếng Việt. User viết tiếng Việt, thường ngắn và không dấu câu.
- **Tone:** Thẳng thắn, nhận lỗi rõ ràng khi sai.
- **Reply length:** Ngắn gọn, có bảng kết quả kiểm thử khi sửa script.
- **Formatting:** Bảng và gạch đầu dòng; nêu đường dẫn file, cột Excel (I, Z, BQ…) cụ thể.
- **Working style:** Hỏi user khi có lựa chọn nghiệp vụ thật sự (vd cách ghi Lý do xuất). User cho phép tự sửa DanhMuc: "bạn có quyền sửa lại DanhMucHangHoá bạn cứ thoải mái".
- **Avoid:** Sửa ẩu không kiểm thử toàn bộ; thay đổi lan rộng ngoài phần được yêu cầu.

## 4. Hard rules (word for word)
1. "ưu tiên phát triển từ v1.7, nếu v1.8 làm sai sót mà phần cũ đã có thì v1.8 bị reject" (11/12/2026). Baseline là bản user đã chấp nhận gần nhất: v1.8 lúc làm v1.9; nay là v1.9 (PR #45 đã merge).
2. "sai thì thay thế chứ" (17/12/2026): bản mới sai chỗ bản cũ đã đúng thì thay phần sai bằng cách đúng (sửa / lấy lại logic cũ cho phần đó), không bỏ cả phiên bản.
3. "tui không tin v1.8 đã làm đúng, bạn kiểm thử nhé": trước khi push bất kỳ thay đổi `bhxk.py` nào, chạy bản baseline và bản mới trên cùng dữ liệu các kỳ, cùng `--pxk`, mỗi bản một thư mục riêng (để `SoPXK_da_dung.json` không lẫn), so từng ô (giá trị, kiểu, number_format) mọi sheet của file IMPORT và KetQua; chỉ cột dự định được khác; báo bảng so sánh cho user.
4. Khi thay đổi DanhMuc làm tách/dời dòng (sheet Combo chia SL), so theo khóa: tổng Số lượng theo (bill, mã hàng) không được đổi; liệt kê bill nào thay đổi.
5. Không sửa DanhMuc bằng openpyxl rồi lưu: openpyxl làm mất 3 data validation x14 (ô chọn sẵn cột J, M, P) ở sheet HangHoa. Sửa trực tiếp XML trong file xlsx.

## 5. Corrections log
| # | Claude did | The user wanted |
|---|---|---|
| 1 | v1.8 đặt comment `#` giữa dòng code, làm mất cột K–N (Tên hàng, ĐVT, Số lượng, Đơn giá) ở ImportXK_GOC; chỉ kiểm cột I, Z | Không ẩu; kiểm thử toàn bộ so với bản đã đúng; sai thì không chấp nhận |
| 2 | Ghi quy tắc là "sai thì bỏ cả bản mới" | "sai thì thay thế chứ": thay phần sai, không bỏ cả bản |
| 3 | PR #24 được merge ở commit trước bản sửa lỗi K–N → `main` có bản lỗi | Phải đưa bản sửa vào `main` (đã làm qua PR #25) |

## 6. Decisions
| Decision | Why |
|---|---|
| Gợi ý số PXK = số cuối kỳ liền trước (theo ngày) + 1, cảnh báo nếu có kỳ ghi số lớn hơn (v1.8) | Kỳ 07/12 ghi dải lệch làm gợi ý sai |
| ImportXK_GOC cột I "Số chứng từ kèm theo" = mã bill (`ln['bill']`, ghi giá trị, không dùng công thức `=RIGHT(Z,8)`) (v1.8) | User tự thêm cột này bằng tay |
| Thứ tự đánh PXK giữ nguyên: theo ngày → POS (theo thứ tự xuất hiện trong KAS) → thứ tự bill | Chỉ giải thích, user không yêu cầu đổi |
| Bill ăn sáng = bill có Kênh bán `KHU ĂN SÁNG` (CaiDat "Kênh bán ăn sáng", mặc định KHU ĂN SÁNG) (v1.9) | User yêu cầu |
| Diễn giải (cột BQ ImportBH_GOC) bill ăn sáng: `Bán hàng ăn sáng theo bill P7007230`; không ghi cho bill gộp HĐ / HĐ thay thế (kế toán tự gõ) | User yêu cầu |
| Lý do xuất (cột Z ImportXK_GOC) bill ăn sáng: `Xuất kho bán Ăn sáng <Type theo từng dòng> của chứng từ  P7007230` (2 dấu cách trước mã bill) | User chọn "Theo Type từng dòng" |
| 323302027 VÉ BUFFET LINE NƯỚC ĂN SÁNG: Loại THCP = Vé Buffet, Mã THCP gán sẵn = 323302027, Vé buffet tráng miệng = x | User: "tui gán nó là chính nó lun nhé" |
| Combo ăn sáng: Loại THCP = THCP; combo KM: Master = combo gốc; thêm vào sheet Combo từ productOption.xlsx | User: "nhờ bạn cập nhật lại DanhMucHang Hoá và Master" |

## 7. Changed / rejected
- Gợi ý PXK theo số lớn nhất (v1.7, ra PXK0183060) → theo kỳ liền trước (ra PXK0011289)
- Lý do xuất ăn sáng luôn "Ăn sáng ALACARTE" → theo Type từng dòng (user chọn)
- 323302027 vào combo trong bill → Vé Buffet, THCP chính nó (user đổi ý)
- "Sai thì reject cả bản" → "sai thì thay thế" (thay phần sai)
- ❌ Force-push để làm lại nhánh sau khi PR merge: bị hệ thống chặn; dùng merge thường thay thế

## 8. Data & facts (exact)
**Số PXK (`SoPXK_da_dung.json`):**
| Kỳ | Dải PXK | Số bill |
|---|---|---|
| 07/12/2026 | 182924 – 183059 (nghi nhập nhầm; nếu nối dải thì ~10833–10968) | 136 |
| 08/12/2026 | 10969 – 11123 | 155 |
| 09/12/2026 | 11124 – 11288 | 165 |
| 10/12/2026 | 11289 – 11478 (PXK0011289 → PXK0011478) | 190 |
| 16/12/2026 | 12704 – 12856 | 153 |

**Combo ăn sáng (KAS productOption.xlsx = danh sách combo; productCombo.xlsx = option combo, không có món ăn sáng):**
| Mã | Tên | Loại THCP | Master |
|---|---|---|---|
| 310602000 | COMBO BẮC DIMSUM | THCP | |
| 310602001 | COMBO HƯƠNG GIANG | THCP | |
| 310602002 | COMBO SÀI GÒN HOA LỆ | THCP | |
| 310602003 | COMBO HONGKONG | THCP | |
| 310602004 | COMBO CHINGHONG (thêm mới vào HangHoa) | THCP | |
| 310602005 | COMBO DIMSUM HẢI SẢN (thêm mới vào HangHoa) | THCP | |
| 999902024 | COMBO BẮC DIMSUM - Hàng khuyến mãi | THCP | 310602000 |
| 999902025 | COMBO SÀI GÒN HOA LỆ - Hàng khuyến mãi | THCP | 310602002 |
| 999902026 | COMBO CHINGHONG - Hàng khuyến mãi | THCP | 310602004 |
- Món ăn sáng: Mã thống kê `ĂN SÁNG`, kho 155, TK giá vốn 6321, TK kho 1551.
- Bill ăn sáng 16/12: P7007230, P7007231, P7007232, P7007233, P7007234 (58 dòng KAS).
- P7007238: có 999902024 + 999902026 nhưng Kênh bán khác → không ghi chữ "Ăn sáng".
- Kết quả kiểm thử v1.8 vs v1.9 (cùng DanhMuc): kỳ 07–10/12 giống hệt; 16/12 chỉ khác BQ 12 ô + Z 46 ô.
- DanhMuc cũ vs mới (v1.9, 16/12): ImportBH giống hệt; tổng SL XK 4.862 không đổi; 6 bill đổi THCP/Z; XK 2.692 → 2.700 dòng (tách SL giữa 2 combo).

## 9. People, terms & names
- **People:** Người dùng: kế toán doanh thu 4M F&B.
- **Terms & nicknames:** KAS = phần mềm bán hàng; HĐĐT = hóa đơn điện tử; PXK = phiếu xuất kho; THCP = đối tượng tập hợp chi phí; BHXK = bán hàng xuất kho; bill gộp = nhiều bill xuất chung 1 HĐ; CanXuLy = sheet việc cần xử lý trong KetQua.
- **Names in use:** repo `DavidVuSG/4M-F-B`; nhánh `claude/fervent-wozniak-2iz4z0`; thư mục `ImportBH/<dd.mm.yyyy>/`; file `bhxk.py`, `DanhMuc_BHXK.xlsx` (sheet HuongDan, HangHoa, Combo, POS, KhuyenMai, TenKH_MISA, CaiDat, DS_Chon), `SoPXK_da_dung.json`, `Tao_BHXK.bat`; lệnh `python bhxk.py <thư mục> --pxk <số>`.

## 10. Work state
| Item | Status | Version / location | Notes |
|---|---|---|---|
| bhxk.py v1.8 (gợi ý PXK, cột I mã bill, sửa lỗi K–N) | final, đã merge | `main`, PR #24 + #25 | |
| bhxk.py v1.9 (ăn sáng) | final, đã merge (baseline hiện tại) | `ImportBH/16.12.2026/bhxk.py`, PR #45 | đã kiểm thử 5 kỳ |
| DanhMuc_BHXK.xlsx (combo ăn sáng) | final, đã merge | `ImportBH/16.12.2026/DanhMuc_BHXK.xlsx`, PR #45 | cần chép sang thư mục BAO CAO COMBO |
| Skill `bhxk` (SKILL.md, HANDOFF.md, scripts/kiemthu_bhxk.py, scripts/danhmuc_xml.py) | final | `.claude/skills/bhxk/` | dùng cho phiên mới |
| Kỳ 07/12/2026 dải PXK | chưa xử lý | `ImportBH/07.12.2026/SoPXK_da_dung.json` | user cần xác nhận số thật trên MISA |

## 11. Next steps
1. **Next action:** Hỏi user việc tiếp theo (kỳ mới cần chạy / sửa gì). Mọi thay đổi `bhxk.py` phải chạy `scripts/kiemthu_bhxk.py` trên mọi kỳ trước khi push.
2. Nhắc user chép DanhMuc mới sang thư mục BAO CAO COMBO (HuongDan mục 6).
3. Hỏi user về bill P7007238 (combo ăn sáng nhưng Kênh bán khác) có cần ghi "Ăn sáng" không.

## 12. Open questions ⚠️
- P7007238 có combo ăn sáng khuyến mãi nhưng Kênh bán không phải KHU ĂN SÁNG: giữ như hiện tại, hay coi là bill ăn sáng (nhận theo mã hàng / Mã thống kê ĂN SÁNG)?
- Kỳ 07/12/2026: dải PXK0182924–PXK0183059 có phải nhập nhầm không, có cần sửa json / phiếu trên MISA?

## 13. Re-attach checklist
- [ ] Không cần đính kèm: mọi file nằm trong repo `DavidVuSG/4M-F-B` (nhánh `main`); skill và handoff ở `.claude/skills/bhxk/`. Khi có kỳ mới, user tải thư mục `ImportBH/<dd.mm.yyyy>/` lên repo.

---
<sub>Audit: 13/13 sections · 5 rules · 3 corrections · 30 data points · secrets removed: none found · generated by active-memory</sub>
