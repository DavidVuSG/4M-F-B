# active-memory handoff: Dự toán doanh thu & tiền thu 131 – 4M F&B

**Handoff #2** · 2026-12-17 · Lineage: #1 (2026-12-17): xây script dự toán tháng + năm 2027, thêm tiền thu 131, README, PR #40 và #48 đã merge; #2 (2026-12-17): thêm sheet POS_TK131 vào báo cáo năm, mở PR #49 (README + handoff + POS_TK131), đang theo dõi

## 0. Instructions for Claude (read first)

You are continuing work from a previous chat. That chat is gone; this file is the complete context and the source of truth.

1. Read this whole file before replying.
2. Follow sections 3 (Style), 4 (Hard rules) and 5 (Corrections) in every reply, for the rest of this chat. They override your defaults.
3. Use the values in section 8 exactly. Never round, re-estimate, or "correct" them.
4. Do not suggest anything listed in section 7 (Changed / rejected) again unless the user brings it up.
5. Code word: None active. If the user types /amcodeword, start every reply with the phrase they choose (default "Yes Boss!").
6. Your first reply: at most 5 lines covering the goal, the current state, and the next step (section 11). Mention any files from section 13 that were not attached. Ask the questions in section 12 if there are any. End with "Ready to continue with <next step>?" Then wait for the user's go.

## 1. Mission
- **Goal:** Báo cáo theo dõi doanh thu theo ngày (TR, 131) + dự toán cả tháng; dự toán năm 2027; dự toán tiền thu 131 (tiền mặt / CK ACB / SMP) cho tháng và năm.
- **Done looks like:** user chỉ cần xuất sổ MISA, bỏ vào thư mục `Du Toan DOANH THU`, bấm `.bat` là ra báo cáo Excel; số thực tế khớp MISA 100%; dự toán có tham số user tự nhập (tăng trưởng, kịch bản xác suất).
- **Why it matters / context:** kế toán doanh thu chuỗi nhà hàng 4M F&B (9 POS), cần ước số cuối tháng/cuối năm, cuối năm có thể tăng trưởng.

## 2. About the user (as relevant to this work)
- Kế toán doanh thu 4M F&B; dùng MISA, Excel, Windows (chạy file `.bat`).
- Repo GitHub `DavidVuSG/4M-F-B`; user upload file Excel thẳng lên `main` qua GitHub.
- Gọi user là "anh"; Claude xưng "tui".

## 3. Style & communication
- **Language:** tiếng Việt (CLAUDE.md: "Trả lời user bằng tiếng Việt.").
- **Tone:** thân mật, thẳng, xưng "tui" – gọi "anh".
- **Reply length:** ngắn gọn; câu kết luận số chính đầu tiên, sau đó bảng số + cách tính + lưu ý.
- **Formatting:** markdown, bảng số dùng dấu chấm ngăn nghìn kiểu VN (6.531.439.522), tỷ lệ dấu phẩy (98,6%); không emoji.
- **Working style:** user cho tự do chọn cách tính đúng nhất ("bạn có quyền tự do"); làm xong thì push lên nhánh; chỉ tạo PR khi user nói "pr and push".
- **Avoid:** thuật ngữ code khi giải thích cho user; dự toán chưa kiểm thử ngược (backtest).
- Ponytail mode đang bật (level full): thay đổi nhỏ nhất đủ việc, cuối reply 1–2 dòng nêu cái chưa làm / rủi ro.

## 4. Hard rules (word for word)
1. "Trả lời user bằng tiếng Việt." (CLAUDE.md)
2. "ImportBH (bhxk.py, DanhMuc_BHXK.xlsx, file import Bán hàng / Xuất kho MISA): đọc skill `.claude/skills/bhxk/SKILL.md` và `.claude/skills/bhxk/HANDOFF.md` trước khi làm." (CLAUDE.md)
3. "Mọi thay đổi `bhxk.py` phải chạy kiểm thử hồi quy (`.claude/skills/bhxk/scripts/kiemthu_bhxk.py`) so với bản đã được user chấp nhận, trên mọi kỳ, trước khi push." (CLAUDE.md)
4. Phát triển trên nhánh `claude/festive-ride-o59dw8`; không tạo PR trừ khi user yêu cầu.
5. 131 dự toán phải luôn = 5111 − 521 + VAT (đã có assert trong code).

## 5. Corrections log
| # | Claude did | The user wanted |
|---|---|---|
| 1 | Dự toán 131 bằng TB trực tiếp 131, không có dòng 521 | User hỏi "bạn dự toán đc 521 lun hả sao tính ra 131 vậy" → dự toán từng thành phần 5111, 521, VAT rồi cộng ra 131 |
| 2 | Chỉ dùng số tháng 12 để dự toán | User upload T10–T11 (`So_chi_tiet_ban_hang (19).xlsx`) → dùng lịch sử nhiều tháng, backtest |
| 3 | Dự toán cố định | User muốn "thêm các yếu tố để user nhập như là mức tăng trưởng xác suất, vì cuối năm có thể tăng trưởng" → file ThamSo |

## 6. Decisions
| Decision | Why |
|---|---|
| Tháng: 5111 = TB 4 ngày cùng thứ gần nhất từng POS, bỏ ngày sự kiện (doanh số chuỗi > 1,4 × trung vị cùng thứ, cần ≥3 quan sát) | backtest tốt nhất, sai số cả tháng ~3,7% |
| 521, VAT theo tỷ lệ lũy kế tháng từng POS (tháng <7 ngày thì 28 ngày gần nhất) | giữ cơ cấu CK/VAT thực tế |
| Năm: mức nền 6 tháng gần nhất bỏ mùa vụ × mùa vụ × ngày quy đổi; KHÔNG ngoại suy xu hướng | tăng trưởng cùng cửa hàng chững lại (Q4 +0,2%) |
| % 521 năm: 12 tháng gần nhất; cửa hàng <6 tháng dùng % chuỗi | tránh CTKM khai trương làm méo |
| Cửa hàng "chạy đủ năm" = có doanh số tháng 12 năm (nam−2) | POS007 bị tính nhầm trước đó |
| Tiền thu: TM & SMP về trong ngày; ACB T7 50% trong ngày, còn lại + CN sang T2 | theo sổ, ACB CN luôn = 0 |
| Tỷ lệ kênh: tháng 56 ngày gần nhất / năm 6 tháng, từng POS | user's call (Claude chọn, user chấp nhận) |
| Sheet POS_TK131 chỉ ở báo cáo năm (không làm cho báo cáo tháng) | user: "dự toán tiền bạn tạo sheet POS_TK131 theo tháng lun nhé" → hiểu là POS × tháng trong báo cáo năm |

## 7. Changed / rejected
- TB trực tiếp 131 → dự toán 5111/521/VAT riêng (user hỏi về 521)
- Chỉ TB trong tháng → TB 4 tuần cùng thứ xuyên tháng, bỏ ngày sự kiện (sau khi có dữ liệu T10–T11)
- `HE_SO_NGAY_DAC_BIET`, `KE_HOACH_TR_THANG` trong code → file `ThamSo_DuToan.xlsx`
- ❌ Ngoại suy xu hướng +1,44%/tháng cho năm 2027 (tăng trưởng đã chững)

## 8. Data & facts (exact)
**Dự toán tháng 12/2026 (số thực tế tới 14/12):**
| | Thực tế tới 14/12 | Dự toán cả tháng |
|---|---:|---:|
| 5111 | 3.129.897.296 | 6.613.905.694 |
| 521 | 229.799.286 | 481.444.203 |
| TR | 2.900.098.010 | 6.132.461.491 |
| VAT | 233.049.896 | – |
| 131 | 3.133.147.906 | 6.625.250.247 (kỳ vọng 6.668.901.526) |

**Tiền thu 131 tháng 12:** thực tế tới 13/12 2.593.633.665 + dự toán 3.937.805.857 = 6.531.439.522 (98,6% của 131); TM 1.078 tr, ACB 3.766 tr, SMP 1.688 tr; backtest T11 −1,3%.

**Năm 2027:**
| | Số |
|---|---:|
| 511 năm 2026 | 82.259.196.287 |
| 511 năm 2027 | 90.325.927.091 (+9,8%; 6 CH cũ −1,1%) |
| 521 | 6.924.350.275 |
| TR | 83.401.576.816 |
| 131 | 90.073.702.962 (kỳ vọng 91.199.624.249) |
| Tiền thu | 90.031.699.452 cơ sở / 91.157.095.695 kỳ vọng |
| Kênh | TM 15,87 tỷ (17,6%), ACB 50,25 tỷ (55,8%), SMP 23,91 tỷ (26,5%) |
- Backtest năm 6 tháng: 7,6%; tiền thu năm T1–T11/2026: 2,7%.
- Hệ số thứ: T2 .62, T3 .70, T4 .71, T5 .81, T6 .99, T7 1.57, CN 1.61.
- Ngày sự kiện: 19/10, 20/10 (×3,5), 21/10, 20/11 (×1,4), 24/11 (×3,4); TR dôi ra ~548 tr (T10), ~448 tr (T11).
- Kịch bản mặc định: Thấp −5% 25%, Cơ sở 0% 50%, Cao +10% 25%. VAT 8%. Lịch sử 131 ≈ (511−521)×1,08.

## 9. People, terms & names
- **People:** user (kế toán, chủ repo DavidVuSG/4M-F-B).
- **Terms:** TR = doanh thu thuần (5111 − 521 − trả lại − giảm giá); 131 = Tổng thanh toán = TR + VAT; POS001…POS009 = cửa hàng; SMP = thanh toán thẻ; NTTK = chứng từ nộp tiền tài khoản; "kỳ vọng" = Σ xác suất × kịch bản; "ngày quy đổi" = Σ hệ số thứ trong tháng.
- **Names:** `du_toan_doanh_thu.py`, `du_toan_nam.py`, `Chay_DuToan.bat`, `Chay_DuToan_Nam.bat`, `ThamSo_DuToan.xlsx`, `ThamSo_DuToan_Nam.xlsx`, `BaoCao_DuToan_DoanhThu.xlsx`, `BaoCao_DuToan_Nam.xlsx`, `../BaoCaoKinhDoanh/BaoCao_TongThe_511.xlsx`.

## 10. Work state
| Item | Status | Version / location | Notes |
|---|---|---|---|
| Dự toán tháng + tiền thu | final, đã merge | `Du Toan DOANH THU/du_toan_doanh_thu.py`, PR #40, #48 | chưa tính ngày lễ ngân hàng |
| Dự toán năm 2027 + tiền thu | final, đã merge | `Du Toan DOANH THU/du_toan_nam.py` | VAT 8% chờ xác nhận |
| Sheet `POS_TK131` (năm) | xong, chờ merge | `BaoCao_DuToan_Nam.xlsx`, PR https://github.com/DavidVuSG/4M-F-B/pull/49 | mỗi POS 6 dòng × T01–T12 + Năm: 131 phát sinh, Thu tiền mặt, Thu CK ACB, Thu SMP, TỔNG THU, 131 còn lại (PS - thu); có khối TỔNG; CH mới có dòng `MỚI:<tên>` |
| PR #49 | open, mergeable clean, chưa có review/CI | nhánh `claude/festive-ride-o59dw8` → `main` | Claude không tự merge; user merge |
| README hướng dẫn dữ liệu | mới | `Du Toan DOANH THU/README.md` | danh sách file cần, cột bắt buộc, cách chạy |
| Lỗi audit (chưa sửa) | not started | – | xem section 11 |

**Dữ liệu cần để chạy (chi tiết ở README.md):**
| File | Xuất từ MISA | Kỳ | Bắt buộc |
|---|---|---|---|
| `So_chi_tiet_ban_hang.xlsx` | Sổ chi tiết bán hàng | tháng đang chạy | Có |
| `So_chi_tiet_ban_hang*.xlsx` khác | như trên | ≥2 tháng trước | Nên có |
| `So_tien_gui_ngan_hang*.xlsx` | Sổ tiền gửi ngân hàng | đầu năm → nay (≥8 tuần) | cho tiền thu |
| `So_ke_toan_chi_tiet_quy_tien_mat*.xlsx` | Sổ chi tiết quỹ tiền mặt 1111 | như trên | cho tiền thu |
| `../BaoCaoKinhDoanh/BaoCao_TongThe_511.xlsx` | tạo bằng `TaoBaoCao511.bat` | T01/2025 → nay | Có (năm) |

## 11. Next steps
1. **Next action:** kiểm tra PR #49 đã merge chưa (`gh api repos/DavidVuSG/4M-F-B/pulls/49`); nếu đã merge thì làm mới nhánh `claude/festive-ride-o59dw8` từ `origin/main` trước khi sửa tiếp. Sau đó hỏi user có muốn sửa lỗi audit #1: `PhiNganHang/tao_unc_phi_fb.py` gọi `ghep` sau khi lọc ngày → có thể dùng lại hoá đơn tháng trước và bỏ sót hoá đơn mới (sửa: gọi `ghep` trước khi lọc).
2. Trước tháng 1/2027: sửa `du_toan_nam.py` lấy `nam` từ tháng "Thực tế" cuối (chạy tháng 1 đang ra 2028); cảnh báo khi `ThamSo_DuToan.xlsx` thuộc tháng cũ.
3. Thêm ngày nghỉ ngân hàng (1/1, Tết 06/02/2027) vào `ngay_ve` cho tiền thu ACB.
4. Các lỗi audit khác: bhxk `lich_su` nuốt JSON hỏng / `luu_pxk` không atomic; chưa có test ghép UNC; `ImportBH/bhxk.py` v1.5 cũ; `tao_unc_phi_fb.py` trùng; `du_toan_nam` đọc 14MB chỉ để lấy hệ số thứ; dung lượng repo.

## 12. Open questions ⚠️
- VAT năm 2027: 8% hay 10% (giảm 2% có được gia hạn sau 2026?) – chưa xác minh.
- Ngày 24/11/2026 (×3,4 doanh số, cả 9 POS) là sự kiện gì?
- POS_TK131 có cần thêm vào báo cáo tháng (POS × ngày) không? Chưa hỏi.
- Hệ số Noel 24/12 và 31/12: Claude gợi ý +100% đến +150%, user chưa nhập.

## 13. Re-attach checklist
- Nothing to attach (mọi file đã nằm trên `main` của repo `DavidVuSG/4M-F-B`, thư mục `Du Toan DOANH THU`). Nếu chạy chat mới ngoài repo: đính kèm các file ở bảng section 10.

---
<sub>Audit: 13/13 sections · 5 rules · 3 corrections · 42 data points · secrets removed: none found · generated by active-memory</sub>
