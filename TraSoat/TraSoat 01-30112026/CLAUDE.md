# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A bank-reconciliation ("tra soát / đối soát") workspace for one period (here 01–30/11/2026) of a multi-POS F&B business. It isn't a software project: there is no git, no build, no tests and no linter. It holds two standalone Python scripts (pandas + openpyxl) and the Excel input/output files they work on. Users are Vietnamese accountants who double-click the `.bat` files on Windows. Comments and identifiers are in unaccented Vietnamese. User-facing output (prints, sheet text) is in accented Vietnamese.

## Running

```bash
# 1. Reconciliation: needs KAS, ACB, SMP, SMP_CK, MaThongKe (.xlsx/.xlsm/.xls, name matched case-insensitively) in the folder
python doi_chieu.py [THU_MUC]                       # -> KetQua_DoiChieu.xlsx
python doi_chieu.py KAS.xlsx ACB.xlsx SMP.xlsx SMP_CK.xlsx MaThongKe.xlsx OUT.xlsx [--import 11/11/2026 15/11/2026] [--so ACB=9,SMP=10,CTNB=8,PT=11,PC=9]

# 1b. Revenue reconciliation with only KAS + ACB + SMP (no MaThongKe / SMP_CK) -> KetQua_DoiSoat.xlsx
python doi_soat_doanh_thu.py [THU_MUC]               # or Chay_DoiSoat.bat

# 1c. MISA import files from doi_soat_doanh_thu results (KAS + ACB + SMP + MaThongKe; no SMP_CK / KetQua_DoiChieu)
python tao_import_doanh_thu.py [THU_MUC] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--so ...]   # or Tao_Import_DoanhThu.bat

# 2. MISA import files: needs ACB + MaThongKe; uses SMP_CK and KetQua_DoiChieu when present
python tao_import.py [THU_MUC] [--tu dd/mm/yyyy] [--den dd/mm/yyyy] [--so ACB=9,PC=9,PT=11,SMP=10,CTNB=8]
```

`Chay_DoiChieu.bat` and `Tao_Import.bat` do the same thing on Windows (`chcp 65001`, prefer `py`, fall back to `python`). When stdin is a TTY, the scripts prompt for dates and starting voucher numbers. Otherwise they use the suggested defaults. To check a change, run the script on the real files in the folder and open the output workbook. Close any output file that is open in Excel first, because the script refuses to overwrite it. For a quick syntax check without input files, run `python -m py_compile doi_chieu.py tao_import.py`. In folder mode, `doi_chieu.py` exits if any of its 5 inputs is missing (SMP_CK included). `tao_import.py` only skips the vouchers whose input is missing.

The reporting year and months come from the KAS bill dates. `load_acb` keeps ACB lines from those months plus the month before each one, so deposits for the previous month's sales still get matched.

## Pipeline and data model

Order: `Gop_SaoKe` (an external step that is not in this folder; it adds the `Hình thức` column to `ACB.xlsx`) → `doi_chieu.py` → `tao_import.py`. `tao_import.py` reads the `Tien mat` sheet of `KetQua_DoiChieu.xlsx`, so the reconciliation must run first.

Input files:
- **KAS**: the POS bill export (header on row 4). Bill code regex `P\d{7}`. The first 2 characters are the POS (`P1`…`P9`).
- **ACB**: the bank statement (header on row 2). Users fill in two optional columns by hand. `Hình thức` (CK/DTTM/SMP) overrides the auto-classification. `Bill` supplies a bill code for CK lines that lack one.
- **SMP / SMP_CK**: SmartPay card transactions and the emailed SmartPay payout list. An optional `Mã bill` column in SMP_CK overrides the bill code parsed from `Mô tả`.
- **MaThongKe**: the POS master data (account numbers, MISA unit/customer/account codes, SmartPay merchant IDs). The new layout has sheet `POS` (header on row 2) plus sheet `HangSo` for constants. The legacy layout uses columns AE:AT of the first sheet. Column names are matched after NFC normalisation, ignoring case and whitespace. Both scripts support both layouts.

`doi_chieu.py` is bill-centric. It classifies every KAS bill as **SMP** (on SmartPay), **CK** (bill code found in an ACB transfer), **Free** (KOC/Test/R&D, or a 0đ bill) or **DTTM** (cash; everything else). It then reconciles:
- SMP and CK per bill;
- DTTM per POS × sale date. The sale date is parsed out of free-text deposit notes by `ngay_nop()`, a heuristic date parser that accepts a date 0–6 days before the transaction. If the note has no date, it uses deposit time: before 12:00 counts as the previous day;
- SmartPay payout batches against ACB `SMP THANH TOAN` lines.

Unmatched money gets candidate-bill suggestions. A difference of ≤1.000đ counts as matched (`LAM_TRON`). Output sheets: Tong quan / Can xu ly / Chi tiet bill / Tien mat / SMP ve ACB / Tien ve chua khop.

`doi_soat_doanh_thu.py` is a standalone alternative to `doi_chieu.py` and shares no code with it. It needs no MaThongKe and no SMP_CK. A bill's payment method comes from KAS itself: `Tiền khách trả` is cash, and `Chuyển khoản` is CK or SMP. POS comes from ACB's `POS` column or from the bill prefix, and the SMP `Mã chi nhánh` → POS mapping is learned from matched bills. Bills are grouped by business day (`GIO_CHOT`: a bill closed before 05:00 counts toward the previous day). This fixed most cash mismatches. A bill code typed wrong in ACB or SMP is reassigned automatically when exactly one unpaid bill matches: same POS, same amount, code differs by ≤2 characters (Levenshtein). Besides status sheets, it writes `DoiTru CK / TM / SMP` sheets. Each row pairs one statement line with a bill, for offsetting vouchers (đối trừ chứng từ) in MISA. Cash deposits are split across that POS × day's cash bills in order of bill close time. SmartPay payouts to ACB are deliberately not checked, because the user treats them as always correct.

`tao_import.py` builds aggregated MISA import files, one row per voucher (per POS × date, not per bill). Bill-level matching is done by hand in MISA. Voucher types are NTTK ACB, PCTM, PTTM, NTTK SMP and CTNB SMP (see the module docstring for the debit/credit accounts). Voucher number format: `<prefix>/Pxx/<yymm>/<n>`. All POS share one number per date, and the number goes up by 1 per later date. The suggested starting number comes from MISA ledger exports in the folder (`So_tien_gui_ngan_hang*.xlsx`, `So_nhat_ky_thu_tien*.xlsx`). Dates that already appear in those ledgers are skipped so they are not imported twice. ACB value dates that are not complete yet are deferred.

`tao_import_doanh_thu.py` reruns `doi_soat()` and writes the same MISA import files as `tao_import.py`, reusing its templates, `chon_so` and `sheet_import` by import. The per-day MISA format is the one the user imported for 20–27/11. ACB interest lines ("LAI NHAP VON") become separate `NTTK/ACB/yymm/00N` vouchers credited to 515, not 131. PTTM comes from the statement-adjusted cash in `doi_soat`, dated by the bill's open date (the `Giờ vào` date), to match the user's cash ledger. Existing PT numbers and dates are read from `So_ke_toan_chi_tiet_quy_tien_mat*.xlsx`. NTTK SMP is dated by sale date like PTTM: the user treats a card swipe as money received, just like cash in hand (confirmed 14/12/2026). Each successful SMP.xlsx GD goes to its bill's open date (`Giờ vào`) and POS. A GD whose bill code is not in KAS falls back to the business day of the GD time and the POS of its `Mã chi nhánh`. This matched MISA 01–08/11 exactly. MISA 09–27/11 was entered by payout date and is wrong. CTNB SMP stays dated by the ACB value date: each ACB "SMP THANH TOAN" line equals the sum of the oldest unpaid consecutive `Ngày Quyết Toán` days (dated before the payout) in SMP.xlsx, split per POS, without SMP_CK. Any remainder (usually last month's GDs) is listed under "Khong dua vao import". Checked against the MISA ledger for 20–27/11: 0 differences for NTTK ACB, CTNB SMP, PC and PTTM.

## Gotchas

- Code is duplicated between the two scripts: `load_master`/`_pos_table`, `load_acb`, `load_smp_ck`, the MISA column templates (`H_TK`, `H_SMP`, `H_CTNB`, `H_PT`, `H_PC`, widths) and `sheet_import`. `doi_chieu.py --import` holds an older import path (`xuat_import`, which tracks numbers in `SoCT_da_dung.json`). `tao_import.py` is the current one. When you change shared logic or the MISA column layout, update both copies. The column-width lists already differ slightly between them.
- The MISA import headers, column order, widths and formats (`ACC`, `DMY`, yellow header fill) must stay exactly as they are, because MISA's importer depends on them.
- Parsing depends on exact Vietnamese column names in the source exports (e.g. `Số tiền gửi vào`, `Ngày giao dịch` as `%d/%m/%Y %H:%M:%S`, `Ngay CK` as `%d.%m.%Y`).
- `2026_11 BAO CAO DOANH THU POS*.xlsx` is a reference report. Neither script reads it.
- `graphify-out/` is a generated knowledge graph of this folder (the `/graphify` skill). It is not an input or an output of the scripts.
