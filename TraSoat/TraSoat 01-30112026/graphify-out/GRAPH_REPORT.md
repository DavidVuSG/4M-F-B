# Graph Report - TraSoat 01-30112026  (2026-12-01)

## Corpus Check
- Corpus is ~13,904 words - fits in a single context window. You may not need a graph.

## Summary
- 118 nodes · 260 edges · 15 communities (12 shown, 3 thin omitted)
- Extraction: 95% EXTRACTED · 5% INFERRED · 0% AMBIGUOUS · INFERRED: 14 edges (avg confidence: 0.84)
- Token cost: 65,089 input · 0 output

## Community Hubs (Navigation)
- Legacy MISA Import (doi_chieu)
- Reconciliation Excel Output
- Reconciliation Inputs & Rules
- ACB Cash Deposit Parsing
- Core Bill Reconciliation
- tao_import Module & Vouchers
- SmartPay Loading & Legacy Numbering
- Import Numbering & Checks
- Cash Sheet Handoff
- MISA Ledger Dedup
- POS Master Data (tao_import)
- POS Master Data (doi_chieu)
- Workspace Overview
- Business Day Helper
- Subset-Sum Matching

## God Nodes (most connected - your core abstractions)
1. `main()` - 20 edges
2. `main()` - 19 edges
3. `xuat_import()` - 15 edges
4. `doi_chieu()` - 14 edges
5. `put()` - 9 edges
6. `load_acb()` - 8 edges
7. `widths()` - 8 edges
8. `sheet_chi_tiet()` - 8 edges
9. `_pos_table()` - 7 edges
10. `ngay_nop()` - 7 edges

## Surprising Connections (you probably didn't know these)
- `doi_chieu()` --implements--> `Bill classification SMP / CK / Free / DTTM`  [INFERRED]
  doi_chieu.py → CLAUDE.md
- `xuat_import()` --implements--> `MISA voucher types NTTK ACB / PCTM / PTTM / NTTK SMP / CTNB SMP`  [INFERRED]
  doi_chieu.py → CLAUDE.md
- `load_so_misa()` --references--> `MISA ledger exports (So_tien_gui_ngan_hang*, So_nhat_ky_thu_tien*)`  [INFERRED]
  tao_import.py → CLAUDE.md
- `load_master()` --references--> `MaThongKe POS master data (POS / HangSo sheets, legacy AE:AT layout)`  [INFERRED]
  doi_chieu.py → CLAUDE.md
- `ngay_nop()` --implements--> `DTTM cash reconciliation per POS x sale date`  [EXTRACTED]
  doi_chieu.py → CLAUDE.md

## Import Cycles
- None detected.

## Hyperedges (group relationships)
- **Gop_SaoKe -> doi_chieu -> KetQua_DoiChieu -> tao_import pipeline** — claude_gop_saoke, claude_acb_input, doi_chieu, claude_ketqua_doichieu, tao_import [EXTRACTED 1.00]
- **Five required doi_chieu inputs** — claude_kas_input, claude_acb_input, claude_smp_input, claude_smp_ck_input, claude_mathongke_input [EXTRACTED 1.00]
- **Logic duplicated across doi_chieu.py and tao_import.py** — doi_chieu_load_master, tao_import_load_master, doi_chieu_load_acb, tao_import_load_acb, doi_chieu_load_smp_ck, tao_import_load_smp_ck, doi_chieu_sheet_import, tao_import_sheet_import, claude_misa_import_templates [EXTRACTED 1.00]

## Communities (15 total, 3 thin omitted)

### Community 0 - "Legacy MISA Import (doi_chieu)"
Cohesion: 0.15
Nodes (9): MISA column templates H_TK / H_SMP / H_CTNB / H_PT / H_PC, MISA voucher types NTTK ACB / PCTM / PTTM / NTTK SMP / CTNB SMP, SoCT_da_dung.json (legacy voucher number tracking), _ghi_so_da_dung(), ma_pos(), sheet_import(), stt_hieu_luc(), xuat_import() (+1 more)

### Community 1 - "Reconciliation Excel Output"
Cohesion: 0.35
Nodes (13): add_table(), cf_status(), hdr(), main(), put(), sheet_can_xu_ly(), sheet_chi_tiet(), sheet_chua_khop() (+5 more)

### Community 2 - "Reconciliation Inputs & Rules"
Cohesion: 0.20
Nodes (4): Chay_DoiChieu.bat, KAS POS bill export, SMP_CK SmartPay payout list, SMP SmartPay card transactions

### Community 3 - "ACB Cash Deposit Parsing"
Cohesion: 0.27
Nodes (6): ACB bank statement, Gop_SaoKe (external step adding Hinh thuc column), clean_note(), load_acb(), ngay_nop(), ngay_ban_nop()

### Community 4 - "Core Bill Reconciliation"
Cohesion: 0.20
Nodes (3): doi_chieu(), _ngan(), vnd()

### Community 6 - "SmartPay Loading & Legacy Numbering"
Cohesion: 0.22
Nodes (7): chon_so_bat_dau(), _doc_so_da_dung(), load_kas(), load_smp(), load_smp_all(), load_smp_ck(), load_smp_ck()

### Community 7 - "Import Numbering & Checks"
Cohesion: 0.22
Nodes (7): bang_kiem_tra(), chon_so(), luu(), ma_pos(), main(), vn(), vnd()

### Community 8 - "Cash Sheet Handoff"
Cohesion: 0.33
Nodes (4): KetQua_DoiChieu.xlsx (reconciliation output), doc_ngay(), load_acb(), load_tien_mat()

### Community 9 - "MISA Ledger Dedup"
Cohesion: 0.33
Nodes (3): MISA ledger exports (So_tien_gui_ngan_hang*, So_nhat_ky_thu_tien*), load_so_misa(), misa_vs_acb()

### Community 10 - "POS Master Data (tao_import)"
Cohesion: 0.50
Nodes (4): MaThongKe POS master data (POS / HangSo sheets, legacy AE:AT layout), load_master(), load_master(), _norm()

### Community 11 - "POS Master Data (doi_chieu)"
Cohesion: 0.50
Nodes (3): load_master_full(), _norm(), _pos_table()

### Community 12 - "Workspace Overview"
Cohesion: 0.67
Nodes (3): Bank reconciliation workspace (tra soat / doi soat, 01-30/11/2026), 2026_11 BAO CAO DOANH THU POS (reference report, unread), CLAUDE.md (TraSoat workspace guide)

## Knowledge Gaps
- **8 isolated node(s):** `Bank reconciliation workspace (tra soat / doi soat, 01-30/11/2026)`, `Chay_DoiChieu.bat`, `Tao_Import.bat`, `Gop_SaoKe (external step adding Hinh thuc column)`, `KAS POS bill export` (+3 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 39 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **3 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `doi_chieu()` connect `Core Bill Reconciliation` to `Reconciliation Excel Output`, `Reconciliation Inputs & Rules`, `SmartPay Loading & Legacy Numbering`, `Business Day Helper`, `Subset-Sum Matching`?**
  _High betweenness centrality (0.106) - this node is a cross-community bridge._
- **Are the 3 inferred relationships involving `xuat_import()` (e.g. with `MISA voucher types NTTK ACB / PCTM / PTTM / NTTK SMP / CTNB SMP` and `stt_hieu_luc()`) actually correct?**
  _`xuat_import()` has 3 INFERRED edges - model-reasoned connections that need verification._
- **What connects `Bank reconciliation workspace (tra soat / doi soat, 01-30/11/2026)`, `Chay_DoiChieu.bat`, `Tao_Import.bat` to the rest of the system?**
  _8 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Why does `xuat_import()` connect `Legacy MISA Import (doi_chieu)` to `Reconciliation Excel Output`, `Reconciliation Inputs & Rules`, `Core Bill Reconciliation`, `SmartPay Loading & Legacy Numbering`, `Import Numbering & Checks`?**
  _High betweenness centrality (0.100) - this node is a cross-community bridge._
- **Are the 4 inferred relationships involving `doi_chieu()` (e.g. with `Bill classification SMP / CK / Free / DTTM` and `hinh_thuc()`) actually correct?**
  _`doi_chieu()` has 4 INFERRED edges - model-reasoned connections that need verification._
- **Why does `main()` connect `Import Numbering & Checks` to `Legacy MISA Import (doi_chieu)`, `ACB Cash Deposit Parsing`, `tao_import Module & Vouchers`, `SmartPay Loading & Legacy Numbering`, `Cash Sheet Handoff`, `MISA Ledger Dedup`, `POS Master Data (tao_import)`?**
  _High betweenness centrality (0.083) - this node is a cross-community bridge._