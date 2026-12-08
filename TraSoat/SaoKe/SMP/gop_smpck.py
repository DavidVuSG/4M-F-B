"""Gop cac file SmartPay gui qua mail (SMARTNET_9800000231_HOTPOT RESKI_Thanh toan dd.mm.yyyy.xlsx) thanh SMP_CK.xlsx
(thay Power Query + doi ma chi nhanh sang ma POS bang tay).

Cach dung: bo cac file mail SmartPay cua thang vao thu muc (hoac thu muc con), cung cho voi MaThongKe.xlsx,
roi chay Gop_SMPCK.bat.
  - Doc sheet "Chi tiết GD" cua tung file; ngay chuyen khoan lay tu sheet "Total" (Ngày thanh toán),
    neu khong co thi lay tu ten file. Bo dong trung (cung Mã giao dịch thanh toán).
  - Kiem tra tong "Số tiền thực trả" va "Phí dịch vụ" tung file so voi sheet Total.
  - Mã POS theo Mã chi nhánh (MaThongKe sheet POS, cot "Mã SmartPay"; CN9 -> P9). Mã bill lay tu Mô tả.
  - Ghi chu: mo ta khong co ma bill, bill khac POS may ca the, trung bill. Bao ngay T2-T6 thieu file.
  - 2 cot cuoi "Mã chi nhánh", "Ngay CK" (dd.mm.yyyy) la cot doi_chieu.py doc -> khong xoa, khong doi ten.
"""
import glob
import os
import re
import sys
from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import Font, PatternFill

BILL_RE = re.compile(r"(?<![A-Z0-9])(P\d{7})(?!\d)")
COLS = ["Mã POS", "Mã bill", "Ngày chuyển khoản", "Ngày phát sinh giao dịch", "Mô tả", "Số tiền đơn hàng",
        "Số tiền thực trả", "Phí dịch vụ", "Ghi chú", "Mã chi nhánh", "Ngay CK"]
CAN = ["Mã chi nhánh", "Ngày phát sinh giao dịch", "Mã giao dịch thanh toán", "Số tiền đơn hàng",
       "Số tiền thực trả", "Phí dịch vụ", "Mô tả"]


def so(v):
    if v is None or v == "":
        return 0
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return 0


def ngay(v):
    if isinstance(v, datetime):
        return v
    s = str(v or "").strip()
    for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, f)
        except ValueError:
            pass
    return None


def bang_pos(mtk):
    """Mã SmartPay -> Mã POS tu MaThongKe (sheet POS, tieu de dong 2)."""
    wb = openpyxl.load_workbook(mtk, read_only=True, data_only=True)
    if "POS" not in wb.sheetnames:
        return {}
    rows = list(wb["POS"].iter_rows(values_only=True))
    h = [str(x).strip() if x else "" for x in rows[1]]
    try:
        i_pos, i_smp = h.index("Mã POS"), h.index("Mã SmartPay")
    except ValueError:
        return {}
    d = {}
    for r in rows[2:]:
        if r[i_pos]:
            p = str(r[i_pos]).strip()
            if r[i_smp]:
                d[str(r[i_smp]).strip()] = p
            d["CN" + p[1:]] = p  # file mail co luc ghi CN9
    return d


def doc_file(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ten = {s.strip().lower(): s for s in wb.sheetnames}
    ws = wb[ten["chi tiết gd"]] if "chi tiết gd" in ten else None
    if ws is None:
        return None
    ngay_ck, tong = None, None
    if "total" in ten:
        t = list(wb[ten["total"]].iter_rows(values_only=True))
        h = [str(x).strip() if x else "" for x in t[0]]
        if len(t) > 1 and "Ngày thanh toán" in h:
            ngay_ck = ngay(t[1][h.index("Ngày thanh toán")])
            ix_tt = next((i for i, x in enumerate(h) if x.startswith("Số tiền SmartNet thanh toán")), None)
            ix_phi = h.index("Phí dịch vụ (Merchant)") if "Phí dịch vụ (Merchant)" in h else None
            tong = dict(tt=so(t[1][ix_tt]) if ix_tt is not None else None,
                        phi=so(t[1][ix_phi]) if ix_phi is not None else None)
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", os.path.basename(path))
    ngay_ten = datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None
    rows = list(ws.iter_rows(values_only=True))
    h = [str(x).strip() if x else "" for x in rows[0]]
    thieu = [c for c in CAN if c not in h]
    if thieu:
        raise ValueError(f"thiếu cột {', '.join(thieu)}")
    ix = {c: h.index(c) for c in CAN}
    data = []
    for r in rows[1:]:
        if not r or not r[ix["Mã giao dịch thanh toán"]]:
            continue
        data.append({c: r[ix[c]] for c in CAN})
    return (ngay_ck or ngay_ten), ngay_ten, tong, data


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    thu_muc = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.getcwd()
    # ten file mail: "SMARTNET_9800000231_HOTPOT RESKI_Thanh toan 02.11.2026.xlsx" (dau cach hoac gach duoi deu duoc)
    files = sorted(f for f in glob.glob(os.path.join(thu_muc, "**", "*.xlsx"), recursive=True)
                   if not os.path.basename(f).startswith("~$")
                   and re.search(r"smartnet|thanh[ _]*toan", os.path.basename(f), re.I))
    if not files:
        print("Không thấy file SmartPay (tên có 'SMARTNET' hoặc 'Thanh toan') trong thư mục.")
        sys.exit(1)
    mtk = os.path.join(thu_muc, "MaThongKe.xlsx")
    smp_pos = bang_pos(mtk) if os.path.exists(mtk) else {}
    if not smp_pos:
        print("Cảnh báo: không đọc được Mã SmartPay → Mã POS trong MaThongKe.xlsx (sheet POS). Cột Mã POS sẽ trống.")

    print(f"GỘP FILE SMARTPAY — {len(files)} file")
    tat_ca, loi, ngay_co, doc = {}, 0, set(), []
    for f in files:
        try:
            kq = doc_file(f)
        except ValueError as e:
            print(f"  ! {os.path.basename(f)}: {e}, bỏ qua")
            loi += 1
            continue
        if kq is None:
            print(f"  ! {os.path.basename(f)}: không có sheet 'Chi tiết GD', bỏ qua")
            loi += 1
            continue
        if kq[0] is None:
            print(f"  ! {os.path.basename(f)}: không xác định được ngày chuyển khoản, bỏ qua")
            loi += 1
            continue
        doc.append(kq)
    for d, d_ten, tong, data in sorted(doc, key=lambda k: k[0]):
        tt, phi = sum(so(x["Số tiền thực trả"]) for x in data), sum(so(x["Phí dịch vụ"]) for x in data)
        ok = tong is None or ((tong["tt"] is None or abs(tong["tt"] - tt) < 1)
                              and (tong["phi"] is None or abs(tong["phi"] - phi) < 1))
        ghi = "✓ khớp sheet Total" if ok and tong else ("(không có sheet Total)" if ok else
                                                        f"✗ LỆCH sheet Total ({tong['tt']:,.0f} / phí {tong['phi']:,.0f})")
        if d_ten and d_ten.date() != d.date():
            ghi += f"  ! tên file ghi ngày {d_ten:%d/%m}"
        print(f"  CK {d:%d/%m/%Y}  {len(data):>4} GD  thực trả {tt:>15,.0f}  phí {phi:>11,.0f}  {ghi}")
        loi += not ok
        ngay_co.add(d.date())
        for x in data:
            x["NgayCK"] = d
            tat_ca[str(x["Mã giao dịch thanh toán"]).strip()] = x
    if not tat_ca:
        sys.exit(1)

    # ngay T2-T6 khong co file
    d0, d1 = min(ngay_co), max(ngay_co)
    thieu = [d0 + timedelta(i) for i in range((d1 - d0).days + 1)]
    thieu = [d for d in thieu if d.weekday() < 5 and d not in ngay_co]
    if thieu:
        print("  ! Không có file ngày (T2–T6): " + ", ".join(f"{d:%d/%m}" for d in thieu)
              + " — kiểm tra mail SmartPay (có thể SmartPay không chuyển ngày đó).")

    rows = sorted(tat_ca.values(), key=lambda x: (x["NgayCK"], smp_pos.get(str(x["Mã chi nhánh"]).strip(), "Z"),
                                                   ngay(x["Ngày phát sinh giao dịch"]) or datetime.min))
    dem_bill = {}
    for x in rows:
        b = BILL_RE.search(str(x["Mô tả"] or "").upper())
        x["Bill"] = b.group(1) if b else ""
        if x["Bill"]:
            dem_bill[x["Bill"]] = dem_bill.get(x["Bill"], 0) + 1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SMARTPAY"
    for j, c in enumerate(COLS, 1):
        cc = ws.cell(1, j, c)
        cc.font = Font(bold=True)
        if c in ("Mã chi nhánh", "Ngay CK"):
            cc.fill = PatternFill("solid", fgColor="D9D9D9")
    vang = PatternFill("solid", fgColor="FFF2CC")
    n_note = 0
    for i, x in enumerate(rows, 2):
        cn = str(x["Mã chi nhánh"] or "").strip()
        pos = smp_pos.get(cn, "")
        note = []
        if not pos:
            note.append(f"Mã chi nhánh {cn} không có trong MaThongKe")
        if not x["Bill"]:
            note.append("Mô tả không đúng mã bill" if str(x["Mô tả"] or "").strip() else "Mô tả trống, không có mã bill")
        elif pos and x["Bill"][:2] != pos:
            note.append(f"Bill thuộc {x['Bill'][:2]}, máy cà thẻ {pos}")
        if x["Bill"] and dem_bill[x["Bill"]] > 1:
            note.append(f"Bill cà {dem_bill[x['Bill']]} lần")
        gd = ngay(x["Ngày phát sinh giao dịch"])
        vals = [pos, x["Bill"], x["NgayCK"], gd or x["Ngày phát sinh giao dịch"], x["Mô tả"],
                so(x["Số tiền đơn hàng"]), so(x["Số tiền thực trả"]), so(x["Phí dịch vụ"]), "; ".join(note),
                cn, f"{x['NgayCK']:%d.%m.%Y}"]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)
        ws.cell(i, 3).number_format = "dd/mm/yyyy"
        ws.cell(i, 4).number_format = "dd/mm/yyyy hh:mm:ss"
        for j in (6, 7, 8):
            ws.cell(i, j).number_format = "#,##0"
        if note:
            n_note += 1
            for j in (1, 2, 9):
                ws.cell(i, j).fill = vang
    for c, w in zip("ABCDEFGHIJK", [8, 11, 12, 19, 14, 14, 14, 11, 40, 12, 11]):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:K{len(rows) + 1}"
    out = os.path.join(thu_muc, "SMP_CK.xlsx")
    try:
        wb.save(out)
    except PermissionError:
        print("Không ghi được SMP_CK.xlsx — đang mở trong Excel? Đóng file rồi chạy lại.")
        sys.exit(1)
    print()
    print(f"-> SMP_CK.xlsx: {len(rows)} GD, ngày chuyển {d0:%d/%m}–{d1:%d/%m}")
    if n_note:
        print(f"   {n_note} dòng có ghi chú (tô vàng) — xem cột Ghi chú.")
    if loi:
        print("   Có lỗi ở trên, kiểm tra lại file SmartPay.")


if __name__ == "__main__":
    main()
