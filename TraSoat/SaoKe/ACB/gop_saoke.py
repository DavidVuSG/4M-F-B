"""Gop sao ke ACB cua cac TK POS thanh 1 file ACB.xlsx (thay Power Query + VBA XacDinhHinhThuc_POS_Bill).

Cach dung: bo cac file sao ke tai tu ACB (ten co dang <STK>_SAOKE_TK_<tu>-<den>.xlsx) vao thu muc ky
(hoac thu muc con "SaoKe"), cung cho voi MaThongKe.xlsx, roi chay Gop_SaoKe.bat.
  - Doc tat ca file sao ke, bo dong trung (cung STK + So GD).
  - Kiem tra tong rut / tong gui tung file so voi dong tong tren dau sao ke.
  - Dien cot Hinh thuc | POS | Bill | Ghi chu y nhu VBA cu.
  - Neu da co ACB.xlsx: dong nao da co (cung STK + So GD) GIU NGUYEN 4 cot ban da sua; chi dong moi duoc dien tu dong
    (rieng dong cu con "CK khong co ma Bill" ma nay tu nhan duoc thi dien lai).
  - Ghi ACB.xlsx cung dang file cu (dong 1 SUBTOTAL, dong 2 tieu de, du lieu tu dong 3) -> doi_chieu.py doc nhu cu.
"""
import glob
import os
import re
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill

COLS = ["STK", "Ngày hiệu lực", "Ngày giao dịch", "Số GD", "Nội dung giao dịch", "Số tiền rút ra",
        "Số tiền gửi vào", "Hình thức", "POS", "Bill", "Ghi chú"]
NGAY_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")


# ---------------------------------------------------------------- doc file
def so(v):
    """'1,234.00' / 1234.0 / '' -> so (0 neu trong)."""
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def doc_sao_ke(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    stk, tong, hdr = None, None, None
    for i, r in enumerate(rows[:20]):
        t = " ".join(str(x) for x in r if x not in (None, ""))
        m = re.search(r"Số tài khoản.*?(\d{6,})", t)
        if m:
            stk = m.group(1)
        if "Tổng tiền rút ra" in t and i + 1 < len(rows):
            v = [x for x in rows[i + 1] if x not in (None, "")]
            if len(v) >= 4:
                tong = dict(dau=so(v[0]), rut=so(v[1]), gui=so(v[2]), cuoi=so(v[3]))
        if r and str(r[0]).strip() == "Ngày hiệu lực":
            hdr = i
            break
    if stk is None or hdr is None:
        return None
    data = []
    for r in rows[hdr + 1:]:
        if not r or not NGAY_RE.match(str(r[0]).strip()):
            continue
        data.append(dict(STK=stk, HL=str(r[0]).strip(), NGD=str(r[1]).strip(), SoGD=str(r[2]).strip(),
                         ND="" if r[3] is None else str(r[3]), Rut=so(r[4]), Gui=so(r[5])))
    return stk, tong, data


def bang_pos(mtk):
    """STK ACB -> Ma POS (P1..P9) tu MaThongKe (sheet POS, tieu de dong 2)."""
    wb = openpyxl.load_workbook(mtk, read_only=True, data_only=True)
    if "POS" not in wb.sheetnames:
        return {}
    rows = list(wb["POS"].iter_rows(values_only=True))
    h = [str(x).strip() if x else "" for x in rows[1]]
    try:
        i_pos, i_stk = h.index("Mã POS"), h.index("STK ACB")
    except ValueError:
        return {}
    return {str(r[i_stk]).strip(): str(r[i_pos]).strip() for r in rows[2:] if r[i_stk] and r[i_pos]}


# ---------------------------------------------------------------- phan loai (y nhu VBA)
def chuan_hoa(s):
    return " " + " ".join(re.sub(r"[^A-Z0-9]", " ", s.upper()).split()) + " "


def co_tu(sn, tu):
    return f" {tu} " in sn


def la_dttm(sn):
    # GNT = giao nop tien; DTTTM = POS go nham DTTM -> deu la DTTM
    if any(co_tu(sn, k) for k in ("NOP", "NOPK", "NTDT", "NDT", "DTTM", "DTTTM", "GNT", "DTHU", "DOANH THU",
                                  "TIEN MAT")):
        return True
    return any(re.match(r"^DT\d", t) for t in sn.split())


def tim_ma_bill(s):
    u, out = s.upper(), []
    for m in re.finditer(r"(?<![A-Z0-9])P\d{7}(?![A-Z0-9])", u):
        if m.group(0) not in out:
            out.append(m.group(0))
    if not out:
        # CK qua MOMO: ma GD MOMO dinh lien ma bill va chu phia sau, vd
        # "161835677082P1030609CHUYEN TIEN..." -> P1030609
        for m in re.finditer(r"(?<![A-Z0-9])\d{9,15}(P\d{7})(?!\d)", u):
            if m.group(1) not in out:
                out.append(m.group(1))
    return out


def lay_ca(sn):
    t, kq = sn.split(), []
    for i, x in enumerate(t):
        ca = ""
        if re.fullmatch(r"CA0?\d", x):
            ca = x[-1]
        elif x == "CA" and i + 1 < len(t) and re.fullmatch(r"0?\d", t[i + 1]):
            ca = t[i + 1][-1]
        if ca and ca not in kq:
            kq.append(ca)
    return "Ca " + "+".join(kq) if kq else ""


def phan_loai(rows, stk_pos):
    """rows theo thu tu se ghi ra file (dong Excel = 3 + chi so). Tra ve list (ht, pos, bill, note)."""
    da_gap, kq = {}, []
    for i, x in enumerate(rows):
        r = 3 + i
        sn, nd = chuan_hoa(x["ND"]), x["ND"]
        ht = bill = ""
        note = []
        pos = stk_pos.get(x["STK"], "")
        if not pos and x["STK"]:
            note.append("STK khong co trong MaThongKe")
        if x["Rut"] > 0:
            if co_tu(sn, "CHUYEN TIEN NOI BO"):
                ht = "CTNB"
            elif co_tu(sn, "FACEBK") or co_tu(sn, "FACEBOOK"):
                ht = "FACEBOOK"
            elif "TIKTOK" in sn:
                ht = "TIKTOK"
            elif co_tu(sn, "THU PHI") or co_tu(sn, "PHI DICH VU") or co_tu(sn, "PHI SMS"):
                ht = "Phí ngân hàng"
            else:
                ht = "CHI KHAC"
                note.append("Chi chua phan loai")
        elif x["Gui"] > 0:
            bills = tim_ma_bill(nd)
            if co_tu(sn, "SMP THANH TOAN"):
                ht = "SMP"
            elif bills:
                ht, bill = "CK", bills[0]
                if len(bills) > 1:
                    note.append("Nhieu ma Bill: " + ", ".join(bills))
                if pos and bill[:2] != pos:
                    note.append(f"Bill thuoc {bill[:2]}, khac POS {pos}")
                if bill in da_gap:
                    note.append(f"Trung Bill voi dong {da_gap[bill]}")
                else:
                    da_gap[bill] = r
            elif la_dttm(sn):
                ht = "DTTM"
                ca = lay_ca(sn)
                if ca:
                    note.append(ca)
            else:
                ht = "CK"
                note.append("CK khong co ma Bill")
        kq.append((ht, pos, bill, "; ".join(note)))
    return kq


# ---------------------------------------------------------------- file ACB.xlsx cu (giu phan ban da sua)
def doc_acb_cu(path):
    if not os.path.exists(path):
        return {}
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    h = [str(x).strip() if x else "" for x in rows[0]]
    try:
        ix = [h.index(c) for c in ("STK", "Số GD", "Hình thức", "POS", "Bill", "Ghi chú")]
    except ValueError:
        return {}
    cu = {}
    for r in rows[1:]:
        if r[ix[0]] in (None, ""):
            continue
        cu[(str(r[ix[0]]).strip(), str(r[ix[1]]).strip())] = tuple("" if r[k] is None else str(r[k]) for k in ix[2:])
    return cu


# ---------------------------------------------------------------- ghi file
def ghi_acb(path, rows, cot4, moi):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    n = len(rows)
    ws["A1"] = "=LEFT(A3,9)"
    ws["F1"] = f"=SUBTOTAL(9,F3:F{n + 2})"
    ws["G1"] = f"=SUBTOTAL(9,G3:G{n + 2})"
    ws["F1"].number_format = ws["G1"].number_format = "#,##0"
    for j, c in enumerate(COLS, 1):
        ws.cell(2, j, c).font = Font(bold=True)
    vang = PatternFill("solid", fgColor="FFF2CC")
    xanh = PatternFill("solid", fgColor="E2EFDA")
    for i, (x, (ht, pos, bill, note), la_moi) in enumerate(zip(rows, cot4, moi), 3):
        vals = [x["STK"], x["HL"], x["NGD"], x["SoGD"], x["ND"],
                int(x["Rut"]) if x["Rut"] else "", int(x["Gui"]) if x["Gui"] else "", ht, pos, bill, note]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)
        ws.cell(i, 6).number_format = ws.cell(i, 7).number_format = "#,##0"
        if "CK khong co ma Bill" in note and not bill:
            for j in range(8, 12):
                ws.cell(i, j).fill = vang  # can ban dien Bill
        elif la_moi:
            ws.cell(i, 8).fill = xanh  # dong moi them lan nay
    for c, w in zip("ABCDEFGHIJK", [11, 12, 18, 7, 70, 14, 14, 12, 6, 11, 30]):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:K{n + 2}"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    thu_muc = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.getcwd()
    files = sorted(set(glob.glob(os.path.join(thu_muc, "*SAOKE*.xlsx"))
                       + glob.glob(os.path.join(thu_muc, "SaoKe", "*SAOKE*.xlsx"))))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not files:
        print("Không thấy file sao kê (*SAOKE*.xlsx) trong thư mục hoặc thư mục con SaoKe.")
        sys.exit(1)
    mtk = os.path.join(thu_muc, "MaThongKe.xlsx")
    stk_pos = bang_pos(mtk) if os.path.exists(mtk) else {}
    if not stk_pos:
        print("Cảnh báo: không đọc được bảng STK → POS trong MaThongKe.xlsx (sheet POS). Cột POS sẽ trống.")

    print(f"GỘP SAO KÊ ACB — {len(files)} file")
    tat_ca, loi = {}, 0
    for f in files:
        kq = doc_sao_ke(f)
        if kq is None:
            print(f"  ! {os.path.basename(f)}: không nhận ra dạng sao kê ACB, bỏ qua")
            loi += 1
            continue
        stk, tong, data = kq
        rut, gui = sum(x["Rut"] for x in data), sum(x["Gui"] for x in data)
        ok = tong is None or (abs(tong["rut"] - rut) < 1 and abs(tong["gui"] - gui) < 1)
        hl = sorted({x["HL"][6:] + x["HL"][3:5] + x["HL"][:2] for x in data})
        pv = f"{hl[0][6:]}/{hl[0][4:6]}–{hl[-1][6:]}/{hl[-1][4:6]}" if hl else "-"
        print(f"  {stk} {stk_pos.get(stk, '?'):<3} {len(data):>4} dòng  HL {pv:<12} gửi {gui:>15,.0f}  rút {rut:>15,.0f}  "
              + ("✓ khớp tổng sao kê" if ok else f"✗ LỆCH tổng sao kê (gửi {tong['gui']:,.0f} / rút {tong['rut']:,.0f})"))
        loi += not ok
        for x in data:
            tat_ca[(x["STK"], x["SoGD"])] = x
    thieu = [s for s in stk_pos if s not in {k[0] for k in tat_ca}]
    if thieu:
        print("  ! Thiếu sao kê TK: " + ", ".join(f"{s} ({stk_pos[s]})" for s in thieu))

    rows = sorted(tat_ca.values(), key=lambda x: (x["STK"], int(x["SoGD"]) if x["SoGD"].isdigit() else 0))
    auto = phan_loai(rows, stk_pos)
    out = os.path.join(thu_muc, "ACB.xlsx")
    cu = doc_acb_cu(out)
    cot4, moi, capnhat = [], [], 0
    for x, a in zip(rows, auto):
        k = (x["STK"], x["SoGD"])
        c = cu.get(k, a)
        if k in cu and not c[2] and "CK khong co ma Bill" in c[3] and "CK khong co ma Bill" not in a[3]:
            c = a  # dong cu con cho dien Bill, nay tu nhan duoc (Bill dinh chu MOMO / GNT) -> dien lai
            capnhat += 1
        cot4.append(c)
        moi.append(k not in cu)
    try:
        ghi_acb(out, rows, cot4, moi)
    except PermissionError:
        print("Không ghi được ACB.xlsx — đang mở trong Excel? Đóng file rồi chạy lại.")
        sys.exit(1)
    can_dien = sum(1 for c in cot4 if "CK khong co ma Bill" in c[3] and not c[2])
    print()
    print(f"-> ACB.xlsx: {len(rows)} dòng ({sum(moi)} dòng mới, {len(rows) - sum(moi)} dòng giữ nguyên từ file cũ)")
    if capnhat:
        print(f"   {capnhat} dòng cũ đang chờ điền Bill nay tự nhận được (Bill dính chữ MOMO / GNT) -> đã điền lại.")
    if can_dien:
        print(f"   {can_dien} dòng CK không có mã bill (tô vàng) — điền cột Bill trước khi chạy đối chiếu.")
    if loi:
        print("   Có lỗi ở trên, kiểm tra lại file sao kê.")


if __name__ == "__main__":
    main()
