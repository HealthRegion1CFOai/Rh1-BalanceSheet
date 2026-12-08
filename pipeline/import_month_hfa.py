# -*- coding: utf-8 -*-
"""
import_month_hfa.py — นำเข้างบทดลองรายเดือนจาก HFA (parquet) เข้า MySQL rh1_health.balance_sheet
ใช้แทน import_month_mdb.py หลังกระทรวงปิดระบบ HFO (ประกาศ 12 ต.ค. 69)

ที่มา: hfa_pull.py (D:\\Scripts\\HFA-TrialBalance) เก็บ tb_<ปีงบ><เดือน>.parquet ไว้ที่
       ...\\Routine AI\\HFO\\Output\\HFA\\<ปีงบ>-<เดือน>\\

ใช้งาน:
    python import_month_hfa.py 2570 10            # ปีงบ 2570 เดือนปฏิทิน 10 (= ต.ค. 69 -> time_id 257001)
    python import_month_hfa.py 2569 9 --dry-run   # ดูผลเทียบอย่างเดียว ไม่เขียน MySQL

การแปลง (พิสูจน์กับ ก.ค. 69 เทียบ MySQL เดิมจาก HFO: Dr/Cr/bs ตรง 99.98% ของคีย์):
  - HFA ให้บัญชีระดับ 14 หลัก (รหัส.ท้าย3หลัก) — บัญชีย่อยใต้นั้นถูกรวมแล้ว (ผลรวมตรงกับ HFO)
    pipeline ปัด fullkey เป็น 3 ทศนิยมอยู่แล้ว จึงไม่กระทบการจับคู่หมวด
  - ยอดยกไป HFA = ยอดด้านปกติเป็นบวก: หมวด 1,5 = เดบิต-เครดิต / หมวด 2,3,4 = เครดิต-เดบิต
    -> แปลงกลับเป็น end_dr / end_cr
  - last_net / month_net / bs_net / pl_net ไม่ได้ใช้ต่อ (bs/pl = 0, month = NULL ใน MySQL เดิม) -> เก็บ prev_net = ยอดยกมา
ข้อจำกัด: รายบัญชีย่อยระดับลึกกว่า 14 หลัก (เช่น บัญชีธนาคารรายบัญชี) ไม่มีใน HFA
"""
import sys, io, argparse
from pathlib import Path

import numpy as np
import pandas as pd
import pymysql

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

ARCHIVE = Path(r"D:\OneDrive\Share Rh1-New\0 Claude Cowork\Routine AI\HFO\Output\HFA")
DB = dict(host="localhost", port=3306, user="root", password="", database="rh1_health", charset="utf8mb4")


def time_id_of(fy, month):
    """ปีงบ พ.ศ. + เลขเดือนปฏิทิน -> time_id  (ต.ค.=01 ... ก.ย.=12)  เช่น (2570,10)->257001, (2569,9)->256912"""
    idx = month - 9 if month >= 10 else month + 3
    return f"{fy}{idx:02d}"


def convert(df):
    cls = df["รหัสบัญชี"].astype(str).str[0]
    v = df["ยอดยกไป"].fillna(0).astype(float)
    sign = np.where(cls.isin(["1", "5"]), 1.0, -1.0)
    net_dr = v * sign
    out = pd.DataFrame({
        "hcode": df["รหัสหน่วยบริการ"].astype(str).str.zfill(5),
        "acc_type": "งบหน่วยงาน",
        "acc_code": df["รหัสบัญชี"].astype(str).str.strip(),
        "acc_name": df["ชื่อบัญชี"].astype(str),
        "dr": df["เดบิต"].fillna(0).astype(float),
        "cr": df["เครดิต"].fillna(0).astype(float),
        "end_dr": np.where(net_dr > 0, net_dr, 0.0),
        "end_cr": np.where(net_dr < 0, -net_dr, 0.0),
        "prev_net": df["ยอดยกมา"].fillna(0).astype(float),
    })
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("fy", type=int, help="ปีงบประมาณ พ.ศ. เช่น 2570")
    ap.add_argument("month", type=int, help="เลขเดือนปฏิทิน 1-12 (ต.ค.69 = 10 ในปีงบ 2570)")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--force", action="store_true", help="ข้าม guard จำนวนแถว/หน่วยงาน (ใช้เมื่อตรวจแล้ว)")
    a = ap.parse_args()

    src = ARCHIVE / ("%d-%02d" % (a.fy, a.month)) / ("tb_%d%02d.parquet" % (a.fy, a.month))
    if not src.exists():
        print("ไม่พบ %s — รัน hfa_pull.py ก่อน" % src); sys.exit(1)
    tid = time_id_of(a.fy, a.month)
    df = convert(pd.read_parquet(src))
    n_h = df.hcode.nunique()
    print("HFA %s -> time_id %s : %s แถว | %d หน่วยงาน" % (src.name, tid, format(len(df), ","), n_h))

    my = pymysql.connect(**DB); cur = my.cursor()
    cur.execute("SELECT COUNT(*), COUNT(DISTINCT hcode) FROM balance_sheet WHERE time_id=%s", (tid,))
    n_old, h_old = cur.fetchone()
    print("เดิมใน MySQL: %s แถว | %d หน่วยงาน" % (format(n_old, ","), h_old))

    # guard 1: จำนวนหน่วยงานต้องไม่น้อยกว่างวดก่อนหน้าใน MySQL (เขต 1 = 103) และไม่ลดลงจากงวดเดิม
    #   (ไม่ใช้ org_tbl เพราะนับได้ 112 รวมหน่วยที่ไม่ส่งงบ — build_from_mysql.py กรองเองด้วย ORG_SET)
    cur.execute("SELECT COUNT(DISTINCT hcode) FROM balance_sheet WHERE time_id=(SELECT MAX(time_id) FROM balance_sheet WHERE time_id<>%s)", (tid,))
    n_org = cur.fetchone()[0] or 0
    problems = []
    if n_h < n_org:
        problems.append("หน่วยงานน้อยกว่างวดก่อนหน้า (%d/%d)" % (n_h, n_org))
    if h_old and n_h < h_old:
        problems.append("หน่วยงานลดลงจากเดิม (%d -> %d)" % (h_old, n_h))
    # guard 2: ยอดรวมต้องสมดุล (Σเดบิต ≈ Σเครดิต ต่อหน่วย) — ตัวชี้ว่าข้อมูลไม่ว่าง/ไม่ขาดครึ่ง
    tot = df.groupby("hcode")[["dr", "cr"]].sum()
    unbal = ((tot.dr - tot.cr).abs() > 1).sum()
    if unbal > max(3, n_h * 0.03):
        problems.append("เดบิต≠เครดิต %d หน่วย" % unbal)
    # guard 3: ข้อมูลว่าง (HFA ส่งแถวมา แต่เดบิต/เครดิต/ยอดยกไปเป็น 0 ทั้งหมด)
    nz = ((df.dr != 0) | (df.cr != 0) | (df.end_dr != 0) | (df.end_cr != 0)).mean()
    print("สัดส่วนแถวที่มียอด: %.1f%%  | หน่วยที่เดบิต≠เครดิต: %d" % (nz * 100, unbal))
    if nz < 0.2:
        problems.append("แถวที่มียอดน้อยผิดปกติ (%.0f%%)" % (nz * 100))
    if problems and not a.force:
        print("⛔ หยุด:", "; ".join(problems), "(ตรวจก่อน หรือใช้ --force)")
        sys.exit(2)

    if a.dry_run:
        print("[dry-run] ไม่เขียน MySQL"); return

    # สำรองงวดเดิมก่อนทับ (ถ้ามี)
    if n_old:
        cur.execute("CREATE TABLE IF NOT EXISTS balance_sheet_bak_hfa LIKE balance_sheet")
        cur.execute("INSERT INTO balance_sheet_bak_hfa SELECT * FROM balance_sheet WHERE time_id=%s", (tid,))
        print("สำรองงวดเดิม %s แถว -> balance_sheet_bak_hfa" % format(n_old, ","))
    cur.execute("DELETE FROM balance_sheet WHERE time_id=%s", (tid,))
    # p_date เดิมเก็บเป็น "วันสิ้นเดือน" ปี ค.ศ. (เช่น 2026-07-31)
    import calendar
    be_year = a.fy - 1 if a.month >= 10 else a.fy   # ปี พ.ศ. ของเดือนปฏิทิน (ต.ค.-ธ.ค. อยู่ปีก่อนปีงบ)
    ce_year = be_year - 543
    p_date = "%d-%02d-%02d" % (ce_year, a.month, calendar.monthrange(ce_year, a.month)[1])
    sql = """INSERT INTO balance_sheet (p_date, hcode, acc_type, acc_code, acc_name, dr, cr, end_dr, end_cr,
                                         prev_net, time_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)"""
    rows = [(p_date, r.hcode, r.acc_type, r.acc_code, r.acc_name, r.dr, r.cr, r.end_dr, r.end_cr, r.prev_net, tid)
            for r in df.itertuples(index=False)]
    for i in range(0, len(rows), 10000):
        cur.executemany(sql, rows[i:i + 10000]); my.commit()
    cur.execute("SELECT COUNT(*), COUNT(DISTINCT hcode) FROM balance_sheet WHERE time_id=%s", (tid,))
    n_new, h_new = cur.fetchone()
    print("เขียนแล้ว: %s แถว | %d หน่วยงาน" % (format(int(n_new), ","), int(h_new)))
    cur.execute("SELECT MAX(time_id) FROM balance_sheet")
    print("งวดล่าสุดใน MySQL:", cur.fetchone()[0])
    my.close()


if __name__ == "__main__":
    main()
