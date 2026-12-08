# -*- coding: utf-8 -*-
"""
import_hfo_scores_costs.py
สร้าง 2 tables ใน MySQL rh1_health:
  c_quality_scores  — C5317.TotalPoint  (quality score per hospital per month)
  q_costs           — Q5317.Table1      (OPD/IPD/LC/MC/CC per hospital per month)

อ่านจาก MDB ผ่าน COM DAO (ไม่ใช้ pyodbc เพราะ utf-16-le encoding bug)
รันครั้งแรก: สร้าง table + insert
รันซ้ำ: DROP+RECREATE (เพื่อ refresh ข้อมูล)

ใช้ไฟล์ FY2568 เป็น baseline, FY2569 (pull 5) เสริม
"""
import sys, decimal
import pymysql
import win32com.client

sys.stdout.reconfigure(encoding='utf-8')

# ── MDB files ──
MDB = {
    'C_2568': r'D:\OneDrive\Share Rh1-New\#CFO\2568\เรียกรายงาน 16 ก.ย. 68\C5317_1.mdb',
    'Q_2568': r'D:\OneDrive\Share Rh1-New\#CFO\2568\เรียกรายงาน 16 ก.ย. 68\Q5317.mdb',
    'C_2569': r'D:\OneDrive\Share Rh1-New\hfo\2569\8. เรียกรายงานวันที่ 16 มิ.ย. 69\C5317_25690616_0743\C5317_1.mdb',
    'Q_2569': r'D:\OneDrive\Share Rh1-New\hfo\2569\5. เรียกรายงานวันที่ 17 ก.พ. 69\Q5317_25690217_1044\Q5317.mdb',
}

# ── เขต 1 hospital codes (103 แห่ง) ──
conn_sql = pymysql.connect(host='localhost', user='root', db='rh1_health', charset='utf8mb4')
cur = conn_sql.cursor()
cur.execute("SELECT OrgID FROM org_tbl WHERE Ket=1")
ORG_SET = {str(r[0]).zfill(5) for r in cur.fetchall()}
print(f'เขต 1: {len(ORG_SET)} หน่วยบริการ')


def open_mdb(path):
    dao = win32com.client.Dispatch("DAO.DBEngine.120")
    return dao.OpenDatabase(path, False, True)


def pdate_to_timeid(pdate):
    """pywintypes.datetime → TimeID string เช่น 256801"""
    y, m = pdate.year, pdate.month
    fy = y + 543 + (1 if m >= 10 else 0)
    fm = (m - 10) % 12 + 1
    return str(fy * 100 + fm)


def to_float(v):
    if v is None:
        return 0.0
    if isinstance(v, decimal.Decimal):
        return float(v)
    return float(v)


# ════════════════════════════════════════════════════
# 1) c_quality_scores — C5317.TotalPoint
# ════════════════════════════════════════════════════
print('\n' + '='*60)
print('สร้าง c_quality_scores จาก C5317.TotalPoint')

cur.execute("DROP TABLE IF EXISTS c_quality_scores")
cur.execute("""
    CREATE TABLE c_quality_scores (
        id        INT AUTO_INCREMENT PRIMARY KEY,
        fy        SMALLINT NOT NULL,
        time_id   INT      NOT NULL,
        hcode     VARCHAR(5)  NOT NULL,
        data_of   VARCHAR(20),
        point_id  VARCHAR(10) NOT NULL,
        score     DECIMAL(8,2),
        INDEX idx_time_hcode (time_id, hcode),
        INDEX idx_hcode (hcode),
        INDEX idx_point (point_id)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
""")
conn_sql.commit()

rows_c = []
for key in ['C_2568', 'C_2569']:
    path = MDB[key]
    print(f'  อ่าน {key}: {path}')
    try:
        db = open_mdb(path)
        rs = db.OpenRecordset("SELECT * FROM [TotalPoint]")
        count = 0
        while not rs.EOF:
            pdate   = rs.Fields('pDate').Value
            org_id  = str(rs.Fields('GroupOf').Value or '').strip().zfill(5)
            data_of = str(rs.Fields('DataOf').Value or '')
            point_id= str(rs.Fields('PointID').Value or '')
            score_m = rs.Fields('M').Value

            time_id = pdate_to_timeid(pdate)
            fy = int(time_id) // 100

            if org_id in ORG_SET and score_m is not None:
                rows_c.append((fy, int(time_id), org_id, data_of, point_id, to_float(score_m)))
                count += 1
            rs.MoveNext()
        rs.Close()
        db.Close()
        print(f'    ได้ {count:,} แถว (เขต 1)')
    except Exception as e:
        print(f'    ERROR: {e}')

# dedup by (time_id, hcode, data_of, point_id) — เก็บอันล่าสุด (2569 override 2568)
seen = {}
for row in rows_c:
    key = (row[1], row[2], row[3], row[4])
    seen[key] = row
final_c = list(seen.values())

cur.executemany(
    "INSERT INTO c_quality_scores (fy,time_id,hcode,data_of,point_id,score) VALUES (%s,%s,%s,%s,%s,%s)",
    final_c
)
conn_sql.commit()
print(f'  INSERT {len(final_c):,} แถว เสร็จ ✅')

# verify
cur.execute("SELECT MIN(time_id), MAX(time_id), COUNT(DISTINCT hcode), COUNT(*) FROM c_quality_scores")
r = cur.fetchone()
print(f'  range={r[0]}-{r[1]}, รพ.={r[2]}, rows={r[3]:,}')


# ════════════════════════════════════════════════════
# 2) q_costs — Q5317.Table1 (X='MonthNet' only)
# ════════════════════════════════════════════════════
print('\n' + '='*60)
print('สร้าง q_costs จาก Q5317.Table1 (MonthNet)')

cur.execute("DROP TABLE IF EXISTS q_costs")
cur.execute("""
    CREATE TABLE q_costs (
        id        INT AUTO_INCREMENT PRIMARY KEY,
        fy        SMALLINT NOT NULL,
        time_id   INT      NOT NULL,
        hcode     VARCHAR(5)  NOT NULL,
        type_id   VARCHAR(20),
        opd_cost  DECIMAL(18,4),
        ipd_cost  DECIMAL(18,4),
        lc_cost   DECIMAL(18,4),
        mc_cost   DECIMAL(18,4),
        cc_cost   DECIMAL(18,4),
        INDEX idx_time_hcode (time_id, hcode),
        INDEX idx_hcode (hcode),
        UNIQUE KEY uk_t_h (time_id, hcode)
    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
""")
conn_sql.commit()

rows_q = []
for key in ['Q_2568', 'Q_2569']:
    path = MDB[key]
    print(f'  อ่าน {key}: {path}')
    try:
        db = open_mdb(path)
        rs = db.OpenRecordset("SELECT * FROM [Table1] WHERE X='MonthNet'")
        count = 0
        while not rs.EOF:
            pdate   = rs.Fields('PDate').Value
            org_id  = str(rs.Fields('OrgID').Value or '').strip().zfill(5)
            type_id = str(rs.Fields('TypeID').Value or '')
            opd  = to_float(rs.Fields('OPD').Value)
            ipd  = to_float(rs.Fields('IPD').Value)
            lc   = to_float(rs.Fields('LC').Value)
            mc   = to_float(rs.Fields('MC').Value)
            cc   = to_float(rs.Fields('CC').Value)

            time_id = pdate_to_timeid(pdate)
            fy = int(time_id) // 100

            if org_id in ORG_SET:
                rows_q.append((fy, int(time_id), org_id, type_id, opd, ipd, lc, mc, cc))
                count += 1
            rs.MoveNext()
        rs.Close()
        db.Close()
        print(f'    ได้ {count:,} แถว (เขต 1)')
    except Exception as e:
        print(f'    ERROR: {e}')

# dedup by (time_id, hcode) — 2569 override 2568
seen = {}
for row in rows_q:
    key = (row[1], row[2])
    seen[key] = row
final_q = list(seen.values())

cur.executemany(
    """INSERT INTO q_costs (fy,time_id,hcode,type_id,opd_cost,ipd_cost,lc_cost,mc_cost,cc_cost)
       VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
       ON DUPLICATE KEY UPDATE
         type_id=VALUES(type_id),opd_cost=VALUES(opd_cost),ipd_cost=VALUES(ipd_cost),
         lc_cost=VALUES(lc_cost),mc_cost=VALUES(mc_cost),cc_cost=VALUES(cc_cost)""",
    final_q
)
conn_sql.commit()
print(f'  INSERT {len(final_q):,} แถว เสร็จ ✅')

# verify
cur.execute("SELECT MIN(time_id), MAX(time_id), COUNT(DISTINCT hcode), COUNT(*) FROM q_costs")
r = cur.fetchone()
print(f'  range={r[0]}-{r[1]}, รพ.={r[2]}, rows={r[3]:,}')

cur.execute("""
    SELECT time_id,
           ROUND(SUM(opd_cost)/1e9,2) AS opd_B,
           ROUND(SUM(ipd_cost)/1e9,2) AS ipd_B,
           ROUND(SUM(lc_cost)/1e9,2)  AS lc_B
    FROM q_costs GROUP BY time_id ORDER BY time_id LIMIT 12
""")
print('\n  สรุปต้นทุนรายเดือน (พันล้านบาท):')
for r in cur.fetchall():
    print(f'    {r[0]}: OPD={r[1]:.2f}B, IPD={r[2]:.2f}B, LC={r[3]:.2f}B')

conn_sql.close()
print('\n[DONE] import_hfo_scores_costs.py เสร็จสมบูรณ์')
