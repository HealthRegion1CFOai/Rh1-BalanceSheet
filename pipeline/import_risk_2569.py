# -*- coding: utf-8 -*-
"""
import_risk_2569.py
Import ข้อมูล risk_scores ที่ยังขาดใน FY2569:
  256902 (พ.ย. 2568), 256903 (ธ.ค. 2568), 256904 (ม.ค. 2569)

รัน: python import_risk_2569.py
ใช้ INSERT ... ON DUPLICATE KEY UPDATE เพื่อ refresh ข้อมูล
"""
import sys
import pandas as pd
import pymysql

sys.stdout.reconfigure(encoding='utf-8')

FILES = {
    '256902': r'D:\OneDrive\Share Rh1-New\hfo\2569\2. เรียกรายงานวันที่ 16 ธ.ค. 68\risk score เดือน พ.ย. 68.xlsx',
    '256903': r'D:\OneDrive\Share Rh1-New\hfo\2569\4. เรียกรายงานวันที่ 19 ม.ค. 69\RiskScore เดือน ธ.ค. 68.xlsx',
    '256904': r'D:\OneDrive\Share Rh1-New\hfo\2569\5. เรียกรายงานวันที่ 17 ก.พ. 69\RiskScore เดือน ม.ค. 69.xlsx',
}

LABELS = {
    '256902': 'พ.ย. 2568',
    '256903': 'ธ.ค. 2568',
    '256904': 'ม.ค. 2569',
}

conn = pymysql.connect(host='localhost', user='root', db='rh1_health', charset='utf8mb4')
cur = conn.cursor()

# get เขต 1 hcodes
cur.execute("SELECT OrgID FROM org_tbl WHERE Ket=1")
ORG_SET = {str(r[0]).zfill(5) for r in cur.fetchall()}

total_inserted = 0

for time_id, path in FILES.items():
    print(f'\n{time_id} ({LABELS[time_id]}): {path.split(chr(92))[-1]}')
    # detect correct sheet: find sheet that has 'รหัส' column
    xl = pd.ExcelFile(path, engine='calamine')
    df = None
    for sh in xl.sheet_names:
        tmp = pd.read_excel(path, sheet_name=sh, nrows=2, engine='calamine')
        tmp.columns = [str(c).strip() for c in tmp.columns]
        if 'รหัส' in tmp.columns:
            df = pd.read_excel(path, sheet_name=sh, engine='calamine')
            print(f'  sheet: [{sh}]')
            break
    if df is None:
        print(f'  ERROR: ไม่พบ sheet ที่มีคอลัมน์ รหัส')
        continue
    # normalize columns
    df.columns = [c.strip() for c in df.columns]
    df['hcode'] = df['รหัส'].astype(str).str.strip().str.zfill(5)
    df = df[df['hcode'].isin(ORG_SET)].copy()
    print(f'  เขต 1: {len(df)} แถว')

    rows = []
    for _, r in df.iterrows():
        fy = int(time_id) // 100
        rows.append((
            r['hcode'],
            str(time_id),
            LABELS[time_id],
            fy,
            float(r['CR'])    if pd.notna(r.get('CR'))    else None,
            float(r['QR'])    if pd.notna(r.get('QR'))    else None,
            float(r['Cash'])  if pd.notna(r.get('Cash'))  else None,
            float(r['NWC'])   if pd.notna(r.get('NWC'))   else None,
            float(r['NI'])    if pd.notna(r.get('NI'))    else None,
            int(r['LiI'])     if pd.notna(r.get('LiI'))   else None,
            int(r['StI'])     if pd.notna(r.get('StI'))   else None,
            int(r['SuI'])     if pd.notna(r.get('SuI'))   else None,
            int(r['RiskScoring']) if pd.notna(r.get('RiskScoring')) else None,
            float(r['EBITDA']) if pd.notna(r.get('EBITDA')) else None,
            float(r['เงินบำรุงคงเหลือสุทธิ']) if pd.notna(r.get('เงินบำรุงคงเหลือสุทธิ')) else None,
        ))

    sql = """
        INSERT INTO risk_scores
          (hcode, time_id, period_label, year_bud,
           cr, qr, cash, nwc, ni,
           li_score, st_score, su_score, risk_score,
           ebitda, reserve)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
        ON DUPLICATE KEY UPDATE
          period_label=VALUES(period_label),
          cr=VALUES(cr), qr=VALUES(qr), cash=VALUES(cash),
          nwc=VALUES(nwc), ni=VALUES(ni),
          li_score=VALUES(li_score), st_score=VALUES(st_score), su_score=VALUES(su_score),
          risk_score=VALUES(risk_score),
          ebitda=VALUES(ebitda), reserve=VALUES(reserve)
    """
    cur.executemany(sql, rows)
    conn.commit()
    print(f'  INSERT/UPDATE {len(rows)} แถว ✅')
    total_inserted += len(rows)

print(f'\nรวม {total_inserted} แถว')

# verify
cur.execute("""
    SELECT time_id, period_label, COUNT(*) as hospitals,
           SUM(cr IS NOT NULL) as has_cr,
           SUM(risk_score IS NOT NULL) as has_score
    FROM risk_scores
    WHERE year_bud=2569
    GROUP BY time_id ORDER BY time_id
""")
print('\nFY2569 risk_scores สรุป:')
for r in cur.fetchall():
    print(f'  {r[0]} ({r[1]}): รพ.={r[2]}, cr={r[3]}, score={r[4]}')

conn.close()
print('\n[DONE]')
