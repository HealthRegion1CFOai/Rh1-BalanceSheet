# -*- coding: utf-8 -*-
"""
import_ratio_256905.py
เติมงวด 256905 (ก.พ. 2569) ที่ risk_scores ขาดไฟล์รายงานจาก รพ.
ด้วยค่า CR/QR/Cash/NWC ที่คำนวณจากงบทดลอง GL (Ratio_256905_คำนวณจากGL.xlsx)
— ผ่านการ cross-check แล้ว: งวดล่าสุด GL ตรงกับที่ รพ. รายงาน 103/103 (ต่างสูงสุด 0.5%)

หมายเหตุ: li/st/su/risk_score, ni, ebitda, reserve ปล่อย NULL (ไม่มีข้อมูลรายงานงวดนี้)
period_label ติดท้าย "(GL)" เพื่อบอกที่มา

รัน: python import_ratio_256905.py
"""
import sys
import pandas as pd
import pymysql

sys.stdout.reconfigure(encoding='utf-8')

SRC = r'D:\OneDrive\Share Rh1-New\0 Claude Cowork\Dashboard AI\Balance Sheet\Ratio_256905_คำนวณจากGL.xlsx'
TIME_ID = '256905'
LABEL = 'ก.พ. 2569 (GL)'
YEAR_BUD = 2569

df = pd.read_excel(SRC)
df['hcode'] = df['hcode'].astype(str).str.strip().str.zfill(5)
print(f'{SRC.split(chr(92))[-1]}: {len(df)} แถว')

conn = pymysql.connect(host='localhost', user='root', db='rh1_health', charset='utf8mb4')
cur = conn.cursor()

# กันพลาด: เช็คว่า 256905 มีอยู่แล้วหรือไม่
cur.execute("SELECT COUNT(*) FROM risk_scores WHERE time_id=%s", (TIME_ID,))
existing = cur.fetchone()[0]
print(f'256905 ที่มีอยู่เดิม: {existing} แถว')

rows = []
for _, r in df.iterrows():
    rows.append((
        r['hcode'], TIME_ID, LABEL, YEAR_BUD,
        float(r['CR'])   if pd.notna(r['CR'])   else None,
        float(r['QR'])   if pd.notna(r['QR'])   else None,
        float(r['Cash']) if pd.notna(r['Cash']) else None,
        float(r['NWC'])  if pd.notna(r['NWC'])  else None,
    ))

sql = """
    INSERT INTO risk_scores (hcode, time_id, period_label, year_bud, cr, qr, cash, nwc)
    VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
    ON DUPLICATE KEY UPDATE
      period_label=VALUES(period_label),
      cr=VALUES(cr), qr=VALUES(qr), cash=VALUES(cash), nwc=VALUES(nwc)
"""
cur.executemany(sql, rows)
conn.commit()
print(f'INSERT/UPDATE {len(rows)} แถว ✅')

# verify
cur.execute("""
    SELECT time_id, period_label, COUNT(*),
           SUM(cr IS NOT NULL), SUM(risk_score IS NOT NULL)
    FROM risk_scores WHERE year_bud=2569
    GROUP BY time_id, period_label ORDER BY time_id
""")
print('\nFY2569 risk_scores สรุป:')
for r in cur.fetchall():
    print(f'  {r[0]} ({r[1]}): รพ.={r[2]}, cr={r[3]}, score={r[4]}')

conn.close()
print('\n[DONE]')
