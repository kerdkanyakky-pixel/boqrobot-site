"""Builds the fictitious sample files offered on the site. Run: python3 _sample.py <output folder>"""
import sys
sys.path.insert(0, "/home/claude/boq-robot/BOQRobot/app")
import openpyxl
from boqrobot.core import multi as M

S = sys.argv[1]
BOQ = [("1", "งานพื้น", None, None),
       ("1.1", "ปูกระเบื้องพื้น 60x60 ซม.", 120, "ตร.ม."), ("1.2", "ปูนกาวและยาแนว", 120, "ตร.ม."),
       ("1.3", "บัวพื้น PVC สูง 10 ซม.", 96, "ม."),
       ("2", "งานผนังและฝ้า", None, None),
       ("2.1", "ก่อผนังอิฐมวลเบา หนา 7.5 ซม.", 64, "ตร.ม."), ("2.2", "ฉาบปูนผนัง 2 ด้าน", 128, "ตร.ม."),
       ("2.3", "ฝ้ายิปซัมฉาบเรียบ โครงเคร่าเหล็ก", 85, "ตร.ม."),
       ("3", "งานสี", None, None),
       ("3.1", "ทาสีรองพื้นภายใน 1 เที่ยว", 450, "ตร.ม."), ("3.2", "ทาสีจริงภายใน 2 เที่ยว", 450, "ตร.ม."),
       ("4", "งานประตูและไฟฟ้า", None, None),
       ("4.1", "ประตูไม้ HDF พร้อมวงกบและอุปกรณ์", 6, "ชุด"), ("4.2", "ดวงโคมดาวน์ไลท์ LED 9W", 32, "จุด"),
       ("4.3", "ปลั๊กไฟคู่พร้อมสายดิน", 18, "จุด")]


def boq(p):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOQ"
    ws.append(["ลำดับ", "รายการ", "จำนวน", "หน่วย"])
    for r in BOQ:
        ws.append(list(r))
    ws.column_dimensions["B"].width = 40
    wb.save(p)


def bid(p, name, rates, qty={}, drop=(), extra=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ใบเสนอราคา"
    ws.append([f"ใบเสนอราคา {name} (ตัวอย่างสมมติ)"])
    ws.append([])
    ws.append(["ลำดับ", "รายการ", "จำนวน", "หน่วย", "ราคาต่อหน่วย", "รวมเงิน", "หมายเหตุ"])
    for code, desc, q, u in BOQ:
        if q is None:
            ws.append([code, desc])
            continue
        if code in drop:
            continue
        q, r = qty.get(code, q), rates[code]
        ws.append([code, desc, q, u, r or None, q * r if r else None, None if r else "ขอแยกเสนอ"])
    for e in extra:
        ws.append(list(e))
    ws.column_dimensions["B"].width = 40
    wb.save(p)


NAMES = ("ผู้รับเหมา ก", "ผู้รับเหมา ข", "ผู้รับเหมา ค")
boq(f"{S}/BOQ กลาง.xlsx")
bid(f"{S}/{NAMES[0]}.xlsx", NAMES[0], {"1.1": 650, "1.2": 180, "1.3": 180, "2.1": 520, "2.2": 240, "2.3": 420,
                                        "3.1": 35, "3.2": 85, "4.1": 6500, "4.2": 450, "4.3": 380})
bid(f"{S}/{NAMES[1]}.xlsx", NAMES[1], {"1.1": 720, "1.2": 160, "1.3": 170, "2.1": 490, "2.2": 260, "2.3": 400,
                                        "3.1": 40, "3.2": 95, "4.1": 5900, "4.2": 480, "4.3": 350},
    qty={"1.1": 138, "1.3": 110})
bid(f"{S}/{NAMES[2]}.xlsx", NAMES[2], {"1.1": 690, "1.2": 175, "1.3": 175, "2.1": 540, "2.2": 230, "2.3": 0,
                                        "3.1": 30, "3.2": 80, "4.1": 6200, "4.2": 520, "4.3": 360},
    drop=("4.3",), extra=[("5.1", "ขนเศษวัสดุทิ้ง", 1, "เหมา", 8000, 8000, None)])
res = M.run_multi([(n, [f"{S}/{n}.xlsx"]) for n in NAMES], [f"{S}/BOQ กลาง.xlsx"])
M.export_multi(res, f"{S}/ผลเทียบราคา 3 ราย.xlsx")
for r in res["rows"]:
    print(r.code, [c.amount for c in r.cells])
for n, s in zip(res["names"], res["summary"]):
    print(n, s)
