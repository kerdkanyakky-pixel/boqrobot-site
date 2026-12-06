"""Builds the free blank BOQ template offered on the site. Run: python3 _template.py"""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SECTIONS = [
    ("1", "งานเตรียมพื้นที่และรื้อถอน", ["รื้อถอนของเดิม", "ขนเศษวัสดุทิ้ง"]),
    ("2", "งานพื้น", ["ปูกระเบื้องพื้น (ระบุขนาด/รุ่น)", "ปูนกาวและยาแนว", "บัวพื้น"]),
    ("3", "งานผนัง", ["ก่อผนัง (ระบุชนิด/ความหนา)", "ฉาบปูนผนัง", "ปูกระเบื้องผนัง"]),
    ("4", "งานฝ้าเพดาน", ["ฝ้ายิปซัมฉาบเรียบ", "ฝ้าหลุม / บัวฝ้า"]),
    ("5", "งานสี", ["ทาสีรองพื้น", "ทาสีจริง 2 เที่ยว"]),
    ("6", "งานประตู-หน้าต่าง", ["ประตูพร้อมวงกบและอุปกรณ์", "หน้าต่าง"]),
    ("7", "งานไฟฟ้า", ["ดวงโคม", "ปลั๊กไฟ", "สวิตช์"]),
    ("8", "งานประปาและสุขภัณฑ์", ["สุขภัณฑ์", "ก๊อกน้ำและอุปกรณ์"]),
]
f = Font(name="Tahoma", size=10)
fb = Font(name="Tahoma", size=10, bold=True)
fh = Font(name="Tahoma", size=10, bold=True, color="FFFFFF")
head = PatternFill("solid", fgColor="2F5597")
sec = PatternFill("solid", fgColor="DDEBF7")
grey = PatternFill("solid", fgColor="F2F2F2")
bd = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
MF = '#,##0.00'

wb = Workbook()
ws = wb.active
ws.title = "BOQ"
cols = ["ลำดับ", "รายการ", "ปริมาณ", "หน่วย", "ค่าวัสดุ/หน่วย", "ค่าแรง/หน่วย", "รวมค่าวัสดุ", "รวมค่าแรง", "รวมเงิน", "หมายเหตุ"]
ws.append(cols)
for i, w in enumerate([8, 44, 10, 8, 13, 13, 14, 14, 15, 28], 1):
    c = ws.cell(1, i)
    c.font, c.fill, c.border = fh, head, bd
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.column_dimensions[chr(64 + i)].width = w
ws.row_dimensions[1].height = 30
for code, name, items in SECTIONS:
    ws.append([code, name])
    r = ws.max_row
    for j in range(1, 11):
        x = ws.cell(r, j)
        x.font, x.fill, x.border = fb, sec, bd
    for k, it in enumerate(items + ["", ""], 1):
        ws.append([f"{code}.{k}", it])
        r = ws.max_row
        ws.cell(r, 7).value = f'=IF(OR(C{r}="",E{r}=""),"",C{r}*E{r})'
        ws.cell(r, 8).value = f'=IF(OR(C{r}="",F{r}=""),"",C{r}*F{r})'
        ws.cell(r, 9).value = f'=IF(C{r}="","",C{r}*(N(E{r})+N(F{r})))'
        for j in range(1, 11):
            x = ws.cell(r, j)
            x.font, x.border = f, bd
            if j in (3, 5, 6, 7, 8, 9):
                x.number_format = MF
last = ws.max_row
rows = [("รวมค่างาน", f"=SUM(I2:I{last})", None),
        ("ค่าดำเนินการและกำไร (แก้เปอร์เซ็นต์ในช่องหมายเหตุ)", f"=I{last + 1}*J{last + 2}", 0.15),
        ("รวมก่อนภาษีมูลค่าเพิ่ม", f"=I{last + 1}+I{last + 2}", None),
        ("ภาษีมูลค่าเพิ่ม 7%", f"=I{last + 3}*0.07", None),
        ("รวมทั้งสิ้น", f"=I{last + 3}+I{last + 4}", None)]
for t, formula, pct in rows:
    ws.append([None, t, None, None, None, None, None, None, formula, pct])
    r = ws.max_row
    for j in range(1, 11):
        x = ws.cell(r, j)
        x.font, x.border, x.fill = fb, bd, grey
    ws.cell(r, 9).number_format = MF
    if pct is not None:
        ws.cell(r, 10).number_format = "0%"
ws.freeze_panes = "C2"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "1:1"
wb.save("sample/boq-template.xlsx")
print("rows", ws.max_row)
