import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import random
from datetime import datetime, timedelta

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "数据表格"

headers = ["记录时间", "姓名", "工号", "联系方式", "金额"]
header_font = Font(bold=True)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font_white = Font(bold=True, color="FFFFFF")

for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = header_font_white
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")

names = ["张伟", "王芳", "李明", "赵丽", "刘洋", "陈静", "杨帆", "周涛", "吴敏", "郑强",
         "孙悦", "马超", "朱婷", "胡磊", "林峰", "何雪", "高建", "罗浩", "郭芳", "梁志"]
phone_prefix = ["138", "139", "135", "136", "137", "150", "151", "152"]

base_date = datetime(2026, 3, 1)
for i in range(30):
    record_time = base_date + timedelta(days=random.randint(0, 28), hours=random.randint(8, 18), minutes=random.randint(0, 59))
    name = random.choice(names)
    emp_num = random.randint(501, 999)
    phone = f"{random.choice(phone_prefix)}{random.randint(10000000, 99999999)}"
    amount = round(random.uniform(100, 50000), 2)

    ws.cell(row=i+2, column=1, value=record_time.strftime("%Y-%m-%d %H:%M"))
    ws.cell(row=i+2, column=2, value=name)
    ws.cell(row=i+2, column=3, value=emp_num)
    ws.cell(row=i+2, column=4, value=phone)
    ws.cell(row=i+2, column=5, value=amount)

for col in range(1, 6):
    ws.column_dimensions[get_column_letter(col)].width = 20

ws.freeze_panes = "A2"

output_path = "D:/Program/Java/MyTest01/数据表格_v2.xlsx"
wb.save(output_path)
print(f"Excel 文件已生成: {output_path}")
