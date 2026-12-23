
import csv
from collections import defaultdict
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# 1. 找到销售数据文件
input_file = Path("data/sales.csv")

# 2. 统计每种产品的销售情况
summary = defaultdict(lambda: {"quantity": 0, "amount": 0})

with input_file.open("r", encoding="utf-8-sig", newline="") as f:
    reader = csv.DictReader(f)

    for row in reader:
        product = row["product"]
        quantity = int(row["quantity"])
        price = float(row["unit_price"])

        summary[product]["quantity"] += quantity
        summary[product]["amount"] += quantity * price

# 3. 创建 Excel 工作簿
workbook = Workbook()
sheet = workbook.active
sheet.title = "销售汇总"

# 4. 写入表头
sheet.append(["产品名称", "销售数量", "销售总额"])

# 5. 写入统计结果
for product, data in sorted(summary.items()):
    sheet.append([
        product,
        data["quantity"],
        data["amount"]
    ])

# 6. 计算总计
total_quantity = sum(item["quantity"] for item in summary.values())
total_amount = sum(item["amount"] for item in summary.values())

sheet.append(["合计", total_quantity, total_amount])

# 7. 设置表格样式
for cell in sheet[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="4472C4")
    cell.alignment = Alignment(horizontal="center")

for column in sheet.columns:
    sheet.column_dimensions[column[0].column_letter].width = 18

# 8. 保存 Excel 文件
output_file = Path("reports/sales_report.xlsx")
output_file.parent.mkdir(parents=True, exist_ok=True)
workbook.save(output_file)

print("Excel 销售报表生成成功！")
print(f"销售数量：{total_quantity}")
print(f"销售总额：{total_amount}")
print(f"文件位置：{output_file}")

