import os
import shutil
import pandas as pd
from openpyxl import load_workbook

# =========================
# 文件路径
# =========================
INPUT_FILE = r"unloading plan 722-30261626 (1).xlsx"
TEMPLATE_FILE = r"standard_output.xlsx"
OUTPUT_DIR = "output"

os.makedirs(OUTPUT_DIR, exist_ok=True)

# =========================
# 读取原始 Excel
# =========================
# 表头在第6行（索引=5）
df = pd.read_excel(INPUT_FILE, header=5)

# 删除空行
df = df.dropna(subset=['派送目的地'])

# 重命名列（防止列名出现空格）
df.columns = [str(col).strip() for col in df.columns]

# =========================
# 按派送目的地分组
# =========================
grouped = df.groupby('派送目的地')



def helpFindName( str):
    for

    return '722-30261626'


for destination, group in grouped:

    # =========================
    # 复制模板
    # =========================

    file_preName = helpFindName(INPUT_FILE)

    output_file = os.path.join(
        OUTPUT_DIR,
        f"{file_preName} {destination} POD.xlsx"
    )

    shutil.copy(TEMPLATE_FILE, output_file)

    # =========================
    # 打开模板
    # =========================
    wb = load_workbook(output_file)
    ws = wb['1Page']

    # =========================
    # 写入 Fulfillment Center
    # =========================
    ws['B41'] = destination

    # =========================
    # 从第5行开始写数据
    # =========================
    start_row = 5

    total_ctns = 0
    total_weight = 0
    index = 0

    for idx, (_, row) in enumerate(group.iterrows()):

        if pd.isna(row['PO#']) or row['PO#'] == '/':
            print("empty row %d" % idx)
            continue

        print(pd.isna(row['PO#']))
        print(row['PO#'] == '/')

        excel_row = start_row + index
        print(excel_row)

        cartons = row['箱数/件数']
        weight = row['重量']

        # C列 = 箱数
        ws[f'C{excel_row}'] = row['箱数/件数']

        # D列 = Shipment ID
        ws[f'D{excel_row}'] = row['FBA NO.']

        # F列 = PO#
        ws[f'F{excel_row}'] = row['PO#']

        # G列 = WEIGHT
        ws[f'G{excel_row}'] = row['重量']

        total_ctns += float(cartons)
        total_weight += float(weight)
        index += 1

    # =========================
    # 写入 Total
    # =========================
    # total_row = 40
    # ws[f'C{total_row}'] = total_ctns

    # =========================
    # 保存
    # =========================
    wb.save(output_file)

    print(f"已生成: {output_file}")

print("\n全部完成！")

