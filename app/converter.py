"""
Excel 生成器：使用模版文件填充数据
"""

import os
import json
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# 模版文件路径（相对于本文件所在目录）
TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "template.xlsx")


def write_excel(output_path, data_rows, our_company="", our_account="", our_bank=""):
    """
    使用固定模版文件，从第6行开始填入数据。
    
    data_rows: list[dict] - 从 convert_to_template_format 输出的行
    """
    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(f"模版文件不存在: {TEMPLATE_PATH}")

    # 加载模版
    wb = load_workbook(TEMPLATE_PATH)
    ws = wb.active

    # 列映射 (模板列 -> 数据字段)
    field_map = {
        "A": "serial_number",
        "B": "remark",
        "C": "payment_type",
        "D": "payee",
        "E": "payee_bank",
        "F": "payee_account",
        "G": "payer",
        "H": "payer_bank",
        "I": "payer_account",
        "J": "payment_date",
        "K": "amount",
    }

    # 数据样式（仅对填入的数据单元格应用）
    data_font = Font(name="微软雅黑", size=9)
    data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # 写入数据（从第6行开始）
    for i, row_data in enumerate(data_rows, 6):
        for col_letter, data_field in field_map.items():
            col_idx = ord(col_letter) - ord('A') + 1
            val = row_data.get(data_field, "")

            cell = ws.cell(row=i, column=col_idx)
            cell.value = val if val else ""
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border

    # 设置K列（金额）格式为文本
    for i in range(6, 6 + len(data_rows)):
        cell = ws.cell(row=i, column=11)
        if cell.value and cell.value != "":
            cell.number_format = '@'  # Text format

    wb.save(output_path)
    return output_path
