#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
自动生成客户对账单脚本
"""

import pandas as pd
import argparse
import os
from datetime import datetime
from pathlib import Path
import warnings

warnings.filterwarnings('ignore')

# ==================== 配置区域（可在此直接填写，命令行参数会覆盖） ====================
# 【输入表格地址（我来填）】=
INPUT_FILE = 'examples/orders.xlsx'

# 【输出文件夹（可选，不填则默认与输入表格同目录）】=
OUTPUT_DIR = 'outputs'

# ==================== 常量定义 ====================
# 母表列名
SOURCE_COLUMNS = [
    "采购日期", "一级目录（单位）", "二级目录（课题组）", "三级目录价（采购人）",
    "产品", "品牌", "规格", "销售单价", "数量", "总价", "采购总价",
    "开票日期", "回款日期", "是否代付", "配送成本", "额外成本", "备注"
]

# 目标表头（输出列）
TARGET_HEADERS = [
    "序号", "货物名称", "品牌", "规格/型号", "数量", "单价（元）", "金额（元）", "备注"
]

# 必需列（用于检查）
REQUIRED_COLUMNS = ["产品", "品牌", "规格", "销售单价", "数量", "总价", "备注"]


def load_data(file_path):
    """
    读取Excel文件的第一个sheet
    
    Args:
        file_path: Excel文件路径
        
    Returns:
        DataFrame: 读取的数据
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"输入文件不存在: {file_path}")
    
    try:
        df = pd.read_excel(file_path, sheet_name=0, engine='openpyxl')
        print(f"✓ 成功读取文件: {file_path}")
        print(f"  数据行数: {len(df)}")
        return df
    except Exception as e:
        raise Exception(f"读取Excel文件失败: {e}")


def clean_numeric(value):
    """
    清洗数值：处理字符串、逗号、空值等
    
    Args:
        value: 待清洗的值
        
    Returns:
        float: 清洗后的数值，无法转换则返回NaN
    """
    if pd.isna(value) or value == '' or value is None:
        return pd.NA
    
    # 如果是数值类型，直接返回
    if isinstance(value, (int, float)):
        return float(value)
    
    # 转换为字符串处理
    str_value = str(value).strip()
    if str_value == '' or str_value.lower() in ['nan', 'none', 'null']:
        return pd.NA
    
    # 移除逗号
    str_value = str_value.replace(',', '')
    
    try:
        return float(str_value)
    except (ValueError, TypeError):
        return pd.NA


def build_statement_df(df):
    """
    构建对账单DataFrame
    
    Args:
        df: 原始数据DataFrame
        
    Returns:
        DataFrame: 对账单DataFrame
    """
    # 检查必需列是否存在
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(f"缺少必需列: {', '.join(missing_cols)}")
    
    # 创建结果DataFrame
    result_data = []
    
    # 处理每一行数据
    for idx, row in df.iterrows():
        row_num = idx + 2  # Excel行号（从2开始，因为第1行是表头）
        
        # 序号（从1开始）
        seq_num = len(result_data) + 1
        
        # 货物名称
        product = row.get("产品", "")
        if pd.isna(product):
            product = ""
        else:
            product = str(product).strip()
        
        # 品牌
        brand = row.get("品牌", "")
        if pd.isna(brand):
            brand = ""
        else:
            brand = str(brand).strip()
        
        # 规格/型号
        spec = row.get("规格", "")
        if pd.isna(spec):
            spec = ""
        else:
            spec = str(spec).strip()
        
        # 数量
        quantity = clean_numeric(row.get("数量", pd.NA))
        if pd.isna(quantity):
            print(f"⚠ 警告: 第{row_num}行数量无法转换为数值，已跳过")
            continue
        
        # 单价（元）
        unit_price = clean_numeric(row.get("销售单价", pd.NA))
        if pd.isna(unit_price):
            print(f"⚠ 警告: 第{row_num}行销售单价无法转换为数值，已跳过")
            continue
        
        # 金额（元）：优先使用"总价"，若为空则计算
        total_price = clean_numeric(row.get("总价", pd.NA))
        if pd.isna(total_price):
            # 计算：销售单价 * 数量
            total_price = round(unit_price * quantity, 2)
        else:
            total_price = round(total_price, 2)
        
        # 备注
        remark = row.get("备注", "")
        if pd.isna(remark):
            remark = ""
        else:
            remark = str(remark).strip()
        
        # 添加到结果
        result_data.append({
            "序号": seq_num,
            "货物名称": product,
            "品牌": brand,
            "规格/型号": spec,
            "数量": int(quantity) if quantity == int(quantity) else quantity,
            "单价（元）": round(unit_price, 2),
            "金额（元）": total_price,
            "备注": remark
        })
    
    # 创建DataFrame
    statement_df = pd.DataFrame(result_data, columns=TARGET_HEADERS)
    
    # 添加合计行
    total_amount = statement_df["金额（元）"].sum()
    total_row = {
        "序号": "",
        "货物名称": "合计",
        "品牌": "",
        "规格/型号": "",
        "数量": "",
        "单价（元）": "",
        "金额（元）": round(total_amount, 2),
        "备注": ""
    }
    statement_df = pd.concat([statement_df, pd.DataFrame([total_row])], ignore_index=True)
    
    print(f"✓ 成功生成对账单，共 {len(result_data)} 条记录")
    return statement_df


def save_excel(df, output_path):
    """
    保存对账单为Excel文件，并格式化
    
    Args:
        df: 对账单DataFrame
        output_path: 输出文件路径
    """
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
    
    # 先保存为Excel
    df.to_excel(output_path, index=False, engine='openpyxl')
    
    # 打开工作簿进行格式化
    wb = load_workbook(output_path)
    ws = wb.active
    
    # 格式化表头（第一行）
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    header_font = Font(bold=True, size=11)
    header_alignment = Alignment(horizontal='center', vertical='center')
    
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # 设置列宽（自适应）
    column_widths = {
        'A': 8,   # 序号
        'B': 25,  # 货物名称
        'C': 15,  # 品牌
        'D': 20,  # 规格/型号
        'E': 10,  # 数量
        'F': 12,  # 单价（元）
        'G': 12,  # 金额（元）
        'H': 30   # 备注
    }
    
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width
    
    # 设置数据格式
    # 序号列：居中
    for row in range(2, ws.max_row + 1):
        ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 数量列：居中
    for row in range(2, ws.max_row + 1):
        ws[f'E{row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # 单价和金额列：右对齐，保留2位小数
    for row in range(2, ws.max_row + 1):
        for col in ['F', 'G']:
            cell = ws[f'{col}{row}']
            cell.alignment = Alignment(horizontal='right', vertical='center')
            cell.number_format = '0.00'
    
    # 合计行特殊处理（最后一行）
    last_row = ws.max_row
    for cell in ws[last_row]:
        if cell.column_letter in ['F', 'G']:
            cell.font = Font(bold=True)
            cell.number_format = '0.00'
        elif cell.column_letter == 'B':
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='right', vertical='center')
    
    # 冻结首行
    ws.freeze_panes = 'A2'
    
    # 保存
    wb.save(output_path)
    print(f"✓ 对账单已保存: {output_path}")


def generate_output_filename():
    """
    生成输出文件名：对账单_YYYYMMDD_HHMM.xlsx
    
    Returns:
        str: 文件名
    """
    now = datetime.now()
    timestamp = now.strftime("%Y%m%d_%H%M")
    return f"对账单_{timestamp}.xlsx"


def main():
    """主函数"""
    parser = argparse.ArgumentParser(description='自动生成客户对账单')
    parser.add_argument('--input', type=str, help='输入Excel文件路径')
    parser.add_argument('--outdir', type=str, help='输出文件夹路径（可选）')
    
    args = parser.parse_args()
    
    # 确定输入文件路径（命令行参数优先，否则使用脚本顶部变量）
    input_file = args.input if args.input else INPUT_FILE
    if not input_file:
        print("❌ 错误: 未指定输入文件")
        print("   请使用 --input 参数或在脚本顶部设置 INPUT_FILE 变量")
        return
    
    # 确定输出文件夹（命令行参数优先，否则使用脚本顶部变量）
    output_dir = args.outdir if args.outdir else OUTPUT_DIR
    
    # 如果输出目录为空，则使用输入文件所在目录
    if not output_dir or output_dir.strip() == "":
        output_dir = os.path.dirname(os.path.abspath(input_file))
        if not output_dir:
            output_dir = "."
    
    # 确保输出目录存在
    os.makedirs(output_dir, exist_ok=True)
    
    # 生成输出文件名
    output_filename = generate_output_filename()
    output_path = os.path.join(output_dir, output_filename)
    
    print("=" * 60)
    print("开始生成客户对账单")
    print("=" * 60)
    print(f"输入文件: {input_file}")
    print(f"输出目录: {output_dir}")
    print(f"输出文件: {output_filename}")
    print("-" * 60)
    
    try:
        # 1. 读取数据
        df = load_data(input_file)
        
        # 2. 构建对账单
        statement_df = build_statement_df(df)
        
        # 3. 保存Excel
        save_excel(statement_df, output_path)
        
        print("-" * 60)
        print("✓ 对账单生成完成！")
        print("=" * 60)
        
    except Exception as e:
        print(f"❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        return


if __name__ == "__main__":
    main()
