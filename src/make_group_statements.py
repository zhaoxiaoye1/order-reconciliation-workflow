#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
按课题组自动生成对账/账单Excel脚本
"""

import pandas as pd
import argparse
import os
import re
from datetime import datetime
from collections import defaultdict
import warnings

warnings.filterwarnings('ignore')

# ==================== 配置区域（可在此直接填写，命令行参数会覆盖） ====================
# 【输入表格地址（我来填）】=
INPUT_FILE = 'examples/orders.xlsx'

# 【输出文件夹（可选，不填则默认与输入表格同目录）】=
OUTPUT_DIR = 'outputs'

# ==================== 常量定义 ====================
# 必需列
REQUIRED_COLUMNS = [
    "一级目录（单位）", "二级目录（课题组）", "三级目录价（采购人）",
    "产品", "品牌", "规格", "销售单价", "数量", "总价", "采购总价",
    "采购日期", "是否代付", "备注"
]

# SheetA表头
SHEET_A_HEADERS = [
    "序号", "货物名称", "品牌", "规格/型号", "数量", "单价（元）", 
    "金额（元）", "采购人", "采购日期", "备注"
]

# SheetB表头
SHEET_B_HEADERS = [
    "序号", "货物名称", "品牌", "规格/型号", "数量", "单价（元）", 
    "结算金额（元）", "采购价", "采购人", "备注"
]


def clean_filename(text):
    """清理文件名，移除非法字符"""
    if pd.isna(text) or text == '':
        return "未知"
    text = str(text).strip()
    # 替换非法字符：/ \ : * ? " < > |
    illegal_chars = r'[/\\:*?"<>|]'
    text = re.sub(illegal_chars, '_', text)
    return text


def clean_numeric(value):
    """清洗数值：处理字符串、逗号、空值等"""
    if pd.isna(value) or value == '' or value is None:
        return pd.NA
    
    if isinstance(value, (int, float)):
        return float(value)
    
    str_value = str(value).strip()
    if str_value == '' or str_value.lower() in ['nan', 'none', 'null']:
        return pd.NA
    
    str_value = str_value.replace(',', '')
    
    try:
        return float(str_value)
    except (ValueError, TypeError):
        return pd.NA


def load_data(file_path):
    """读取Excel文件的第一个sheet"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"输入文件不存在: {file_path}")
    
    try:
        df = pd.read_excel(file_path, sheet_name=0, engine='openpyxl')
        print(f"✓ 成功读取文件: {file_path}")
        print(f"  数据行数: {len(df)}")
        return df
    except Exception as e:
        raise Exception(f"读取Excel文件失败: {e}")


def split_by_group(df):
    """按课题组分组数据"""
    # 检查必需列
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(f"缺少必需列: {', '.join(missing_cols)}")
    
    # 按课题组分组
    groups = {}
    for idx, row in df.iterrows():
        unit = row.get("一级目录（单位）", "")
        group = row.get("二级目录（课题组）", "")
        
        if pd.isna(unit):
            unit = ""
        if pd.isna(group):
            group = ""
        
        key = (str(unit).strip(), str(group).strip())
        if key not in groups:
            groups[key] = []
        groups[key].append(row.to_dict())
    
    print(f"✓ 共识别到 {len(groups)} 个课题组")
    return groups


def build_sheet_a(df_group, unit="", group=""):
    """构建SheetA：直接预定（是否代付为否或空）"""
    result_data = []
    
    for idx, row in df_group.iterrows():
        is_paid = row.get("是否代付", "")
        if pd.isna(is_paid):
            is_paid = ""
        else:
            is_paid = str(is_paid).strip()
        
        # 只处理"否"或空的情况
        if is_paid != "是":
            seq_num = len(result_data) + 1
            
            product = row.get("产品", "")
            if pd.isna(product):
                product = ""
            else:
                product = str(product).strip()
            
            brand = row.get("品牌", "")
            if pd.isna(brand):
                brand = ""
            else:
                brand = str(brand).strip()
            
            spec = row.get("规格", "")
            if pd.isna(spec):
                spec = ""
            else:
                spec = str(spec).strip()
            
            row_num = idx + 2  # Excel行号（从2开始，因为第1行是表头）
            quantity = clean_numeric(row.get("数量", pd.NA))
            if pd.isna(quantity):
                print(f"  ⚠ 警告: 课题组[{unit}-{group}] 第{row_num}行 产品[{product}] 数量无法转换为数值，已跳过")
                continue
            
            unit_price = clean_numeric(row.get("销售单价", pd.NA))
            if pd.isna(unit_price):
                print(f"  ⚠ 警告: 课题组[{unit}-{group}] 第{row_num}行 产品[{product}] 销售单价无法转换为数值，已跳过")
                continue
            
            total_price = clean_numeric(row.get("总价", pd.NA))
            if pd.isna(total_price):
                total_price = round(unit_price * quantity, 2)
            else:
                total_price = round(total_price, 2)
            
            purchaser = row.get("三级目录价（采购人）", "")
            if pd.isna(purchaser):
                purchaser = ""
            else:
                purchaser = str(purchaser).strip()
            
            purchase_date = row.get("采购日期", "")
            if pd.isna(purchase_date):
                purchase_date = ""
            else:
                if isinstance(purchase_date, datetime):
                    purchase_date = purchase_date.strftime("%Y-%m-%d")
                else:
                    purchase_date = str(purchase_date).strip()
            
            remark = row.get("备注", "")
            if pd.isna(remark):
                remark = ""
            else:
                remark = str(remark).strip()
            
            result_data.append({
                "序号": seq_num,
                "货物名称": product,
                "品牌": brand,
                "规格/型号": spec,
                "数量": int(quantity) if quantity == int(quantity) else quantity,
                "单价（元）": round(unit_price, 2),
                "金额（元）": total_price,
                "采购人": purchaser,
                "采购日期": purchase_date,
                "备注": remark
            })
    
    return pd.DataFrame(result_data, columns=SHEET_A_HEADERS)


def build_sheet_b(df_group, unit="", group=""):
    """构建SheetB：代付（是否代付为是）"""
    result_data = []
    
    for idx, row in df_group.iterrows():
        is_paid = row.get("是否代付", "")
        if pd.isna(is_paid):
            is_paid = ""
        else:
            is_paid = str(is_paid).strip()
        
        # 只处理"是"的情况
        if is_paid == "是":
            seq_num = len(result_data) + 1
            
            product = row.get("产品", "")
            if pd.isna(product):
                product = ""
            else:
                product = str(product).strip()
            
            brand = row.get("品牌", "")
            if pd.isna(brand):
                brand = ""
            else:
                brand = str(brand).strip()
            
            spec = row.get("规格", "")
            if pd.isna(spec):
                spec = ""
            else:
                spec = str(spec).strip()
            
            row_num = idx + 2  # Excel行号
            quantity = clean_numeric(row.get("数量", pd.NA))
            if pd.isna(quantity):
                print(f"  ⚠ 警告: 课题组[{unit}-{group}] 第{row_num}行 产品[{product}] 数量无法转换为数值，已跳过")
                continue
            
            unit_price = clean_numeric(row.get("销售单价", pd.NA))
            if pd.isna(unit_price):
                print(f"  ⚠ 警告: 课题组[{unit}-{group}] 第{row_num}行 产品[{product}] 销售单价无法转换为数值，已跳过")
                continue
            
            purchase_price = clean_numeric(row.get("采购总价", pd.NA))
            if pd.isna(purchase_price):
                print(f"  ⚠ 警告: 课题组[{unit}-{group}] 第{row_num}行 产品[{product}] 采购总价无法转换为数值，使用0.00")
                purchase_price = 0.0
            else:
                purchase_price = round(purchase_price, 2)
            
            total_price = clean_numeric(row.get("总价", pd.NA))
            if pd.isna(total_price):
                total_price = round(unit_price * quantity, 2)
            else:
                total_price = round(total_price, 2)
            
            purchaser = row.get("三级目录价（采购人）", "")
            if pd.isna(purchaser):
                purchaser = ""
            else:
                purchaser = str(purchaser).strip()
            
            remark = row.get("备注", "")
            if pd.isna(remark):
                remark = ""
            else:
                remark = str(remark).strip()
            
            result_data.append({
                "序号": seq_num,
                "货物名称": product,
                "品牌": brand,
                "规格/型号": spec,
                "数量": int(quantity) if quantity == int(quantity) else quantity,
                "单价（元）": round(unit_price, 2),
                "结算金额（元）": total_price,
                "采购价": purchase_price,
                "采购人": purchaser,
                "备注": remark
            })
    
    return pd.DataFrame(result_data, columns=SHEET_B_HEADERS)


def build_sheet_c(df_group, ws):
    """构建SheetC：账单统计表"""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    
    # 设置列宽
    ws.column_dimensions['A'].width = 18  # 表1类别
    ws.column_dimensions['B'].width = 18  # 表1金额
    ws.column_dimensions['C'].width = 15  # 表1时间
    ws.column_dimensions['D'].width = 5   # 间隔
    ws.column_dimensions['E'].width = 10  # 表2序号
    ws.column_dimensions['F'].width = 15  # 表2报销金额
    ws.column_dimensions['G'].width = 15  # 表2报销时间
    ws.column_dimensions['H'].width = 20  # 表2订单编号
    ws.column_dimensions['I'].width = 8   # 间隔（表2和表3之间）
    ws.column_dimensions['J'].width = 18  # 表3累计
    ws.column_dimensions['K'].width = 18  # 表3已报销
    ws.column_dimensions['L'].width = 18  # 表3剩余待报销
    
    # 样式定义
    title_font = Font(bold=True, size=12)
    header_font = Font(bold=True, size=10)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    title_fill_blue = PatternFill(start_color="B0E0E6", end_color="B0E0E6", fill_type="solid")
    title_fill_green = PatternFill(start_color="B0E6B0", end_color="B0E6B0", fill_type="solid")
    center_align = Alignment(horizontal='center', vertical='center')
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ========== 表1：订货清单明细 ==========
    # 标题
    ws['A1'] = "表1：订货清单明细"
    ws['A1'].font = title_font
    ws['A1'].fill = title_fill_blue
    ws['A1'].alignment = center_align
    ws.merge_cells('A1:C1')
    
    # 表头
    ws['A2'] = "类别"
    ws['B2'] = "金额（元）"
    ws['C2'] = "时间"
    for col in ['A', 'B', 'C']:
        cell = ws[f'{col}2']
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = border
    
    # 统计数据（使用(year, month)作为键）
    month_stats = defaultdict(lambda: {"代付": 0.0, "直接预定": 0.0})
    
    for idx, row in df_group.iterrows():
        purchase_date = row.get("采购日期", "")
        if pd.isna(purchase_date):
            continue
        
        # 解析日期，同时提取年份和月份
        if isinstance(purchase_date, datetime):
            year = purchase_date.year
            month = purchase_date.month
        else:
            try:
                if isinstance(purchase_date, str):
                    dt = pd.to_datetime(purchase_date)
                    year = dt.year
                    month = dt.month
                else:
                    continue
            except:
                continue
        
        total_price = clean_numeric(row.get("总价", pd.NA))
        if pd.isna(total_price):
            continue
        
        is_paid = row.get("是否代付", "")
        if pd.isna(is_paid):
            is_paid = ""
        else:
            is_paid = str(is_paid).strip()
        
        # 使用(year, month)作为键
        month_key = (year, month)
        if is_paid == "是":
            month_stats[month_key]["代付"] += total_price
        else:
            month_stats[month_key]["直接预定"] += total_price
    
    # 写入统计数据
    row_idx = 3
    total_daifu = 0.0
    total_direct = 0.0
    
    for year, month in sorted(month_stats.keys()):
        # 代付行
        ws[f'A{row_idx}'] = "代付"
        ws[f'B{row_idx}'] = round(month_stats[(year, month)]["代付"], 2)
        ws[f'C{row_idx}'] = f"{year}年{month}月"
        for col in ['A', 'B', 'C']:
            cell = ws[f'{col}{row_idx}']
            cell.alignment = center_align
            cell.border = border
            if col == 'B':
                cell.number_format = '0.00'
        total_daifu += month_stats[(year, month)]["代付"]
        row_idx += 1
        
        # 直接预定行
        ws[f'A{row_idx}'] = "直接预定"
        ws[f'B{row_idx}'] = round(month_stats[(year, month)]["直接预定"], 2)
        ws[f'C{row_idx}'] = f"{year}年{month}月"
        for col in ['A', 'B', 'C']:
            cell = ws[f'{col}{row_idx}']
            cell.alignment = center_align
            cell.border = border
            if col == 'B':
                cell.number_format = '0.00'
        total_direct += month_stats[(year, month)]["直接预定"]
        row_idx += 1
    
    # 合计行
    total_all = total_daifu + total_direct
    ws[f'A{row_idx}'] = "合计（人民币大写）："
    ws[f'B{row_idx}'] = round(total_all, 2)
    ws[f'C{row_idx}'] = ""
    for col in ['A', 'B', 'C']:
        cell = ws[f'{col}{row_idx}']
        cell.font = Font(bold=True, size=11)
        cell.fill = header_fill
        if col == 'A':
            cell.alignment = Alignment(horizontal='left', vertical='center')
        elif col == 'B':
            cell.alignment = center_align
            cell.number_format = '0.00'
        else:
            cell.alignment = center_align
        cell.border = border
    
    # ========== 表2：报销清单明细（固定模板） ==========
    # 标题
    ws['E1'] = "表2：报销清单明细"
    ws['E1'].font = title_font
    ws['E1'].fill = title_fill_green
    ws['E1'].alignment = center_align
    ws.merge_cells('E1:H1')
    
    # 表头
    headers2 = ["序号", "报销金额", "报销时间", "订单编号"]
    for i, header in enumerate(headers2):
        col_letter = chr(ord('E') + i)
        ws[f'{col_letter}2'] = header
        cell = ws[f'{col_letter}2']
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # 序号1-24
    for i in range(1, 25):
        row_idx = i + 2
        ws[f'E{row_idx}'] = i
        for col in ['E', 'F', 'G', 'H']:
            cell = ws[f'{col}{row_idx}']
            cell.alignment = center_align
            cell.border = border
            if col == 'F':
                cell.number_format = '0.00'
    
    # 小计
    ws[f'E{27}'] = "小计"
    ws[f'F{27}'] = 0
    ws[f'F{27}'].number_format = '0.00'
    ws.merge_cells('E27:F27')
    for col in ['E', 'F', 'G', 'H']:
        cell = ws[f'{col}27']
        cell.alignment = center_align
        cell.border = border
        if col == 'E':
            cell.font = header_font
    
    # ========== 表3：总账单情况（固定模板，横向三列） ==========
    # 标题（放在表2右边，中间隔I列）
    ws['J1'] = "表3：总账单情况"
    ws['J1'].font = title_font
    ws['J1'].fill = title_fill_green
    ws['J1'].alignment = center_align
    ws.merge_cells('J1:L1')
    
    # 表头（横向三列）
    headers3 = ["2026年累计（元）", "已报销（元）", "剩余待报销（元）"]
    for i, header in enumerate(headers3):
        col_letter = chr(ord('J') + i)
        ws[f'{col_letter}2'] = header
        cell = ws[f'{col_letter}2']
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # 数值行（留空，由用户手填）
    for i in range(3):
        col_letter = chr(ord('J') + i)
        ws[f'{col_letter}3'] = ""
        cell = ws[f'{col_letter}3']
        cell.alignment = center_align
        cell.border = border
        cell.number_format = '0.00'


def format_sheet(ws, headers, sheet_title=""):
    """格式化SheetA或SheetB"""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    
    # 边框样式
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # 标题行样式（第1行）
    if sheet_title:
        # 创建标题行
        title_font = Font(bold=True, size=15)
        title_fill = PatternFill(start_color="B0E0E6", end_color="B0E0E6", fill_type="solid")
        last_col = get_column_letter(len(headers))
        ws.merge_cells(f'A1:{last_col}1')
        ws['A1'] = sheet_title
        ws['A1'].font = title_font
        ws['A1'].fill = title_fill
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 27
        header_row = 2
    else:
        header_row = 1
    
    # 表头样式（第2行或第1行）
    header_font = Font(bold=True, size=11)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    for col_idx, header in enumerate(headers, 1):
        col_letter = get_column_letter(col_idx)
        cell = ws[f'{col_letter}{header_row}']
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    
    ws.row_dimensions[header_row].height = 20
    
    # 列宽设置
    widths = {
        'A': 8,   # 序号
        'B': 30,  # 货物名称
        'C': 15,  # 品牌
        'D': 25,  # 规格/型号
        'E': 10,  # 数量
        'F': 12,  # 单价
        'G': 12,  # 金额/结算金额
        'H': 15,  # 采购价（SheetB）或采购人（SheetA）
        'I': 15,  # 采购人（SheetA）或采购日期（SheetA）
        'J': 35   # 备注（SheetA）或备注（SheetB）
    }
    
    for col_letter, width in widths.items():
        col_num = ord(col_letter) - ord('A') + 1
        if col_num <= len(headers):
            ws.column_dimensions[col_letter].width = width
    
    # 数据格式和边框
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    right_align = Alignment(horizontal='right', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    
    data_start_row = header_row + 1
    for row in range(data_start_row, ws.max_row + 1):
        for col_idx in range(1, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            cell = ws[f'{col_letter}{row}']
            cell.border = thin_border
            
            # 序号列居中
            if col_idx == 1:
                cell.alignment = center_align
            # 数量列居中
            elif col_idx == 5:  # E列
                cell.alignment = center_align
            # 单价和金额列右对齐，保留2位小数
            elif col_idx in [6, 7]:  # F, G列（单价、金额）
                cell.alignment = right_align
                if cell.value is not None and isinstance(cell.value, (int, float)):
                    cell.number_format = '0.00'
            # 采购价列（SheetB的H列）右对齐，保留2位小数
            elif col_idx == 8 and '结算金额' in headers:  # SheetB的采购价列
                cell.alignment = right_align
                if cell.value is not None and isinstance(cell.value, (int, float)):
                    cell.number_format = '0.00'
            # 文本列（货物名称、规格、备注等）左对齐，自动换行
            elif col_idx in [2, 4, len(headers)]:  # 货物名称、规格、备注
                cell.alignment = left_align
            # 其他列左对齐
            else:
                cell.alignment = left_align
    
    # 添加合计行（先记录数据末行）
    last_data_row = ws.max_row
    total_row = last_data_row + 1
    
    # 合计标签
    ws[f'A{total_row}'] = "合计"
    ws[f'A{total_row}'].font = Font(bold=True)
    ws[f'A{total_row}'].alignment = center_align
    ws[f'A{total_row}'].border = thin_border
    ws[f'A{total_row}'].fill = header_fill
    
    # 金额列求和（G列）
    amount_col = get_column_letter(7)  # G列
    if last_data_row >= data_start_row:
        ws[f'{amount_col}{total_row}'] = f"=SUM({amount_col}{data_start_row}:{amount_col}{last_data_row})"
    else:
        ws[f'{amount_col}{total_row}'] = 0
    ws[f'{amount_col}{total_row}'].font = Font(bold=True)
    ws[f'{amount_col}{total_row}'].alignment = right_align
    ws[f'{amount_col}{total_row}'].number_format = '0.00'
    ws[f'{amount_col}{total_row}'].border = thin_border
    ws[f'{amount_col}{total_row}'].fill = header_fill
    
    # 其他列留空但加边框和底色
    for col_idx in range(2, len(headers) + 1):
        if col_idx != 7:  # 跳过金额列
            col_letter = get_column_letter(col_idx)
            cell = ws[f'{col_letter}{total_row}']
            cell.border = thin_border
            cell.fill = header_fill
    
    # 自动筛选（覆盖到合计行）
    ws.auto_filter.ref = f'A{header_row}:{get_column_letter(len(headers))}{total_row}'
    
    # 冻结表头行（A3）
    ws.freeze_panes = 'A3'


def preserve_sheet_c_table2_table3(old_wb, new_wb):
    """保留旧文件SheetC中的表2和表3内容"""
    from openpyxl.styles import Font, PatternFill, Border, Alignment
    
    if '账单' not in old_wb.sheetnames:
        return
    
    old_ws = old_wb['账单']
    new_ws = new_wb['账单']
    
    def copy_cell_style(old_cell, new_cell):
        """复制单元格样式"""
        if old_cell.has_style:
            # 复制字体
            if old_cell.font:
                new_cell.font = Font(
                    name=old_cell.font.name,
                    size=old_cell.font.size,
                    bold=old_cell.font.bold,
                    italic=old_cell.font.italic,
                    underline=old_cell.font.underline,
                    strike=old_cell.font.strike,
                    color=old_cell.font.color
                )
            
            # 复制填充
            if old_cell.fill:
                if old_cell.fill.fill_type:
                    new_cell.fill = PatternFill(
                        fill_type=old_cell.fill.fill_type,
                        start_color=old_cell.fill.start_color,
                        end_color=old_cell.fill.end_color
                    )
            
            # 复制边框
            if old_cell.border:
                new_cell.border = Border(
                    left=old_cell.border.left,
                    right=old_cell.border.right,
                    top=old_cell.border.top,
                    bottom=old_cell.border.bottom
                )
            
            # 复制对齐
            if old_cell.alignment:
                new_cell.alignment = Alignment(
                    horizontal=old_cell.alignment.horizontal,
                    vertical=old_cell.alignment.vertical,
                    wrap_text=old_cell.alignment.wrap_text,
                    shrink_to_fit=old_cell.alignment.shrink_to_fit,
                    indent=old_cell.alignment.indent
                )
            
            # 复制数字格式
            new_cell.number_format = old_cell.number_format
    
    # 保留合并单元格（表2和表3区域）
    for merged_range in old_ws.merged_cells.ranges:
        # 检查是否在表2或表3区域内
        min_col, min_row, max_col, max_row = merged_range.bounds
        # 表2区域：E1:H27 (col 5-8, row 1-27)
        # 表3区域：J1:L3 (col 10-12, row 1-3)
        if (5 <= min_col <= 8 and 1 <= min_row <= 27) or (10 <= min_col <= 12 and 1 <= min_row <= 3):
            new_ws.merge_cells(str(merged_range))
    
    # 保留表2区域（E1:H27）
    for row in range(1, 28):
        for col in range(5, 9):  # E-H列 (col 5-8)
            col_letter = chr(ord('A') + col - 1)  # 修正：col=5时应该是E，即'A'+4
            old_cell = old_ws[f'{col_letter}{row}']
            new_cell = new_ws[f'{col_letter}{row}']
            
            # 复制值
            if old_cell.value is not None:
                new_cell.value = old_cell.value
            
            # 复制样式
            copy_cell_style(old_cell, new_cell)
    
    # 保留表3区域（J1:L3，横向三列，中间隔I列）
    for row in range(1, 4):
        for col in range(10, 13):  # J-L列 (col 10-12)
            col_letter = chr(ord('A') + col - 1)  # 修正：col=10时应该是J，即'A'+9
            old_cell = old_ws[f'{col_letter}{row}']
            new_cell = new_ws[f'{col_letter}{row}']
            
            # 复制值
            if old_cell.value is not None:
                new_cell.value = old_cell.value
            
            # 复制样式
            copy_cell_style(old_cell, new_cell)


def write_or_update_workbook(output_path, df_group, unit, group):
    """写入或更新工作簿"""
    from openpyxl import load_workbook
    
    # 构建SheetA和SheetB
    df_a = build_sheet_a(df_group, unit, group)
    df_b = build_sheet_b(df_group, unit, group)
    
    # 检查文件是否存在
    file_exists = os.path.exists(output_path)
    old_wb = None
    
    if file_exists:
        try:
            old_wb = load_workbook(output_path)
            print(f"  → 检测到已存在文件，将保留表2和表3的手填内容")
        except:
            old_wb = None
    
    # 创建新工作簿
    from openpyxl import Workbook
    
    wb = Workbook()
    
    # 删除默认sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # 写入SheetA
    ws_a = wb.create_sheet("直接预定")
    # 先写入表头（第2行，第1行留给标题）
    for c_idx, header in enumerate(SHEET_A_HEADERS, 1):
        ws_a.cell(row=2, column=c_idx, value=header)
    # 再写入数据（从第3行开始）
    if len(df_a) > 0:
        for r_idx, row in enumerate(df_a.itertuples(index=False), 3):
            for c_idx, value in enumerate(row, 1):
                ws_a.cell(row=r_idx, column=c_idx, value=value)
    format_sheet(ws_a, SHEET_A_HEADERS, "直接预定清单")
    
    # 写入SheetB
    ws_b = wb.create_sheet("代付")
    # 先写入表头（第2行，第1行留给标题）
    for c_idx, header in enumerate(SHEET_B_HEADERS, 1):
        ws_b.cell(row=2, column=c_idx, value=header)
    # 再写入数据（从第3行开始）
    if len(df_b) > 0:
        for r_idx, row in enumerate(df_b.itertuples(index=False), 3):
            for c_idx, value in enumerate(row, 1):
                ws_b.cell(row=r_idx, column=c_idx, value=value)
    format_sheet(ws_b, SHEET_B_HEADERS, "代付清单")
    
    # 构建SheetC
    ws_c = wb.create_sheet("账单")
    build_sheet_c(df_group, ws_c)
    
    # 如果文件存在，保留表2和表3
    if old_wb is not None:
        preserve_sheet_c_table2_table3(old_wb, wb)
        old_wb.close()
    
    # 保存文件
    wb.save(output_path)
    print(f"  ✓ 已保存: {output_path}")


def main():
    """主函数"""
    parser = argparse.ArgumentParser(description='按课题组自动生成对账/账单Excel')
    parser.add_argument('--input', type=str, help='输入Excel文件路径')
    parser.add_argument('--outdir', type=str, help='输出文件夹路径（可选）')
    
    args = parser.parse_args()
    
    # 确定输入文件路径
    input_file = args.input if args.input else INPUT_FILE
    if not input_file:
        print("❌ 错误: 未指定输入文件")
        print("   请使用 --input 参数或在脚本顶部设置 INPUT_FILE 变量")
        return
    
    # 确定输出文件夹
    output_dir = args.outdir if args.outdir else OUTPUT_DIR
    
    if not output_dir or output_dir.strip() == "":
        output_dir = os.path.dirname(os.path.abspath(input_file))
        if not output_dir:
            output_dir = "."
    
    os.makedirs(output_dir, exist_ok=True)
    
    print("=" * 60)
    print("开始按课题组生成对账单")
    print("=" * 60)
    print(f"输入文件: {input_file}")
    print(f"输出目录: {output_dir}")
    print("-" * 60)
    
    try:
        # 1. 读取数据
        df = load_data(input_file)
        
        # 2. 按课题组分组
        groups = split_by_group(df)
        
        # 3. 为每个课题组生成文件
        for (unit, group), rows in groups.items():
            print(f"\n处理课题组: {unit} - {group}")
            
            # 构建该组的DataFrame
            df_group = pd.DataFrame(rows)
            # 重置索引，确保iterrows()正常工作
            df_group.reset_index(drop=True, inplace=True)
            
            # 生成文件名
            safe_unit = clean_filename(unit)
            safe_group = clean_filename(group)
            filename = f"{safe_unit}-{safe_group}.xlsx"
            output_path = os.path.join(output_dir, filename)
            
            # 写入或更新工作簿
            write_or_update_workbook(output_path, df_group, unit, group)
        
        print("\n" + "-" * 60)
        print(f"✓ 共生成 {len(groups)} 个对账单文件！")
        print("=" * 60)
        
    except Exception as e:
        print(f"❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        return


if __name__ == "__main__":
    main()
