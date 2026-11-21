#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
按选择的Excel行号生成出货单脚本
"""

import pandas as pd
import argparse
import os
import re
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import warnings

warnings.filterwarnings('ignore')

# ==================== 配置区域（可在此直接填写，命令行参数会覆盖） ====================
# 【母表路径（我来填）】=
INPUT_FILE = 'examples/orders.xlsx'

# 【出货单模板路径（我来填）】=
TEMPLATE_FILE = 'examples/delivery_template.xlsx'

# 【输出文件夹（可选，不填则默认与母表同目录）】=
OUTPUT_DIR = 'outputs'

# ===== 固定文本（我手动填）=====
TITLE_TEXT = '演示仪器与耗材供应商出货单'
COMPANY_ADDR_TEXT = '公司地址：演示园区（虚构）'
COMPANY_ADDRESS_PHONE = '演示收货地址（虚构）'
HANDLER_NAME = '演示经办人'

# 出货日期：若留空则默认今天
SHIP_DATE_TEXT = ""   # 例如 "2025年10月30日"；留空则用今天
# 出货日期写入方式：True=带标签"出货日期："，False=只写日期值
SHIP_DATE_WITH_LABEL = True

# 订单号写入方式：True=带标签"订单号："，False=只写订单号值
ORDER_WITH_LABEL = True

# 客户名称默认读取"单位-课题组"，我也允许手动覆盖
CUSTOMER_TEXT = ""    # 若非空则用这个；为空则自动取 "一级目录（单位）-二级目录（课题组）"
ADDRESS_TEXT = ""     # 若非空则用这个；为空则尝试从母表列"地址/客户地址"，都没有就留空

# ===== 固定写入坐标（按模板坐标写）=====
TITLE_CELL = "C1"
COMPANY_ADDR_CELL = "C2"
SHIP_DATE_CELL = "G2"     # 只写日期值，不要覆盖"出货日期："标签
ORDER_CELL = "G3"         # 只写订单号值，不要覆盖"订单号："标签
CUSTOMER_CELL = "C3"      # 只写客户名称值，不覆盖"客户名称："
ADDRESS_CELL = "C4"
HANDLER_CELL = "C16"
TOTAL_CELL = "H13"        # 合计金额（右侧）
RMB_UPPER_CELL = "G14"    # 大写金额写这里

# ===== 明细列映射（按模板列字母）=====
DETAIL_START_ROW = 6      # 明细起始行
SEQ_COL = "C"             # 序号列
PRODUCT_COL = "D"         # 货物名称列
SPEC_COL = "E"            # 规格/型号列
QTY_COL = "F"             # 数量列
PRICE_COL = "G"           # 单价列
AMOUNT_COL = "H"          # 金额列

# ==================== 常量定义 ====================
# 必需列（品牌可选，如果没有则只用产品名称）
REQUIRED_COLUMNS = ["产品", "规格", "数量", "销售单价", "总价"]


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


def parse_row_numbers(row_str):
    """解析行号字符串，返回排序后的行号列表"""
    row_str = row_str.strip()
    row_numbers = set()
    
    # 处理逗号分隔
    parts = row_str.split(',')
    for part in parts:
        part = part.strip()
        if '-' in part:
            # 处理范围 79-81
            try:
                start, end = part.split('-')
                start = int(start.strip())
                end = int(end.strip())
                if start > end:
                    raise ValueError(f"行号范围错误: {start} > {end}")
                row_numbers.update(range(start, end + 1))
            except ValueError as e:
                raise ValueError(f"无效的行号范围格式: {part} - {e}")
        else:
            # 单个行号
            try:
                row_numbers.add(int(part))
            except ValueError:
                raise ValueError(f"无效的行号格式: {part}")
    
    return sorted(list(row_numbers))


def normalize_row_range(row_numbers):
    """将行号列表归一化为范围字符串"""
    if not row_numbers:
        return ""
    
    if len(row_numbers) == 1:
        return f"R{row_numbers[0]}"
    
    ranges = []
    start = row_numbers[0]
    end = row_numbers[0]
    
    for i in range(1, len(row_numbers)):
        if row_numbers[i] == end + 1:
            # 连续
            end = row_numbers[i]
        else:
            # 不连续
            if start == end:
                ranges.append(f"R{start}")
            else:
                ranges.append(f"R{start}-{end}")
            start = row_numbers[i]
            end = row_numbers[i]
    
    # 处理最后一段
    if start == end:
        ranges.append(f"R{start}")
    else:
        ranges.append(f"R{start}-{end}")
    
    return ",".join(ranges)


def generate_order_number(row_numbers):
    """生成订单号"""
    today = datetime.now()
    date_str = today.strftime("%Y%m%d")
    row_range = normalize_row_range(row_numbers)
    return f"GC-{date_str}-{row_range}"


def number_to_rmb(amount):
    """将数字转换为人民币大写"""
    if amount == 0:
        return "零元整"
    
    # 定义数字和单位
    num_map = ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]
    unit_map = ["", "拾", "佰", "仟"]
    big_unit_map = ["", "万", "亿"]
    
    # 分离整数和小数部分
    integer_part = int(amount)
    decimal_part = round((amount - integer_part) * 100)
    
    result = []
    
    # 处理整数部分
    if integer_part == 0:
        result.append("零")
    else:
        integer_str = str(integer_part)
        length = len(integer_str)
        
        # 将整数部分按4位分组（从右到左）
        groups = []
        for i in range(0, length, 4):
            start = max(0, length - 4 - i)
            end = length - i
            groups.append(integer_str[start:end])
        
        groups.reverse()  # 从高位组到低位组
        
        for group_idx, group in enumerate(groups):
            group_result = []
            need_zero = False
            
            # 处理组内每一位
            for i, digit_char in enumerate(group):
                digit = int(digit_char)
                pos_in_group = len(group) - 1 - i  # 组内位置：0=个位, 1=十位, 2=百位, 3=千位
                
                if digit != 0:
                    if need_zero:
                        group_result.append("零")
                    group_result.append(num_map[digit])
                    if pos_in_group > 0:
                        group_result.append(unit_map[pos_in_group])
                    need_zero = False
                else:
                    # 当前位是0
                    if pos_in_group > 0:
                        need_zero = True
            
            # 如果组内有非零数字，添加到结果
            if group_result:
                result.extend(group_result)
                # 添加大单位（万、亿）
                big_unit_idx = len(groups) - 1 - group_idx
                if big_unit_idx > 0 and big_unit_idx < len(big_unit_map):
                    result.append(big_unit_map[big_unit_idx])
            elif group_idx < len(groups) - 1:
                # 如果当前组全为0，但后面还有组，可能需要添加"零"
                if result and result[-1] != "零":
                    result.append("零")
    
    result.append("元")
    
    # 处理小数部分（角分）
    if decimal_part == 0:
        result.append("整")
    else:
        jiao = decimal_part // 10
        fen = decimal_part % 10
        
        if jiao > 0:
            result.append(num_map[jiao])
            result.append("角")
        if fen > 0:
            result.append(num_map[fen])
            result.append("分")
        elif jiao == 0:
            result.append("整")
    
    return "".join(result)


def copy_cell_style(source_cell, target_cell):
    """复制单元格的样式"""
    if source_cell.has_style:
        # 复制字体
        if source_cell.font:
            target_cell.font = Font(
                name=source_cell.font.name,
                size=source_cell.font.size,
                bold=source_cell.font.bold,
                italic=source_cell.font.italic,
                underline=source_cell.font.underline,
                strike=source_cell.font.strike,
                color=source_cell.font.color
            )
        
        # 复制填充
        if source_cell.fill and source_cell.fill.fill_type:
            target_cell.fill = PatternFill(
                fill_type=source_cell.fill.fill_type,
                start_color=source_cell.fill.start_color,
                end_color=source_cell.fill.end_color
            )
        
        # 复制边框
        if source_cell.border:
            target_cell.border = Border(
                left=source_cell.border.left,
                right=source_cell.border.right,
                top=source_cell.border.top,
                bottom=source_cell.border.bottom
            )
        
        # 复制对齐
        if source_cell.alignment:
            target_cell.alignment = Alignment(
                horizontal=source_cell.alignment.horizontal,
                vertical=source_cell.alignment.vertical,
                wrap_text=source_cell.alignment.wrap_text,
                shrink_to_fit=source_cell.alignment.shrink_to_fit,
                indent=source_cell.alignment.indent
            )
        
        # 复制数字格式
        target_cell.number_format = source_cell.number_format


def find_page_block_end_row(ws):
    """查找页块结束行：包含'经手人'的那一行"""
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            if cell.value:
                cell_text = str(cell.value).strip()
                # 检查是否是合并单元格的主单元格
                for merged_range in ws.merged_cells.ranges:
                    if cell.coordinate in merged_range:
                        min_col, min_row, max_col, max_row = merged_range.bounds
                        if min_row == row and min_col == col:
                            master_cell = ws.cell(row=min_row, column=min_col)
                            if master_cell.value:
                                cell_text = str(master_cell.value).strip()
                            break
                
                if "经手人" in cell_text:
                    return row
    
    # 如果没找到，返回一个合理的默认值
    return 20


def copy_page_block(ws, source_start_row, source_end_row, target_start_row):
    """复制页块：从source_start_row到source_end_row，复制到target_start_row开始的位置"""
    block_height = source_end_row - source_start_row + 1
    
    # 1. 插入空行
    ws.insert_rows(target_start_row, block_height)
    
    # 2. 复制行高
    for i in range(block_height):
        source_row = source_start_row + i
        target_row = target_start_row + i
        if source_row in ws.row_dimensions:
            ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    
    # 3. 复制列宽（只复制一次）
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        if col_letter in ws.column_dimensions:
            source_col_dim = ws.column_dimensions[col_letter]
            if col_letter not in ws.column_dimensions or target_start_row == 1:
                # 只在第一次复制时设置列宽，或者如果目标从第1行开始则总是复制
                ws.column_dimensions[col_letter].width = source_col_dim.width
    
    # 4. 复制单元格内容和样式
    for i in range(block_height):
        source_row = source_start_row + i
        target_row = target_start_row + i
        
        for col_idx in range(1, ws.max_column + 1):
            source_cell = ws.cell(row=source_row, column=col_idx)
            target_cell = ws.cell(row=target_row, column=col_idx)
            
            # 复制值
            target_cell.value = source_cell.value
            
            # 复制样式
            copy_cell_style(source_cell, target_cell)
    
    # 5. 复制合并单元格结构
    merged_ranges_to_add = []
    for merged_range in list(ws.merged_cells.ranges):
        min_col, min_row, max_col, max_row = merged_range.bounds
        # 如果合并单元格在源页块范围内
        if source_start_row <= min_row <= source_end_row and source_start_row <= max_row <= source_end_row:
            row_offset = target_start_row - source_start_row
            new_min_row = min_row + row_offset
            new_max_row = max_row + row_offset
            new_merged = f"{get_column_letter(min_col)}{new_min_row}:{get_column_letter(max_col)}{new_max_row}"
            merged_ranges_to_add.append(new_merged)
    
    # 添加新的合并单元格
    for merged_str in merged_ranges_to_add:
        ws.merge_cells(merged_str)
    
    return target_start_row + block_height - 1


def replace_page_number(ws, page_start_row, page_end_row, page_num):
    """在页块范围内替换页码：'第1页' -> '第N页'"""
    for row in range(page_start_row, page_end_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            if cell.value:
                cell_text = str(cell.value).strip()
                # 检查是否包含"第"和"页"
                if "第" in cell_text and "页" in cell_text:
                    # 替换页码
                    import re
                    # 匹配"第X页"或"第 X 页"等格式
                    pattern = r'第\s*\d+\s*页'
                    new_text = re.sub(pattern, f'第{page_num}页', cell_text)
                    if new_text != cell_text:
                        # 如果是合并单元格，找到主单元格
                        for merged_range in ws.merged_cells.ranges:
                            if cell.coordinate in merged_range:
                                min_col, min_row, max_col, max_row = merged_range.bounds
                                master_cell = ws.cell(row=min_row, column=min_col)
                                master_cell.value = new_text
                                break
                        else:
                            cell.value = new_text


def load_data(file_path, row_numbers):
    """读取母表数据"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"母表文件不存在: {file_path}")
    
    try:
        df = pd.read_excel(file_path, sheet_name=0, engine='openpyxl')
        print(f"✓ 成功读取母表: {file_path}")
        print(f"  数据总行数: {len(df)}")
    except Exception as e:
        raise Exception(f"读取母表失败: {e}")
    
    # 检查必需列
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(f"母表缺少必需列: {', '.join(missing_cols)}")
    
    # 验证行号（Excel行号从1开始，但pandas索引从0开始）
    max_row = len(df) + 1  # Excel行号（包含表头）
    invalid_rows = [r for r in row_numbers if r < 2 or r > max_row]
    if invalid_rows:
        raise ValueError(f"行号越界: {invalid_rows} (有效范围: 2-{max_row})")
    
    # 提取选中行的数据（Excel行号转pandas索引：行号-2，因为表头占1行，索引从0开始）
    selected_data = []
    for row_num in row_numbers:
        idx = row_num - 2  # Excel行号转索引
        if idx < 0 or idx >= len(df):
            continue
        row_data = df.iloc[idx].to_dict()
        row_data['_excel_row'] = row_num  # 保存原始Excel行号
        selected_data.append(row_data)
    
    if not selected_data:
        raise ValueError("未找到有效的选中行数据")
    
    return pd.DataFrame(selected_data), df.columns.tolist()


def create_delivery_note(template_path, data_df, order_number, output_path):
    """创建出货单"""
    # 加载模板
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"模板文件不存在: {template_path}")
    
    wb = load_workbook(template_path)
    ws = wb.active
    
    # 获取当前日期
    if SHIP_DATE_TEXT:
        date_str = SHIP_DATE_TEXT
    else:
        today = datetime.now()
        date_str = today.strftime("%Y年%m月%d日").replace("年0", "年").replace("月0", "月")
    
    # 写入抬头信息（固定坐标）
    ws[TITLE_CELL].value = TITLE_TEXT
    
    # 公司地址（已包含标签，直接写入）
    ws[COMPANY_ADDR_CELL].value = COMPANY_ADDR_TEXT
    
    # 出货日期（根据配置决定是否带标签）
    if SHIP_DATE_WITH_LABEL:
        ws[SHIP_DATE_CELL].value = f"出货日期：{date_str}"
    else:
        ws[SHIP_DATE_CELL].value = date_str
    
    # 订单号（根据配置决定是否带标签）
    if ORDER_WITH_LABEL:
        ws[ORDER_CELL].value = f"订单号：{order_number}"
    else:
        ws[ORDER_CELL].value = order_number
    
    # 客户名称和地址（带标签写入，避免覆盖模板标签）
    if CUSTOMER_TEXT:
        customer_name = CUSTOMER_TEXT
    else:
        # 从第一条选中行读取
        if len(data_df) > 0:
            first_row = data_df.iloc[0]
            unit = first_row.get("一级目录（单位）", "")
            group = first_row.get("二级目录（课题组）", "")
            if pd.isna(unit):
                unit = ""
            if pd.isna(group):
                group = ""
            customer_name = f"{unit}-{group}".strip("-")
        else:
            customer_name = ""
    
    ws[CUSTOMER_CELL].value = f"客户名称：{customer_name}"
    
    if ADDRESS_TEXT:
        address = ADDRESS_TEXT
    else:
        # 尝试从母表读取地址
        if len(data_df) > 0:
            first_row = data_df.iloc[0]
            address = first_row.get("地址", first_row.get("客户地址", ""))
            if pd.isna(address):
                address = ""
            else:
                address = str(address).strip()
        else:
            address = ""
    
    # C4单元格：写入公司地址电话（带标签）
    ws["C4"].value = f"地址电话：{COMPANY_ADDRESS_PHONE}"
    
    # 经手人行：保留完整标签文本，避免覆盖模板中的"签收人："标签
    ws[HANDLER_CELL].value = f"经手人：{HANDLER_NAME}                                          签收人："
    
    # ========== 分页复制逻辑 ==========
    # 1. 找到页块范围（第1行到包含"经手人"的行）
    page_block_end_row = find_page_block_end_row(ws)
    page_block_height = page_block_end_row  # 从第1行开始
    
    print(f"[DEBUG] 页块范围: 第1行 ~ 第{page_block_end_row}行")
    
    # 2. 计算需要多少页（每页7条明细）
    need_rows = len(data_df)
    rows_per_page = 7
    total_pages = (need_rows + rows_per_page - 1) // rows_per_page  # 向上取整
    
    print(f"[DEBUG] 明细条数: {need_rows}, 每页: {rows_per_page}, 总页数: {total_pages}")
    
    # 3. 复制页块（第2页到第N页）
    page_blocks = []  # 存储每页的起始行和结束行
    page_blocks.append((1, page_block_end_row))  # 第1页
    
    for page_num in range(2, total_pages + 1):
        # 计算目标起始行（上一页结束行的下一行）
        prev_page_end = page_blocks[-1][1]
        target_start_row = prev_page_end + 1
        
        # 复制页块
        new_page_end = copy_page_block(ws, 1, page_block_end_row, target_start_row)
        page_blocks.append((target_start_row, new_page_end))
        
        # 替换页码
        replace_page_number(ws, target_start_row, new_page_end, page_num)
        
        # 更新每页的抬头信息（客户名称、订单号、日期等）
        ws.cell(row=target_start_row + (3 - 1), column=3).value = f"客户名称：{customer_name}"  # C3
        ws.cell(row=target_start_row + (2 - 1), column=7).value = f"出货日期：{date_str}" if SHIP_DATE_WITH_LABEL else date_str  # G2
        ws.cell(row=target_start_row + (3 - 1), column=7).value = f"订单号：{order_number}" if ORDER_WITH_LABEL else order_number  # G3
        ws.cell(row=target_start_row + (4 - 1), column=3).value = f"地址电话：{COMPANY_ADDRESS_PHONE}"  # C4
        ws.cell(row=target_start_row + (16 - 1), column=3).value = f"经手人：{HANDLER_NAME}                                          签收人："  # C16
        
        print(f"[DEBUG] 已复制第{page_num}页: 第{target_start_row}行 ~ 第{new_page_end}行")
    
    # 4. 写入明细数据到每页
    total_amount = 0.0
    data_idx = 0
    
    for page_num in range(total_pages):
        page_start_row, page_end_row = page_blocks[page_num]
        
        # 计算该页的明细起始行（表头下一行，需要找到表头行）
        # 假设表头在第5行（DETAIL_START_ROW - 1），明细从第6行开始
        detail_start_in_page = page_start_row + (DETAIL_START_ROW - 1)  # 页内相对位置转换为绝对行号
        
        # 该页的合计金额（只计算本页明细）
        page_total_amount = 0.0
        
        # 写入该页的明细（最多7条）
        for i in range(rows_per_page):
            if data_idx >= need_rows:
                break
            
            row_data = data_df.iloc[data_idx]
            current_row = detail_start_in_page + i
            seq_num = data_idx + 1  # 全局连续序号
        
            # 货物名称：直接使用产品列，不读取品牌
            product = row_data.get("产品", "")
            if pd.isna(product):
                goods = ""
            else:
                goods = str(product).strip()
            
            # 规格/型号
            spec = row_data.get("规格", row_data.get("规格/型号", ""))
            if pd.isna(spec):
                spec = ""
            else:
                spec = str(spec).strip()
            
            # 数量
            quantity = clean_numeric(row_data.get("数量", pd.NA))
            if pd.isna(quantity):
                quantity = 0.0
            
            # 单价
            unit_price = clean_numeric(row_data.get("销售单价", pd.NA))
            if pd.isna(unit_price):
                unit_price = 0.0
            
            # 金额
            total_price = clean_numeric(row_data.get("总价", pd.NA))
            if pd.isna(total_price):
                total_price = round(unit_price * quantity, 2)
            else:
                total_price = round(total_price, 2)
            
            total_amount += total_price
            page_total_amount += total_price
            
            # 写入到固定列（确保写入主单元格，处理合并单元格情况）
            def get_master_cell(row, col_letter):
                """获取单元格的主单元格（如果是合并单元格）"""
                col = ord(col_letter) - ord('A') + 1
                cell = ws.cell(row=row, column=col)
                for merged_range in ws.merged_cells.ranges:
                    if cell.coordinate in merged_range:
                        min_col, min_row, max_col, max_row = merged_range.bounds
                        return ws.cell(row=min_row, column=min_col)
                return cell
            
            # 序号列
            seq_cell = get_master_cell(current_row, SEQ_COL)
            seq_cell.value = seq_num
            
            # 货物名称列
            product_cell = get_master_cell(current_row, PRODUCT_COL)
            product_cell.value = goods
            
            # 规格/型号列
            spec_cell = get_master_cell(current_row, SPEC_COL)
            spec_cell.value = spec
            
            # 数量列
            qty_cell = get_master_cell(current_row, QTY_COL)
            qty_cell.value = int(quantity) if quantity == int(quantity) else quantity
            
            # 单价列
            price_cell = get_master_cell(current_row, PRICE_COL)
            price_cell.value = round(unit_price, 2)
            price_cell.number_format = '0.00'
            
            # 金额列
            amount_cell = get_master_cell(current_row, AMOUNT_COL)
            amount_cell.value = total_price
            amount_cell.number_format = '0.00'
            
            data_idx += 1
        
        # 5. 写入该页的合计金额和人民币大写
        # 找到该页的合计行（H13位置，需要根据页块计算）
        total_row_in_page = page_start_row + (13 - 1)  # H13在第13行，页内相对位置
        rmb_row_in_page = page_start_row + (14 - 1)   # G14在第14行
        
        # 计算该页明细的结束行
        page_detail_end = detail_start_in_page + min(rows_per_page, need_rows - page_num * rows_per_page) - 1
        
        # 写入合计公式（H13 = SUM(H6:H12) 或对应范围）
        total_cell = get_master_cell(total_row_in_page, AMOUNT_COL)
        total_cell.value = f"=SUM(H{detail_start_in_page}:H{page_detail_end})"
        total_cell.number_format = '0.00'
        
        # 写入人民币大写（G14）- 使用该页的合计金额
        page_total_amount = round(page_total_amount, 2)
        rmb_text = number_to_rmb(page_total_amount)
        rmb_cell = get_master_cell(rmb_row_in_page, RMB_UPPER_CELL[0])  # G列
        rmb_cell.value = rmb_text
        
        print(f"[DEBUG] 第{page_num + 1}页: 明细行 {detail_start_in_page}~{page_detail_end}, 合计行 {total_row_in_page}, 合计金额 {page_total_amount}")
    
    # 最终合计金额（所有页的累计）
    total_amount = round(total_amount, 2)
    
    # 保存文件
    wb.save(output_path)
    print(f"✓ 出货单已保存: {output_path}")
    
    return total_amount


def get_unique_filename(output_dir, base_filename):
    """获取唯一文件名，如果已存在则添加序号"""
    base_name, ext = os.path.splitext(base_filename)
    full_path = os.path.join(output_dir, base_filename)
    
    if not os.path.exists(full_path):
        return base_filename
    
    counter = 1
    while True:
        new_filename = f"{base_name}-{counter:02d}{ext}"
        new_path = os.path.join(output_dir, new_filename)
        if not os.path.exists(new_path):
            return new_filename
        counter += 1


def main():
    """主函数"""
    parser = argparse.ArgumentParser(description='按选择的Excel行号生成出货单')
    parser.add_argument('--input', type=str, help='母表路径')
    parser.add_argument('--template', type=str, help='出货单模板路径')
    parser.add_argument('--outdir', type=str, help='输出文件夹路径（可选）')
    parser.add_argument('--rows', type=str, help='行号选择（如：79, 79-81, 79,80,81），可选，不提供则会在运行时提示输入')
    
    args = parser.parse_args()
    
    # 确定输入文件路径
    input_file = args.input if args.input else INPUT_FILE
    if not input_file:
        print("❌ 错误: 未指定母表文件")
        print("   请使用 --input 参数或在脚本顶部设置 INPUT_FILE 变量")
        return
    
    # 确定模板文件路径
    template_file = args.template if args.template else TEMPLATE_FILE
    if not template_file:
        print("❌ 错误: 未指定模板文件")
        print("   请使用 --template 参数或在脚本顶部设置 TEMPLATE_FILE 变量")
        return
    
    # 确定输出文件夹
    output_dir = args.outdir if args.outdir else OUTPUT_DIR
    
    if not output_dir or output_dir.strip() == "":
        output_dir = os.path.dirname(os.path.abspath(input_file))
        if not output_dir:
            output_dir = "."
    
    os.makedirs(output_dir, exist_ok=True)
    
    # 获取行号（命令行参数优先，否则交互式输入）
    if args.rows:
        rows_input = args.rows
    else:
        print("\n" + "=" * 60)
        print("请输入要出货的Excel行号")
        print("支持格式：")
        print("  - 单个行号：79")
        print("  - 连续范围：79-81")
        print("  - 多个行号：79,80,81")
        print("=" * 60)
        rows_input = input("请输入行号: ").strip()
    
    if not rows_input:
        print("❌ 错误: 未输入行号")
        return
    
    # 解析行号
    try:
        row_numbers = parse_row_numbers(rows_input)
        print(f"✓ 解析行号: {rows_input} -> {row_numbers}")
    except ValueError as e:
        print(f"❌ 错误: 行号格式无效 - {e}")
        return
    
    if not row_numbers:
        print("❌ 错误: 未选择任何行号")
        return
    
    print("=" * 60)
    print("开始生成出货单")
    print("=" * 60)
    print(f"母表文件: {input_file}")
    print(f"模板文件: {template_file}")
    print(f"输出目录: {output_dir}")
    print(f"选中行号: {row_numbers}")
    print("-" * 60)
    
    try:
        # 1. 读取数据
        data_df, columns = load_data(input_file, row_numbers)
        print(f"✓ 成功提取 {len(data_df)} 行数据")
        
        # 2. 生成订单号
        order_number = generate_order_number(row_numbers)
        print(f"✓ 订单号: {order_number}")
        
        # 3. 生成文件名
        filename = f"{order_number}.xlsx"
        filename = get_unique_filename(output_dir, filename)
        output_path = os.path.join(output_dir, filename)
        
        # 4. 创建出货单
        total_amount = create_delivery_note(template_file, data_df, order_number, output_path)
        
        # 5. 输出结果
        print("-" * 60)
        print("✓ 出货单生成完成！")
        print(f"  订单号: {order_number}")
        print(f"  选中行: {row_numbers}")
        print(f"  输出路径: {output_path}")
        print(f"  合计金额: {total_amount:.2f} 元")
        print("=" * 60)
        
    except Exception as e:
        print(f"❌ 错误: {e}")
        import traceback
        traceback.print_exc()
        return


if __name__ == "__main__":
    main()
