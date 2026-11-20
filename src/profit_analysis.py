#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
单课题组利润分析 + 回款表
"""

# ==================== 路径配置（可在此直接填写，命令行参数会覆盖） ====================
INPUT_FILE = 'examples/orders.xlsx'
OUTPUT_DIR = 'outputs'

import argparse
import os
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = [
    "采购日期",
    "一级目录（单位）",
    "二级目录（课题组）",
    "三级目录价（采购人）",
    "产品",
    "品牌",
    "规格",
    "销售单价",
    "数量",
    "总价",
    "采购总价",
    "开票日期",
    "回款日期",
    "是否代付",
    "配送成本",
    "额外成本",
    "备注",
]


def clean_numeric(value):
    """清洗数值：字符串/逗号/空值 -> float，缺失按0"""
    if pd.isna(value):
        return 0.0
    s = str(value).strip()
    if s == "" or s.lower() in ["none", "null", "nan", "无", "空"]:
        return 0.0
    s = s.replace(",", "")
    try:
        return float(s)
    except Exception:
        return 0.0


def parse_date(value):
    """解析日期：支持 datetime / 字符串，失败返回 NaT"""
    if pd.isna(value):
        return pd.NaT
    s = str(value).strip()
    if s == "" or s.lower() in ["none", "null", "nan", "无", "空"]:
        return pd.NaT
    if isinstance(value, datetime):
        return value
    try:
        return pd.to_datetime(s, errors="coerce")
    except Exception:
        return pd.NaT


def normalize_paid_flag(value):
    if pd.isna(value):
        return "否"
    s = str(value).strip()
    return "是" if s == "是" else "否"


def compute_profit_columns(df):
    """计算利润与回款相关列"""
    df = df.copy()
    df["销售单价"] = df["销售单价"].apply(clean_numeric)
    df["数量"] = df["数量"].apply(clean_numeric)
    df["总价"] = df["总价"].apply(clean_numeric)
    df["采购总价"] = df["采购总价"].apply(clean_numeric)
    df["配送成本"] = df["配送成本"].apply(clean_numeric)
    df["额外成本"] = df["额外成本"].apply(clean_numeric)

    df["是否代付"] = df["是否代付"].apply(normalize_paid_flag)
    df["采购日期"] = df["采购日期"].apply(parse_date)
    df["开票日期"] = df["开票日期"].apply(parse_date)
    df["回款日期"] = df["回款日期"].apply(parse_date)

    df["基础毛利润"] = (
        df["总价"] - df["采购总价"] - df["配送成本"] - df["额外成本"]
    )
    df["经营利润"] = df.apply(
        lambda r: 0.0 if r["是否代付"] == "是" else r["基础毛利润"], axis=1
    )
    df["现金利润"] = df.apply(
        lambda r: 0.0 if pd.isna(r["回款日期"]) else r["经营利润"], axis=1
    )

    def profit_status(r):
        if r["是否代付"] == "是":
            return "代付业务"
        if r["经营利润"] <= 0:
            return "不赚钱"
        if pd.isna(r["回款日期"]):
            return "压款"
        return "健康"

    df["利润状态"] = df.apply(profit_status, axis=1)

    df["应收金额"] = df.apply(
        lambda r: 0.0 if r["是否代付"] == "是" else r["总价"], axis=1
    )
    df["已收金额"] = df.apply(
        lambda r: r["应收金额"] if not pd.isna(r["回款日期"]) else 0.0, axis=1
    )
    df["未收金额"] = df["应收金额"] - df["已收金额"]

    df["开票状态"] = df["开票日期"].apply(lambda x: "已开票" if not pd.isna(x) else "未开票")
    df["回款状态"] = df["回款日期"].apply(lambda x: "已回款" if not pd.isna(x) else "未回款")

    def aging_days(r):
        base = r["开票日期"]
        if pd.isna(base):
            base = r["采购日期"]
        if pd.isna(base):
            return pd.NA
        return (datetime.today().date() - base.date()).days

    df["账龄（天）"] = df.apply(aging_days, axis=1)

    def aging_bucket(days):
        if pd.isna(days):
            return ""
        if days <= 30:
            return "0-30"
        if days <= 60:
            return "31-60"
        if days <= 90:
            return "61-90"
        return "90+"

    df["账龄分桶"] = df["账龄（天）"].apply(aging_bucket)

    return df


def build_pivot(df, index_cols):
    agg = {
        "总价": "sum",
        "采购总价": "sum",
        "配送成本": "sum",
        "额外成本": "sum",
        "基础毛利润": "sum",
        "经营利润": "sum",
        "现金利润": "sum",
        "未收金额": "sum",
        "应收金额": "sum",
        "已收金额": "sum",
    }
    pv = df.pivot_table(index=index_cols, values=list(agg.keys()), aggfunc=agg, fill_value=0)
    pv = pv.reset_index()
    pv["基础毛利率"] = pv.apply(lambda r: r["基础毛利润"] / r["总价"] if r["总价"] != 0 else 0.0, axis=1)
    pv["经营利润率"] = pv.apply(lambda r: r["经营利润"] / r["总价"] if r["总价"] != 0 else 0.0, axis=1)
    pv["回款率"] = pv.apply(lambda r: r["已收金额"] / r["应收金额"] if r["应收金额"] != 0 else 0.0, axis=1)
    return pv


def build_pivots(df):
    """构建四个维度的汇总透视表"""
    pivots = {
        "按单位汇总": build_pivot(df, ["一级目录（单位）"]),
        "按课题组汇总": build_pivot(df, ["二级目录（课题组）"]),
        "按采购人汇总": build_pivot(df, ["三级目录价（采购人）"]),
        "按产品汇总": build_pivot(df, ["产品"]),
    }
    return pivots


def auto_fit_columns(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value is None:
                continue
            val = str(cell.value)
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max_len + 2, 40)


def apply_formats(ws, percent_cols=None, money_cols=None):
    if percent_cols is None:
        percent_cols = []
    if money_cols is None:
        money_cols = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.row == 1:
                cell.font = Font(bold=True)
            if cell.column in money_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "0.00"
            if cell.column in percent_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "0.00%"


def export_excel(df_detail, pivots, df_receivable, output_path, filter_info):
    """导出Excel（含格式化和口径说明）"""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_detail.to_excel(writer, sheet_name="明细_利润", index=False)
        df_receivable.to_excel(writer, sheet_name="回款_应收", index=False)

        # 汇总sheet：写筛选说明 + 口径说明 + 多个pivot
        sheet_name = "汇总_利润"
        start_row = 1
        summary_rows = []
        summary_rows.append(["筛选条件", filter_info])
        summary_rows.append(["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
        summary_rows.append(["口径说明", "基础毛利润=总价-采购总价-配送成本-额外成本；经营 warns 代付=0；现金利润=已回款才计入"])
        summary_df = pd.DataFrame(summary_rows, columns=["字段", "说明"])
        summary_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=start_row - 1)
        start_row += len(summary_df) + 2

        for title, pv in pivots.items():
            pd.DataFrame([[title]]).to_excel(writer, sheet_name=sheet_name, index=False, header=False, startrow=start_row - 1)
            start_row += 1
            pv.to_excel(writer, sheet_name=sheet_name, index=False, startrow=start_row - 1)
            start_row += len(pv) + 3

    wb = load_workbook(output_path)

    # 明细_利润格式
    ws_detail = wb["明细_利润"]
    ws_detail.freeze_panes = "A2"
    auto_fit_columns(ws_detail)

    # 回款_应收格式
    ws_recv = wb["回款_应收"]
    ws_recv.freeze_panes = "A2"
    auto_fit_columns(ws_recv)

    # 汇总_利润格式
    ws_sum = wb["汇总_利润"]
    auto_fit_columns(ws_sum)

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="单课题组利润分析 + 回款表")
    parser.add_argument("--input", default="", help="母表路径.xlsx（可选，不填则使用脚本顶部默认路径）")
    parser.add_argument("--outdir", default="", help="输出目录(可选)")
    parser.add_argument("--group", default="", help="课题组名(可选)")
    parser.add_argument("--unit", default="", help="单位名(可选)")
    args = parser.parse_args()

    # 使用命令行参数或默认配置
    input_path = args.input.strip() if args.input else INPUT_FILE
    outdir = args.outdir.strip() if args.outdir else OUTPUT_DIR
    group = args.group.strip()
    unit = args.unit.strip()

    if not input_path:
        raise ValueError("请提供输入文件路径（--input 参数或在脚本顶部配置 INPUT_FILE）")
    
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"输入文件不存在: {input_path}")

    if not outdir:
        outdir = os.path.dirname(os.path.abspath(input_path)) or "."
    os.makedirs(outdir, exist_ok=True)

    df = pd.read_excel(input_path, sheet_name=0, engine="openpyxl")
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"母表缺少必需列: {', '.join(missing)}")

    # 筛选
    filter_info = "全表"
    if unit and group:
        df = df[(df["一级目录（单位）"] == unit) & (df["二级目录（课题组）"] == group)]
        filter_info = f"单位={unit}, 课题组={group}"
    elif group:
        df = df[df["二级目录（课题组）"] == group]
        filter_info = f"课题组={group}"

    if df.empty:
        raise ValueError("筛选后数据为空，请检查筛选条件。")

    df = compute_profit_columns(df)

    # 明细_利润列顺序
    detail_cols = REQUIRED_COLUMNS + [
        "是否代付",
        "配送成本",
        "额外成本",
        "基础毛利润",
        "经营利润",
        "现金利润",
        "利润状态",
        "应收金额",
        "已收金额",
        "未收金额",
        "开票日期",
        "回款日期",
        "开票状态",
        "回款状态",
        "账龄（天）",
        "账龄分桶",
        "备注",
    ]
    for c in detail_cols:
        if c not in df.columns:
            df[c] = ""
    df_detail = df[detail_cols]

    # 汇总
    pivots = build_pivots(df)

    # 回款_应收：明细 + 汇总
    df_receivable = df_detail.copy()

    # 输出
    filename = f"利润分析_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    output_path = os.path.join(outdir, filename)
    export_excel(df_detail, pivots, df_receivable, output_path, filter_info)

    print(f"✅ 生成完成：{output_path}")


if __name__ == "__main__":
    main()
