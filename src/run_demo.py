from pathlib import Path
import pandas as pd
from profit_analysis import compute_profit_columns
from make_group_statements import write_or_update_workbook

root = Path(__file__).resolve().parents[1]
out = root / "outputs"
out.mkdir(exist_ok=True)
df = pd.read_excel(root / "examples/orders.xlsx")
report = compute_profit_columns(df)
report.to_excel(out / "profit_and_receivables.xlsx", index=False)
for (unit, group), subset in df.groupby(["一级目录（单位）", "二级目录（课题组）"], sort=True):
    write_or_update_workbook(str(out / f"{unit}-{group}.xlsx"), subset.copy(), unit, group)
delivery = df[["产品", "品牌", "规格", "数量", "销售单价", "总价"]]
delivery.to_excel(out / "delivery_demo.xlsx", index=False)
print(out)
