# 订单出货与对账自动化

从实际用户需求出发，设计标准化输入，统一支撑出货、客户对账与经营汇总。

**[打开在线交互演示](https://zhaoxiaoye1.github.io/order-reconciliation-workflow/)** · [查看演示页面源文件](docs/index.html)

![项目展示](docs/assets/preview.png)

## 解决的问题

- 订单来自零散沟通，出货与对账需要重复整理。
- 直接订货与代付业务需要不同的利润和结算口径。
- 报表更新需要兼容使用者已维护的业务记录。

![交互演示](docs/assets/demo.png)

## 如何查看

在线演示无需安装。GitHub 的文件列表下方会直接显示本说明和预览图。点击“打开在线交互演示”可操作页面。

```bash
pip install -r requirements.txt
python src/run_demo.py
```

`outputs/` 中生成分组对账和利润应收 Excel。`delivery_demo.xlsx` 提供演示出货明细。

## 我的工作与 AI 协作

赵小也负责需求梳理、业务规则、方案选择、结果核查与交付，使用 AI 编码工具辅助实现、调试与展示制作。

## 演示说明

客户、商品、订单和金额使用构造的演示数据，沿用实际项目的利润与分组逻辑。浏览器试算随数量更新采购成本，回款按已回／未回两种状态处理。即时通讯订单自动录入正在迭代。
