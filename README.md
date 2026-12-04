# trip-planner

一个结构化旅行行程规划的 WorkBuddy Skill —— 生成一套 **12 工作表自动联动** 的 Excel 行程手册。

> 本仓库只提供**方法论与通用模板**，不含任何具体地点、日期、价格、航班、酒店或个人身份信息。

## 它做什么

把一次出行拆成 12 张互相联动的表格：

1. 行程明细（数据源）
2. 每日概览（自动 `COUNTIF`/`SUMIF` 汇总）
3. 交通速查与提醒
4. 出行物品携带清单
5. 出行天气预测
6. 行前准备注意事项
7. 航班酒店
8. 机场往返交通规划
9. 市内交通规划
10. 预算明细（输入假设区 + 计算明细 + 结果汇总）
11. 分类汇总（`SUMIF` 聚合 + 占比）
12. 价格依据与说明（置信度分级）

改"输入假设区"的数字，预算与分类汇总全表自动重算。

## 用法

```bash
# 生成空白模板
python3 scripts/generate_trip_workbook.py --output 行程规划.xlsx

# 用配置代入真实数据
cp config.example.json trip.json
# 编辑 trip.json
python3 scripts/generate_trip_workbook.py --output 行程规划.xlsx --config trip.json
```

依赖：`openpyxl`（`pip install openpyxl`）。

## 安装为 WorkBuddy Skill

将整个仓库目录放到 `~/.workbuddy/skills/trip-planner/`，即可在 WorkBuddy 中通过"做行程规划"等触发词自动调用。

## 目录结构

```
trip-planner/
├── SKILL.md                          # Skill 入口与触发说明
├── README.md
├── config.example.json               # 配置示例（全占位符）
├── scripts/
│   └── generate_trip_workbook.py     # 工作簿生成器
└── references/
    ├── WORKBOOK_SPEC.md              # 12 表字段与公式规格
    ├── PLANNING_METHOD.md            # 规划流程与质量检查
    └── CONFIG.md                     # 配置字段说明
```

## 设计原则

- **模板与方法论分离**：Skill 只携带通用结构；具体行程数据由用户运行时提供。
- **公式联动**：所有统计通过 Excel 公式完成，避免手工汇总出错。
- **置信度分级**：价格标注高/中/低，并留来源，便于出行前复核。
- **脱敏优先**：示例与模板均为占位符，不含真实订单号、证件号、票号。

## License

MIT
