# 商品覆盖校验

运行环境为 Python 3.9 以上和 openpyxl。命令从技能根目录执行。

```sh
python3 scripts/coverage.py workbook.xlsx before.xlsx evidence.json
```

每一份 UTF-8 JSON 只放一个作者、一个绝对统计周期及一组筛选条件。以下为虚构的格式示例。

```json
{
  "scope": ["示例作者", "2025-01-01", "2025-01-07", "全部渠道", "未提供"],
  "pages": [
    {"page": 1, "count": 1, "first": "0001", "last": "0001", "rows": [["0001", 0, 0, 0, 0]]}
  ],
  "last_page_confirmed": true,
  "total": null,
  "stable_recheck": null,
  "list": [["0001", 0, 0, 0, 0]],
  "detail": [["0001", 0, 0, 0, 0]]
}
```

- scope 对应 AC–AG，按实际文字保存。日期可用 YYYY/MM/DD 或 YYYY-MM-DD。未提供交易来源时不要推断为全部。
- pages 按原始页序保留跨页重复。count、first、last 要从页面独立读取，不能由处理后的数组推算。末页无可继续内容才将 last_page_confirmed 设为 true。
- rows、list、detail 每项依次为文本商品 ID、成交金额、成交订单数、成交人数、成交件数。分别来自页面商品行、去重后的列表台账、同周期逐件详情。列表和详情都要留存来源、时间与核验记录备查。缺详情时省略该条并记录原因，不填零。
- total 仅在平台明确给出唯一商品总数时填写。stable_recheck 为同条件第二次独立核对所得的文本 ID 数组，跨页重复时必须提供。无法稳定复现时保留冲突，不强行通过。
- 校验只读，不会补写工作簿。退出码 2 表示发现错误或无法执行，1 表示有需解释的提示，0 表示未检出问题。脚本无法代替核实账号、页面来源、时间和真实总数。零商品需单独保留后台空列表证据，人工确认。
