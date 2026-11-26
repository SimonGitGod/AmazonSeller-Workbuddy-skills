# 费用科目归类规则

`classify(type, description)` 的判定优先级与映射表。新增费用类型时改这里，并同步修改 `scripts/daily_pnl.py` 中的函数。

## 判定原则

1. **先看 type，再看 description**。亚马逊的 `description` 有时是商品标题（清货行、部分退款行），单靠关键词判断会把商品标题里的 Storage 字样误判成仓储费。
2. **金额取 `total` 列**，不要取 `other transaction fees` 或 `fba fees`。同一笔费用在不同类型的交易里落在不同列，取 `total` 才能保证不漏。
3. **`abs(amt) < 0.005` 的记 0 行直接跳过**，不进入明细（亚马逊会生成大量 0 金额的入库配置费占位行）。

## 映射表

| type | 判定条件 | 归类为 | 说明 |
|---|---|---|---|
| `Order` | — | 销售额 / 成本 / 佣金 / FBA | 金额进 `net`（total），件数进 `qty`，成本按 SKU × 件数 |
| `Refund` | — | 退款件 / 退款额 | 件数取绝对值，金额已含在 `net` 里 |
| `Transfer` / `Debt` | — | **不纳入** | 银行转账与债务回收，属资金划转 |
| `Liquidations` | description 含 `Fee` | 清货手续费 | 负数，计入其他费用 |
| `Liquidations` | 其他 | 清货收入 | 正数，商品标题作 description |
| `Adjustment` | — | 库存赔偿/调整 | 含丢件、损坏、退货赔偿，通常正数 |
| `FBA Transaction fees` | `Storage Fee` 且不含 `Long` | 月度仓储费 | 月租，金额常在 1,000–5,000 |
| `FBA Transaction fees` | 含 `Long` 且含 `Storage` | 长期仓储费 | 金额通常几百 |
| `FBA Transaction fees` | 含 `Inbound` | 入库配置费 | 大量 0 金额行 |
| `FBA Transaction fees` | 含 `Returns Fee` | 退货处理费 | 按件收 |
| `FBA Transaction fees` | 含 `Grade and Resell` | 二手处理费 | 单笔 1.5–5 美元，笔数多 |
| `Amazon Fees`（含 Correction/Reversal） | 含 `Vine` | Vine注册费 | 每条链接 200 |
| `Amazon Fees` | 含 `Deal` | Deal促销费 | 入场费 + 绩效费两笔 |
| `Amazon Fees` | 含 `Coupon` | 优惠券费 | 入场费 + 绩效费 |
| `Service Fee` | 含 `Subscription` | 订阅费 | 专业卖家月租 |
| `Service Fee` | 含 `Cost of Advertising` | **广告费（单独列）** | 不进「其他费用」，进广告列 |
| 其他 | — | 其他 | 兜底，出现时需人工确认 |

## 特殊处理

**广告费不进「其他费用」**。它单独占一列，且在脚本里被提前 `continue`，所以 `其他费用` 合计不含广告。若看到广告出现在 M 列，说明 `Cost of Advertising` 的匹配串被改坏了。

**`FBA Inventory Fee`（2026-07 前的旧类型）**。老账期的仓储费走这个 type、金额落在 `other` 列。脚本当前按 `FBA Transaction fees` 归类，处理 2026-07 之前的账期时需补一个分支：

```python
if t == 'FBA Inventory Fee':
    return '月度仓储费' if 'storage' in d.lower() else '其他FBA费'
```

**月度仓储费的判定不能用 `'Storage' in d`**。清货行的 description 是商品标题，比如 `***title`，用宽泛匹配会出现「仓储费 +12.34」这种正数仓储费——实际是清货收入。必须限定为 `'Storage Fee' in d`。
