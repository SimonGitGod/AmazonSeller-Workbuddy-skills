# WorkBuddy Skills

自用的 WorkBuddy 技能合集。每个子目录是一个独立的 skill，可直接放入 `~/.workbuddy/skills/` 使用。

## 包含的技能

| 技能 | 用途 | 输出 |
|---|---|---|
| [amazon-daily-pnl](amazon-daily-pnl/) | 亚马逊店铺每日盈亏明细：把交易报告按天拆成销售额、成本、广告、费用与净利 | 单表 Excel（末列为费用逐笔明细）+ 可视化 HTML |
| [amazon-asin-keyword-research](amazon-asin-keyword-research/) | 亚马逊新品找词：词根表 → 对标池 → 三源采词 → 四道闸门打分 → 组 3 个广告组并出首轮 bid。类目无关，换品类只加一个 JSON 类目档 | Excel 工作簿（方案速览 + 5 张明细表）+ 投放方案 md |

## 安装

```bash
git clone https://github.com/SimonGitGod/AmazonSeller-Workbuddy-skills.git
cd AmazonSeller-Workbuddy-skills
```

把需要的技能目录复制到 WorkBuddy 的技能目录：

```bash
# macOS / Linux
cp -r amazon-daily-pnl ~/.workbuddy/skills/

# Windows (Git Bash)
cp -r amazon-daily-pnl "$HOME/.workbuddy/skills/"
```

重启会话后生效。也可以在会话里直接说「生成每日盈亏」等触发词，由 WorkBuddy 自动识别。

## 依赖

- Python 3.9+
- `openpyxl`（读写 xlsx）：`pip install openpyxl`

各技能的具体依赖见其 `SKILL.md`。`amazon-asin-keyword-research` 计算部分只用标准库，
`openpyxl` 仅用于生成 Excel（缺失时自动降级为 CSV + Markdown）。

## 目录约定

```
<skill-name>/
├── SKILL.md          # 必需：YAML frontmatter（name / description）+ 说明正文
├── scripts/          # 可选：可执行脚本
├── references/       # 可选：按需加载的参考文档
├── profiles/         # 可选：类目档（把类目相关词表与代码分离，换品类只加一个 json）
└── assets/           # 可选：输出用的模板、字体等
```

`SKILL.md` 的 frontmatter 必须包含 `name`（与目录同名，小写连字符）和 `description`（写清做什么、什么时候用），这样技能才能被正确触发。

## 说明

这些技能按个人业务场景编写，参数与字段名以亚马逊后台「日期范围交易报告」、领星 ERP 导出格式为基准。适配其他数据源需修改 `scripts/` 下的对应逻辑。

## License

MIT
