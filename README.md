# 独立站广告投流分析 Skill

从广告、订单、用户、商品、费用和预算 Excel 中，生成可追溯指标、人工审核包和管理层 HTML 分析报告。

> 当前仓库使用完全合成的黄金测试数据。正式报告必须经过人工审核批准后才能生成。

<p align="center">
  <img src="docs/assets/readme-hero.png" width="100%" alt="广告投流分析报告桌面端预览">
</p>

<p align="center">
  <a href="https://lulu316-dot.github.io/ad-analytics-skill/">在线演示</a>
  ·
  <a href="SKILL.md">Skill 使用规范</a>
  ·
  <a href="sample_data.xlsx">合成示例数据</a>
</p>

## 核心能力

- 联合分析广告消耗、ROAS、CPA、CTR、转化效率和归因收入。
- 使用相同日历天数构建前后周期，避免直接比较不等长周期。
- 联合订单、用户、商品成本、费用和预算数据。
- 缺失商品成本不按零处理，并披露毛利计算覆盖率。
- 区分注册渠道与订单归因渠道，避免混用获客口径。
- 先生成审核包，只有明确批准后才输出正式 HTML。
- 生成 4–6 张自包含 SVG 图表，不依赖外部前端库。
- 提供 6 套报告主题，默认按六次一轮进行均衡随机。
- 支持桌面端与移动端单文件报告。

## 工作流程

```text
Excel 数据
   ↓
字段识别与数据质量检查
   ↓
SQLite 原始层与派生指标层
   ↓
review.md + prompt_bundle.md + approval.example.json
   ↓
人工批准、修改或删除结论
   ↓
自包含 report.html
```

人工审核门禁不能跳过。广告预算、暂停系列、广告组或素材等动作建议，必须由使用者明确批准。

## 快速开始

要求 Python 3.10 或更高版本。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

使用合成示例数据生成审核包：

```powershell
python main.py analyze `
  --input sample_data.xlsx `
  --output demo-output
```

检查以下文件：

- `demo-output/review.md`
- `demo-output/analysis.db`
- `demo-output/prompt_bundle.md`
- `demo-output/approval.example.json`

复制审批模板，并根据人工审核结果进行编辑：

```powershell
Copy-Item `
  demo-output\approval.example.json `
  demo-output\approval.json
```

批准后生成正式报告：

```powershell
python main.py render `
  --workdir demo-output `
  --approval demo-output\approval.json
```

生成结果位于：

```text
demo-output/report.html
```

## 示例数据

[`sample_data.xlsx`](sample_data.xlsx) 是可复现的合成黄金测试数据，包含以下工作表：

| 工作表 | 内容 |
|---|---|
| `ad_performance` | 广告平台、系列、广告组、素材和每日表现 |
| `users` | 注册日期、注册渠道和新老客标记 |
| `products` | 商品、品类、价格和成本 |
| `orders` | 订单、用户、商品和归因渠道 |
| `expenses` | 项目费用及审批状态 |
| `budgets` | 月度部门预算 |
| `说明` | 数据用途与关键口径 |

示例文件不包含邮箱、手机号、地址、身份证、密码、Token 或 API Key。

## 报告主题

报告顶部可以固定选择主题，也可以使用“随机均衡”：

1. 海盐蓝绿
2. 柔和紫金
3. 森林琥珀
4. 午夜靛蓝
5. 杏桃玫瑰
6. 雾灰鼠尾草

随机均衡模式使用六种主题组成一轮随机队列。每轮六次打开或刷新中，每种主题恰好出现一次。

<details>
<summary>查看固定主题和移动端预览</summary>

### 固定主题

<img src="docs/assets/fixed-theme-preview.png" width="100%" alt="固定主题桌面端预览">

### 移动端

<img src="docs/assets/mobile-preview.png" width="390" alt="随机主题移动端预览">

</details>

## 项目结构

```text
.
├─ agents/openai.yaml
├─ docs/
│  ├─ index.html
│  └─ assets/
├─ examples/approval.example.json
├─ tests/
├─ SKILL.md
├─ main.py
├─ schemas.py
├─ prompt_templates.py
├─ charts_harness.py
├─ report_template.html
├─ requirements.txt
└─ sample_data.xlsx
```

## 测试

```powershell
pip install -r requirements-dev.txt
python -m pytest tests -q
```

当前回归测试覆盖“缺失商品成本不得按零处理”的关键规则。正式发布前还应保留黄金数据端到端报告回归。

## 数据安全

- 不要提交真实广告账户导出、订单、用户或客户数据。
- 不要提交 `analysis.db`、`approval.json`、`review.json` 或运行目录。
- GitHub Pages 中只放置合成或完成脱敏的数据报告。
- `.gitignore` 默认忽略其他 Excel/CSV 文件，仅允许跟踪仓库内的 `sample_data.xlsx`。

## GitHub Pages

本仓库的静态演示入口是 [`docs/index.html`](docs/index.html)。

创建远程仓库后，在 GitHub 中进入：

```text
Settings → Pages → Deploy from a branch → main → /docs
```

发布地址通常为：

```text
https://lulu316-dot.github.io/ad-analytics-skill/
```

## License

本项目采用 [MIT License](LICENSE)。使用、修改或分发时请保留版权和许可证声明。
