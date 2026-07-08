# Public Equity Investing 项目上下文

本文档保存 `G:\stockAnalysis` 股票分析工具的项目级默认设置。

注意：这里不是密钥文件，不要保存 `GEMINI_API_KEY`、`GOOGLE_API_KEY` 或任何账户凭证。

## 输出默认设置

- 面向阅读的主要输出：HTML 报告。
- 报告结构：`report.html` 为汇总页，`stock_<代码>.html` 为每只股票的详细页。
- 结构化输出：同时生成 CSV 和 JSONL，方便后续做跨日期统计分析。
- 使用对象：个人投资者每日复盘和风险检查。
- 分析口径：采用 Public Equity Investing 的条件性风险框架。
- 表达约束：不输出无条件买入/卖出指令；必须展示证伪条件、缺失证据和风险触发点。

## 项目文件位置

- 主脚本：`G:\stockAnalysis\analyze_stock_xlsm.py`
- 本地 Excel 兜底数据源：`G:\stockAnalysis\stock.xlsm`
- 输出目录：`G:\stockAnalysis\analysis_output`
- 输入模板：`G:\stockAnalysis\input_template.json`、`G:\stockAnalysis\input_template.csv`
- 投资假设输入：`G:\stockAnalysis\thesis_input.json`
- 字段说明：`G:\stockAnalysis\REPORT_FIELD_GUIDE.md`
- 工作流说明：`G:\stockAnalysis\STOCK_ANALYSIS_WORKFLOW.md`

## 数据源优先级

1. 优先从网络获取最新行情快照和历史 K 线。
2. 网络失败时，回退到 `stock.xlsm` 中已有的历史行情。
3. 如果网络和本地 Excel 都没有历史行情，仍保留该输入股票，并在报告中标记为 `数据不足`，同时写入 `data_gaps.csv`。

## AI 分析提供方

- AI 提供方：Google AI Studio / Gemini API。
- 环境变量：`GEMINI_API_KEY` 或 `GOOGLE_API_KEY`。
- 默认模型：`gemini-2.0-flash`。
- 启用方式：运行脚本时增加 `--ai-analysis`。
- AI 输出要求：只提供条件性复盘，包括核心判断、缺失证据和证伪条件；不输出确定性买卖指令。

## 每日推荐规则

- 每次默认推荐 5 只股票。
- 优先从本次输入的持仓股和观察股以外选择候选。
- 如果输入外候选不足 5 只，则从本次输入股票中按 Public Equity Investing 分析结果补足。
- 推荐来源写入 `recommendation_pool` 字段：
  - `输入外候选`
  - `输入股票补足`
- 推荐理由必须来自可观察数据或明确的投资假设，并且必须可证伪。

## 首选数据与研究来源

- 行情、估值、行业分类：优先网络公开数据。
- 持仓和观察清单：来自命令行输入或输入模板。
- 投资假设、催化剂、风险触发条件：来自 `thesis_input.json`。
- 每次采集到的原始数据：保存到当日输出目录下的 `raw/<代码>/`。

## 自动化设置

- 自动化名称：`Weekday Public Equity Watchlist Brief`
- 自动化 ID：`weekday-public-equity-watchlist-brief`
- 执行时间：工作日早上 8:00，本地时间。
- 执行范围：只读检查，不交易、不改文件。
- 输出内容：即将发生的催化剂、陈旧数据、缺失输入和数据缺口。

## 推荐起始工作流

首选工作流：每日候选筛选 / 市场主题筛选。

原因：当前工具已经覆盖持仓、观察股、输入外候选、风险评分、每日 5 只推荐、AI 复盘和 HTML/结构化报告生成。
