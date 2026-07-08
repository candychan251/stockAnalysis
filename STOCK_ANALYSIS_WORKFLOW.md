# 股票分析工作流说明

本文档说明 `G:\stockAnalysis` 项目的完整运行流程。

## 1. 每日输入

你每天只需要输入两类股票：

1. 当前持仓股：代码、持仓成本、持仓份额；
2. 重点关注但未持仓的股票：代码。

示例：

```powershell
python analyze_stock_xlsm.py --holdings "600522:57.542:3500,002066:21.804:7500" --watchlist "688549,159866"
```

如果希望启用 Google AI Studio / Gemini AI 复盘：

```powershell
$env:GEMINI_API_KEY="你的Google AI Studio Key"

python analyze_stock_xlsm.py --holdings "..." --watchlist "..." --ai-analysis
```

## 2. 数据采集

系统按以下顺序获取数据：

1. 优先联网获取最新行情快照和历史 K 线；
2. 网络失败时，使用 `stock.xlsm` 中的历史行情；
3. 如果两边都没有历史行情，该股票仍进入报告，但标记为 `数据不足`。

这样可以避免输入股票在报告中消失。

## 3. 数据保存

每次运行都会生成独立目录：

```text
analysis_output/
  2026-07-05/
    185123/
```

历史报告不会被覆盖。

每只股票的原始数据保存在：

```text
raw/<股票代码>/
```

## 4. 分析计算

系统会为每只股票计算：

- 当前价格；
- 成本和份额；
- 持仓市值；
- 组合权重；
- 浮动盈亏；
- 1/5/10/20 日涨跌幅；
- RSI；
- 均线；
- BOLL；
- 20 日波动；
- 支撑位；
- 风控位；
- 压力位；
- 技术风险分；
- 持仓风险分；
- 估值风险分；
- 流动性风险分；
- 综合风险等级。

## 5. Public Equity Investing 分析

系统会把普通技术指标进一步转换成投资者可用的复盘口径：

- 当前主要约束是什么；
- 保留了什么风险暴露；
- 哪些风险是不想承担的；
- 投资假设是否完整；
- 是否有估值锚；
- 是否有催化剂；
- 什么条件会证伪当前判断；
- 当前是否具备执行条件。

## 6. AI 复盘

如果启用 `--ai-analysis`，系统会调用 Google AI Studio / Gemini，为每只股票生成 AI 复盘结论。

AI 复盘只做三件事：

1. 总结核心判断；
2. 指出需要补充的证据；
3. 给出下一次复盘时的证伪条件。

AI 不给确定性买卖指令。

为了降低 Google AI Studio / Gemini 的 `429 Too Many Requests` 概率，AI 复盘采用以下策略：

- 跳过 `数据不足` 股票；
- 默认每 5 只可分析股票合并成一次 Gemini 请求；
- 遇到 429、500、503 等临时错误时自动等待并重试；
- 如果批量请求失败，会降级为逐只股票重试；
- AI 调用过程和跳过数量会写入 `ai_analysis.json`。

可调参数：

```powershell
--ai-batch-size 5
--ai-retries 3
--ai-retry-wait 12
```

## 7. 每日推荐 5 只股票

系统每天生成 5 只推荐候选。

推荐逻辑：

1. 优先从本次输入股票以外的候选中选择；
2. 如果输入外候选不足 5 只，则从本次输入股票中补足；
3. 每只推荐都必须有推荐理由和证伪条件；
4. 推荐来源写入 `recommendation_pool`：
   - `输入外候选`
   - `输入股票补足`

推荐是“优先研究/复盘候选”，不是买入指令。

## 8. 报告阅读方式

### 汇总页：`report.html`

汇总页用于快速看全局：

- 哪些持仓风险最高；
- 哪些关注股值得继续看；
- 哪些股票数据不足；
- 每日推荐 5 只是哪些；
- 每只股票的支撑、风控、压力位；
- 可执行性总结；
- 短期策略摘要。

### 详细页：`stock_<代码>.html`

点击汇总页里的股票名称进入详细页。

详细页用于单股复盘：

- 公司/标的情况；
- 当前状态；
- 估值和市值；
- 持仓盈亏；
- 趋势图；
- 关键点位；
- PEI 字段；
- AI 复盘结论；
- 推荐理由；
- 证伪条件。

## 9. 结构化文件

常用文件：

- `stock_risk_strategy.csv`：所有输入股票的结构化分析结果；
- `daily_recommendations.csv`：每日推荐 5 只股票；
- `data_gaps.csv`：数据不足股票；
- `history_prices.csv`：历史行情；
- `network_market_snapshot.csv`：网络行情快照；
- `report_summary.json`：本次执行摘要。

这些文件用于后续跨日期统计分析。

## 10. 自动化

已创建工作日早上 8 点的只读检查：

```text
weekday-public-equity-watchlist-brief
```

它会检查：

- 即将发生的催化剂；
- 数据是否陈旧；
- 是否有缺失输入；
- 是否存在数据缺口。

它不会交易，不会修改文件，也不会生成买卖指令。

## 11. 投资者应该怎么使用

建议使用顺序：

1. 先看汇总页，找出高风险持仓和每日推荐候选；
2. 再点进详细页，看趋势图、关键点位和证伪条件；
3. 对持仓股，重点看风控位和仓位风险；
4. 对观察股，重点看是否突破压力位或回踩支撑不破；
5. 对推荐股，重点看推荐理由是否成立、证伪条件是否触发；
6. 对数据不足股票，先补数据，不做交易判断。

整个工具的定位是“投资复盘和风险管理”，不是自动交易系统。

## 12. 当前自动化状态更新

工作日早上 8 点的独立定时任务已经暂停，核心检查逻辑已经合入 `analyze_stock_xlsm.py` 的正式分析流程。

现在每次执行分析时，系统会在正式个股打分和报告生成前，先生成一份“数据准备度简报”，用于检查：

- 持仓输入是否缺少成本或份额；
- 网络快照和历史行情是否获取成功；
- 行情数据是否过期；
- Public Equity Investing 证据链是否完整，包括投资假设、逻辑失效条件、估值锚和催化剂；
- 未来 30 天是否存在需要复盘的催化剂。

输出文件：

- `readiness_brief.csv`：方便跨日期统计和筛选；
- `readiness_brief.json`：方便后续程序化分析；
- `report.html` 汇总页顶部：方便投资者先判断本次报告是否可以直接使用。

准备度简报不会交易，也不会生成买卖指令。它的作用是告诉你：本次报告哪些地方可以参考，哪些地方必须先补数据或补证据。

## 13. AI 复盘限流处理

Gemini / Google AI Studio 返回 `HTTP Error 429: Too Many Requests` 时，通常表示当前 API Key 触发了每分钟请求数、每分钟 Token 数或免费额度限制。

脚本现在已经加入更稳的限流处理：

- 使用指数退避重试，而不是报错后立刻重试；
- 自动读取服务端 `Retry-After` 等待提示；
- 每次 Gemini 请求之间增加固定间隔；
- 对重试等待时间加入随机抖动，避免请求集中在同一秒再次触发限流；
- 如果批量请求已经因为 429 失败，不再立刻拆成逐只股票继续请求，避免把 1 次限流扩大成多次限流；
- 限流后的状态会写入 `ai_analysis.json`，方便定位。

可调参数：

```powershell
--ai-retries 5
--ai-retry-wait 8
--ai-max-retry-wait 120
--ai-request-interval 8
```

如果仍然频繁 429，优先调大：

```powershell
--ai-request-interval 20 --ai-max-retry-wait 300
```

如果是日额度或账户额度耗尽，退避重试不能解决，需要在 Google AI Studio / Google Cloud 中检查额度、计费和模型限制。

## 14. 数据准备度缺口的自动修复

执行前数据准备度简报中的缺口分为三类：

- `行情数据`：没有拿到可用于趋势图、支撑位、止损位和压力位的历史行情；
- `网络快照`：没有拿到公司名称、行业、最新价、估值、市值等网络快照；
- `PEI证据链`：缺少投资假设、估值锚、催化剂或逻辑失效条件。

脚本现在已经做了自动修复：

- 如果使用 `--no-network`，简报会显示“主动跳过网络”，不再误判为网络失败；
- 如果历史行情失败，已经拿到的网络快照仍会保存，不会被丢弃；
- 网络采集会优先处理你输入的持仓股和观察股，再处理推荐候选池；
- 网络请求增加节流、超时、重试和熔断机制，避免接口不稳定时长时间卡住；
- 缺少 PEI 证据链时，会生成 `auto_thesis_drafts.json`，作为自动草稿写入本次分析。

常用网络采集参数：

```powershell
--data-request-interval 1.5
--data-timeout 6
--data-retries 2
--max-consecutive-data-failures 6
```

如果网络源频繁断开，可以先降低等待成本：

```powershell
--data-timeout 4 --data-retries 1 --max-consecutive-data-failures 3
```

自动 PEI 草稿只属于 `assumption_inferred`，不是已经验证的事实。正式交易前仍需要人工确认投资假设、估值锚、催化剂和逻辑失效条件。

## 15. thesis_input.json 更新规则

`thesis_input.json` 是 PEI 证据链的持久化输入文件。

每次执行 `analyze_stock_xlsm.py` 时，脚本会在正式数据采集和分析前先检查本次输入的持仓股和观察股：

- 如果股票已经存在完整 PEI 字段，脚本不会覆盖人工内容；
- 如果股票不存在，脚本会写入一份自动 PEI 草稿；
- 如果股票存在但缺少投资假设、逻辑失效条件、估值锚或催化剂，脚本只补缺失字段；
- 自动生成内容会带有 `auto_generated`、`auto_missing_fields_filled`、`auto_updated_at` 和 `source_label: assumption_inferred`；
- 推荐候选池的临时 PEI 草稿只写入本次输出目录的 `auto_thesis_drafts.json`，默认不会永久写入 `thesis_input.json`。

如果不希望自动更新 PEI 草稿，可以运行时增加：

```powershell
--no-auto-thesis
```

## 16. 第二数据源与本地数据仓库设计

脚本已经支持多数据源顺序尝试：

```powershell
--data-providers "eastmoney,akshare,baostock"
```

当前策略：

- `eastmoney`：用于实时快照和历史 K 线；
- `akshare`：作为第二数据源，尝试补实时快照和历史 K 线；
- `tushare`：作为可选增强数据源，补股票基础信息、估值和日线；需要配置 `TUSHARE_TOKEN`；
- `baostock`：作为历史 K 线补充源，不提供实时快照；
- `network_cache`：当本次网络失败时，使用历史成功网络快照，并明确标注为“上次成功网络缓存”；
- `stock.xlsm`：最后的本地历史行情回退。

如果本机没有安装 AkShare / Baostock，需要先执行：

```powershell
python -m pip install akshare baostock pandas
```

如果使用 TuShare，还需要安装并配置 Token：

```powershell
python -m pip install tushare
$env:TUSHARE_TOKEN="你的TuShare Token"
```

安装后不需要改脚本，重新执行分析即可。默认数据源顺序为：

```powershell
--data-providers "eastmoney,akshare,tushare,baostock"
```

### 技术指标与 PEI 证据分

脚本现在除 MA、BOLL、RSI 外，还会计算：

- `ATR14`：衡量波动，用于校正止损缓冲；
- `MACD`：观察趋势动能是否改善或转弱；
- `OBV`：观察量能是否支持价格强度；
- `volume_ma20`：20 日量能均值；
- `ma20_distance`：当前价格相对 MA20 的偏离。

每只股票还会生成 `PEI证据分` 和 `证据等级`。它不是涨跌预测，而是判断本次结论背后的证据是否完整，主要检查：网络快照、行业、估值、投资假设、逻辑失效条件、估值锚和催化剂。

### 本地轻量数据仓库

脚本已经内置轻量数据仓。默认存储位置为：

```text
F:\dataStorage\stock_analysis.db
```

每次执行分析时，只要不加 `--no-warehouse`，脚本会自动把本次采集和分析结果追加/更新到这个 SQLite 数据库。你也可以临时改存储位置：

```powershell
python analyze_stock_xlsm.py --holdings "..." --watchlist "..." --warehouse-dir "D:\myStockWarehouse"
```

当前已落库的核心表：

- `market_snapshot`：每次执行的行情快照，包括最新价、昨收、涨跌幅、行业、市值、PE、PB、换手率、来源、采集时间、错误信息；
- `kline_daily`：日 K 线和技术指标，包括开高低收、成交量、成交额、MA、BOLL、EMA、RSI、来源；
- `source_ledger`：数据来源台账，记录每只股票的行情快照和 K 线来自网络、缓存、`stock.xlsm` 还是失败，并给出质量等级；
- `analysis_result`：每次报告的分析结果，包括状态、风险等级、支撑位、止损位、压力位、策略、AI 复盘、推荐排名、推荐分数、PEI 证据分和最新技术指标快照；
- `recommendation_signal`：每日推荐信号，用于后续回测“当时推荐的股票后来是否兑现”。

轻量版暂不把财务报表做成单独 `fundamentals` 表。当前 PE、PB、ROE、行业、市值等字段先沉淀在 `market_snapshot` 中；后续如果接入稳定财报源，再扩展为单独的基本面表。

推荐读取顺序：

1. 当天网络采集成功数据；
2. 当天第二数据源成功数据；
3. 最近一次成功网络缓存；
4. `stock.xlsm` 本地数据；
5. 标记为缺失，不生成关键技术点位。

报告标注规则：

- 当天网络采集：影响低；
- 最近一次成功缓存：影响中，需要看缓存日期；
- `stock.xlsm` 本地历史：影响中，适合复盘，不适合直接当作最新行情；
- 无历史行情：影响高，不能生成支撑、止损、压力和短期策略。

这个设计的关键是：不追求“永远有数据”，而是保证每个字段都知道来源、日期和可信度。

数据仓的使用方式：

- 看某只股票历史分析变化：查询 `analysis_result`；
- 看某只股票历史 K 线和技术指标：查询 `kline_daily`；
- 判断某天报告是否用了最新网络数据：查询 `source_ledger`；
- 回测每日推荐是否有效：查询 `recommendation_signal`，或读取每日报告目录下的 `recommendation_backtest_seed.csv`。

## 17. 开机数据仓采集器

项目新增了一个独立采集脚本：

```text
warehouse_data_collector.py
```

它和正式分析脚本分工不同：

- `warehouse_data_collector.py`：开机后自动补数据，只维护数据仓和 PEI 证据链，不生成完整投资报告；
- `analyze_stock_xlsm.py`：你主动输入持仓、观察股后生成正式 HTML 分析报告。

采集范围默认来自当前数据仓 `F:\dataStorage\stock_analysis.db` 中已经出现过的所有股票代码，来源包括：

- `market_snapshot`
- `kline_daily`
- `analysis_result`
- `recommendation_signal`

采集器每次运行会做这些事：

1. 从数据仓读取已有股票代码；
2. 读取 `stock.xlsm` 作为本地历史回退；
3. 更新 `thesis_input.json` 中缺失或自动生成的 PEI 证据链字段；
4. 按 `eastmoney,akshare,tushare,baostock` 顺序采集行情快照和 K 线；
5. 将原始数据保存到 `collector_output/YYYY-MM-DD/HHMMSS/raw/<code>/`；
6. 将结构化行情、K 线、数据来源审计、分析快照写入 `F:\dataStorage\stock_analysis.db`；
7. 如果成功率未达到阈值，则等待一段时间后继续重试；达到阈值后自动退出。

手动执行示例：

```powershell
python warehouse_data_collector.py --warehouse-dir "F:\dataStorage"
```

如果希望失败后一直循环采集，保持默认即可。默认参数为：

```powershell
--min-success-ratio 1.0 --retry-interval 300 --max-attempts 0
```

含义是：要求 100% 股票采集达标；失败后等待 300 秒；`max-attempts=0` 表示不限制重试次数。

如果希望只执行一次：

```powershell
python warehouse_data_collector.py --warehouse-dir "F:\dataStorage" --once
```

### 设置开机启动

项目提供两个 PowerShell 脚本：

```text
run_warehouse_collector.ps1
install_startup_collector.ps1
```

安装开机启动项：

```powershell
powershell -ExecutionPolicy Bypass -File .\install_startup_collector.ps1
```

安装后，Windows 开机会自动后台执行：

```text
run_warehouse_collector.ps1
```

采集日志保存在：

```text
collector_output/collector_startup.log
```

每次采集还会在当日执行目录生成详细进度日志：

```text
collector_output/YYYY-MM-DD/HHMMSS/collector_progress.log
```

里面会记录：本次采集股票数量、数据源顺序、每只股票的行情快照请求、K 线请求、是否使用本地回退、写入数据仓状态、成功率和是否继续重试。

如果你不想开机启动，可以删除 Windows 启动目录中的：

```text
StockWarehouseCollector.lnk
```

正式分析脚本也会生成日志：

```text
analysis_output/YYYY-MM-DD/HHMMSS/analysis_progress.log
analysis_output/analysis_startup.log
```

`analysis_progress.log` 记录每次正式分析的阶段进度，包括输入数量、数据采集、PEI 证据链更新、个股分析、AI 复盘、报告生成和数据仓写入。`analysis_startup.log` 记录分析启动阶段是否成功读取工作簿和输入。
