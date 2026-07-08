# 股票分析报告说明文档

本文档是固定说明文件，不会在每次执行分析时自动生成或覆盖。它用于解释 `analyze_stock_xlsm.py` 的输入方式、输出目录，以及 `report.html` / `stock_risk_strategy.csv` 中每只股票字段的含义。

## 1. 执行方式

### 方式一：命令行直接输入

```powershell
python analyze_stock_xlsm.py --holdings "600522:57.542:3500,002066:21.804:7500" --watchlist "688549,159866"
```

- `--holdings`：当前持仓，格式为 `股票代码:持仓成本:持仓份额`，多个股票用英文逗号分隔。
- `--watchlist`：重点关注但未持仓的股票代码，多个股票用英文逗号分隔。

### 方式二：使用输入文件

```powershell
python analyze_stock_xlsm.py --input input_template.json
```

也可以使用：

```powershell
python analyze_stock_xlsm.py --input input_template.csv
```

### 常用可选参数

| 参数 | 含义 |
| --- | --- |
| `--output-dir` | 输出目录，默认是 `analysis_output`。 |
| `--workbook` | 本地 Excel 兜底数据源，默认是 `stock.xlsm`。 |
| `--thesis` | Public Equity Investing 投资逻辑输入文件，默认是 `thesis_input.json`。 |
| `--history-days` | 网络采集历史 K 线天数，默认 260。 |
| `--no-network` | 不联网，直接使用 `stock.xlsm` 中已有历史数据。 |

## 2. 输出目录结构

每次执行会生成独立目录，不覆盖历史报告：

```text
analysis_output/
  2026-07-05/
    123213/
      report.html
      stock_risk_strategy.csv
      stock_risk_strategy.jsonl
      history_prices.csv
      network_market_snapshot.csv
      input_positions.json
      report_summary.json
      raw/
        600522/
          input_position.json
          market_snapshot_raw.json
          kline_raw.json
          history_prices.csv
```

## 3. 输出文件说明

| 文件 | 用途 |
| --- | --- |
| `report.html` | 面向阅读的 HTML 图表报告。 |
| `stock_risk_strategy.csv` | 每只股票一行的结构化分析结果，适合后续汇总分析。 |
| `stock_risk_strategy.jsonl` | 与 CSV 类似，每行一个 JSON，适合程序读取。 |
| `history_prices.csv` | 本次分析涉及股票的清洗后历史行情和技术指标。 |
| `network_market_snapshot.csv` | 网络采集的行情、行业、估值快照。 |
| `input_positions.json` | 本次执行输入的持仓和关注列表。 |
| `input_thesis.json` | 本次执行读取的投资假设、估值锚、催化剂和行动规则。 |
| `report_summary.json` | 本次执行摘要，包括风险分布、错误信息和文件清单。 |
| `raw/<代码>/` | 每只股票的原始采集数据和清洗后历史数据。 |

`report.html` 中先展示总体风险表，随后按每只股票展开详情区。每个详情区包含一张较大的趋势图，图中会标示当前价、持仓成本、支撑位、止损参考位和压力位，帮助理解价格与关键点位之间的关系。

## 4. 股票字段解释

以下字段主要出现在 `report.html` 和 `stock_risk_strategy.csv` 中。

### 基础字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `run_id` | 执行批次 | 本次报告的时间批次，通常是执行时间，如 `123213`。 |
| `run_time` | 执行时间 | 脚本实际运行时间。 |
| `latest_trade_date` | 最近交易日 | 本次分析使用的最新行情日期。 |
| `code` | 股票代码 | 6 位股票或 ETF 代码。 |
| `name` | 名称 | 股票或 ETF 名称。若网络失败，会尝试从 `stock.xlsm` 或历史报告中补全。 |
| `status` | 状态 | `持仓` 或 `关注`。持仓股会计算成本、浮盈亏和仓位风险；关注股只给观察策略。 |
| `date` | 数据日期 | 该股票最新一条历史行情对应日期。 |
| `industry` | 行业 | 网络采集得到的行业分类；ETF 可能为空。 |

### 持仓字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `cost` | 持仓成本 | 用户输入的成本价。仅持仓股有效。 |
| `shares` | 持仓份额 | 用户输入的持仓数量或基金份额。仅持仓股有效。 |
| `market_value` | 持仓市值 | `当前价格 × 持仓份额`。 |
| `weight` | 组合权重 | 单只股票市值占本次输入持仓总市值的比例。 |
| `pnl` | 浮动盈亏金额 | `(当前价格 - 持仓成本) × 持仓份额`。 |
| `pnl_pct` | 浮动盈亏比例 | `当前价格 / 持仓成本 - 1`。 |

### 行情与估值字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `close` | 当前价/收盘价 | 网络可用时优先使用实时快照价格；网络不可用时使用历史数据最后收盘价。 |
| `market_cap` | 总市值 | 网络快照中的总市值。 |
| `float_market_cap` | 流通市值 | 网络快照中的流通市值。 |
| `pe_dynamic` | 动态市盈率 | 网络快照中的动态 PE。负值通常表示亏损或异常利润口径。 |
| `pb` | 市净率 | 网络快照中的 PB。 |
| `roe` | ROE | 网络快照中的净资产收益率字段，若数据源未返回则为空。 |
| `turnover_rate` | 换手率 | 网络快照中的换手率，用于判断流动性。 |

### 涨跌幅与动量字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `r1` | 1 日涨跌幅 | 最近 1 个交易日价格变化。 |
| `r5` | 5 日涨跌幅 | 最近 5 个交易日价格变化。 |
| `r10` | 10 日涨跌幅 | 最近 10 个交易日价格变化。 |
| `r20` | 20 日涨跌幅 | 最近 20 个交易日价格变化。 |
| `rsi` | RSI | 相对强弱指标。过高可能代表短期过热，过低可能代表超卖。 |
| `vol_ratio` | 量比 | 最新成交量相对前 20 日均量的倍数。 |
| `vol20` | 20 日波动 | 最近约 20 日收益率标准差，用于衡量短期波动。 |
| `drawdown20` | 20 日回撤 | 当前价格相对近 20 日高点的回撤比例。 |

### 均线与关键价位字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `ma5` | 5 日均线 | 最近 5 日收盘价均值。 |
| `ma10` | 10 日均线 | 最近 10 日收盘价均值。 |
| `ma20` | 20 日均线 | 最近 20 日收盘价均值。 |
| `boll_pos` | BOLL 通道位置 | 当前价格在 BOLL 上下轨之间的位置。接近 1 表示靠近上轨，接近 0 表示靠近下轨。 |
| `support` | 支撑观察位 | 当前价格下方较近的均线/BOLL/低点参考位。 |
| `stop` | 风险止损线 | 在支撑观察位下方按近期波动留出缓冲后的风险参考位。不是强制交易指令。 |
| `pressure` | 上方压力位 | 当前价格上方较近的均线/BOLL/高点参考位。 |

点位测算口径：

- `support`：在 MA5、MA10、MA20、BOLL 下轨/BOLL 中轨、近 20 日低点中，选择不高于当前价且距离当前价最近的下方位置。
- `pressure`：在 MA5、MA10、MA20、BOLL 上轨、近 20 日高点中，选择不低于当前价且距离当前价最近的上方位置。
- `stop`：不再直接取很远的 BOLL 下轨，而是在 `support` 下方按近期波动留缓冲。缓冲比例约为 `20 日波动 × 1.5`，并限制在 1.5% 到 6% 之间。

### 风险评分字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `technical_score` | 技术面风险分 | 来自均线、BOLL、RSI、涨跌幅、量比、波动率等技术指标。 |
| `position_score` | 持仓风险分 | 来自组合权重、浮盈亏等持仓因素。关注股通常为 0。 |
| `valuation_score` | 估值风险分 | 来自 PE、PB 等估值指标。PE 过高、亏损口径或 PB 过高会加分。 |
| `liquidity_score` | 流动性风险分 | 来自换手率等流动性指标。换手率偏低会加分。 |
| `risk_points` | 综合风险分 | 上述分项风险分合计。 |
| `risk` | 风险等级 | 根据综合风险分映射为 `高`、`中高`、`中`、`低`。 |
| `binding_constraint` | 主要约束 | 当前最影响投资决策的约束，例如趋势/技术面、仓位/损益风险、估值/盈利质量、流动性。 |
| `retained_exposure` | 保留暴露 | 当前策略中仍保留的风险/收益暴露。持仓股通常是保留上涨弹性或既有仓位暴露；关注股通常只是保留观察权。 |
| `unwanted_risk` | 不想承担的风险 | 当前应优先控制或监控的风险来源，通常与主要约束一致。 |
| `action_readiness` | 可执行性 | 标记当前结论是观察、条件性风控提示，还是仍需更多证据确认。 |
| `missing_evidence` | 缺失证据 | 影响结论可靠性的缺口，例如估值缺失、行业分类缺失、基本面趋势/业绩预期/催化剂缺失。 |
| `thesis` | 投资假设 | 为什么持有或关注这只股票。来自 `thesis_input.json`。 |
| `intended_exposure` | 目标暴露 | 希望保留的行业、主题、业务或事件暴露。 |
| `thesis_break_trigger` | 投资逻辑失效条件 | 哪些事实发生后，原投资逻辑需要被视为失效。 |
| `re_underwrite_trigger` | 重新研究触发条件 | 哪些价格、基本面或事件变化要求重新评估。 |
| `valuation_anchor` | 估值锚 | 目标 PE/PB 或熊/基准/牛情景估值锚。 |
| `catalysts` | 催化剂 | 未来可能影响判断的财报、政策、订单、行业事件等。 |
| `add_rule` | 加仓条件 | 需要满足哪些条件才考虑提高仓位。 |
| `trim_rule` | 减仓条件 | 哪些条件出现时优先降低风险。 |
| `exit_rule` | 退出条件 | 哪些条件出现时考虑退出或彻底重估。 |
| `action_rule` | 行动规则汇总 | 加仓、减仓、退出规则的合并展示。 |

当前风险等级规则：

| 综合风险分 | 风险等级 |
| --- | --- |
| `>= 6` | 高 |
| `4-5` | 中高 |
| `2-3` | 中 |
| `0-1` | 低 |

### 解释与策略字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `reasons` | 核心风险 | 触发风险分的主要原因，例如跌破均线、5 日跌幅较大、持仓亏损超过 10%、PE 偏高等。 |
| `strategy` | 短期策略 | 条件性策略提示。持仓股偏向减仓/止损/止盈预案；关注股偏向等待触发条件。 |

### 场景损失字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `stop_loss_amount` | 到风险位损失金额 | 若价格跌到 `stop`，按当前持仓份额估算的损失金额。 |
| `stop_loss_pct_of_portfolio` | 到风险位组合损失 | `stop_loss_amount` 占本次输入持仓总市值的比例。 |
| `stress_move_pct` | 压力场景跌幅 | 根据近期波动估算的短期压力跌幅，设置了上下限，避免过度极端或过度乐观。 |
| `stress_loss_amount` | 压力场景损失金额 | 压力场景下该持仓的估算损失金额。 |
| `stress_loss_pct_of_portfolio` | 压力场景组合损失 | 压力场景损失占本次输入持仓总市值的比例。 |

## 5. 原始数据字段说明

### `network_market_snapshot.csv`

| 字段 | 含义 |
| --- | --- |
| `source` | 网络数据源，目前为东方财富公开接口。 |
| `latest_price` | 最新价。 |
| `prev_close` | 前收盘价。 |
| `change_pct` | 最新涨跌幅。 |
| `amplitude` | 当日振幅。 |
| `fetch_ok` | 网络采集是否成功。 |
| `error` | 采集失败原因。 |
| `source_url` | 数据请求地址，便于追溯。 |

### `history_prices.csv`

| 字段 | 含义 |
| --- | --- |
| `open` | 开盘价。 |
| `high` | 最高价。 |
| `low` | 最低价。 |
| `close` | 收盘价。 |
| `volume` | 成交量。 |
| `amount` | 成交额。 |
| `amplitude` | 振幅。 |
| `boll_upper` | BOLL 上轨。 |
| `boll_mid` | BOLL 中轨。 |
| `boll_lower` | BOLL 下轨。 |
| `ema5` / `ema10` / `ema20` | 指数移动均线。 |

## 6. 使用注意

- 报告是条件性风险提示，不构成投资建议。
- 网络数据可能因接口超时、字段缺失或 ETF 特殊口径而为空。
- 如果网络失败，脚本会尽量回退到 `stock.xlsm` 历史数据，并在 `report_summary.json` 的 `errors` 中记录。
- `stop`、`support`、`pressure` 都是分析参考位，不是强制交易指令。
- 关注股不会计算持仓盈亏和仓位风险。
## 7. 新增：可执行性解释与每日推荐候选

### `readiness_guidance`

`readiness_guidance` 是 `action_readiness` 的投资者视角解释。它不会把报告结论改成买卖指令，而是说明你应该如何使用这条提示：

- 如果是“观察名单，不具备买入结论”：代表这只股票只是重点跟踪对象。先看是否站上压力位、证据是否补齐；跌破支撑或风控参考位时继续等待。
- 如果是“条件性风控提示，非执行就绪”：代表当前只识别出风险条件，还不能直接执行买入、卖出、加仓或减仓。持仓股应先核对投资假设、估值锚、催化剂和仓位纪律；关注股应先补齐行业、估值、基本面或催化剂证据。
- 如果是“可复盘观察，仍需盘中价量确认”：代表可以进入复盘清单，但仍要结合当日价格、成交量和个人仓位约束确认，不应机械执行。

### 每日推荐候选

报告末尾新增“每日推荐候选”，最多展示 5 只股票。推荐来源为 Public Equity Investing 框架下的综合分析结果，主要参考风险等级、趋势状态、PEI 证据完整度、估值锚、催化剂、行动规则和证伪条件。

这部分是“优先研究/复盘候选”，不是买入指令。每只候选都会给出 `falsification_test`，也就是下一次复盘时可以检查的证伪条件。

### 新增结构化文件

| 文件 | 用途 |
| --- | --- |
| `daily_recommendations.csv` | 当日最多 5 只推荐候选，适合后续跨日期汇总分析。 |
| `daily_recommendations.jsonl` | 与 CSV 内容一致，每行一只股票，适合程序读取。 |

### 新增结构化字段

| 字段 | 中文含义 | 解释 |
| --- | --- | --- |
| `readiness_guidance` | 可执行性解释 | 用自然语言解释 `action_readiness` 对投资者意味着什么、下一步该检查什么。 |
| `recommendation_rank` | 推荐排序 | 当日推荐候选的排名，最多 1-5；非候选为空。 |
| `recommendation_score` | 推荐分 | 基于风险、趋势、PEI 证据完整度等计算的候选排序分。分数只用于同一批股票内部比较。 |
| `recommendation_reason` | 推荐理由 | 说明为什么进入当日候选，理由必须来自可观察指标或 PEI 输入。 |
| `falsification_test` | 证伪条件 | 说明什么事实发生后，这条推荐候选应被降级、重新研究或剔除。 |

## 8. 新增：汇总页与详细页

从新版报告开始，`report.html` 是汇总页，不再把所有个股详情堆在同一个页面。汇总页分为两块：

- `输入股票汇总`：展示本次输入的持仓股和观察股。
- `每日推荐候选`：只展示本次输入股票以外的候选，默认最多 5 只，候选池来自 `stock.xlsm` 中已有历史数据的其他股票。

汇总页中的股票名称都是链接。点击股票名称后，会进入对应的 `stock_<代码>.html` 详细页，例如 `stock_600522.html`。详细页包含趋势图、支撑/止损/压力位、投资假设、估值锚、催化剂、行动规则、可执行性解释、推荐理由和证伪条件。

## 9. 新增：汇总页与详细页的信息分工

汇总页现在重点用于快速扫描和比较，展示输入股票与推荐股票的核心数据和分析结论，包括现价、持仓/权重、浮盈亏、5 日表现、关键点位、风险等级、风险分项、可执行性总结、主要约束和策略摘要。汇总页中的 `可执行性总结` 只保留短结论，例如“需补证据后再执行”“观察，不直接交易”“可复盘，待价量确认”。

详细页用于承接完整说明。每个 `stock_<代码>.html` 会展示公司/标的情况、当前状态、估值和市值字段、持仓状态、趋势图、关键点位、技术指标、Public Equity Investing 分析字段、可执行性完整解释、推荐理由和证伪条件。

## 10. 新增：缺失输入股票与 AI 复盘

如果某只输入股票没有进入报告，通常是因为本次无法获得历史行情。脚本现在会在输出目录生成 `missing_inputs.csv`，并在汇总页增加“未纳入报告的输入股票”，列出代码、输入状态和原因。

详细页新增 `AI 复盘结论`。默认不启用外部 AI 调用；如需启用，需要先配置 Google AI Studio 的 `GEMINI_API_KEY` 或 `GOOGLE_API_KEY`，再运行：

```powershell
python analyze_stock_xlsm.py --holdings "..." --watchlist "..." --ai-analysis
```

也可以通过 `--ai-model` 指定模型。AI 复盘只作为 Public Equity Investing 框架下的条件性分析补充，不会给出确定性买卖指令。
## 11. 新增：网络优先与数据不足兜底

数据获取优先级调整为：

1. 优先从网络接口获取最新行情快照和历史 K 线；
2. 网络不可用或接口失败时，回退到 `stock.xlsm` 中已有的历史行情；
3. 如果网络和 `stock.xlsm` 都没有历史行情，输入股票仍会进入报告，但风险等级显示为 `数据不足`，可执行性显示为 `数据不足，先补行情`，不生成支撑、风控、压力位等需要历史行情的指标。

这类股票会同时写入 `data_gaps.csv`，方便后续补数据。`missing_inputs.csv` 仅用于记录极端情况下仍无法形成结果行的输入。
## 12. 新增：Google AI Studio / Gemini AI 分析

AI 复盘已从 OpenAI API 切换为 Google AI Studio / Gemini API。启用前需要在 Google AI Studio 创建 API Key，并在 PowerShell 中设置：

```powershell
$env:GEMINI_API_KEY="你的Google AI Studio Key"
```

也兼容：

```powershell
$env:GOOGLE_API_KEY="你的Google AI Studio Key"
```

启用 AI 分析：

```powershell
python analyze_stock_xlsm.py --holdings "..." --watchlist "..." --ai-analysis
```

默认模型为 `gemini-2.0-flash`，也可以使用：

```powershell
python analyze_stock_xlsm.py --holdings "..." --watchlist "..." --ai-analysis --ai-model "gemini-2.0-flash"
```

每日推荐默认输出 5 支股票。推荐优先来自输入股票以外的候选；如果输入外候选不足 5 支，则从本次输入股票中按 Public Equity Investing 分析结果补足，并在 `recommendation_pool` 字段标记为 `输入股票补足`。
## 13. Gemini 批量复盘与重试

AI 复盘会跳过 `数据不足` 股票，默认每 5 只可分析股票合并成一次 Gemini 请求。遇到 429、500、503 等临时错误时，会自动等待并重试；如果批量请求仍失败，会降级为逐只股票重试。

可调参数：

```powershell
--ai-batch-size 5
--ai-retries 3
--ai-retry-wait 12
```
