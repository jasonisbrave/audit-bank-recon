# 银行流水大额入账测试（bank-recon）

独立运行的 Rust 审计工具，以 JSON-RPC stdio 协议提供 `describe` / `selfcheck` / `run` / `shutdown`。工具从银行流水出发筛选大额收付，核对至银行存款明细账，输出未入账流水、账上未达、候选与余额连续性校验。

- 工具契约：`plugin.json`（JSON-RPC stdio，`api_version=1`）
- 技能说明：`SKILL.md`
- Rust 实现：`rust/src/`（二进制名 `bank-recon`）
- 测试：`rust/src/` 内单元测试与 `rust/tests/` 集成测试
- 可运行样例：`examples/sample/`

## 功能

- 读取 `.xlsx` / `.xls` / `.csv`；CSV 支持 UTF-8（含 BOM）与 GBK/GB18030 编码。
- 列名自动识别（中英文别名），列名不一致时可用 `columns_bank` / `columns_ledger` 映射。
- 按期间过滤，按绝对金额筛选大额流水（`large_threshold=0` 表示全部），支持日期窗口、金额容差、手续费/尾差容差、名称相似度阈值与自动匹配阈值。
- 匹配顺序：1:1 → 尾差（`fee`，单独标注）→ 1:2 合计匹配 → 候选（不自动确认）→ 未匹配原因。候选不占用明细账行，需人工复核。
- 筛选出大额流水后按金额倒序处理；匹配结果给出得分、金额差、日期差、名称得分以及流水/明细账编号。
- 银行流水余额连续性校验；余额断点时 `status=partial` 并在 `completeness_breaks` 中列出断点。
- 输出 `result.json` 与 `result.xlsx`（工作表：说明、汇总、匹配明细、未入账流水、账上未达、余额校验）；`result.xlsx` 的 SHA-256 写入结果的 `outputs`。
- 纯 Rust 实现，不依赖 Python 或外部服务，不访问网络。

> 未匹配 ≠ 未入账；候选不自动确认。工具给出的是核对线索，最终结论需人工复核。

## 构建

需要 Rust stable 工具链（`cargo`、`rustc`）。首次构建会从 crates.io 下载依赖。

```powershell
cargo build --release --manifest-path rust/Cargo.toml
```

产物：`rust\target\release\bank-recon.exe`。`plugin.json` 的 `entry` 指向该相对路径。

## 运行

协议为按行分隔的 JSON-RPC（stdin 一行一个请求，stdout 一行一个响应，UTF-8）。退出时发送 `shutdown` 或关闭 stdin。

```powershell
$bin = ".\rust\target\release\bank-recon.exe"
'{"jsonrpc":"2.0","id":1,"method":"describe"}' | & $bin
'{"jsonrpc":"2.0","id":2,"method":"selfcheck"}' | & $bin
```

### 样例 job

`examples/sample/job.json` 使用同目录下的合成样例数据（无真实业务信息）：

```powershell
Push-Location examples\sample
$job = Get-Content .\job.json -Raw -Encoding UTF8 | ConvertFrom-Json
$request = @{
    jsonrpc = "2.0"
    id = 2
    method = "run"
    params = @{ job = $job }
} | ConvertTo-Json -Depth 20 -Compress
$request | & ..\..\rust\target\release\bank-recon.exe
Pop-Location
```

运行后在 `examples/sample/output/` 下生成 `result.json` 与 `result.xlsx`；stdout 返回 `status`、`summary`、`result_path` 与 `outputs`。

### job 结构

```json
{
  "job_id": "sample-bank-recon",
  "inputs": [
    {"kind": "bank_statement", "path": "bank_statement.csv"},
    {"kind": "ledger", "path": "ledger.csv"}
  ],
  "params": {
    "large_threshold": 100000,
    "date_window_days": 10
  },
  "out_dir": "output"
}
```

- `inputs` 必须各有一个 `kind` 为 `bank_statement` 与 `ledger` 的对象，`path` 为输入文件路径（相对路径按进程当前目录解析）。
- `out_dir` 缺省为当前目录（`.`）。
- 输入路径支持 `.xlsx`、`.xls`、`.csv`。

### 参数

| 参数 | 默认值 | 说明 |
|---|---|---|
| `large_threshold` | `0` | 单笔金额 >= 该值；0 表示全部流水 |
| `date_window_days` | `10` | 前推/后推天数 |
| `amount_tolerance` | `0.01` | 金额相等容差 |
| `fee_tolerance` | `1.00` | 手续费/尾差容差，仅用于标记 `fee` 并参与评分，不按净额改账 |
| `name_threshold` | `0.45` | 对手方名称相似度最低阈值 |
| `auto_match_threshold` | `0.75` | 自动确认阈值；低于此值只作候选 |
| `period_start` / `period_end` | 无 | `YYYY-MM-DD`，按日期闭区间过滤 |
| `sheet_bank` / `sheet_ledger` | 第一个工作表 | Excel 工作表名 |
| `columns_bank` / `columns_ledger` | 无 | `{标准字段: 实际列名}` 列映射，如 `{"date": "交易日期", "amount": "发生额"}` |

列识别标准字段：流水为 `date`、`credit`、`debit`、`amount`、`direction`、`counterparty`、`summary`、`balance`、`serial`、`currency`；明细账为 `date`、`voucher`、`summary`、`debit`、`credit`、`amount`、`direction`、`counterparty`、`account`、`currency`。

## 输出

- `result.json`：`job_id`、`tool`、`tool_version`、`generated_at`、`status`、`inputs`、`params`、`summary`、`matches`、`candidates`、`unmatched_bank`、`unmatched_ledger`、`completeness_breaks`、`outputs`。
- `result.xlsx`：工作表 `说明`、`汇总`、`匹配明细`、`未入账流水`、`账上未达`、`余额校验`。
- `outputs` 中记录 `{"kind": "xlsx", "path": "result.xlsx", "sha256": "..."}`。

`status` 为 `success`；存在余额断点时（流水余额与“上一条余额 + 本条收支”不一致）为 `partial`，断点明细见 `completeness_breaks`。

## 测试

```powershell
cargo test --manifest-path rust/Cargo.toml
```

当前共 31 个测试（25 个单元测试 + 6 个集成测试），覆盖：

- 原 Python 用例：1:1 / 1:2 匹配与余额校验、余额断点返回 `partial`、不同名称不自动确认只给候选；
- 名称归一化/相似度（与 `difflib.SequenceMatcher` 对齐）与银行家舍入；
- CSV（含 GBK）与 XLSX 读取、工作表选择、列映射、缺列报错；
- `result.json` / `result.xlsx` 写出、工作表与表头、SHA-256；
- 启动真实二进制验证 JSON-RPC 的 `describe` / `selfcheck` / `run` / `shutdown`、错误码、解析错误后继续服务，以及端到端生成结果文件。

## 限制

- 只校验单份流水内部的余额连续性，不校验账户完整性（是否遗漏账户需结合开户清单）。
- 日期为空或无法解析的行会按原实现跳过，不参与匹配；批量处理前建议先检查日期列格式。
- `.xls` 为旧版 BIFF 格式，由 `calamine` 尽力解析；合并表头、多级表头等复杂模板需先整理为单行表头。
- CSV 仅支持逗号分隔；编码支持 UTF-8（含 BOM）与 GBK/GB18030。
- 不做跨币种、跨账户匹配，也不自动按手续费/尾差净额改账。
- `result.xlsx` 为纯数据表，不含公式或审计复核列；复核结论由审计人员另行记录。
