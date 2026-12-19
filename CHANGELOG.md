# Changelog

## 未发布

- 重构为 Rust 独立可执行程序（`rust/`，二进制 `bank-recon`），提供 JSON-RPC stdio 的 `describe` / `selfcheck` / `run` / `shutdown`。
- 保留原有列映射、大额筛选、流水→明细账匹配、余额校验、候选/未匹配与 `result.json` / `result.xlsx` 输出结构。
- 移除 Python 运行时依赖；README 与 SKILL 改为独立运行说明。

## 0.1.0

- 从原工具集拆出为独立功能项目。
