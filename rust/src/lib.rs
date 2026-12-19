//! 银行流水大额入账测试（独立 Rust 实现）。
//!
//! 二进制 `bank-recon` 通过 JSON-RPC stdio 协议提供 describe / selfcheck / run / shutdown。
//! 业务语义与输出结构与原 Python 版本保持一致。

pub mod core;
pub mod io;
pub mod rpc;

pub const TOOL_ID: &str = "bank-recon";
pub const TOOL_NAME: &str = "银行流水大额入账测试";
pub const VERSION: &str = env!("CARGO_PKG_VERSION");

/// 运行期错误分类：Value 对应 JSON-RPC error.code=2（参数/业务校验失败），
/// Internal 对应 JSON-RPC error.code=-32603（I/O、文件解析等内部错误）。
#[derive(Debug, Clone)]
pub enum RunError {
    Value(String),
    Internal(String),
}

impl RunError {
    pub fn message(&self) -> &str {
        match self {
            RunError::Value(message) | RunError::Internal(message) => message,
        }
    }
}

impl std::fmt::Display for RunError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(self.message())
    }
}

impl std::error::Error for RunError {}
