//! JSON-RPC stdio 协议层：逐行读取请求、输出响应，支持 describe/selfcheck/run/shutdown。

use std::io::{self, BufRead, Write};

use serde_json::{json, Map, Value};

use crate::core::{describe, run_job, selfcheck};
use crate::RunError;

enum RpcFailure {
    /// 协议/业务错误：响应中包含 `data: null`（与原实现一致）。
    Protocol { code: i64, message: String },
    /// 未预期内部错误：不含 `data` 字段。
    Internal(String),
}

fn object(entries: Vec<(&str, Value)>) -> Value {
    let mut map = Map::new();
    for (key, value) in entries {
        map.insert(key.to_string(), value);
    }
    Value::Object(map)
}

fn parse_error_response() -> Value {
    object(vec![
        ("jsonrpc", json!("2.0")),
        ("id", Value::Null),
        (
            "error",
            object(vec![
                ("code", json!(-32700)),
                ("message", json!("parse error")),
            ]),
        ),
    ])
}

fn failure_response(id: Value, failure: RpcFailure) -> Value {
    let error = match failure {
        RpcFailure::Protocol { code, message } => object(vec![
            ("code", json!(code)),
            ("message", json!(message)),
            ("data", Value::Null),
        ]),
        RpcFailure::Internal(message) => {
            object(vec![("code", json!(-32603)), ("message", json!(message))])
        }
    };
    object(vec![
        ("jsonrpc", json!("2.0")),
        ("id", id),
        ("error", error),
    ])
}

fn python_str(value: &Value) -> String {
    match value {
        Value::Null => "None".to_string(),
        Value::Bool(flag) => {
            if *flag {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        Value::Number(number) => number.to_string(),
        Value::String(text) => text.clone(),
        other => other.to_string(),
    }
}

fn call(method: &str, params: &Value) -> Result<Value, RpcFailure> {
    match method {
        "describe" => Ok(describe()),
        "selfcheck" => Ok(selfcheck()),
        "run" => {
            let Some(job) = params.get("job").filter(|job| job.is_object()) else {
                return Err(RpcFailure::Protocol {
                    code: -32602,
                    message: "run 需要 params.job 对象".to_string(),
                });
            };
            run_job(job).map_err(|error| match error {
                RunError::Value(message) => RpcFailure::Protocol {
                    code: 2,
                    message,
                },
                RunError::Internal(message) => RpcFailure::Internal(message),
            })
        }
        "shutdown" => Ok(json!({"ok": true})),
        other => Err(RpcFailure::Protocol {
            code: -32601,
            message: format!("unknown method: {other}"),
        }),
    }
}

/// 处理一条已解析的请求，返回（响应, 是否在响应后退出）。
pub fn handle_request(request: &Value) -> (Value, bool) {
    if !request.is_object() {
        return (
            failure_response(
                Value::Null,
                RpcFailure::Protocol {
                    code: -32600,
                    message: "invalid request".to_string(),
                },
            ),
            false,
        );
    }
    let id = request.get("id").cloned().unwrap_or(Value::Null);
    let method = request
        .get("method")
        .map(python_str)
        .unwrap_or_else(|| "".to_string());
    let params = request
        .get("params")
        .cloned()
        .unwrap_or_else(|| Value::Object(Map::new()));
    let response = match call(&method, &params) {
        Ok(result) => object(vec![
            ("jsonrpc", json!("2.0")),
            ("id", id),
            ("result", result),
        ]),
        Err(failure) => failure_response(id, failure),
    };
    (response, method == "shutdown")
}

fn write_line(writer: &mut impl Write, message: &Value) -> io::Result<()> {
    let text = serde_json::to_string(message)
        .map_err(|error| io::Error::new(io::ErrorKind::InvalidData, error))?;
    writer.write_all(text.as_bytes())?;
    writer.write_all(b"\n")?;
    writer.flush()
}

/// 逐行读取 stdin 上的 JSON-RPC 请求，并在 stdout 逐行写出响应。
pub fn serve() -> io::Result<()> {
    let stdin = io::stdin();
    let stdout = io::stdout();
    let mut reader = io::BufReader::new(stdin.lock());
    let mut writer = io::BufWriter::new(stdout.lock());
    let mut line = String::new();
    loop {
        line.clear();
        let read = reader.read_line(&mut line)?;
        if read == 0 {
            break;
        }
        let trimmed = line.trim();
        if trimmed.is_empty() {
            continue;
        }
        let (response, shutdown) = match serde_json::from_str::<Value>(trimmed) {
            Ok(request) => handle_request(&request),
            Err(_) => (parse_error_response(), false),
        };
        write_line(&mut writer, &response)?;
        if shutdown {
            break;
        }
    }
    writer.flush()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn describe_over_rpc() {
        let (response, shutdown) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 1, "method": "describe"
        }));
        assert!(!shutdown);
        assert_eq!(response["jsonrpc"], json!("2.0"));
        assert_eq!(response["id"], json!(1));
        assert_eq!(response["result"]["id"], json!("bank-recon"));
    }

    #[test]
    fn shutdown_returns_ok_and_sets_flag() {
        let (response, shutdown) = handle_request(&json!({
            "jsonrpc": "2.0", "id": "s", "method": "shutdown"
        }));
        assert!(shutdown);
        assert_eq!(response["result"], json!({"ok": true}));
        assert_eq!(response["id"], json!("s"));
    }

    #[test]
    fn unknown_method_error_matches_python() {
        let (response, _) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 2, "method": "nope"
        }));
        assert_eq!(response["error"]["code"], json!(-32601));
        assert_eq!(response["error"]["message"], json!("unknown method: nope"));
        assert_eq!(response["error"]["data"], Value::Null);
        assert!(response["error"].get("data").is_some());
    }

    #[test]
    fn run_requires_job_object() {
        let (response, _) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 3, "method": "run", "params": {}
        }));
        assert_eq!(response["error"]["code"], json!(-32602));
        assert_eq!(response["error"]["message"], json!("run 需要 params.job 对象"));
        assert_eq!(response["error"]["data"], Value::Null);

        let (response, _) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 4, "method": "run", "params": {"job": []}
        }));
        assert_eq!(response["error"]["code"], json!(-32602));
    }

    #[test]
    fn run_missing_inputs_is_value_error_code_2() {
        let (response, _) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 5, "method": "run",
            "params": {"job": {"inputs": []}}
        }));
        assert_eq!(response["error"]["code"], json!(2));
        assert_eq!(
            response["error"]["message"],
            json!("job.inputs 需要 bank_statement 与 ledger 两个输入")
        );
        assert_eq!(response["error"]["data"], Value::Null);
    }

    #[test]
    fn selfcheck_over_rpc() {
        let (response, _) = handle_request(&json!({
            "jsonrpc": "2.0", "id": 6, "method": "selfcheck"
        }));
        assert_eq!(response["result"]["ok"], json!(true));
        assert!(response["result"]["checks"].is_array());
    }

    #[test]
    fn invalid_request_object() {
        let (response, _) = handle_request(&json!([1, 2, 3]));
        assert_eq!(response["error"]["code"], json!(-32600));
        assert_eq!(response["id"], Value::Null);
    }
}
