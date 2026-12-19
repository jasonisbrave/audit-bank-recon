//! 端到端集成测试：真实启动 bank-recon 二进制，验证 JSON-RPC stdio 协议与结果文件。

use std::fs;
use std::io::Write;
use std::path::Path;
use std::process::{Command, Stdio};

use calamine::{open_workbook_auto, Reader};
use serde_json::{json, Value};

fn rpc_raw(lines: &[String]) -> (Vec<Value>, String, bool) {
    let exe = env!("CARGO_BIN_EXE_bank-recon");
    let mut child = Command::new(exe)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("启动 bank-recon 失败");
    {
        let stdin = child.stdin.as_mut().expect("stdin 可写");
        for line in lines {
            stdin.write_all(line.as_bytes()).unwrap();
            stdin.write_all(b"\n").unwrap();
        }
    }
    let output = child.wait_with_output().expect("等待 bank-recon 退出失败");
    let stdout = String::from_utf8(output.stdout).expect("stdout 为 UTF-8");
    let responses = stdout
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(|line| serde_json::from_str(line).expect("响应应为 JSON"))
        .collect();
    let stderr = String::from_utf8_lossy(&output.stderr).to_string();
    (responses, stderr, output.status.success())
}

fn rpc(requests: &[Value]) -> (Vec<Value>, String, bool) {
    let lines: Vec<String> = requests
        .iter()
        .map(|request| serde_json::to_string(request).unwrap())
        .collect();
    rpc_raw(&lines)
}

fn request(id: u32, method: &str, params: Value) -> Value {
    json!({"jsonrpc": "2.0", "id": id, "method": method, "params": params})
}

fn write_sample_csv(dir: &Path) -> (std::path::PathBuf, std::path::PathBuf) {
    let bank_path = dir.join("银行流水.csv");
    let ledger_path = dir.join("银行存款明细账.csv");
    fs::write(
        &bank_path,
        "交易日期,收入,支出,对方户名,摘要,余额,流水号\n\
         2025-01-05,1000000.00,,甲公司,货款,1000000.00,S1\n\
         2025-01-10,500000.00,,乙公司,货款,1500000.00,S2\n\
         2025-01-15,,300000.00,丙公司,付款,1200000.00,S3\n\
         2025-01-20,200000.00,,丁公司,货款,1400000.00,S4\n",
    )
    .unwrap();
    fs::write(
        &ledger_path,
        "日期,凭证号,摘要,借方,贷方,往来单位\n\
         2025-01-06,记-1,收款,1000000.00,,甲公司\n\
         2025-01-11,记-2,收款,250000.00,,乙公司\n\
         2025-01-12,记-3,收款,250000.00,,乙公司\n\
         2025-01-16,记-4,付款,,300000.00,丙公司\n\
         2025-01-02,记-5,付款,,100000.00,无流水公司\n",
    )
    .unwrap();
    (bank_path, ledger_path)
}

#[test]
fn describe_selfcheck_and_shutdown_in_one_process() {
    let (responses, stderr, success) = rpc(&[
        request(1, "describe", json!({})),
        request(2, "selfcheck", json!({})),
        request(3, "shutdown", json!({})),
    ]);
    assert!(success, "stderr: {stderr}");
    assert_eq!(responses.len(), 3);

    let describe = &responses[0];
    assert_eq!(describe["jsonrpc"], json!("2.0"));
    assert_eq!(describe["id"], json!(1));
    assert_eq!(describe["result"]["id"], json!("bank-recon"));
    assert_eq!(describe["result"]["name"], json!("银行流水大额入账测试"));
    assert_eq!(describe["result"]["version"], json!(env!("CARGO_PKG_VERSION")));
    assert_eq!(describe["result"]["input_kinds"], json!(["bank_statement", "ledger"]));
    assert_eq!(describe["result"]["outputs"], json!(["result.xlsx", "result.json"]));
    assert_eq!(describe["result"]["network"], json!("none"));
    assert_eq!(describe["result"]["params"].as_array().unwrap().len(), 12);

    assert_eq!(responses[1]["id"], json!(2));
    assert_eq!(responses[1]["result"]["ok"], json!(true));
    assert!(responses[1]["result"]["checks"].is_array());

    assert_eq!(responses[2]["result"], json!({"ok": true}));
}

#[test]
fn run_produces_result_json_and_xlsx() {
    let dir = tempfile::tempdir().unwrap();
    let (bank_path, ledger_path) = write_sample_csv(dir.path());
    let out_dir = dir.path().join("out");
    let job = json!({
        "job_id": "sample-001",
        "inputs": [
            {"kind": "bank_statement", "path": bank_path.to_string_lossy()},
            {"kind": "ledger", "path": ledger_path.to_string_lossy()},
        ],
        "params": {
            "large_threshold": 100000,
            "date_window_days": 10,
            "name_threshold": 0.45,
            "auto_match_threshold": 0.75,
        },
        "out_dir": out_dir.to_string_lossy(),
    });
    let (responses, stderr, success) = rpc(&[
        request(7, "run", json!({"job": job})),
        request(8, "shutdown", json!({})),
    ]);
    assert!(success, "stderr: {stderr}");
    let result = &responses[0]["result"];
    assert_eq!(result["status"], json!("success"));
    assert_eq!(result["summary"]["bank_rows"], json!(4));
    assert_eq!(result["summary"]["ledger_rows"], json!(5));
    assert_eq!(result["summary"]["large_rows"], json!(4));
    assert_eq!(result["summary"]["matched"], json!(3));
    assert_eq!(result["summary"]["unmatched_bank"], json!(1));
    assert_eq!(result["summary"]["unmatched_ledger"], json!(1));
    assert_eq!(result["summary"]["completeness_checked"], json!(3));
    assert_eq!(result["summary"]["completeness_breaks"], json!(0));
    assert_eq!(result["summary"]["match_rate"], json!(0.75));
    assert_eq!(result["result_path"], json!(out_dir.join("result.json").to_string_lossy()));

    let json_path = out_dir.join("result.json");
    let xlsx_path = out_dir.join("result.xlsx");
    assert!(json_path.is_file());
    assert!(xlsx_path.is_file());

    let payload: Value = serde_json::from_str(&fs::read_to_string(&json_path).unwrap()).unwrap();
    assert_eq!(payload["job_id"], json!("sample-001"));
    assert_eq!(payload["tool"], json!("bank-recon"));
    assert_eq!(payload["tool_version"], json!(env!("CARGO_PKG_VERSION")));
    assert_eq!(payload["status"], json!("success"));
    assert_eq!(payload["inputs"], job["inputs"]);
    assert_eq!(payload["params"], job["params"]);
    assert_eq!(payload["matches"].as_array().unwrap().len(), 3);
    let mut types: Vec<&str> = payload["matches"]
        .as_array()
        .unwrap()
        .iter()
        .map(|item| item["type"].as_str().unwrap())
        .collect();
    types.sort();
    assert_eq!(types, vec!["1:1", "1:1", "1:2"]);
    assert_eq!(payload["unmatched_bank"][0]["bank_id"], json!("B0004"));
    assert_eq!(payload["unmatched_ledger"][0]["ledger_id"], json!("L0005"));
    assert_eq!(payload["candidates"], json!([]));
    assert_eq!(payload["completeness_breaks"], json!([]));
    assert_eq!(payload["outputs"].as_array().unwrap().len(), 1);
    assert_eq!(payload["outputs"][0]["kind"], json!("xlsx"));
    assert_eq!(payload["outputs"][0]["path"], json!("result.xlsx"));
    let digest = payload["outputs"][0]["sha256"].as_str().unwrap();
    assert_eq!(digest.len(), 64);
    assert_eq!(
        digest,
        bank_recon::io::sha256_file(&xlsx_path).unwrap(),
        "result.json 中 xlsx 摘要应与实际文件一致"
    );
    assert_eq!(result["outputs"], payload["outputs"]);

    let mut workbook = open_workbook_auto(&xlsx_path).unwrap();
    assert_eq!(
        workbook.sheet_names(),
        vec!["说明", "汇总", "匹配明细", "未入账流水", "账上未达", "余额校验"]
    );
    let summary = workbook.worksheet_range("汇总").unwrap();
    let rows: Vec<Vec<String>> = summary
        .rows()
        .map(|row| row.iter().map(|cell| cell.to_string()).collect())
        .collect();
    assert_eq!(rows[0], vec!["指标", "值"]);
    assert!(rows.iter().any(|row| row[0] == "matched" && row[1] == "3"));
    let meta = workbook.worksheet_range("说明").unwrap();
    let meta_rows: Vec<Vec<String>> = meta
        .rows()
        .map(|row| row.iter().map(|cell| cell.to_string()).collect())
        .collect();
    assert_eq!(meta_rows[0], vec!["项目", "值"]);
    assert_eq!(
        meta_rows[1],
        vec!["工具", "银行流水大额入账测试 (bank-recon) v0.1.0"]
    );
    assert!(meta_rows.iter().any(|row| row[0] == "状态" && row[1] == "success"));
}

#[test]
fn run_reads_xlsx_with_sheet_and_column_mapping() {
    use rust_xlsxwriter::Workbook;

    let dir = tempfile::tempdir().unwrap();
    let bank_path = dir.path().join("bank.xlsx");
    let mut workbook = Workbook::new();
    {
        let worksheet = workbook.add_worksheet();
        worksheet.set_name("流水页").unwrap();
        worksheet.write_string(0, 0, "发生日").unwrap();
        worksheet.write_string(0, 1, "发生额").unwrap();
        worksheet.write_string(0, 2, "收支").unwrap();
        worksheet.write_string(0, 3, "交易对手").unwrap();
        worksheet.write_string(1, 0, "2025-03-01").unwrap();
        worksheet.write_number(1, 1, 500.0).unwrap();
        worksheet.write_string(1, 2, "收入").unwrap();
        worksheet.write_string(1, 3, "甲公司").unwrap();
    }
    workbook.save(&bank_path).unwrap();

    let ledger_path = dir.path().join("ledger.xlsx");
    let mut workbook = Workbook::new();
    {
        let worksheet = workbook.add_worksheet();
        worksheet.set_name("明细页").unwrap();
        worksheet.write_string(0, 0, "日期").unwrap();
        worksheet.write_string(0, 1, "凭证号").unwrap();
        worksheet.write_string(0, 2, "借方").unwrap();
        worksheet.write_string(0, 3, "贷方").unwrap();
        worksheet.write_string(0, 4, "往来单位").unwrap();
        worksheet.write_string(1, 0, "2025-03-02").unwrap();
        worksheet.write_string(1, 1, "记-9").unwrap();
        worksheet.write_number(1, 2, 500.0).unwrap();
        worksheet.write_string(1, 4, "甲公司").unwrap();
    }
    workbook.save(&ledger_path).unwrap();

    let out_dir = dir.path().join("out");
    let job = json!({
        "job_id": "xlsx-mapping",
        "inputs": [
            {"kind": "bank_statement", "path": bank_path.to_string_lossy()},
            {"kind": "ledger", "path": ledger_path.to_string_lossy()},
        ],
        "params": {
            "large_threshold": 0,
            "sheet_bank": "流水页",
            "sheet_ledger": "明细页",
            "columns_bank": {
                "date": "发生日",
                "amount": "发生额",
                "direction": "收支",
                "counterparty": "交易对手",
            },
        },
        "out_dir": out_dir.to_string_lossy(),
    });
    let (responses, stderr, success) = rpc(&[
        request(1, "run", json!({"job": job})),
        request(2, "shutdown", json!({})),
    ]);
    assert!(success, "stderr: {stderr}");
    assert_eq!(responses[0]["result"]["status"], json!("success"));
    assert_eq!(responses[0]["result"]["summary"]["matched"], json!(1));
    assert_eq!(responses[0]["result"]["summary"]["completeness_breaks"], json!(0));
    let payload: Value =
        serde_json::from_str(&fs::read_to_string(out_dir.join("result.json")).unwrap()).unwrap();
    assert_eq!(payload["matches"][0]["bank_id"], json!("B0001"));
    assert_eq!(payload["matches"][0]["ledger_ids"], json!("L0001"));
    assert_eq!(payload["matches"][0]["type"], json!("1:1"));
}

#[test]
fn rpc_error_shapes_match_legacy_protocol() {
    let dir = tempfile::tempdir().unwrap();
    let (responses, stderr, success) = rpc(&[
        request(1, "nope", json!({})),
        request(2, "run", json!({})),
        request(3, "run", json!({"job": {"inputs": []}})),
        request(
            4,
            "run",
            json!({"job": {
                "inputs": [
                    {"kind": "bank_statement", "path": dir.path().join("missing-bank.csv").to_string_lossy()},
                    {"kind": "ledger", "path": dir.path().join("missing-ledger.csv").to_string_lossy()},
                ]
            }}),
        ),
        request(5, "shutdown", json!({})),
    ]);
    assert!(success, "stderr: {stderr}");

    assert_eq!(responses[0]["error"]["code"], json!(-32601));
    assert_eq!(responses[0]["error"]["message"], json!("unknown method: nope"));
    assert_eq!(responses[0]["error"]["data"], Value::Null);

    assert_eq!(responses[1]["error"]["code"], json!(-32602));
    assert_eq!(
        responses[1]["error"]["message"],
        json!("run 需要 params.job 对象")
    );
    assert_eq!(responses[1]["error"]["data"], Value::Null);

    assert_eq!(responses[2]["error"]["code"], json!(2));
    assert_eq!(
        responses[2]["error"]["message"],
        json!("job.inputs 需要 bank_statement 与 ledger 两个输入")
    );
    assert_eq!(responses[2]["error"]["data"], Value::Null);

    // 文件缺失属于内部错误：-32603，且不带 data 字段（与原实现异常分支一致）。
    assert_eq!(responses[3]["error"]["code"], json!(-32603));
    assert!(responses[3]["error"]["message"].as_str().unwrap().contains("FileNotFoundError"));
    assert!(responses[3]["error"].get("data").is_none());

    assert_eq!(responses[4]["result"], json!({"ok": true}));
}

#[test]
fn parse_error_does_not_terminate_server() {
    let (responses, stderr, success) = rpc_raw(&[
        "这不是 JSON".to_string(),
        serde_json::to_string(&request(1, "shutdown", json!({}))).unwrap(),
    ]);
    assert!(success, "stderr: {stderr}");
    assert_eq!(responses.len(), 2);
    assert_eq!(responses[0]["id"], Value::Null);
    assert_eq!(responses[0]["error"]["code"], json!(-32700));
    assert_eq!(responses[0]["error"]["message"], json!("parse error"));
    assert_eq!(responses[1]["result"], json!({"ok": true}));
}

#[test]
fn relative_dot_out_dir_reports_plain_result_path() {
    let dir = tempfile::tempdir().unwrap();
    let (bank_path, ledger_path) = write_sample_csv(dir.path());
    let job = json!({
        "job_id": "cwd-sample",
        "inputs": [
            {"kind": "bank_statement", "path": bank_path.to_string_lossy()},
            {"kind": "ledger", "path": ledger_path.to_string_lossy()},
        ],
        "params": {"large_threshold": 0},
        "out_dir": ".",
    });
    let exe = env!("CARGO_BIN_EXE_bank-recon");
    let mut child = Command::new(exe)
        .current_dir(dir.path())
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    {
        let stdin = child.stdin.as_mut().unwrap();
        for request in [
            request(1, "run", json!({"job": job})),
            request(2, "shutdown", json!({})),
        ] {
            writeln!(stdin, "{}", serde_json::to_string(&request).unwrap()).unwrap();
        }
    }
    let output = child.wait_with_output().unwrap();
    assert!(output.status.success());
    let stdout = String::from_utf8(output.stdout).unwrap();
    let responses: Vec<Value> = stdout
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(|line| serde_json::from_str(line).unwrap())
        .collect();
    assert_eq!(responses[0]["result"]["result_path"], json!("result.json"));
    assert!(dir.path().join("result.json").is_file());
    assert!(dir.path().join("result.xlsx").is_file());
}
