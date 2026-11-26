from __future__ import annotations

import json
import sys
import traceback
from typing import Any

from .core import describe, run, selfcheck


class RpcError(Exception):
    def __init__(self, code: int, message: str, data: Any = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.data = data


def handle(method: str, params: dict[str, Any]) -> Any:
    if method == "describe":
        return describe()
    if method == "selfcheck":
        return selfcheck()
    if method == "run":
        job = params.get("job")
        if not isinstance(job, dict):
            raise RpcError(-32602, "run 需要 params.job 对象")
        try:
            return run(job)
        except ValueError as exc:
            raise RpcError(2, str(exc)) from exc
    if method == "shutdown":
        return {"ok": True}
    raise RpcError(-32601, f"unknown method: {method}")


def serve() -> None:
    try:
        sys.stdin.reconfigure(encoding="utf-8")
        sys.stdout.reconfigure(encoding="utf-8", newline="\n")
    except Exception:
        pass
    for raw in sys.stdin:
        line = raw.strip()
        if not line:
            continue
        try:
            request = json.loads(line)
        except json.JSONDecodeError:
            _write({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "parse error"}})
            continue
        request_id = request.get("id")
        method = str(request.get("method", ""))
        params = request.get("params") or {}
        try:
            result = handle(method, params)
            _write({"jsonrpc": "2.0", "id": request_id, "result": result})
        except RpcError as exc:
            _write(
                {
                    "jsonrpc": "2.0",
                    "id": request_id,
                    "error": {"code": exc.code, "message": exc.message, "data": exc.data},
                }
            )
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc(file=sys.stderr)
            _write(
                {
                    "jsonrpc": "2.0",
                    "id": request_id,
                    "error": {"code": -32603, "message": f"{type(exc).__name__}: {exc}"},
                }
            )
        if method == "shutdown":
            break


def _write(message: dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(message, ensure_ascii=False) + "\n")
    sys.stdout.flush()


if __name__ == "__main__":
    serve()
