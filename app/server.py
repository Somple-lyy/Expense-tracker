from __future__ import annotations

import argparse
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import mimetypes
from pathlib import Path
import re
import time
from typing import Any
from urllib.parse import parse_qs, quote, unquote, urlparse
import webbrowser

from app.database import BASE_DIR, Database
from app.excel_exporter import ExcelExporter
from app.ledger_service import LedgerService, validate_month

DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765

TX_ID_ROUTE = re.compile(r"^/api/transactions/(\d+)$")


class LedgerHTTPServer(ThreadingHTTPServer):
    """携带业务服务实例的多线程本地 HTTP 服务器。"""

    def __init__(
        self,
        server_address: tuple[str, int],
        RequestHandlerClass: type[BaseHTTPRequestHandler],
        ledger_service: LedgerService,
        excel_exporter: ExcelExporter,
        base_dir: Path = BASE_DIR,
    ) -> None:
        super().__init__(server_address, RequestHandlerClass)
        self.ledger_service = ledger_service
        self.excel_exporter = excel_exporter
        self.base_dir = base_dir


class LedgerRequestHandler(BaseHTTPRequestHandler):
    server: LedgerHTTPServer

    def log_message(self, format: str, *args: Any) -> None:
        # 仅静默常规探活日志，避免刷屏
        if self.path.startswith("/api/health"):
            return
        super().log_message(format, *args)

    def _check_and_apply_cors(self) -> bool:
        """仅允许本地回环地址与本地双击 file:// (Origin: null) 跨域访问。"""
        origin = self.headers.get("Origin")
        if origin is None:
            return True

        port = self.server.server_address[1]
        allowed_origins = {
            "null",
            f"http://127.0.0.1:{port}",
            f"http://localhost:{port}",
        }
        if origin not in allowed_origins:
            self.send_response(HTTPStatus.FORBIDDEN)
            self.end_headers()
            return False

        self.send_header("Access-Control-Allow-Origin", origin)
        self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        if self.headers.get("Access-Control-Request-Private-Network") == "true":
            self.send_header("Access-Control-Allow-Private-Network", "true")
        return True

    def _send_json(self, status: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        if not self._check_and_apply_cors():
            return
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, file_path: Path, content_type: str, download_filename: str | None = None) -> None:
        data = file_path.read_bytes()
        self.send_response(HTTPStatus.OK)
        if not self._check_and_apply_cors():
            return
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", "no-cache")
        if download_filename:
            ascii_fallback = "monthly_statement.xlsx"
            encoded_name = quote(download_filename)
            self.send_header(
                "Content-Disposition",
                f"attachment; filename=\"{ascii_fallback}\"; filename*=UTF-8''{encoded_name}",
            )
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        try:
            data = json.loads(raw.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ValueError("请求 JSON 格式错误") from exc
        if not isinstance(data, dict):
            raise ValueError("请求体必须为 JSON 对象")
        return data

    def _build_full_month_payload(self, month: str, extra: dict[str, Any] | None = None) -> dict[str, Any]:
        svc = self.server.ledger_service
        statement = svc.get_monthly_statement(month)
        payload: dict[str, Any] = {
            "ok": True,
            "statement": statement.to_dict(),
            "purpose_suggestions": svc.list_purpose_suggestions(),
            "recorded_months": svc.list_recorded_months(),
            "snapshot": svc.export_all_snapshot(),
        }
        if extra:
            payload.update(extra)
        return payload

    def do_OPTIONS(self) -> None:
        self.send_response(HTTPStatus.NO_CONTENT)
        if not self._check_and_apply_cors():
            return
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        route = unquote(parsed.path)
        query = parse_qs(parsed.query)

        try:
            if route in ("/", "/index.html", "/记账入口.html"):
                html_path = self.server.base_dir / "记账入口.html"
                if not html_path.is_file():
                    self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "未找到记账入口.html"})
                    return
                self._send_file(html_path, "text/html; charset=utf-8")
                return

            if route == "/favicon.ico":
                ico_path = self.server.base_dir / "static" / "favicon.ico"
                if ico_path.is_file():
                    self._send_file(ico_path, "image/x-icon")
                    return

            if route.startswith("/static/"):
                static_root = (self.server.base_dir / "static").resolve()
                rel_name = route[len("/static/") :]
                target = (static_root / rel_name).resolve()
                if not str(target).startswith(str(static_root)) or not target.is_file():
                    self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "静态资源不存在"})
                    return
                mime_type, _ = mimetypes.guess_type(str(target))
                content_type = mime_type or "application/octet-stream"
                if content_type.startswith("text/") or content_type in (
                    "application/javascript",
                    "application/json",
                ):
                    content_type = f"{content_type}; charset=utf-8"
                self._send_file(target, content_type)
                return

            if route == "/api/health":
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "service": "local-ledger",
                        "db_path": str(self.server.ledger_service.db.db_path),
                        "export_dir": str(self.server.excel_exporter.export_dir),
                    },
                )
                return

            if route == "/api/statement":
                default_month = datetime.now().strftime("%Y-%m")
                month = query.get("month", [default_month])[0]
                self._send_json(HTTPStatus.OK, self._build_full_month_payload(month))
                return

            if route == "/api/download-excel":
                default_month = datetime.now().strftime("%Y-%m")
                month = validate_month(query.get("month", [default_month])[0])
                raw_lang = query.get("lang", ["zh"])[0].strip().lower()
                lang = "en" if raw_lang == "en" else "zh"
                statement = self.server.ledger_service.get_monthly_statement(month)
                xlsx_path = self.server.excel_exporter.generate_monthly_excel(statement, lang=lang)
                self._send_file(
                    xlsx_path,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    download_filename=xlsx_path.name,
                )
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口路径：{route}"})
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"服务器内部错误：{exc}"})

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        route = unquote(parsed.path)
        query = parse_qs(parsed.query)

        try:
            if route == "/api/transactions":
                body = self._read_json_body()
                tx = self.server.ledger_service.add_transaction(
                    tx_date=str(body.get("tx_date", "")),
                    tx_type=str(body.get("tx_type", "")),
                    raw_amount=body.get("amount", ""),
                    purpose=str(body.get("purpose", "")),
                )
                view_month = validate_month(str(body.get("view_month") or tx["month"]))
                self._send_json(
                    HTTPStatus.CREATED,
                    self._build_full_month_payload(view_month, extra={"transaction": tx}),
                )
                return

            if route == "/api/sync":
                body = self._read_json_body()
                snapshot = body.get("snapshot")
                if not isinstance(snapshot, dict):
                    raise ValueError("缺少有效的 snapshot 数据")
                self.server.ledger_service.replace_from_client_snapshot(snapshot)
                view_month = validate_month(str(body.get("view_month") or datetime.now().strftime("%Y-%m")))
                self._send_json(HTTPStatus.OK, self._build_full_month_payload(view_month))
                return

            if route == "/api/export-excel":
                body = self._read_json_body()
                raw_month = body.get("month") or query.get("month", [datetime.now().strftime("%Y-%m")])[0]
                raw_lang = str(body.get("lang") or query.get("lang", ["zh"])[0]).strip().lower()
                lang = "en" if raw_lang == "en" else "zh"
                month = validate_month(str(raw_month))
                statement = self.server.ledger_service.get_monthly_statement(month)
                xlsx_path = self.server.excel_exporter.generate_monthly_excel(statement, lang=lang)
                ts = int(time.time())
                self._send_json(
                    HTTPStatus.OK,
                    {
                        "ok": True,
                        "month": month,
                        "filename": xlsx_path.name,
                        "saved_path": str(xlsx_path),
                        "download_url": f"/api/download-excel?month={month}&lang={lang}&t={ts}",
                    },
                )
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口路径：{route}"})
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"服务器内部错误：{exc}"})

    def do_PUT(self) -> None:
        parsed = urlparse(self.path)
        route = unquote(parsed.path)

        try:
            if route == "/api/opening-balance":
                body = self._read_json_body()
                month = validate_month(str(body.get("month", "")))
                amount = body.get("amount", "")
                self.server.ledger_service.set_opening_balance_override(month, amount)
                self._send_json(HTTPStatus.OK, self._build_full_month_payload(month))
                return

            match = TX_ID_ROUTE.match(route)
            if match:
                tx_id = int(match.group(1))
                body = self._read_json_body()
                tx = self.server.ledger_service.update_transaction(
                    tx_id=tx_id,
                    tx_date=str(body.get("tx_date", "")),
                    tx_type=str(body.get("tx_type", "")),
                    raw_amount=body.get("amount", ""),
                    purpose=str(body.get("purpose", "")),
                )
                view_month = validate_month(str(body.get("view_month") or tx["month"]))
                self._send_json(
                    HTTPStatus.OK,
                    self._build_full_month_payload(view_month, extra={"transaction": tx}),
                )
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口路径：{route}"})
        except KeyError as exc:
            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": str(exc.args[0])})
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"服务器内部错误：{exc}"})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        route = unquote(parsed.path)
        query = parse_qs(parsed.query)

        try:
            if route == "/api/opening-balance":
                month = validate_month(query.get("month", [""])[0])
                self.server.ledger_service.clear_opening_balance_override(month)
                self._send_json(HTTPStatus.OK, self._build_full_month_payload(month))
                return

            match = TX_ID_ROUTE.match(route)
            if match:
                tx_id = int(match.group(1))
                deleted_month = self.server.ledger_service.delete_transaction(tx_id)
                view_month = validate_month(query.get("view_month", [deleted_month])[0])
                self._send_json(HTTPStatus.OK, self._build_full_month_payload(view_month))
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": f"未知接口路径：{route}"})
        except KeyError as exc:
            self._send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": str(exc.args[0])})
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(exc)})
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": f"服务器内部错误：{exc}"})


def create_server(
    host: str = DEFAULT_HOST,
    port: int = DEFAULT_PORT,
    db_path: Path | None = None,
    export_dir: Path | None = None,
) -> LedgerHTTPServer:
    db = Database(db_path) if db_path else Database()
    service = LedgerService(db)
    exporter = ExcelExporter(export_dir) if export_dir else ExcelExporter()
    return LedgerHTTPServer((host, port), LedgerRequestHandler, service, exporter)


def main() -> None:
    parser = argparse.ArgumentParser(description="本地手动记账与月度对账单服务")
    parser.add_argument("--host", default=DEFAULT_HOST, help="监听地址（默认 127.0.0.1）")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="监听端口（默认 8765）")
    parser.add_argument("--open-browser", action="store_true", help="启动后自动打开浏览器")
    args = parser.parse_args()

    httpd = create_server(host=args.host, port=args.port)
    url = f"http://{args.host}:{args.port}/"
    print(f"[本地记账服务] 已启动：{url}")
    print(f"[本地数据库]   {httpd.ledger_service.db.db_path}")
    print(f"[Excel归档目录] {httpd.excel_exporter.export_dir}")
    if args.open_browser:
        webbrowser.open(url)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n[本地记账服务] 已停止。")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
