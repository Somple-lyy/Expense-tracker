from __future__ import annotations

import json
from pathlib import Path
import tempfile
import threading
import unittest
import urllib.request
import zipfile

from app.database import Database
from app.excel_exporter import ExcelExporter
from app.ledger_service import LedgerService, yuan_to_cents
from app.server import create_server


class LedgerAndExcelTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp_dir.name)
        self.db = Database(self.root / "ledger.db")
        self.service = LedgerService(self.db)
        self.exporter = ExcelExporter(self.root / "报表")

    def tearDown(self) -> None:
        self.tmp_dir.cleanup()

    def test_amount_precision_and_validation(self) -> None:
        self.assertEqual(yuan_to_cents("0.1"), 10)
        self.assertEqual(yuan_to_cents("0.2"), 20)
        self.assertEqual(yuan_to_cents("1,234.56"), 123456)
        with self.assertRaises(ValueError):
            yuan_to_cents("0")
        with self.assertRaises(ValueError):
            yuan_to_cents("-12.5")
        with self.assertRaises(ValueError):
            yuan_to_cents("12.345")

    def test_multi_month_carry_forward_and_manual_override(self) -> None:
        # 1. 设置 2026-10 月初余额 1000.00
        self.service.set_opening_balance_override("2026-10", "1000.00")
        self.service.add_transaction("2026-10-03", "income", "500.00", "兼职")
        self.service.add_transaction("2026-10-08", "expense", "200.55", "餐饮")

        oct_st = self.service.get_monthly_statement("2026-10")
        self.assertTrue(oct_st.is_opening_manual)
        self.assertEqual(oct_st.opening_balance_cents, 100000)
        self.assertEqual(oct_st.closing_balance_cents, 129945)  # 1299.45

        # 2. 2026-11 无流水，2026-12 自动跨空月继承 1299.45
        nov_st = self.service.get_monthly_statement("2026-11")
        self.assertFalse(nov_st.is_opening_manual)
        self.assertEqual(nov_st.opening_balance_cents, 129945)
        self.assertEqual(nov_st.closing_balance_cents, 129945)

        dec_st = self.service.get_monthly_statement("2026-12")
        self.assertEqual(dec_st.opening_balance_cents, 129945)

        # 3. 回到 2026-10 补记一笔支出 99.45，11 月与 12 月自动联动变为 1200.00
        self.service.add_transaction("2026-10-20", "expense", "99.45", "交通")
        self.assertEqual(self.service.get_monthly_statement("2026-11").opening_balance_cents, 120000)
        self.assertEqual(self.service.get_monthly_statement("2026-12").opening_balance_cents, 120000)

        # 4. 手动覆盖 2026-11 月初余额为 5000.00 并记一笔支出 300.00
        self.service.set_opening_balance_override("2026-11", "5000.00")
        self.service.add_transaction("2026-11-05", "expense", "300.00", "购物")

        nov_manual = self.service.get_monthly_statement("2026-11")
        self.assertTrue(nov_manual.is_opening_manual)
        self.assertEqual(nov_manual.prev_closing_balance_cents, 120000)
        self.assertEqual(nov_manual.opening_balance_cents, 500000)
        self.assertEqual(nov_manual.closing_balance_cents, 470000)

        # 2026-12 自动继承 2026-11 的新期末余额 4700.00
        self.assertEqual(self.service.get_monthly_statement("2026-12").opening_balance_cents, 470000)

        # 5. 清除 2026-11 的手动覆盖，立即恢复从 10 月结转 (1200 - 300 = 900)
        self.service.clear_opening_balance_override("2026-11")
        self.assertEqual(self.service.get_monthly_statement("2026-11").opening_balance_cents, 900 + 119100)
        self.assertEqual(self.service.get_monthly_statement("2026-12").opening_balance_cents, 90000)

    def test_running_balance_and_purpose_summary(self) -> None:
        self.service.set_opening_balance_override("2026-12", "2000.00")
        t1 = self.service.add_transaction("2026-12-01", "expense", "50.00", "餐饮")
        self.service.add_transaction("2026-12-02", "income", "3000.00", "工资")
        self.service.add_transaction("2026-12-03", "expense", "150.00", "餐饮")

        st = self.service.get_monthly_statement("2026-12")
        self.assertEqual([tx["running_balance_cents"] for tx in st.transactions], [195000, 495000, 480000])
        self.assertEqual(st.closing_balance_cents, 480000)

        # 修改第 1 笔账单后重算实时余额
        self.service.update_transaction(t1["id"], "2026-12-01", "expense", "100.00", "餐饮")
        st_updated = self.service.get_monthly_statement("2026-12")
        self.assertEqual(st_updated.closing_balance_cents, 475000)
        self.assertEqual(st_updated.purpose_summary[0]["purpose"], "餐饮")
        self.assertEqual(st_updated.purpose_summary[0]["total_cents"], 25000)
        self.assertEqual(st_updated.purpose_summary[0]["percentage"], 100.0)

        suggestions = self.service.list_purpose_suggestions()
        self.assertEqual(suggestions[0]["purpose"], "餐饮")
        self.assertEqual(suggestions[0]["use_count"], 2)

    def test_excel_exporter_with_and_without_transactions(self) -> None:
        # 空月份导出测试
        empty_st = self.service.get_monthly_statement("2026-09")
        empty_xlsx = self.exporter.generate_monthly_excel(empty_st)
        self.assertTrue(empty_xlsx.is_file())

        # 含收支流水导出测试
        self.service.set_opening_balance_override("2026-12", "10000.00")
        self.service.add_transaction("2026-12-02", "expense", "45.50", "餐饮")
        self.service.add_transaction("2026-12-05", "income", "8500.00", "工资")

        full_st = self.service.get_monthly_statement("2026-12")
        full_xlsx = self.exporter.generate_monthly_excel(full_st)
        self.assertTrue(full_xlsx.is_file())
        self.assertEqual(full_xlsx.name, "2026年12月_月度收支对账单.xlsx")

        # 校验生成的 xlsx 内部 XML 包含真实的动态递推公式与 SUM 公式
        with zipfile.ZipFile(full_xlsx, "r") as zf:
            sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("G9-E10+F10", sheet_xml)
            self.assertIn("G10-E11+F11", sheet_xml)
            self.assertIn("SUM(E10:E11)", sheet_xml)
            self.assertIn("SUM(F10:F11)", sheet_xml)

        # 校验英文模式 Excel 导出 (lang='en')
        en_xlsx = self.exporter.generate_monthly_excel(full_st, lang="en")
        self.assertTrue(en_xlsx.is_file())
        self.assertEqual(en_xlsx.name, "2026-12_Monthly_Statement.xlsx")
        with zipfile.ZipFile(en_xlsx, "r") as zf:
            en_sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            en_shared_xml = zf.read("xl/sharedStrings.xml").decode("utf-8")
            self.assertIn("G9-E10+F10", en_sheet_xml)
            self.assertIn("Dec 2026 Monthly Reconciliation Statement", en_shared_xml)

    def test_http_server_endpoints_and_file_origin_cors(self) -> None:
        httpd = create_server(
            host="127.0.0.1",
            port=0,
            db_path=self.root / "http_test.db",
            export_dir=self.root / "http_exports",
        )
        port = httpd.server_address[1]
        thread = threading.Thread(target=httpd.serve_forever, daemon=True)
        thread.start()

        base = f"http://127.0.0.1:{port}"
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        try:
            # 1. 模拟直接双击 记账入口.html (Origin: null) 请求 API
            req = urllib.request.Request(
                f"{base}/api/opening-balance",
                data=json.dumps({"month": "2026-12", "amount": "3000.00"}).encode("utf-8"),
                headers={"Content-Type": "application/json", "Origin": "null"},
                method="PUT",
            )
            with opener.open(req) as resp:
                self.assertEqual(resp.status, 200)
                self.assertEqual(resp.headers.get("Access-Control-Allow-Origin"), "null")
                payload = json.loads(resp.read().decode("utf-8"))
                self.assertEqual(payload["statement"]["opening_balance_cents"], 300000)

            # 2. 新增一笔支出并校验返回
            tx_req = urllib.request.Request(
                f"{base}/api/transactions",
                data=json.dumps(
                    {
                        "tx_date": "2026-12-07",
                        "tx_type": "expense",
                        "amount": "88.80",
                        "purpose": "超市采购",
                        "view_month": "2026-12",
                    }
                ).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with opener.open(tx_req) as resp:
                self.assertEqual(resp.status, 201)
                data = json.loads(resp.read().decode("utf-8"))
                self.assertEqual(data["statement"]["closing_balance_str"], "2911.20")

            # 3. 导出并下载 Excel
            exp_req = urllib.request.Request(
                f"{base}/api/export-excel",
                data=json.dumps({"month": "2026-12"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with opener.open(exp_req) as resp:
                exp_data = json.loads(resp.read().decode("utf-8"))
                self.assertTrue(Path(exp_data["saved_path"]).is_file())
                download_url = f"{base}{exp_data['download_url']}"

            with opener.open(download_url) as dl_resp:
                self.assertEqual(dl_resp.status, 200)
                raw_xlsx = dl_resp.read()
                self.assertTrue(raw_xlsx.startswith(b"PK"))

            # 4. 测试前端离线快照同步至 SQLite (/api/sync)
            sync_req = urllib.request.Request(
                f"{base}/api/sync",
                data=json.dumps(
                    {
                        "view_month": "2026-11",
                        "snapshot": {
                            "overrides": [
                                {
                                    "month": "2026-11",
                                    "opening_balance_cents": 800000,
                                    "updated_at": "2026-11-01 09:00:00",
                                }
                            ],
                            "transactions": [
                                {
                                    "id": 1,
                                    "tx_date": "2026-11-02",
                                    "month": "2026-11",
                                    "tx_type": "expense",
                                    "amount_cents": 5000,
                                    "purpose": "早餐",
                                    "created_at": "2026-11-02 08:30:00",
                                }
                            ],
                        },
                    }
                ).encode("utf-8"),
                headers={"Content-Type": "application/json", "Origin": "null"},
                method="POST",
            )
            with opener.open(sync_req) as sync_resp:
                self.assertEqual(sync_resp.status, 200)
                sync_data = json.loads(sync_resp.read().decode("utf-8"))
                self.assertEqual(sync_data["statement"]["closing_balance_str"], "7950.00")
        finally:
            httpd.shutdown()
            httpd.server_close()


if __name__ == "__main__":
    unittest.main()
