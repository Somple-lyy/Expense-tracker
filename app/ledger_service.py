from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import re
from typing import Any

from app.database import Database

MONTH_PATTERN = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


def validate_month(month: str) -> str:
    value = (month or "").strip()
    if not MONTH_PATTERN.match(value):
        raise ValueError(f"月份格式不正确（应为 YYYY-MM）：{month}")
    return value


def validate_date(tx_date: str) -> str:
    value = (tx_date or "").strip()
    try:
        parsed = datetime.strptime(value, "%Y-%m-%d")
    except ValueError as exc:
        raise ValueError(f"日期格式不正确（应为 YYYY-MM-DD）：{tx_date}") from exc
    return parsed.strftime("%Y-%m-%d")


def _parse_decimal_yuan(raw_amount: str | int | float) -> Decimal:
    text = str(raw_amount).strip().replace(",", "").replace("¥", "").replace("￥", "")
    if not text:
        raise ValueError("请输入金额")
    try:
        dec = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"金额格式无效：{raw_amount}") from exc
    if not dec.is_finite():
        raise ValueError("金额数值无效")
    # 检查是否超过两位小数
    quantized = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if dec != quantized and abs(dec - quantized) > Decimal("0.000001"):
        raise ValueError("金额最多精确到小数点后两位（分）")
    return quantized


def yuan_to_cents(raw_amount: str | int | float) -> int:
    """将交易金额（必须 > 0）转换为整数分。"""
    dec = _parse_decimal_yuan(raw_amount)
    cents = int(dec * 100)
    if cents <= 0:
        raise ValueError("单笔账单金额必须大于 0")
    return cents


def signed_yuan_to_cents(raw_amount: str | int | float) -> int:
    """将月初余额（允许 0、正数或负数）转换为整数分。"""
    dec = _parse_decimal_yuan(raw_amount)
    return int(dec * 100)


def cents_to_yuan(cents: int) -> float:
    """将整数分转换为保留两位小数的浮点数（供 JSON 序列化与 Excel 写入）。"""
    return round(cents / 100.0, 2)


def cents_to_yuan_str(cents: int) -> str:
    """将整数分格式化为标准两位小数字符串，例如 '1234.50'。"""
    sign = "-" if cents < 0 else ""
    abs_cents = abs(cents)
    return f"{sign}{abs_cents // 100}.{abs_cents % 100:02d}"


def next_month_str(month: str) -> str:
    year, mon = map(int, month.split("-"))
    if mon == 12:
        return f"{year + 1:04d}-01"
    return f"{year:04d}-{mon + 1:02d}"


@dataclass
class MonthlyStatementData:
    month: str
    next_month: str
    opening_balance_cents: int
    is_opening_manual: bool
    prev_closing_balance_cents: int
    total_income_cents: int
    income_count: int
    total_expense_cents: int
    expense_count: int
    net_change_cents: int
    closing_balance_cents: int
    transactions: list[dict[str, Any]]
    purpose_summary: list[dict[str, Any]]

    def to_dict(self) -> dict[str, Any]:
        return {
            "month": self.month,
            "next_month": self.next_month,
            "opening_balance_cents": self.opening_balance_cents,
            "opening_balance": cents_to_yuan(self.opening_balance_cents),
            "opening_balance_str": cents_to_yuan_str(self.opening_balance_cents),
            "is_opening_manual": self.is_opening_manual,
            "prev_closing_balance_cents": self.prev_closing_balance_cents,
            "prev_closing_balance": cents_to_yuan(self.prev_closing_balance_cents),
            "prev_closing_balance_str": cents_to_yuan_str(self.prev_closing_balance_cents),
            "total_income_cents": self.total_income_cents,
            "total_income": cents_to_yuan(self.total_income_cents),
            "total_income_str": cents_to_yuan_str(self.total_income_cents),
            "income_count": self.income_count,
            "total_expense_cents": self.total_expense_cents,
            "total_expense": cents_to_yuan(self.total_expense_cents),
            "total_expense_str": cents_to_yuan_str(self.total_expense_cents),
            "expense_count": self.expense_count,
            "net_change_cents": self.net_change_cents,
            "net_change": cents_to_yuan(self.net_change_cents),
            "net_change_str": cents_to_yuan_str(self.net_change_cents),
            "closing_balance_cents": self.closing_balance_cents,
            "closing_balance": cents_to_yuan(self.closing_balance_cents),
            "closing_balance_str": cents_to_yuan_str(self.closing_balance_cents),
            "transaction_count": len(self.transactions),
            "transactions": self.transactions,
            "purpose_summary": self.purpose_summary,
        }


class LedgerService:
    """核心记账与跨月余额自动结转服务。"""

    def __init__(self, db: Database) -> None:
        self.db = db

    def resolve_opening_balance(self, month: str) -> tuple[int, bool, int]:
        """
        解析指定月份的期初余额：
        返回 (生效月初余额_分, 是否手动覆盖, 上月自然结转期末余额_分)
        """
        target_month = validate_month(month)
        with self.db.connect() as conn:
            # 1. 计算截止到 target_month 之前的自然结转余额（从最近一次历史手动锚点起算）
            anchor_row = conn.execute(
                """
                SELECT month, opening_balance_cents
                FROM monthly_overrides
                WHERE month < ?
                ORDER BY month DESC
                LIMIT 1
                """,
                (target_month,),
            ).fetchone()

            if anchor_row is not None:
                anchor_month = anchor_row["month"]
                anchor_opening = int(anchor_row["opening_balance_cents"])
                net_row = conn.execute(
                    """
                    SELECT COALESCE(
                        SUM(CASE WHEN tx_type = 'income' THEN amount_cents ELSE -amount_cents END),
                        0
                    ) AS net_cents
                    FROM transactions
                    WHERE month >= ? AND month < ?
                    """,
                    (anchor_month, target_month),
                ).fetchone()
                prev_closing = anchor_opening + int(net_row["net_cents"])
            else:
                net_row = conn.execute(
                    """
                    SELECT COALESCE(
                        SUM(CASE WHEN tx_type = 'income' THEN amount_cents ELSE -amount_cents END),
                        0
                    ) AS net_cents
                    FROM transactions
                    WHERE month < ?
                    """,
                    (target_month,),
                ).fetchone()
                prev_closing = int(net_row["net_cents"])

            # 2. 检查当前月份本身是否有手动覆盖月初余额
            current_override = conn.execute(
                "SELECT opening_balance_cents FROM monthly_overrides WHERE month = ?",
                (target_month,),
            ).fetchone()

            if current_override is not None:
                return int(current_override["opening_balance_cents"]), True, prev_closing
            return prev_closing, False, prev_closing

    def get_monthly_statement(self, month: str) -> MonthlyStatementData:
        target_month = validate_month(month)
        opening_cents, is_manual, prev_closing_cents = self.resolve_opening_balance(target_month)

        with self.db.connect() as conn:
            rows = conn.execute(
                """
                SELECT id, tx_date, month, tx_type, amount_cents, purpose, created_at
                FROM transactions
                WHERE month = ?
                ORDER BY tx_date ASC, id ASC
                """,
                (target_month,),
            ).fetchall()

        running_cents = opening_cents
        total_income_cents = 0
        income_count = 0
        total_expense_cents = 0
        expense_count = 0
        tx_list: list[dict[str, Any]] = []

        # 用于按 (收支类型, 用途) 聚合
        grouped: dict[tuple[str, str], dict[str, Any]] = {}

        for idx, row in enumerate(rows, start=1):
            tx_type = row["tx_type"]
            amount_cents = int(row["amount_cents"])
            purpose = row["purpose"]

            if tx_type == "income":
                running_cents += amount_cents
                total_income_cents += amount_cents
                income_count += 1
            else:
                running_cents -= amount_cents
                total_expense_cents += amount_cents
                expense_count += 1

            tx_list.append(
                {
                    "seq": idx,
                    "id": int(row["id"]),
                    "tx_date": row["tx_date"],
                    "month": row["month"],
                    "tx_type": tx_type,
                    "tx_type_label": "收入" if tx_type == "income" else "支出",
                    "amount_cents": amount_cents,
                    "amount": cents_to_yuan(amount_cents),
                    "amount_str": cents_to_yuan_str(amount_cents),
                    "purpose": purpose,
                    "running_balance_cents": running_cents,
                    "running_balance": cents_to_yuan(running_cents),
                    "running_balance_str": cents_to_yuan_str(running_cents),
                    "created_at": row["created_at"],
                }
            )

            key = (tx_type, purpose)
            if key not in grouped:
                grouped[key] = {
                    "tx_type": tx_type,
                    "tx_type_label": "收入" if tx_type == "income" else "支出",
                    "purpose": purpose,
                    "count": 0,
                    "total_cents": 0,
                }
            grouped[key]["count"] += 1
            grouped[key]["total_cents"] += amount_cents

        net_change_cents = total_income_cents - total_expense_cents
        closing_balance_cents = opening_cents + net_change_cents

        # 排序：先支出（按金额降序），再收入（按金额降序）
        purpose_summary: list[dict[str, Any]] = []
        sorted_items = sorted(
            grouped.values(),
            key=lambda item: (0 if item["tx_type"] == "expense" else 1, -item["total_cents"], item["purpose"]),
        )
        for item in sorted_items:
            type_total = total_expense_cents if item["tx_type"] == "expense" else total_income_cents
            ratio = round((item["total_cents"] * 100.0) / type_total, 2) if type_total > 0 else 0.0
            purpose_summary.append(
                {
                    "tx_type": item["tx_type"],
                    "tx_type_label": item["tx_type_label"],
                    "purpose": item["purpose"],
                    "count": item["count"],
                    "total_cents": item["total_cents"],
                    "total": cents_to_yuan(item["total_cents"]),
                    "total_str": cents_to_yuan_str(item["total_cents"]),
                    "percentage": ratio,
                }
            )

        return MonthlyStatementData(
            month=target_month,
            next_month=next_month_str(target_month),
            opening_balance_cents=opening_cents,
            is_opening_manual=is_manual,
            prev_closing_balance_cents=prev_closing_cents,
            total_income_cents=total_income_cents,
            income_count=income_count,
            total_expense_cents=total_expense_cents,
            expense_count=expense_count,
            net_change_cents=net_change_cents,
            closing_balance_cents=closing_balance_cents,
            transactions=tx_list,
            purpose_summary=purpose_summary,
        )

    def set_opening_balance_override(self, month: str, raw_amount: str | int | float) -> dict[str, Any]:
        target_month = validate_month(month)
        cents = signed_yuan_to_cents(raw_amount)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.db.connect() as conn:
            conn.execute(
                """
                INSERT INTO monthly_overrides (month, opening_balance_cents, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(month) DO UPDATE SET
                    opening_balance_cents = excluded.opening_balance_cents,
                    updated_at = excluded.updated_at
                """,
                (target_month, cents, now),
            )
        return {
            "month": target_month,
            "opening_balance_cents": cents,
            "opening_balance": cents_to_yuan(cents),
            "opening_balance_str": cents_to_yuan_str(cents),
        }

    def clear_opening_balance_override(self, month: str) -> None:
        target_month = validate_month(month)
        with self.db.connect() as conn:
            conn.execute("DELETE FROM monthly_overrides WHERE month = ?", (target_month,))

    def _validate_tx_fields(
        self, tx_date: str, tx_type: str, raw_amount: str | int | float, purpose: str
    ) -> tuple[str, str, str, int, str]:
        clean_date = validate_date(tx_date)
        month = clean_date[:7]
        clean_type = (tx_type or "").strip().lower()
        if clean_type not in ("expense", "income"):
            raise ValueError("收支类型必须为支出（expense）或收入（income）")
        cents = yuan_to_cents(raw_amount)
        clean_purpose = (purpose or "").strip()
        if not clean_purpose:
            raise ValueError("请输入账单用途")
        if len(clean_purpose) > 60:
            raise ValueError("用途说明请控制在 60 个字符以内")
        return clean_date, month, clean_type, cents, clean_purpose

    def add_transaction(
        self, tx_date: str, tx_type: str, raw_amount: str | int | float, purpose: str
    ) -> dict[str, Any]:
        clean_date, month, clean_type, cents, clean_purpose = self._validate_tx_fields(
            tx_date, tx_type, raw_amount, purpose
        )
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self.db.connect() as conn:
            cursor = conn.execute(
                """
                INSERT INTO transactions (tx_date, month, tx_type, amount_cents, purpose, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (clean_date, month, clean_type, cents, clean_purpose, now),
            )
            tx_id = int(cursor.lastrowid)

        return {
            "id": tx_id,
            "tx_date": clean_date,
            "month": month,
            "tx_type": clean_type,
            "amount_cents": cents,
            "amount": cents_to_yuan(cents),
            "amount_str": cents_to_yuan_str(cents),
            "purpose": clean_purpose,
            "created_at": now,
        }

    def update_transaction(
        self, tx_id: int, tx_date: str, tx_type: str, raw_amount: str | int | float, purpose: str
    ) -> dict[str, Any]:
        clean_date, month, clean_type, cents, clean_purpose = self._validate_tx_fields(
            tx_date, tx_type, raw_amount, purpose
        )
        with self.db.connect() as conn:
            existing = conn.execute("SELECT id, created_at FROM transactions WHERE id = ?", (tx_id,)).fetchone()
            if existing is None:
                raise KeyError(f"未找到编号为 {tx_id} 的账单记录")
            conn.execute(
                """
                UPDATE transactions
                SET tx_date = ?, month = ?, tx_type = ?, amount_cents = ?, purpose = ?
                WHERE id = ?
                """,
                (clean_date, month, clean_type, cents, clean_purpose, tx_id),
            )
        return {
            "id": tx_id,
            "tx_date": clean_date,
            "month": month,
            "tx_type": clean_type,
            "amount_cents": cents,
            "amount": cents_to_yuan(cents),
            "amount_str": cents_to_yuan_str(cents),
            "purpose": clean_purpose,
            "created_at": existing["created_at"],
        }

    def delete_transaction(self, tx_id: int) -> str:
        with self.db.connect() as conn:
            existing = conn.execute("SELECT month FROM transactions WHERE id = ?", (tx_id,)).fetchone()
            if existing is None:
                raise KeyError(f"未找到编号为 {tx_id} 的账单记录")
            conn.execute("DELETE FROM transactions WHERE id = ?", (tx_id,))
            return str(existing["month"])

    def list_purpose_suggestions(self, limit: int = 50) -> list[dict[str, Any]]:
        """返回历史输入过的用途（按使用频次及最近使用排序），供前端快选与自动补全。"""
        with self.db.connect() as conn:
            rows = conn.execute(
                """
                SELECT
                    purpose,
                    tx_type,
                    COUNT(*) AS use_count,
                    MAX(id) AS last_id
                FROM transactions
                GROUP BY purpose, tx_type
                ORDER BY use_count DESC, last_id DESC
                LIMIT ?
                """,
                (limit,),
            ).fetchall()

        return [
            {
                "purpose": row["purpose"],
                "tx_type": row["tx_type"],
                "use_count": int(row["use_count"]),
            }
            for row in rows
        ]

    def list_recorded_months(self) -> list[str]:
        """返回已有记录或设定过月初余额的所有月份列表（降序）。"""
        with self.db.connect() as conn:
            rows = conn.execute(
                """
                SELECT month FROM transactions
                UNION
                SELECT month FROM monthly_overrides
                ORDER BY month DESC
                """
            ).fetchall()
        return [str(r["month"]) for r in rows]

    def export_all_snapshot(self) -> dict[str, Any]:
        """导出全量账本快照（供前端本地缓存镜像备份）。"""
        with self.db.connect() as conn:
            overrides = [
                {
                    "month": str(r["month"]),
                    "opening_balance_cents": int(r["opening_balance_cents"]),
                    "updated_at": str(r["updated_at"]),
                }
                for r in conn.execute(
                    "SELECT month, opening_balance_cents, updated_at FROM monthly_overrides ORDER BY month ASC"
                ).fetchall()
            ]
            txs = [
                {
                    "id": int(r["id"]),
                    "tx_date": str(r["tx_date"]),
                    "month": str(r["month"]),
                    "tx_type": str(r["tx_type"]),
                    "amount_cents": int(r["amount_cents"]),
                    "purpose": str(r["purpose"]),
                    "created_at": str(r["created_at"]),
                }
                for r in conn.execute(
                    "SELECT id, tx_date, month, tx_type, amount_cents, purpose, created_at FROM transactions ORDER BY id ASC"
                ).fetchall()
            ]
        return {"overrides": overrides, "transactions": txs}

    def replace_from_client_snapshot(self, snapshot: dict[str, Any]) -> None:
        """将前端离线期间记录的完整账本快照同步落盘至 SQLite。"""
        overrides = snapshot.get("overrides") or []
        txs = snapshot.get("transactions") or []
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        validated_overrides: list[tuple[str, int, str]] = []
        for item in overrides:
            m = validate_month(str(item.get("month", "")))
            cents = int(item.get("opening_balance_cents", 0))
            updated_at = str(item.get("updated_at") or now)
            validated_overrides.append((m, cents, updated_at))

        validated_txs: list[tuple[str, str, str, int, str, str]] = []
        for item in txs:
            clean_date = validate_date(str(item.get("tx_date", "")))
            month = clean_date[:7]
            tx_type = str(item.get("tx_type", "")).strip().lower()
            if tx_type not in ("expense", "income"):
                raise ValueError(f"无效的收支类型：{tx_type}")
            amount_cents = int(item.get("amount_cents", 0))
            if amount_cents <= 0:
                raise ValueError("账单金额必须大于 0")
            purpose = str(item.get("purpose", "")).strip()
            if not purpose:
                raise ValueError("账单用途不能为空")
            created_at = str(item.get("created_at") or now)
            validated_txs.append((clean_date, month, tx_type, amount_cents, purpose, created_at))

        with self.db.connect() as conn:
            conn.execute("DELETE FROM monthly_overrides")
            conn.execute("DELETE FROM transactions")
            conn.executemany(
                "INSERT INTO monthly_overrides (month, opening_balance_cents, updated_at) VALUES (?, ?, ?)",
                validated_overrides,
            )
            conn.executemany(
                """
                INSERT INTO transactions (tx_date, month, tx_type, amount_cents, purpose, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                validated_txs,
            )
