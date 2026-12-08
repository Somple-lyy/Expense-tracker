from __future__ import annotations

from datetime import datetime
from pathlib import Path
import xlsxwriter

from app.database import BASE_DIR
from app.ledger_service import MonthlyStatementData, cents_to_yuan

DEFAULT_EXPORT_DIR = BASE_DIR / "报表"
EN_MONTH_NAMES = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


def _format_month_en(month: str) -> str:
    year, mon = month.split("-")
    return f"{EN_MONTH_NAMES[int(mon) - 1]} {year}"


class ExcelExporter:
    """生成银行对账单风格（Monthly Reconciliation Statement）的中/英文 Excel 报表。"""

    def __init__(self, export_dir: Path | str = DEFAULT_EXPORT_DIR) -> None:
        self.export_dir = Path(export_dir)
        self.export_dir.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def build_filename(month: str, lang: str = "zh") -> str:
        year, mon = month.split("-")
        if lang == "en":
            return f"{year}-{mon}_Monthly_Statement.xlsx"
        return f"{year}年{mon}月_月度收支对账单.xlsx"

    def generate_monthly_excel(self, statement: MonthlyStatementData, lang: str = "zh") -> Path:
        is_en = lang == "en"
        self.export_dir.mkdir(parents=True, exist_ok=True)
        filename = self.build_filename(statement.month, lang=lang)
        output_path = self.export_dir / filename

        year, mon = statement.month.split("-")
        next_year, next_mon = statement.next_month.split("-")
        month_en = _format_month_en(statement.month)
        next_month_en = _format_month_en(statement.next_month)
        generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        workbook = xlsxwriter.Workbook(str(output_path))
        sheet_title = f"{year}-{mon} Statement" if is_en else f"{year}年{mon}月对账单"
        ws = workbook.add_worksheet(sheet_title)

        # 页面与打印设置（A4 纵向，宽度自动缩放到 1 页）
        ws.set_paper(9)  # A4
        ws.fit_to_pages(1, 0)
        ws.set_margins(left=0.45, right=0.45, top=0.5, bottom=0.5)
        ws.hide_gridlines(2)

        # 列宽设置（A..G 共 7 列，上下两张表完全对齐且无合并数据行）
        col_widths = [
            (0, 8),   # A: 序号
            (1, 14),  # B: 交易日期 / 收支类型
            (2, 11),  # C: 收支类型 / 笔数
            (3, 28),  # D: 用途
            (4, 17),  # E: 支出金额 (-)
            (5, 17),  # F: 收入金额 (+)
            (6, 19),  # G: 实时余额 / 占比
        ]
        for col_idx, width in col_widths:
            ws.set_column(col_idx, col_idx, width)

        font_family = "Microsoft YaHei"
        currency_num_fmt = "¥#,##0.00;-¥#,##0.00;¥0.00"

        # 样式定义
        fmt_title = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 16,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#1B365D",
                "align": "center",
                "valign": "vcenter",
            }
        )
        fmt_meta_left = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 9,
                "font_color": "#475569",
                "bg_color": "#F1F5F9",
                "align": "left",
                "valign": "vcenter",
                "bottom": 1,
                "bottom_color": "#CBD5E1",
            }
        )
        fmt_meta_right = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 9,
                "font_color": "#475569",
                "bg_color": "#F1F5F9",
                "align": "right",
                "valign": "vcenter",
                "bottom": 1,
                "bottom_color": "#CBD5E1",
            }
        )

        # 顶部对账摘要框样式
        fmt_kpi_label = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#334155",
                "bg_color": "#F8FAFC",
                "align": "left",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_kpi_val_neutral = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 12,
                "bold": True,
                "font_color": "#0F172A",
                "bg_color": "#FFFFFF",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_kpi_val_closing = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 12,
                "bold": True,
                "font_color": "#1B365D",
                "bg_color": "#EFF6FF",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#93C5FD",
            }
        )
        fmt_kpi_val_income = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 11,
                "bold": True,
                "font_color": "#047857",
                "bg_color": "#FFFFFF",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_kpi_val_expense = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 11,
                "bold": True,
                "font_color": "#B91C1C",
                "bg_color": "#FFFFFF",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )

        # 分区小标题与表头样式
        fmt_section_banner = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 11,
                "bold": True,
                "font_color": "#1E293B",
                "bg_color": "#E2E8F0",
                "align": "left",
                "valign": "vcenter",
                "left": 4,
                "left_color": "#1B365D",
            }
        )
        fmt_th_center = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#2C4C7E",
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#1B365D",
            }
        )
        fmt_th_left = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#2C4C7E",
                "align": "left",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#1B365D",
            }
        )
        fmt_th_right = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#FFFFFF",
                "bg_color": "#2C4C7E",
                "align": "right",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#1B365D",
            }
        )

        def make_row_formats(bg: str) -> dict[str, xlsxwriter.format.Format]:
            base = {
                "font_name": font_family,
                "font_size": 10,
                "bg_color": bg,
                "valign": "vcenter",
                "border": 1,
                "border_color": "#E2E8F0",
            }
            return {
                "center": workbook.add_format({**base, "align": "center", "font_color": "#334155"}),
                "left": workbook.add_format({**base, "align": "left", "font_color": "#0F172A"}),
                "type_expense": workbook.add_format(
                    {**base, "align": "center", "bold": True, "font_color": "#B91C1C"}
                ),
                "type_income": workbook.add_format(
                    {**base, "align": "center", "bold": True, "font_color": "#047857"}
                ),
                "expense_num": workbook.add_format(
                    {
                        **base,
                        "align": "right",
                        "font_color": "#B91C1C",
                        "num_format": currency_num_fmt,
                    }
                ),
                "income_num": workbook.add_format(
                    {
                        **base,
                        "align": "right",
                        "font_color": "#047857",
                        "num_format": currency_num_fmt,
                    }
                ),
                "balance_num": workbook.add_format(
                    {
                        **base,
                        "align": "right",
                        "bold": True,
                        "font_color": "#0F172A",
                        "num_format": currency_num_fmt,
                    }
                ),
                "pct_num": workbook.add_format(
                    {
                        **base,
                        "align": "right",
                        "font_color": "#334155",
                        "num_format": "0.00%",
                    }
                ),
            }

        row_even = make_row_formats("#FFFFFF")
        row_odd = make_row_formats("#F8FAFC")
        row_opening = make_row_formats("#FEFCE8")

        fmt_total_label = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#1E293B",
                "bg_color": "#E2E8F0",
                "align": "left",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_total_expense = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#B91C1C",
                "bg_color": "#E2E8F0",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_total_income = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "bold": True,
                "font_color": "#047857",
                "bg_color": "#E2E8F0",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#CBD5E1",
            }
        )
        fmt_total_balance = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 11,
                "bold": True,
                "font_color": "#1B365D",
                "bg_color": "#DBEAFE",
                "align": "right",
                "valign": "vcenter",
                "num_format": currency_num_fmt,
                "border": 1,
                "border_color": "#93C5FD",
            }
        )
        fmt_empty_hint = workbook.add_format(
            {
                "font_name": font_family,
                "font_size": 10,
                "italic": True,
                "font_color": "#64748B",
                "bg_color": "#FFFFFF",
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "border_color": "#E2E8F0",
            }
        )

        # ==================== 1. 顶部标题与月度对账摘要框 ====================
        ws.set_row(0, 34)
        title_text = (
            f"{month_en} Monthly Reconciliation Statement"
            if is_en
            else f"{year}年{mon}月 月度收支对账单"
        )
        ws.merge_range(0, 0, 0, 6, title_text, fmt_title)

        if is_en:
            opening_source = (
                "Manual Opening Balance"
                if statement.is_opening_manual
                else "Auto Rollover from Prev Month"
            )
            meta_left = f" Ledger: Personal General Ledger (CNY ¥) | Opening Source: {opening_source}"
            meta_right = f"Generated: {generated_at} "
        else:
            opening_source = "手动设定月初余额" if statement.is_opening_manual else "自动结转上月月末余额"
            meta_left = f" 账本：个人总账本（人民币 ¥） | 期初来源：{opening_source}"
            meta_right = f"生成时间：{generated_at} "

        ws.set_row(1, 20)
        ws.merge_range(1, 0, 1, 3, meta_left, fmt_meta_left)
        ws.merge_range(1, 4, 1, 6, meta_right, fmt_meta_right)

        ws.set_row(2, 8)

        # 2x2 银行对账摘要表格（Row 3 & Row 4）
        opening_val = cents_to_yuan(statement.opening_balance_cents)
        income_val = cents_to_yuan(statement.total_income_cents)
        expense_val = cents_to_yuan(statement.total_expense_cents)
        closing_val = cents_to_yuan(statement.closing_balance_cents)

        ws.set_row(3, 25)
        ws.merge_range(
            3,
            0,
            3,
            1,
            " Opening Balance" if is_en else " 期初余额（月初余额）",
            fmt_kpi_label,
        )
        ws.merge_range(3, 2, 3, 3, opening_val, fmt_kpi_val_neutral)
        ws.merge_range(
            3,
            4,
            3,
            5,
            f" Closing Balance (To {next_month_en})"
            if is_en
            else f" 期末余额（结转 {next_year}年{next_mon}月初）",
            fmt_kpi_label,
        )
        ws.write_number(3, 6, closing_val, fmt_kpi_val_closing)

        ws.set_row(4, 25)
        inc_unit = "entry" if statement.income_count == 1 else "entries"
        exp_unit = "entry" if statement.expense_count == 1 else "entries"
        ws.merge_range(
            4,
            0,
            4,
            1,
            f" Monthly Income ({statement.income_count} {inc_unit})"
            if is_en
            else f" 本月总收入（共 {statement.income_count} 笔）",
            fmt_kpi_label,
        )
        ws.merge_range(4, 2, 4, 3, income_val, fmt_kpi_val_income)
        ws.merge_range(
            4,
            4,
            4,
            5,
            f" Monthly Expense ({statement.expense_count} {exp_unit})"
            if is_en
            else f" 本月总支出（共 {statement.expense_count} 笔）",
            fmt_kpi_label,
        )
        ws.write_number(4, 6, expense_val, fmt_kpi_val_expense)

        ws.set_row(5, 10)

        # ==================== 2. 逐笔交易流水明细表 ====================
        ws.set_row(6, 24)
        ws.merge_range(
            6,
            0,
            6,
            6,
            " 1. Chronological Transaction Details"
            if is_en
            else " 一、本月逐笔收支流水明细（按日期顺序排列）",
            fmt_section_banner,
        )

        ws.set_row(7, 24)
        ws.write_string(7, 0, "#" if is_en else "序号", fmt_th_center)
        ws.write_string(7, 1, "Date" if is_en else "交易日期", fmt_th_center)
        ws.write_string(7, 2, "Type" if is_en else "收支类型", fmt_th_center)
        ws.write_string(7, 3, "Purpose" if is_en else "用途", fmt_th_left)
        ws.write_string(7, 4, "Expense (-)" if is_en else "支出金额 (-)", fmt_th_right)
        ws.write_string(7, 5, "Income (+)" if is_en else "收入金额 (+)", fmt_th_right)
        ws.write_string(7, 6, "Balance" if is_en else "实时余额", fmt_th_right)

        # Row 8 (Excel 第 9 行): 期初余额结转基准行
        cur_row = 8
        ws.set_row(cur_row, 22)
        ws.write_string(cur_row, 0, "-", row_opening["center"])
        ws.write_string(cur_row, 1, f"{statement.month}-01", row_opening["center"])
        ws.write_string(cur_row, 2, "Opening" if is_en else "期初余额", row_opening["center"])
        ws.write_string(cur_row, 3, opening_source, row_opening["left"])
        ws.write_blank(cur_row, 4, None, row_opening["expense_num"])
        ws.write_blank(cur_row, 5, None, row_opening["income_num"])
        ws.write_number(cur_row, 6, opening_val, row_opening["balance_num"])

        txs = statement.transactions
        expense_word = "Expense" if is_en else "支出"
        income_word = "Income" if is_en else "收入"
        if txs:
            first_tx_excel_row = cur_row + 2  # Excel 1-indexed (=10)
            for idx, tx in enumerate(txs):
                cur_row += 1
                ws.set_row(cur_row, 22)
                excel_row = cur_row + 1
                rf = row_even if idx % 2 == 0 else row_odd

                ws.write_number(cur_row, 0, int(tx["seq"]), rf["center"])
                ws.write_string(cur_row, 1, str(tx["tx_date"]), rf["center"])

                if tx["tx_type"] == "expense":
                    ws.write_string(cur_row, 2, expense_word, rf["type_expense"])
                    ws.write_string(cur_row, 3, str(tx["purpose"]), rf["left"])
                    ws.write_number(cur_row, 4, float(tx["amount"]), rf["expense_num"])
                    ws.write_blank(cur_row, 5, None, rf["income_num"])
                else:
                    ws.write_string(cur_row, 2, income_word, rf["type_income"])
                    ws.write_string(cur_row, 3, str(tx["purpose"]), rf["left"])
                    ws.write_blank(cur_row, 4, None, rf["expense_num"])
                    ws.write_number(cur_row, 5, float(tx["amount"]), rf["income_num"])

                # 使用真实 Excel 递推余额公式（空白单元格在算术运算中按 0 处理）
                formula = f"=G{excel_row - 1}-E{excel_row}+F{excel_row}"
                ws.write_formula(cur_row, 6, formula, rf["balance_num"], float(tx["running_balance"]))

            last_tx_excel_row = cur_row + 1
            cur_row += 1
            ws.set_row(cur_row, 25)
            total_unit = "entry" if len(txs) == 1 else "entries"
            summary_label = (
                f" Monthly Total ({len(txs)} {total_unit}: {statement.income_count} income, "
                f"{statement.expense_count} expense)"
                if is_en
                else (
                    f" 本月流水合计（共 {len(txs)} 笔：收入 {statement.income_count} 笔，"
                    f"支出 {statement.expense_count} 笔）"
                )
            )
            ws.merge_range(cur_row, 0, cur_row, 3, summary_label, fmt_total_label)
            ws.write_formula(
                cur_row,
                4,
                f"=SUM(E{first_tx_excel_row}:E{last_tx_excel_row})",
                fmt_total_expense,
                expense_val,
            )
            ws.write_formula(
                cur_row,
                5,
                f"=SUM(F{first_tx_excel_row}:F{last_tx_excel_row})",
                fmt_total_income,
                income_val,
            )
            ws.write_formula(
                cur_row,
                6,
                f"=G{last_tx_excel_row}",
                fmt_total_balance,
                closing_val,
            )
        else:
            # 本月无任何流水时，保持公式和排版合法
            opening_excel_row = cur_row + 1
            cur_row += 1
            ws.set_row(cur_row, 24)
            ws.merge_range(
                cur_row,
                0,
                cur_row,
                6,
                "No transactions recorded this month" if is_en else "本月暂无收支流水记录",
                fmt_empty_hint,
            )

            cur_row += 1
            ws.set_row(cur_row, 25)
            ws.merge_range(
                cur_row,
                0,
                cur_row,
                3,
                " Monthly Total (0 entries)" if is_en else " 本月流水合计（共 0 笔）",
                fmt_total_label,
            )
            ws.write_number(cur_row, 4, 0.0, fmt_total_expense)
            ws.write_number(cur_row, 5, 0.0, fmt_total_income)
            ws.write_formula(cur_row, 6, f"=G{opening_excel_row}", fmt_total_balance, closing_val)

        # ==================== 3. 底部按【用途】分类汇总表 ====================
        cur_row += 2
        ws.set_row(cur_row, 24)
        ws.merge_range(
            cur_row,
            0,
            cur_row,
            6,
            " 2. Monthly Summary by Purpose" if is_en else " 二、本月按【用途】分类汇总明细",
            fmt_section_banner,
        )

        cur_row += 1
        ws.set_row(cur_row, 24)
        ws.write_string(cur_row, 0, "#" if is_en else "序号", fmt_th_center)
        ws.write_string(cur_row, 1, "Type" if is_en else "收支类型", fmt_th_center)
        ws.write_string(cur_row, 2, "Count" if is_en else "笔数", fmt_th_center)
        ws.write_string(cur_row, 3, "Purpose" if is_en else "用途", fmt_th_left)
        ws.write_string(cur_row, 4, "Expense Total (-)" if is_en else "支出汇总 (-)", fmt_th_right)
        ws.write_string(cur_row, 5, "Income Total (+)" if is_en else "收入汇总 (+)", fmt_th_right)
        ws.write_string(cur_row, 6, "Share of Type" if is_en else "占同类总额比例", fmt_th_right)

        if statement.purpose_summary:
            for idx, item in enumerate(statement.purpose_summary, start=1):
                cur_row += 1
                ws.set_row(cur_row, 22)
                rf = row_even if (idx - 1) % 2 == 0 else row_odd

                ws.write_number(cur_row, 0, idx, rf["center"])
                if item["tx_type"] == "expense":
                    ws.write_string(cur_row, 1, expense_word, rf["type_expense"])
                    ws.write_number(cur_row, 2, int(item["count"]), rf["center"])
                    ws.write_string(cur_row, 3, str(item["purpose"]), rf["left"])
                    ws.write_number(cur_row, 4, float(item["total"]), rf["expense_num"])
                    ws.write_blank(cur_row, 5, None, rf["income_num"])
                else:
                    ws.write_string(cur_row, 1, income_word, rf["type_income"])
                    ws.write_number(cur_row, 2, int(item["count"]), rf["center"])
                    ws.write_string(cur_row, 3, str(item["purpose"]), rf["left"])
                    ws.write_blank(cur_row, 4, None, rf["expense_num"])
                    ws.write_number(cur_row, 5, float(item["total"]), rf["income_num"])

                ws.write_number(cur_row, 6, float(item["percentage"]) / 100.0, rf["pct_num"])
        else:
            cur_row += 1
            ws.set_row(cur_row, 24)
            ws.merge_range(
                cur_row,
                0,
                cur_row,
                6,
                "No category summary data this month" if is_en else "本月暂无用途分类统计数据",
                fmt_empty_hint,
            )

        workbook.close()
        return output_path
