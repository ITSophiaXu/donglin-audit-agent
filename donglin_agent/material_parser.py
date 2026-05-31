"""material_parser.py — 非账套客户材料解析器

将工资表、银行对账单、固定资产明细表、账龄分析表、增值税申报表等材料解析为
结构化字典，供 evidence.py 登记到 normalized/ 目录，再由 workpaper_writer.py
读取并填入相关底稿。

每个解析器返回：
    {
      "kind": "payroll" | "bank_statement" | "fixed_assets" | "aging" | "vat_return",
      "source_file": str,
      "data": { ... }   # 具体字段见各函数文档
    }
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pandas as pd


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def parse_material(path: Path) -> dict[str, Any] | None:
    """自动判断材料类型并解析，返回结构化数据，无法识别时返回 None。"""
    name = path.name.lower()
    if any(kw in name for kw in ("工资", "薪酬", "薪资", "payroll")):
        return parse_payroll(path)
    if any(kw in name for kw in ("对账单", "银行", "bank")):
        return parse_bank_statement(path)
    if any(kw in name for kw in ("固定资产", "fixed_asset")):
        return parse_fixed_assets(path)
    if any(kw in name for kw in ("账龄", "aging")):
        return parse_aging(path)
    if any(kw in name for kw in ("增值税", "申报表", "vat")):
        return parse_vat_return(path)
    return None


# ---------------------------------------------------------------------------
# 工资表解析
# ---------------------------------------------------------------------------

def parse_payroll(path: Path) -> dict[str, Any]:
    """解析工资表 Excel，提取薪酬合计、社保、公积金。

    Returns:
        {
          "kind": "payroll",
          "source_file": ...,
          "data": {
            "total_salary": float,        # 应发合计
            "net_salary": float,          # 实发合计
            "social_security_employee": float,
            "social_security_employer": float,
            "housing_fund_employee": float,
            "housing_fund_employer": float,
            "employee_count": int,
          }
        }
    """
    result: dict[str, Any] = {"total_salary": None, "net_salary": None,
                               "social_security_employee": None, "social_security_employer": None,
                               "housing_fund_employee": None, "housing_fund_employer": None,
                               "employee_count": 0}
    try:
        sheets = _read_all_sheets(path)
    except Exception:
        return _wrap("payroll", path, result)

    for df in sheets.values():
        df = _normalize_headers(df)
        # 寻找合计行
        total_row = _find_total_row(df)
        if total_row is None:
            continue

        result["employee_count"] = max(result["employee_count"], max(0, len(df) - 2))

        # 匹配常见字段名
        _assign_if_none(result, "total_salary",             df, total_row, ("应发合计", "应发工资合计", "应发金额"))
        _assign_if_none(result, "net_salary",               df, total_row, ("实发合计", "实发工资", "实发金额"))
        _assign_if_none(result, "social_security_employee", df, total_row, ("个人社保", "员工社保", "社险个人"))
        _assign_if_none(result, "social_security_employer", df, total_row, ("单位社保", "公司社保", "社险单位"))
        _assign_if_none(result, "housing_fund_employee",    df, total_row, ("个人公积金", "公积金个人"))
        _assign_if_none(result, "housing_fund_employer",    df, total_row, ("单位公积金", "公积金单位"))

    return _wrap("payroll", path, result)


# ---------------------------------------------------------------------------
# 银行对账单解析
# ---------------------------------------------------------------------------

def parse_bank_statement(path: Path) -> dict[str, Any]:
    """解析银行对账单，提取账户、期末余额。

    Returns:
        {
          "kind": "bank_statement",
          "source_file": ...,
          "data": {
            "accounts": [
              {"account_name": str, "account_no": str, "ending_balance": float, "currency": str}
            ]
          }
        }
    """
    accounts: list[dict[str, Any]] = []
    try:
        sheets = _read_all_sheets(path)
    except Exception:
        return _wrap("bank_statement", path, {"accounts": accounts})

    for sheet_name, df in sheets.items():
        df = _normalize_headers(df)
        # Detect ending balance column
        balance_col = _find_col(df, ("期末余额", "结余", "ending_balance", "余额"))
        name_col    = _find_col(df, ("账户名称", "开户名称", "户名", "account_name"))
        no_col      = _find_col(df, ("账号", "账户号码", "卡号", "account_no"))
        ccy_col     = _find_col(df, ("币种", "currency"))

        if balance_col is None:
            continue

        for _, row in df.iterrows():
            balance = _to_float(row.get(balance_col))
            if balance is None:
                continue
            accounts.append({
                "account_name": str(row.get(name_col, sheet_name) or sheet_name),
                "account_no":   str(row.get(no_col, "") or ""),
                "ending_balance": balance,
                "currency":     str(row.get(ccy_col, "RMB") or "RMB"),
            })

    return _wrap("bank_statement", path, {"accounts": accounts})


# ---------------------------------------------------------------------------
# 固定资产明细表解析
# ---------------------------------------------------------------------------

def parse_fixed_assets(path: Path) -> dict[str, Any]:
    """解析固定资产明细表，提取原值合计、累计折旧合计、净值合计。

    Returns:
        {
          "kind": "fixed_assets",
          "source_file": ...,
          "data": {
            "original_cost_total": float,
            "accumulated_depreciation_total": float,
            "net_book_value_total": float,
            "asset_count": int,
          }
        }
    """
    result: dict[str, Any] = {"original_cost_total": None, "accumulated_depreciation_total": None,
                               "net_book_value_total": None, "asset_count": 0}
    try:
        sheets = _read_all_sheets(path)
    except Exception:
        return _wrap("fixed_assets", path, result)

    for df in sheets.values():
        df = _normalize_headers(df)
        total_row = _find_total_row(df)
        if total_row is None:
            result["asset_count"] += max(0, len(df) - 1)
            continue
        result["asset_count"] += max(0, len(df) - 2)
        _assign_if_none(result, "original_cost_total",            df, total_row, ("原值合计", "账面原值", "原始成本", "cost"))
        _assign_if_none(result, "accumulated_depreciation_total", df, total_row, ("累计折旧", "折旧合计", "accumulated_depreciation"))
        _assign_if_none(result, "net_book_value_total",           df, total_row, ("账面净值", "净值合计", "净额", "net_book_value"))

    return _wrap("fixed_assets", path, result)


# ---------------------------------------------------------------------------
# 账龄分析表解析
# ---------------------------------------------------------------------------

def parse_aging(path: Path) -> dict[str, Any]:
    """解析应收/应付账龄分析表，提取各账龄区间金额。

    Returns:
        {
          "kind": "aging",
          "source_file": ...,
          "data": {
            "total": float,
            "within_1yr": float,
            "1_to_2yr": float,
            "2_to_3yr": float,
            "over_3yr": float,
          }
        }
    """
    result: dict[str, Any] = {"total": None, "within_1yr": None, "1_to_2yr": None,
                               "2_to_3yr": None, "over_3yr": None}
    try:
        sheets = _read_all_sheets(path)
    except Exception:
        return _wrap("aging", path, result)

    for df in sheets.values():
        df = _normalize_headers(df)
        total_row = _find_total_row(df)
        if total_row is None:
            continue
        _assign_if_none(result, "total",      df, total_row, ("合计", "total", "总计", "账面余额合计"))
        _assign_if_none(result, "within_1yr", df, total_row, ("1年以内", "一年以内", "0-1年", "within_1yr"))
        _assign_if_none(result, "1_to_2yr",   df, total_row, ("1-2年", "一至两年", "1到2年"))
        _assign_if_none(result, "2_to_3yr",   df, total_row, ("2-3年", "两至三年", "2到3年"))
        _assign_if_none(result, "over_3yr",   df, total_row, ("3年以上", "三年以上", "over_3yr"))

    return _wrap("aging", path, result)


# ---------------------------------------------------------------------------
# 增值税申报表解析
# ---------------------------------------------------------------------------

def parse_vat_return(path: Path) -> dict[str, Any]:
    """解析增值税申报表，提取销售额、应纳税额、期末留抵税额。

    Returns:
        {
          "kind": "vat_return",
          "source_file": ...,
          "data": {
            "taxable_sales": float,        # 含税销售额
            "tax_free_sales": float,       # 免税销售额
            "output_tax": float,           # 销项税额
            "input_tax": float,            # 进项税额
            "tax_payable": float,          # 应纳税额
            "carryover_credit": float,     # 期末留抵税额
          }
        }
    """
    result: dict[str, Any] = {"taxable_sales": None, "tax_free_sales": None, "output_tax": None,
                               "input_tax": None, "tax_payable": None, "carryover_credit": None}
    try:
        sheets = _read_all_sheets(path)
    except Exception:
        return _wrap("vat_return", path, result)

    for df in sheets.values():
        df = _normalize_headers(df)
        # Scan every row for known label→value patterns
        for _, row in df.iterrows():
            row_text = " ".join(str(v) for v in row.values)
            val = _first_numeric(row)
            if val is None:
                continue
            if any(kw in row_text for kw in ("含税销售额", "一般计税", "应税销售额")):
                result.setdefault("taxable_sales", val)
            if any(kw in row_text for kw in ("免税销售额", "免征增值税")):
                result.setdefault("tax_free_sales", val)
            if any(kw in row_text for kw in ("销项税额",)):
                result.setdefault("output_tax", val)
            if any(kw in row_text for kw in ("进项税额",)):
                result.setdefault("input_tax", val)
            if any(kw in row_text for kw in ("应纳税额",)):
                result.setdefault("tax_payable", val)
            if any(kw in row_text for kw in ("留抵税额", "期末留抵")):
                result.setdefault("carryover_credit", val)

    return _wrap("vat_return", path, result)


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _read_all_sheets(path: Path) -> dict[str, pd.DataFrame]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return {path.stem: pd.read_csv(path)}
    if suffix in (".xlsx", ".xlsm", ".xls"):
        return pd.read_excel(path, sheet_name=None)
    return {}


def _normalize_headers(df: pd.DataFrame) -> pd.DataFrame:
    """Scan first 5 rows to find header row, then set it as column names."""
    for i in range(min(5, len(df))):
        row = df.iloc[i]
        if row.notna().sum() >= 3 and any(isinstance(v, str) for v in row):
            df.columns = [str(v).strip() for v in row]
            df = df.iloc[i + 1:].reset_index(drop=True)
            return df
    return df


def _find_total_row(df: pd.DataFrame) -> str | None:
    """Return the index label of the first row whose first non-null column contains '合计' or 'total'."""
    for idx, row in df.iterrows():
        vals = [str(v).strip().lower() for v in row if pd.notna(v)]
        if vals and (vals[0] in ("合计", "total", "汇总", "小计") or
                     any("合计" in v or "total" in v for v in vals[:3])):
            return idx
    return None


def _find_col(df: pd.DataFrame, aliases: tuple[str, ...]) -> str | None:
    for col in df.columns:
        col_s = str(col).strip()
        if any(alias in col_s for alias in aliases):
            return col
    return None


def _assign_if_none(
    result: dict[str, Any],
    key: str,
    df: pd.DataFrame,
    row_idx: Any,
    aliases: tuple[str, ...],
) -> None:
    if result.get(key) is not None:
        return
    col = _find_col(df, aliases)
    if col is None:
        return
    try:
        val = _to_float(df.at[row_idx, col])
        if val is not None:
            result[key] = val
    except (KeyError, TypeError):
        pass


def _to_float(value: Any) -> float | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    try:
        cleaned = re.sub(r"[,，\s]", "", str(value))
        return float(cleaned)
    except (ValueError, TypeError):
        return None


def _first_numeric(row: pd.Series) -> float | None:
    for val in reversed(row.values):  # numeric usually in later columns
        result = _to_float(val)
        if result is not None and abs(result) > 0:
            return result
    return None


def _wrap(kind: str, path: Path, data: dict[str, Any]) -> dict[str, Any]:
    return {"kind": kind, "source_file": str(path), "data": data}
