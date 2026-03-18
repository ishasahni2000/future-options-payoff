"""
Core options payoff calculation and Excel export logic.
"""
import pandas as pd
import numpy as np
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# -----------------------------
# Helpers
# -----------------------------

def clean_columns(df):
    df.columns = [c.strip() for c in df.columns]
    return df


def normalize_option_type(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().upper()
    if s in ["CE", "CALL", "C"]:
        return "CE"
    if s in ["PE", "PUT", "P"]:
        return "PE"
    return s


def normalize_expiry(val):
    if pd.isna(val):
        return "UNKNOWN"
    s = str(val).strip()
    if not s:
        return "UNKNOWN"
    return s.replace("/", "-").replace("\\", "-")


def safe_sheet_name(name):
    invalid = ['\\', '/', '*', '?', ':', '[', ']']
    for ch in invalid:
        name = name.replace(ch, "-")
    return name[:31]


def generate_spot_prices(nifty, left=700, right=600, step=100, count=14):
    start = nifty - left
    spots = [start + i * step for i in range(count)]
    return spots


# -----------------------------
# Read & filter source CSV
# -----------------------------

def load_positions(csv_file):
    df = pd.read_csv(csv_file)
    df = clean_columns(df)
    required = [
        "Client", "Symbol", "Instrument Type", "Ser/Exp",
        "Strike Price", "Option Type", "Net Qty", "Net Price",
    ]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df["Client"] = df["Client"].astype(str).str.strip()
    df["Symbol"] = df["Symbol"].astype(str).str.strip().str.upper()
    df["Instrument Type"] = df["Instrument Type"].astype(str).str.strip().str.upper()
    df["Option Type"] = df["Option Type"].apply(normalize_option_type)
    df["Ser/Exp"] = df["Ser/Exp"].apply(normalize_expiry)

    for col in ["Strike Price", "Net Qty", "Net Price"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df.dropna(subset=["Strike Price", "Net Qty", "Net Price"])
    return df


def filter_positions(df, client=None, symbol=None):
    out = df.copy()
    out = out[out["Instrument Type"].str.contains("OPT", na=False)]
    out = out[out["Option Type"].isin(["CE", "PE"])]
    if client:
        out = out[out["Client"].str.upper() == client.strip().upper()]
    if symbol:
        out = out[out["Symbol"].str.upper() == symbol.strip().upper()]
    if out.empty:
        raise ValueError("No rows left after filtering. Check your Client/Symbol filters.")
    return out


def get_available_clients(df):
    """Return sorted list of unique clients in the CSV."""
    return sorted(df["Client"].dropna().unique().tolist())


def get_available_symbols(df):
    """Return sorted list of unique symbols (options only) in the CSV."""
    opts = df[df["Instrument Type"].str.contains("OPT", na=False)]
    return sorted(opts["Symbol"].dropna().unique().tolist())


# -----------------------------
# Payoff logic
# -----------------------------

def calculate_option_payoff(option_type, strike, net_qty, premium, spot):
    intrinsic = 0
    if option_type == "CE":
        intrinsic = max(spot - strike, 0)
    elif option_type == "PE":
        intrinsic = max(strike - spot, 0)
    qty = abs(net_qty)
    if net_qty < 0:
        pnl_per_unit = premium - intrinsic
    else:
        pnl_per_unit = intrinsic - premium
    return round(pnl_per_unit * qty, 2)


# -----------------------------
# Build Calls / Puts table
# -----------------------------

def build_option_table(df_subset, spot_prices):
    if df_subset.empty:
        base_cols = ["Strike Price", "QTY", "Premium"] + [str(s) for s in spot_prices]
        return pd.DataFrame(columns=base_cols)

    rows = []
    df_subset = df_subset.sort_values(by=["Strike Price", "Net Qty"], ascending=[True, False])
    for _, row in df_subset.iterrows():
        strike = float(row["Strike Price"])
        qty = int(row["Net Qty"])
        premium = float(row["Net Price"])
        option_type = row["Option Type"]
        row_data = {
            "Strike Price": int(strike) if strike == int(strike) else strike,
            "QTY": qty,
            "Premium": premium,
        }
        for spot in spot_prices:
            pnl = calculate_option_payoff(option_type, strike, qty, premium, spot)
            row_data[str(spot)] = pnl
        rows.append(row_data)

    table = pd.DataFrame(rows)
    total_row = {"Strike Price": "TOTAL", "QTY": "", "Premium": ""}
    for spot in spot_prices:
        total_row[str(spot)] = round(table[str(spot)].sum(), 2)
    table = pd.concat([table, pd.DataFrame([total_row])], ignore_index=True)
    return table


# -----------------------------
# Summary table
# -----------------------------

def build_summary(calls_table, puts_table, spot_prices):
    call_totals = []
    put_totals = []
    for spot in spot_prices:
        col = str(spot)
        call_total = 0
        put_total = 0
        if not calls_table.empty and col in calls_table.columns:
            numeric_calls = pd.to_numeric(calls_table[col], errors="coerce")
            if len(numeric_calls) > 1:
                call_total = numeric_calls.iloc[:-1].sum()
            else:
                call_total = numeric_calls.sum()
        if not puts_table.empty and col in puts_table.columns:
            numeric_puts = pd.to_numeric(puts_table[col], errors="coerce")
            if len(numeric_puts) > 1:
                put_total = numeric_puts.iloc[:-1].sum()
            else:
                put_total = numeric_puts.sum()
        call_totals.append(round(call_total, 2))
        put_totals.append(round(put_total, 2))

    net_totals = [round(c + p, 2) for c, p in zip(call_totals, put_totals)]
    summary = pd.DataFrame(
        [
            ["Call Total"] + call_totals,
            ["Put Total"] + put_totals,
            ["Net Total"] + net_totals,
        ],
        columns=["Metric"] + [str(s) for s in spot_prices],
    )
    return summary


# -----------------------------
# Excel styling
# -----------------------------

def style_table(ws, start_row, start_col, df, title=None):
    thin = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    header_fill = PatternFill("solid", fgColor="4F81BD")
    header_font = Font(color="FFFFFF", bold=True)
    title_fill = PatternFill("solid", fgColor="D9EAD3")
    total_fill = PatternFill("solid", fgColor="FFF2CC")
    pos_fill = PatternFill("solid", fgColor="C6EFCE")
    neg_fill = PatternFill("solid", fgColor="F4CCCC")

    current_row = start_row
    if title:
        ws.cell(row=current_row, column=start_col, value=title)
        ws.cell(row=current_row, column=start_col).font = Font(bold=True, size=13)
        ws.cell(row=current_row, column=start_col).fill = title_fill
        current_row += 1

    for j, col_name in enumerate(df.columns, start=start_col):
        cell = ws.cell(row=current_row, column=j, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

    for i, row in enumerate(df.itertuples(index=False), start=current_row + 1):
        is_total_row = str(row[0]).strip().upper() == "TOTAL"
        for j, value in enumerate(row, start=start_col):
            cell = ws.cell(row=i, column=j, value=value)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if is_total_row:
                cell.fill = total_fill
            if j >= start_col + 3 and isinstance(value, (int, float)):
                if value > 0:
                    cell.fill = pos_fill
                elif value < 0:
                    cell.fill = neg_fill

    return current_row + len(df) + 1


def style_summary(ws, start_row, start_col, df, title=None):
    thin = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    header_fill = PatternFill("solid", fgColor="4F81BD")
    header_font = Font(color="FFFFFF", bold=True)
    title_fill = PatternFill("solid", fgColor="D9EAD3")
    pos_fill = PatternFill("solid", fgColor="C6EFCE")
    neg_fill = PatternFill("solid", fgColor="F4CCCC")

    current_row = start_row
    if title:
        ws.cell(row=current_row, column=start_col, value=title)
        ws.cell(row=current_row, column=start_col).font = Font(bold=True, size=13)
        ws.cell(row=current_row, column=start_col).fill = title_fill
        current_row += 1

    for j, col_name in enumerate(df.columns, start=start_col):
        cell = ws.cell(row=current_row, column=j, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin

    for i, row in enumerate(df.itertuples(index=False), start=current_row + 1):
        metric_name = str(row[0]).strip().upper()
        for j, value in enumerate(row, start=start_col):
            cell = ws.cell(row=i, column=j, value=value)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if metric_name == "NET TOTAL" and j > start_col and isinstance(value, (int, float)):
                if value > 0:
                    cell.fill = pos_fill
                elif value < 0:
                    cell.fill = neg_fill

    return current_row + len(df) + 1


def auto_fit_columns(ws):
    for col_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                val = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(val))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_length + 2, 18)


# -----------------------------
# Main export — returns BytesIO
# -----------------------------

def generate_excel(df, nifty):
    """Run the full payoff analysis and return an in-memory Excel file."""
    spot_prices = generate_spot_prices(nifty)
    expiries = list(df["Ser/Exp"].dropna().unique())

    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    for expiry in expiries:
        expiry_df = df[df["Ser/Exp"] == expiry].copy()
        calls_df = expiry_df[expiry_df["Option Type"] == "CE"].copy()
        puts_df = expiry_df[expiry_df["Option Type"] == "PE"].copy()

        calls_table = build_option_table(calls_df, spot_prices)
        puts_table = build_option_table(puts_df, spot_prices)
        summary_table = build_summary(calls_table, puts_table, spot_prices)

        ws = wb.create_sheet(title=safe_sheet_name(expiry))
        row_ptr = 1
        row_ptr = style_table(ws, row_ptr, 1, calls_table, title=f"CALLS - {expiry}")
        row_ptr += 2
        row_ptr = style_table(ws, row_ptr, 1, puts_table, title=f"PUTS - {expiry}")
        row_ptr += 2
        style_summary(ws, row_ptr, 3, summary_table, title=f"SUMMARY - {expiry}")
        auto_fit_columns(ws)
        ws.freeze_panes = "A2"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, expiries
