"""
fill_payslip.py
---------------
Reads payment_slip.xlsx and generates one filled payslip_template.xlsx per employee.

Usage:
    python fill_payslip.py --date 31/03/2569

    --date   Payment date in dd/mm/yyyy format (Thai or CE year both accepted).
Default: today's date.

Output:
    One .xlsx file per employee in an  output/  folder, e.g.:
        output/payslip_001_นายณณฐกร รัตนพิเชฐ.xlsx
"""

import argparse
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


# ── helpers ──────────────────────────────────────────────────────────────────

def parse_args():
    parser = argparse.ArgumentParser(description="Fill payslip template from payment_slip.xlsx")
    parser.add_argument("--date", default=None,
                        help="Payment date dd/mm/yyyy (e.g. 31/03/2569). Defaults to today.")
    parser.add_argument("--template", default="payslip_template.xlsx",
                        help="Path to the template file.")
    parser.add_argument("--data", default="payment_slip.xlsx",
                        help="Path to payment_slip.xlsx.")
    parser.add_argument("--out", default="output",
                        help="Output folder (created if missing).")
    return parser.parse_args()


def get_date_parts(date_str: str):
    """Return (dd, mm, yy, yyyy_str) from a dd/mm/yyyy string."""
    dd, mm, yyyy = date_str.split("/")
    yy = yyyy[-2:]          # last 2 digits for the slip number suffix
    return dd, mm, yy, yyyy


def build_slip_number(index: int, dd: str, mm: str, yy: str) -> str:
    """e.g. index=1, dd=31, mm=03, yy=69  →  '0110369'"""
    return f"{int(index):02d}{dd}{mm}{yy}"


def safe_tax_id(raw) -> str:
    """Convert scientific-notation float like 1.9698e+12 → '1969800021418'."""
    try:
        return str(int(float(raw)))
    except (ValueError, TypeError):
        return str(raw)


def safe_account(raw) -> str:
    """Account numbers stored as floats → keep as string with no decimals."""
    try:
        val = float(raw)
        if val == int(val):
            return str(int(val))
        return str(val)
    except (ValueError, TypeError):
        return str(raw)


def fmt_amount(val) -> str:
    """Format numeric amount; negative values keep their sign."""
    try:
        f = float(val)
        if f == int(f):
            return f"{int(f):,}"
        return f"{f:,.2f}"
    except (ValueError, TypeError):
        return str(val)


# ── main ──────────────────────────────────────────────────────────────────────

def fill_template(template_path: str, row: pd.Series, dd: str, mm: str, yy: str, yyyy: str, out_path: str):
    shutil.copy(template_path, out_path)
    wb = load_workbook(out_path)
    ws = wb.active

    index     = int(row["index"])
    fullname  = str(row["fullname"]).strip()
    role      = str(row["role"]).strip()
    address   = str(row["address"]).strip()
    tax_id    = safe_tax_id(row["tax_id"])
    fulltime  = int(float(row["fulltime"]))   # 1 = salary, 0 = hourly
    payment   = str(row["payment"]).strip()
    account   = safe_account(row["account_number"])
    salary    = float(row["salary_amount"])
    ot        = float(row["ot_amount"])
    is_sso    = int(float(row["is_sso"]))     # 1 = WHT label, 0 = SSO label
    sso_amt   = row.get("sso_amount", "")
    wht_amt   = row.get("wht_amount", "")

    slip_no   = build_slip_number(index, dd, mm, yy)

    # I8 : เลขที่ [slip_no]
    ws["I8"] = f"เลขที่ {slip_no}"

    # I9 : วันที่ dd/mm/yyyy
    ws["I9"] = f"วันที่ {dd}/{mm}/{yyyy}"

    # A10 : จ่ายให้  [fullname]
    ws["A10"] = f"จ่ายให้  {fullname}"

    # A11 : ตำแหน่ง : [role]
    ws["A11"] = f"ตำแหน่ง : {role}"

    # A12 : ที่อยู่ [address]
    ws["A12"] = f"ที่อยู่ {address}"

    # A13 : เลขประจำตัวผู้เสียภาษีอากร [tax_id]
    ws["A13"] = f"เลขประจำตัวผู้เสียภาษีอากร {tax_id}"

    # A16 : เงินเดือน (fulltime=1) or เงินค่าแรงรายชม. (fulltime=0)
    ws["A16"] = "เงินเดือน" if fulltime == 1 else "เงินค่าแรงรายชั่วโมง"

    # H16 : salary_amount
    ws["H16"] = salary

    # H17 : ot_amount
    ws["H17"] = ot

    # A18 : หัก ณ ที่จ่าย (is_sso=1) or หักเงินประกันสังคม (is_sso=0)
    ws["A18"] = "หัก ณ ที่จ่าย" if is_sso == 1 else "หักเงินประกันสังคม"

    # H18 : wht_amount (is_sso=1) or sso_amount (is_sso=0)
    if is_sso == 1:
        try:
            ws["H18"] = float(sso_amt)
        except (ValueError, TypeError):
            ws["H18"] = sso_amt
    else:
        try:
            ws["H18"] = float(wht_amt)
        except (ValueError, TypeError):
            ws["H18"] = wht_amt

    # B22 : ธนาคาร : [payment]
    ws["B22"] = f"ธนาคาร : {payment}"

    # B23 : เลขที่บัญชี : [account_number]
    ws["B23"] = f"เลขที่บัญชี : {account}"

    wb.save(out_path)


def main():
    args = parse_args()

    # Resolve date
    if args.date:
        date_str = args.date
    else:
        today = datetime.today()
        # Use Buddhist Era year (+543) to match Thai convention
        be_year = today.year + 543
        date_str = today.strftime(f"%d/%m/{be_year}")

    dd, mm, yy, yyyy = get_date_parts(date_str)

    # Read payment data — keep tax_id and account as string to avoid float issues
    df = pd.read_excel(args.data, dtype={"tax_id": str, "account_number": str})
    # Drop rows with no fullname
    df = df[df["fullname"].notna() & (df["fullname"].astype(str).str.strip() != "")]

    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    for _, row in df.iterrows():
        idx      = int(float(row["index"]))
        fullname = str(row["fullname"]).strip()
        safe_name = fullname.replace("/", "-").replace("\\", "-")
        out_path = str(out_dir / f"payslip_{idx:02d}_{safe_name}.xlsx")

        fill_template(args.template, row, dd, mm, yy, yyyy, out_path)
        print(f"  ✓  {out_path}")

    print(f"\nDone — {len(df)} payslip(s) written to '{args.out}/'")


if __name__ == "__main__":
    main()