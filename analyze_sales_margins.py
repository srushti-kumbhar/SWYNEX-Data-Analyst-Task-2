
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
INPUT = BASE / "clean_transactions.csv"
TEMPLATE = BASE / "analysis-template.xlsx"
OUTPUT = BASE / "output"

REQUIRED = [
    "order_id", "date", "region", "category",
    "quantity", "unit_price", "unit_cost", "returned",
    "sales_amount"
]


def validate_dataframe(df):
    if df.empty:
        raise ValueError("Input file is empty.")

    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    if df[REQUIRED].isnull().any().any():
        raise ValueError("Missing values found in required columns.")

    if df["order_id"].duplicated().any():
        raise ValueError("Duplicate order IDs found.")

    dates = pd.to_datetime(df["date"], errors="coerce")
    if dates.isna().any():
        raise ValueError("Invalid dates found.")

    for col in ["quantity", "unit_price", "unit_cost", "returned", "sales_amount"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
        if df[col].isna().any():
            raise ValueError(f"Invalid numeric values in {col}.")

    if (df[["quantity", "unit_price", "unit_cost"]] < 0).any().any():
        raise ValueError("Negative quantity or price/cost found.")

    if not df["returned"].isin([0, 1]).all():
        raise ValueError("Returned must contain only 0 or 1.")

    df["date"] = dates
    return df


def calculate_analysis(df, group_columns):
    data = df.copy()
    data["month"] = data["date"].dt.strftime("%Y-%m")

    data["net_sales_row"] = (
        data["quantity"] * data["unit_price"] * (1 - data["returned"])
    )
    data["cost_row"] = (
        data["quantity"] * data["unit_cost"] * (1 - data["returned"])
    )
    data["returned_count"] = data["returned"]

    result = (
        data.groupby(group_columns, dropna=False)
        .agg(
            net_sales=("net_sales_row", "sum"),
            total_cost=("cost_row", "sum"),
            transaction_count=("order_id", "count"),
            returned_count=("returned_count", "sum")
        )
        .reset_index()
    )

    result["gross_profit"] = result["net_sales"] - result["total_cost"]
    result["margin_pct"] = (
        result["gross_profit"] / result["net_sales"]
    ).where(result["net_sales"] != 0)

    result["return_rate"] = (
        result["returned_count"] / result["transaction_count"]
    )

    return result


def write_sheet(workbook, name, dataframe):
    if name in workbook.sheetnames:
        del workbook[name]

    sheet = workbook.create_sheet(name)

    for col_num, column in enumerate(dataframe.columns, 1):
        cell = sheet.cell(row=1, column=col_num, value=column)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="244062")
        cell.alignment = Alignment(horizontal="center")

    for row_num, row in enumerate(dataframe.itertuples(index=False), 2):
        for col_num, value in enumerate(row, 1):
            if pd.isna(value):
                value = None
            sheet.cell(row=row_num, column=col_num, value=value)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_cells in sheet.columns:
        letter = get_column_letter(column_cells[0].column)
        width = max(
            len(str(cell.value or "")) for cell in column_cells
        )
        sheet.column_dimensions[letter].width = min(width + 3, 28)

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if cell.column in [
                i + 1 for i, c in enumerate(dataframe.columns)
                if c in ["net_sales", "total_cost", "gross_profit"]
            ]:
                cell.number_format = '#,##0.00'
            elif dataframe.columns[cell.column - 1] in [
                "margin_pct", "return_rate"
            ]:
                cell.number_format = '0.00%'


def main():
    OUTPUT.mkdir(exist_ok=True)

    if not INPUT.exists():
        raise FileNotFoundError(f"Input file not found: {INPUT}")

    df = pd.read_csv(INPUT)
    df = validate_dataframe(df)

    # Overall transaction calculations
    total_transactions = len(df)
    returned_transactions = int(df["returned"].sum())
    non_returned = df[df["returned"] == 0].copy()

    total_sales = (
        non_returned["quantity"] * non_returned["unit_price"]
    ).sum()
    total_cost = (
        non_returned["quantity"] * non_returned["unit_cost"]
    ).sum()
    total_profit = total_sales - total_cost
    overall_margin = total_profit / total_sales if total_sales else None

    # Required detailed analysis
    detailed = calculate_analysis(
        df, ["month", "region", "category"]
    )
    monthly = calculate_analysis(df, ["month"])
    category = calculate_analysis(df, ["category"])
    regional = calculate_analysis(df, ["region"])

    # Save CSV summaries
    detailed.to_csv(OUTPUT / "detailed_analysis.csv", index=False)
    monthly.to_csv(OUTPUT / "monthly_summary.csv", index=False)
    category.to_csv(OUTPUT / "category_summary.csv", index=False)
    regional.to_csv(OUTPUT / "region_summary.csv", index=False)

    # Reconcile calculated sales against Task 1 sales_amount
    recorded_sales = non_returned["sales_amount"].sum()
    reconciliation_difference = total_sales - recorded_sales

    # Validation cases
    validation_rows = []

    normal_pass = (
        total_transactions == 483
        and returned_transactions == 39
        and len(non_returned) == 444
        and abs(reconciliation_difference) < 0.01
    )
    validation_rows.append({
        "test_id": "T01",
        "test_case": "Normal input",
        "expected": "483 valid rows; 39 returns; 444 non-returns; sales reconcile",
        "observed": (
            f"{total_transactions} rows; {returned_transactions} returns; "
            f"{len(non_returned)} non-returns; difference={reconciliation_difference:.2f}"
        ),
        "pass_fail": "PASS" if normal_pass else "FAIL",
        "evidence": "clean_transactions.csv and analysis_quality_log.csv"
    })

    # Missing and empty input checks
    missing_pass = False
    empty_pass = False

    try:
        validate_dataframe(pd.read_csv(BASE / "file_that_does_not_exist.csv"))
    except (FileNotFoundError, ValueError):
        missing_pass = True

    try:
        validate_dataframe(pd.DataFrame(columns=REQUIRED))
    except ValueError:
        empty_pass = True

    validation_rows.append({
        "test_id": "T02",
        "test_case": "Missing or empty input",
        "expected": "Missing and empty input should be rejected",
        "observed": f"Missing file rejected={missing_pass}; empty data rejected={empty_pass}",
        "pass_fail": "PASS" if missing_pass and empty_pass else "FAIL",
        "evidence": "Input validation checks in analyze_sales_margins.py"
    })

    # Synthetic test only: deliberately invalid negative quantity
    synthetic_invalid = pd.DataFrame([{
        "order_id": "SYNTHETIC-TEST-01",
        "date": "2026-01-01",
        "region": "Test",
        "category": "Test",
        "quantity": -1,
        "unit_price": 10,
        "unit_cost": 5,
        "returned": 0,
        "sales_amount": -10
    }])

    constraint_pass = False
    try:
        validate_dataframe(synthetic_invalid)
    except ValueError:
        constraint_pass = True

    validation_rows.append({
        "test_id": "T03",
        "test_case": "Constraint violation",
        "expected": "Negative quantity should be rejected",
        "observed": "Synthetic negative-quantity row rejected" if constraint_pass else "Invalid row accepted",
        "pass_fail": "PASS" if constraint_pass else "FAIL",
        "evidence": "Synthetic validation test in analyze_sales_margins.py"
    })

    validation = pd.DataFrame(validation_rows)
    validation.to_csv(OUTPUT / "validation_results.csv", index=False)

    # Quality log
    quality = pd.DataFrame([
        ["Valid transactions", total_transactions],
        ["Returned transactions", returned_transactions],
        ["Non-returned transactions", len(non_returned)],
        ["Net sales", round(total_sales, 2)],
        ["Total cost", round(total_cost, 2)],
        ["Gross profit", round(total_profit, 2)],
        ["Gross margin", overall_margin],
        ["Recorded sales_amount total", round(recorded_sales, 2)],
        ["Sales reconciliation difference", round(reconciliation_difference, 2)],
        ["Detailed analysis groups", len(detailed)]
    ], columns=["metric", "value"])
    quality.to_csv(OUTPUT / "analysis_quality_log.csv", index=False)

    # Findings based on calculated results
    highest_category = category.loc[category["net_sales"].idxmax()]
    highest_month = monthly.loc[monthly["net_sales"].idxmax()]
    highest_return_region = regional.loc[regional["return_rate"].idxmax()]

    findings = [
        "TASK 2: SALES AND MARGIN ANALYSIS",
        "",
        f"Valid transactions analysed: {total_transactions}",
        f"Returned transactions: {returned_transactions}",
        f"Non-returned transactions: {len(non_returned)}",
        f"Total net sales: {total_sales:.2f}",
        f"Total cost: {total_cost:.2f}",
        f"Total gross profit: {total_profit:.2f}",
        f"Overall gross margin: {overall_margin:.2%}" if overall_margin is not None else "Overall gross margin: N/A",
        "",
        "KEY FINDINGS",
        f"1. Highest net-sales category: {highest_category['category']} ({highest_category['net_sales']:.2f}).",
        f"2. Highest net-sales month: {highest_month['month']} ({highest_month['net_sales']:.2f}).",
        f"3. Highest return-rate region: {highest_return_region['region']} ({highest_return_region['return_rate']:.2%}).",
        "",
        "ASSUMPTIONS AND LIMITATIONS",
        "- Returned transactions are excluded from net sales and cost.",
        "- All valid transactions, including returns, are included in the return-rate denominator.",
        "- Margin is reported as N/A where net sales are zero.",
        "- Values are in the dataset's supplied units; no currency is assumed.",
        "- The analysis uses the cleaned Task 1 dataset, not the raw input.",
        "- The synthetic row is used only for the constraint validation test."
    ]

    (OUTPUT / "analysis_findings.txt").write_text(
        "\n".join(findings), encoding="utf-8"
    )

    # Create workbook using supplied template
    if TEMPLATE.exists():
        workbook = load_workbook(TEMPLATE)
        sheet = workbook["Template"]

        # Preserve the template headings and write the analysis from row 4
        for row in sheet.iter_rows(min_row=4, max_row=sheet.max_row):
            for cell in row:
                cell.value = None

        template_columns = [
            "month", "region", "category", "net_sales",
            "gross_profit", "margin_pct", "return_rate"
        ]

        for row_num, row in enumerate(
            detailed[template_columns].itertuples(index=False), 4
        ):
            for col_num, value in enumerate(row, 1):
                if pd.isna(value):
                    value = None
                cell = sheet.cell(row=row_num, column=col_num, value=value)
                if col_num in [4, 5]:
                    cell.number_format = '#,##0.00'
                elif col_num in [6, 7]:
                    cell.number_format = '0.00%'

        sheet.freeze_panes = "A4"
        sheet.auto_filter.ref = f"A3:G{max(3, len(detailed) + 3)}"

        write_sheet(workbook, "Monthly Summary", monthly)
        write_sheet(workbook, "Category Summary", category)
        write_sheet(workbook, "Regional Summary", regional)
        write_sheet(workbook, "Validation", validation)
        write_sheet(workbook, "Quality Log", quality)

        workbook.save(OUTPUT / "sales_margin_analysis.xlsx")
    else:
        raise FileNotFoundError("analysis-template.xlsx is missing.")

    print("\nTASK 2 ANALYSIS COMPLETED")
    print(f"Transactions analysed: {total_transactions}")
    print(f"Net sales: {total_sales:.2f}")
    print(f"Gross profit: {total_profit:.2f}")
    print(f"Gross margin: {overall_margin:.2%}" if overall_margin is not None else "Gross margin: N/A")
    print(f"Output folder: {OUTPUT}")
    print("\nValidation results:")
    print(validation[["test_id", "pass_fail"]].to_string(index=False))


if __name__ == "__main__":
    main()
