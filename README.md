# SWYNEX Technologies – Data Analyst Internship
## Task 2: Sales and Margin Analysis

### 1. Project Overview
This project analyses a cleaned retail transaction dataset to calculate net sales, total cost, gross profit, gross margin, and return rates.

The project uses the cleaned output from Task 1. The dataset is fictional practice data and does not represent a real client or business.

### 2. Tools and Technologies
- Python 3.14
- Pandas
- OpenPyXL
- Microsoft Excel
- Visual Studio Code
- CSV and XLSX file formats

### 3. Input Files
- `clean_transactions.csv` – cleaned transaction data from Task 1.
- `retail-sales-raw.csv` – original supplied dataset, retained for reference.
- `analysis-template.xlsx` – supplied workbook template.
- `data-dictionary.csv` – field definitions.
- `kpi-definitions.pdf` – official KPI definitions.
- `learning-guide.pdf` – task guidance.
- `submission-checklist.pdf` – submission requirements.
- `validation-template.csv` – validation reference template.

### 4. Analysis Methodology

The analysis was performed using Python and Pandas.

The following calculations were applied:

**Net Sales**

Quantity × Unit Price, excluding returned transactions.

**Total Cost**

Quantity × Unit Cost, excluding returned transactions.

**Gross Profit**

Net Sales − Total Cost.

**Gross Margin**

(Gross Profit ÷ Net Sales) × 100.

**Return Rate**

(Returned Transactions ÷ Total Valid Transactions) × 100.

Returned transactions were excluded from net sales and cost calculations but included in the return-rate denominator.

### 5. Analysis Results

- Valid transactions analysed: 483
- Returned transactions: 39
- Non-returned transactions: 444
- Total net sales: 699,180.00
- Total cost: 454,517.12
- Total gross profit: 244,662.88
- Overall gross margin: 34.99%

### 6. Key Findings

1. Home was the highest net-sales category, with 190,450.00.
2. March 2026 recorded the highest monthly net sales, with 150,400.00.
3. South recorded the highest regional return rate, at 9.73%.

### 7. Validation and Testing

Three validation cases were performed:

| Test ID | Test Case | Result |
|---|---|---|
| T01 | Normal input | PASS |
| T02 | Missing or empty input | PASS |
| T03 | Constraint violation | PASS |

A synthetic negative-quantity record was used only for the constraint validation test. It was not included in the actual analysis.

### 8. Output Files

The `output` folder contains:

- `sales_margin_analysis.xlsx`
- `detailed_analysis.csv`
- `monthly_summary.csv`
- `category_summary.csv`
- `region_summary.csv`
- `analysis_findings.txt`
- `validation_results.csv`
- `analysis_quality_log.csv`

The Excel workbook contains detailed analysis, monthly summaries, category summaries, regional summaries, validation results, and a quality log.

### 9. How to Run

Install the required Python packages:

```bash
python -m pip install pandas openpyxl
```

Run the analysis:

```bash
python analyze_sales_margins.py
```

The generated reports and workbook are saved in the `output` folder.

### 10. Assumptions and Limitations

- The cleaned Task 1 dataset is used as the analysis input.
- Returned transactions are excluded from net sales and cost.
- All valid transactions are included in the return-rate denominator.
- Gross margin is reported as N/A when net sales are zero.
- No specific currency is assumed because the dataset does not specify one.
- The dataset is fictional practice data.
- The synthetic validation record is isolated from actual analysis results.

### 11. Conclusion

The analysis successfully calculated retail sales and profitability metrics across monthly, category, and regional dimensions. All three validation tests passed, and the results were exported into an Excel workbook and supporting CSV and text reports.
=======
# SWYNEX-Data-Analyst-Task-2
Retail Sales and Margin Analysis – SWYNEX Data Analyst Internship
