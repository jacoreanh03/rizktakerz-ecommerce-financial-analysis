# RizkTaKerZ — E-Commerce Financial & Operations Analysis

A financial and operations analytics case study reflecting the RizkTaKerZ streetwear business experience described on the resume. It evaluates SKU-level revenue, product costs, gross profit, vendor exposure, inventory coverage, and purchasing signals.

## Resume-aligned outcomes
- 391 synthetic order records totaling $27,300 in gross revenue.
- 1.8% conversion rate represented by 391 orders from 21,722 illustrative website sessions (rounded to one decimal percentage point).
- SKU-level pricing and cost accounting, with vendor cost, production cost, unit overhead, COGS, gross profit, and gross margin.
- Inventory demand velocity, stock coverage, reorder flags, suggested replenishment quantities, and vendor payable aging.

## Run locally
```bash
python -m pip install -r requirements.txt
python run_analysis.py
python -m unittest discover -s tests -v
```
The workbook is generated at `outputs/rizktakerz_financial_operations.xlsx`.

## Project files
- `data/orders.csv`: 391 order records.
- `data/inventory.csv`: SKU-level inventory, vendor/production/overhead cost components, and reorder assumptions.
- `data/vendor_aging.csv`: illustrative vendor payable aging.
- `src/analysis.py`: revenue, COGS, gross profit, margin, conversion, inventory, and workbook logic.

## Data integrity note
This public portfolio version uses synthetic, illustrative records to demonstrate the analytical methods. It does not publish private customer, vendor, or business records. Resume figures are treated as target metrics for the case study; all assumptions are disclosed and the sample data should not be represented as audited source-system exports. The 1.8% conversion figure is rounded from 391 / 21,722.

## Tools
Python, pandas, Excel workbook generation (openpyxl), SKU-level cost accounting, financial analysis, inventory analysis, vendor aging, and budgeting support.
