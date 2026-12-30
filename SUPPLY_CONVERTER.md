# Supply Status Converter

This script turns the MHLW drug supply status Excel file into JSON.
It works with the drug price data made by the converter in this repository.

Script: `supply_status_converter_v1_3_2_standalone.py`  
Version: **1.3.2** (December 20, 2026)

## Data Source

The source is the MHLW list of supply status reports for prescription drugs:

https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/kouhatu-iyaku/04_00003.html

The MHLW updates this list. The example below uses a December 2, 2026 file.
Use the name of the Excel file you downloaded when you run the script.

The source Excel file is not included in this repository.

## Requirements

You need Python 3, pandas, and openpyxl.
You also need `master_bundle.json` and `app_runtime.json` from the **same drug price build**.

Install the Python packages with:

```bash
python3 -m pip install -r requirements.txt
```

## Usage

Put the Excel file in your working folder. Then run:

```bash
python3 supply_status_converter_v1_3_2_standalone.py \
  --supply-file "261202iyakuhinkyoukyu(2).xlsx" \
  --master-bundle output/master_bundle.json \
  --app-runtime output/app_runtime.json \
  --output-dir supply_output
```

Replace the Excel file name and paths with the files you use.
The JSON and report files are written to `supply_output/`.

To stop if the runtime checks fail, add `--require-runtime-qa`.
The `--minimum-supplemental-matched N` option can also stop the run if fewer than `N` supplemental brands are matched.
These checks help with release work, but do not replace a review of new source data.

## How the Data Is Matched

The script keeps the supply status data separate from the drug price master.

- A direct match to a drug price record needs the exact code.
- Extra brand records are checked against the app's supplemental brand data.
- Some individual brands appear in the supply Excel file but not as separate price records. When the evidence is clear, they can be linked to a single unified-name group as `supply_only_brands`.
- An unclear or duplicate match is not treated as a confirmed match.

**A brand found only in the supply file does not get its own drug price from this converter.**

Supply status is kept by brand. A limited shipment for one maker must not be copied to other makers that share a price code.

## Output Files

| File | What it contains |
| ---- | ---------------- |
| `supply_runtime.json` | Supply data for the iPhone app, with links to the drug price data and supply-only brands where safely matched. |
| `supply_runtime_report.json` | Checks and counts for the app data. |
| `supply_status_bundle.json` | The supply items, their links to drug price data, and the join report in one file. |
| `supply_status_items.json` | Rows read from the supply status Excel file. |
| `supply_status_maps.json` | Links between supply rows and drug price records. |
| `supply_status_join_report.json` | Results of the direct code matching and other checks. |
| `supply_supplemental_join_report.json` | Results of matching the app's extra brand records. |
| `supply_only_join_report.json` | Results of matching brands found only in the supply data. |
| `data_manifest.json` | Information about the source files and generated data. |
| `supply_status_audit_report.md` | A report you can read without opening JSON. |
| `supply_status_unmatched_supply.csv` | Supply rows not matched to a drug price record. |
| `supply_status_unmatched_price.csv` | Drug price records without a direct supply match. |
| `supply_status_qa_warnings.csv` | Items that need more checking. |
| `supply_quick_search.html` | A simple local page for searching the supply data. |
| `supply_quick_index.csv` | A flat list for searching or checking in a spreadsheet. |

For the iPhone app, use `supply_runtime.json` together with the matching `app_runtime.json`.
The other files are useful for checking the results.

## Important Notes

This version was prepared for the December 2026 data. New Excel files may have new rows or different columns. Check the reports before using them in the app.

Supply status is a snapshot of the reports given by manufacturers. It does not show stock at a wholesaler or pharmacy, and it does not guarantee that a drug can be ordered now.

The converter does not change `master_bundle.json` or `app_runtime.json`.
