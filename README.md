# yakka_to_machine-language

A standalone Excel-to-JSON converter for official Japanese prescription-drug price data published by the Ministry of Health, Labour and Welfare (MHLW).

## Project Background

This project grew out of daily work at a dispensing pharmacy in Japan. Drug prices need to be checked regularly, including when handling prescription changes under dispensing rules. Searching through multiple Excel files is inconvenient, particularly when a computer is not readily available.

Japanese drug prices are revised annually, with additional changes and new listings during the year. This converter organizes the official spreadsheets into structured JSON so the data can be searched and reused in lightweight, locally running software.

The goal is to make primary-source data easier to work with—not to replace the official drug-price list or independently determine reimbursement rules.

## Why This Converter Exists

In Japan, prescription drugs have several kinds of codes, such as the MHLW code, the YJ code, and the receipt-computer code.
The list of MHLW codes is publicly available. 
YJ codes can also be obtained, but in that case, the purpose of use and the place of use must be clearly stated.
Because of this situation,
I decided to work mainly with primary source data published by the Ministry of Health, Labour and Welfare. 
I wanted to prepare a data source that could be processed locally and used as the basis for a standalone workflow.
This repository is for the Excel-to-JSON converter that organizes official spreadsheet data into a format that is easier to handle in software.

## Scope of This Repository

This public repository contains the data converter only.
The app itself is being developed separately in a private repository. 
I chose to keep the application code private for now, while making the converter public because the conversion process itself may still be useful to others who want to work with the official Excel files.

## Data Source Policy

This project uses primary source data published by the Ministry of Health, Labour and Welfare.
Since medical DX is being promoted by the MHLW in Japan, 
I first thought that official data provided by the government would already be organized in a way that would be easier to use.
In reality, I felt there was still room to reorganize the data into a more practical form for day-to-day work.
So this project started from a simple idea: 
if the official data exists, I want to convert it into a form that is easier to reuse and handle.
This converter is not intended to replace official information. 
It is only a small tool to help process official data more easily.

### Official MHLW Source

The converter uses the official drug price list and related data published by the Ministry of Health, Labour and Welfare (MHLW).

The MHLW source page is updated over time as drug price information changes. Therefore, each converter version in this repository identifies its source data by the Excel filenames configured in the script rather than by assuming that the current contents of the MHLW page correspond to that converter version.

Official source:
https://www.mhlw.go.jp/topics/2026/04/tp20260401-01.html

See the Versions section below for the default input set used by each converter version.

## Versions

This repository retains historical standalone converters and now provides an audited December 2026 version.

| Version | Default source dataset | Notes |
| ------- | ---------------------- | ----- |
| v3 | April 1, 2026 | Initial converter |
| v4 | April 1, 2026 | Intermediate revision |
| v5 | April 15, 2026 | April 15 update; `_04` remains April 1 |
| v6.2 | May 20, 2026 | Historical release; `_06` not yet processed |
| **v7.2.2.1** | **December 4, 2026** | **Current recommended version.** Three-layer family model, audited supplemental `_06` mapping, `app_runtime.json` for the SwiftUI app |

The December converter uses the December 4 `_01`, `_02`, `_03`, `_05` and `_06` files; `_04` remains the April 1 file. It also uses the 2026 `kiso` file and the configured general-name prescribing masters. The corresponding build identifier is `2026-12-04-v7.2.2.1-standalone`.

Historical scripts are retained unchanged for reproducibility. `mhlw_price_converter_v7_2_2_1_standalone.py` is the recommended script for the December dataset.

## Requirements

- Python 3
- pandas
- openpyxl

Install dependencies with:

```bash
pip install -r requirements.txt
```

## Usage

Place the official Excel files required by the selected converter in the input directory. The script includes the default December 4, 2026 filenames and the reviewed dosage-form dictionary.

```bash
python3 -m pip install -r requirements.txt
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output
```

For a smaller set of output artifacts, including `master_bundle.json` and `app_runtime.json`:

```bash
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output --bundle-only
```

For release workflows, reject data whose human review has not passed:

```bash
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output --require-human-audit-passed
```

To override source filenames or supply a reviewed audit record, use `--config input_files.json` and `--human-audit human_audit.json`, respectively. See the source file's opening documentation for the configuration schema. **Changing input data is not equivalent to approving a new mapping or updating the fixed build ID.**

### Outputs

The converter generates an app-facing `app_runtime.json` plus the normalized `master_bundle.json`, a human-audit report, a join report and (unless `--bundle-only` is supplied) individual tables such as `price_items.json`, `brand_items.json`, `flags.json`, `price_families.json`, `family_memberships.json`, `display_families.json` and `addon_exclusion_maps.json`.

These are **generated artifacts**, not version-controlled source Excel files. The `output/` directory and source `*.xlsx` files are intentionally excluded by `.gitignore`.

### Supply availability data

`app_runtime.json` contains drug-price and family information; it **does not** itself contain manufacturer-specific shipment status. `supply_runtime.json` is produced by a separate supply-status conversion and reconciliation process. It must use the same master build and must not infer the shipment status of one brand from another brand sharing a unified price code.

## Known Limitations

- `receipt_code_maps.json` cannot be populated with reliable receipt-computer codes without a validated authoritative input.
- Human-reviewed supplemental brand mappings are specific to the source snapshot and mapping fingerprint. A new `_06` workbook must be reviewed again rather than silently approved.
- The v7.2.2.1 source currently embeds a **fixed** `BUILD_ID` for the December 4, 2026 dataset. Using `--config` with another month's Excel files does **not** automatically produce a new build identifier. Change the build metadata and revalidate dependent outputs before publishing another date's dataset.
- `supply_runtime.json` is not generated by the price converter. Manufacturer-specific supply data requires a separate converter, authoritative matching and a compatible master build.
- The converter and its outputs are aids for data processing, not substitutes for the official MHLW source or manufacturer supply notices.
