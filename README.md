# yakka_to_machine-language

This program converts Excel files of Japanese drug prices published by the Ministry of Health, Labour and Welfare (MHLW) into JSON.

## Project Background

I am a pharmacist working at a dispensing pharmacy in Japan.

I often need to check drug prices at work. Sometimes I need to check the price when a prescription is changed. The official Excel files are useful, but it takes time to find what I need.

Drug prices change every year. New drugs are also added during the year.

I wanted to check drug prices more easily on my iPhone. So I made this small converter. It changes the official Excel files into JSON files that I can use in my app.

This program only makes the data easier to use. It does not replace the official information.

## Why I Made This Tool

In Japan, one drug can have more than one code.
There are MHLW codes, YJ codes, and receipt-computer codes.

The MHLW code list is open to everyone.
I can also get YJ code data, but I need to say why and where I will use it.

So I chose to work with the Excel files from the MHLW.
I can get the files and work with them on my own Mac.

This tool makes JSON files from the Excel files.
I can then use the data in my app.

## What Is Here

This repository has only the Excel-to-JSON tool.
It does not have my iPhone app.

I keep the app code in another private repository for now.
But I want to share this tool.
It may help other people who use the MHLW Excel files.

## Where I Get the Data

I use Excel files from the Ministry of Health, Labour and Welfare (MHLW).
These are the official files.

Japan is trying to use more digital tools in health care.
So I thought the government data would be easy to use.
But the Excel files were not as easy to use as I had hoped.

I wanted to use the data in my daily work.
So I made this tool to turn the Excel files into JSON.

The official files are still the source.
My JSON files are just for easier use.

### Where the Excel Files Come From

I get the drug price Excel files from the MHLW website.

The MHLW changes these files when drug prices change.
So the files on the website may be different from the ones I used before.

I keep the Excel file names in each version of this tool.
This helps me know which files I used.

MHLW website:
https://www.mhlw.go.jp/topics/2026/04/tp20260401-01.html

You can see the dates of the files for each version below.

## Versions

I have made several versions of this tool.
I keep the old ones here too.

| Version | Excel file dates | What changed |
| ------- | ---------------- | ------------ |
| v3 | April 1, 2026 | My first version |
| v4 | April 1, 2026 | I changed some parts of v3 |
| v5 | April 15, 2026 | I used the April 15 files. The `_04` file is still from April 1 |
| v6.2 | May 20, 2026 | I used the May 20 files. The `_06` file is listed but not used |
| **v7.2.2.1** | **December 4, 2026** | **The version I now use.** It has three kinds of drug-name groups. I checked the extra brand names from `_06` by hand. It also makes `app_runtime.json` for my SwiftUI app |

For v7.2.2.1, I use the December 4 files `_01`, `_02`, `_03`, `_05`, and `_06`.
The `_04` file is still from April 1, 2026.
I also use the 2026 `kiso` file and the general-name prescribing master files set in the script.

The build ID is `2026-12-04-v7.2.2.1-standalone`.

I keep the old scripts as they were.
This helps me check how the tool has changed.

For the December data, I use `mhlw_price_converter_v7_2_2_1_standalone.py`.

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
