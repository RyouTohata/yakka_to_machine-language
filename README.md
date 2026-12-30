# yakka_to_machine-language

These tools turn Japanese drug price and supply status Excel files into JSON.
The files come from the Ministry of Health, Labour and Welfare (MHLW) in Japan.

## Why I Made This Tool

I am a pharmacist working at a dispensing pharmacy in Japan.
I often need to check drug prices, sometimes when a prescription is changed.

The MHLW Excel files are useful, but finding what I need can take time.
I wanted to check the data more easily on my iPhone.
So I wrote this converter.

Drug prices change every year. New drugs are also added during the year.
I want to keep the data up to date without doing too much work by hand.

This tool makes the data easier to use. The MHLW files are still the official source.

## What Is Here

This repository has two Excel-to-JSON converters:

- **Drug prices:** `mhlw_price_converter_v7_2_2_1_standalone.py`
- **Supply status:** `supply_status_converter_v1_3_2_standalone.py`

My iPhone app is in a separate private repository.

I made the tool for my own work, but I hope it may be useful to other people who use the MHLW Excel files.

In Japan, there are several kinds of drug codes, such as MHLW codes, YJ codes, and receipt-computer codes.
The drug price converter mainly uses MHLW drug price codes. It does not add a separate YJ code list.
The supply converter reads the codes given in the public supply status Excel file.

## Where I Get the Data

I use drug price lists and other Excel files from the MHLW website:

https://www.mhlw.go.jp/topics/2026/04/tp20260401-01.html

The MHLW supply status Excel files are available here:

https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/kouhatu-iyaku/04_00003.html

These files may change over time.
For this reason, each converter version has its own input file names.
Please check the file names in the script before running it.

The Excel files are not kept in this repository.

## Drug Price Converter Versions

Older versions are kept here to show how the drug price converter has changed.

| Version | Source data | Notes |
| ------- | ----------- | ----- |
| v3 | April 1, 2026 | First version |
| v4 | April 1, 2026 | Updated version using the same April 1 files |
| v5 | April 15, 2026 | April 15 update; `_04` still uses the April 1 file |
| v6.2 | May 20, 2026 | May 20 update; `_06` is listed but not used |
| **v7.2.2.1** | **December 4, 2026** | **Current version.** Three-layer family model, checked `_06` brand mapping, and `app_runtime.json` for the SwiftUI app |

For v7.2.2.1, the `_01`, `_02`, `_03`, `_05`, and `_06` files are from December 4, 2026.
The `_04` file is from April 1, 2026.

The converter also uses the 2026 `kiso` file and general-name prescribing master files.
Their names are set in the script.

Build ID: `2026-12-04-v7.2.2.1-standalone`

For the December data, use `mhlw_price_converter_v7_2_2_1_standalone.py`.
Older scripts are kept as they were.

## Requirements

You need Python 3 and these Python packages:

- pandas
- openpyxl

Install them with:

```bash
python3 -m pip install -r requirements.txt
```

## Drug Price Converter Usage

Download the Excel files needed for the version you want to run.
Put them in one folder. The script looks for its default file names in that folder.

For v7.2.2.1, run:

```bash
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output
```

The JSON files will be written to the `output` folder.

To make only the main bundle, the app data, and the reports:

```bash
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output --bundle-only
```

To stop the run if the human review has not passed:

```bash
python3 mhlw_price_converter_v7_2_2_1_standalone.py --input-dir . --output-dir output --require-human-audit-passed
```

You can use `--config input_files.json` to set other input file names.
You can also use `--human-audit human_audit.json` to give the script a review file.
The script has built-in settings for the December input files and a dosage-form dictionary.

**Changing the input files does not change the build ID or approve new mappings.**
Check both before making new app data.

## Drug Price Output Files

The drug price converter writes JSON files to the `output/` folder.
You can choose another folder with `--output-dir`.

### Main Files

These four files are made every time, even with `--bundle-only`.

| File | What it is for |
| ---- | -------------- |
| `master_bundle.json` | The full set of data in one file. It has drug prices, brand names, name groups, links between the groups, flags, and reports. Use it when you need to check or work with all the data. |
| `app_runtime.json` | Data made for the iPhone app. It has the drug names, groups, prices, and other fields the app needs for search and display. It is smaller than the full bundle. |
| `human_audit.json` | A record of the review of drug-name mappings. Check its status before using new mappings. A file being made does not mean the review has passed. |
| `join_report.json` | A report from putting the Excel data together. It has counts and checks that can help find missing links or other data problems. |

For the iPhone app, use `app_runtime.json`.
Keep `master_bundle.json` and the reports for checks and later work.
The app file does **not** include the supply status of each brand.

### Other Files

Without `--bundle-only`, the converter also writes these files.
They hold separate parts of the data in `master_bundle.json`.

| File | What it contains |
| ---- | ---------------- |
| `price_items.json` | Drug price records from the MHLW data, grouped by price code. |
| `brand_items.json` | Individual brand records, with their drug names and makers. |
| `receipt_code_maps.json` | Links to receipt-computer codes. This is empty for now because no checked source has been added. |
| `generic_name_maps.json` | Links between drug price records and general names. |
| `generic_master_items.json` | Names from the general-name prescribing master. |
| `bio_generic_master_items.json` | Names from the bio general-name prescribing master. |
| `generic_master_deleted_items.json` | Names listed as deleted in the general-name master data. |
| `generic_family_registry.json` | The list used to keep track of general-name groups. |
| `price_families.json` | Groups of drug price records. |
| `family_memberships.json` | Links between price records and general-name groups. |
| `display_families.json` | The groups used when showing drugs in the app. |
| `flags.json` | Marks and other data used to show drug properties. |
| `addon_exclusion_items.json` | Records read from the `_06` Excel file, kept as their own data. |
| `addon_exclusion_maps.json` | Links between the `_06` records and drug price records. Unclear links are not treated as certain. |

The `output/` folder is not kept in Git.
The source Excel files are also left out by `.gitignore`.

## Supply Status Converter

`supply_status_converter_v1_3_2_standalone.py` reads the MHLW supply status Excel file and makes `supply_runtime.json` for the iPhone app.

It needs the `master_bundle.json` and `app_runtime.json` files from the same drug price build.
It does not change the drug price data.

Some brands share one drug price code, but they may have different supply status.
The converter keeps supply status for each brand when a safe match can be made.
It does not give an individual price to a brand found only in the supply list.

See **[Supply Status Converter](SUPPLY_CONVERTER.md)** for the commands, output files, and checks.

## Known Limitations

- `receipt_code_maps.json` is empty because a checked source for receipt-computer codes has not been added.
- The extra brand mappings from `_06` have been checked for the December data. New `_06` files need a new review.
- The build ID in v7.2.2.1 is fixed for the December 4, 2026 data. Using `--config` with newer Excel files does not update it. The build ID and linked output files need to be checked before a new release.
- The drug price converter does not make `supply_runtime.json`. Use the separate supply status converter and check that both sets of data match.
- Please check the MHLW source when you need official drug price information.
