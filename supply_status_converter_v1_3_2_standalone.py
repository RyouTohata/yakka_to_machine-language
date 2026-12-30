#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
supply_status_converter_v1_3_2_standalone.py

医薬品供給状況Excelを、薬価アプリ向けの独立snapshot JSONへ変換し、
薬価 master_bundle.json と「コード文字列完全一致」で監査付きjoinを行う。

設計方針:
- 供給状況Excelは一次資料として supply_status_items に独立保存する。
- 薬価マスタへの対応は supply_status_maps に分離する。
- 薬価マスタへの正式joinは supply側コード == master側 mhlw_code の完全一致のみ。
- 上記の正式joinでは品名・メーカー・成分・規格・区分はQAに使う。
- 1.3.2の供給資料由来銘柄は別枠で、YJのfirst9と唯一の統一名収載親、
  成分・規格・区分の完全正規化一致で関連表示する。個別薬価を推定しない。
- 未収載医薬品で使われる X00001 のような供給表ローカルコードも保持する。
- master_bundle.json 自体は変更しない。供給状況は更新頻度が高いため別snapshotとする。
- 1.2.0: 既存app_runtime.product.idと接続可能なsupply_runtime.jsonを追加出力。
- 1.2.0: 重複YJコード・成分/規格/区分不一致をiPhone公開用から隔離。
- 1.3.1: app_runtime.supplemental_brands を銘柄/メーカー/成分/規格/YJ先頭9桁で独立照合。
- 1.3.1: 自動確定できない銘柄の供給情報を推定しない。薬価マスタは変更しない。
- 1.3.2: supply_only_brandsを追加。統一名収載に内包される銘柄を出荷資料から関連表示。
  供給資料中のYJは独立した薬価収載と同義ではない。

依存:
    pip install pandas openpyxl

基本:
    python3 supply_status_converter_v1_3_2_standalone.py \
      --supply-file "261202iyakuhinkyoukyu(1).xlsx" \
      --master-bundle output/master_bundle.json \
      --app-runtime output/app_runtime.json \
      --output-dir supply_output

master_bundle.json の自動検出:
    1. ./output/master_bundle.json
    2. ./master_bundle.json
    3. カレント直下の master_bundle*.json が1個だけならそれを使用
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timedelta, date
from pathlib import Path
from typing import Any, Optional

import pandas as pd

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None  # type: ignore


SCHEMA_VERSION = "1.0.0"
IOS_RUNTIME_SCHEMA_VERSION = "1.0.0"
CONVERTER_VERSION = "1.3.2"
BUILD_ID = "2026-12-20-supply-v1.3.2"
GENERATOR_NAME = "supply_status_converter_v1_3_2_standalone"

DEFAULT_SHEET = "供給状況一覧表"

COLUMN_PREFIXES = {
    "drug_category": "①薬剤区分",
    "therapeutic_class": "②薬効分類",
    "ingredient": "③成分名",
    "spec": "④規格単位",
    "yj_code": "⑤YJコード",
    "name": "⑥品名",
    "manufacturer": "⑦製造販売業者名",
    "product_class": "⑧製品区分",
    "basic_medicine": "⑨基礎的",
    "supply_security": "⑩（重要）供給確保医薬品",
    "price_listing_date": "⑪薬価収載年月日",
    "shipment_response": "⑫製造販売業者の",
    "shipment_response_updated": "⑬当該品目の⑫の情報を更新した日",
    "restriction_reason": "⑭限定出荷/供給停止の理由",
    "resolution_outlook": "⑮限定出荷の解除見込み",
    "resolution_detail": "⑯限定出荷の解除見込み",
    "shipment_volume": "⑰製造販売業者の",
    "shipment_volume_improvement_time": "⑱製造販売業者の「出荷量」の改善",
    "shipment_volume_improvement_amount": "⑲⑱を任意選択した場合",
    "other_info_updated": "⑳当該品目の⑫以外の情報を更新した日",
    "is_new": "今回掲載時の更新有無",
}

REQUIRED_FIELDS = [
    "drug_category",
    "ingredient",
    "spec",
    "yj_code",
    "name",
    "manufacturer",
    "shipment_response",
    "shipment_volume",
]

CATEGORY_MAP = {
    "1:内用薬": "内用薬",
    "1：内用薬": "内用薬",
    "2:外用薬": "外用薬",
    "2：外用薬": "外用薬",
    "3:注射薬": "注射薬",
    "3：注射薬": "注射薬",
}

PRODUCT_CLASS_MAP = {
    "1:先発品": "先発品",
    "1：先発品": "先発品",
    "2:後発品": "後発品",
    "2：後発品": "後発品",
    "3:準先発品": "準先発品",
    "3：準先発品": "準先発品",
    "4:長期収載品": "長期収載品",
    "4：長期収載品": "長期収載品",
    "5:その他医薬品": "その他医薬品",
    "5：その他医薬品": "その他医薬品",
    "6:未収載医薬品": "未収載医薬品",
    "6：未収載医薬品": "未収載医薬品",
}

SHIPMENT_RESPONSE_MAP = {
    "①通常出荷": "normal",
    "②限定出荷(自社の事情)": "limited_own",
    "②限定出荷（自社の事情）": "limited_own",
    "③限定出荷(他社品の影響)": "limited_other_company",
    "③限定出荷（他社品の影響）": "limited_other_company",
    "④限定出荷(その他)": "limited_other",
    "④限定出荷（その他）": "limited_other",
    "⑤供給停止": "suspended",
}

SHIPMENT_VOLUME_MAP = {
    "A.出荷量通常": "normal",
    "A．出荷量通常": "normal",
    "Aプラス.出荷量増加": "increased",
    "Aプラス．出荷量増加": "increased",
    "B.出荷量減少": "decreased",
    "B．出荷量減少": "decreased",
    "C.出荷停止": "stopped",
    "C．出荷停止": "stopped",
    "D.薬価削除予定": "scheduled_price_deletion",
    "D．薬価削除予定": "scheduled_price_deletion",
}

RESTRICTION_REASON_MAP = {
    "1.需要増": "demand_increase",
    "1．需要増": "demand_increase",
    "2.原材料調達上の問題": "raw_material_procurement",
    "2．原材料調達上の問題": "raw_material_procurement",
    "3.製造トラブル(製造委託を含む)": "manufacturing_trouble",
    "3．製造トラブル（製造委託を含む）": "manufacturing_trouble",
    "4.品質トラブル(製造委託を含む)": "quality_trouble",
    "4．品質トラブル（製造委託を含む）": "quality_trouble",
    "5.行政処分(製造委託を含む)": "administrative_action",
    "5．行政処分（製造委託を含む）": "administrative_action",
    "6.薬価削除": "price_deletion",
    "6．薬価削除": "price_deletion",
    "7.-": "none",
    "7．-": "none",
    "7.-": "none",
    "7．－": "none",
    "8.その他の理由": "other",
    "8．その他の理由": "other",
}

RESOLUTION_OUTLOOK_MAP = {
    "ア.あり": "yes",
    "ア．あり": "yes",
    "イ.なし": "no",
    "イ．なし": "no",
    "ウ.未定": "unknown",
    "ウ．未定": "unknown",
    "エ.-": "not_applicable",
    "エ．-": "not_applicable",
    "エ.－": "not_applicable",
    "エ．－": "not_applicable",
}


def now_iso() -> str:
    if ZoneInfo is not None:
        return datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds")
    return datetime.now().astimezone().isoformat(timespec="seconds")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def raw_text(v: Any) -> Optional[str]:
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except Exception:
        pass
    s = str(v).strip()
    return s or None


def nfkc(v: Any) -> Optional[str]:
    s = raw_text(v)
    if s is None:
        return None
    return unicodedata.normalize("NFKC", s).strip() or None


def compact(v: Any) -> Optional[str]:
    s = nfkc(v)
    if s is None:
        return None
    s = re.sub(r"\s+", "", s)
    return s or None


def normalize_qa_name(v: Any) -> Optional[str]:
    s = compact(v)
    if s is None:
        return None
    # 薬価側で mcg、供給表側で μg となる差をQA上だけ吸収する。
    s = s.replace("μg", "mcg").replace("µg", "mcg")
    # 全角由来のハイフン差を軽く吸収。join条件には使用しない。
    s = s.replace("−", "-").replace("‐", "-").replace("‑", "-").replace("–", "-")
    return s


def normalize_manufacturer(v: Any) -> Optional[str]:
    # 法人格や「(山形)」等は意味を持ち得るため削除しない。
    return compact(v)


def parse_exact_jp_date(v: Any) -> Optional[str]:
    if isinstance(v, (datetime, date)):
        return v.date().isoformat() if isinstance(v, datetime) else v.isoformat()
    s = nfkc(v)
    if not s:
        return None
    if re.fullmatch(r"\d{5}(?:\.0)?", s):
        n = int(float(s))
        if 20000 <= n <= 100000:
            return (datetime(1899, 12, 30) + timedelta(days=n)).date().isoformat()
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})\s+00:00:00", s)
    if m:
        y, mo, d = map(int, m.groups())
        return f"{y:04d}-{mo:02d}-{d:02d}"
    m = re.fullmatch(r"(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        y, mo, d = map(int, m.groups())
        return f"{y:04d}-{mo:02d}-{d:02d}"
    m = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
        return f"{y:04d}-{mo:02d}-{d:02d}"
    return None


def parse_snapshot_date(filename: str) -> Optional[str]:
    m = re.search(r"(?<!\d)(\d{6})(?!\d)", filename)
    if not m:
        return None
    yymmdd = m.group(1)
    yy, mm, dd = int(yymmdd[:2]), int(yymmdd[2:4]), int(yymmdd[4:6])
    year = 2000 + yy
    try:
        datetime(year, mm, dd)
    except ValueError:
        return None
    return f"{year:04d}-{mm:02d}-{dd:02d}"


def strip_number_prefix(v: Any) -> Optional[str]:
    s = nfkc(v)
    if not s:
        return None
    return re.sub(r"^\s*[0-9]+\s*[:：]\s*", "", s).strip() or None


def normalize_category(v: Any) -> Optional[str]:
    s = nfkc(v)
    if not s:
        return None
    return CATEGORY_MAP.get(s, strip_number_prefix(s))


def normalize_product_class(v: Any) -> Optional[str]:
    s = nfkc(v)
    if not s:
        return None
    return PRODUCT_CLASS_MAP.get(s, strip_number_prefix(s))


def normalize_bool_target(v: Any) -> Optional[bool]:
    s = nfkc(v)
    if not s:
        return None
    if s in {"1:対象", "1：対象", "対象"}:
        return True
    if s in {"2:対象外", "2：対象外", "対象外"}:
        return False
    return None


def normalize_supply_security(v: Any) -> Optional[str]:
    s = nfkc(v)
    if not s:
        return None
    if s in {"A", "B", "C"}:
        return s
    return s


def enum_key(v: Any) -> Optional[str]:
    s = nfkc(v)
    if not s:
        return None
    s = re.sub(r"\s+", "", s)
    s = s.replace("−", "-").replace("‐", "-").replace("‑", "-").replace("–", "-").replace("－", "-")
    return s


def normalize_by_map(v: Any, mapping: dict[str, str]) -> Optional[str]:
    target = enum_key(v)
    if not target:
        return None
    for k, normalized in mapping.items():
        if enum_key(k) == target:
            return normalized
    return "unknown"


def code_type(code: Optional[str]) -> str:
    if not code:
        return "missing"
    if re.fullmatch(r"[0-9A-Z]{12}", code):
        return "yj_12char"
    if re.fullmatch(r"X\d+", code):
        return "source_local_unlisted_code"
    return "other"


def find_header_and_columns(path: Path, sheet: str) -> tuple[int, dict[str, str]]:
    preview = pd.read_excel(path, sheet_name=sheet, header=None, nrows=12, dtype=str)
    best_row = None
    best_score = -1
    for i in range(len(preview)):
        vals = [nfkc(v) or "" for v in preview.iloc[i].tolist()]
        score = sum(any(x.startswith(nfkc(prefix) or prefix) for x in vals) for prefix in COLUMN_PREFIXES.values())
        if score > best_score:
            best_score = score
            best_row = i
    if best_row is None or best_score < 8:
        raise ValueError(f"供給状況Excelのヘッダ行を特定できません。best_score={best_score}")

    df0 = pd.read_excel(path, sheet_name=sheet, header=best_row, nrows=0)
    cols = [str(c) for c in df0.columns]
    resolved: dict[str, str] = {}
    for key, prefix in COLUMN_PREFIXES.items():
        matches = [c for c in cols if (nfkc(c) or "").startswith(nfkc(prefix) or prefix)]
        if len(matches) == 1:
            resolved[key] = matches[0]
        elif len(matches) > 1:
            # ⑮と⑯はprefixが似るため、項目番号で先に絞る。
            numbered = [c for c in matches if (nfkc(c) or "").startswith(prefix)]
            resolved[key] = numbered[0]
    # ⑯は⑮prefixに引っかからないよう番号で明示的に再解決
    for key, numprefix in {
        "resolution_outlook": "⑮",
        "resolution_detail": "⑯",
        "shipment_response": "⑫",
        "shipment_response_updated": "⑬",
        "shipment_volume": "⑰",
        "shipment_volume_improvement_time": "⑱",
        "shipment_volume_improvement_amount": "⑲",
        "other_info_updated": "⑳",
    }.items():
        matches = [c for c in cols if (nfkc(c) or "").startswith(numprefix)]
        if len(matches) == 1:
            resolved[key] = matches[0]

    missing = [k for k in REQUIRED_FIELDS if k not in resolved]
    if missing:
        raise ValueError(f"供給状況Excelに必須列がありません: {missing}")
    return best_row, resolved


def detect_supply_file(explicit: Optional[str], input_dir: Path) -> Path:
    if explicit:
        p = Path(explicit)
        if not p.is_absolute():
            p = input_dir / p
        if not p.exists():
            raise FileNotFoundError(f"supply file not found: {p}")
        return p
    candidates = sorted(input_dir.glob("*iyakuhinkyoukyu*.xlsx"))
    if len(candidates) == 1:
        return candidates[0]
    if not candidates:
        raise FileNotFoundError("供給状況Excelが見つかりません。--supply-file を指定してください。")
    raise ValueError(f"供給状況Excel候補が複数あります。--supply-file を指定してください: {[p.name for p in candidates]}")


def detect_master_bundle(explicit: Optional[str], input_dir: Path) -> Path:
    if explicit:
        p = Path(explicit)
        if not p.is_absolute():
            p = input_dir / p
        if not p.exists():
            raise FileNotFoundError(f"master bundle not found: {p}")
        return p
    preferred = [input_dir / "output" / "master_bundle.json", input_dir / "master_bundle.json"]
    for p in preferred:
        if p.exists():
            return p
    candidates = sorted(input_dir.glob("master_bundle*.json"))
    if len(candidates) == 1:
        return candidates[0]
    if not candidates:
        raise FileNotFoundError("master_bundle.json が見つかりません。--master-bundle を指定してください。")
    raise ValueError(f"master_bundle候補が複数あります。--master-bundle を指定してください: {[p.name for p in candidates]}")


def build_item(row: pd.Series, row_no_excel: int, c: dict[str, str], duplicate_codes: set[str]) -> dict[str, Any]:
    get = lambda key: row.get(c[key]) if key in c else None

    yj = compact(get("yj_code"))
    source_name = raw_text(get("name"))
    source_mfr = raw_text(get("manufacturer"))
    source_ingredient = raw_text(get("ingredient"))
    source_spec = raw_text(get("spec"))

    if yj and yj not in duplicate_codes:
        item_id = f"supply:{yj}"
    else:
        sig = "|".join([
            yj or "",
            nfkc(source_name) or "",
            nfkc(source_mfr) or "",
            str(row_no_excel),
        ])
        item_id = f"supply:{yj or 'missing'}:{hashlib.sha1(sig.encode('utf-8')).hexdigest()[:10]}"

    shipment_response_source = raw_text(get("shipment_response"))
    shipment_volume_source = raw_text(get("shipment_volume"))
    reason_source = raw_text(get("restriction_reason"))
    outlook_source = raw_text(get("resolution_outlook"))

    return {
        "supply_status_item_id": item_id,
        "source_row_number": row_no_excel,
        "source_code": yj,
        "code": yj,
        "code_type": code_type(yj),
        "yj_code": yj if code_type(yj) == "yj_12char" else None,
        "source_local_code": yj if code_type(yj) == "source_local_unlisted_code" else None,
        "drug_category_source": raw_text(get("drug_category")),
        "drug_category": normalize_category(get("drug_category")),
        "therapeutic_class": nfkc(get("therapeutic_class")),
        "ingredient": source_ingredient,
        "ingredient_normalized": compact(source_ingredient),
        "spec": source_spec,
        "spec_normalized": compact(source_spec),
        "name": source_name,
        "name_normalized": compact(source_name),
        "manufacturer": source_mfr,
        "manufacturer_normalized": compact(source_mfr),
        "product_class_source": raw_text(get("product_class")),
        "product_class": normalize_product_class(get("product_class")),
        "is_basic_medicine_source": raw_text(get("basic_medicine")),
        "is_basic_medicine": normalize_bool_target(get("basic_medicine")),
        "supply_security_category_source": raw_text(get("supply_security")),
        "supply_security_category": normalize_supply_security(get("supply_security")),
        "price_listing_date_text": raw_text(get("price_listing_date")),
        "price_listing_date": parse_exact_jp_date(get("price_listing_date")),
        "shipment_response_source": shipment_response_source,
        "shipment_response": normalize_by_map(shipment_response_source, SHIPMENT_RESPONSE_MAP),
        "shipment_response_updated_text": raw_text(get("shipment_response_updated")),
        "shipment_response_updated": parse_exact_jp_date(get("shipment_response_updated")),
        "restriction_reason_source": reason_source,
        "restriction_reason": normalize_by_map(reason_source, RESTRICTION_REASON_MAP),
        "resolution_outlook_source": outlook_source,
        "resolution_outlook": normalize_by_map(outlook_source, RESOLUTION_OUTLOOK_MAP),
        "resolution_detail_text": raw_text(get("resolution_detail")),
        "shipment_volume_source": shipment_volume_source,
        "shipment_volume": normalize_by_map(shipment_volume_source, SHIPMENT_VOLUME_MAP),
        "shipment_volume_improvement_time_text": raw_text(get("shipment_volume_improvement_time")),
        "shipment_volume_improvement_amount_text": raw_text(get("shipment_volume_improvement_amount")),
        "other_info_updated_text": raw_text(get("other_info_updated")),
        "other_info_updated": parse_exact_jp_date(get("other_info_updated")),
        "is_new": (nfkc(get("is_new")) or "").lower() == "new",
    }


def category_qa(supply_category: Optional[str], master_category: Optional[str]) -> tuple[str, Optional[str]]:
    if supply_category == master_category:
        return "exact", None
    # 供給状況表には歯科用薬剤区分がなく、歯科品は外用/注射へ分類される。
    if master_category == "歯科用薬剤" and supply_category in {"外用薬", "注射薬"}:
        return "compatible_dental_taxonomy", "供給状況表には歯科用薬剤区分がないため互換扱い"
    return "different", None


def build_map(
    item: dict[str, Any],
    price_by_code: dict[str, dict[str, Any]],
    brands_by_price: dict[str, list[dict[str, Any]]],
) -> dict[str, Any]:
    code = item["code"]
    price = price_by_code.get(code) if item["code_type"] == "yj_12char" else None

    if price is None:
        return {
            "supply_status_map_id": f"smap:{item['supply_status_item_id']}",
            "supply_status_item_id": item["supply_status_item_id"],
            "source_code": code,
            "code": code,
            "mapping_status": "unmatched",
            "mapping_rule": None,
            "mapping_confidence": None,
            "price_item_id": None,
            "price_family_id": None,
            "family_membership_ids": [],
            "display_family_ids": [],
            "brand_item_ids": [],
            "qa": {
                "status": "not_applicable",
                "ingredient_match": None,
                "spec_match": None,
                "name_match": None,
                "manufacturer_match": None,
                "category_match": None,
                "category_note": None,
            },
        }

    brands = brands_by_price.get(price["price_item_id"], [])
    supply_name = normalize_qa_name(item.get("name"))
    supply_mfr = normalize_manufacturer(item.get("manufacturer"))

    ingredient_match = normalize_qa_name(item.get("ingredient")) == normalize_qa_name(price.get("ingredient"))
    spec_match = normalize_qa_name(item.get("spec")) == normalize_qa_name(price.get("spec"))
    name_match = any(normalize_qa_name(b.get("name")) == supply_name for b in brands)
    mfr_match = any(normalize_manufacturer(b.get("manufacturer")) == supply_mfr for b in brands)
    cat_match, cat_note = category_qa(item.get("drug_category"), price.get("category"))

    hard_fail = (not ingredient_match) or (not spec_match) or cat_match == "different"
    warning = (not name_match) or (not mfr_match)
    qa_status = "failed" if hard_fail else ("warning" if warning else "passed")

    display_family_ids: list[str] = []
    # master_bundle v7.1.0では family_membership_ids が PriceItem にある。
    # display_family_id は membership側から拾う。
    # この関数外でmembership indexを注入しないため、map生成後に補完する。
    return {
        "supply_status_map_id": f"smap:{item['supply_status_item_id']}",
        "supply_status_item_id": item["supply_status_item_id"],
        "source_code": code,
        "code": code,
        "mapping_status": "matched",
        "mapping_rule": "exact_supply_code_to_mhlw_code",
        "mapping_confidence": 1.0,
        "price_item_id": price["price_item_id"],
        "price_family_id": price.get("price_family_id"),
        "family_membership_ids": list(price.get("family_membership_ids") or []),
        "display_family_ids": display_family_ids,
        "brand_item_ids": [b.get("brand_item_id") for b in brands if b.get("brand_item_id")],
        "qa": {
            "status": qa_status,
            "ingredient_match": ingredient_match,
            "spec_match": spec_match,
            "name_match": name_match,
            "manufacturer_match": mfr_match,
            "category_match": cat_match,
            "category_note": cat_note,
        },
    }


def dist(items: list[dict[str, Any]], key: str) -> dict[str, int]:
    c = Counter(str(x.get(key)) if x.get(key) is not None else "(null)" for x in items)
    return dict(sorted(c.items(), key=lambda kv: (-kv[1], kv[0])))


def json_dump(path: Path, obj: Any) -> None:
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def csv_dump(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        w.writeheader()
        for row in rows:
            w.writerow(row)


# v1.3.1: Supplemental brands have different IDs from regular brand_items.
# Keep spaces inside drug names significant (e.g. limaprost spellings can denote
# different YJ products), while normalizing Unicode width and μg notation.
def supplemental_name_key(value: Any) -> str:
    result = nfkc(value) or ""
    result = result.replace("μg", "mcg").replace("µg", "mcg")
    return result.strip().casefold()


def supplemental_manufacturer_key(value: Any) -> str:
    result = compact(value) or ""
    result = result.casefold()
    # Explicit display aliases seen in the MHLW inputs; no broad fuzzy matching.
    aliases = {"日新製薬(山形)": "日新製薬"}
    return aliases.get(result, result)


def supplemental_qa_key(value: Any) -> str:
    return (normalize_qa_name(value) or "").casefold()


def detect_app_runtime(explicit: Optional[str], input_dir: Path, master_path: Path) -> Optional[Path]:
    if explicit:
        path = Path(explicit)
        if not path.is_absolute():
            path = input_dir / path
        if not path.is_file():
            raise FileNotFoundError(f"app runtime not found: {path}")
        return path
    # Typical deployment: both JSON files are created by the price converter.
    for path in (
        master_path.parent / "app_runtime.json",
        input_dir / "output" / "app_runtime.json",
        input_dir / "app_runtime.json",
    ):
        if path.is_file():
            return path
    return None


def build_supplemental_supply_links(
    app_runtime: dict[str, Any], master: dict[str, Any],
    supply_items: list[dict[str, Any]], duplicate_codes: set[str],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """One supply YJ row per supplemental product; fail closed on ambiguity."""
    app_meta = app_runtime.get("meta") or {}
    master_meta = master.get("meta") or {}
    if app_meta.get("source_build_id") != master_meta.get("build_id"):
        raise ValueError("app_runtime / master_bundle の build ID が一致しません")
    if str(app_meta.get("converter_version")) != str(master_meta.get("converter_version")):
        raise ValueError("app_runtime / master_bundle の converter version が異なります")
    supply_by_name: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for item in supply_items:
        if item.get("code_type") == "yj_12char":
            supply_by_name[supplemental_name_key(item.get("name"))].append(item)

    results: list[dict[str, Any]] = []
    audit: list[dict[str, Any]] = []
    used_supply_ids: set[str] = set()
    seen_brand_ids: set[str] = set()
    allowed_responses = {"normal", "limited_own", "limited_other_company", "limited_other", "suspended"}

    for family in app_runtime.get("families") or []:
        for brand in family.get("supplemental_brands") or []:
            brand_id = brand.get("id")
            parent = brand.get("price_item_id")
            if not isinstance(brand_id, str) or not brand_id.startswith("supplemental:addon06:"):
                raise ValueError(f"補助銘柄IDが不正: {brand_id!r}")
            if brand_id in seen_brand_ids:
                raise ValueError(f"補助銘柄IDが重複: {brand_id}")
            seen_brand_ids.add(brand_id)
            entry: dict[str, Any] = {
                "supplemental_id": brand_id,
                "name": brand.get("name"),
                "manufacturer": brand.get("manufacturer"),
                "price_item_id": parent,
                "status": "unmatched",
                "reason": None,
                "yj_code": None,
            }
            candidates = supply_by_name.get(supplemental_name_key(brand.get("name")), [])
            mfr = supplemental_manufacturer_key(brand.get("manufacturer"))
            same_mfr = [x for x in candidates if supplemental_manufacturer_key(x.get("manufacturer")) == mfr]
            if len(same_mfr) != 1:
                entry["reason"] = "manufacturer_mismatch" if candidates and not same_mfr else (
                    "ambiguous_name_and_manufacturer" if len(same_mfr) > 1 else "name_not_found"
                )
                entry["candidate_count"] = len(candidates)
                entry["candidate_manufacturers"] = sorted(set(x.get("manufacturer") or "" for x in candidates))
                audit.append(entry)
                continue
            source = same_mfr[0]
            code = source.get("yj_code")
            reasons = []
            if not isinstance(parent, str) or len(parent) != 12 or not isinstance(code,str) or code[:9] != parent[:9]:
                reasons.append("yj_price_family_mismatch")
            if supplemental_qa_key(source.get("ingredient")) != supplemental_qa_key(family.get("ingredient")):
                reasons.append("ingredient_mismatch")
            if supplemental_qa_key(source.get("spec")) != supplemental_qa_key(brand.get("spec")):
                reasons.append("spec_mismatch")
            if code in duplicate_codes:
                reasons.append("duplicate_supply_yj")
            if source.get("shipment_response") not in allowed_responses:
                reasons.append("unknown_shipment_response")
            if source["supply_status_item_id"] in used_supply_ids:
                reasons.append("supply_row_already_linked")
            if reasons:
                entry["reason"] = ",".join(reasons)
                entry["candidate_yj"] = code
                audit.append(entry)
                continue
            used_supply_ids.add(source["supply_status_item_id"])
            entry["status"] = "matched"
            entry["reason"] = "name_manufacturer_spec_ingredient_and_yj_family"
            entry["yj_code"] = code
            audit.append(entry)
            results.append({
                "product_id": brand_id,
                "price_item_id": parent,
                "yj_code": code,
                "shipment_response": source.get("shipment_response"),
                "shipment_response_source": source.get("shipment_response_source"),
                "shipment_volume": source.get("shipment_volume"),
                "shipment_volume_source": source.get("shipment_volume_source"),
                "restriction_reason_source": source.get("restriction_reason_source"),
                "resolution_outlook_source": source.get("resolution_outlook_source"),
                "resolution_detail_text": source.get("resolution_detail_text"),
                "shipment_response_updated": source.get("shipment_response_updated"),
                "other_info_updated": source.get("other_info_updated"),
                "link_type": "supplemental_verified_join",
            })
    report = {
        "schema_version": "1.0.0",
        "source_master_build_id": master_meta.get("build_id"),
        "source_app_runtime_build_id": app_meta.get("source_build_id"),
        "supplemental_total": len(audit),
        "matched": len(results),
        "unmatched": len(audit)-len(results),
        "unmatched_reasons": dict(Counter(x["reason"] for x in audit if x["status"] != "matched")),
        "entries": audit,
        "note": "Names preserve internal whitespace. Price family, ingredient, specification, and manufacturer must agree. No inferred supply status.",
    }
    return results, report


def build_supply_only_brand_links(
    app_runtime: dict[str, Any], master: dict[str, Any],
    supply_items: list[dict[str, Any]], duplicate_codes: set[str],
    supplemental_links: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Expose source-only manufacturer brands under a VERIFIED unified price family.

    A missing individual YJ from the price master is never treated as an
    individually priced medicine.  Display a distinct supply-only record; do
    not copy price, originator/addon attributes or shipping status to a sibling.
    """
    price_by_code = {p.get('mhlw_code'): p for p in master.get('price_items') or []}
    brands_by_price: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for b in master.get('brand_items') or []:
        brands_by_price[b.get('price_item_id')].append(b)
    families_by_first9: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for family in app_runtime.get('families') or []:
        parts = str(family.get('id') or '').split(':')
        if len(parts) >= 3 and parts[0] == 'df' and len(parts[1]) == 9:
            families_by_first9[parts[1]].append(family)
    blank_parent_by_first9: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for p in master.get('price_items') or []:
        bs = brands_by_price.get(p.get('price_item_id')) or []
        if bs and all(not (b.get('manufacturer') or '').strip() for b in bs):
            blank_parent_by_first9[p.get('price_family_id')].append(p)

    matched_supp_codes = {x.get('yj_code') for x in supplemental_links}
    allowed_responses = {'normal','limited_own','limited_other_company','limited_other','suspended'}
    statuses: list[dict[str, Any]] = []
    row_models: list[dict[str, Any]] = []
    exclusions = Counter()
    examples: dict[str, list[str]] = defaultdict(list)
    seen_names: set[tuple[str,str,str,str]] = set()
    for item in supply_items:
        code = item.get('yj_code')
        if item.get('code_type') != 'yj_12char':
            continue
        if code in price_by_code or code in matched_supp_codes:
            continue
        reason = None
        fams = families_by_first9.get(code[:9]) or []
        if code in duplicate_codes:
            reason = 'duplicate_yj'
        elif len(fams) != 1:
            reason = 'ambiguous_or_absent_display_family'
        elif item.get('shipment_response') not in allowed_responses:
            reason = 'unrecognized_status'
        else:
            fam = fams[0]
            f_specs = [spec for spec in fam.get('specs') or [] if supplemental_qa_key(spec)==supplemental_qa_key(item.get('spec'))]
            parents = blank_parent_by_first9.get(code[:9]) or []
            if supplemental_qa_key(item.get('ingredient')) != supplemental_qa_key(fam.get('ingredient')):
                reason = 'ingredient_mismatch'
            elif item.get('drug_category') != fam.get('category'):
                reason = 'category_mismatch'
            elif len(f_specs) != 1:
                reason = 'spec_missing_or_ambiguous'
            elif len(parents) != 1:
                reason = 'no_unique_unified_price_parent'
            else:
                parent = parents[0]
                if (supplemental_qa_key(parent.get('spec')) != supplemental_qa_key(item.get('spec'))
                    or supplemental_qa_key(parent.get('ingredient')) != supplemental_qa_key(item.get('ingredient'))
                    or parent.get('category') != item.get('drug_category')):
                    reason = 'parent_details_mismatch'
                else:
                    unique = (fam['id'], supplemental_name_key(item.get('name')),
                              supplemental_manufacturer_key(item.get('manufacturer')), supplemental_qa_key(item.get('spec')))
                    if unique in seen_names:
                        reason = 'repeated_same_brand_name'
                    elif not item.get('name') or not item.get('manufacturer'):
                        reason = 'missing_identity'
                    else:
                        seen_names.add(unique)
                        new_id = 'supplyonly:' + code
                        row_models.append({
                            'id':new_id, 'family_id':fam['id'], 'price_item_id':parent['price_item_id'],
                            'yj_code':code, 'name':nfkc(item['name']),
                            'manufacturer':nfkc(item['manufacturer']), 'spec':f_specs[0],
                            'product_class':item.get('product_class'),
                        })
                        statuses.append({
                            'product_id':new_id, 'price_item_id':parent['price_item_id'],
                            'yj_code':code,
                            'shipment_response':item.get('shipment_response'),
                            'shipment_response_source':item.get('shipment_response_source'),
                            'shipment_volume':item.get('shipment_volume'),
                            'shipment_volume_source':item.get('shipment_volume_source'),
                            'restriction_reason_source':item.get('restriction_reason_source'),
                            'resolution_outlook_source':item.get('resolution_outlook_source'),
                            'resolution_detail_text':item.get('resolution_detail_text'),
                            'shipment_response_updated':item.get('shipment_response_updated'),
                            'other_info_updated':item.get('other_info_updated'),
                            'link_type':'supply_only_exact_family_spec_ingredient_category',
                        })
        if reason:
            exclusions[reason]+=1
            if len(examples[reason])<6:
                examples[reason].append(str(code)+' '+str(item.get('name')))
    report={
        'schema_version':'1.0.0',
        'source_master_build_id':(master.get('meta') or {}).get('build_id'),
        'matched_count':len(row_models),
        'omitted_counts':dict(sorted(exclusions.items())),
        'omitted_examples':dict(examples),
        'note':('供給情報原本のYJ・規格・成分・区分と唯一の薬価統一収載親コードを照合。'
                '個別薬価、加算区分、薬価収載を証明するデータではない。'),
    }
    return statuses, row_models, report


def write_supply_ios_runtime(
    out_dir: Path,
    master: dict[str, Any],
    report: dict[str, Any],
    items: list[dict[str, Any]],
    maps: list[dict[str, Any]],
    duplicate_codes: set[str],
    *,
    supplemental_links: Optional[list[dict[str, Any]]] = None,
    supply_only_links: Optional[list[dict[str, Any]]] = None,
    supply_only_brands: Optional[list[dict[str, Any]]] = None,
    require_qa: bool = False,
) -> dict[str, Any]:
    """Mobile-only snapshot keyed by existing AppRuntimeProduct.id (brand ID).

    A code alone is not sufficient to publish a potentially conflicting source row.
    Duplicate supply codes and hard QA failures are quarantined.  Absent data
    stays absent, never silently normalized to 'normal'.
    """
    by_id = {item['supply_status_item_id']: item for item in items}
    result: dict[str, dict[str, Any]] = {}
    reasons = Counter()
    for link in maps:
        if link.get('mapping_status') != 'matched':
            continue
        source = by_id[link['supply_status_item_id']]
        code = source.get('code')
        if code in duplicate_codes:
            reasons['duplicate_supply_code'] += 1
            continue
        if link.get('qa', {}).get('status') == 'failed':
            reasons['hard_qa_failure'] += 1
            continue
        if not source.get('shipment_response_source'):
            reasons['missing_status'] += 1
            continue
        products = link.get('brand_item_ids') or []
        if not products:
            reasons['no_brand_item'] += 1
            continue
        for product_id in products:
            if product_id in result:
                # Repeated product mappings are ambiguous; remove them later.
                reasons['repeated_product_id'] += 1
                result[product_id]['_duplicate'] = True
                continue
            result[product_id] = {
                'product_id': product_id,
                'price_item_id': link['price_item_id'],
                'yj_code': code,
                'shipment_response': source.get('shipment_response'),
                'shipment_response_source': source.get('shipment_response_source'),
                'shipment_volume': source.get('shipment_volume'),
                'shipment_volume_source': source.get('shipment_volume_source'),
                'restriction_reason_source': source.get('restriction_reason_source'),
                'resolution_outlook_source': source.get('resolution_outlook_source'),
                'resolution_detail_text': source.get('resolution_detail_text'),
                'shipment_response_updated': source.get('shipment_response_updated'),
                'other_info_updated': source.get('other_info_updated'),
            }
    for key in [k for k,v in result.items() if v.get('_duplicate')]:
        del result[key]
    regular_count = len(result)
    supplemental_count = 0
    for linked in (supplemental_links or []):
        key = linked['product_id']
        if not key.startswith('supplemental:addon06:') or key in result:
            raise ValueError('Duplicate or invalid supplemental ID in supply runtime: ' + key)
        result[key] = linked
        supplemental_count += 1
    supply_only_count = 0
    for linked in supply_only_links or []:
        key = linked['product_id']
        if not key.startswith('supplyonly:') or key in result:
            raise ValueError('Duplicate or invalid supply-only product ID: ' + key)
        result[key] = linked
        supply_only_count += 1
    if supply_only_count != len(supply_only_brands or []):
        raise ValueError('Supply-only brand rows and statuses count differ')
    products = [result[k] for k in sorted(result)]
    snapshot_date = report['meta']['snapshot_date']
    mmeta = master.get('meta') or {}
    runtime = {
        'meta': {
            'schema_version': IOS_RUNTIME_SCHEMA_VERSION,
            'snapshot_date': snapshot_date,
            'generated_at': report['meta']['generated_at'],
            'generator': GENERATOR_NAME,
            'converter_version': CONVERTER_VERSION,
            'source_master_build_id': mmeta.get('build_id'),
            'source_master_schema_version': mmeta.get('schema_version'),
            'source_master_sha256': report['sources']['master_bundle']['sha256'],
            'source_supply_file': report['sources']['supply_file']['filename'],
            'source_supply_sha256': report['sources']['supply_file']['sha256'],
            'item_count': len(products),
            'regular_product_count': regular_count,
            'supplemental_brand_count': supplemental_count,
            'supply_only_brand_count': supply_only_count,
        },
        'items': products,
        'supply_only_brands': sorted(supply_only_brands or [], key=lambda x: x['id']),
    }
    # Runtime must be small and deterministic, with atomic replace.
    target = out_dir / 'supply_runtime.json'
    temp = out_dir / 'supply_runtime.json.tmp'
    temp.write_text(json.dumps(runtime, ensure_ascii=False, allow_nan=False, separators=(',',':')),encoding='utf-8')
    temp.replace(target)
    qa_report = {
        'runtime_schema_version': IOS_RUNTIME_SCHEMA_VERSION,
        'snapshot_date': snapshot_date,
        'included_product_rows': len(products),
        'regular_product_rows': regular_count,
        'supplemental_brand_rows': supplemental_count,
        'supply_only_brand_rows': supply_only_count,
        'held_rows_by_reason': dict(sorted(reasons.items())),
        'missing_shipment_response_normalization_count': sum(x['shipment_response'] == 'unknown' or x['shipment_response'] is None for x in products),
        'missing_shipment_volume_normalization_count': sum(x['shipment_volume'] == 'unknown' or x['shipment_volume'] is None for x in products),
        'runtime_json_bytes': target.stat().st_size,
        'runtime_sha256': sha256_file(target),
        'note': 'Only exact-code matched and non-conflicting brand items are included. No-record is NOT normal.',
    }
    (out_dir/'supply_runtime_report.json').write_text(json.dumps(qa_report,ensure_ascii=False,indent=2),encoding='utf-8')
    if require_qa and (reasons or qa_report['missing_shipment_response_normalization_count']):
        raise ValueError('release gate failed: ' + str(qa_report))
    return qa_report




def write_quick_search_artifacts(
    out_dir: Path,
    items: list[dict[str, Any]],
    maps: list[dict[str, Any]],
    snapshot_date: Optional[str],
) -> dict[str, Any]:
    """Excel/薬価アプリが使えない場面用の全件オフライン検索HTMLとCSV。

    出荷原本に存在する全行（薬価未照合を含む）を検索対象とする。
    ブラウザからネットワーク接続しない完全自己完結型HTML。
    """
    matched = {m.get('supply_status_item_id') for m in maps if m.get('mapping_status') == 'matched'}
    view_rows = []
    csv_rows = []
    for it in items:
        row = {
            'n': it.get('name') or '',
            'm': it.get('manufacturer') or '',
            'g': it.get('ingredient') or '',
            'u': it.get('spec') or '',
            'c': it.get('code') or '',
            'a': it.get('shipment_response') or '',
            's': it.get('shipment_response_source') or '',
            'v': it.get('shipment_volume_source') or '',
            'r': it.get('restriction_reason_source') or '',
            'o': it.get('resolution_outlook_source') or '',
            'd': it.get('resolution_detail_text') or '',
            't': it.get('shipment_response_updated') or '',
            'z': it.get('other_info_updated') or '',
            'cat': it.get('drug_category') or '',
            'list': it.get('product_class') or '',
            'matched': it.get('supply_status_item_id') in matched,
        }
        view_rows.append(row)
        csv_rows.append({
            '品名':row['n'],'メーカー':row['m'],'成分':row['g'],'規格':row['u'],
            '供給表コード':row['c'],'出荷対応':row['s'],'出荷量':row['v'],
            '理由':row['r'],'解消見込み':row['o'],'補足':row['d'],
            '出荷対応更新日':row['t'],'その他更新日':row['z'],
            '薬価照合': '一致' if row['matched'] else '未照合',
        })
    fieldnames = ['品名','メーカー','成分','規格','供給表コード','出荷対応','出荷量',
                  '理由','解消見込み','補足','出荷対応更新日','その他更新日','薬価照合']
    import csv
    csv_target=out_dir/'supply_quick_index.csv'
    with csv_target.open('w',encoding='utf-8-sig',newline='') as f:
        writer=csv.DictWriter(f,fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(csv_rows)
    payload=json.dumps(view_rows,ensure_ascii=False,separators=(',',':')).replace('<','\\u003c').replace('>','\\u003e').replace('&','\\u0026')
    template=r'''<!doctype html>
<html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>医薬品出荷状況・オフライン検索</title>
<style>
:root{font-family:-apple-system,BlinkMacSystemFont,'Hiragino Kaku Gothic ProN','Noto Sans JP',sans-serif;color:#142539;background:#f4f7fb;font-size:15px}
*{box-sizing:border-box}body{margin:0}header{background:#13283f;color:white;padding:20px max(16px,calc((100vw - 980px)/2));}
h1{font-size:1.3rem;margin:0 0 6px}header p{margin:0;color:#d0e0f0;font-size:0.86rem}
main{max-width:980px;margin:0 auto;padding:16px}.bar{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:10px;}
input,select{font:inherit;padding:12px;border:1px solid #cbd5e1;border-radius:8px;background:white;min-width:0}
input{flex:1;min-width:180px}select{min-width:140px}.hint{font-size:0.82rem;color:#485970;line-height:1.6;margin:6px 0 14px}
#count{font-size:.87rem;color:#344960;margin:12px 0}.item{background:white;border:1px solid #dce4ed;border-radius:10px;padding:13px 14px;margin:9px 0;box-shadow:0 2px 5px #122a4011}
.top{display:flex;justify-content:space-between;align-items:flex-start;gap:12px}.name{font-weight:700;line-height:1.55;overflow-wrap:anywhere}.status{font-weight:700;font-size:.79rem;padding:5px 9px;white-space:nowrap;border-radius:7px;background:#e9eef4;color:#51606e}
.normal{background:#e5f4ed;color:#126945}.limited{background:#fff1d9;color:#895609}.suspended{background:#fde8e8;color:#a32226}.meta{color:#53647a;font-size:.81rem;margin-top:5px;overflow-wrap:anywhere}
details{margin-top:9px;border-top:1px solid #eef1f5;padding-top:8px}summary{cursor:pointer;font-size:.83rem;color:#2263a4}dl{display:grid;grid-template-columns:115px 1fr;gap:7px;margin:10px 0 0;font-size:.84rem}
dt{color:#5c6c80}dd{margin:0;overflow-wrap:anywhere}@media(max-width:540px){h1{font-size:1.1rem}dl{grid-template-columns:90px 1fr}.item{padding:11px}}
</style></head><body><header><h1>医薬品出荷状況｜オフライン検索</h1><p>供給情報スナップショット：<strong>__DATE__</strong>　｜　一次資料：厚生労働省公開・医療用医薬品供給状況</p></header>
<main><div class="bar"><input id="query" type="search" autocomplete="off" placeholder="品名・成分名・メーカー・コードで検索" autofocus>
<select id="status"><option value="">出荷状況：すべて</option><option value="normal">通常出荷</option><option value="limited">限定出荷</option><option value="suspended">供給停止</option><option value="other">未分類</option></select>
<select id="category"><option value="">剤形区分：すべて</option><option>内用薬</option><option>外用薬</option><option>注射薬</option></select></div>
<p class="hint">照合できなかった品目も含め、供給状況表の全件を検索します。<strong>製造販売業者の報告に基づく出荷対応</strong>であり、卸在庫・薬局での入手可能性・現時点の供給を保証しません。出荷対応と出荷量は別の指標です。ネット接続は不要です。</p>
<div id="count" aria-live="polite"></div><div id="results"></div></main>
<script id="DATA" type="application/json">__DATA__</script><script>
'use strict';
const rows=JSON.parse(document.getElementById('DATA').textContent);
const $=id=>document.getElementById(id);
const normalize=v=>String(v??'').normalize('NFKC').toLocaleLowerCase('ja').replace(/\s+/g,'');
rows.forEach(r=>r.key=normalize([r.n,r.g,r.m,r.u,r.c].join(' ')));
function make(tag,text,cls){let x=document.createElement(tag);if(text!==undefined)x.textContent=text;if(cls)x.className=cls;return x}
const pairs=[['出荷対応','s'],['出荷量','v'],['理由','r'],['解消見込み','o'],['補足','d'],['出荷対応更新日','t'],['その他更新日','z'],['供給表コード','c'],['薬価マスタ','matched']];
function draw(){
 const q=normalize($('query').value), st=$('status').value, cat=$('category').value;
 let found=0,limited=0,susp=0;const frag=document.createDocumentFragment();
 for(const r of rows){
  if(q&&!r.key.includes(q))continue;
  if(cat&&r.cat!==cat)continue;
  const isLimited=String(r.a).startsWith('limited');
  if(st==='limited'&&!isLimited)continue;
  if(st==='suspended'&&r.a!=='suspended')continue;
  if(st==='normal'&&r.a!=='normal')continue;
  if(st==='other'&&(r.a==='normal'||r.a==='suspended'||isLimited))continue;
  found++;if(isLimited)limited++;if(r.a==='suspended')susp++;
  if(found>250)continue;
  const card=make('article',undefined,'item');const top=make('div',undefined,'top');
  const name=make('div',r.n||'名称なし','name');top.appendChild(name);
  const sty=r.a==='normal'?'normal':r.a==='suspended'?'suspended':isLimited?'limited':'';
  const status=make('span',r.a==='normal'?'通常出荷':r.a==='suspended'?'供給停止':isLimited?'限定出荷':r.s||'情報なし','status '+sty);
  top.appendChild(status);card.appendChild(top);
  card.appendChild(make('div',[r.m,r.u,r.cat].filter(Boolean).join(' ｜ '),'meta'));
  const d=make('details');const sum=make('summary','出荷量・理由・更新日を表示');d.appendChild(sum);const dl=make('dl');
  for(const [label,key] of pairs){const v=key==='matched'?(r.matched?'コード一致':'未照合'):r[key];if(!v)continue;dl.appendChild(make('dt',label));dl.appendChild(make('dd',v))}
  d.appendChild(dl);card.appendChild(d);frag.appendChild(card);
 }
 $('count').textContent=`${found.toLocaleString('ja')}件 ｜ 限定出荷 ${limited.toLocaleString('ja')}件 ｜ 供給停止 ${susp.toLocaleString('ja')}件${found>250?'（先頭250件を表示、キーワードで絞り込んでください）':''}`;
 const target=$('results');target.replaceChildren(frag);
}
$('query').addEventListener('input',draw);$('status').addEventListener('change',draw);$('category').addEventListener('change',draw);draw();
</script></body></html>'''
    template=template.replace('__DATE__',snapshot_date or '不明')
    template=template.replace('__DATA__',payload)
    out=(out_dir/'supply_quick_search.html')
    out.write_text(template,encoding='utf-8')
    return {'rows':len(view_rows),'html_bytes':out.stat().st_size,'csv_bytes':csv_target.stat().st_size}

def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--input-dir", default=".")
    ap.add_argument("--supply-file", default=None)
    ap.add_argument("--master-bundle", default=None)
    ap.add_argument("--app-runtime", default=None, help="同じ薬価ビルドのapp_runtime.json。省略時は自動検出")
    ap.add_argument("--minimum-supplemental-matched", type=int, default=0, help="補助銘柄照合の最低必要件数。未達なら終了コード1")
    ap.add_argument("--output-dir", default="supply_output")
    ap.add_argument("--require-runtime-qa", action="store_true", help="失敗・不明・重複を含む場合はリリース用出力を停止")
    args = ap.parse_args()

    input_dir = Path(args.input_dir).resolve()
    supply_path = detect_supply_file(args.supply_file, input_dir)
    master_path = detect_master_bundle(args.master_bundle, input_dir)
    app_runtime_path = detect_app_runtime(args.app_runtime, input_dir, master_path)

    out_dir = Path(args.output_dir)
    if not out_dir.is_absolute():
        out_dir = input_dir / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    xls = pd.ExcelFile(supply_path)
    sheet = DEFAULT_SHEET if DEFAULT_SHEET in xls.sheet_names else xls.sheet_names[0]
    header_row0, columns = find_header_and_columns(supply_path, sheet)
    df = pd.read_excel(supply_path, sheet_name=sheet, header=header_row0, dtype=str)

    # 完全空行を除外
    required_source_cols = [columns[k] for k in REQUIRED_FIELDS if k in columns]
    df = df.dropna(how="all", subset=required_source_cols).reset_index(drop=True)

    normalized_codes = [compact(v) for v in df[columns["yj_code"]].tolist()]
    code_counts = Counter(x for x in normalized_codes if x)
    duplicate_codes = {k for k, v in code_counts.items() if v > 1}

    items: list[dict[str, Any]] = []
    missing_required_rows: list[dict[str, Any]] = []
    for i, row in df.iterrows():
        # Excel row = 1-based; header row0 is 0-based and data starts +2
        excel_row = header_row0 + 2 + i
        item = build_item(row, excel_row, columns, duplicate_codes)
        items.append(item)
        missing = []
        for k in ("code", "ingredient", "spec", "name", "manufacturer", "shipment_response_source", "shipment_volume_source"):
            if item.get(k) in (None, ""):
                missing.append(k)
        if missing:
            missing_required_rows.append({"source_row_number": excel_row, "code": item.get("code"), "missing": missing})

    with master_path.open("r", encoding="utf-8") as f:
        master = json.load(f)

    price_items = master.get("price_items") or []
    master_source_files = (master.get("meta") or {}).get("source_files") or []
    if not any(("20261204" in str(name) or "20261014" in str(name)) for name in master_source_files):
        print("[WARN] 薬価マスタのsource_filesに2026年10月/12月版がありません。版の組合せを確認してください。", file=sys.stderr)
    brand_items = master.get("brand_items") or []
    memberships = master.get("family_memberships") or []

    price_by_code = {str(x.get("mhlw_code")): x for x in price_items if x.get("mhlw_code")}
    brands_by_price: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for b in brand_items:
        if b.get("price_item_id"):
            brands_by_price[str(b["price_item_id"])].append(b)

    membership_by_id = {m.get("family_membership_id"): m for m in memberships if m.get("family_membership_id")}
    display_ids_by_membership: dict[str, list[str]] = defaultdict(list)
    for dfam in master.get("display_families") or []:
        did = dfam.get("display_family_id")
        if not did:
            continue
        for mid in dfam.get("family_membership_ids") or []:
            if did not in display_ids_by_membership[mid]:
                display_ids_by_membership[mid].append(did)

    maps: list[dict[str, Any]] = []
    for item in items:
        m = build_map(item, price_by_code, brands_by_price)
        # v7.1.0のdisplay_families側がfamily_membership_idsを保持するため、そこから逆引きする。
        display_ids: list[str] = []
        for mid in m.get("family_membership_ids") or []:
            for did in display_ids_by_membership.get(mid, []):
                if did not in display_ids:
                    display_ids.append(did)
        m["display_family_ids"] = display_ids
        maps.append(m)

    item_by_id = {x["supply_status_item_id"]: x for x in items}
    matched_maps = [m for m in maps if m["mapping_status"] == "matched"]
    unmatched_maps = [m for m in maps if m["mapping_status"] == "unmatched"]
    matched_price_ids = {m["price_item_id"] for m in matched_maps if m.get("price_item_id")}
    price_without_supply = [p for p in price_items if p.get("price_item_id") not in matched_price_ids]

    qa_counts = Counter(m["qa"]["status"] for m in matched_maps)
    category_qa_counts = Counter(m["qa"]["category_match"] for m in matched_maps)
    name_match_count = sum(1 for m in matched_maps if m["qa"]["name_match"] is True)
    mfr_match_count = sum(1 for m in matched_maps if m["qa"]["manufacturer_match"] is True)
    ing_match_count = sum(1 for m in matched_maps if m["qa"]["ingredient_match"] is True)
    spec_match_count = sum(1 for m in matched_maps if m["qa"]["spec_match"] is True)

    matched_items = [item_by_id[m["supply_status_item_id"]] for m in matched_maps]
    unmatched_items = [item_by_id[m["supply_status_item_id"]] for m in unmatched_maps]

    code_type_counts = Counter(x["code_type"] for x in items)

    report = {
        "meta": {
            "schema_version": SCHEMA_VERSION,
            "generated_at": now_iso(),
            "generator": GENERATOR_NAME,
            "converter_version": CONVERTER_VERSION,
            "build_id": BUILD_ID,
            "snapshot_date": parse_snapshot_date(supply_path.name),
        },
        "sources": {
            "supply_file": {
                "filename": supply_path.name,
                "sha256": sha256_file(supply_path),
                "size_bytes": supply_path.stat().st_size,
                "sheet": sheet,
                "header_row_excel": header_row0 + 1,
                "row_count": len(items),
            },
            "master_bundle": {
                "filename": master_path.name,
                "sha256": sha256_file(master_path),
                "schema_version": (master.get("meta") or {}).get("schema_version"),
                "converter_version": (master.get("meta") or {}).get("converter_version"),
                "build_id": (master.get("meta") or {}).get("build_id"),
                "price_item_count": len(price_items),
                "brand_item_count": len(brand_items),
            },
        },
        "counts": {
            "supply_rows": len(items),
            "unique_supply_codes": len(code_counts),
            "duplicate_supply_code_count": len(duplicate_codes),
            "code_types": dict(sorted(code_type_counts.items())),
            "master_price_items": len(price_items),
            "matched_supply_rows": len(matched_maps),
            "unmatched_supply_rows": len(unmatched_maps),
            "matched_unique_price_items": len(matched_price_ids),
            "matched_maps_with_display_family": sum(1 for m in matched_maps if m.get("display_family_ids")),
            "price_items_without_supply_status": len(price_without_supply),
        },
        "coverage": {
            "master_price_item_coverage_rate": round(len(matched_price_ids) / len(price_items), 6) if price_items else None,
            "supply_row_exact_match_rate": round(len(matched_maps) / len(items), 6) if items else None,
            "yj_12char_exact_match_rate": (
                round(len(matched_maps) / code_type_counts.get("yj_12char", 1), 6)
                if code_type_counts.get("yj_12char") else None
            ),
        },
        "qa": {
            "matched_status_counts": dict(sorted(qa_counts.items())),
            "ingredient_match_count": ing_match_count,
            "ingredient_mismatch_count": len(matched_maps) - ing_match_count,
            "spec_match_count": spec_match_count,
            "spec_mismatch_count": len(matched_maps) - spec_match_count,
            "name_match_count": name_match_count,
            "name_mismatch_count": len(matched_maps) - name_match_count,
            "manufacturer_match_count": mfr_match_count,
            "manufacturer_mismatch_count": len(matched_maps) - mfr_match_count,
            "category_match_counts": dict(sorted(category_qa_counts.items())),
        },
        "supply_distributions_all": {
            "drug_category": dist(items, "drug_category"),
            "product_class": dist(items, "product_class"),
            "shipment_response": dist(items, "shipment_response_source"),
            "shipment_volume": dist(items, "shipment_volume_source"),
            "restriction_reason": dist(items, "restriction_reason_source"),
            "resolution_outlook": dist(items, "resolution_outlook_source"),
        },
        "supply_distributions_matched": {
            "shipment_response": dist(matched_items, "shipment_response_source"),
            "shipment_volume": dist(matched_items, "shipment_volume_source"),
        },
        "unmatched_supply": {
            "by_product_class": dist(unmatched_items, "product_class"),
            "by_drug_category": dist(unmatched_items, "drug_category"),
            "source_local_unlisted_code_count": sum(1 for x in unmatched_items if x["code_type"] == "source_local_unlisted_code"),
        },
        "price_without_supply": {
            "by_category": dict(sorted(Counter(str(x.get("category")) for x in price_without_supply).items(), key=lambda kv: (-kv[1], kv[0]))),
        },
        "validation": {
            "status": "passed" if not missing_required_rows and not duplicate_codes else "warning",
            "missing_required_row_count": len(missing_required_rows),
            "duplicate_supply_codes": sorted(duplicate_codes),
        },
        "notes": [
            "join確定条件は供給表codeとmaster mhlw_codeの文字列完全一致のみ。",
            "品名・メーカー・成分・規格・区分はQAでありjoin条件ではない。",
            "供給状況表の未収載医薬品には X00001 形式のローカルコードがあり、YJ 12桁コードとは別種として保持する。",
            "供給状況表には歯科用薬剤区分がないため、master側歯科用薬剤と供給表側外用薬/注射薬の差はcompatible_dental_taxonomyとして扱う。",
            "master_bundle.jsonは変更せず、供給状況は独立snapshotとして出力する。",
        ],
    }

    # Drug and supply datasets are independently versioned. The UI uses this
    # manifest to show BOTH snapshot dates rather than one misleading date.
    drug_release_date = (master.get("reports") or {}).get("join_report", {}).get("source_release_effective_date")
    data_manifest = {
        "manifest_schema_version": "1.0.0",
        "generated_at": now_iso(),
        "dataset_compatibility": {
            "join_policy": "exact_code_only",
            "drug_price_schema": (master.get("meta") or {}).get("schema_version"),
            "supply_schema": SCHEMA_VERSION,
            "matched_price_items": len(matched_price_ids),
            "price_items_without_supply": len(price_without_supply),
            "unmatched_supply_rows": len(unmatched_maps),
            "human_audit_status": (master.get("reports") or {}).get("human_audit", {}).get("status"),
        },
        "drug_price": {
            "release_date": drug_release_date,
            "source_files": master_source_files,
            "converter": (master.get("meta") or {}).get("generator"),
            "converter_version": (master.get("meta") or {}).get("converter_version"),
            "build_id": (master.get("meta") or {}).get("build_id"),
            "schema_version": (master.get("meta") or {}).get("schema_version"),
            "price_item_count": len(price_items),
            "master_bundle_sha256": report["sources"]["master_bundle"]["sha256"],
        },
        "supply_status": {
            "snapshot_date": report["meta"]["snapshot_date"],
            "source_file": report["sources"]["supply_file"]["filename"],
            "source_sha256": report["sources"]["supply_file"]["sha256"],
            "converter": GENERATOR_NAME,
            "converter_version": CONVERTER_VERSION,
            "schema_version": SCHEMA_VERSION,
            "supply_item_count": len(items),
        },
    }
    supplemental_links: list[dict[str, Any]] = []
    if app_runtime_path is not None:
        with app_runtime_path.open("r", encoding="utf-8") as f:
            app_runtime = json.load(f)
        supplemental_links, supplemental_report = build_supplemental_supply_links(
            app_runtime, master, items, duplicate_codes
        )
        supplemental_report["source_app_runtime"] = {
            "filename": app_runtime_path.name,
            "sha256": sha256_file(app_runtime_path),
        }
    else:
        print("[WARN] app_runtime.json が未検出です。補助銘柄を照合しません。--app-runtimeで指定してください。", file=sys.stderr)
        supplemental_report = {
            "schema_version": "1.0.0",
            "supplemental_total": 0, "matched": 0, "unmatched": 0,
            "note": "app_runtime.json not provided; supplemental join not run", "entries": [],
        }
    json_dump(out_dir / "supply_supplemental_join_report.json", supplemental_report)
    if len(supplemental_links) < args.minimum_supplemental_matched:
        raise ValueError(
            f"補助銘柄の照合数が最低条件を満たしません: "
            f"matched={len(supplemental_links)}, required={args.minimum_supplemental_matched}"
        )
    supply_only_links: list[dict[str, Any]] = []
    supply_only_brands: list[dict[str, Any]] = []
    if app_runtime_path is not None:
        supply_only_links, supply_only_brands, supply_only_report = build_supply_only_brand_links(
            app_runtime, master, items, duplicate_codes, supplemental_links,
        )
    else:
        supply_only_report = {'matched_count':0,'note':'app_runtime.json not found'}
    json_dump(out_dir / 'supply_only_join_report.json', supply_only_report)
    runtime_qa = write_supply_ios_runtime(
        out_dir, master, report, items, maps, duplicate_codes,
        supplemental_links=supplemental_links,
        supply_only_links=supply_only_links,
        supply_only_brands=supply_only_brands,
        require_qa=args.require_runtime_qa,
    )
    data_manifest['supply_status']['runtime_schema_version'] = IOS_RUNTIME_SCHEMA_VERSION
    data_manifest['supply_status']['runtime_product_count'] = runtime_qa['included_product_rows']
    data_manifest['supply_status']['supplemental_brand_count'] = runtime_qa['supplemental_brand_rows']
    data_manifest['supply_status']['supply_only_brand_count'] = runtime_qa['supply_only_brand_rows']
    data_manifest['supply_status']['runtime_sha256'] = runtime_qa['runtime_sha256']
    data_manifest['dataset_compatibility']['runtime_quarantined_rows'] = runtime_qa['held_rows_by_reason']
    json_dump(out_dir / "data_manifest.json", data_manifest)

    bundle_out = {
        "meta": report["meta"],
        "source": report["sources"],
        "supply_status_items": items,
        "supply_status_maps": maps,
        "join_report": report,
    }

    json_dump(out_dir / "supply_status_items.json", items)
    json_dump(out_dir / "supply_status_maps.json", maps)
    json_dump(out_dir / "supply_status_join_report.json", report)
    json_dump(out_dir / "supply_status_bundle.json", bundle_out)

    quick = write_quick_search_artifacts(out_dir, items, maps, report["meta"]["snapshot_date"])
    print(f"[OK] offline quick search: {quick['rows']:,} rows", flush=True)

    # unmatched supply CSV
    unmatched_supply_rows = []
    for item in unmatched_items:
        unmatched_supply_rows.append({
            "code": item.get("code"),
            "code_type": item.get("code_type"),
            "drug_category": item.get("drug_category"),
            "ingredient": item.get("ingredient"),
            "spec": item.get("spec"),
            "name": item.get("name"),
            "manufacturer": item.get("manufacturer"),
            "product_class": item.get("product_class"),
            "shipment_response": item.get("shipment_response_source"),
            "shipment_volume": item.get("shipment_volume_source"),
            "price_listing_date_text": item.get("price_listing_date_text"),
        })
    csv_dump(
        out_dir / "supply_status_unmatched_supply.csv",
        unmatched_supply_rows,
        ["code", "code_type", "drug_category", "ingredient", "spec", "name", "manufacturer", "product_class",
         "shipment_response", "shipment_volume", "price_listing_date_text"],
    )

    # price without supply CSV
    unmatched_price_rows = []
    for p in price_without_supply:
        bs = brands_by_price.get(p.get("price_item_id"), [])
        unmatched_price_rows.append({
            "mhlw_code": p.get("mhlw_code"),
            "price_family_id": p.get("price_family_id"),
            "category": p.get("category"),
            "ingredient": p.get("ingredient"),
            "spec": p.get("spec"),
            "brand_names": " / ".join(str(b.get("name")) for b in bs if b.get("name")),
            "manufacturers": " / ".join(str(b.get("manufacturer")) for b in bs if b.get("manufacturer")),
        })
    csv_dump(
        out_dir / "supply_status_unmatched_price.csv",
        unmatched_price_rows,
        ["mhlw_code", "price_family_id", "category", "ingredient", "spec", "brand_names", "manufacturers"],
    )

    # QA warning/fail CSV
    qa_rows = []
    for m in matched_maps:
        if m["qa"]["status"] == "passed":
            continue
        item = item_by_id[m["supply_status_item_id"]]
        p = price_by_code.get(m["code"]) or {}
        bs = brands_by_price.get(p.get("price_item_id"), [])
        qa_rows.append({
            "code": m.get("code"),
            "qa_status": m["qa"]["status"],
            "ingredient_match": m["qa"]["ingredient_match"],
            "spec_match": m["qa"]["spec_match"],
            "name_match": m["qa"]["name_match"],
            "manufacturer_match": m["qa"]["manufacturer_match"],
            "category_match": m["qa"]["category_match"],
            "supply_name": item.get("name"),
            "master_names": " / ".join(str(b.get("name")) for b in bs if b.get("name")),
            "supply_manufacturer": item.get("manufacturer"),
            "master_manufacturers": " / ".join(str(b.get("manufacturer")) for b in bs if b.get("manufacturer")),
            "supply_category": item.get("drug_category"),
            "master_category": p.get("category"),
        })
    csv_dump(
        out_dir / "supply_status_qa_warnings.csv",
        qa_rows,
        ["code", "qa_status", "ingredient_match", "spec_match", "name_match", "manufacturer_match", "category_match",
         "supply_name", "master_names", "supply_manufacturer", "master_manufacturers", "supply_category", "master_category"],
    )

    # human-readable report
    c = report["counts"]
    cov = report["coverage"]
    q = report["qa"]
    lines = [
        "# Supply status join audit",
        "",
        f"- Supply file: `{supply_path.name}`",
        f"- Snapshot date: `{report['meta']['snapshot_date']}`",
        f"- Supply rows: **{c['supply_rows']:,}**",
        f"- Master price items: **{c['master_price_items']:,}**",
        f"- Exact code matched: **{c['matched_supply_rows']:,}**",
        f"- Master coverage: **{cov['master_price_item_coverage_rate']*100:.2f}%**",
        f"- Supply-row exact match rate: **{cov['supply_row_exact_match_rate']*100:.2f}%**",
        f"- Supply-only rows: **{c['unmatched_supply_rows']:,}**",
        f"- Price-only items: **{c['price_items_without_supply_status']:,}**",
        f"- Source-local unlisted codes (X...): **{report['unmatched_supply']['source_local_unlisted_code_count']:,}**",
        "",
        "## QA on exact-code matches",
        "",
        f"- Ingredient mismatch: **{q['ingredient_mismatch_count']:,}**",
        f"- Spec mismatch: **{q['spec_mismatch_count']:,}**",
        f"- Name mismatch: **{q['name_mismatch_count']:,}**",
        f"- Manufacturer mismatch: **{q['manufacturer_mismatch_count']:,}**",
        f"- Category QA: `{q['category_match_counts']}`",
        "",
        "## Mapping policy",
        "",
        "- Mapping is confirmed only by exact code-string equality.",
        "- Name/manufacturer/ingredient/spec/category are QA signals, not join keys.",
        "- Dental-category differences are treated as taxonomy-compatible where applicable.",
        "- Supply data remains a separate snapshot; master_bundle.json is not modified.",
        "",
    ]
    (out_dir / "supply_status_audit_report.md").write_text("\n".join(lines), encoding="utf-8")

    print(f"[OK] supply rows: {len(items):,}")
    print(f"[OK] exact matched: {len(matched_maps):,}")
    print(f"[OK] master coverage: {report['coverage']['master_price_item_coverage_rate']*100:.2f}%")
    print(f"[OK] supply exact match: {report['coverage']['supply_row_exact_match_rate']*100:.2f}%")
    print(f"[OK] supply runtime products: {runtime_qa['included_product_rows']:,}")
    print(f"[OK] supplemental matched: {supplemental_report['matched']:,} / {supplemental_report['supplemental_total']:,}")
    print(f"[OK] supply-only brands: {runtime_qa['supply_only_brand_rows']:,}")
    print(f"[OK] output: {out_dir}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        raise
