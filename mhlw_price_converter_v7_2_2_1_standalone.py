#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# v7.2.2.1: first-party audited supplemental _06 brand mapping

"""
mhlw_price_converter_v7_2_2_standalone.py

目的:
    厚労省のExcel群を読み込み、薬価アプリ向けのJSON群を出力する。

出力:
    output/master_bundle.json
    output/price_items.json
    output/brand_items.json
    output/receipt_code_maps.json
    output/generic_name_maps.json
    output/generic_master_items.json
    output/bio_generic_master_items.json
    output/generic_master_deleted_items.json
    output/generic_family_registry.json
    output/price_families.json
    output/family_memberships.json
    output/display_families.json
    output/flags.json
    output/addon_exclusion_items.json
    output/addon_exclusion_maps.json
    output/human_audit.json
    output/join_report.json
    output/app_runtime.json

主要テーブル:
    - price_items
    - brand_items
    - receipt_code_maps  ※現時点では入力ソース未指定のため空配列
    - generic_name_maps
    - generic_master_items
    - bio_generic_master_items
    - generic_master_deleted_items
    - generic_family_registry
    - price_families
    - family_memberships
    - display_families
    - flags
    - addon_exclusion_items
    - addon_exclusion_maps
    - human_audit report


v7.2.2 (2026-12-04) の変更:
    - 12月版薬価・一般名処方・バイオ一般名デフォルト設定に更新。
    - 12月版_06は旧監査を適用せず、pending_reviewで留保。
    - app_runtimeスキーマ1.0.0および薬価JSONスキーマ2.2.0を維持。

 v7.2.1 (2026-10-14) の変更:
    - v7.1.1の10月更新設定、human audit pending制御、高速書き込みを維持。
    - v7.2.0のapp_runtime.json生成を移植し構造を検証。
    - --bundle-onlyでもapp_runtime.jsonを出力。
    - 目視監査未承認のまま、監査を通過扱いにしない。

v7.1.1 (2026-10-14) の変更:
    - 薬価_01, _02, _03, _05, _06を20261014版に更新。_04は20260401版、基礎はtp2026_kiso。
    - 一般名3種は260612 / 260601(260520) / 260326を使用。251204は使わない。
    - 新_06の人間監査は自動承認せずpending_reviewとして出力。
    - 剤形辞書は20260813作成版を暫定適用。新規品目は再QAが必要。

v7.1.0 の主な変更:
    - schema_version 2.2.0。薬価family / 一般名family / UI表示familyの3層を正式追加。
    - PriceItem に price_family_id と family_membership_ids を追加。
    - price_families / family_memberships / display_families を生成。
    - UIの主要グループは (price_family_id, generic_family_id) の交差で作成。
    - 1つの薬価familyが複数の一般名familyへ分岐するケースを保持。
    - 一般名family未照合時は派生一般名を fallback として保持し、推測で公式family扱いしない。
    - 一般名表示の 【般】 は削除せず保持。
    - 旧 display_group_key / display_group_key_v7_preview は互換・QA fallback として維持。

v7.0.1 の主な変更:
    - schema_version 2.0.0 系を基盤化し、一般名family registry追加で 2.1.0 に更新
    - source manifest を追加（SHA-256、サイズ、ヘッダ行、適用日など）
    - header / column resolution report を追加
    - SourceSummary.conflicts を正式フィールド化
    - bundle 全体の参照整合性・ID重複・価格・MHLWコード形式を最終検証
    - _06 を addon_exclusion_items として独立テーブル化
    - _06 と _05 除外対象 price_item の対応を addon_exclusion_maps に分離
    - 統一名収載相当候補を unified_name_unique / unified_name_variant_unique で安全に一意化
    - human audit 入力を任意で検証し、監査結果と対象マッピングの fingerprint を保存
    - 構造化剤形辞書を任意入力し、旧剤形/旧display_group_keyを維持したまま新剤形とpreview keyを並行生成
    - 一般名処方マスタ・バイオ一般名処方マスタ・削除リストを任意入力し、公式一般名family registryを並行生成
    - 既存 generic_name_maps は維持しつつ、公式family照合結果（active/deleted/unmatched/exception）を付加
    - v7.0.1: converter_version / build_id を出力し、同名旧版との取り違えを検出可能にした
    - v6.4 の入力設定形式と 2026-08-13 デフォルト入力は継続

依存:
    pip install pandas openpyxl

使い方（2026-10-14一式を同じフォルダに置いた場合）:
    python mhlw_price_converter_v7_2_2_standalone.py

    ※ config / 剤形辞書は内蔵済み。2026-12-04の新しい_06は目視監査を自動承認しない。Excel原本だけ同じフォルダに置く。

任意:
    python mhlw_price_converter_v7_2_2_standalone.py --input-dir . --output-dir output --manual-aliases manual_aliases.json
    python mhlw_price_converter_v7_2_2_standalone.py --input-dir . --output-dir output --config input_files.json
    python mhlw_price_converter_v7_2_2_standalone.py --input-dir . --output-dir output --config input_files.json --dosage-form-dictionary dosage_form_dictionary_v7_safe_v3_route_eye_20260813.json
    python mhlw_price_converter_v7_2_2_standalone.py --input-dir . --output-dir output --config input_files.json --human-audit human_audit.json

input_files.json 例:
    {
      "base_files": [
        "tp20261204-01_01.xlsx",
        "tp20261204-01_02.xlsx",
        "tp20261204-01_03.xlsx",
        "tp20260401-01_04.xlsx"
      ],
      "aux05_file": "tp20261204-01_05.xlsx",
      "kiso_file": "tp2026_kiso.xlsx",
      "addon_exclusion_file": "tp20261204-01_06.xlsx",
      "generic_master_file": "ippanmeishohoumaster_261204.xlsx",
      "bio_generic_master_file": "ippanmeishohoumaster_bs_261113.xlsx",
      "generic_master_deleted_file": "ippannmeishohou_sakujo_260326.xlsx"
    }

注意:
    _06 は addon_exclusion_items として一次資料を独立保存する。
    price_item への対応は addon_exclusion_maps に分離し、曖昧な対応は確定しない。
    旧 config key temporary_exception_file は互換入力として受け付ける。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import sys
import unicodedata
from dataclasses import dataclass, field, asdict, is_dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Optional

import pandas as pd

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None  # type: ignore

# =========================================================
# 設定
# =========================================================

SCHEMA_VERSION = "2.2.0"
APP_RUNTIME_SCHEMA_VERSION = "1.0.0"
CONVERTER_VERSION = "7.2.2.1"
BUILD_ID = "2026-12-04-v7.2.2.1-standalone"
GENERATOR_NAME = "mhlw_price_converter_v7_2_2_1_standalone"

DEFAULT_BASE_FILE_NAMES = [
    "tp20261204-01_01.xlsx",
    "tp20261204-01_02.xlsx",
    "tp20261204-01_03.xlsx",
    "tp20260401-01_04.xlsx",
]
DEFAULT_AUX05_FILE_NAME = "tp20261204-01_05.xlsx"
DEFAULT_KISO_FILE_NAME = "tp2026_kiso.xlsx"
DEFAULT_ADDON_EXCLUSION_FILE_NAME = "tp20261204-01_06.xlsx"

# 一般名処方マスタ系は任意入力。薬価データの正本ではなく、製剤familyを説明する補助一次資料として扱う。
DEFAULT_GENERIC_MASTER_FILE_NAME: Optional[str] = "ippanmeishohoumaster_261204.xlsx"
DEFAULT_BIO_GENERIC_MASTER_FILE_NAME: Optional[str] = "ippanmeishohoumaster_bs_261113.xlsx"
DEFAULT_GENERIC_MASTER_DELETED_FILE_NAME: Optional[str] = "ippannmeishohou_sakujo_260326.xlsx"

# v7.0.3 standalone: auxiliary JSONs are embedded so one Python file is enough.
EMBEDDED_DOSAGE_FORM_DICTIONARY_FILE_NAME = "dosage_form_dictionary_v7_safe_v3_route_eye_20260813.json"
EMBEDDED_DOSAGE_FORM_DICTIONARY_JSON = r'''{
  "schema_version": "1.1.0",
  "dataset": {
    "dataset_date": "2026-08-13",
    "source_files": [
      "tp20260813-01_01.xlsx",
      "tp20260813-01_02.xlsx",
      "tp20260813-01_03.xlsx",
      "tp20260401-01_04.xlsx"
    ],
    "total_price_items": 12428,
    "category_counts": {
      "内用薬": 7064,
      "注射薬": 3476,
      "外用薬": 1860,
      "歯科用薬剤": 28
    },
    "name_rule_matched": 11185,
    "name_rule_unmatched": 1243,
    "by_category": {
      "内用薬": {
        "total": 7064,
        "matched": 6348,
        "unmatched": 716
      },
      "外用薬": {
        "total": 1860,
        "matched": 1334,
        "unmatched": 526
      },
      "歯科用薬剤": {
        "total": 28,
        "matched": 27,
        "unmatched": 1
      },
      "注射薬": {
        "total": 3476,
        "matched": 3476,
        "unmatched": 0
      }
    },
    "conservative_spec_fallback_candidates": {
      "内用薬": {
        "内用液": 56,
        "カプセル": 1
      },
      "外用薬": {
        "貼付剤": 10,
        "外用カプセル": 2
      },
      "歯科用薬剤": {},
      "注射薬": {}
    },
    "name_rule_matched_draft1": 11185,
    "name_rule_unmatched_draft1": 1243,
    "draft2_explicit_rule_additions": 284,
    "draft2_family9_inference": 93,
    "draft2_spec_inference": 144,
    "draft2_total_assigned": 11706,
    "draft2_total_null": 722,
    "draft2_assignment_rate": 0.941905,
    "draft2_by_category": {
      "内用薬": {
        "total": 7064,
        "assigned": 6483,
        "null": 581
      },
      "外用薬": {
        "total": 1860,
        "assigned": 1720,
        "null": 140
      },
      "歯科用薬剤": {
        "total": 28,
        "assigned": 27,
        "null": 1
      },
      "注射薬": {
        "total": 3476,
        "assigned": 3476,
        "null": 0
      }
    },
    "draft2_null_reason_counts": {
      "bulk_solid_or_raw_material_no_explicit_form": 109,
      "form_not_explicit_code_suggestive_but_not_forced": 10,
      "crude_drug_listing_no_explicit_form": 457,
      "combination_pack_presentation_not_single_form": 5,
      "gas_or_generator_special_form": 7,
      "bulk_solid_semisolid_or_base_no_explicit_form": 104,
      "no_safe_form_signal": 11,
      "sheet_patch_like_presentation_detail_uncertain": 5,
      "explicit_powder_word_external_special_use": 4,
      "multi_component_tissue_adhesive_no_single_form": 9,
      "mixed_powder_liquid_dental_pack": 1
    },
    "draft2_note": "Final rule review classified two additional external water preparations by the explicit 水剤 rule instead of the spec fallback; total assigned/null counts are unchanged."
  },
  "design": {
    "unknown_value": null,
    "unknown_policy": "Do not collapse unknown forms into その他.",
    "matching": "category-constrained; specific/long patterns before generic patterns",
    "display_group_recommendation": "category | ingredient | spec | display_form",
    "product_form_policy": "Preserve product-name form independently from unified PriceItem display form.",
    "presentation_policy": "Device/container presentation is recorded separately and does not change dosage form by default.",
    "form_layers": {
      "base_form": "Broad pharmacotechnical form, e.g. 錠, クリーム, 外用液.",
      "detail_form": "Form wording/detail preserved from product/source inference, e.g. OD錠, 油性クリーム, ジェル.",
      "display_form": "Normalized form used for display grouping; synonyms may collapse while source detail remains preserved.",
      "modifiers": "Properties such as OD, 徐放, 油性; kept separate from base form.",
      "presentation": "Device/container/package such as ペン, シリンジ, パック; not dosage form by default."
    },
    "inference_pipeline": [
      "1. category-constrained explicit product-name rule",
      "2. same category + first 9 characters of MHLW drug-price code, only when already-classified siblings unanimously agree on detail_form",
      "3. conservative category/spec rule",
      "4. null (never その他)"
    ],
    "family9_policy": "Use only unanimous sibling evidence; do not force conflicts.",
    "code_character_policy": "Empirical code-character correlations are audit signals only in draft2, not production inference rules.",
    "implementation_status": "v7_parallel_preview",
    "authoritative_display_group_key": "legacy_until_audit_complete"
  },
  "form_rules": [
    {
      "rule_id": "oral_od_film",
      "categories": [
        "内用薬"
      ],
      "pattern": "ODフィルム",
      "match": "substring",
      "base_form": "フィルム",
      "detail_form": "ODフィルム",
      "modifiers": [
        "OD"
      ],
      "priority": 1,
      "notes": null,
      "observed_count": 11,
      "examples": [
        "ゾルピデム酒石酸塩ODフィルム10mg「モチダ」",
        "ナルフラフィン塩酸塩ODフィルム2.5μg「ニプロ」",
        "レバチオODフィルム20mg",
        "オンダンセトロンODフィルム2mg「GFP」",
        "オンダンセトロンODフィルム4mg「GFP」"
      ],
      "confidence": "high",
      "display_form": "ODフィルム"
    },
    {
      "rule_id": "oral_orodispersible_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "口腔内崩壊錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊"
      ],
      "priority": 2,
      "notes": null,
      "observed_count": 78,
      "examples": [
        "ブロチゾラム0.25mg口腔内崩壊錠",
        "ゾルピデム酒石酸塩5mg口腔内崩壊錠",
        "リスペリドン1mg口腔内崩壊錠",
        "リスペリドン2mg口腔内崩壊錠",
        "リスペリドン0.5mg口腔内崩壊錠"
      ],
      "confidence": "high",
      "display_form": "口腔内崩壊錠"
    },
    {
      "rule_id": "oral_od_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "OD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "OD錠",
      "modifiers": [
        "OD"
      ],
      "priority": 3,
      "notes": null,
      "observed_count": 628,
      "examples": [
        "ゾルピデム酒石酸塩OD錠10mg「サワイ」",
        "ゾルピデム酒石酸塩OD錠10mg「トーワ」",
        "ゾルピデム酒石酸塩OD錠10mg「日医工」",
        "ペランパネルOD錠2mg「タカタ」",
        "ペランパネルOD錠4mg「タカタ」"
      ],
      "confidence": "high",
      "display_form": "口腔内崩壊錠"
    },
    {
      "rule_id": "oral_chewable_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "チュアブル(?:配合)?錠",
      "match": "regex",
      "base_form": "錠",
      "detail_form": "チュアブル錠",
      "modifiers": [
        "チュアブル"
      ],
      "priority": 4,
      "notes": "Includes チュアブル配合錠.",
      "observed_count": 9,
      "examples": [
        "ホスレノールチュアブル錠250mg",
        "ホスレノールチュアブル錠500mg",
        "ピートルチュアブル錠250mg",
        "ピートルチュアブル錠500mg",
        "モンテルカストナトリウム5mgチュアブル錠"
      ],
      "confidence": "high",
      "display_form": "チュアブル錠"
    },
    {
      "rule_id": "oral_sublingual_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "舌下錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "舌下錠",
      "modifiers": [
        "舌下"
      ],
      "priority": 5,
      "notes": null,
      "observed_count": 13,
      "examples": [
        "シクレスト舌下錠5mg",
        "シクレスト舌下錠10mg",
        "ニトロペン舌下錠0.3mg",
        "ヘモリンガル舌下錠0.18mg",
        "アシテアダニ舌下錠100単位(IR)"
      ],
      "confidence": "high",
      "display_form": "舌下錠"
    },
    {
      "rule_id": "oral_buccal_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "バッカル錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "バッカル錠",
      "modifiers": [
        "バッカル"
      ],
      "priority": 6,
      "notes": null,
      "observed_count": 6,
      "examples": [
        "イーフェンバッカル錠50μg",
        "イーフェンバッカル錠100μg",
        "イーフェンバッカル錠200μg",
        "イーフェンバッカル錠400μg",
        "イーフェンバッカル錠600μg"
      ],
      "confidence": "high",
      "display_form": "バッカル錠"
    },
    {
      "rule_id": "oral_dispersible_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "分散錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "分散錠",
      "modifiers": [
        "分散"
      ],
      "priority": 7,
      "notes": null,
      "observed_count": 7,
      "examples": [
        "トラクリア小児用分散錠32mg",
        "オプスミット小児用分散錠1mg",
        "オプスミット小児用分散錠2.5mg",
        "カーバグル分散錠200mg",
        "アフィニトール分散錠2mg"
      ],
      "confidence": "high",
      "display_form": "分散錠"
    },
    {
      "rule_id": "oral_fast_disintegrating_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "速崩錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "速崩錠",
      "modifiers": [
        "速崩"
      ],
      "priority": 8,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "アミオダロン塩酸塩速崩錠50mg「TE」",
        "クレメジン速崩錠500mg"
      ],
      "confidence": "high",
      "display_form": "速崩錠"
    },
    {
      "rule_id": "oral_enteric_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "腸溶錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "腸溶錠",
      "modifiers": [
        "腸溶"
      ],
      "priority": 9,
      "notes": null,
      "observed_count": 10,
      "examples": [
        "オメプラゾール20mg腸溶錠",
        "オメプラゾール10mg腸溶錠",
        "メサラジン腸溶錠400mg「サワイ」",
        "アスピリン100mg腸溶錠",
        "アデホスコーワ腸溶錠20"
      ],
      "confidence": "high",
      "display_form": "腸溶錠"
    },
    {
      "rule_id": "oral_sustained_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "徐放錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "徐放錠",
      "modifiers": [
        "徐放"
      ],
      "priority": 10,
      "notes": null,
      "observed_count": 30,
      "examples": [
        "バルプロ酸ナトリウム100mg徐放錠",
        "バルプロ酸ナトリウム徐放錠A200mg「トーワ」",
        "ロピニロール徐放錠2mg「トーワ」",
        "ロピニロール徐放錠2mg「サワイ」",
        "ロピニロール徐放錠2mg「KMP」"
      ],
      "confidence": "high",
      "display_form": "徐放錠"
    },
    {
      "rule_id": "oral_tablet_word",
      "categories": [
        "内用薬"
      ],
      "pattern": "錠剤",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "錠",
      "modifiers": [],
      "priority": 11,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ビオフェルミン錠剤"
      ],
      "confidence": "high",
      "display_form": "錠"
    },
    {
      "rule_id": "oral_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "錠",
      "modifiers": [],
      "priority": 12,
      "notes": null,
      "observed_count": 3567,
      "examples": [
        "ユーロジン1mg錠",
        "エスタゾラム錠1mg「アメル」",
        "ユーロジン2mg錠",
        "エスタゾラム錠2mg「アメル」",
        "ベンザリン錠2"
      ],
      "confidence": "high",
      "display_form": "錠"
    },
    {
      "rule_id": "oral_sustained_capsule",
      "categories": [
        "内用薬"
      ],
      "pattern": "徐放カプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "徐放カプセル",
      "modifiers": [
        "徐放"
      ],
      "priority": 13,
      "notes": null,
      "observed_count": 18,
      "examples": [
        "プロプラノロール塩酸塩徐放カプセル60mg「サワイ」",
        "ジルチアゼム塩酸塩徐放カプセル100mg「日医工」",
        "ジルチアゼム塩酸塩徐放カプセル100mg「トーワ」",
        "ジルチアゼム塩酸塩200mg徐放カプセル",
        "硝酸イソソルビド徐放カプセル20mg「St」"
      ],
      "confidence": "high",
      "display_form": "徐放カプセル"
    },
    {
      "rule_id": "oral_granular_capsule",
      "categories": [
        "内用薬"
      ],
      "pattern": "粒状カプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "粒状カプセル",
      "modifiers": [
        "粒状"
      ],
      "priority": 14,
      "notes": null,
      "observed_count": 9,
      "examples": [
        "ロトリガ粒状カプセル2g",
        "オメガ-3脂肪酸エチル粒状カプセル2g「MJT」",
        "オメガ-3脂肪酸エチル粒状カプセル2g「YD」",
        "オメガ-3脂肪酸エチル粒状カプセル2g「武田テバ」",
        "オメガ-3脂肪酸エチル粒状カプセル2g「トーワ」"
      ],
      "confidence": "high",
      "display_form": "粒状カプセル"
    },
    {
      "rule_id": "oral_capsule",
      "categories": [
        "内用薬"
      ],
      "pattern": "カプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "カプセル",
      "modifiers": [],
      "priority": 15,
      "notes": null,
      "observed_count": 524,
      "examples": [
        "ダルメートカプセル15",
        "メンドンカプセル7.5mg",
        "ディアコミットカプセル250mg",
        "ポンタールカプセル250mg",
        "インドメタシンカプセル"
      ],
      "confidence": "high",
      "display_form": "カプセル"
    },
    {
      "rule_id": "oral_susp_dry_syrup",
      "categories": [
        "内用薬"
      ],
      "pattern": "懸濁用ドライシロップ",
      "match": "substring",
      "base_form": "ドライシロップ",
      "detail_form": "懸濁用ドライシロップ",
      "modifiers": [
        "懸濁用"
      ],
      "priority": 16,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "レバチオ懸濁用ドライシロップ900mg"
      ],
      "confidence": "high",
      "display_form": "懸濁用ドライシロップ"
    },
    {
      "rule_id": "oral_dry_syrup",
      "categories": [
        "内用薬"
      ],
      "pattern": "ドライシロップ",
      "match": "substring",
      "base_form": "ドライシロップ",
      "detail_form": "ドライシロップ",
      "modifiers": [],
      "priority": 17,
      "notes": null,
      "observed_count": 66,
      "examples": [
        "イーケプラドライシロップ50%",
        "レベチラセタムドライシロップ50%「JG」",
        "レベチラセタムドライシロップ50%「YD」",
        "レベチラセタムドライシロップ50%「日医工」",
        "レベチラセタムドライシロップ50%「日新」"
      ],
      "confidence": "high",
      "display_form": "ドライシロップ"
    },
    {
      "rule_id": "oral_ds_abbrev",
      "categories": [
        "内用薬"
      ],
      "pattern": "(?<![A-Z])DS(?![A-Z])",
      "match": "regex",
      "base_form": "ドライシロップ",
      "detail_form": "ドライシロップ",
      "modifiers": [],
      "priority": 18,
      "notes": "DS abbreviation; category-restricted to oral products",
      "observed_count": 43,
      "examples": [
        "レベチラセタムDS50%「杏林」",
        "レベチラセタムDS50%「サワイ」",
        "レベチラセタムDS50%「タカタ」",
        "レベチラセタムDS50%「トーワ」",
        "ラコサミドDS10%「アメル」"
      ],
      "confidence": "medium",
      "display_form": "ドライシロップ"
    },
    {
      "rule_id": "oral_syrup",
      "categories": [
        "内用薬"
      ],
      "pattern": "シロップ",
      "match": "substring",
      "base_form": "シロップ",
      "detail_form": "シロップ",
      "modifiers": [],
      "priority": 19,
      "notes": null,
      "observed_count": 78,
      "examples": [
        "ドルミカムシロップ2mg/mL",
        "トリクロリールシロップ10%",
        "ザロンチンシロップ5%",
        "バルプロ酸ナトリウム5%シロップ",
        "デパケンシロップ5%"
      ],
      "confidence": "high",
      "display_form": "シロップ"
    },
    {
      "rule_id": "oral_sustained_granule",
      "categories": [
        "内用薬"
      ],
      "pattern": "徐放顆粒",
      "match": "substring",
      "base_form": "顆粒",
      "detail_form": "徐放顆粒",
      "modifiers": [
        "徐放"
      ],
      "priority": 20,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "バルプロ酸ナトリウム40%徐放顆粒"
      ],
      "confidence": "high",
      "display_form": "徐放顆粒"
    },
    {
      "rule_id": "oral_susp_granule",
      "categories": [
        "内用薬"
      ],
      "pattern": "懸濁用顆粒",
      "match": "substring",
      "base_form": "顆粒",
      "detail_form": "懸濁用顆粒",
      "modifiers": [
        "懸濁用"
      ],
      "priority": 21,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ネキシウム懸濁用顆粒分包10mg",
        "ネキシウム懸濁用顆粒分包20mg"
      ],
      "confidence": "high",
      "display_form": "懸濁用顆粒"
    },
    {
      "rule_id": "oral_fine_granule",
      "categories": [
        "内用薬"
      ],
      "pattern": "細粒",
      "match": "substring",
      "base_form": "細粒",
      "detail_form": "細粒",
      "modifiers": [],
      "priority": 22,
      "notes": null,
      "observed_count": 439,
      "examples": [
        "ニトラゼパム1%細粒",
        "ベンザリン細粒1%",
        "レキソタン細粒1%",
        "ブロマゼパム細粒1%「サンド」",
        "トフィソパム細粒10%「ツルハラ」"
      ],
      "confidence": "high",
      "display_form": "細粒"
    },
    {
      "rule_id": "oral_granule",
      "categories": [
        "内用薬"
      ],
      "pattern": "顆粒",
      "match": "substring",
      "base_form": "顆粒",
      "detail_form": "顆粒",
      "modifiers": [],
      "priority": 23,
      "notes": null,
      "observed_count": 376,
      "examples": [
        "セレニカR顆粒40%",
        "ブルフェン顆粒20%",
        "イブプロフェン顆粒20%「ツルハラ」",
        "SG配合顆粒",
        "レボトミン顆粒10%"
      ],
      "confidence": "high",
      "display_form": "顆粒"
    },
    {
      "rule_id": "oral_susp_powder",
      "categories": [
        "内用薬"
      ],
      "pattern": "懸濁用散",
      "match": "substring",
      "base_form": "散",
      "detail_form": "懸濁用散",
      "modifiers": [
        "懸濁用"
      ],
      "priority": 24,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ロケルマ懸濁用散分包5g",
        "ロケルマ懸濁用散分包10g",
        "ビルタサ懸濁用散分包8.4g",
        "セルセプト懸濁用散31.8%"
      ],
      "confidence": "high",
      "display_form": "懸濁用散"
    },
    {
      "rule_id": "oral_powder_word",
      "categories": [
        "内用薬"
      ],
      "pattern": "散剤",
      "match": "substring",
      "base_form": "散",
      "detail_form": "散",
      "modifiers": [],
      "priority": 25,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ビオフェルミン散剤"
      ],
      "confidence": "high",
      "display_form": "散"
    },
    {
      "rule_id": "oral_powder",
      "categories": [
        "内用薬"
      ],
      "pattern": "散(?=(?:\\s|剤|分包|\\d|[（(「〈]|$))",
      "match": "regex",
      "base_form": "散",
      "detail_form": "散",
      "modifiers": [],
      "priority": 26,
      "notes": "Context-aware: avoids 散布液 and Kampo prescription-name collisions such as ○○散エキスG.",
      "observed_count": 169,
      "examples": [
        "ユーロジン散1%",
        "セレナール散10%",
        "セパゾン散1%",
        "セルシン散1%",
        "ホリゾン散1%"
      ],
      "confidence": "high",
      "display_form": "散"
    },
    {
      "rule_id": "oral_raw_powder",
      "categories": [
        "内用薬"
      ],
      "pattern": "原末",
      "match": "substring",
      "base_form": "末",
      "detail_form": "原末",
      "modifiers": [
        "原"
      ],
      "priority": 27,
      "notes": null,
      "observed_count": 18,
      "examples": [
        "アスピリン原末「マルイシ」",
        "アトロピン硫酸塩水和物「ホエイ」原末",
        "安息香酸ナトリウムカフェイン原末「マルイシ」",
        "ポリスチレンスルホン酸Na「フソー」原末",
        "ポリスチレンスルホン酸Ca「フソー」原末"
      ],
      "confidence": "high",
      "display_form": "原末"
    },
    {
      "rule_id": "oral_powdered",
      "categories": [
        "内用薬"
      ],
      "pattern": "粉末",
      "match": "substring",
      "base_form": "末",
      "detail_form": "粉末",
      "modifiers": [],
      "priority": 28,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "クエストラン粉末44.4%"
      ],
      "confidence": "high",
      "display_form": "粉末"
    },
    {
      "rule_id": "oral末",
      "categories": [
        "内用薬"
      ],
      "pattern": "末",
      "match": "substring",
      "base_form": "末",
      "detail_form": "末",
      "modifiers": [],
      "priority": 29,
      "notes": null,
      "observed_count": 94,
      "examples": [
        "クランポール末",
        "アクセノン末",
        "セファランチン末1%",
        "チョコラA末1万単位/g",
        "調剤用パンビタン末"
      ],
      "confidence": "high",
      "display_form": "末"
    },
    {
      "rule_id": "oral_enteral_semisolid",
      "categories": [
        "内用薬"
      ],
      "pattern": "経腸用半固形剤",
      "match": "substring",
      "base_form": "半固形剤",
      "detail_form": "経腸用半固形剤",
      "modifiers": [
        "経腸用"
      ],
      "priority": 30,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ラコールNF配合経腸用半固形剤",
        "イノソリッド配合経腸用半固形剤"
      ],
      "confidence": "high",
      "display_form": "経腸用半固形剤"
    },
    {
      "rule_id": "oral_suspension_liquid",
      "categories": [
        "内用薬"
      ],
      "pattern": "内用懸濁液",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "内用懸濁液",
      "modifiers": [
        "懸濁"
      ],
      "priority": 31,
      "notes": null,
      "observed_count": 5,
      "examples": [
        "ラジカット内用懸濁液2.1%",
        "ミルマグ内用懸濁液7.2%",
        "オルミエント内用懸濁液2mg/mL",
        "サムチレール内用懸濁液15%",
        "コロンフォート内用懸濁液25%"
      ],
      "confidence": "high",
      "display_form": "内用懸濁液"
    },
    {
      "rule_id": "oral_enteral_liquid",
      "categories": [
        "内用薬"
      ],
      "pattern": "経腸用液",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "経腸用液",
      "modifiers": [
        "経腸用"
      ],
      "priority": 32,
      "notes": null,
      "observed_count": 9,
      "examples": [
        "デュオドーパ配合経腸用液",
        "ツインラインNF配合経腸用液",
        "ラコールNF配合経腸用液",
        "エネーボ配合経腸用液",
        "イノラス配合経腸用液"
      ],
      "confidence": "high",
      "display_form": "経腸用液"
    },
    {
      "rule_id": "oral_internal_liquid",
      "categories": [
        "内用薬"
      ],
      "pattern": "内用液",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "内用液",
      "modifiers": [],
      "priority": 33,
      "notes": null,
      "observed_count": 79,
      "examples": [
        "ゾルピデム酒石酸塩内用液5mg「タカタ」",
        "ゾルピデム酒石酸塩内用液10mg「タカタ」",
        "フィンテプラ内用液2.2mg/mL",
        "リスパダール内用液1mg/mL",
        "リスペリドン内用液1mg/mL「アメル」"
      ],
      "confidence": "high",
      "display_form": "内用液"
    },
    {
      "rule_id": "oral_ingestion_liquid",
      "categories": [
        "内用薬"
      ],
      "pattern": "内服液",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "内服液",
      "modifiers": [],
      "priority": 34,
      "notes": null,
      "observed_count": 10,
      "examples": [
        "ニューレプチル内服液1%",
        "セレネース内服液0.2%",
        "ミオカーム内服液 33.3%",
        "膵外分泌機能検査用PFD内服液500mg",
        "オプソ内服液5mg"
      ],
      "confidence": "high",
      "display_form": "内服液"
    },
    {
      "rule_id": "oral_oral_liquid",
      "categories": [
        "内用薬"
      ],
      "pattern": "経口液",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "経口液",
      "modifiers": [],
      "priority": 35,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "カリメート経口液20%"
      ],
      "confidence": "high",
      "display_form": "経口液"
    },
    {
      "rule_id": "oral_internal_jelly",
      "categories": [
        "内用薬"
      ],
      "pattern": "内服ゼリー",
      "match": "substring",
      "base_form": "ゼリー",
      "detail_form": "内服ゼリー",
      "modifiers": [],
      "priority": 36,
      "notes": null,
      "observed_count": 14,
      "examples": [
        "アリセプト内服ゼリー3mg",
        "ドネペジル塩酸塩内服ゼリー3mg「日医工」",
        "アリセプト内服ゼリー5mg",
        "ドネペジル塩酸塩内服ゼリー5mg「日医工」",
        "アリセプト内服ゼリー10mg"
      ],
      "confidence": "high",
      "display_form": "内服ゼリー"
    },
    {
      "rule_id": "oral_oral_jelly",
      "categories": [
        "内用薬"
      ],
      "pattern": "経口ゼリー",
      "match": "substring",
      "base_form": "ゼリー",
      "detail_form": "経口ゼリー",
      "modifiers": [],
      "priority": 37,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ポリスチレンスルホン酸Ca経口ゼリー20%分包25g「三和」",
        "リーバクト配合経口ゼリー",
        "ラグノスNF経口ゼリー分包12g",
        "ボナロン経口ゼリー35mg"
      ],
      "confidence": "high",
      "display_form": "経口ゼリー"
    },
    {
      "rule_id": "ext_combo_eye_ear_nose",
      "categories": [
        "外用薬"
      ],
      "pattern": "点眼点耳点鼻液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "点眼・点耳・点鼻液",
      "modifiers": [],
      "priority": 38,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ベタメタゾンリン酸エステルナトリウム0.1%点眼点耳点鼻液"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_combo_eye_nose",
      "categories": [
        "外用薬"
      ],
      "pattern": "点眼・点鼻液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "点眼・点鼻液",
      "modifiers": [],
      "priority": 39,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ベルベゾロンF点眼・点鼻液"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_gel_eye_drop",
      "categories": [
        "外用薬"
      ],
      "pattern": "ゲル化点眼液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "ゲル化点眼液",
      "modifiers": [
        "ゲル化"
      ],
      "priority": 40,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "オフロキサシン0.3%1mLゲル化点眼液"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_susp_eye_drop",
      "categories": [
        "外用薬"
      ],
      "pattern": "懸濁性点眼液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "懸濁性点眼液",
      "modifiers": [
        "懸濁性"
      ],
      "priority": 41,
      "notes": null,
      "observed_count": 10,
      "examples": [
        "ピレノキシン懸濁性点眼液0.005%「参天」",
        "エイゾプト懸濁性点眼液1%",
        "ブリンゾラミド懸濁性点眼液1%「センジュ」",
        "ブリンゾラミド懸濁性点眼液1%「ニットー」",
        "ブリンゾラミド懸濁性点眼液1%「サンド」"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_eye_drop",
      "categories": [
        "外用薬"
      ],
      "pattern": "点眼液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "点眼液",
      "modifiers": [],
      "priority": 42,
      "notes": null,
      "observed_count": 276,
      "examples": [
        "キシロカイン点眼液4%",
        "サイプレジン1%点眼液",
        "ネオシネジンコーワ5%点眼液",
        "ミドリンM点眼液0.4%",
        "トロピカミド点眼液0.4%「日点」"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_eye_ointment",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼軟膏",
      "match": "substring",
      "base_form": "軟膏",
      "detail_form": "眼軟膏",
      "modifiers": [
        "眼"
      ],
      "priority": 43,
      "notes": null,
      "observed_count": 11,
      "examples": [
        "リュウアト1%眼軟膏",
        "サンテゾーン0.05%眼軟膏",
        "デキサメタゾン眼軟膏0.1%「ニットー」",
        "プレドニン眼軟膏",
        "ピマリシン眼軟膏1%「センジュ」"
      ],
      "confidence": "high",
      "display_form": "眼軟膏"
    },
    {
      "rule_id": "ext_ear_use_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "耳科用液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "耳科用液",
      "display_form": "液剤",
      "modifiers": [],
      "confidence": "high",
      "priority": 44,
      "observed_count": 5,
      "examples": [
        "クロロマイセチン耳科用液0.5%",
        "タリビッド耳科用液0.3%"
      ],
      "notes": "Administration route is separated as 点耳."
    },
    {
      "rule_id": "ext_eyelid_cream",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼瞼クリーム",
      "match": "substring",
      "base_form": "クリーム",
      "detail_form": "眼瞼クリーム",
      "modifiers": [
        "眼瞼"
      ],
      "priority": 44,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "アレジオン眼瞼クリーム0.5%"
      ],
      "confidence": "high",
      "display_form": "眼瞼クリーム"
    },
    {
      "rule_id": "ext_ear_drop",
      "categories": [
        "外用薬"
      ],
      "pattern": "点耳液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "点耳液",
      "modifiers": [],
      "priority": 45,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "オフロキサシン3mg1mL点耳液"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_nasal_spray",
      "categories": [
        "外用薬"
      ],
      "pattern": "点鼻スプレー",
      "match": "substring",
      "base_form": "点鼻スプレー",
      "detail_form": "点鼻スプレー",
      "modifiers": [],
      "priority": 46,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "デスモプレシン点鼻スプレー2.5μg「フェリング」"
      ],
      "confidence": "high",
      "display_form": "点鼻スプレー"
    },
    {
      "rule_id": "ext_nasal_drop",
      "categories": [
        "外用薬"
      ],
      "pattern": "点鼻液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "点鼻液",
      "modifiers": [],
      "priority": 47,
      "notes": null,
      "observed_count": 59,
      "examples": [
        "スピジア点鼻液5mg",
        "スピジア点鼻液7.5mg",
        "スピジア点鼻液10mg",
        "オルガドロン点眼・点耳・点鼻液0.1%",
        "リンデロン点眼・点耳・点鼻液0.1%"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_inhalation_anesthetic_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入麻酔液",
      "match": "substring",
      "base_form": "吸入液",
      "detail_form": "吸入麻酔液",
      "modifiers": [
        "麻酔"
      ],
      "priority": 48,
      "notes": null,
      "observed_count": 3,
      "examples": [
        "イソフルラン吸入麻酔液「VTRS」",
        "セボフレン吸入麻酔液",
        "スープレン吸入麻酔液"
      ],
      "confidence": "high",
      "display_form": "吸入麻酔液"
    },
    {
      "rule_id": "ext_inhalation_powder",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入粉末剤",
      "match": "substring",
      "base_form": "吸入粉末剤",
      "detail_form": "吸入粉末剤",
      "modifiers": [],
      "priority": 49,
      "notes": null,
      "observed_count": 7,
      "examples": [
        "ブデホル吸入粉末剤30吸入「JG」",
        "ブデホル吸入粉末剤30吸入「MYL」",
        "ブデホル吸入粉末剤30吸入「ニプロ」",
        "ブデホル吸入粉末剤60吸入「JG」",
        "ブデホル吸入粉末剤60吸入「MYL」"
      ],
      "confidence": "high",
      "display_form": "吸入粉末剤"
    },
    {
      "rule_id": "ext_inhalation_capsule",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入用カプセル",
      "match": "substring",
      "base_form": "吸入用カプセル",
      "detail_form": "吸入用カプセル",
      "modifiers": [],
      "priority": 50,
      "notes": null,
      "observed_count": 9,
      "examples": [
        "スピリーバ吸入用カプセル18μg",
        "オンブレス吸入用カプセル150μg",
        "シーブリ吸入用カプセル50μg",
        "ウルティブロ吸入用カプセル",
        "アテキュラ吸入用カプセル低用量"
      ],
      "confidence": "high",
      "display_form": "吸入用カプセル"
    },
    {
      "rule_id": "ext_inhalation_suspension",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入懸濁用",
      "match": "substring",
      "base_form": "吸入剤",
      "detail_form": "吸入懸濁用",
      "modifiers": [
        "懸濁用"
      ],
      "priority": 51,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "イナビル吸入懸濁用160mgセット"
      ],
      "confidence": "high",
      "display_form": "吸入懸濁用"
    },
    {
      "rule_id": "ext_inhalation_solution",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入液",
      "match": "substring",
      "base_form": "吸入液",
      "detail_form": "吸入液",
      "modifiers": [],
      "priority": 52,
      "notes": null,
      "observed_count": 18,
      "examples": [
        "セボフルラン吸入液",
        "トレプロスト吸入液1.74mg",
        "ムコフィリン吸入液20%",
        "ブロムヘキシン塩酸塩吸入液0.2%「タイヨー」",
        "ベネトリン吸入液0.5%"
      ],
      "confidence": "high",
      "display_form": "吸入液"
    },
    {
      "rule_id": "ext_inhalation_solution_for",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入用溶解液",
      "match": "substring",
      "base_form": "吸入液",
      "detail_form": "吸入用溶解液",
      "modifiers": [
        "溶解用"
      ],
      "priority": 53,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "アレベール吸入用溶解液0.125%"
      ],
      "confidence": "high",
      "display_form": "吸入用溶解液"
    },
    {
      "rule_id": "ext_inhalation_generic",
      "categories": [
        "外用薬"
      ],
      "pattern": "吸入",
      "match": "substring",
      "base_form": "吸入剤",
      "detail_form": "吸入剤",
      "modifiers": [],
      "priority": 54,
      "notes": "Fallback for inhaler/device names containing 吸入",
      "observed_count": 57,
      "examples": [
        "メプチンキッドエアー5μg吸入100回",
        "メプチンエアー10μg吸入100回",
        "メプチンスイングヘラー10μg吸入100回",
        "スピリーバ2.5μgレスピマット60吸入",
        "スピリーバ1.25μgレスピマット60吸入"
      ],
      "confidence": "medium",
      "display_form": "吸入剤"
    },
    {
      "rule_id": "ext_oily_cream",
      "categories": [
        "外用薬"
      ],
      "pattern": "油性クリーム",
      "match": "substring",
      "base_form": "クリーム",
      "detail_form": "油性クリーム",
      "modifiers": [
        "油性"
      ],
      "priority": 55,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ゼビアックス油性クリーム2%",
        "ヘパリン類似物質油性クリーム0.3%「ニプロ」",
        "ヘパリン類似物質油性クリーム0.3%「日医工」",
        "ヘパリン類似物質油性クリーム0.3%「ケンエー」"
      ],
      "confidence": "high",
      "display_form": "油性クリーム"
    },
    {
      "rule_id": "ext_oral_cream",
      "categories": [
        "外用薬"
      ],
      "pattern": "口腔用クリーム",
      "match": "substring",
      "base_form": "クリーム",
      "detail_form": "口腔用クリーム",
      "modifiers": [
        "口腔用"
      ],
      "priority": 56,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "デスパコーワ口腔用クリーム"
      ],
      "confidence": "high",
      "display_form": "口腔用クリーム"
    },
    {
      "rule_id": "ext_cream",
      "categories": [
        "外用薬"
      ],
      "pattern": "クリーム",
      "match": "substring",
      "base_form": "クリーム",
      "detail_form": "クリーム",
      "modifiers": [],
      "priority": 57,
      "notes": null,
      "observed_count": 122,
      "examples": [
        "エムラクリーム",
        "産婦人科用イソジンクリーム5%",
        "ゲーベンクリーム1%",
        "ゲンタシンクリーム0.1%",
        "ナジフロキサシン1%クリーム"
      ],
      "confidence": "high",
      "display_form": "クリーム"
    },
    {
      "rule_id": "ext_oral_ointment",
      "categories": [
        "外用薬"
      ],
      "pattern": "口腔用軟膏",
      "match": "substring",
      "base_form": "軟膏",
      "detail_form": "口腔用軟膏",
      "modifiers": [
        "口腔用"
      ],
      "priority": 58,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "アフタゾロン口腔用軟膏0.1%",
        "デキサメタゾン口腔用軟膏0.1%「NK」",
        "デキサメタゾン口腔用軟膏0.1%「日医工」",
        "オルテクサー口腔用軟膏0.1%"
      ],
      "confidence": "high",
      "display_form": "口腔用軟膏"
    },
    {
      "rule_id": "ext_ointment",
      "categories": [
        "外用薬"
      ],
      "pattern": "軟膏",
      "match": "substring",
      "base_form": "軟膏",
      "detail_form": "軟膏",
      "modifiers": [],
      "priority": 59,
      "notes": null,
      "observed_count": 162,
      "examples": [
        "ネオメドロールEE軟膏",
        "眼・耳科用リンデロンA軟膏",
        "デキサメタゾン軟膏口腔用0.1%「CH」",
        "プロクトセディル軟膏",
        "ヘモレックス軟膏"
      ],
      "confidence": "high",
      "display_form": "軟膏"
    },
    {
      "rule_id": "ext_lotion",
      "categories": [
        "外用薬"
      ],
      "pattern": "ローション",
      "match": "substring",
      "base_form": "ローション",
      "detail_form": "ローション",
      "modifiers": [],
      "priority": 60,
      "notes": null,
      "observed_count": 54,
      "examples": [
        "アポハイドローション20%",
        "ダラシンTローション1%",
        "ナジフロキサシン1%ローション",
        "アクアチムローション1%",
        "ゼビアックスローション2%"
      ],
      "confidence": "high",
      "display_form": "ローション"
    },
    {
      "rule_id": "ext_foam_spray",
      "categories": [
        "外用薬"
      ],
      "pattern": "外用泡状スプレー",
      "match": "substring",
      "base_form": "スプレー",
      "detail_form": "外用泡状スプレー",
      "modifiers": [
        "泡状"
      ],
      "priority": 61,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ヘパリン類似物質外用泡状スプレー0.3%「PP」",
        "ヘパリン類似物質外用泡状スプレー0.3%「ニットー」",
        "ヘパリン類似物質外用泡状スプレー0.3%「日本臓器」",
        "ヘパリン類似物質外用泡状スプレー0.3%「日医工」"
      ],
      "confidence": "high",
      "display_form": "外用泡状スプレー"
    },
    {
      "rule_id": "ext_pump_spray",
      "categories": [
        "外用薬"
      ],
      "pattern": "外用ポンプスプレー",
      "match": "substring",
      "base_form": "スプレー",
      "detail_form": "外用ポンプスプレー",
      "modifiers": [
        "ポンプ"
      ],
      "priority": 62,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "フェルビナク外用ポンプスプレー3%「ラクール」",
        "ケトコナゾール外用ポンプスプレー2%「NR」"
      ],
      "confidence": "high",
      "display_form": "外用ポンプスプレー"
    },
    {
      "rule_id": "ext_external_spray",
      "categories": [
        "外用薬"
      ],
      "pattern": "外用スプレー",
      "match": "substring",
      "base_form": "スプレー",
      "detail_form": "外用スプレー",
      "modifiers": [],
      "priority": 63,
      "notes": null,
      "observed_count": 8,
      "examples": [
        "ヘパリン類似物質外用スプレー0.3%「PP」",
        "ヘパリン類似物質外用スプレー0.3%「TCK」",
        "ヘパリン類似物質外用スプレー0.3%「サトウ」",
        "ヘパリン類似物質外用スプレー0.3%「日新」",
        "ヘパリン類似物質外用スプレー0.3%「YD」"
      ],
      "confidence": "high",
      "display_form": "外用スプレー"
    },
    {
      "rule_id": "ext_spray",
      "categories": [
        "外用薬"
      ],
      "pattern": "スプレー",
      "match": "substring",
      "base_form": "スプレー",
      "detail_form": "スプレー",
      "modifiers": [],
      "priority": 64,
      "notes": null,
      "observed_count": 7,
      "examples": [
        "キシロカインポンプスプレー8%",
        "リドカインポンプスプレー8%「日新」",
        "ニトロールスプレー1.25mg",
        "ミオコールスプレー0.3mg",
        "ボレースプレー1%"
      ],
      "confidence": "high",
      "display_form": "スプレー"
    },
    {
      "rule_id": "ext_rectal_foam",
      "categories": [
        "外用薬"
      ],
      "pattern": "注腸フォーム",
      "match": "substring",
      "base_form": "フォーム",
      "detail_form": "注腸フォーム",
      "modifiers": [
        "注腸"
      ],
      "priority": 65,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "レクタブル2mg注腸フォーム14回"
      ],
      "confidence": "high",
      "display_form": "注腸フォーム"
    },
    {
      "rule_id": "ext_gel",
      "categories": [
        "外用薬"
      ],
      "pattern": "ゲル",
      "match": "substring",
      "base_form": "ゲル",
      "detail_form": "ゲル",
      "modifiers": [],
      "priority": 66,
      "notes": null,
      "observed_count": 40,
      "examples": [
        "エクロックゲル5%",
        "ディビゲル1mg",
        "ワンクリノン腟用ゲル90mg",
        "イソジンゲル10%",
        "ポピヨドンゲル10%"
      ],
      "confidence": "high",
      "display_form": "ゲル"
    },
    {
      "rule_id": "ext_tape",
      "categories": [
        "外用薬"
      ],
      "pattern": "テープ",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "テープ",
      "modifiers": [],
      "priority": 67,
      "notes": null,
      "observed_count": 154,
      "examples": [
        "ジクトルテープ75mg",
        "ノルスパンテープ5mg",
        "ノルスパンテープ10mg",
        "ノルスパンテープ20mg",
        "ハルロピテープ8mg"
      ],
      "confidence": "high",
      "display_form": "貼付剤"
    },
    {
      "rule_id": "ext_poultice",
      "categories": [
        "外用薬"
      ],
      "pattern": "パップ",
      "match": "substring",
      "base_form": "パップ",
      "detail_form": "パップ",
      "modifiers": [],
      "priority": 68,
      "notes": null,
      "observed_count": 35,
      "examples": [
        "カトレップパップ70mg",
        "アコニップパップ70mg",
        "インサイドパップ70mg",
        "インテナースパップ70mg",
        "ラクティオンパップ70mg"
      ],
      "confidence": "high",
      "display_form": "パップ"
    },
    {
      "rule_id": "ext_oral_patch",
      "categories": [
        "外用薬"
      ],
      "pattern": "口腔用貼付剤",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "口腔用貼付剤",
      "modifiers": [
        "口腔用"
      ],
      "priority": 69,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "アフタッチ口腔用貼付剤25μg",
        "トリアムシノロンアセトニド口腔用貼付剤25μg「大正」"
      ],
      "confidence": "high",
      "display_form": "口腔用貼付剤"
    },
    {
      "rule_id": "ext_patch",
      "categories": [
        "外用薬"
      ],
      "pattern": "貼付剤",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "貼付剤",
      "modifiers": [],
      "priority": 70,
      "notes": null,
      "observed_count": 24,
      "examples": [
        "ツロブテロール(0.5mg)貼付剤",
        "ソフラチュール貼付剤10cm",
        "ソフラチュール貼付剤30cm",
        "インドメタシン(70mg)10cm×14cm貼付剤",
        "ケトプロフェン(30mg)10cm×14cm貼付剤"
      ],
      "confidence": "high",
      "display_form": "貼付剤"
    },
    {
      "rule_id": "ext_suppository",
      "categories": [
        "外用薬"
      ],
      "pattern": "坐剤",
      "match": "substring",
      "base_form": "坐剤",
      "detail_form": "坐剤",
      "modifiers": [],
      "priority": 71,
      "notes": null,
      "observed_count": 62,
      "examples": [
        "エスクレ坐剤「250」",
        "エスクレ坐剤「500」",
        "ブロマゼパム坐剤3mg「サンド」",
        "ダイアップ坐剤4",
        "ダイアップ坐剤6"
      ],
      "confidence": "high",
      "display_form": "坐剤"
    },
    {
      "rule_id": "ext_suppository_old",
      "categories": [
        "外用薬"
      ],
      "pattern": "坐薬",
      "match": "substring",
      "base_form": "坐剤",
      "detail_form": "坐剤",
      "modifiers": [],
      "priority": 72,
      "notes": "Legacy wording normalized to 坐剤",
      "observed_count": 1,
      "examples": [
        "プロクトセディル坐薬"
      ],
      "confidence": "high",
      "display_form": "坐剤"
    },
    {
      "rule_id": "ext_vaginal_capsule",
      "categories": [
        "外用薬"
      ],
      "pattern": "腟用カプセル",
      "match": "substring",
      "base_form": "腟用カプセル",
      "detail_form": "腟用カプセル",
      "modifiers": [],
      "priority": 73,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ウトロゲスタン腟用カプセル200mg"
      ],
      "confidence": "high",
      "display_form": "腟用カプセル"
    },
    {
      "rule_id": "ext_vaginal_tablet",
      "categories": [
        "外用薬"
      ],
      "pattern": "腟錠",
      "match": "substring",
      "base_form": "腟錠",
      "detail_form": "腟錠",
      "modifiers": [],
      "priority": 76,
      "notes": null,
      "observed_count": 14,
      "examples": [
        "ルティナス腟錠100mg",
        "クロマイ腟錠100mg",
        "クロラムフェニコール腟錠100mg「F」",
        "エストリール腟錠0.5mg",
        "クロトリマゾール腟錠100mg「F」"
      ],
      "confidence": "high",
      "display_form": "腟錠"
    },
    {
      "rule_id": "ext_vaginal_tablet2",
      "categories": [
        "外用薬"
      ],
      "pattern": "腟用錠",
      "match": "substring",
      "base_form": "腟錠",
      "detail_form": "腟錠",
      "modifiers": [],
      "priority": 77,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ホーリンV腟用錠1mg"
      ],
      "confidence": "high",
      "display_form": "腟錠"
    },
    {
      "rule_id": "ext_enema",
      "categories": [
        "外用薬"
      ],
      "pattern": "浣腸液",
      "match": "substring",
      "base_form": "浣腸液",
      "detail_form": "浣腸液",
      "modifiers": [],
      "priority": 79,
      "notes": null,
      "observed_count": 13,
      "examples": [
        "グリセリン浣腸液50%「東豊」",
        "グリセリン浣腸液50%「ケンエー」",
        "グリセリン浣腸液50%「ムネ」30mL",
        "グリセリン浣腸液50%「ムネ」60mL",
        "グリセリン浣腸液50%「ムネ」120mL"
      ],
      "confidence": "high",
      "display_form": "浣腸液"
    },
    {
      "rule_id": "ext_gargle_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "うがい液",
      "match": "substring",
      "base_form": "うがい液",
      "detail_form": "うがい液",
      "modifiers": [],
      "priority": 80,
      "notes": null,
      "observed_count": 7,
      "examples": [
        "アズノールうがい液4%",
        "アズレイうがい液4%",
        "アズレンうがい液4%「ケンエー」",
        "アズレンうがい液4%「TSU」",
        "アズレンうがい液4%「TOA」"
      ],
      "confidence": "high",
      "display_form": "うがい液"
    },
    {
      "rule_id": "ext_gargle_powder",
      "categories": [
        "外用薬"
      ],
      "pattern": "含嗽用散",
      "match": "substring",
      "base_form": "含嗽剤",
      "detail_form": "含嗽用散",
      "modifiers": [
        "散"
      ],
      "priority": 81,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "アズレン含嗽用散0.4%「トーワ」"
      ],
      "confidence": "high",
      "display_form": "含嗽用散"
    },
    {
      "rule_id": "ext_gargle_granule",
      "categories": [
        "外用薬"
      ],
      "pattern": "含嗽用顆粒",
      "match": "substring",
      "base_form": "含嗽剤",
      "detail_form": "含嗽用顆粒",
      "modifiers": [
        "顆粒"
      ],
      "priority": 82,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "アズレン含嗽用顆粒0.4%「ツルハラ」"
      ],
      "confidence": "high",
      "display_form": "含嗽用顆粒"
    },
    {
      "rule_id": "ext_troche",
      "categories": [
        "外用薬"
      ],
      "pattern": "トローチ",
      "match": "substring",
      "base_form": "トローチ",
      "detail_form": "トローチ",
      "modifiers": [],
      "priority": 83,
      "notes": null,
      "observed_count": 5,
      "examples": [
        "アクロマイシントローチ15mg",
        "セチルピリジニウム塩化物トローチ2mg「イワキ」",
        "SPトローチ0.25mg「明治」",
        "オラドールSトローチ0.5mg",
        "オラドールトローチ0.5mg"
      ],
      "confidence": "high",
      "display_form": "トローチ"
    },
    {
      "rule_id": "ext_shampoo",
      "categories": [
        "外用薬"
      ],
      "pattern": "シャンプー",
      "match": "substring",
      "base_form": "シャンプー",
      "detail_form": "シャンプー",
      "modifiers": [],
      "priority": 84,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "コムクロシャンプー0.05%"
      ],
      "confidence": "high",
      "display_form": "シャンプー"
    },
    {
      "rule_id": "ext_liniment",
      "categories": [
        "外用薬"
      ],
      "pattern": "リニメント",
      "match": "substring",
      "base_form": "リニメント",
      "detail_form": "リニメント",
      "modifiers": [],
      "priority": 85,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "フェノール・亜鉛華リニメント",
        "フェノール・亜鉛華リニメント「ニッコー」"
      ],
      "confidence": "high",
      "display_form": "リニメント"
    },
    {
      "rule_id": "ext_paste",
      "categories": [
        "外用薬"
      ],
      "pattern": "パスタ",
      "match": "substring",
      "base_form": "パスタ",
      "detail_form": "パスタ",
      "modifiers": [],
      "priority": 86,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "スクロードパスタ"
      ],
      "confidence": "high",
      "display_form": "パスタ"
    },
    {
      "rule_id": "ext_jelly",
      "categories": [
        "外用薬"
      ],
      "pattern": "ゼリー",
      "match": "substring",
      "base_form": "ゼリー",
      "detail_form": "ゼリー",
      "modifiers": [],
      "priority": 87,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "キシロカインゼリー2%",
        "リドカイン塩酸塩ゼリー2%「日新」"
      ],
      "confidence": "high",
      "display_form": "ゼリー"
    },
    {
      "rule_id": "ext_film",
      "categories": [
        "外用薬"
      ],
      "pattern": "フィルム",
      "match": "substring",
      "base_form": "フィルム",
      "detail_form": "フィルム",
      "modifiers": [],
      "priority": 88,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ゼルフィルム",
        "眼科用ゼルフィルム"
      ],
      "confidence": "high",
      "display_form": "フィルム"
    },
    {
      "rule_id": "ext_external_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "外用液",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "外用液",
      "modifiers": [],
      "priority": 89,
      "notes": null,
      "observed_count": 27,
      "examples": [
        "マイトマイシン眼科外用液用2mg",
        "ポビドンヨード外用液10%「東海」",
        "ポビドンヨード外用液10%「オオサキ」",
        "ポビドンヨード外用液10%「日新」",
        "ポビドンヨード外用液10%「明治」"
      ],
      "confidence": "high",
      "display_form": "外用液"
    },
    {
      "rule_id": "inj_vitreous_kit",
      "categories": [
        "注射薬"
      ],
      "pattern": "硝子体内注射用キット",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 90,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 8,
      "examples": [
        "ルセンティス硝子体内注射用キット10mg/mL",
        "アイリーア硝子体内注射用キット40mg/mL",
        "アフリベルセプト硝子体内注射用キット40mg/mL「バイエル」",
        "アイリーア8mg硝子体内注射用キット114.3mg/mL",
        "ベオビュ硝子体内注射用キット120mg/mL"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_vitreous_liquid",
      "categories": [
        "注射薬"
      ],
      "pattern": "硝子体内注射液",
      "match": "substring",
      "base_form": "注射",
      "detail_form": "注射液",
      "modifiers": [],
      "priority": 91,
      "notes": "硝子体内 is administration route; 注射液 is retained as physical dosage form.",
      "observed_count": 6,
      "examples": [
        "ルセンティス硝子体内注射液10mg/mL",
        "アイリーア硝子体内注射液40mg/mL",
        "アイリーア8mg硝子体内注射液114.3mg/mL",
        "バビースモ硝子体内注射液120mg/mL",
        "アイザベイ硝子体内注射液20mg/mL"
      ],
      "confidence": "high",
      "display_form": "注射液"
    },
    {
      "rule_id": "inj_pleural_suspension",
      "categories": [
        "注射薬"
      ],
      "pattern": "胸膜腔内注入用懸濁剤",
      "match": "substring",
      "base_form": "懸濁剤",
      "detail_form": "懸濁剤",
      "modifiers": [],
      "priority": 92,
      "notes": "胸膜腔内 is administration route; 懸濁剤 is retained as physical dosage form.",
      "observed_count": 1,
      "examples": [
        "ユニタルク胸膜腔内注入用懸濁剤4g"
      ],
      "confidence": "high",
      "display_form": "懸濁剤"
    },
    {
      "rule_id": "inj_iv_drip_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "点滴静注用",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 93,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 209,
      "examples": [
        "フィコンパ点滴静注用2mg",
        "テッペーザ点滴静注用500mg",
        "ドブトレックスキット点滴静注用200mg",
        "ドブトレックスキット点滴静注用600mg",
        "オノアクト点滴静注用50mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_iv_drip",
      "categories": [
        "注射薬"
      ],
      "pattern": "点滴静注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 94,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 319,
      "examples": [
        "イーケプラ点滴静注500mg",
        "レベチラセタム点滴静注500mg「アメル」",
        "レベチラセタム点滴静注500mg「日新」",
        "レベチラセタム点滴静注500mg「明治」",
        "ビムパット点滴静注200mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_iv_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "静注用",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 95,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 268,
      "examples": [
        "ケタラール静注用200mg",
        "ケタラール静注用50mg",
        "アネレム静注用50mg",
        "アネレム静注用20mg",
        "ノーベルバール静注用250mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_iv",
      "categories": [
        "注射薬"
      ],
      "pattern": "静注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 96,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 269,
      "examples": [
        "プロポフォール1%静注20mL「日医工」",
        "プロポフォール静注1%20mL「FK」",
        "プロポフォール静注1%20mL「マルイシ」",
        "プロポフォール1%静注20mL「VTRS」",
        "プロポフォール1%静注50mL「日医工」"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_im_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "筋注用",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 97,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 34,
      "examples": [
        "ケタラール筋注用500mg",
        "リスパダール コンスタ筋注用25mg",
        "リスパダール コンスタ筋注用37.5mg",
        "リスパダール コンスタ筋注用50mg",
        "ジプレキサ筋注用10mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_im",
      "categories": [
        "注射薬"
      ],
      "pattern": "筋注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 98,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 44,
      "examples": [
        "ケトプロフェン筋注50mg「日新」",
        "ピーゼットシー筋注2mg",
        "ノバミン筋注5mg",
        "フルデカシン筋注25mg",
        "ドグマチール筋注100mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_sc_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "皮下注用",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 99,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 30,
      "examples": [
        "エアウィン皮下注用45mg",
        "エアウィン皮下注用60mg",
        "ゾレア皮下注用150mg",
        "テリボン皮下注用56.5μg",
        "サンドスタチン皮下注用50μg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_sc",
      "categories": [
        "注射薬"
      ],
      "pattern": "皮下注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 100,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 297,
      "examples": [
        "アポカイン皮下注30mg",
        "ヴィアレブ配合持続皮下注",
        "エムガルティ皮下注120mgシリンジ",
        "エムガルティ皮下注120mgオートインジェクター",
        "ケシンプタ皮下注20mgペン"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_joint",
      "categories": [
        "注射薬"
      ],
      "pattern": "関節注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 101,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 9,
      "examples": [
        "ヒアルロン酸ナトリウム関節注25mg「日医工」",
        "ヒアルロン酸Na関節注25mg「日新」",
        "アルツディスポ関節注25mg",
        "ヒアルロン酸Na関節注25mgシリンジ「NP」",
        "ヒアルロン酸Na関節注25mgシリンジ「トーワ」"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_intrathecal",
      "categories": [
        "注射薬"
      ],
      "pattern": "髄注",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 102,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 8,
      "examples": [
        "スピンラザ髄注12mg",
        "スピンラザ髄注28mg",
        "スピンラザ髄注50mg",
        "クアルソディ髄注100mg",
        "ギャバロン髄注0.005%"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_arterial_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "動注用",
      "match": "substring",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 103,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 4,
      "examples": [
        "ウロナーゼ冠動注用12万単位",
        "動注用アイエーコール100mg",
        "動注用アイエーコール50mg",
        "ミリプラ動注用70mg"
      ],
      "confidence": "high",
      "display_form": null
    },
    {
      "rule_id": "inj_injection_for",
      "categories": [
        "注射薬"
      ],
      "pattern": "注射用",
      "match": "substring",
      "base_form": "注射",
      "detail_form": "注射用",
      "modifiers": [],
      "priority": 105,
      "notes": null,
      "observed_count": 211,
      "examples": [
        "注射用チオペンタールナトリウム",
        "注射用チアミラールナトリウム",
        "イソゾール注射用0.5g",
        "注射用スキサメトニウム塩化物",
        "注射用アセチルコリン塩化物"
      ],
      "confidence": "high",
      "display_form": "注射用"
    },
    {
      "rule_id": "inj_injection_liquid",
      "categories": [
        "注射薬"
      ],
      "pattern": "注射液",
      "match": "substring",
      "base_form": "注射",
      "detail_form": "注射液",
      "modifiers": [],
      "priority": 106,
      "notes": null,
      "observed_count": 451,
      "examples": [
        "ドロレプタン注射液25mg",
        "ドルミカム注射液10mg",
        "ミダゾラム注射液10mg「NIG」",
        "ジアゼパム注射液5mg「NIG」",
        "ホリゾン注射液10mg"
      ],
      "confidence": "high",
      "display_form": "注射液"
    },
    {
      "rule_id": "dent_inj_cartridge",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "注射液(カートリッジ)",
      "match": "substring",
      "base_form": "歯科用注射",
      "detail_form": "歯科用注射液",
      "modifiers": [],
      "priority": 107,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "キシレステシンA注射液(カートリッジ)"
      ],
      "confidence": "high",
      "display_form": "歯科用注射液"
    },
    {
      "rule_id": "dent_cartridge",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "カートリッジ",
      "match": "substring",
      "base_form": "歯科用注射",
      "detail_form": "歯科用カートリッジ",
      "modifiers": [],
      "priority": 108,
      "notes": null,
      "observed_count": 8,
      "examples": [
        "オーラ注歯科用カートリッジ1.8mL",
        "オーラ注歯科用カートリッジ1.0mL",
        "歯科用キシロカインカートリッジ",
        "エピリド配合注歯科用カートリッジ1.8mL",
        "エピリド配合注歯科用カートリッジ1.0mL"
      ],
      "confidence": "high",
      "display_form": "歯科用カートリッジ"
    },
    {
      "rule_id": "dent_jelly",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "歯科用ゼリー",
      "match": "substring",
      "base_form": "ゼリー",
      "detail_form": "歯科用ゼリー",
      "modifiers": [
        "歯科用"
      ],
      "priority": 109,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ビーゾカイン歯科用ゼリー20%"
      ],
      "confidence": "high",
      "display_form": "歯科用ゼリー"
    },
    {
      "rule_id": "dent_gel",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "ゲル",
      "match": "substring",
      "base_form": "ゲル",
      "detail_form": "歯科用ゲル",
      "modifiers": [
        "歯科用"
      ],
      "priority": 110,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ジンジカインゲル20%",
        "ハリケインゲル歯科用20%"
      ],
      "confidence": "high",
      "display_form": "歯科用ゲル"
    },
    {
      "rule_id": "dent_liquid",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "リキッド",
      "match": "substring",
      "base_form": "液",
      "detail_form": "歯科用リキッド",
      "modifiers": [
        "歯科用"
      ],
      "priority": 111,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ハリケインリキッド歯科用20%"
      ],
      "confidence": "high",
      "display_form": "歯科用リキッド"
    },
    {
      "rule_id": "dent_paste",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "パスタ",
      "match": "substring",
      "base_form": "パスタ",
      "detail_form": "歯科用パスタ",
      "modifiers": [
        "歯科用"
      ],
      "priority": 112,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ネオザロカインパスタ",
        "プロネスパスタアロマ"
      ],
      "confidence": "high",
      "display_form": "歯科用パスタ"
    },
    {
      "rule_id": "dent_ointment",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "歯科用軟膏",
      "match": "substring",
      "base_form": "軟膏",
      "detail_form": "歯科用軟膏",
      "modifiers": [
        "歯科用"
      ],
      "priority": 113,
      "notes": null,
      "observed_count": 3,
      "examples": [
        "テトラサイクリン・プレステロン歯科用軟膏",
        "ペリオクリン歯科用軟膏",
        "ミノサイクリン塩酸塩歯科用軟膏2%「昭和」"
      ],
      "confidence": "high",
      "display_form": "歯科用軟膏"
    },
    {
      "rule_id": "dent_oral_ointment",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "口腔用軟膏",
      "match": "substring",
      "base_form": "軟膏",
      "detail_form": "口腔用軟膏",
      "modifiers": [
        "口腔用"
      ],
      "priority": 114,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ヒノポロン口腔用軟膏"
      ],
      "confidence": "high",
      "display_form": "口腔用軟膏"
    },
    {
      "rule_id": "dent_insert",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "歯科用挿入剤",
      "match": "substring",
      "base_form": "挿入剤",
      "detail_form": "歯科用挿入剤",
      "modifiers": [
        "歯科用"
      ],
      "priority": 115,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "オキシテトラコーン歯科用挿入剤5mg"
      ],
      "confidence": "high",
      "display_form": "歯科用挿入剤"
    },
    {
      "rule_id": "dent_gargle_powder",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "含嗽用散",
      "match": "substring",
      "base_form": "含嗽剤",
      "detail_form": "含嗽用散",
      "modifiers": [
        "歯科用",
        "散"
      ],
      "priority": 116,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "デンターグル含嗽用散20mg/包"
      ],
      "confidence": "high",
      "display_form": "含嗽用散"
    },
    {
      "rule_id": "dent_gargle_liquid",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "うがい液",
      "match": "substring",
      "base_form": "うがい液",
      "detail_form": "うがい液",
      "modifiers": [
        "歯科用"
      ],
      "priority": 117,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ベンゼトニウム塩化物うがい液0.2%「KYS」",
        "ネオステリングリーンうがい液0.2%"
      ],
      "confidence": "high",
      "display_form": "うがい液"
    },
    {
      "rule_id": "dent_liquid_kit",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "歯科用液キット",
      "match": "substring",
      "base_form": "液",
      "detail_form": "歯科用液キット",
      "modifiers": [
        "歯科用"
      ],
      "priority": 118,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "リグロス歯科用液キット600μg",
        "リグロス歯科用液キット1200μg"
      ],
      "confidence": "high",
      "display_form": "歯科用液キット"
    },
    {
      "rule_id": "dent_liquid2",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "歯科用TDゼット液",
      "match": "substring",
      "base_form": "液",
      "detail_form": "歯科用液",
      "modifiers": [
        "歯科用"
      ],
      "priority": 119,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "歯科用TDゼット液"
      ],
      "confidence": "high",
      "display_form": "歯科用液"
    },
    {
      "rule_id": "oral_elixir",
      "categories": [
        "内用薬"
      ],
      "pattern": "エリキシル",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "エリキシル",
      "modifiers": [
        "エリキシル"
      ],
      "priority": 120,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "フェノバールエリキシル0.4%",
        "ジゴシンエリキシル0.05mg/mL",
        "デキサメタゾンエリキシル0.01%「日新」",
        "K.C.L.エリキシル(10w/v%)"
      ],
      "confidence": "high",
      "display_form": "エリキシル"
    },
    {
      "rule_id": "oral_viscous",
      "categories": [
        "内用薬"
      ],
      "pattern": "ビスカス",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "ビスカス",
      "modifiers": [
        "粘稠"
      ],
      "priority": 121,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "キシロカインビスカス2%",
        "リドカイン塩酸塩ビスカス2%「日新」"
      ],
      "confidence": "high",
      "display_form": "ビスカス"
    },
    {
      "rule_id": "oral_generic_internal_preparation",
      "categories": [
        "内用薬"
      ],
      "pattern": "内用剤",
      "match": "substring",
      "base_form": "内用剤",
      "detail_form": "内用剤",
      "modifiers": [],
      "priority": 122,
      "notes": null,
      "observed_count": 10,
      "examples": [
        "モビコール配合内用剤LD",
        "モビコール配合内用剤HD",
        "エレンタール配合内用剤",
        "エレンタールP乳幼児用配合内用剤",
        "ヘパンED配合内用剤"
      ],
      "confidence": "high",
      "display_form": "内用剤"
    },
    {
      "rule_id": "oral_microgranule",
      "categories": [
        "内用薬"
      ],
      "pattern": "微粒",
      "match": "substring",
      "base_form": "細粒",
      "detail_form": "微粒",
      "modifiers": [
        "微粒"
      ],
      "priority": 123,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ラックビー微粒N"
      ],
      "confidence": "high",
      "display_form": "微粒"
    },
    {
      "rule_id": "oral_drops",
      "categories": [
        "内用薬"
      ],
      "pattern": "滴(?:\\\\d|\\\\.|%|$)",
      "match": "regex",
      "base_form": "滴剤",
      "detail_form": "滴剤",
      "modifiers": [],
      "priority": 124,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "チョコラA滴0.1万単位/滴"
      ],
      "confidence": "high",
      "display_form": "滴剤"
    },
    {
      "rule_id": "ext_oral_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "口腔用液",
      "match": "substring",
      "base_form": "口腔用液",
      "detail_form": "口腔用液",
      "modifiers": [],
      "priority": 125,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ブコラム口腔用液2.5mg",
        "ブコラム口腔用液5mg",
        "ブコラム口腔用液7.5mg",
        "ブコラム口腔用液10mg"
      ],
      "confidence": "high",
      "display_form": "口腔用液"
    },
    {
      "rule_id": "ext_patch_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "パッチ",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "パッチ",
      "modifiers": [],
      "priority": 126,
      "notes": null,
      "observed_count": 31,
      "examples": [
        "ニュープロパッチ2.25mg",
        "ニュープロパッチ4.5mg",
        "ニュープロパッチ9mg",
        "ニュープロパッチ13.5mg",
        "ニュープロパッチ18mg"
      ],
      "confidence": "high",
      "display_form": "貼付剤"
    },
    {
      "rule_id": "ext_tts",
      "categories": [
        "外用薬"
      ],
      "pattern": "TTS",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "TTS",
      "modifiers": [
        "経皮"
      ],
      "priority": 127,
      "notes": null,
      "observed_count": 4,
      "examples": [
        "ニトロダームTTS25mg",
        "ニコチネルTTS10",
        "ニコチネルTTS20",
        "ニコチネルTTS30"
      ],
      "confidence": "high",
      "display_form": "TTS"
    },
    {
      "rule_id": "ext_eye_ear_nose_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼科耳鼻科用液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "眼科耳鼻科用液",
      "modifiers": [],
      "priority": 128,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ビジュアリン眼科耳鼻科用液0.1%",
        "リノロサール眼科耳鼻科用液0.1%"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_eye_ear_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼科耳科用液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "眼科耳科用液",
      "modifiers": [],
      "priority": 129,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ロメフロンミニムス眼科耳科用液0.3%"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_ear_nose_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "耳鼻科用液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "耳鼻科用液",
      "modifiers": [],
      "priority": 130,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ベタメタゾンリン酸エステルNa・PF眼耳鼻科用液0.1%「日点」"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_ear_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "耳科用液",
      "match": "substring",
      "base_form": "耳科用液",
      "detail_form": "耳科用液",
      "modifiers": [],
      "priority": 131,
      "notes": null,
      "observed_count": 5,
      "examples": [
        "クロロマイセチン耳科用液0.5%",
        "ジオクチルソジウムスルホサクシネート耳科用液5%「CEO」",
        "タリビッド耳科用液0.3%",
        "ロメフロン耳科用液0.3%",
        "コムレクス耳科用液1.5%"
      ],
      "confidence": "high",
      "display_form": "耳科用液"
    },
    {
      "rule_id": "ext_eye_viscoelastic",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼粘弾剤",
      "match": "substring",
      "base_form": "眼粘弾剤",
      "detail_form": "眼粘弾剤",
      "modifiers": [],
      "priority": 132,
      "notes": null,
      "observed_count": 30,
      "examples": [
        "ヒーロン眼粘弾剤1%シリンジ0.4mL",
        "ヒアルロン酸Na0.4眼粘弾剤1%HV「センジュ」",
        "ヒアルロン酸Na0.4眼粘弾剤1%「アルコン」",
        "ヒアルロン酸Na0.4眼粘弾剤1%「生化学」",
        "ヒアルロン酸Na0.4眼粘弾剤1%「NIG」"
      ],
      "confidence": "high",
      "display_form": "眼粘弾剤"
    },
    {
      "rule_id": "ext_eye_irrigation",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼灌流液",
      "match": "substring",
      "base_form": "眼灌流液",
      "detail_form": "眼灌流液",
      "modifiers": [],
      "priority": 133,
      "notes": null,
      "observed_count": 5,
      "examples": [
        "ビーエスエスプラス500眼灌流液0.0184%",
        "オキシグルタチオン眼灌流液0.0184%キット「センジュ」",
        "オペガードMA眼灌流液"
      ],
      "confidence": "high",
      "display_form": "眼灌流液"
    },
    {
      "rule_id": "ext_eye_wash",
      "categories": [
        "外用薬"
      ],
      "pattern": "洗眼液",
      "match": "substring",
      "base_form": "液剤",
      "detail_form": "洗眼液",
      "modifiers": [],
      "priority": 134,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "PA・ヨード点眼・洗眼液"
      ],
      "confidence": "high",
      "display_form": "液剤"
    },
    {
      "rule_id": "ext_eye_reconstituted",
      "categories": [
        "外用薬"
      ],
      "pattern": "点眼用",
      "match": "substring",
      "base_form": "点眼液",
      "detail_form": "点眼用",
      "modifiers": [
        "用時調製"
      ],
      "priority": 135,
      "notes": null,
      "observed_count": 3,
      "examples": [
        "ベストロン点眼用0.5%",
        "カタリンK点眼用0.005%",
        "カタリン点眼用0.005%"
      ],
      "confidence": "high",
      "display_form": "点眼用"
    },
    {
      "rule_id": "ext_nasal_powder",
      "categories": [
        "外用薬"
      ],
      "pattern": "点鼻粉末",
      "match": "substring",
      "base_form": "点鼻粉末剤",
      "detail_form": "点鼻粉末剤",
      "modifiers": [],
      "priority": 136,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "エリザス点鼻粉末200μg28噴霧用",
        "バクスミー点鼻粉末剤3mg"
      ],
      "confidence": "high",
      "display_form": "点鼻粉末剤"
    },
    {
      "rule_id": "ext_nasal_powder2",
      "categories": [
        "外用薬"
      ],
      "pattern": "鼻用パウダー",
      "match": "substring",
      "base_form": "点鼻粉末剤",
      "detail_form": "鼻用パウダー",
      "modifiers": [],
      "priority": 137,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ベクロメタゾン鼻用パウダー25μg「トーワ」"
      ],
      "confidence": "high",
      "display_form": "鼻用パウダー"
    },
    {
      "rule_id": "ext_aerosol_old",
      "categories": [
        "外用薬"
      ],
      "pattern": "エロゾル",
      "match": "substring",
      "base_form": "エアゾール",
      "detail_form": "エロゾル",
      "modifiers": [],
      "priority": 138,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ベロテックエロゾル100",
        "アトロベントエロゾル20μg"
      ],
      "confidence": "high",
      "display_form": "エロゾル"
    },
    {
      "rule_id": "ext_gargle_gargle",
      "categories": [
        "外用薬"
      ],
      "pattern": "ガーグル",
      "match": "substring",
      "base_form": "うがい液",
      "detail_form": "ガーグル液",
      "modifiers": [],
      "priority": 139,
      "notes": null,
      "observed_count": 9,
      "examples": [
        "ポピヨドンガーグル7%",
        "イソジンガーグル液7%",
        "ポビドンヨードガーグル液7%「東海」",
        "ポビドンヨードガーグル7%「メタル」",
        "ポピラールガーグル7%"
      ],
      "confidence": "high",
      "display_form": "ガーグル液"
    },
    {
      "rule_id": "ext_rectal_generic",
      "categories": [
        "外用薬"
      ],
      "pattern": "注腸",
      "match": "substring",
      "base_form": "注腸剤",
      "detail_form": "注腸剤",
      "modifiers": [],
      "priority": 140,
      "notes": null,
      "observed_count": 6,
      "examples": [
        "エスクレ注腸用キット「500」",
        "ペンタサ注腸1g",
        "メサラジン注腸1g「ケンエー」",
        "ステロネマ注腸3mg",
        "ステロネマ注腸1.5mg"
      ],
      "confidence": "high",
      "display_form": "注腸剤"
    },
    {
      "rule_id": "ext_airway_instillation",
      "categories": [
        "外用薬"
      ],
      "pattern": "気管注入用",
      "match": "substring",
      "base_form": "気管注入剤",
      "detail_form": "気管注入剤",
      "modifiers": [],
      "priority": 141,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "サーファクテン気管注入用120mg"
      ],
      "confidence": "high",
      "display_form": "気管注入剤"
    },
    {
      "rule_id": "ext_wipe",
      "categories": [
        "外用薬"
      ],
      "pattern": "ワイプ",
      "match": "substring",
      "base_form": "ワイプ",
      "detail_form": "ワイプ",
      "modifiers": [],
      "priority": 142,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "ラピフォートワイプ2.5%"
      ],
      "confidence": "high",
      "display_form": "ワイプ"
    },
    {
      "rule_id": "ext_generic_irrigation",
      "categories": [
        "外用薬"
      ],
      "pattern": "灌流液",
      "match": "substring",
      "base_form": "灌流液",
      "detail_form": "灌流液",
      "modifiers": [],
      "priority": 143,
      "notes": null,
      "observed_count": 2,
      "examples": [
        "ウロマチックS泌尿器科用灌流液3%",
        "アルスロマチック関節手術用灌流液"
      ],
      "confidence": "high",
      "display_form": "灌流液"
    },
    {
      "rule_id": "dent_jelly_generic",
      "categories": [
        "歯科用薬剤"
      ],
      "pattern": "ゼリー",
      "match": "substring",
      "base_form": "ゼリー",
      "detail_form": "歯科用ゼリー",
      "modifiers": [
        "歯科用"
      ],
      "priority": 145,
      "notes": null,
      "observed_count": 1,
      "examples": [
        "歯科用TDゼット・ゼリー"
      ],
      "confidence": "high",
      "display_form": "歯科用ゼリー"
    },
    {
      "rule_id": "oral_gel_oraluse_variant",
      "categories": [
        "内用薬"
      ],
      "pattern": "ゲル経口用",
      "match": "substring",
      "base_form": "ゲル",
      "detail_form": "経口用ゲル",
      "display_form": "経口用ゲル",
      "modifiers": [],
      "confidence": "high",
      "priority": 200,
      "observed_count": 1,
      "examples": [
        "フロリードゲル経口用2%"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_fluid_extract",
      "categories": [
        "内用薬"
      ],
      "pattern": "流エキス",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "流エキス",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 201,
      "observed_count": 2,
      "examples": [
        "コンズランゴ流エキス",
        "カスカラサグラダ流エキス(司生堂)"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_tincture",
      "categories": [
        "内用薬"
      ],
      "pattern": "チンキ",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "チンキ",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 202,
      "observed_count": 5,
      "examples": [
        "苦味チンキ",
        "苦味チンキ「ニッコー」",
        "トウヒチンキ",
        "ホミカチンキ",
        "アヘンチンキ"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_water_preparation",
      "categories": [
        "内用薬"
      ],
      "pattern": "水(?=(?:\\d|%|「|\\(|〈|[A-Z]|\\s|$))",
      "match": "regex",
      "base_form": "内用液",
      "detail_form": "水剤",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "notes": "水和物・無水・抱水等を避けるため終端側のみ",
      "priority": 203,
      "observed_count": 22,
      "examples": [
        "キョウニン水",
        "キョウニン水 シオエ",
        "キョウニン水〈ハチ〉",
        "キョウニン水「マルイシ」",
        "キョウニン水(山善)"
      ]
    },
    {
      "rule_id": "oral_oil_preparation",
      "categories": [
        "内用薬"
      ],
      "pattern": "油(?=(?:\\d|%|「|\\(|〈|\\s|$))",
      "match": "regex",
      "base_form": "内用液",
      "detail_form": "油剤",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 204,
      "observed_count": 13,
      "examples": [
        "ケイヒ油",
        "ヒマシ油",
        "ヒマシ油「東海」",
        "ヒマシ油(山善)",
        "ヒマシ油「ニッコー」"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_spirit_preparation",
      "categories": [
        "内用薬"
      ],
      "pattern": "精(?=(?:\\d|%|「|$))",
      "match": "regex",
      "base_form": "内用液",
      "detail_form": "精剤",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "medium",
      "priority": 205,
      "observed_count": 1,
      "examples": [
        "アンモニア・ウイキョウ精"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_liquid_brandword",
      "categories": [
        "内用薬"
      ],
      "pattern": "リキッド",
      "match": "substring",
      "base_form": "内用液",
      "detail_form": "液",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 206,
      "observed_count": 1,
      "examples": [
        "エンシュア・リキッド"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_liquid_generic",
      "categories": [
        "内用薬"
      ],
      "pattern": "(?<!液化)液(?=(?:\\d|\\.|%|「|\\(|〈|\\s|$))",
      "match": "regex",
      "base_form": "内用液",
      "detail_form": "液",
      "display_form": "内用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 207,
      "observed_count": 8,
      "examples": [
        "アンブロキソール塩酸塩0.75%液",
        "サリパラ液",
        "ピコスルファートナトリウム0.75%液",
        "酢酸カリウム液「司生堂」",
        "トレーランG液50g"
      ],
      "notes": null
    },
    {
      "rule_id": "oral_round_pill_explicit",
      "categories": [
        "内用薬"
      ],
      "pattern": "丸(?=(?:\\d|mg|「|M$|$))",
      "match": "regex",
      "base_form": "丸剤",
      "detail_form": "丸剤",
      "display_form": "丸剤",
      "modifiers": [],
      "confidence": "medium",
      "priority": 208,
      "observed_count": 2,
      "examples": [
        "ヨウ化カリウム丸50mg「日医工」",
        "ウチダの八味丸M"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_bladder_instillation_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "膀胱内注入液",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "膀胱内注入液",
      "display_form": "膀胱内注入液",
      "modifiers": [],
      "confidence": "high",
      "priority": 209,
      "observed_count": 2,
      "examples": [
        "ジムソ膀胱内注入液50%",
        "エドスチラドリン膀胱内注入液"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_eye_nose_use_liquid_variant",
      "categories": [
        "外用薬"
      ],
      "pattern": "点眼・点鼻用.*液",
      "match": "regex",
      "base_form": "液剤",
      "detail_form": "点眼・点鼻用液",
      "display_form": "液剤",
      "modifiers": [],
      "confidence": "high",
      "priority": 210,
      "observed_count": 1,
      "examples": [
        "点眼・点鼻用リンデロンA液"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_spray_liquid_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "噴霧液",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "噴霧液",
      "display_form": "噴霧液",
      "modifiers": [
        "噴霧"
      ],
      "confidence": "high",
      "priority": 211,
      "observed_count": 1,
      "examples": [
        "ロキソプロフェンナトリウム1%噴霧液"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_aerosol_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "エアゾール",
      "match": "substring",
      "base_form": "エアゾール",
      "detail_form": "エアゾール",
      "display_form": "エアゾール",
      "modifiers": [],
      "confidence": "high",
      "priority": 212,
      "observed_count": 3,
      "examples": [
        "キュバール50エアゾール",
        "キュバール100エアゾール",
        "サリベートエアゾール"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_oral_cavity_tablet",
      "categories": [
        "外用薬"
      ],
      "pattern": "錠口腔用",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "口腔用錠",
      "display_form": "口腔用錠",
      "modifiers": [
        "口腔用"
      ],
      "confidence": "high",
      "priority": 213,
      "observed_count": 2,
      "examples": [
        "アズノールST錠口腔用5mg",
        "オラビ錠口腔用50mg"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_gargle_granule_wordorder",
      "categories": [
        "外用薬"
      ],
      "pattern": "含嗽用.*顆粒",
      "match": "regex",
      "base_form": "顆粒",
      "detail_form": "含嗽用顆粒",
      "display_form": "含嗽用顆粒",
      "modifiers": [
        "含嗽用"
      ],
      "confidence": "high",
      "priority": 214,
      "observed_count": 2,
      "examples": [
        "含嗽用ハチアズレ顆粒",
        "AZ含嗽用配合顆粒「ニプロ」"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_external_capsule_wordorder",
      "categories": [
        "外用薬"
      ],
      "pattern": "カプセル外用",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "外用カプセル",
      "display_form": "外用カプセル",
      "modifiers": [
        "外用"
      ],
      "confidence": "high",
      "priority": 215,
      "observed_count": 2,
      "examples": [
        "エリザスカプセル外用400μg",
        "サルコートカプセル外用50μg"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_eye_test_paper",
      "categories": [
        "外用薬"
      ],
      "pattern": "眼検査用試験紙",
      "match": "substring",
      "base_form": "試験紙",
      "detail_form": "眼検査用試験紙",
      "display_form": "眼検査用試験紙",
      "modifiers": [],
      "confidence": "high",
      "priority": 216,
      "observed_count": 1,
      "examples": [
        "フローレス眼検査用試験紙0.7mg"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_brain_implant",
      "categories": [
        "外用薬"
      ],
      "pattern": "脳内留置用",
      "match": "substring",
      "base_form": "留置剤",
      "detail_form": "脳内留置用剤",
      "display_form": "脳内留置用剤",
      "modifiers": [],
      "confidence": "high",
      "priority": 217,
      "observed_count": 1,
      "examples": [
        "ギリアデル脳内留置用剤7.7mg"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_tissue_adhesive_sheet",
      "categories": [
        "外用薬"
      ],
      "pattern": "組織接着用シート",
      "match": "substring",
      "base_form": "シート",
      "detail_form": "組織接着用シート",
      "display_form": "組織接着用シート",
      "modifiers": [],
      "confidence": "high",
      "priority": 218,
      "observed_count": 3,
      "examples": [
        "タコシール組織接着用シート",
        "タコシール組織接着用シート",
        "タコシール組織接着用シート"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_bandage_plaster",
      "categories": [
        "外用薬"
      ],
      "pattern": "絆創膏",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "絆創膏",
      "display_form": "絆創膏",
      "modifiers": [],
      "confidence": "high",
      "priority": 219,
      "observed_count": 1,
      "examples": [
        "サリチル酸絆創膏"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_plaster_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "プラスター",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "プラスター",
      "display_form": "プラスター",
      "modifiers": [],
      "confidence": "high",
      "priority": 220,
      "observed_count": 1,
      "examples": [
        "エクラープラスター20μg/cm2"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_poultice_ship",
      "categories": [
        "外用薬"
      ],
      "pattern": "シップ",
      "match": "substring",
      "base_form": "貼付剤",
      "detail_form": "シップ",
      "display_form": "パップ",
      "modifiers": [],
      "confidence": "high",
      "priority": 221,
      "observed_count": 6,
      "examples": [
        "MS温シップ「タイホウ」",
        "MS温シップ「タカミツ」",
        "ラクール温シップ",
        "MS冷シップ「タイホウ」",
        "MS冷シップ「タカミツ」"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_jel",
      "categories": [
        "外用薬"
      ],
      "pattern": "ジェル",
      "match": "substring",
      "base_form": "ゲル",
      "detail_form": "ジェル",
      "display_form": "ゲル",
      "modifiers": [],
      "confidence": "high",
      "priority": 222,
      "observed_count": 1,
      "examples": [
        "ル・エストロジェル0.06%"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_sol",
      "categories": [
        "外用薬"
      ],
      "pattern": "ゾル(?=(?:\\d|%|「|$))",
      "match": "regex",
      "base_form": "外用液",
      "detail_form": "ゾル",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 223,
      "observed_count": 2,
      "examples": [
        "リンデロン-DPゾル",
        "イドメシンコーワゾル1%"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_foam",
      "categories": [
        "外用薬"
      ],
      "pattern": "(?<!ゼル)フォーム(?=(?:\\d|%|「|$))",
      "match": "regex",
      "base_form": "フォーム",
      "detail_form": "フォーム",
      "display_form": "フォーム",
      "modifiers": [],
      "confidence": "high",
      "notes": "フルティフォーム/ゼルフォーム等の商品名衝突を避ける",
      "priority": 224,
      "observed_count": 2,
      "examples": [
        "ドボベットフォーム",
        "ヒルドイドフォーム0.3%"
      ]
    },
    {
      "rule_id": "ext_inhaler_brandword",
      "categories": [
        "外用薬"
      ],
      "pattern": "インヘラー",
      "match": "substring",
      "base_form": "吸入剤",
      "detail_form": "インヘラー",
      "display_form": "吸入剤",
      "modifiers": [],
      "confidence": "medium",
      "priority": 225,
      "observed_count": 1,
      "examples": [
        "サルタノールインヘラー100μg"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_diskus_brandword",
      "categories": [
        "外用薬"
      ],
      "pattern": "ディスカス",
      "match": "substring",
      "base_form": "吸入剤",
      "detail_form": "ディスカス",
      "display_form": "吸入剤",
      "modifiers": [],
      "confidence": "medium",
      "priority": 226,
      "observed_count": 4,
      "examples": [
        "セレベント50ディスカス",
        "フルタイド50ディスカス",
        "フルタイド100ディスカス",
        "フルタイド200ディスカス"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_solution_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "ソリューション",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "ソリューション",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 227,
      "observed_count": 1,
      "examples": [
        "プレポダインソリューション1%"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_scrub_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "スクラブ",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "スクラブ",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 228,
      "observed_count": 5,
      "examples": [
        "ポピヨドンスクラブ7.5%",
        "イソジンスクラブ液7.5%",
        "ポビドンヨードスクラブ液7.5%「明治」",
        "ポビドンヨードスクラブ液7.5%「ケンエー」",
        "プレポダインスクラブ0.75%"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_otologic_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "耳科用",
      "match": "substring",
      "base_form": "耳科用剤",
      "detail_form": "耳科用剤",
      "display_form": "耳科用剤",
      "modifiers": [],
      "confidence": "medium",
      "priority": 229,
      "observed_count": 2,
      "examples": [
        "ホスミシンS耳科用3%",
        "リティンパ耳科用250μgセット"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_tincture",
      "categories": [
        "外用薬"
      ],
      "pattern": "チンキ",
      "match": "substring",
      "base_form": "外用液",
      "detail_form": "チンキ",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 230,
      "observed_count": 14,
      "examples": [
        "希ヨードチンキ",
        "希ヨードチンキ「ケンエー」",
        "希ヨードチンキ(小堺)",
        "希ヨードチンキ「タイセイ」",
        "希ヨードチンキ「ニッコー」"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_water_preparation",
      "categories": [
        "外用薬"
      ],
      "pattern": "水(?=(?:\\d|%|「|\\(|〈|[A-Z]|\\s|$))",
      "match": "regex",
      "base_form": "外用液",
      "detail_form": "水剤",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 231,
      "observed_count": 30,
      "examples": [
        "0.5w/v%マスキン水",
        "0.5%ヘキザック水W",
        "0.5%グルコジンW水",
        "0.5%ヘキザック水R",
        "0.5%グルコジンR水"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_stick",
      "categories": [
        "外用薬"
      ],
      "pattern": "スチック",
      "match": "substring",
      "base_form": "スチック",
      "detail_form": "スチック",
      "display_form": "スチック",
      "modifiers": [],
      "confidence": "high",
      "priority": 232,
      "observed_count": 1,
      "examples": [
        "スチックゼノールA"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_classic_ointment_ko",
      "categories": [
        "外用薬"
      ],
      "pattern": "膏(?=(?:\\d|%|「|$))",
      "match": "regex",
      "base_form": "軟膏",
      "detail_form": "膏",
      "display_form": "軟膏",
      "modifiers": [],
      "confidence": "medium",
      "priority": 233,
      "observed_count": 1,
      "examples": [
        "ツムラ紫雲膏"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_enema_word",
      "categories": [
        "外用薬"
      ],
      "pattern": "浣腸",
      "match": "substring",
      "base_form": "浣腸剤",
      "detail_form": "浣腸",
      "display_form": "浣腸剤",
      "modifiers": [],
      "confidence": "high",
      "priority": 234,
      "observed_count": 8,
      "examples": [
        "グリセリン浣腸「ヤマゼン」",
        "グリセリン浣腸「オヲタ」小児用30",
        "グリセリン浣腸「ヤマゼン」",
        "グリセリン浣腸「オヲタ」60",
        "グリセリン浣腸「ヤマゼン」"
      ],
      "notes": null
    },
    {
      "rule_id": "ext_generic_liquid",
      "categories": [
        "外用薬"
      ],
      "pattern": "(?<!液化)液(?=(?:\\d|\\.|%|「|\\(|〈|\\s|$))",
      "match": "regex",
      "base_form": "外用液",
      "detail_form": "液",
      "display_form": "外用液",
      "modifiers": [],
      "confidence": "high",
      "priority": 235,
      "observed_count": 131,
      "examples": [
        "キシロカイン液「4%」",
        "精製ヒアルロン酸ナトリウム1%1.1mL液",
        "プリビナ液0.05%",
        "アスプール液(0.5%)",
        "アドレナリン液"
      ],
      "notes": null
    },
    {
      "rule_id": "inj_category_fallback",
      "categories": [
        "注射薬"
      ],
      "pattern": "<category:注射薬>",
      "match": "category_fallback",
      "base_form": null,
      "detail_form": null,
      "modifiers": [],
      "priority": 9999,
      "notes": "Route/presentation wording only; physical dosage form is resolved by V7 structured postprocess or family9 consensus.",
      "observed_count": 1308,
      "examples": [
        "1%ディプリバン注",
        "1%ディプリバン注-キット",
        "ミダゾラム注10mg「サンド」",
        "アレビアチン注250mg",
        "トラマール注100"
      ],
      "confidence": "medium",
      "display_form": null
    }
  ],
  "modifier_inventory": [
    {
      "modifier": "OD",
      "observed_count": 639
    },
    {
      "modifier": "静注",
      "observed_count": 537
    },
    {
      "modifier": "点滴静注",
      "observed_count": 528
    },
    {
      "modifier": "皮下注",
      "observed_count": 327
    },
    {
      "modifier": "口腔内崩壊",
      "observed_count": 78
    },
    {
      "modifier": "筋注",
      "observed_count": 78
    },
    {
      "modifier": "徐放",
      "observed_count": 49
    },
    {
      "modifier": "原",
      "observed_count": 18
    },
    {
      "modifier": "歯科用",
      "observed_count": 17
    },
    {
      "modifier": "硝子体内",
      "observed_count": 14
    },
    {
      "modifier": "舌下",
      "observed_count": 13
    },
    {
      "modifier": "経腸用",
      "observed_count": 11
    },
    {
      "modifier": "眼",
      "observed_count": 11
    },
    {
      "modifier": "腸溶",
      "observed_count": 10
    },
    {
      "modifier": "懸濁性",
      "observed_count": 10
    },
    {
      "modifier": "粒状",
      "observed_count": 9
    },
    {
      "modifier": "チュアブル",
      "observed_count": 9
    },
    {
      "modifier": "関節",
      "observed_count": 9
    },
    {
      "modifier": "懸濁用",
      "observed_count": 8
    },
    {
      "modifier": "髄腔内",
      "observed_count": 8
    },
    {
      "modifier": "口腔用",
      "observed_count": 8
    },
    {
      "modifier": "分散",
      "observed_count": 7
    },
    {
      "modifier": "懸濁",
      "observed_count": 6
    },
    {
      "modifier": "バッカル",
      "observed_count": 6
    },
    {
      "modifier": "エリキシル",
      "observed_count": 4
    },
    {
      "modifier": "動注",
      "observed_count": 4
    },
    {
      "modifier": "経皮",
      "observed_count": 4
    },
    {
      "modifier": "油性",
      "observed_count": 4
    },
    {
      "modifier": "泡状",
      "observed_count": 4
    },
    {
      "modifier": "麻酔",
      "observed_count": 3
    },
    {
      "modifier": "用時調製",
      "observed_count": 3
    },
    {
      "modifier": "粘稠",
      "observed_count": 2
    },
    {
      "modifier": "速崩",
      "observed_count": 2
    },
    {
      "modifier": "散",
      "observed_count": 2
    },
    {
      "modifier": "ポンプ",
      "observed_count": 2
    },
    {
      "modifier": "微粒",
      "observed_count": 1
    },
    {
      "modifier": "ゲル化",
      "observed_count": 1
    },
    {
      "modifier": "眼瞼",
      "observed_count": 1
    },
    {
      "modifier": "溶解用",
      "observed_count": 1
    },
    {
      "modifier": "顆粒",
      "observed_count": 1
    },
    {
      "modifier": "注腸",
      "observed_count": 1
    }
  ],
  "presentation_rules": [
    {
      "presentation": "オートインジェクター",
      "categories": [
        "注射薬"
      ],
      "pattern": "オートインジェクター",
      "observed_count": 18,
      "examples": [
        "エムガルティ皮下注120mgオートインジェクター",
        "アジョビ皮下注225mgオートインジェクター",
        "オンボー皮下注100mgオートインジェクター",
        "オンボー皮下注200mgオートインジェクター",
        "テリボン皮下注28.2μgオートインジェクター"
      ]
    },
    {
      "presentation": "シリンジ",
      "categories": [
        "注射薬",
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "シリンジ",
      "observed_count": 401,
      "examples": [
        "プレセデックス静注液200μg/50mLシリンジ「ファイザー」",
        "デクスメデトミジン静注液200μg/50mLシリンジ「ニプロ」",
        "ネオビタカイン注シリンジ2mL",
        "ネオビタカイン注シリンジ5mL",
        "ゼプリオン水懸筋注25mgシリンジ"
      ]
    },
    {
      "presentation": "ペン",
      "categories": [
        "注射薬"
      ],
      "pattern": "ペン",
      "notes": "Category restriction avoids brand-name false positives such as ガバペン.",
      "observed_count": 95,
      "examples": [
        "注射用チオペンタールナトリウム",
        "ケシンプタ皮下注20mgペン",
        "アイモビーグ皮下注70mgペン",
        "レパーサ皮下注140mgペン",
        "ゾレア皮下注75mgペン"
      ]
    },
    {
      "presentation": "カートリッジ",
      "categories": [
        "注射薬",
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "カートリッジ",
      "observed_count": 14,
      "examples": [
        "フォリスチム注300IUカートリッジ",
        "フォリスチム注600IUカートリッジ",
        "フォリスチム注900IUカートリッジ",
        "オスタバロ皮下注カートリッジ1.5mg",
        "ポビドンヨード液10%消毒用カートリッジ「オーツカ」25mL"
      ]
    },
    {
      "presentation": "バッグ",
      "categories": [
        "注射薬"
      ],
      "pattern": "バッグ",
      "observed_count": 70,
      "examples": [
        "アセリオ静注液1000mgバッグ",
        "ラジカット点滴静注バッグ30mg",
        "エダラボン点滴静注30mgバッグ「アイロム」",
        "エダラボン点滴静注30mgバッグ「タカタ」",
        "エダラボン点滴静注液30mgバッグ「NP」"
      ]
    },
    {
      "presentation": "キット",
      "categories": [
        "注射薬",
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "キット",
      "observed_count": 99,
      "examples": [
        "1%ディプリバン注-キット",
        "ルセンティス硝子体内注射用キット10mg/mL",
        "アイリーア硝子体内注射用キット40mg/mL",
        "アフリベルセプト硝子体内注射用キット40mg/mL「バイエル」",
        "アイリーア8mg硝子体内注射用キット114.3mg/mL"
      ]
    },
    {
      "presentation": "バイアル",
      "categories": [
        "注射薬"
      ],
      "pattern": "バイアル",
      "observed_count": 5,
      "examples": [
        "ローヘパ透析用500単位/mLバイアル10mL",
        "ミチーガ皮下注用30mgバイアル",
        "メロペン点滴用バイアル0.25g",
        "メロペン点滴用バイアル0.5g",
        "ラピアクタ点滴静注液バイアル150mg"
      ]
    },
    {
      "presentation": "セット",
      "categories": [
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "セット",
      "observed_count": 6,
      "examples": [
        "リティンパ耳科用250μgセット",
        "イナビル吸入懸濁用160mgセット",
        "ベリプラストP コンビセット 組織接着用"
      ]
    },
    {
      "presentation": "combination_pack",
      "categories": [
        "内用薬",
        "歯科用薬剤"
      ],
      "pattern": "パック",
      "match": "contextual",
      "notes": "Do not use raw substring globally: ワイパックス/レルパックス/リンパック etc. collide.",
      "observed_count": 7,
      "examples": [
        "ゼポジアカプセルスターターパック",
        "ボノサップパック400",
        "ボノサップパック800",
        "ボノピオンパック",
        "パキロビッドパック300"
      ]
    },
    {
      "presentation": "シート",
      "categories": [
        "外用薬"
      ],
      "pattern": "シート",
      "match": "substring",
      "observed_count": 5,
      "examples": [
        "ボチシート20%",
        "アロステムシート",
        "タコシール組織接着用シート",
        "タコシール組織接着用シート",
        "タコシール組織接着用シート"
      ]
    },
    {
      "presentation": "インヘラー",
      "categories": [
        "外用薬"
      ],
      "pattern": "インヘラー",
      "match": "substring",
      "observed_count": 5,
      "examples": [
        "サルタノールインヘラー100μg",
        "オルベスコ50μgインヘラー112吸入用",
        "オルベスコ100μgインヘラー112吸入用",
        "オルベスコ200μgインヘラー56吸入用",
        "オルベスコ100μgインヘラー56吸入用"
      ]
    },
    {
      "presentation": "ディスカス",
      "categories": [
        "外用薬"
      ],
      "pattern": "ディスカス",
      "match": "substring",
      "observed_count": 10,
      "examples": [
        "セレベント50ディスカス",
        "フルタイド50ディスカス",
        "フルタイド100ディスカス",
        "フルタイド200ディスカス",
        "アドエア100ディスカス28吸入用"
      ]
    },
    {
      "presentation": "アプリケータ",
      "categories": [
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "アプリケータ",
      "match": "substring",
      "observed_count": 2,
      "examples": [
        "ポビドンヨード液10%消毒用アプリケータ「オーツカ」10mL",
        "ポビドンヨード液10%消毒用アプリケータ「オーツカ」25mL"
      ]
    },
    {
      "presentation": "試験紙",
      "categories": [
        "外用薬",
        "歯科用薬剤"
      ],
      "pattern": "試験紙",
      "match": "substring",
      "observed_count": 1,
      "examples": [
        "フローレス眼検査用試験紙0.7mg"
      ]
    },
    {
      "presentation": "ソフトボトル",
      "categories": [
        "外用薬"
      ],
      "pattern": "ソフトボトル",
      "match": "substring",
      "observed_count": 2,
      "examples": [
        "トロンビン液モチダ ソフトボトル5千",
        "トロンビン液モチダ ソフトボトル1万"
      ]
    },
    {
      "presentation": "ジェネレータ",
      "categories": [
        "外用薬"
      ],
      "pattern": "ジェネレータ",
      "match": "substring",
      "observed_count": 1,
      "examples": [
        "クリプトン(81mKr)ジェネレータ"
      ]
    }
  ],
  "unsafe_or_ambiguous_tokens": [
    {
      "token": "フォーム",
      "reason": "剤形語でもあるが、フルティフォーム/ゼルフォームのように製品名そのものにも含まれる。一般substringルール禁止。"
    },
    {
      "token": "液",
      "reason": "液剤だけでなく「液化亜酸化窒素」等にも出現。用途語を含む長いパターンを優先し、単独一般化しない。"
    },
    {
      "token": "ゲル",
      "reason": "区分をまたぐとリンゲル液・乾燥水酸化アルミニウムゲル等が混入。category制約が必須。"
    },
    {
      "token": "ペン",
      "reason": "注射デバイス名にも、ガバペン等の製品名にも出現。注射薬に限定してpresentationとして扱う。"
    },
    {
      "token": "丸",
      "reason": "ヨウ化カリウム丸は剤形だが、漢方処方名の○○丸にも大量に出現。一般substringルール禁止。"
    },
    {
      "token": "散",
      "reason": "基本的には剤形語だが、長い語（懸濁用散・散剤等）を先に判定する。"
    },
    {
      "token": "DS",
      "reason": "DSEP等との衝突を避けるため英字境界付きregexを使用する。"
    },
    {
      "token": "パック",
      "reason": "包装語だがワイパックス、レルパックス、リンパック等の製品名にも含まれる。一般substringルール禁止。"
    }
  ],
  "completion_rules": [
    {
      "rule_id": "family9_unanimous",
      "stage": "family_consensus",
      "scope": "same category + code[:9]",
      "requirements": [
        "At least one already-classified sibling exists.",
        "All classified siblings agree on detail_form.",
        "No conflicting detail_form exists in the family."
      ],
      "observed_count": 93,
      "confidence": "high",
      "notes": "The first-9 family is retained as provenance/evidence, not used when sibling forms conflict."
    },
    {
      "rule_id": "spec_oral_capsule",
      "stage": "spec_inference",
      "categories": [
        "内用薬"
      ],
      "condition": "規格 contains 1カプセル",
      "base_form": "カプセル",
      "detail_form": "カプセル",
      "display_form": "カプセル",
      "observed_count": 1,
      "confidence": "high"
    },
    {
      "rule_id": "spec_reconstituted_liquid",
      "stage": "spec_inference",
      "categories": [
        "外用薬"
      ],
      "condition": "規格 contains 溶解後の液として",
      "base_form": "外用液",
      "detail_form": "溶解後液",
      "display_form": "外用液",
      "observed_count": 1,
      "confidence": "high"
    },
    {
      "rule_id": "spec_external_blister",
      "stage": "spec_inference",
      "categories": [
        "外用薬"
      ],
      "condition": "規格 contains ブリスター",
      "base_form": "吸入剤",
      "detail_form": "吸入剤",
      "display_form": "吸入剤",
      "observed_count": 1,
      "confidence": "medium"
    }
  ],
  "null_policy": {
    "total_null": 722,
    "reason_counts": {
      "bulk_solid_or_raw_material_no_explicit_form": 109,
      "form_not_explicit_code_suggestive_but_not_forced": 10,
      "crude_drug_listing_no_explicit_form": 457,
      "combination_pack_presentation_not_single_form": 5,
      "gas_or_generator_special_form": 7,
      "bulk_solid_semisolid_or_base_no_explicit_form": 104,
      "no_safe_form_signal": 11,
      "sheet_patch_like_presentation_detail_uncertain": 5,
      "explicit_powder_word_external_special_use": 4,
      "multi_component_tissue_adhesive_no_single_form": 9,
      "mixed_powder_liquid_dental_pack": 1
    },
    "principle": "A null value is preferred to a guessed or collapsed その他 value.",
    "reasons": {
      "crude_drug_listing_no_explicit_form": "Crude-drug listing with no safe modern dosage-form expression.",
      "bulk_solid_or_raw_material_no_explicit_form": "Internal-use bulk solid/raw material; source name does not state a dosage form.",
      "bulk_solid_semisolid_or_base_no_explicit_form": "External bulk material/base; source name does not state one safe dosage form.",
      "no_safe_form_signal": "Special presentation/use where neither name nor spec supplies a safe single-form inference.",
      "form_not_explicit_code_suggestive_but_not_forced": "Code pattern suggests a form, but draft2 intentionally does not infer from code character alone.",
      "multi_component_tissue_adhesive_no_single_form": "Multi-component tissue adhesive kit; no single dosage form.",
      "gas_or_generator_special_form": "Gas/generator special product; ordinary dosage-form vocabulary is inappropriate.",
      "combination_pack_presentation_not_single_form": "Combination pack; package is not a single dosage form.",
      "sheet_patch_like_presentation_detail_uncertain": "Sheet/patch-like presentation where exact normalized form is uncertain.",
      "explicit_powder_word_external_special_use": "External/special-use powder wording; not normalized without stronger evidence.",
      "mixed_powder_liquid_dental_pack": "Dental pack explicitly contains both powder and liquid."
    }
  },
  "design_revision": "safe-sequence-1-6",
  "notes": [
    "Injection administration route is separated from dosage form in converter logic.",
    "display_form canonicalization: OD/口腔内崩壊錠 -> 口腔内崩壊錠; patch/tape -> 貼付剤; gel/jel -> ゲル.",
    "mL-only dosage-form inference is disabled; unresolved products remain null.",
    "Brand-specific orally-disintegrating terminology is handled by explicit alias rules."
  ],
  "brand_form_alias_rules": [
    {
      "rule_id": "brand_od_rendormin_d",
      "categories": [
        "内用薬"
      ],
      "pattern": "レンドルミンD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "D錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "D"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_aricept_d",
      "categories": [
        "内用薬"
      ],
      "pattern": "アリセプトD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "D錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "D"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_gaster_d",
      "categories": [
        "内用薬"
      ],
      "pattern": "ガスターD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "D錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "D"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_promac_d",
      "categories": [
        "内用薬"
      ],
      "pattern": "プロマックD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "D錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "D"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_harnal_d",
      "categories": [
        "内用薬"
      ],
      "pattern": "ハルナールD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "D錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "D"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_zyprexa_zydis",
      "categories": [
        "内用薬"
      ],
      "pattern": "ジプレキサザイディス錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "ザイディス錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "ザイディス"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_zomig_rm",
      "categories": [
        "内用薬"
      ],
      "pattern": "ゾーミッグRM錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "RM錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "RM"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_maxalt_rpd",
      "categories": [
        "内用薬"
      ],
      "pattern": "マクサルトRPD錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "RPD錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "RPD"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_od_clarityne_readytab",
      "categories": [
        "内用薬"
      ],
      "pattern": "クラリチンレディタブ錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "レディタブ錠",
      "display_form": "口腔内崩壊錠",
      "modifiers": [
        "口腔内崩壊",
        "レディタブ"
      ],
      "confidence": "high"
    },
    {
      "rule_id": "brand_sr_selenica_r_granule",
      "categories": [
        "内用薬"
      ],
      "pattern": "セレニカR顆粒",
      "match": "substring",
      "base_form": "顆粒",
      "detail_form": "R顆粒",
      "display_form": "徐放顆粒",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_depakene_r",
      "categories": [
        "内用薬"
      ],
      "pattern": "デパケンR錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "R錠",
      "display_form": "徐放錠",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_selenica_r_tablet",
      "categories": [
        "内用薬"
      ],
      "pattern": "セレニカR錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "R錠",
      "display_form": "徐放錠",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_rhythmodan_r",
      "categories": [
        "内用薬"
      ],
      "pattern": "リスモダンR錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "R錠",
      "display_form": "徐放錠",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_seloken_l",
      "categories": [
        "内用薬"
      ],
      "pattern": "セロケンL錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "L錠",
      "display_form": "徐放錠",
      "modifiers": [
        "徐放",
        "L"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_herbesser_r",
      "categories": [
        "内用薬"
      ],
      "pattern": "ヘルベッサーRカプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "Rカプセル",
      "display_form": "徐放カプセル",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_diltiazem_r",
      "categories": [
        "内用薬"
      ],
      "pattern": "ジルチアゼム塩酸塩Rカプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "Rカプセル",
      "display_form": "徐放カプセル",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_nitrol_r",
      "categories": [
        "内用薬"
      ],
      "pattern": "ニトロールRカプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "Rカプセル",
      "display_form": "徐放カプセル",
      "modifiers": [
        "徐放",
        "R"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_ambroxol_l",
      "categories": [
        "内用薬"
      ],
      "pattern": "アンブロキソール塩酸塩Lカプセル",
      "match": "substring",
      "base_form": "カプセル",
      "detail_form": "Lカプセル",
      "display_form": "徐放カプセル",
      "modifiers": [
        "徐放",
        "L"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    },
    {
      "rule_id": "brand_sr_oxycontin_tr",
      "categories": [
        "内用薬"
      ],
      "pattern": "オキシコンチンTR錠",
      "match": "substring",
      "base_form": "錠",
      "detail_form": "TR錠",
      "display_form": "徐放錠",
      "modifiers": [
        "徐放",
        "TR"
      ],
      "confidence": "high",
      "notes": "Explicit brand formulation marker; added only where the same family9 contains an explicitly 徐放-labeled sibling in the 2026-08-13 source."
    }
  ],
  "route_separation_policy": {
    "injection": {
      "administration_routes": [
        "硝子体内",
        "胸膜腔内",
        "点滴静注",
        "静注",
        "冠動注",
        "筋注",
        "皮下注",
        "関節内",
        "髄腔内",
        "動注"
      ],
      "dosage_form_policy": "route-only or abbreviated 注 wording does not determine physical dosage form; explicit liquid/for-injection wording or family9 unanimous evidence is required"
    },
    "external_eye_ear_nose": {
      "administration_routes": [
        "点眼",
        "点耳",
        "点鼻"
      ],
      "liquid_display_form": "液剤",
      "preview_group_key_includes_route_set": true
    }
  }
}'''
EMBEDDED_DOSAGE_FORM_DICTIONARY_SHA256 = "2544ab800d7ed70cf638dd8f15c563bad9cf00f94c227ee620f2834f46fc2aee"

EMBEDDED_HUMAN_AUDIT_FILE_NAME = "human_audit_v7_20260813.json"
EMBEDDED_HUMAN_AUDIT_JSON = r'''{
  "audit_schema_version": "1.0.0",
  "audit_id": "addon-exclusion-unified-name-20260813-v7-001",
  "reviewed_at": "2026-08-16",
  "review_method": "interactive_visual_review",
  "reviewer": "human",
  "scope": {
    "description": "V7 _06 addon exclusion mappings resolved by unified-name rules; 33 target price items covering 121 source rows.",
    "mapping_rules": [
      "unified_name_unique",
      "unified_name_variant_unique"
    ],
    "mapping_set_sha256": "1dccb87ebae0fc85cdda45b4c3177ec145dd680743cada704175c7609fcb8207",
    "expected_mapping_count": 121,
    "expected_target_price_item_count": 33
  },
  "decisions": [
    {
      "price_item_id": "1249009F1015",
      "reviewed_name": "エペリゾン塩酸塩50mg錠",
      "source_row_count": 8,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "1315706Q2013",
      "reviewed_name": "ベタメタゾンリン酸エステルナトリウム0.1%点眼点耳点鼻液",
      "source_row_count": 1,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2123011F1015",
      "reviewed_name": "アテノロール25mg錠",
      "source_row_count": 6,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2123011F2011",
      "reviewed_name": "アテノロール50mg錠",
      "source_row_count": 4,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2123014F1019",
      "reviewed_name": "アロチノロール塩酸塩5mg錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2123014F2015",
      "reviewed_name": "アロチノロール塩酸塩10mg錠",
      "source_row_count": 3,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2129005F1013",
      "reviewed_name": "リン酸ジソピラミド150mg徐放錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2149037F1016",
      "reviewed_name": "シルニジピン5mg錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2149037F2012",
      "reviewed_name": "シルニジピン10mg錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2149037F3019",
      "reviewed_name": "シルニジピン20mg錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2149113F2015",
      "reviewed_name": "テルミサルタン・ヒドロクロロチアジドBP錠",
      "source_row_count": 1,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2171006F2018",
      "reviewed_name": "ジルチアゼム塩酸塩60mg錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2171006N2012",
      "reviewed_name": "ジルチアゼム塩酸塩200mg徐放カプセル",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2190102F1017",
      "reviewed_name": "アムロジピンベシル酸塩・アトルバスタチンカルシウム2番錠",
      "source_row_count": 7,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2190103F1011",
      "reviewed_name": "アムロジピンベシル酸塩・アトルバスタチンカルシウム3番錠",
      "source_row_count": 6,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2190104F1016",
      "reviewed_name": "アムロジピンベシル酸塩・アトルバスタチンカルシウム4番錠",
      "source_row_count": 6,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2251001F3014",
      "reviewed_name": "テオフィリン200mg徐放錠",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2325001F1017",
      "reviewed_name": "シメチジン200mg錠",
      "source_row_count": 3,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2634713M1011",
      "reviewed_name": "クリンダマイシンリン酸エステル1%ゲル",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2649729S2010",
      "reviewed_name": "ケトプロフェン(20mg)7cm×10cm貼付剤",
      "source_row_count": 8,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2649729S3017",
      "reviewed_name": "ケトプロフェン(40mg)10cm×14cm貼付剤",
      "source_row_count": 8,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2649734N1011",
      "reviewed_name": "ジクロフェナクナトリウム1%クリーム",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2655709Q1017",
      "reviewed_name": "ケトコナゾール2%ローション",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2659710N1012",
      "reviewed_name": "テルビナフィン塩酸塩1%クリーム",
      "source_row_count": 5,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2659710Q1019",
      "reviewed_name": "テルビナフィン塩酸塩1%液",
      "source_row_count": 4,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2669701N1010",
      "reviewed_name": "尿素10%クリーム",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "2699801V1017",
      "reviewed_name": "精製白糖・ポビドンヨード軟膏",
      "source_row_count": 5,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "3339950M1013",
      "reviewed_name": "ヘパリン類似物質軟膏",
      "source_row_count": 1,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "3339950N1019",
      "reviewed_name": "ヘパリン類似物質クリーム",
      "source_row_count": 1,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "3339950Q1015",
      "reviewed_name": "ヘパリン類似物質ローション",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_variant_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "4490017M1010",
      "reviewed_name": "プランルカスト112.5mgカプセル",
      "source_row_count": 2,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "4490026C1013",
      "reviewed_name": "モンテルカストナトリウム4mg細粒",
      "source_row_count": 5,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    },
    {
      "price_item_id": "4490026F1010",
      "reviewed_name": "モンテルカストナトリウム5mgチュアブル錠",
      "source_row_count": 11,
      "mapping_rules": [
        "unified_name_unique"
      ],
      "decision": "OK",
      "note": null
    }
  ]
}
'''
EMBEDDED_HUMAN_AUDIT_SHA256 = "c734750e002724853e578e7a05492f5e72258d0b24af7fabc34491acbe3e31ea"

GENERIC_MASTER_REQUIRED_COLUMNS = {
    "generic_code": ["一般名コード"],
    "standard_name": ["一般名処方の標準的な記載", "一般名処方標準的記載"],
    "ingredient": ["成分名"],
    "spec": ["規格"],
}

GENERIC_MASTER_OPTIONAL_COLUMNS = {
    "category": ["区分"],
    "addition_target": ["一般名処方加算対象", "一般名処方加算"],
    "exception_code": ["例外コード"],
    "minimum_price": ["同一剤形・規格内の最低薬価", "同一剤形・規格内の最 低薬価"],
    "remarks": ["備考", "備考（効能違いなど）"],
}

GENERIC_CODE_RE = re.compile(r"^[0-9A-Z]{9}ZZZ$")
MHLW_CODE_RE = re.compile(r"^[0-9A-Z]{12}$")

BASE_REQUIRED_COLUMNS = {
    "category": ["区分"],
    "code": ["薬価基準収載医薬品コード", "コード"],
    "ingredient": ["成分名", "成分名セイブンメイ"],
    "spec": ["規格", "規格タダシカク"],
    "name": ["品名"],
    "manufacturer": ["メーカー名"],
    "price": ["薬価"],
}

BASE_OPTIONAL_COLUMNS = {
    "mark_e": ["E", "品名頭記号1", "局区分", "記号1"],
    "mark_f": ["F", "品名頭記号2", "麻区分", "記号2"],
    "mark_g": ["G", "品名頭記号3", "その他記号", "記号3"],
    "raw_j": ["J", "後発医薬品", "診療報酬において加算等の算定対象となる後発医薬品"],
    "raw_k": ["K", "先発医薬品", "先発医薬品センパツイヤクヒン"],
    "raw_l": ["L", "後発医薬品のある先発医薬品", "同一剤形・規格の後発医薬品がある先発医薬品"],
    "raw_n": ["N", "経過措置"],
    "raw_o": ["O", "備考"],
}

AUX05_COLUMNS = {
    "code": ["薬価基準収載医薬品コード", "コード"],
    "d": ["D", "区分記号", "種別", "各先発医薬品の後発医薬品の有無に関する情報"],
    "e": ["E", "収載年月日", "収載年月日(YYYYMMDD)"],
    "f": ["F", "経過措置期限", "経過措置による使用期限"],
    "g": ["G", "備考"],
    "h": ["H", "除外区分", "除外コード", "診療報酬における加算等の算定対象から除外する品目"],
}

KISO_COLUMNS = {
    "category": ["区分", "内注外歯区分"],
    "name": ["品名", "品名ヒンメイ"],
    "ingredient": ["成分", "成分名", "成分セイブン"],
    "spec": ["規格単位", "規格", "規格単位タダシカクタンイ"],
    "manufacturer": ["メーカー名", "メーカー名メイ"],
    "price": ["薬価"],
}

ADDON_EXCLUSION_COLUMNS = {
    "category": ["区分", "内注外歯区分"],
    "name": ["品名"],
    "ingredient": ["成分", "成分名"],
    "spec": ["規格単位", "規格"],
    "manufacturer": ["メーカー名"],
}

BASE_POSITIONAL_FALLBACKS = {
    "category": 0,
    "code": 1,
    "ingredient": 2,
    "spec": 3,
    "mark_e": 4,
    "mark_f": 5,
    "mark_g": 6,
    "name": 7,
    "manufacturer": 8,
    "raw_j": 9,
    "raw_k": 10,
    "raw_l": 11,
    "price": 12,
    "raw_n": 13,
    "raw_o": 14,
}

AUX05_POSITIONAL_FALLBACKS = {
    "code": 0,
    "d": 3,
    "e": 4,
    "f": 5,
    "g": 6,
    "h": 7,
}

KISO_POSITIONAL_FALLBACKS = {
    "category": 0,
    "name": 1,
    "ingredient": 2,
    "spec": 3,
    "manufacturer": 4,
    "price": 5,
}

ADDON_EXCLUSION_POSITIONAL_FALLBACKS = {
    "category": 0,
    "name": 1,
    "ingredient": 2,
    "spec": 3,
    "manufacturer": 4,
}

SPACE_RE = re.compile(r"\s+")
NON_NUMERIC_RE = re.compile(r"[^\d\.\-]+")
MIN_HEADER_SCORE = 3

THERAPEUTIC_CLASS_NAME_MAP: dict[str, str] = {}
ROUTE_NAME_MAP: dict[str, str] = {}
DOSAGE_FORM_NAME_MAP: dict[str, str] = {}

MANUFACTURER_ALIASES = {
    "光製薬ヒカリセイヤク": "光製薬",
}

# 全フィールド共通。意味を変える置換は入れない。
COMMON_TOKEN_ALIASES = {
    "㎎": "mg",
    "μg": "mcg",
    "㎍": "mcg",
    "ｍｇ": "mg",
    "ｍＬ": "mL",
    "ＭＬ": "mL",
    "ml": "mL",
    "    ": " ",
}

# 成分名専用。Na は品名・メーカー名では無条件置換しない。
INGREDIENT_TOKEN_ALIASES = {
    **COMMON_TOKEN_ALIASES,
    "Na": "ナトリウム",
}

DOSAGE_PATTERNS = [
    (r"CR", "CR"),
    (r"OD", "OD"),
    (r"口腔内崩壊", "OD"),
    (r"徐放", "徐放"),
    (r"カプセル", "カプセル"),
    (r"細粒", "細粒"),
    (r"散", "散"),
    (r"シロップ", "シロップ"),
    (r"内用液", "内用液"),
    (r"注", "注射"),
    (r"軟膏", "軟膏"),
]

# human audit は機械判定とは分離し、対象マッピング集合の fingerprint で版を固定する。
HUMAN_AUDIT_SCHEMA_VERSION = "1.0.0"
HUMAN_AUDIT_MAPPING_RULES = ("unified_name_unique", "unified_name_variant_unique")

# =========================================================
# dataclass
# =========================================================

@dataclass
class InputFileConfig:
    base_files: list[str] = field(default_factory=lambda: list(DEFAULT_BASE_FILE_NAMES))
    aux05_file: str = DEFAULT_AUX05_FILE_NAME
    kiso_file: str = DEFAULT_KISO_FILE_NAME

    # v7: _06 は独立テーブルとして処理する。None なら処理しない。
    addon_exclusion_file: Optional[str] = DEFAULT_ADDON_EXCLUSION_FILE_NAME

    # v7: 一般名処方マスタ系は任意。指定された場合のみ処理する。
    generic_master_file: Optional[str] = DEFAULT_GENERIC_MASTER_FILE_NAME
    bio_generic_master_file: Optional[str] = DEFAULT_BIO_GENERIC_MASTER_FILE_NAME
    generic_master_deleted_file: Optional[str] = DEFAULT_GENERIC_MASTER_DELETED_FILE_NAME

@dataclass
class SourceSummary:
    base_files: list[str] = field(default_factory=list)
    aux05_present: bool = False
    conflicts: dict[str, list[str]] = field(default_factory=dict)
    kiso_match_rule: Optional[str] = None
    kiso_match_confidence: Optional[float] = None

@dataclass
class MetaInfo:
    schema_version: str
    generated_at: str
    generator: str
    converter_version: str
    build_id: str
    source_files: list[str] = field(default_factory=list)

@dataclass
class PriceItem:
    price_item_id: str
    mhlw_code: str

    # v7.1: 薬価コード上9桁の family。UIには原則表示しない。
    price_family_id: str

    category: str
    category_normalized: str
    ingredient: str
    ingredient_normalized: str
    spec: str
    spec_normalized: str

    # v6.1以降: 金額はJSON上では文字列。Swift側で Decimal(string:) に渡す前提。
    price: Optional[str]
    currency: str = "JPY"

    therapeutic_class_code: Optional[str] = None
    therapeutic_class_name: Optional[str] = None
    route_code: Optional[str] = None
    route_name: Optional[str] = None
    dosage_form_code: Optional[str] = None
    dosage_form_name: Optional[str] = None

    # v7 parallel dosage-form model. 旧 dosage_form_name / display_group_key は
    # 監査完了まで正本として残し、新方式は並行生成する。
    dosage_form_base: Optional[str] = None
    dosage_form_detail: Optional[str] = None
    dosage_form_display: Optional[str] = None
    dosage_form_modifiers: list[str] = field(default_factory=list)
    dosage_form_derived_by: Optional[str] = None
    dosage_form_confidence: Optional[float] = None
    administration_routes: list[str] = field(default_factory=list)
    administration_route_derived_by: Optional[str] = None
    administration_route_confidence: Optional[float] = None
    display_group_key_v7_preview: Optional[str] = None

    display_group_key: str = ""
    group_label: str = ""
    search_text: str = ""

    transitional_deadline_text: Optional[str] = None
    remarks_text: Optional[str] = None

    brand_item_ids: list[str] = field(default_factory=list)
    receipt_code_ids: list[str] = field(default_factory=list)
    generic_name_map_ids: list[str] = field(default_factory=list)
    family_membership_ids: list[str] = field(default_factory=list)
    flag_ids: list[str] = field(default_factory=list)

    source_summary: SourceSummary = field(default_factory=SourceSummary)

@dataclass
class BrandSortKeys:
    price_desc: float = -1.0
    originator_first: int = 1
    generic_equivalent_first: int = 1
    name: str = ""
    manufacturer: str = ""

@dataclass
class SourceRowInfo:
    source_file: str
    source_code: str

@dataclass
class BrandItem:
    brand_item_id: str
    price_item_id: str
    mhlw_code: str

    # TODO: YJ/HOTコードは別ソース導入後に実装する。
    yj_code: Optional[str]
    hot_code: Optional[str]
    name: str
    name_normalized: str
    manufacturer: str
    manufacturer_normalized: str
    brand_label: Optional[str]
    display_name: str
    search_text: str

    sort_keys: BrandSortKeys = field(default_factory=BrandSortKeys)
    flag_ids: list[str] = field(default_factory=list)
    source_row: Optional[SourceRowInfo] = None

@dataclass
class MappingSource:
    source_name: str
    source_file: Optional[str] = None
    source_row_hint: Optional[str] = None

@dataclass
class ReceiptCodeMap:
    receipt_code_map_id: str
    receipt_code: str

    price_item_id: str
    mhlw_code: str

    brand_item_id: Optional[str] = None
    yj_code: Optional[str] = None

    mapping_type: str = "exact_price_item"
    mapping_status: str = "active"
    mapping_confidence: float = 1.0

    source: MappingSource = field(default_factory=lambda: MappingSource(source_name="unknown"))
    notes: list[str] = field(default_factory=list)

@dataclass
class GenericNameMap:
    generic_name_map_id: str
    generic_code: str

    price_item_id: str
    mhlw_code: str

    generic_display_name: str
    ingredient: str
    spec: str

    mapping_type: str = "derived_from_first9_plus_ZZZ"
    mapping_status: str = "active"
    mapping_confidence: float = 1.0

    # 公式一般名処方マスタ照合。既存 generic_code は互換性のため派生値として保持する。
    official_generic_code: Optional[str] = None
    generic_family_id: Optional[str] = None
    official_standard_name: Optional[str] = None
    registry_match_status: str = "unverified"
    registry_match_rule: Optional[str] = None
    registry_source_types: list[str] = field(default_factory=list)

    source: MappingSource = field(default_factory=lambda: MappingSource(source_name="unknown"))
    notes: list[str] = field(default_factory=list)


@dataclass
class GenericMasterItem:
    generic_master_item_id: str
    generic_code: str
    standard_name: str
    ingredient: Optional[str]
    spec: Optional[str]
    category: Optional[str]
    master_type: str
    status: str
    addition_target: Optional[str] = None
    exception_code: Optional[str] = None
    minimum_price: Optional[str] = None
    remarks: Optional[str] = None
    source_file: Optional[str] = None
    source_sheet: Optional[str] = None
    source_excel_row_number: Optional[int] = None


@dataclass
class GenericFamilyRegistryItem:
    generic_family_id: str
    current_status: str
    ever_existed: bool
    has_deleted_history: bool
    master_types: list[str]
    official_standard_name: str
    # UI向け。NFKC等の通常正規化のみで、【般】は保持する。
    display_name: str
    ingredient: Optional[str]
    spec: Optional[str]
    category: Optional[str]
    source_item_ids: list[str] = field(default_factory=list)
    active_source_item_ids: list[str] = field(default_factory=list)
    deleted_source_item_ids: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


@dataclass
class PriceFamily:
    price_family_id: str
    category: str
    ingredient: str
    specs: list[str] = field(default_factory=list)
    price_item_ids: list[str] = field(default_factory=list)
    generic_family_ids: list[str] = field(default_factory=list)
    family_membership_ids: list[str] = field(default_factory=list)
    display_family_ids: list[str] = field(default_factory=list)


@dataclass
class FamilyMembership:
    family_membership_id: str
    price_item_id: str
    price_family_id: str
    generic_name_map_id: Optional[str]
    generic_family_id: Optional[str]
    generic_candidate_code: Optional[str]
    generic_family_status: str
    mapping_rule: str
    mapping_confidence: Optional[float]


@dataclass
class DisplayFamily:
    display_family_id: str
    price_family_id: str
    generic_family_id: Optional[str]
    generic_candidate_code: Optional[str]
    display_name: str
    display_name_source: str
    generic_family_status: str
    category: str
    ingredient: str
    specs: list[str] = field(default_factory=list)
    price_item_ids: list[str] = field(default_factory=list)
    brand_item_ids: list[str] = field(default_factory=list)
    family_membership_ids: list[str] = field(default_factory=list)
    search_text: str = ""


@dataclass
class AppRuntimeProduct:
    id: str
    name: str
    manufacturer: str
    spec: str
    price: Optional[str]
    currency: str

    is_originator_designated: bool
    is_generic_designated: bool
    has_generic_equivalent: bool
    generic_price_marker: Optional[str]

    is_jp: bool
    is_narcotic: bool
    basic_medicine_status: str  # yes / no / unknown
    is_transitional: bool
    transitional_deadline: Optional[str]
    excluded_from_addon: bool
    other_marks: list[str] = field(default_factory=list)
    badges: list[str] = field(default_factory=list)
    remarks: Optional[str] = None


@dataclass
class AppRuntimeFamily:
    id: str
    display_name: str
    display_name_source: str
    generic_family_status: str
    is_official_generic_family: bool
    category: str
    ingredient: str
    specs: list[str] = field(default_factory=list)
    products: list[AppRuntimeProduct] = field(default_factory=list)
    search_text: str = ""
    supplemental_brands: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class AppRuntimeMeta:
    schema_version: str
    generated_at: str
    generator: str
    converter_version: str
    source_master_schema_version: str
    source_build_id: str
    family_count: int
    product_count: int
    supplemental_schema_version: str = "1.0.0"
    supplemental_status: str = "skipped_audit_not_passed"
    supplemental_brand_count: int = 0
    supplemental_family_count: int = 0
    supplemental_audit_id: Optional[str] = None
    supplemental_mapping_set_sha256: Optional[str] = None
    supplemental_source_files: list[str] = field(default_factory=list)
    supplemental_brand_price_policy: str = "no_individual_price_inferred"


@dataclass
class AppRuntimeBundle:
    meta: AppRuntimeMeta
    families: list[AppRuntimeFamily] = field(default_factory=list)



@dataclass
class RawSource:
    columns: list[str] = field(default_factory=list)
    values: list[str] = field(default_factory=list)


@dataclass
class AddonExclusionSourceRow:
    source_file: str
    excel_row_number: int


@dataclass
class AddonExclusionItem:
    addon_exclusion_item_id: str
    category: str
    category_normalized: str
    name: str
    name_normalized: str
    ingredient: str
    ingredient_normalized: str
    spec: str
    spec_normalized: str
    manufacturer: str
    manufacturer_normalized: str
    search_text: str = ""
    mapping_ids: list[str] = field(default_factory=list)
    raw_source: RawSource = field(default_factory=RawSource)
    source_row: Optional[AddonExclusionSourceRow] = None


@dataclass
class AddonExclusionMap:
    addon_exclusion_map_id: str
    addon_exclusion_item_id: str
    mapping_status: str
    mapping_rule: str
    mapping_confidence: Optional[float]
    price_item_id: Optional[str] = None
    candidate_price_item_ids: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

@dataclass
class FlagItem:
    flag_id: str
    owner_type: str
    owner_id: str
    flag_type: str

    value_type: str
    value: Any

    raw_source: RawSource = field(default_factory=RawSource)
    derived_by: str = ""
    confidence: Optional[float] = None
    ui_badge: Optional[str] = None
    notes: list[str] = field(default_factory=list)

@dataclass
class ReportBundle:
    join_report: dict[str, Any] = field(default_factory=dict)
    human_audit: dict[str, Any] = field(default_factory=dict)

@dataclass
class MasterBundle:
    meta: MetaInfo
    price_items: list[PriceItem] = field(default_factory=list)
    brand_items: list[BrandItem] = field(default_factory=list)
    receipt_code_maps: list[ReceiptCodeMap] = field(default_factory=list)
    generic_name_maps: list[GenericNameMap] = field(default_factory=list)
    generic_master_items: list[GenericMasterItem] = field(default_factory=list)
    bio_generic_master_items: list[GenericMasterItem] = field(default_factory=list)
    generic_master_deleted_items: list[GenericMasterItem] = field(default_factory=list)
    generic_family_registry: list[GenericFamilyRegistryItem] = field(default_factory=list)
    price_families: list[PriceFamily] = field(default_factory=list)
    family_memberships: list[FamilyMembership] = field(default_factory=list)
    display_families: list[DisplayFamily] = field(default_factory=list)
    flags: list[FlagItem] = field(default_factory=list)
    addon_exclusion_items: list[AddonExclusionItem] = field(default_factory=list)
    addon_exclusion_maps: list[AddonExclusionMap] = field(default_factory=list)
    reports: ReportBundle = field(default_factory=ReportBundle)

# =========================================================
# 欠損・JSON安全化
# =========================================================

def is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    try:
        result = pd.isna(value)
        if isinstance(result, bool):
            return result
        return False
    except Exception:
        return False

def value_is_true(value: Any) -> bool:
    if is_missing(value):
        return False
    try:
        return bool(value) is True
    except Exception:
        return False

def value_is_false(value: Any) -> bool:
    if is_missing(value):
        return False
    try:
        return bool(value) is False
    except Exception:
        return False

def to_optional_float(value: Any) -> Optional[float]:
    if is_missing(value):
        return None
    try:
        f = float(value)
    except Exception:
        return None
    if math.isnan(f) or math.isinf(f):
        return None
    return f

def decimal_to_json_price(value: Optional[Decimal]) -> Optional[str]:
    if value is None or is_missing(value):
        return None
    return str(value)

def decimal_key(value: Any) -> str:
    if is_missing(value):
        return ""
    try:
        d = value if isinstance(value, Decimal) else Decimal(str(value))
    except Exception:
        return safe_str(value)
    return format(d.normalize(), "f")

def clean_json_value(value: Any) -> Any:
    """json.dump(..., allow_nan=False) に渡せる値へ再帰的に変換する。"""
    if is_dataclass(value):
        return clean_json_value(asdict(value))
    if isinstance(value, dict):
        return {str(k): clean_json_value(v) for k, v in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [clean_json_value(v) for v in value]
    if isinstance(value, Decimal):
        return decimal_to_json_price(value)
    if isinstance(value, Path):
        return str(value)
    if is_missing(value):
        return None
    if hasattr(value, "item"):
        try:
            return clean_json_value(value.item())
        except Exception:
            pass
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    return value

# =========================================================
# 正規化
# =========================================================

def nfkc(text: Any) -> str:
    if text is None:
        return ""
    if is_missing(text):
        return ""
    return unicodedata.normalize("NFKC", str(text)).strip()

def squash_spaces(text: Any) -> str:
    return SPACE_RE.sub(" ", nfkc(text)).strip()

def apply_token_aliases(text: str, aliases: dict[str, str]) -> str:
    s = text
    for k, v in aliases.items():
        s = s.replace(k, v)
    return s

def normalize_text(text: Any, aliases: Optional[dict[str, str]] = None) -> str:
    s = squash_spaces(text)
    s = apply_token_aliases(s, aliases or COMMON_TOKEN_ALIASES)
    return squash_spaces(s)

def normalize_name(text: Any) -> str:
    s = normalize_text(text, COMMON_TOKEN_ALIASES)
    s = s.replace("\n", " ")
    return squash_spaces(s)

def normalize_ingredient(text: Any) -> str:
    return normalize_text(text, INGREDIENT_TOKEN_ALIASES)

def normalize_spec(text: Any) -> str:
    s = normalize_text(text, COMMON_TOKEN_ALIASES)
    s = s.replace("1 錠", "1錠").replace("1 g", "1g").replace("1 ml", "1mL").replace("1 ML", "1mL")
    return squash_spaces(s)

def normalize_category(text: Any) -> str:
    s = normalize_text(text, COMMON_TOKEN_ALIASES)
    if s == "歯科用薬":
        return "歯科用薬剤"
    return s

def normalize_manufacturer(text: Any) -> str:
    s = normalize_text(text, COMMON_TOKEN_ALIASES).replace(" ", "")
    return MANUFACTURER_ALIASES.get(s, s)

def parse_price(value: Any) -> Optional[Decimal]:
    if value is None or is_missing(value):
        return None
    s = normalize_text(value, COMMON_TOKEN_ALIASES).replace(",", "").replace("円", "")
    s = NON_NUMERIC_RE.sub("", s)
    if s in {"", "-", "—", ".", "-."}:
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None

def price_to_sort_float(value: Any) -> float:
    if is_missing(value):
        return -1.0
    try:
        return float(value)
    except Exception:
        return -1.0

def safe_str(value: Any) -> str:
    if value is None or is_missing(value):
        return ""
    return str(value)

def series_has_nonempty(series: pd.Series) -> bool:
    return any(normalize_text(v) != "" for v in series.tolist())

# =========================================================
# ID helper
# =========================================================

def make_price_item_id(mhlw_code: str) -> str:
    return mhlw_code

def make_brand_item_id(mhlw_code: str, serial: int) -> str:
    return f"brand:{mhlw_code}:{serial}"

def make_receipt_code_map_id(receipt_code: str) -> str:
    return f"rcpt:{receipt_code}"

def make_generic_name_map_id(generic_code: str, mhlw_code: str) -> str:
    return f"gmap:{generic_code}:{mhlw_code}"

def derive_price_family_id(mhlw_code: str) -> Optional[str]:
    code = safe_str(mhlw_code)
    if not MHLW_CODE_RE.fullmatch(code):
        return None
    return code[:9]

def make_family_membership_id(
    price_item_id: str,
    generic_name_map_id: Optional[str],
    generic_family_id: Optional[str],
    generic_candidate_code: Optional[str],
) -> str:
    target = generic_family_id or generic_candidate_code or "none"
    digest = _stable_short_hash([price_item_id, generic_name_map_id or "", target], length=12)
    return f"fmember:{price_item_id}:{digest}"

def make_display_family_id(
    price_family_id: str,
    generic_family_id: Optional[str],
    generic_candidate_code: Optional[str],
) -> str:
    target = generic_family_id or generic_candidate_code or "none"
    return f"df:{price_family_id}:{target}"

def make_generic_master_item_id(master_type: str, generic_code: str, source_file: str, source_row: int) -> str:
    digest = hashlib.sha256(
        f"{master_type}\x1f{generic_code}\x1f{source_file}\x1f{source_row}".encode("utf-8")
    ).hexdigest()[:12]
    return f"gmaster:{master_type}:{generic_code}:{digest}"

def make_flag_id(owner_type: str, owner_id: str, flag_type: str) -> str:
    return f"flag:{owner_type}:{owner_id}:{flag_type}"


def _stable_short_hash(parts: list[str], length: int = 16) -> str:
    payload = "\x1f".join(parts).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()[:length]


def make_addon_exclusion_item_id(
    category: str,
    name: str,
    ingredient: str,
    spec: str,
    manufacturer: str,
) -> str:
    digest = _stable_short_hash([category, name, ingredient, spec, manufacturer])
    return f"addon06:{digest}"


def make_addon_exclusion_map_id(addon_exclusion_item_id: str) -> str:
    suffix = addon_exclusion_item_id.split(":", 1)[-1]
    return f"addonmap:{suffix}"

# =========================================================
# 設定ファイル
# =========================================================

def _normalize_file_name(value: Any, field_name: str, allow_none: bool = False) -> Optional[str]:
    if value is None and allow_none:
        return None
    if not isinstance(value, str):
        raise ValueError(f"config.{field_name} は文字列である必要があります")
    s = value.strip()
    if not s:
        raise ValueError(f"config.{field_name} は空文字にできません")
    return s

def load_input_file_config(config_path: Optional[Path]) -> InputFileConfig:
    if config_path is None:
        return InputFileConfig()
    if not config_path.exists():
        raise FileNotFoundError(f"config file not found: {config_path}")

    with config_path.open("r", encoding="utf-8") as f:
        data = json.load(f)

    if not isinstance(data, dict):
        raise ValueError("config JSON はオブジェクトである必要があります")

    raw_base_files = data.get("base_files", DEFAULT_BASE_FILE_NAMES)
    raw_aux05_file = data.get("aux05_file", DEFAULT_AUX05_FILE_NAME)
    raw_kiso_file = data.get("kiso_file", DEFAULT_KISO_FILE_NAME)

    if "addon_exclusion_file" in data and "temporary_exception_file" in data:
        if data.get("addon_exclusion_file") != data.get("temporary_exception_file"):
            raise ValueError(
                "config.addon_exclusion_file と legacy temporary_exception_file の両方が異なる値で指定されています"
            )
    raw_addon_exclusion_file = data.get(
        "addon_exclusion_file",
        data.get("temporary_exception_file", DEFAULT_ADDON_EXCLUSION_FILE_NAME),
    )
    raw_generic_master_file = data.get("generic_master_file", DEFAULT_GENERIC_MASTER_FILE_NAME)
    raw_bio_generic_master_file = data.get("bio_generic_master_file", DEFAULT_BIO_GENERIC_MASTER_FILE_NAME)
    raw_generic_master_deleted_file = data.get(
        "generic_master_deleted_file", DEFAULT_GENERIC_MASTER_DELETED_FILE_NAME
    )

    if not isinstance(raw_base_files, list) or not all(isinstance(x, str) for x in raw_base_files):
        raise ValueError("config.base_files は文字列配列である必要があります")

    base_files = [x.strip() for x in raw_base_files]
    if not base_files:
        raise ValueError("config.base_files は空配列にできません")
    if any(x == "" for x in base_files):
        raise ValueError("config.base_files に空文字は指定できません")

    duplicated_base_files = sorted({x for x in base_files if base_files.count(x) > 1})
    if duplicated_base_files:
        raise ValueError("config.base_files に重複があります: " + ", ".join(duplicated_base_files))

    aux05_file = _normalize_file_name(raw_aux05_file, "aux05_file")
    kiso_file = _normalize_file_name(raw_kiso_file, "kiso_file")
    addon_exclusion_file = _normalize_file_name(
        raw_addon_exclusion_file,
        "addon_exclusion_file",
        allow_none=True,
    )
    generic_master_file = _normalize_file_name(
        raw_generic_master_file, "generic_master_file", allow_none=True
    )
    bio_generic_master_file = _normalize_file_name(
        raw_bio_generic_master_file, "bio_generic_master_file", allow_none=True
    )
    generic_master_deleted_file = _normalize_file_name(
        raw_generic_master_deleted_file, "generic_master_deleted_file", allow_none=True
    )

    reserved = [*base_files, aux05_file, kiso_file]
    reserved.extend(
        x for x in [addon_exclusion_file, generic_master_file, bio_generic_master_file, generic_master_deleted_file]
        if x is not None
    )
    duplicated_required_files = sorted({x for x in reserved if reserved.count(x) > 1})
    if duplicated_required_files:
        raise ValueError("入力ファイル指定に重複があります: " + ", ".join(duplicated_required_files))

    return InputFileConfig(
        base_files=base_files,
        aux05_file=aux05_file or DEFAULT_AUX05_FILE_NAME,
        kiso_file=kiso_file or DEFAULT_KISO_FILE_NAME,
        addon_exclusion_file=addon_exclusion_file,
        generic_master_file=generic_master_file,
        bio_generic_master_file=bio_generic_master_file,
        generic_master_deleted_file=generic_master_deleted_file,
    )

# =========================================================
# Source provenance
# =========================================================

def sha256_file(path: Path, chunk_size: int = 1024 * 1024) -> Optional[str]:
    if not path.exists() or not path.is_file():
        return None
    digest = hashlib.sha256()
    with path.open("rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def infer_effective_date_from_file_name(file_name: str) -> Optional[str]:
    m = re.search(r"tp(\d{4})(\d{2})(\d{2})", file_name)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    # 一般名マスタ系: ..._260612.xlsx / ..._260601(...).xlsx / ..._260326.xlsx
    m = re.search(r"(?:^|_)(\d{2})(\d{2})(\d{2})(?:\D|$)", file_name)
    if m:
        return f"20{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return None


def infer_source_role(file_name: str) -> str:
    lower = file_name.lower()
    if "sakujo" in lower and ("ippan" in lower or "一般名" in file_name):
        return "generic_prescription_deleted_master"
    if ("bs_" in lower or "bio" in lower) and ("ippan" in lower or "一般名" in file_name):
        return "bio_generic_prescription_master"
    if "ippanmeishohoumaster" in lower or "一般名処方マスタ" in file_name:
        return "generic_prescription_master"
    if file_name.endswith("_01.xlsx"):
        return "oral"
    if file_name.endswith("_02.xlsx"):
        return "injection"
    if file_name.endswith("_03.xlsx"):
        return "external"
    if file_name.endswith("_04.xlsx"):
        return "dental"
    if file_name.endswith("_05.xlsx"):
        return "aux05_generic_info"
    if file_name.endswith("_06.xlsx"):
        return "addon_exclusion"
    if "kiso" in file_name.lower():
        return "basic_medicine"
    return "unknown"


def build_source_manifest_entry(
    path: Path,
    *,
    processed: bool,
    required: bool,
    inspection: Optional[dict[str, Any]] = None,
) -> dict[str, Any]:
    exists = path.exists() and path.is_file()
    inspection = inspection or {}
    return {
        "role": infer_source_role(path.name),
        "file_name": path.name,
        "effective_date": infer_effective_date_from_file_name(path.name),
        "required": required,
        "processed": processed,
        "exists": exists,
        "file_size": int(path.stat().st_size) if exists else None,
        "sha256": sha256_file(path) if exists else None,
        "sheet_name": inspection.get("sheet_name"),
        "header_row_index_zero_based": inspection.get("header_row_index_zero_based"),
        "header_excel_row_number": inspection.get("header_excel_row_number"),
        "header_score": inspection.get("header_score"),
    }


def derive_dataset_effective_date(source_manifest: list[dict[str, Any]]) -> Optional[str]:
    """処理済みソースのファイル名から得られる適用日の最大値を返す。

    日付を推定できないソース（例: tp2026_kiso.xlsx）は無視する。
    """
    dates = [
        safe_str(item.get("effective_date"))
        for item in source_manifest
        if bool(item.get("processed")) and safe_str(item.get("effective_date"))
    ]
    return max(dates) if dates else None


def build_addon_exclusion_policy(source_manifest: list[dict[str, Any]]) -> str:
    source = next(
        (item for item in source_manifest if item.get("role") == "addon_exclusion"),
        None,
    )
    if source is None:
        return "No addon_exclusion source is configured."

    file_name = safe_str(source.get("file_name")) or "addon_exclusion source"
    if bool(source.get("processed")):
        return f"{file_name} is processed as an independent source table in {GENERATOR_NAME}."
    return f"{file_name} is not processed in {GENERATOR_NAME}."

# =========================================================
# Excel 読み込み
# =========================================================

def header_cell_matches(value: Any, candidates: set[str]) -> bool:
    """見出しセルが候補語と一致、または説明・振り仮名付きで始まる場合に一致とみなす。"""
    v = nfkc(value)
    if not v:
        return False
    return any(v == c or v.startswith(c) for c in candidates)


def read_excel_auto_header(
    path: Path,
    max_scan_rows: int = 10,
    inspection: Optional[dict[str, Any]] = None,
) -> pd.DataFrame:
    excel = pd.ExcelFile(path)
    if not excel.sheet_names:
        raise ValueError(f"シートがありません: {path}")
    sheet_name = excel.sheet_names[0]

    raw_all = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=None)
    # 空行を除外して探索するが、元のExcel行indexは保持する。
    # これにより先頭に空行があっても header= に渡す行番号がずれない。
    raw_nonempty = raw_all.dropna(how="all")
    if raw_nonempty.empty:
        raise ValueError(f"空のExcelです: {path}")

    best_scan_position = 0
    best_row_index = int(raw_nonempty.index[0])
    best_score = -1
    keywords = {
        "区分", "内注外歯区分", "薬価基準収載医薬品コード", "コード",
        "成分名", "成分", "規格", "規格単位", "品名", "メーカー名", "薬価",
        "収載年月日", "経過措置", "備考",
        "一般名コード", "一般名処方の標準的な記載", "一般名処方加算対象",
        "例外コード", "同一剤形・規格内の最低薬価",
        "各先発医薬品の後発医薬品の有無に関する情報",
        "診療報酬における加算等の算定対象から除外する品目",
    }

    scan_rows = min(max_scan_rows, len(raw_nonempty))
    for scan_position in range(scan_rows):
        original_row_index = int(raw_nonempty.index[scan_position])
        row_values = raw_nonempty.iloc[scan_position].tolist()
        score = sum(1 for v in row_values if header_cell_matches(v, keywords))
        if score > best_score:
            best_score = score
            best_scan_position = scan_position
            best_row_index = original_row_index

    if best_score < MIN_HEADER_SCORE:
        raise ValueError(
            f"ヘッダを安全に特定できません: file={path.name}, "
            f"best_row={best_row_index}, score={best_score}, required_score={MIN_HEADER_SCORE}"
        )

    df = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=best_row_index)
    df = df.dropna(how="all")
    df.columns = [nfkc(c) if nfkc(c) else f"__col_{idx}" for idx, c in enumerate(df.columns)]

    if inspection is not None:
        inspection.update({
            "file_name": path.name,
            "role": infer_source_role(path.name),
            "sheet_name": sheet_name,
            "header_row_index_zero_based": int(best_row_index),
            "header_excel_row_number": int(best_row_index + 1),
            "header_scan_position_nonempty_zero_based": int(best_scan_position),
            "header_score": int(best_score),
            "columns": [str(c) for c in df.columns],
        })

    return df


def header_candidate_matches(actual: str, candidate: str) -> bool:
    actual_n = nfkc(actual)
    candidate_n = nfkc(candidate)
    if not actual_n or not candidate_n:
        return False
    return actual_n == candidate_n or actual_n.startswith(candidate_n)


def resolve_columns(
    df: pd.DataFrame,
    mapping: dict[str, list[str]],
    positional_fallbacks: Optional[dict[str, int]] = None,
    required: bool = True,
    resolution_report: Optional[dict[str, Any]] = None,
) -> dict[str, Optional[str]]:
    resolved: dict[str, Optional[str]] = {}
    cols = list(df.columns)

    for logical_name, candidates in mapping.items():
        found: Optional[str] = None
        method: Optional[str] = None

        # 1) 完全一致を最優先する。
        for candidate in candidates:
            candidate_n = nfkc(candidate)
            for actual in cols:
                if nfkc(actual) == candidate_n:
                    found = actual
                    method = "exact"
                    break
            if found is not None:
                break

        # 2) 振り仮名・説明付き見出しへの前方一致。
        if found is None:
            for candidate in candidates:
                candidate_n = nfkc(candidate)
                if not candidate_n:
                    continue
                for actual in cols:
                    actual_n = nfkc(actual)
                    if actual_n.startswith(candidate_n):
                        found = actual
                        method = "prefix"
                        break
                if found is not None:
                    break

        # 3) 最後に位置フォールバック。
        if found is None and positional_fallbacks and logical_name in positional_fallbacks:
            idx = positional_fallbacks[logical_name]
            if 0 <= idx < len(cols):
                found = cols[idx]
                method = "positional_fallback"

        if found is None and required:
            raise ValueError(
                f"列が見つかりません: logical_name={logical_name}, candidates={candidates}, actual={cols}"
            )

        if resolution_report is not None:
            resolution_report[logical_name] = {
                "actual_name": found,
                "method": method or "missing_optional",
                "column_index": cols.index(found) if found in cols else None,
                "required": bool(required),
                "candidates": list(candidates),
            }

        resolved[logical_name] = found

    return resolved


def get_series(df: pd.DataFrame, col_name: Optional[str], length: Optional[int] = None) -> pd.Series:
    if col_name is None:
        if length is None:
            length = len(df)
        return pd.Series([None] * length)
    return df[col_name]

# =========================================================
# バリデーション
# =========================================================

def validate_base_df(df: pd.DataFrame) -> None:
    if df.empty:
        raise ValueError("base df is empty")
    if df["code"].isna().all():
        raise ValueError("code column is empty")

    required_cols = ["code", "category", "ingredient", "spec", "price"]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"base df に必要列がありません: {missing}")

    grouped = df.groupby("code", dropna=True, sort=False)
    bad_empty_groups: dict[str, dict[str, int]] = {}

    for code, group in grouped:
        empties = {
            "category_empty": int((group["category"].fillna("") == "").all()),
            "ingredient_empty": int((group["ingredient"].fillna("") == "").all()),
            "spec_empty": int((group["spec"].fillna("") == "").all()),
        }
        if any(v == 1 for v in empties.values()):
            bad_empty_groups[str(code)] = empties

    if bad_empty_groups:
        sample = dict(list(bad_empty_groups.items())[:20])
        raise ValueError(f"親属性が空のコード群があります: {sample}")

def validate_aux05_df(df: pd.DataFrame) -> None:
    if df.empty:
        raise ValueError("aux05 df is empty")

def validate_kiso_df(df: pd.DataFrame) -> None:
    if df.empty:
        raise ValueError("kiso df is empty")

# =========================================================
# ローダ
# =========================================================

def load_base_master(
    paths: list[Path],
    inspection_registry: Optional[dict[str, Any]] = None,
) -> pd.DataFrame:
    frames: list[pd.DataFrame] = []

    for path in paths:
        inspection: dict[str, Any] = {}
        raw = read_excel_auto_header(path, inspection=inspection)

        required_resolution: dict[str, Any] = {}
        optional_resolution: dict[str, Any] = {}
        req = resolve_columns(
            raw,
            BASE_REQUIRED_COLUMNS,
            positional_fallbacks=BASE_POSITIONAL_FALLBACKS,
            required=True,
            resolution_report=required_resolution,
        )
        opt = resolve_columns(
            raw,
            BASE_OPTIONAL_COLUMNS,
            positional_fallbacks=BASE_POSITIONAL_FALLBACKS,
            required=False,
            resolution_report=optional_resolution,
        )
        inspection["column_resolution"] = {
            "required": required_resolution,
            "optional": optional_resolution,
        }
        if inspection_registry is not None:
            inspection_registry[path.name] = inspection

        length = len(raw)

        df = pd.DataFrame({
            "source_file": str(path.name),
            "category": get_series(raw, req["category"], length),
            "code": get_series(raw, req["code"], length),
            "ingredient": get_series(raw, req["ingredient"], length),
            "spec": get_series(raw, req["spec"], length),
            "name": get_series(raw, req["name"], length),
            "manufacturer": get_series(raw, req["manufacturer"], length),
            "price_raw": get_series(raw, req["price"], length),
            "mark_e": get_series(raw, opt.get("mark_e"), length),
            "mark_f": get_series(raw, opt.get("mark_f"), length),
            "mark_g": get_series(raw, opt.get("mark_g"), length),
            "raw_j": get_series(raw, opt.get("raw_j"), length),
            "raw_k": get_series(raw, opt.get("raw_k"), length),
            "raw_l": get_series(raw, opt.get("raw_l"), length),
            "raw_n": get_series(raw, opt.get("raw_n"), length),
            "raw_o": get_series(raw, opt.get("raw_o"), length),
        })

        frames.append(df)

    base = pd.concat(frames, ignore_index=True)

    base["code"] = base["code"].map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    base["category"] = base["category"].map(normalize_category)
    base["ingredient"] = base["ingredient"].map(normalize_ingredient)
    base["spec"] = base["spec"].map(normalize_spec)
    base["name"] = base["name"].map(normalize_name)
    base["manufacturer"] = base["manufacturer"].map(normalize_manufacturer)
    base["price"] = base["price_raw"].map(parse_price)

    base = base[
        (base["code"] != "")
        & (base["name"] != "")
        & (base["ingredient"] != "")
    ].copy()

    validate_base_df(base)
    return base


def build_aux05_duplicate_report(df: pd.DataFrame, sample_limit: int = 20) -> dict[str, Any]:
    if df.empty or "code" not in df.columns:
        return {
            "input_rows_after_code_filter": int(len(df)),
            "unique_code_count": 0,
            "duplicate_code_count": 0,
            "duplicate_rows_to_drop": 0,
            "conflicting_duplicate_code_count": 0,
            "duplicate_code_samples": [],
        }

    counts = df["code"].value_counts(dropna=False)
    duplicate_codes = [str(code) for code, count in counts.items() if str(code) != "" and int(count) > 1]
    value_cols = ["aux05_d", "aux05_e", "aux05_f", "aux05_g", "aux05_h"]

    samples: list[dict[str, Any]] = []
    conflicting_count = 0

    for code in duplicate_codes[:sample_limit]:
        group = df[df["code"] == code]
        unique_payload_count = int(group[value_cols].drop_duplicates().shape[0])
        if unique_payload_count > 1:
            conflicting_count += 1

        row_samples = []
        for _, r in group.head(5).iterrows():
            row_samples.append({c: safe_str(r.get(c)) for c in ["code", *value_cols]})

        samples.append({
            "code": code,
            "row_count": int(len(group)),
            "unique_payload_count": unique_payload_count,
            "has_conflict": unique_payload_count > 1,
            "rows_sample": row_samples,
        })

    for code in duplicate_codes[sample_limit:]:
        group = df[df["code"] == code]
        if int(group[value_cols].drop_duplicates().shape[0]) > 1:
            conflicting_count += 1

    return {
        "input_rows_after_code_filter": int(len(df)),
        "unique_code_count": int(df["code"].nunique(dropna=True)),
        "duplicate_code_count": int(len(duplicate_codes)),
        "duplicate_rows_to_drop": int(len(df) - df["code"].nunique(dropna=True)),
        "conflicting_duplicate_code_count": int(conflicting_count),
        "duplicate_code_samples": samples,
    }

def load_aux05(
    path: Path,
    inspection_registry: Optional[dict[str, Any]] = None,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    inspection: dict[str, Any] = {}
    raw = read_excel_auto_header(path, inspection=inspection)

    resolution: dict[str, Any] = {}
    cols = resolve_columns(
        raw,
        AUX05_COLUMNS,
        positional_fallbacks=AUX05_POSITIONAL_FALLBACKS,
        required=True,
        resolution_report=resolution,
    )
    inspection["column_resolution"] = {"required": resolution, "optional": {}}
    if inspection_registry is not None:
        inspection_registry[path.name] = inspection

    length = len(raw)
    df = pd.DataFrame({
        "code": get_series(raw, cols["code"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
        "aux05_d": get_series(raw, cols["d"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
        "aux05_e": get_series(raw, cols["e"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
        "aux05_f": get_series(raw, cols["f"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
        "aux05_g": get_series(raw, cols["g"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
        "aux05_h": get_series(raw, cols["h"], length).map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)),
    })

    df = df[df["code"] != ""].copy()
    duplicate_report = build_aux05_duplicate_report(df)

    df = df.drop_duplicates(subset=["code"], keep="first").copy()
    validate_aux05_df(df)
    return df, duplicate_report


def load_kiso(
    path: Path,
    inspection_registry: Optional[dict[str, Any]] = None,
) -> pd.DataFrame:
    inspection: dict[str, Any] = {}
    raw = read_excel_auto_header(path, inspection=inspection)

    resolution: dict[str, Any] = {}
    cols = resolve_columns(
        raw,
        KISO_COLUMNS,
        positional_fallbacks=KISO_POSITIONAL_FALLBACKS,
        required=True,
        resolution_report=resolution,
    )
    inspection["column_resolution"] = {"required": resolution, "optional": {}}
    if inspection_registry is not None:
        inspection_registry[path.name] = inspection

    length = len(raw)
    df = pd.DataFrame({
        "category": get_series(raw, cols["category"], length).map(normalize_category),
        "name": get_series(raw, cols["name"], length).map(normalize_name),
        "ingredient": get_series(raw, cols["ingredient"], length).map(normalize_ingredient),
        "spec": get_series(raw, cols["spec"], length).map(normalize_spec),
        "manufacturer": get_series(raw, cols["manufacturer"], length).map(normalize_manufacturer),
        "price": get_series(raw, cols["price"], length).map(parse_price),
    })

    df = df[
        (df["name"] != "")
        & (df["ingredient"] != "")
        & (df["spec"] != "")
    ].copy()

    validate_kiso_df(df)
    return df


def validate_addon_exclusion_df(df: pd.DataFrame) -> None:
    if df.empty:
        raise ValueError("addon exclusion df is empty")
    required_cols = ["category", "name", "ingredient", "spec", "manufacturer"]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"addon exclusion df に必要列がありません: {missing}")

    bad = df[
        df["category"].eq("")
        | df["name"].eq("")
        | df["ingredient"].eq("")
        | df["spec"].eq("")
    ]
    if not bad.empty:
        raise ValueError(
            "addon exclusion df に必須値欠損があります: "
            + json.dumps(bad.head(20).to_dict("records"), ensure_ascii=False)
        )


def load_addon_exclusion(
    path: Path,
    inspection_registry: Optional[dict[str, Any]] = None,
) -> pd.DataFrame:
    inspection: dict[str, Any] = {}
    raw = read_excel_auto_header(path, inspection=inspection)
    resolution: dict[str, Any] = {}
    cols = resolve_columns(
        raw,
        ADDON_EXCLUSION_COLUMNS,
        positional_fallbacks=ADDON_EXCLUSION_POSITIONAL_FALLBACKS,
        required=True,
        resolution_report=resolution,
    )
    inspection["column_resolution"] = {"required": resolution, "optional": {}}
    if inspection_registry is not None:
        inspection_registry[path.name] = inspection

    header_excel_row_number = int(inspection.get("header_excel_row_number") or 1)
    length = len(raw)
    raw_category = get_series(raw, cols["category"], length)
    raw_name = get_series(raw, cols["name"], length)
    raw_ingredient = get_series(raw, cols["ingredient"], length)
    raw_spec = get_series(raw, cols["spec"], length)
    raw_manufacturer = get_series(raw, cols["manufacturer"], length)

    df = pd.DataFrame({
        "source_file": path.name,
        "source_excel_row_number": [header_excel_row_number + 1 + int(i) for i in raw.index],
        "raw_category": raw_category.map(safe_str),
        "raw_name": raw_name.map(safe_str),
        "raw_ingredient": raw_ingredient.map(safe_str),
        "raw_spec": raw_spec.map(safe_str),
        "raw_manufacturer": raw_manufacturer.map(safe_str),
        "category": raw_category.map(normalize_category),
        "name": raw_name.map(normalize_name),
        "ingredient": raw_ingredient.map(normalize_ingredient),
        "spec": raw_spec.map(normalize_spec),
        "manufacturer": raw_manufacturer.map(normalize_manufacturer),
    })

    df = df[
        df[["category", "name", "ingredient", "spec", "manufacturer"]]
        .apply(lambda row: any(safe_str(v) != "" for v in row), axis=1)
    ].copy()
    validate_addon_exclusion_df(df)
    return df.reset_index(drop=True)



def read_generic_master_main_sheet(
    path: Path,
    inspection: Optional[dict[str, Any]] = None,
    max_scan_rows: int = 30,
    required_headers: Optional[list[str]] = None,
) -> pd.DataFrame:
    """一般名マスタの主表をシート名に依存せず検出する。

    現行一般名・バイオでは一般名コード/標準記載/成分名/規格を要求する。
    削除リストでは履歴保存を優先し、一般名コード/標準記載だけでも主表と認識する。
    """
    excel = pd.ExcelFile(path)
    if required_headers is None:
        required_headers = ["一般名コード", "一般名処方の標準的な記載", "成分名", "規格"]
    best: Optional[tuple[int, str, int]] = None  # score, sheet, row index

    for sheet_name in excel.sheet_names:
        raw_all = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=None)
        raw_nonempty = raw_all.dropna(how="all")
        for pos in range(min(max_scan_rows, len(raw_nonempty))):
            idx = int(raw_nonempty.index[pos])
            values = [nfkc(v) for v in raw_nonempty.iloc[pos].tolist() if nfkc(v)]
            score = sum(
                1 for header in required_headers
                if any(v == header or v.startswith(header) for v in values)
            )
            if best is None or score > best[0]:
                best = (score, sheet_name, idx)
            if score == len(required_headers):
                break
        if best is not None and best[0] == len(required_headers):
            break

    if best is None or best[0] < len(required_headers):
        raise ValueError(
            f"一般名マスタ主表を特定できません: file={path.name}, "
            f"best_score={best[0] if best else 0}/{len(required_headers)}"
        )

    score, sheet_name, header_idx = best
    df = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=header_idx)
    df = df.dropna(how="all")
    df.columns = [nfkc(c) if nfkc(c) else f"__col_{i}" for i, c in enumerate(df.columns)]
    if inspection is not None:
        inspection.update({
            "file_name": path.name,
            "role": infer_source_role(path.name),
            "sheet_name": sheet_name,
            "header_row_index_zero_based": int(header_idx),
            "header_excel_row_number": int(header_idx + 1),
            "header_score": int(score),
            "generic_master_required_header_score": int(score),
            "columns": [str(c) for c in df.columns],
        })
    return df


def validate_generic_master_df(
    df: pd.DataFrame,
    source_label: str,
    *,
    master_type: str,
) -> None:
    if df.empty:
        raise ValueError(f"{source_label} is empty")

    # 削除リストは「かつて存在した一般名コードと標準記載」を履歴として保持する資料。
    # 成分名・規格が空欄の公式行が存在するため、deleted では両列/両値を必須にしない。
    required_cols = ["generic_code", "standard_name"]
    if master_type != "deleted":
        required_cols += ["ingredient", "spec"]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"{source_label} に必要列がありません: {missing}")

    invalid_codes = sorted({
        safe_str(v) for v in df["generic_code"].tolist()
        if safe_str(v) and not GENERIC_CODE_RE.fullmatch(nfkc(v).upper())
    })
    if invalid_codes:
        raise ValueError(
            f"{source_label} に不正な一般名コードがあります: {invalid_codes[:20]}"
        )

    bad_mask = df["generic_code"].map(safe_str).eq("") | df["standard_name"].map(safe_str).eq("")
    if master_type != "deleted":
        bad_mask |= df["ingredient"].map(safe_str).eq("") | df["spec"].map(safe_str).eq("")
    bad = df[bad_mask]
    if not bad.empty:
        raise ValueError(
            f"{source_label} に必須値欠損があります: "
            + json.dumps(bad.head(20).to_dict("records"), ensure_ascii=False)
        )


def load_generic_master_source(
    path: Path,
    *,
    master_type: str,
    status: str,
    inspection_registry: Optional[dict[str, Any]] = None,
) -> pd.DataFrame:
    """一般名処方マスタ系の主表を読む。

    現行一般名・バイオでは一般名コード/標準記載/成分名/規格を必須とする。
    削除リストでは一般名コード/標準記載のみ必須とし、成分名・規格は欠損を許容する。
    区分・加算対象・例外コード・最低薬価・備考は任意列として扱う。
    """
    inspection: dict[str, Any] = {}
    deleted_mode = master_type == "deleted"
    main_required_headers = (
        ["一般名コード", "一般名処方の標準的な記載"]
        if deleted_mode
        else ["一般名コード", "一般名処方の標準的な記載", "成分名", "規格"]
    )
    raw = read_generic_master_main_sheet(
        path,
        inspection=inspection,
        required_headers=main_required_headers,
    )

    required_mapping = (
        {k: v for k, v in GENERIC_MASTER_REQUIRED_COLUMNS.items() if k in {"generic_code", "standard_name"}}
        if deleted_mode
        else GENERIC_MASTER_REQUIRED_COLUMNS
    )
    optional_mapping = dict(GENERIC_MASTER_OPTIONAL_COLUMNS)
    if deleted_mode:
        optional_mapping = {
            "ingredient": GENERIC_MASTER_REQUIRED_COLUMNS["ingredient"],
            "spec": GENERIC_MASTER_REQUIRED_COLUMNS["spec"],
            **optional_mapping,
        }

    required_resolution: dict[str, Any] = {}
    required_cols = resolve_columns(
        raw,
        required_mapping,
        required=True,
        resolution_report=required_resolution,
    )
    optional_resolution: dict[str, Any] = {}
    optional_cols = resolve_columns(
        raw,
        optional_mapping,
        required=False,
        resolution_report=optional_resolution,
    )
    inspection["column_resolution"] = {
        "required": required_resolution,
        "optional": optional_resolution,
    }
    if inspection_registry is not None:
        inspection_registry[path.name] = inspection

    length = len(raw)
    header_excel_row_number = int(inspection.get("header_excel_row_number") or 1)

    def series(logical: str, required: bool = False) -> pd.Series:
        col = required_cols.get(logical) if required else optional_cols.get(logical)
        return get_series(raw, col, length)

    raw_code = series("generic_code", required=True)
    raw_standard = series("standard_name", required=True)
    raw_ingredient = series("ingredient", required=not deleted_mode)
    raw_spec = series("spec", required=not deleted_mode)
    raw_category = series("category")
    raw_addition = series("addition_target")
    raw_exception = series("exception_code")
    raw_minimum_price = series("minimum_price")
    raw_remarks = series("remarks")

    df = pd.DataFrame({
        "source_file": path.name,
        "source_sheet": safe_str(inspection.get("sheet_name")),
        "source_excel_row_number": [header_excel_row_number + 1 + int(i) for i in raw.index],
        "master_type": master_type,
        "status": status,
        "generic_code": raw_code.map(lambda v: nfkc(v).upper()),
        # official text は原文性を優先し、strip のみ。NFKC済み派生値は registry 側で比較に使う。
        "standard_name": raw_standard.map(lambda v: safe_str(v).strip()),
        "ingredient": raw_ingredient.map(normalize_ingredient),
        "spec": raw_spec.map(normalize_spec),
        "category": raw_category.map(normalize_category),
        "addition_target": raw_addition.map(lambda v: safe_str(v).strip()),
        "exception_code": raw_exception.map(lambda v: safe_str(v).strip()),
        "minimum_price": raw_minimum_price.map(
            lambda v: decimal_to_json_price(parse_price(v)) if not is_missing(v) else None
        ),
        "remarks": raw_remarks.map(lambda v: safe_str(v).strip()),
    })

    df = df[df["generic_code"].ne("")].copy()
    # バイオ主表で区分列が無い場合は、公式ページの定義に従って注射薬として補う。
    if master_type == "bio":
        df.loc[df["category"].eq(""), "category"] = "注射薬"
    df.loc[df["category"].eq(""), "category"] = None
    if deleted_mode:
        for c in ["ingredient", "spec"]:
            df.loc[df[c].map(safe_str).eq(""), c] = None
    for c in ["addition_target", "exception_code", "minimum_price", "remarks"]:
        df.loc[df[c].eq(""), c] = None

    validate_generic_master_df(
        df,
        f"generic master ({master_type})",
        master_type=master_type,
    )
    return df.reset_index(drop=True)


def _find_exception_mapping_header(raw_all: pd.DataFrame, max_scan_rows: int = 40) -> Optional[int]:
    price_candidates = {
        "薬価基準収載医薬品コード", "薬価基準収載品目コード", "薬価基準収載コード",
    }
    generic_candidates = {
        "一般名コード", "一般名処方コード", "例外一般名コード",
    }
    raw_nonempty = raw_all.dropna(how="all")
    for pos in range(min(max_scan_rows, len(raw_nonempty))):
        idx = int(raw_nonempty.index[pos])
        values = [nfkc(v) for v in raw_nonempty.iloc[pos].tolist()]
        has_price = any(any(v == c or v.startswith(c) for c in price_candidates) for v in values if v)
        has_generic = any(any(v == c or v.startswith(c) for c in generic_candidates) for v in values if v)
        if has_price and has_generic:
            return idx
    return None


def load_generic_exception_mappings(path: Path) -> pd.DataFrame:
    """Excelに添付された例外コード品目対照表を探索して読む。

    シート名には依存せず、薬価基準収載医薬品コード + 一般名コードの見出しを持つ
    シートだけを対象にする。見つからなければ空DataFrameを返す。
    """
    rows: list[dict[str, Any]] = []
    excel = pd.ExcelFile(path)
    for sheet_name in excel.sheet_names:
        raw_all = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=None)
        header_idx = _find_exception_mapping_header(raw_all)
        if header_idx is None:
            continue
        df = pd.read_excel(excel, sheet_name=sheet_name, dtype=str, header=header_idx)
        df = df.dropna(how="all")
        df.columns = [nfkc(c) if nfkc(c) else f"__col_{i}" for i, c in enumerate(df.columns)]
        resolution: dict[str, Any] = {}
        cols = resolve_columns(
            df,
            {
                "mhlw_code": ["薬価基準収載医薬品コード", "薬価基準収載品目コード", "薬価基準収載コード"],
                "generic_code": ["一般名コード", "一般名処方コード", "例外一般名コード"],
            },
            required=True,
            resolution_report=resolution,
        )
        for i, r in df.iterrows():
            mhlw_code = nfkc(r.get(cols["mhlw_code"])).upper()
            generic_code = nfkc(r.get(cols["generic_code"])).upper()
            if not MHLW_CODE_RE.fullmatch(mhlw_code):
                continue
            if not GENERIC_CODE_RE.fullmatch(generic_code):
                continue
            rows.append({
                "mhlw_code": mhlw_code,
                "generic_code": generic_code,
                "source_file": path.name,
                "source_sheet": sheet_name,
                "source_excel_row_number": int(header_idx + 2 + int(i)),
            })

    if not rows:
        return pd.DataFrame(columns=[
            "mhlw_code", "generic_code", "source_file", "source_sheet", "source_excel_row_number"
        ])
    out = pd.DataFrame(rows).drop_duplicates().reset_index(drop=True)
    conflicts = out.groupby("mhlw_code")["generic_code"].nunique()
    conflicting_codes = conflicts[conflicts > 1].index.tolist()
    if conflicting_codes:
        raise ValueError(
            "一般名例外コード品目対照表で同一薬価コードが複数一般名コードに対応しています: "
            + ", ".join(conflicting_codes[:20])
        )
    return out


def load_manual_aliases(path: Optional[Path]) -> list[dict[str, Any]]:
    if path is None:
        return []
    if not path.exists():
        raise FileNotFoundError(f"manual aliases file not found: {path}")
    with path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, list):
        raise ValueError("manual_aliases.json は配列である必要があります")
    return data

def load_all_sources(
    input_dir: Path,
    manual_aliases_path: Optional[Path],
    file_config: InputFileConfig,
) -> dict[str, Any]:
    base_paths = [input_dir / name for name in file_config.base_files]
    aux05_path = input_dir / file_config.aux05_file
    kiso_path = input_dir / file_config.kiso_file
    addon_exclusion_path = (
        input_dir / file_config.addon_exclusion_file
        if file_config.addon_exclusion_file
        else None
    )
    generic_master_path = (
        input_dir / file_config.generic_master_file
        if file_config.generic_master_file
        else None
    )
    bio_generic_master_path = (
        input_dir / file_config.bio_generic_master_file
        if file_config.bio_generic_master_file
        else None
    )
    generic_master_deleted_path = (
        input_dir / file_config.generic_master_deleted_file
        if file_config.generic_master_deleted_file
        else None
    )

    source_inspections: dict[str, Any] = {}
    base = load_base_master(base_paths, inspection_registry=source_inspections)
    aux05, aux05_duplicate_report = load_aux05(aux05_path, inspection_registry=source_inspections)
    kiso = load_kiso(kiso_path, inspection_registry=source_inspections)
    addon_exclusion = (
        load_addon_exclusion(addon_exclusion_path, inspection_registry=source_inspections)
        if addon_exclusion_path is not None
        else pd.DataFrame()
    )
    generic_master = (
        load_generic_master_source(
            generic_master_path, master_type="generic", status="active",
            inspection_registry=source_inspections,
        )
        if generic_master_path is not None else pd.DataFrame()
    )
    bio_generic_master = (
        load_generic_master_source(
            bio_generic_master_path, master_type="bio", status="active",
            inspection_registry=source_inspections,
        )
        if bio_generic_master_path is not None else pd.DataFrame()
    )
    generic_master_deleted = (
        load_generic_master_source(
            generic_master_deleted_path, master_type="deleted", status="deleted",
            inspection_registry=source_inspections,
        )
        if generic_master_deleted_path is not None else pd.DataFrame()
    )
    generic_exception_frames = []
    for candidate in [generic_master_path, bio_generic_master_path]:
        if candidate is not None:
            exc = load_generic_exception_mappings(candidate)
            if not exc.empty:
                generic_exception_frames.append(exc)
    generic_exception_mappings = (
        pd.concat(generic_exception_frames, ignore_index=True).drop_duplicates().reset_index(drop=True)
        if generic_exception_frames
        else pd.DataFrame(columns=[
            "mhlw_code", "generic_code", "source_file", "source_sheet", "source_excel_row_number"
        ])
    )
    manual_aliases = load_manual_aliases(manual_aliases_path)

    processed_paths = [*base_paths, aux05_path, kiso_path]
    for optional_path in [
        addon_exclusion_path, generic_master_path, bio_generic_master_path, generic_master_deleted_path
    ]:
        if optional_path is not None:
            processed_paths.append(optional_path)
    source_manifest = [
        build_source_manifest_entry(
            p,
            processed=True,
            required=True,
            inspection=source_inspections.get(p.name),
        )
        for p in processed_paths
    ]
    return {
        "base": base,
        "aux05": aux05,
        "kiso": kiso,
        "addon_exclusion": addon_exclusion,
        "generic_master": generic_master,
        "bio_generic_master": bio_generic_master,
        "generic_master_deleted": generic_master_deleted,
        "generic_exception_mappings": generic_exception_mappings,
        "manual_aliases": manual_aliases,
        "source_files": [p.name for p in processed_paths],
        "input_file_config": asdict(file_config),
        "source_manifest": source_manifest,
        "source_inspections": source_inspections,
        "aux05_duplicate_report": aux05_duplicate_report,
        "unprocessed_optional_files": {},
    }


# =========================================================
# join / flags / search
# =========================================================

def join_aux05(base: pd.DataFrame, aux05: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    joined = base.merge(aux05, how="left", on="code")

    base_codes = set(base["code"].dropna().tolist())
    aux_codes = set(aux05["code"].dropna().tolist())

    report = {
        "base_has_no_aux05": len(base_codes - aux_codes),
        "aux05_has_no_base": len(aux_codes - base_codes),
        "base_and_aux05_matched": len(base_codes & aux_codes),
    }
    return joined, report

def collect_mark_other(row: pd.Series) -> list[str]:
    values = [normalize_text(row.get("mark_e")), normalize_text(row.get("mark_f")), normalize_text(row.get("mark_g"))]
    cleaned = []
    for v in values:
        if v and v not in {"局", "麻"}:
            cleaned.append(v)

    seen = set()
    result = []
    for v in cleaned:
        if v not in seen:
            seen.add(v)
            result.append(v)
    return result

def derive_flags(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    e = df["mark_e"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    f = df["mark_f"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    g = df["mark_g"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))

    df["mark_jp"] = e.eq("局") | f.eq("局") | g.eq("局")
    df["mark_narcotic"] = e.eq("麻") | f.eq("麻") | g.eq("麻")
    df["mark_other"] = df.apply(collect_mark_other, axis=1)

    raw_j = df["raw_j"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    raw_k = df["raw_k"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    raw_l = df["raw_l"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    raw_n = df["raw_n"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    aux05_f = df["aux05_f"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))
    aux05_h = df["aux05_h"].fillna("").map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES))

    df["is_generic_designated"] = raw_j.eq("後発品")
    df["is_originator_designated"] = raw_k.isin(["先発品", "準先発品"])
    df["has_generic_equivalent"] = raw_l.isin(["○", "有"])

    df["generic_price_marker"] = raw_j.where(raw_j.eq("★"), "")
    df["originator_price_marker"] = raw_j.where(raw_j.eq("☆"), "")

    df["generic_info_available"] = raw_j.ne("") | raw_k.ne("") | raw_l.ne("")

    df["is_transitional"] = raw_n.ne("") | aux05_f.ne("")
    df["excluded_from_addon"] = aux05_h.ne("")

    return df

def infer_dosage_form(name: str) -> str:
    for pat, label in DOSAGE_PATTERNS:
        if re.search(pat, name, re.IGNORECASE):
            return label
    if "錠" in name:
        return "錠"
    return "その他"


DOSAGE_FORM_CONFIDENCE = {"high": 1.0, "medium": 0.8, "low": 0.6}


def load_dosage_form_dictionary(path: Optional[Path]) -> tuple[Optional[dict[str, Any]], dict[str, Any]]:
    """V7剤形辞書を読み込む。standalone版では未指定時に内蔵辞書を使う。"""
    if path is None:
        data = json.loads(EMBEDDED_DOSAGE_FORM_DICTIONARY_JSON)
        source_status = "configured_embedded"
        source_name = EMBEDDED_DOSAGE_FORM_DICTIONARY_FILE_NAME
        source_sha256 = EMBEDDED_DOSAGE_FORM_DICTIONARY_SHA256
    else:
        if not path.exists():
            raise FileNotFoundError(f"剤形辞書が見つかりません: {path}")
        with path.open("r", encoding="utf-8") as f:
            data = json.load(f)
        source_status = "configured"
        source_name = path.name
        source_sha256 = sha256_file(path)
    if not isinstance(data, dict):
        raise ValueError("剤形辞書JSONはオブジェクトである必要があります")
    rules = data.get("form_rules")
    completion_rules = data.get("completion_rules")
    if not isinstance(rules, list) or not rules:
        raise ValueError("剤形辞書 form_rules は空でない配列である必要があります")
    if not isinstance(completion_rules, list):
        raise ValueError("剤形辞書 completion_rules は配列である必要があります")
    return data, {
        "status": source_status,
        "file_name": source_name,
        "sha256": source_sha256,
        "dictionary_schema_version": data.get("schema_version"),
        "form_rule_count": len(rules),
        "brand_form_alias_rule_count": len(data.get("brand_form_alias_rules", []) or []),
        "completion_rule_count": len(completion_rules),
    }


def _dosage_rule_matches(rule: dict[str, Any], category: str, name: str) -> bool:
    categories = rule.get("categories") or []
    if categories and category not in categories:
        return False
    match_type = safe_str(rule.get("match"))
    pattern = safe_str(rule.get("pattern"))
    if match_type == "substring":
        return bool(pattern and pattern in name)
    if match_type == "regex":
        return bool(pattern and re.search(pattern, name, re.IGNORECASE))
    if match_type == "category_fallback":
        return True
    raise ValueError(f"未知の剤形辞書 match type: {match_type!r} rule_id={rule.get('rule_id')!r}")


def _dosage_assignment_from_rule(rule: dict[str, Any], derived_stage: str) -> dict[str, Any]:
    confidence_label = safe_str(rule.get("confidence")) or "high"
    confidence = DOSAGE_FORM_CONFIDENCE.get(confidence_label)
    if confidence is None:
        raise ValueError(f"未知の剤形 confidence: {confidence_label!r} rule_id={rule.get('rule_id')!r}")
    return {
        "base": safe_str(rule.get("base_form")) or None,
        "detail": safe_str(rule.get("detail_form")) or None,
        "display": safe_str(rule.get("display_form")) or safe_str(rule.get("detail_form")) or None,
        "modifiers": [safe_str(x) for x in (rule.get("modifiers") or []) if safe_str(x)],
        "derived_by": f"{derived_stage}:{safe_str(rule.get('rule_id'))}",
        "confidence": confidence,
    }


def _spec_completion_rule_matches(rule_id: str, category: str, name: str, spec: str) -> bool:
    if rule_id == "spec_oral_capsule":
        return category == "内用薬" and "1カプセル" in spec
    if rule_id == "spec_reconstituted_liquid":
        return category == "外用薬" and "溶解後の液として" in spec
    if rule_id == "spec_external_blister":
        return category == "外用薬" and "ブリスター" in spec
    return False



ADMINISTRATION_ROUTE_PATTERNS: list[tuple[str, str]] = [
    (r"硝子体内", "硝子体内"),
    (r"胸膜腔内", "胸膜腔内"),
    (r"点滴静注", "点滴静注"),
    (r"静脈用", "静注"),
    (r"冠動注", "冠動注"),
    (r"静注", "静注"),
    (r"筋注", "筋注"),
    (r"皮下注", "皮下注"),
    (r"関節注", "関節内"),
    (r"髄注", "髄腔内"),
    (r"動注", "動注"),
]

EXTERNAL_ROUTE_ORDER = ["点眼", "点耳", "点鼻"]


def _append_route(routes: list[str], route: str) -> None:
    if route and route not in routes:
        routes.append(route)


def extract_administration_routes(category: str, name: str) -> list[str]:
    """投与経路を剤形から独立して抽出する。

    注射薬では静注/筋注/皮下注などを、外用薬では眼・耳・鼻の使用部位を扱う。
    剤形そのもの（液、軟膏、スプレー等）はここでは決めない。
    """
    routes: list[str] = []

    if category == "注射薬":
        for pattern, label in ADMINISTRATION_ROUTE_PATTERNS:
            if re.search(pattern, name, re.IGNORECASE) and label not in routes:
                # 点滴静注に含まれる静注、冠動注に含まれる動注は重複登録しない。
                if label == "静注" and "点滴静注" in routes:
                    continue
                if label == "動注" and "冠動注" in routes:
                    continue
                routes.append(label)
        return routes

    if category != "外用薬":
        return routes

    # 科名ベースの複合用途を先に処理する。
    if re.search(r"(?:眼科)?耳鼻科", name):
        # 「眼科耳鼻科」「眼耳鼻科」は眼・耳・鼻すべて。
        if "眼" in name:
            _append_route(routes, "点眼")
        _append_route(routes, "点耳")
        _append_route(routes, "点鼻")
    if "眼科耳科" in name:
        _append_route(routes, "点眼")
        _append_route(routes, "点耳")

    # 明示的な投与部位語。
    if re.search(r"点眼|洗眼|眼軟膏|眼科", name):
        _append_route(routes, "点眼")
    if re.search(r"点耳|耳科", name):
        _append_route(routes, "点耳")
    if re.search(r"点鼻|鼻用|鼻腔", name):
        _append_route(routes, "点鼻")

    # 出力順序を固定する。
    return [r for r in EXTERNAL_ROUTE_ORDER if r in routes]


def _infer_injection_physical_form(name: str, assignment: dict[str, Any]) -> dict[str, Any]:
    """注射薬の route 表記と物理的剤形を分離する。

    安全側の方針:
      - 「注射液」「静注液」「点滴静注液」等、液剤が明示された場合だけ注射液とする。
      - 「注射用」が独立して明示された場合は注射用として保持する。
      - route語だけの「静注」「点滴静注」「筋注」「皮下注」や単なる「○○注」は
        物理的剤形を断定せず null にし、後段の family9 unanimous 補完に委ねる。
      - 懸濁剤など、辞書が明示的に物理剤形を示すものは保持する。
    """
    a = dict(assignment)
    a["modifiers"] = list(assignment.get("modifiers") or [])

    # 明示的な非汎用物理剤形はそのまま保持。
    detail = safe_str(a.get("detail"))
    if detail in {"懸濁剤", "乳剤", "懸濁液"}:
        a["base"] = "注射剤"
        a["display"] = "注射剤"
        return a

    # route + 液 の表現を含め、液剤が明示されたものを注射液へcanonicalize。
    if re.search(r"(?:注射液|点滴静注液|静注液|筋注液|皮下注液|関節注液|髄注液|動注液)", name):
        a["base"] = "注射剤"
        a["detail"] = "注射液"
        a["display"] = "注射剤"
        a["derived_by"] = f"{safe_str(a.get('derived_by'))}|injection_physical:explicit_liquid".strip("|")
        a["confidence"] = 1.0
        return a

    # 「注射用○○」「○○注射用」の明示。ただし「注射用キット」「注射用水」は
    # 物理剤形そのものを意味しないので除外する。
    if "注射用" in name and not re.search(r"注射用(?:キット|水)", name):
        a["base"] = "注射剤"
        a["detail"] = "注射用"
        a["display"] = "注射剤"
        a["derived_by"] = f"{safe_str(a.get('derived_by'))}|injection_physical:explicit_for_injection".strip("|")
        a["confidence"] = 1.0
        return a

    # route表現や単なる「注」だけでは液/粉末を断定しない。
    a["base"] = None
    a["detail"] = None
    a["display"] = None
    a["derived_by"] = "injection_physical:unresolved_route_or_abbrev"
    a["confidence"] = None
    return a


def _canonicalize_external_route_form(name: str, assignment: dict[str, Any], routes: list[str]) -> dict[str, Any]:
    """眼・耳・鼻の route と物理剤形を分離する。

    detail は原文由来の語を保持し、display は物理剤形へ寄せる。
    route は administration_routes 側で保持する。
    """
    if not routes:
        return assignment

    a = dict(assignment)
    a["modifiers"] = list(assignment.get("modifiers") or [])
    detail = safe_str(a.get("detail"))

    # 「眼科外用液用」のような「液を調製するための製剤」は、現物を液剤と断定しない。
    if "外用液用" in name:
        a["base"] = None
        a["detail"] = None
        a["display"] = None
        a["derived_by"] = "external_route_form:unresolved_for_solution_preparation"
        a["confidence"] = None
        return a

    # 液剤の明示。"点眼用"のような用時調製製剤は液と断定しない。
    explicit_liquid_tokens = (
        "点眼液", "点耳液", "点鼻液", "洗眼液",
        "眼科耳鼻科用液", "眼耳鼻科用液", "眼科耳科用液", "耳鼻科用液", "耳科用液",
        "点眼点耳点鼻液", "点眼・点耳・点鼻液", "点眼・点鼻液",
    )
    if any(token in name for token in explicit_liquid_tokens) or (
        re.search(r"点眼・点鼻用.*液", name) is not None
    ):
        a["base"] = "液剤"
        # detail は商品名に明示された複合用途表現を優先して保持する。
        detail_tokens = (
            "点眼・点耳・点鼻液", "点眼点耳点鼻液",
            "眼科耳鼻科用液", "眼耳鼻科用液", "眼科耳科用液",
            "点眼・点鼻液", "耳鼻科用液", "耳科用液",
            "点眼液", "点耳液", "点鼻液", "洗眼液",
        )
        explicit_detail = next((token for token in detail_tokens if token in name), None)
        if explicit_detail == "点眼点耳点鼻液":
            explicit_detail = "点眼・点耳・点鼻液"
        a["detail"] = explicit_detail or detail or "液剤"
        a["display"] = "液剤"
        a["derived_by"] = f"{safe_str(a.get('derived_by'))}|external_route_form:liquid".strip("|")
        return a

    # 眼・耳・鼻で剤形が明示されたものは物理剤形をdisplayへ。
    if "軟膏" in detail or "眼軟膏" in name:
        a["base"] = "軟膏"
        a["display"] = "軟膏"
    elif "スプレー" in detail or "スプレー" in name:
        a["base"] = "スプレー"
        a["display"] = "スプレー"
    elif any(token in detail for token in ("粉末", "パウダー")) or any(token in name for token in ("点鼻粉末", "鼻用パウダー")):
        a["base"] = "粉末剤"
        a["display"] = "粉末剤"
    return a


def _apply_structured_form_postprocess(category: str, name: str, assignment: dict[str, Any]) -> dict[str, Any]:
    """base/detail/modifierを保ったままdisplayを安全にcanonicalizeする。"""
    a = {
        "base": assignment.get("base"),
        "detail": assignment.get("detail"),
        "display": assignment.get("display"),
        "modifiers": list(assignment.get("modifiers") or []),
        "derived_by": assignment.get("derived_by"),
        "confidence": assignment.get("confidence"),
    }
    base = safe_str(a.get("base"))
    detail = safe_str(a.get("detail"))
    modifiers = [safe_str(x) for x in a.get("modifiers", []) if safe_str(x)]

    routes = extract_administration_routes(category, name)

    # 注射の投与経路は administration_routes に分離し、物理剤形は別判定する。
    if category == "注射薬":
        route_tokens = {"硝子体内", "胸膜腔内", "点滴静注", "静注", "筋注", "皮下注", "関節", "髄腔内", "動注", "冠動注"}
        a["modifiers"] = [m for m in modifiers if m not in route_tokens]
        return _infer_injection_physical_form(name, a)

    # OD/口腔内崩壊は徐放性と独立したmodifierとして扱う。
    is_orodispersible = (
        category == "内用薬" and base == "錠" and (
            detail in {"OD錠", "口腔内崩壊錠", "D錠", "ザイディス錠", "RM錠", "RPD錠", "レディタブ錠"}
            or "OD" in modifiers or "口腔内崩壊" in modifiers
        )
    )

    # 徐放性は剤形本体とは別modifierとして解析する。
    if category == "内用薬" and base in {"錠", "カプセル", "顆粒", "細粒", "ドライシロップ"}:
        subtype = None
        if base in {"錠", "カプセル", "顆粒"}:
            for token in ("CR", "SR", "LA"):
                if re.search(rf"{token}(?=(?:配合)?{re.escape(base)})", name, re.IGNORECASE):
                    subtype = token
                    break
        has_sustained = "徐放" in name or subtype is not None
        if has_sustained:
            if "徐放" not in modifiers:
                modifiers.append("徐放")
            if subtype and subtype not in modifiers:
                modifiers.append(subtype)

            if is_orodispersible:
                if "OD錠" in name:
                    a["detail"] = "徐放OD錠"
                elif "口腔内崩壊錠" in name:
                    a["detail"] = "徐放口腔内崩壊錠"
                else:
                    a["detail"] = f"徐放{detail or base}"
                a["display"] = "徐放口腔内崩壊錠"
            else:
                if subtype:
                    a["detail"] = f"{subtype}{base}"
                elif not detail.startswith("徐放"):
                    a["detail"] = f"徐放{base}"
                a["display"] = f"徐放{base}"

    detail = safe_str(a.get("detail"))
    if is_orodispersible:
        a["display"] = "徐放口腔内崩壊錠" if "徐放" in modifiers else "口腔内崩壊錠"

    if category == "外用薬" and detail in {"パッチ", "テープ", "貼付剤"}:
        a["base"] = "貼付剤"
        a["display"] = "貼付剤"

    if detail == "ジェル":
        a["base"] = "ゲル"
        a["display"] = "ゲル"

    a["modifiers"] = modifiers
    if category == "外用薬":
        a = _canonicalize_external_route_form(name, a, routes)
    return a


def _preview_group_key(category: str, ingredient: str, spec: str, display: str, routes: list[str]) -> str:
    parts = [safe_str(category), safe_str(ingredient), safe_str(spec), safe_str(display)]
    # 眼・耳・鼻は route を剤形から分離したため、外用薬だけroute集合をキーに保持する。
    # 注射routeは現段階では表示グループ分割に使わない。
    if category == "外用薬" and routes:
        route_order = {name: idx for idx, name in enumerate(EXTERNAL_ROUTE_ORDER)}
        route_values = sorted(set(routes), key=lambda x: (route_order.get(x, 999), x))
        parts.append("route=" + "+".join(route_values))
    return "|".join(parts)


def add_structured_dosage_form_fields(
    df: pd.DataFrame,
    dictionary: Optional[dict[str, Any]],
    dictionary_meta: Optional[dict[str, Any]] = None,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """新剤形モデルを旧剤形・旧表示キーと並行生成する。"""
    result = df.copy()
    result["dosage_form_base_v7"] = None
    result["dosage_form_detail_v7"] = None
    result["dosage_form_display_v7"] = None
    result["dosage_form_modifiers_v7"] = [[] for _ in range(len(result))]
    result["dosage_form_derived_by_v7"] = None
    result["dosage_form_confidence_v7"] = None
    result["administration_routes_v7"] = [[] for _ in range(len(result))]
    result["administration_route_derived_by_v7"] = None
    result["administration_route_confidence_v7"] = None
    result["display_group_key_v7_preview"] = None

    if dictionary is None:
        report = dict(dictionary_meta or {})
        report.update({
            "total_rows": int(len(result)), "classified_rows": 0, "null_rows": int(len(result)),
            "classification_rate": 0.0, "parallel_mode": True,
            "legacy_display_group_key_unchanged": True,
        })
        return result, report

    rules = sorted(dictionary.get("form_rules", []), key=lambda r: (int(r.get("priority", 999999)), safe_str(r.get("rule_id"))))
    brand_alias_rules = dictionary.get("brand_form_alias_rules", [])
    completion_rules = dictionary.get("completion_rules", [])
    stage_counts = {"brand_alias": 0, "name_rule": 0, "category_fallback": 0, "family9_consensus": 0, "injection_broad_fallback": 0, "spec_inference": 0}
    rule_counts: dict[str, int] = {}

    def assign(idx: Any, assignment: dict[str, Any]) -> None:
        result.at[idx, "dosage_form_base_v7"] = assignment["base"]
        result.at[idx, "dosage_form_detail_v7"] = assignment["detail"]
        result.at[idx, "dosage_form_display_v7"] = assignment["display"]
        result.at[idx, "dosage_form_modifiers_v7"] = assignment["modifiers"]
        result.at[idx, "dosage_form_derived_by_v7"] = assignment["derived_by"]
        result.at[idx, "dosage_form_confidence_v7"] = assignment["confidence"]

    for idx, row in result.iterrows():
        category = normalize_text(row.get("category"), COMMON_TOKEN_ALIASES)
        name = normalize_text(row.get("name"), COMMON_TOKEN_ALIASES)

        routes = extract_administration_routes(category, name)
        if routes:
            result.at[idx, "administration_routes_v7"] = routes
            result.at[idx, "administration_route_derived_by_v7"] = "product_name_explicit"
            result.at[idx, "administration_route_confidence_v7"] = 1.0

        matched = False
        for rule in brand_alias_rules:
            if _dosage_rule_matches(rule, category, name):
                assignment = _apply_structured_form_postprocess(
                    category, name, _dosage_assignment_from_rule(rule, "brand_alias")
                )
                assign(idx, assignment)
                stage_counts["brand_alias"] += 1
                rid = safe_str(rule.get("rule_id")); rule_counts[rid] = rule_counts.get(rid, 0) + 1
                matched = True
                break
        if matched:
            continue

        for rule in rules:
            if _dosage_rule_matches(rule, category, name):
                stage = "category_fallback" if safe_str(rule.get("match")) == "category_fallback" else "name_rule"
                assignment = _apply_structured_form_postprocess(
                    category, name, _dosage_assignment_from_rule(rule, stage)
                )
                assign(idx, assignment)
                stage_counts[stage] += 1
                rid = safe_str(rule.get("rule_id")); rule_counts[rid] = rule_counts.get(rid, 0) + 1
                break

    family_rule = next((r for r in completion_rules if safe_str(r.get("rule_id")) == "family9_unanimous"), None)
    if family_rule is not None:
        classified = result[result["dosage_form_detail_v7"].notna()].copy()
        classified["_family9"] = classified["code"].fillna("").astype(str).str[:9]
        evidence: dict[tuple[str, str], list[dict[str, Any]]] = {}
        for _, r in classified.iterrows():
            key = (safe_str(r.get("category")), safe_str(r.get("_family9")))
            evidence.setdefault(key, []).append({
                "base": safe_str(r.get("dosage_form_base_v7")) or None,
                "detail": safe_str(r.get("dosage_form_detail_v7")) or None,
                "display": safe_str(r.get("dosage_form_display_v7")) or None,
                "modifiers": list(r.get("dosage_form_modifiers_v7") or []),
            })
        for idx, row in result[result["dosage_form_detail_v7"].isna()].iterrows():
            code = safe_str(row.get("code"))
            if len(code) < 9: continue
            siblings = evidence.get((safe_str(row.get("category")), code[:9]), [])
            details = {x["detail"] for x in siblings if x["detail"]}
            if len(details) != 1: continue
            detail = next(iter(details))
            signatures = {(x["base"], x["detail"], x["display"], tuple(x["modifiers"])) for x in siblings if x["detail"] == detail}
            if len(signatures) != 1: continue
            base, _, display, modifiers = next(iter(signatures))
            assign(idx, {"base": base, "detail": detail, "display": display, "modifiers": list(modifiers),
                         "derived_by": "family9_consensus:family9_unanimous", "confidence": 1.0})
            stage_counts["family9_consensus"] += 1
            rule_counts["family9_unanimous"] = rule_counts.get("family9_unanimous", 0) + 1

    # 注射薬で物理剤形を特定できないものは、routeと混ぜずに広義の「注射剤」とする。
    # これは液/粉末を推定するものではなく、category-levelの安全なcanonical form。
    injection_unresolved = result[
        result["dosage_form_detail_v7"].isna()
        & result["category"].map(lambda x: normalize_text(x, COMMON_TOKEN_ALIASES)).eq("注射薬")
    ]
    for idx, _row in injection_unresolved.iterrows():
        assign(idx, {
            "base": "注射剤",
            "detail": "注射剤",
            "display": "注射剤",
            "modifiers": [],
            "derived_by": "category_fallback:injection_broad_after_route_split",
            "confidence": 0.8,
        })
        stage_counts["injection_broad_fallback"] += 1
        rule_counts["injection_broad_after_route_split"] = rule_counts.get("injection_broad_after_route_split", 0) + 1

    spec_rules = [r for r in completion_rules if safe_str(r.get("stage")) == "spec_inference"]
    for idx, row in result[result["dosage_form_detail_v7"].isna()].iterrows():
        category = normalize_text(row.get("category"), COMMON_TOKEN_ALIASES)
        name = normalize_text(row.get("name"), COMMON_TOKEN_ALIASES)
        spec = normalize_text(row.get("spec"), COMMON_TOKEN_ALIASES)
        for rule in spec_rules:
            rid = safe_str(rule.get("rule_id"))
            if not _spec_completion_rule_matches(rid, category, name, spec): continue
            categories = rule.get("categories") or []
            if categories and category not in categories: continue
            assignment = _apply_structured_form_postprocess(
                category, name, _dosage_assignment_from_rule(rule, "spec_inference")
            )
            assign(idx, assignment)
            stage_counts["spec_inference"] += 1
            rule_counts[rid] = rule_counts.get(rid, 0) + 1
            break

    for idx, row in result.iterrows():
        display = safe_str(row.get("dosage_form_display_v7"))
        if display:
            result.at[idx, "display_group_key_v7_preview"] = _preview_group_key(
                safe_str(row.get("category")),
                safe_str(row.get("ingredient")),
                safe_str(row.get("spec")),
                display,
                list(row.get("administration_routes_v7") or []),
            )

    classified_mask = result["dosage_form_detail_v7"].notna(); null_mask = ~classified_mask
    legacy_other_mask = result["dosage_form"].fillna("").eq("その他")
    old_key = result["display_group_key"].fillna(""); new_key = result["display_group_key_v7_preview"].fillna("")
    both_key_mask = new_key.ne("") & old_key.ne("")
    category_report: dict[str, Any] = {}
    for category, g in result.groupby("category", dropna=False):
        c = safe_str(category) or "<blank>"; gm = g["dosage_form_detail_v7"].notna()
        category_report[c] = {"rows": int(len(g)), "classified": int(gm.sum()), "null": int((~gm).sum())}
    report = dict(dictionary_meta or {})
    report.update({
        "parallel_mode": True, "legacy_display_group_key_unchanged": True,
        "preview_key_format": "category|ingredient|spec|dosage_form_display[|route=... for external eye/ear/nose]",
        "total_rows": int(len(result)), "classified_rows": int(classified_mask.sum()), "null_rows": int(null_mask.sum()),
        "classification_rate": round(float(classified_mask.mean()), 6) if len(result) else 0.0,
        "stage_counts": stage_counts, "rule_counts": dict(sorted(rule_counts.items())), "by_category": category_report,
        "legacy_other_rows": int(legacy_other_mask.sum()),
        "legacy_other_resolved_by_v7": int((legacy_other_mask & classified_mask).sum()),
        "legacy_other_still_null_v7": int((legacy_other_mask & null_mask).sum()),
        "rows_with_both_old_and_preview_keys": int(both_key_mask.sum()),
        "rows_where_old_and_preview_key_differ": int((both_key_mask & old_key.ne(new_key)).sum()),
    })
    return result, report

def add_search_fields(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["dosage_form"] = df["name"].map(infer_dosage_form)

    df["display_group_key"] = (
        df["ingredient"].fillna("")
        + "|"
        + df["spec"].fillna("")
        + "|"
        + df["dosage_form"].fillna("")
    )

    df["search_text"] = (
        df["name"].fillna("")
        + " "
        + df["ingredient"].fillna("")
        + " "
        + df["manufacturer"].fillna("")
    ).str.strip()

    return df

def build_exact6_key(df: pd.DataFrame) -> pd.Series:
    return (
        df["category"].fillna("").astype(str)
        + "||"
        + df["name"].fillna("").astype(str)
        + "||"
        + df["ingredient"].fillna("").astype(str)
        + "||"
        + df["spec"].fillna("").astype(str)
        + "||"
        + df["manufacturer"].fillna("").astype(str)
        + "||"
        + df["price"].map(decimal_key)
    )

def build_key(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    def part(col: str) -> pd.Series:
        if col == "price":
            return df[col].map(decimal_key)
        return df[col].fillna("").astype(str)

    s = part(cols[0])
    for c in cols[1:]:
        s = s + "||" + part(c)
    return s

def prices_equal_or_missing(left: Any, right: Any) -> bool:
    if is_missing(left) or is_missing(right):
        return True
    try:
        return Decimal(str(left)) == Decimal(str(right))
    except Exception:
        return safe_str(left) == safe_str(right)

def join_kiso(base: pd.DataFrame, kiso: pd.DataFrame, manual_aliases: list[dict[str, Any]]) -> tuple[pd.DataFrame, dict[str, int]]:
    base = base.copy()

    report = {
        "exact6": 0,
        "unique_ing_spec_mfr": 0,
        "unique_ing_spec_price": 0,
        "manual_alias": 0,
        "no_match": 0,
        "unresolved_ambiguous": 0,
        "ambiguous_events": 0,
    }

    base["is_basic_medicine"] = None
    base["kiso_match_rule"] = None
    base["kiso_match_confidence"] = None
    base["kiso_match_status"] = "unresolved"

    kiso_exact_keys = set(build_exact6_key(kiso).tolist())
    base_exact_keys = build_exact6_key(base)
    exact_mask = base_exact_keys.isin(kiso_exact_keys)

    base.loc[exact_mask, "is_basic_medicine"] = True
    base.loc[exact_mask, "kiso_match_rule"] = "exact6"
    base.loc[exact_mask, "kiso_match_confidence"] = 1.00
    base.loc[exact_mask, "kiso_match_status"] = "matched"
    report["exact6"] = int(exact_mask.sum())

    unresolved_mask = base["is_basic_medicine"].isna()

    cols2 = ["category", "ingredient", "spec", "manufacturer"]
    k2 = build_key(kiso, cols2)
    counts2 = k2.value_counts().to_dict()

    for idx in base[unresolved_mask].index:
        row = base.loc[idx]
        key = "||".join([safe_str(row[c]) for c in cols2])
        cnt = counts2.get(key, 0)

        if cnt == 1:
            hit = kiso[k2 == key].iloc[0]
            if prices_equal_or_missing(row["price"], hit["price"]):
                base.at[idx, "is_basic_medicine"] = True
                base.at[idx, "kiso_match_rule"] = "unique_ing_spec_mfr"
                base.at[idx, "kiso_match_confidence"] = 0.95
                base.at[idx, "kiso_match_status"] = "matched"
                report["unique_ing_spec_mfr"] += 1
        elif cnt > 1:
            base.at[idx, "kiso_match_status"] = "ambiguous"
            report["ambiguous_events"] += 1

    unresolved_mask = base["is_basic_medicine"].isna()

    cols3 = ["category", "ingredient", "spec", "price"]
    k3 = build_key(kiso, cols3)
    counts3 = k3.value_counts().to_dict()

    for idx in base[unresolved_mask].index:
        row = base.loc[idx]
        key_parts = []
        for c in cols3:
            key_parts.append(decimal_key(row[c]) if c == "price" else safe_str(row[c]))
        key = "||".join(key_parts)
        cnt = counts3.get(key, 0)

        if cnt == 1:
            base.at[idx, "is_basic_medicine"] = True
            base.at[idx, "kiso_match_rule"] = "unique_ing_spec_price"
            base.at[idx, "kiso_match_confidence"] = 0.90
            base.at[idx, "kiso_match_status"] = "matched"
            report["unique_ing_spec_price"] += 1
        elif cnt > 1:
            base.at[idx, "kiso_match_status"] = "ambiguous"
            report["ambiguous_events"] += 1

    unresolved_mask = base["is_basic_medicine"].isna()

    for idx in base[unresolved_mask].index:
        row = base.loc[idx]
        for alias in manual_aliases:
            if (
                row["name"] == normalize_name(alias.get("kiso_name"))
                and row["manufacturer"] == normalize_manufacturer(alias.get("kiso_manufacturer"))
                and row["ingredient"] == normalize_ingredient(alias.get("ingredient"))
                and row["spec"] == normalize_spec(alias.get("spec"))
            ):
                base.at[idx, "is_basic_medicine"] = True
                base.at[idx, "kiso_match_rule"] = "manual_alias"
                base.at[idx, "kiso_match_confidence"] = 0.85
                base.at[idx, "kiso_match_status"] = "matched"
                report["manual_alias"] += 1
                break

    unresolved_mask = base["is_basic_medicine"].isna()
    ambiguous_mask = unresolved_mask & base["kiso_match_status"].eq("ambiguous")
    no_match_mask = unresolved_mask & ~base["kiso_match_status"].eq("ambiguous")

    base.loc[no_match_mask, "is_basic_medicine"] = False
    base.loc[no_match_mask, "kiso_match_rule"] = "no_match"
    base.loc[no_match_mask, "kiso_match_confidence"] = None
    base.loc[no_match_mask, "kiso_match_status"] = "no_match"

    report["no_match"] = int(no_match_mask.sum())
    report["unresolved_ambiguous"] = int(ambiguous_mask.sum())

    return base, report

def sort_dataframe_for_output(df: pd.DataFrame) -> pd.DataFrame:
    sort_df = df.copy()

    sort_df["price_sort"] = sort_df["price"].map(price_to_sort_float)
    sort_df["originator_sort"] = sort_df["is_originator_designated"].map(lambda x: 0 if bool(x) else 1)
    sort_df["generic_equiv_sort"] = sort_df["has_generic_equivalent"].map(lambda x: 0 if bool(x) else 1)

    sort_df = sort_df.sort_values(
        by=[
            "display_group_key",
            "price_sort",
            "originator_sort",
            "generic_equiv_sort",
            "name",
            "manufacturer",
        ],
        ascending=[True, False, True, True, True, True],
        kind="stable",
    ).drop(columns=["price_sort", "originator_sort", "generic_equiv_sort"])

    return sort_df.reset_index(drop=True)

def build_flag_distribution(df: pd.DataFrame) -> dict[str, Any]:
    basic_true = int(df["is_basic_medicine"].map(value_is_true).sum())
    basic_false = int(df["is_basic_medicine"].map(value_is_false).sum())
    basic_null = int(df["is_basic_medicine"].map(lambda x: x is None or is_missing(x)).sum())

    return {
        "is_generic_designated_true": int(df["is_generic_designated"].sum()),
        "is_originator_designated_true": int(df["is_originator_designated"].sum()),
        "has_generic_equivalent_true": int(df["has_generic_equivalent"].sum()),
        "generic_info_available_true": int(df["generic_info_available"].sum()),
        "is_transitional_true": int(df["is_transitional"].sum()),
        "excluded_from_addon_true": int(df["excluded_from_addon"].sum()),
        "is_basic_medicine_true": basic_true,
        "is_basic_medicine_false": basic_false,
        "is_basic_medicine_null": basic_null,
    }

def build_sample_hits(df: pd.DataFrame, keywords: list[str], limit_per_keyword: int = 10) -> dict[str, list[dict[str, Any]]]:
    result: dict[str, list[dict[str, Any]]] = {}

    for kw in keywords:
        q = normalize_text(kw)
        hit = df[df["search_text"].str.contains(re.escape(q), na=False, regex=True)].head(limit_per_keyword)

        rows = []
        for _, r in hit.iterrows():
            rows.append({
                "code": safe_str(r["code"]),
                "name": safe_str(r["name"]),
                "ingredient": safe_str(r["ingredient"]),
                "manufacturer": safe_str(r["manufacturer"]),
                "price": decimal_to_json_price(r["price"]),
                "is_generic_designated": bool(r["is_generic_designated"]),
                "is_originator_designated": bool(r["is_originator_designated"]),
                "has_generic_equivalent": bool(r["has_generic_equivalent"]),
                "generic_price_marker": safe_str(r.get("generic_price_marker")) or None,
                "originator_price_marker": safe_str(r.get("originator_price_marker")) or None,
                "generic_info_available": bool(r["generic_info_available"]),
                "is_basic_medicine": r["is_basic_medicine"],
                "kiso_match_status": safe_str(r.get("kiso_match_status")) or None,
                "is_transitional": bool(r["is_transitional"]),
                "aux05_f": safe_str(r.get("aux05_f")) or None,
                "aux05_g": safe_str(r.get("aux05_g")) or None,
                "raw_o": safe_str(r.get("raw_o")) or None,
            })

        result[kw] = rows

    return result

def merge_source_tables(loaded: dict[str, Any]) -> tuple[pd.DataFrame, dict[str, Any]]:
    base = loaded["base"]
    aux05 = loaded["aux05"]
    kiso = loaded["kiso"]
    addon_exclusion = loaded.get("addon_exclusion", pd.DataFrame())
    manual_aliases = loaded["manual_aliases"]

    merged, aux05_report = join_aux05(base, aux05)
    merged = derive_flags(merged)
    merged = add_search_fields(merged)
    merged, kiso_report = join_kiso(merged, kiso, manual_aliases)
    merged = sort_dataframe_for_output(merged)

    source_manifest = loaded.get("source_manifest", [])
    dataset_effective_date = derive_dataset_effective_date(source_manifest)

    join_report = {
        "schema_version": SCHEMA_VERSION,
        "converter_version": CONVERTER_VERSION,
        "build_id": BUILD_ID,
        "generator": GENERATOR_NAME,
        "source_release_effective_date": dataset_effective_date,
        "addon_exclusion_policy": build_addon_exclusion_policy(source_manifest),
        "input_file_config": loaded.get("input_file_config", {}),
        "source_files_processed": loaded.get("source_files", []),
        "source_manifest": source_manifest,
        "column_resolution_report": loaded.get("source_inspections", {}),
        "unprocessed_optional_files": loaded.get("unprocessed_optional_files", {}),
        "base_rows": int(len(base)),
        "aux05_rows": int(len(aux05)),
        "kiso_rows": int(len(kiso)),
        "addon_exclusion_rows": int(len(addon_exclusion)),
        "generic_master_rows": int(len(loaded.get("generic_master", pd.DataFrame()))),
        "bio_generic_master_rows": int(len(loaded.get("bio_generic_master", pd.DataFrame()))),
        "generic_master_deleted_rows": int(len(loaded.get("generic_master_deleted", pd.DataFrame()))),
        "generic_exception_mapping_rows": int(len(loaded.get("generic_exception_mappings", pd.DataFrame()))),
        "joined_rows": int(len(merged)),
        "aux05_report": aux05_report,
        "aux05_duplicate_report": loaded.get("aux05_duplicate_report", {}),
        "kiso_report": kiso_report,
        "flag_distribution": build_flag_distribution(merged),
        "sample_hits": build_sample_hits(
            merged,
            keywords=["ニフェジピン", "アダラート", "サワイ", "トーワ"],
            limit_per_keyword=10,
        ),
    }

    return merged, join_report

# =========================================================
# Builder helper
# =========================================================

def extract_brand_label(name: str) -> Optional[str]:
    m = re.search(r"「(.+?)」", name)
    if m:
        return m.group(1)
    return None

def derive_generic_code_from_mhlw_code(mhlw_code: str) -> Optional[str]:
    if len(mhlw_code) != 12:
        return None
    return mhlw_code[:9] + "ZZZ"

def make_jst_now_iso() -> str:
    if ZoneInfo is not None:
        return datetime.now(ZoneInfo("Asia/Tokyo")).isoformat(timespec="seconds")
    return datetime.now().isoformat(timespec="seconds")

def build_meta_info(source_files: list[str]) -> MetaInfo:
    return MetaInfo(
        schema_version=SCHEMA_VERSION,
        generated_at=make_jst_now_iso(),
        generator=GENERATOR_NAME,
        converter_version=CONVERTER_VERSION,
        build_id=BUILD_ID,
        source_files=source_files,
    )

def build_flag_item(
    owner_type: str,
    owner_id: str,
    flag_type: str,
    value: Any,
    value_type: str,
    columns: list[str],
    values: list[str],
    derived_by: str,
    confidence: Optional[float] = 1.0,
    ui_badge: Optional[str] = None,
) -> FlagItem:
    return FlagItem(
        flag_id=make_flag_id(owner_type, owner_id, flag_type),
        owner_type=owner_type,
        owner_id=owner_id,
        flag_type=flag_type,
        value_type=value_type,
        value=value,
        raw_source=RawSource(columns=columns, values=values),
        derived_by=derived_by,
        confidence=confidence,
        ui_badge=ui_badge,
    )

def pick_representative_value(series: pd.Series) -> str:
    values = [safe_str(v) for v in series.tolist() if safe_str(v) != ""]
    if not values:
        return ""
    vc = pd.Series(values).value_counts()
    return str(vc.index[0])

def pick_representative_decimal(series: pd.Series) -> Optional[Decimal]:
    values = [v for v in series.tolist() if not is_missing(v)]
    if not values:
        return None
    vc = pd.Series([str(v) for v in values]).value_counts()
    top = str(vc.index[0])
    try:
        return Decimal(top)
    except Exception:
        return values[0]

def pick_optional_float(series: pd.Series) -> Optional[float]:
    for value in series.tolist():
        f = to_optional_float(value)
        if f is not None:
            return f
    return None

def collect_price_item_conflicts(code: str, group_df: pd.DataFrame) -> dict[str, list[str]]:
    _ = code
    result: dict[str, list[str]] = {}

    for col in ["category", "ingredient", "spec"]:
        vals = sorted({safe_str(v) for v in group_df[col].tolist() if safe_str(v) != ""})
        if len(vals) > 1:
            result[col] = vals

    price_vals = sorted({decimal_key(v) for v in group_df["price"].tolist() if decimal_key(v) != ""})
    if len(price_vals) > 1:
        result["price"] = price_vals

    return result

def merge_text_candidates(values: list[str]) -> Optional[str]:
    cleaned = [normalize_text(v) for v in values if normalize_text(v) != ""]
    if not cleaned:
        return None

    unique_values = list(dict.fromkeys(cleaned))
    return " / ".join(unique_values)

def group_any_true(group_df: pd.DataFrame, col: str) -> bool:
    return bool(group_df[col].map(value_is_true).any())

def first_row_where_true(group_df: pd.DataFrame, col: str) -> pd.Series:
    mask = group_df[col].map(value_is_true)
    if bool(mask.any()):
        return group_df[mask].iloc[0]
    return group_df.iloc[0]

def build_price_item_from_group(code: str, group_df: pd.DataFrame) -> PriceItem:
    row0 = group_df.iloc[0]

    category = pick_representative_value(group_df["category"])
    ingredient = pick_representative_value(group_df["ingredient"])
    spec = pick_representative_value(group_df["spec"])
    price_decimal = pick_representative_decimal(group_df["price"])
    price = decimal_to_json_price(price_decimal)

    conflicts = collect_price_item_conflicts(code, group_df)

    therapeutic_class_code = code[:3] if len(code) >= 3 else None
    route_code = code[3] if len(code) >= 4 else None
    dosage_form_code = code[7] if len(code) >= 8 else None

    dosage_form_name = DOSAGE_FORM_NAME_MAP.get(
        dosage_form_code or "",
        safe_str(row0.get("dosage_form")) or None,
    )
    therapeutic_class_name = THERAPEUTIC_CLASS_NAME_MAP.get(therapeutic_class_code or "")
    route_name = ROUTE_NAME_MAP.get(route_code or "")

    dosage_form_fallback = dosage_form_name or safe_str(row0.get("dosage_form"))
    display_group_key = f"{ingredient}|{spec}|{dosage_form_fallback}".strip("|")
    group_label = " ".join(
        x for x in [ingredient, spec, dosage_form_fallback] if x
    ).strip()
    search_text = " ".join(
        filter(None, [ingredient, spec, therapeutic_class_name or "", dosage_form_fallback or ""])
    ).strip()

    transitional_deadline_text_raw = pick_representative_value(group_df["aux05_f"])
    transitional_deadline_text = transitional_deadline_text_raw if transitional_deadline_text_raw != "" else None

    remarks_text = merge_text_candidates([
        pick_representative_value(group_df["aux05_g"]),
        pick_representative_value(group_df["raw_o"]),
    ])

    base_files = sorted(set(group_df["source_file"].dropna().astype(str).tolist()))

    source_summary = SourceSummary(
        base_files=base_files,
        aux05_present=series_has_nonempty(group_df["aux05_d"]) or series_has_nonempty(group_df["aux05_e"]),
        conflicts=conflicts,
        kiso_match_rule=pick_representative_value(group_df["kiso_match_rule"]) or None,
        kiso_match_confidence=pick_optional_float(group_df["kiso_match_confidence"]),
    )

    price_family_id = derive_price_family_id(code)
    if not price_family_id:
        raise ValueError(f"invalid MHLW code for price family: {code}")

    return PriceItem(
        price_item_id=make_price_item_id(code),
        mhlw_code=code,
        price_family_id=price_family_id,
        category=category,
        category_normalized=category,
        ingredient=ingredient,
        ingredient_normalized=ingredient,
        spec=spec,
        spec_normalized=spec,
        price=price,
        therapeutic_class_code=therapeutic_class_code,
        therapeutic_class_name=therapeutic_class_name or None,
        route_code=route_code,
        route_name=route_name or None,
        dosage_form_code=dosage_form_code,
        dosage_form_name=dosage_form_name,
        dosage_form_base=safe_str(row0.get("dosage_form_base_v7")) or None,
        dosage_form_detail=safe_str(row0.get("dosage_form_detail_v7")) or None,
        dosage_form_display=safe_str(row0.get("dosage_form_display_v7")) or None,
        dosage_form_modifiers=list(row0.get("dosage_form_modifiers_v7") or []),
        dosage_form_derived_by=safe_str(row0.get("dosage_form_derived_by_v7")) or None,
        dosage_form_confidence=to_optional_float(row0.get("dosage_form_confidence_v7")),
        administration_routes=list(row0.get("administration_routes_v7") or []),
        administration_route_derived_by=safe_str(row0.get("administration_route_derived_by_v7")) or None,
        administration_route_confidence=to_optional_float(row0.get("administration_route_confidence_v7")),
        display_group_key_v7_preview=safe_str(row0.get("display_group_key_v7_preview")) or None,
        display_group_key=display_group_key,
        group_label=group_label,
        search_text=search_text,
        transitional_deadline_text=transitional_deadline_text,
        remarks_text=remarks_text,
        source_summary=source_summary,
    )

def build_brand_item(row: pd.Series, price_item_id: str, serial: int) -> BrandItem:
    mhlw_code = safe_str(row["code"])
    name = safe_str(row["name"])
    manufacturer = safe_str(row["manufacturer"])

    price_value = price_to_sort_float(row["price"])
    is_originator_designated = bool(row.get("is_originator_designated"))
    has_generic_equivalent = bool(row.get("has_generic_equivalent"))

    normalized_name = normalize_name(name)
    normalized_manufacturer = normalize_manufacturer(manufacturer)

    return BrandItem(
        brand_item_id=make_brand_item_id(mhlw_code, serial),
        price_item_id=price_item_id,
        mhlw_code=mhlw_code,
        yj_code=None,
        hot_code=None,
        name=name,
        name_normalized=normalized_name,
        manufacturer=manufacturer,
        manufacturer_normalized=normalized_manufacturer,
        brand_label=extract_brand_label(name),
        display_name=name,
        search_text=" ".join(filter(None, [name, manufacturer, safe_str(row.get("ingredient"))])).strip(),
        sort_keys=BrandSortKeys(
            price_desc=price_value,
            originator_first=0 if is_originator_designated else 1,
            generic_equivalent_first=0 if has_generic_equivalent else 1,
            name=name,
            manufacturer=manufacturer,
        ),
        source_row=SourceRowInfo(
            source_file=safe_str(row.get("source_file")),
            source_code=mhlw_code,
        ),
    )

def build_generic_name_map(price_item: PriceItem) -> Optional[GenericNameMap]:
    generic_code = derive_generic_code_from_mhlw_code(price_item.mhlw_code)
    if not generic_code:
        return None

    generic_display_name = f"【般】{price_item.ingredient}{price_item.spec}"

    return GenericNameMap(
        generic_name_map_id=make_generic_name_map_id(generic_code, price_item.mhlw_code),
        generic_code=generic_code,
        price_item_id=price_item.price_item_id,
        mhlw_code=price_item.mhlw_code,
        generic_display_name=generic_display_name,
        ingredient=price_item.ingredient,
        spec=price_item.spec,
        mapping_type="derived_from_first9_plus_ZZZ",
        mapping_status="active",
        mapping_confidence=1.0,
        source=MappingSource(
            source_name="derived",
            source_file=None,
            source_row_hint=None,
        ),
    )

def dedupe_flags(flags: list[FlagItem]) -> tuple[list[FlagItem], dict[str, Any]]:
    seen: dict[str, FlagItem] = {}
    duplicate_count = 0
    duplicate_ids: list[str] = []
    conflicting_duplicates: list[dict[str, Any]] = []

    for flag in flags:
        existing = seen.get(flag.flag_id)
        if existing is None:
            seen[flag.flag_id] = flag
            continue

        duplicate_count += 1
        duplicate_ids.append(flag.flag_id)

        if (
            existing.value != flag.value
            or existing.value_type != flag.value_type
            or existing.owner_type != flag.owner_type
            or existing.owner_id != flag.owner_id
            or existing.flag_type != flag.flag_type
        ):
            conflicting_duplicates.append({
                "flag_id": flag.flag_id,
                "kept": {
                    "owner_type": existing.owner_type,
                    "owner_id": existing.owner_id,
                    "flag_type": existing.flag_type,
                    "value_type": existing.value_type,
                    "value": existing.value,
                },
                "dropped": {
                    "owner_type": flag.owner_type,
                    "owner_id": flag.owner_id,
                    "flag_type": flag.flag_type,
                    "value_type": flag.value_type,
                    "value": flag.value,
                },
            })

    deduped = list(seen.values())
    report = {
        "input_count": len(flags),
        "output_count": len(deduped),
        "duplicate_count": duplicate_count,
        "duplicate_id_samples": duplicate_ids[:20],
        "conflicting_duplicate_samples": conflicting_duplicates[:20],
    }
    return deduped, report

def _row_key(row: pd.Series, cols: list[str]) -> str:
    return "||".join(safe_str(row.get(c)) for c in cols)


def _build_code_lookup(df: pd.DataFrame, cols: list[str]) -> dict[str, list[str]]:
    result: dict[str, list[str]] = {}
    for _, row in df.iterrows():
        result.setdefault(_row_key(row, cols), []).append(safe_str(row.get("code")))
    for key in result:
        result[key] = sorted(dict.fromkeys(result[key]))
    return result


def build_addon_exclusion_items(addon_df: pd.DataFrame) -> list[AddonExclusionItem]:
    items: list[AddonExclusionItem] = []
    if addon_df.empty:
        return items

    for _, row in addon_df.iterrows():
        category = safe_str(row.get("category"))
        name = safe_str(row.get("name"))
        ingredient = safe_str(row.get("ingredient"))
        spec = safe_str(row.get("spec"))
        manufacturer = safe_str(row.get("manufacturer"))
        item_id = make_addon_exclusion_item_id(category, name, ingredient, spec, manufacturer)
        items.append(
            AddonExclusionItem(
                addon_exclusion_item_id=item_id,
                category=category,
                category_normalized=category,
                name=name,
                name_normalized=name,
                ingredient=ingredient,
                ingredient_normalized=ingredient,
                spec=spec,
                spec_normalized=spec,
                manufacturer=manufacturer,
                manufacturer_normalized=manufacturer,
                search_text=" ".join(filter(None, [name, ingredient, manufacturer, spec])).strip(),
                raw_source=RawSource(
                    columns=["category", "name", "ingredient", "spec", "manufacturer"],
                    values=[
                        safe_str(row.get("raw_category")),
                        safe_str(row.get("raw_name")),
                        safe_str(row.get("raw_ingredient")),
                        safe_str(row.get("raw_spec")),
                        safe_str(row.get("raw_manufacturer")),
                    ],
                ),
                source_row=AddonExclusionSourceRow(
                    source_file=safe_str(row.get("source_file")),
                    excel_row_number=int(row.get("source_excel_row_number")),
                ),
            )
        )
    return items



def _extract_unified_name_variant(name: str) -> tuple[str, ...]:
    """統一名候補が複数ある場合に使う、限定的な構造化バリアントを抽出する。

    自由な類似度や部分一致ではなく、_06 と薬価表の双方に明示される
    番号・剤形だけを比較する。油性クリームは今回の一次資料上、
    統一名の「軟膏」へ対応するため ointment として扱う。
    """
    s = normalize_name(name)
    tokens: list[str] = []

    number_match = re.search(r"([0-9]+)番", s)
    if number_match:
        tokens.append(f"number:{number_match.group(1)}")

    # 長い・具体的な表現を先に判定する。
    if "油性クリーム" in s or "軟膏" in s:
        tokens.append("form:ointment")
    elif "ローション" in s:
        tokens.append("form:lotion")
    elif "クリーム" in s:
        tokens.append("form:cream")
    elif "外用液" in s or re.search(r"液(?:$|[0-9%「])", s):
        tokens.append("form:liquid")

    return tuple(tokens)


def _build_unified_name_candidate_metadata(excluded_df: pd.DataFrame) -> tuple[set[str], dict[str, str]]:
    """_05除外対象のうち、統一名収載相当の候補コードと代表品名を返す。

    現行MHLW表では、後発品指定かつメーカー名空欄の price item を
    統一名収載相当の候補として扱う。これは addon exclusion mapping の
    候補選別にのみ使用し、BrandItem を推定生成するためには使わない。
    """
    unified_codes: set[str] = set()
    name_by_code: dict[str, str] = {}

    for code, group in excluded_df.groupby("code", sort=False):
        code_s = safe_str(code)
        generic_designated = bool(group["is_generic_designated"].map(value_is_true).any())
        manufacturers = [normalize_manufacturer(v) for v in group["manufacturer"].tolist()]
        manufacturer_blank = any(v == "" for v in manufacturers)

        if generic_designated and manufacturer_blank:
            unified_codes.add(code_s)
            name_by_code[code_s] = pick_representative_value(group["name"])

    return unified_codes, name_by_code

def build_addon_exclusion_maps(
    addon_df: pd.DataFrame,
    addon_items: list[AddonExclusionItem],
    merged_df: pd.DataFrame,
) -> tuple[list[AddonExclusionMap], dict[str, Any]]:
    excluded_df = merged_df[merged_df["excluded_from_addon"].map(value_is_true)].copy()
    empty_report = {
        "source_rows": int(len(addon_df)),
        "excluded_price_item_count": int(len(excluded_df)),
        "matched_exact5": 0,
        "matched_exact4_ignore_manufacturer": 0,
        "matched_excluded_ing_spec_unique": 0,
        "matched_unified_name_unique": 0,
        "matched_unified_name_variant_unique": 0,
        "ambiguous": 0,
        "unresolved": 0,
    }
    if addon_df.empty:
        return [], empty_report

    exact5_cols = ["category", "name", "ingredient", "spec", "manufacturer"]
    exact4_cols = ["category", "name", "ingredient", "spec"]
    ing_spec_cols = ["category", "ingredient", "spec"]
    exact5_lookup = _build_code_lookup(excluded_df, exact5_cols)
    exact4_lookup = _build_code_lookup(excluded_df, exact4_cols)
    ing_spec_lookup = _build_code_lookup(excluded_df, ing_spec_cols)
    manufacturer_by_code = {
        safe_str(row.get("code")): safe_str(row.get("manufacturer"))
        for _, row in excluded_df.iterrows()
    }
    unified_name_codes, unified_name_by_code = _build_unified_name_candidate_metadata(excluded_df)

    item_lookup = {
        (i.category, i.name, i.ingredient, i.spec, i.manufacturer): i
        for i in addon_items
    }
    maps: list[AddonExclusionMap] = []
    report = dict(empty_report)

    for _, row in addon_df.iterrows():
        key_tuple = (
            safe_str(row.get("category")),
            safe_str(row.get("name")),
            safe_str(row.get("ingredient")),
            safe_str(row.get("spec")),
            safe_str(row.get("manufacturer")),
        )
        item = item_lookup[key_tuple]
        exact5 = exact5_lookup.get(_row_key(row, exact5_cols), [])
        exact4 = exact4_lookup.get(_row_key(row, exact4_cols), [])
        ing_spec = ing_spec_lookup.get(_row_key(row, ing_spec_cols), [])
        notes: list[str] = []

        if len(exact5) == 1:
            status, rule, confidence = "matched", "exact5_excluded_price_item", 1.0
            selected, candidates = exact5[0], exact5
            report["matched_exact5"] += 1
        elif len(exact4) == 1:
            status, rule, confidence = "matched", "exact4_ignore_manufacturer", 0.95
            selected, candidates = exact4[0], exact4
            notes.append(
                "manufacturer differs or is represented differently between _06 and price master: "
                f"_06={safe_str(row.get('manufacturer'))!r}, "
                f"price_master={manufacturer_by_code.get(selected, '')!r}"
            )
            report["matched_exact4_ignore_manufacturer"] += 1
        elif len(ing_spec) == 1:
            status, rule, confidence = "matched", "excluded_ing_spec_unique", 0.90
            selected, candidates = ing_spec[0], ing_spec
            notes.append(
                "category+ingredient+spec was unique among _05 addon-excluded price items"
            )
            report["matched_excluded_ing_spec_unique"] += 1
        elif len(ing_spec) > 1:
            unified_candidates = [code for code in ing_spec if code in unified_name_codes]

            if len(unified_candidates) == 1:
                status, rule, confidence = "matched", "unified_name_unique", 0.85
                selected, candidates = unified_candidates[0], ing_spec
                notes.append(
                    "mapped to the only _05 addon-excluded price item that is "
                    "generic-designated with blank manufacturer (unified-name listing candidate); "
                    "this is a price_item-level mapping, not a BrandItem reconstruction"
                )
                report["matched_unified_name_unique"] += 1
            elif len(unified_candidates) > 1:
                source_variant = _extract_unified_name_variant(safe_str(row.get("name")))
                variant_matches = [
                    code
                    for code in unified_candidates
                    if source_variant
                    and _extract_unified_name_variant(unified_name_by_code.get(code, "")) == source_variant
                ]

                if len(variant_matches) == 1:
                    status, rule, confidence = "matched", "unified_name_variant_unique", 0.80
                    selected, candidates = variant_matches[0], ing_spec
                    notes.append(
                        "multiple unified-name listing candidates existed; selected uniquely by "
                        f"structured variant tokens {list(source_variant)}; "
                        "this is a price_item-level mapping, not a BrandItem reconstruction"
                    )
                    report["matched_unified_name_variant_unique"] += 1
                else:
                    status, rule, confidence = "ambiguous", "excluded_ing_spec_candidates", None
                    selected, candidates = None, ing_spec
                    notes.append(
                        f"multiple _05 addon-excluded price item candidates: {len(candidates)}; "
                        f"unified-name candidates={len(unified_candidates)}; "
                        f"source_variant={list(source_variant)}; "
                        f"variant_matches={len(variant_matches)}"
                    )
                    report["ambiguous"] += 1
            else:
                status, rule, confidence = "ambiguous", "excluded_ing_spec_candidates", None
                selected, candidates = None, ing_spec
                notes.append(
                    f"multiple _05 addon-excluded price item candidates: {len(candidates)}; "
                    "no unified-name listing candidate found"
                )
                report["ambiguous"] += 1
        else:
            status, rule, confidence = "unresolved", "no_excluded_price_item_candidate", None
            selected, candidates = None, []
            notes.append("no candidate found among _05 addon-excluded price items")
            report["unresolved"] += 1

        mapping = AddonExclusionMap(
            addon_exclusion_map_id=make_addon_exclusion_map_id(item.addon_exclusion_item_id),
            addon_exclusion_item_id=item.addon_exclusion_item_id,
            mapping_status=status,
            mapping_rule=rule,
            mapping_confidence=confidence,
            price_item_id=selected,
            candidate_price_item_ids=candidates,
            notes=notes,
        )
        maps.append(mapping)
        item.mapping_ids.append(mapping.addon_exclusion_map_id)

    matched_unique_codes = {m.price_item_id for m in maps if m.price_item_id}
    all_candidate_codes = {code for m in maps for code in m.candidate_price_item_ids}
    excluded_codes = set(excluded_df["code"].map(safe_str).tolist())
    report["matched_source_rows"] = sum(1 for m in maps if m.mapping_status == "matched")
    report["matched_unique_price_item_count"] = len(matched_unique_codes)
    report["candidate_coverage_unique_price_item_count"] = len(all_candidate_codes)
    report["excluded_price_items_not_covered_by_any_06_candidate"] = len(excluded_codes - all_candidate_codes)
    unified_rule_names = {"unified_name_unique", "unified_name_variant_unique"}
    unified_maps = [m for m in maps if m.mapping_rule in unified_rule_names and m.price_item_id]
    report["unified_name_matched_source_rows"] = len(unified_maps)
    report["unified_name_matched_unique_price_item_count"] = len(
        {m.price_item_id for m in unified_maps if m.price_item_id}
    )
    return maps, report


# =========================================================
# Bundle builder
# =========================================================

def build_price_items(merged_df: pd.DataFrame) -> list[PriceItem]:
    price_items: list[PriceItem] = []

    grouped = merged_df.groupby("code", sort=False)
    for code, group in grouped:
        price_items.append(build_price_item_from_group(str(code), group))

    return price_items

def build_brand_items(merged_df: pd.DataFrame) -> list[BrandItem]:
    brand_items: list[BrandItem] = []

    grouped = merged_df.groupby("code", sort=False)
    for code, group in grouped:
        price_item_id = make_price_item_id(str(code))
        seen_brand_keys: set[tuple[str, str, str]] = set()
        serial = 1

        for _, row in group.iterrows():
            normalized_name = normalize_name(row["name"])
            normalized_manufacturer = normalize_manufacturer(row["manufacturer"])

            brand_key = (
                safe_str(row["code"]),
                normalized_name,
                normalized_manufacturer,
            )
            if brand_key in seen_brand_keys:
                continue
            seen_brand_keys.add(brand_key)

            brand_item = build_brand_item(row, price_item_id, serial)
            brand_item.name_normalized = normalized_name
            brand_item.manufacturer_normalized = normalized_manufacturer

            brand_items.append(brand_item)
            serial += 1

    return brand_items

def build_flags(merged_df: pd.DataFrame, brand_items: list[BrandItem]) -> list[FlagItem]:
    flags: list[FlagItem] = []

    brand_lookup: dict[tuple[str, str, str], BrandItem] = {
        (b.mhlw_code, b.name_normalized, b.manufacturer_normalized): b
        for b in brand_items
    }

    for _, row in merged_df.iterrows():
        key = (
            safe_str(row["code"]),
            normalize_name(row["name"]),
            normalize_manufacturer(row["manufacturer"]),
        )
        brand_item = brand_lookup.get(key)
        if not brand_item:
            continue

        if bool(row.get("is_generic_designated")):
            flags.append(
                build_flag_item(
                    owner_type="brand_item",
                    owner_id=brand_item.brand_item_id,
                    flag_type="is_generic_designated",
                    value=True,
                    value_type="boolean",
                    columns=["raw_j"],
                    values=[safe_str(row.get("raw_j"))],
                    derived_by="rule:raw_j == 後発品",
                    ui_badge="後発指定",
                )
            )

        if bool(row.get("is_originator_designated")):
            flags.append(
                build_flag_item(
                    owner_type="brand_item",
                    owner_id=brand_item.brand_item_id,
                    flag_type="is_originator_designated",
                    value=True,
                    value_type="boolean",
                    columns=["raw_k"],
                    values=[safe_str(row.get("raw_k"))],
                    derived_by="rule:raw_k in [先発品, 準先発品]",
                    ui_badge="先発指定",
                )
            )

        if bool(row.get("has_generic_equivalent")):
            flags.append(
                build_flag_item(
                    owner_type="brand_item",
                    owner_id=brand_item.brand_item_id,
                    flag_type="has_generic_equivalent",
                    value=True,
                    value_type="boolean",
                    columns=["raw_l"],
                    values=[safe_str(row.get("raw_l"))],
                    derived_by="rule:raw_l in [○, 有]",
                    ui_badge="同規格後発あり",
                )
            )

        generic_price_marker = safe_str(row.get("generic_price_marker"))
        if generic_price_marker:
            flags.append(
                build_flag_item(
                    owner_type="brand_item",
                    owner_id=brand_item.brand_item_id,
                    flag_type="generic_price_marker",
                    value=generic_price_marker,
                    value_type="string",
                    columns=["raw_j"],
                    values=[safe_str(row.get("raw_j"))],
                    derived_by="rule:raw_j == ★",
                    ui_badge=generic_price_marker,
                )
            )

        originator_price_marker = safe_str(row.get("originator_price_marker"))
        if originator_price_marker:
            flags.append(
                build_flag_item(
                    owner_type="brand_item",
                    owner_id=brand_item.brand_item_id,
                    flag_type="originator_price_marker",
                    value=originator_price_marker,
                    value_type="string",
                    columns=["raw_j"],
                    values=[safe_str(row.get("raw_j"))],
                    derived_by="rule:raw_j == ☆",
                    ui_badge=originator_price_marker,
                )
            )

        flags.append(
            build_flag_item(
                owner_type="brand_item",
                owner_id=brand_item.brand_item_id,
                flag_type="generic_info_available",
                value=bool(row.get("generic_info_available")),
                value_type="boolean",
                columns=["raw_j", "raw_k", "raw_l"],
                values=[
                    safe_str(row.get("raw_j")),
                    safe_str(row.get("raw_k")),
                    safe_str(row.get("raw_l")),
                ],
                derived_by="rule:raw_j != '' or raw_k != '' or raw_l != ''",
                ui_badge=None,
            )
        )

    grouped = merged_df.groupby("code", sort=False)
    for code, group in grouped:
        price_item_id = make_price_item_id(str(code))

        if group_any_true(group, "mark_jp"):
            row = first_row_where_true(group, "mark_jp")
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="mark_jp",
                    value=True,
                    value_type="boolean",
                    columns=["mark_e", "mark_f", "mark_g"],
                    values=[
                        safe_str(row.get("mark_e")),
                        safe_str(row.get("mark_f")),
                        safe_str(row.get("mark_g")),
                    ],
                    derived_by="rule:any(mark_e,mark_f,mark_g)==局",
                    ui_badge="局",
                )
            )

        if group_any_true(group, "mark_narcotic"):
            row = first_row_where_true(group, "mark_narcotic")
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="mark_narcotic",
                    value=True,
                    value_type="boolean",
                    columns=["mark_e", "mark_f", "mark_g"],
                    values=[
                        safe_str(row.get("mark_e")),
                        safe_str(row.get("mark_f")),
                        safe_str(row.get("mark_g")),
                    ],
                    derived_by="rule:any(mark_e,mark_f,mark_g)==麻",
                    ui_badge="麻",
                )
            )

        mark_other_values: list[str] = []
        for v in group["mark_other"].tolist():
            if isinstance(v, list):
                mark_other_values.extend(v)
        mark_other = list(dict.fromkeys([v for v in mark_other_values if v]))
        if mark_other:
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="mark_other",
                    value=mark_other,
                    value_type="string_list",
                    columns=["mark_e", "mark_f", "mark_g"],
                    values=[
                        pick_representative_value(group["mark_e"]),
                        pick_representative_value(group["mark_f"]),
                        pick_representative_value(group["mark_g"]),
                    ],
                    derived_by="rule:collect_mark_other",
                    ui_badge=None,
                )
            )

        if group_any_true(group, "is_transitional"):
            row = first_row_where_true(group, "is_transitional")
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="is_transitional",
                    value=True,
                    value_type="boolean",
                    columns=["raw_n", "aux05_f", "aux05_g", "raw_o"],
                    values=[
                        safe_str(row.get("raw_n")),
                        safe_str(row.get("aux05_f")),
                        safe_str(row.get("aux05_g")),
                        safe_str(row.get("raw_o")),
                    ],
                    derived_by="rule:any(raw_n != '' or aux05_f != '') in code group",
                    ui_badge="経過措置",
                )
            )

        if group_any_true(group, "excluded_from_addon"):
            row = first_row_where_true(group, "excluded_from_addon")
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="excluded_from_addon",
                    value=True,
                    value_type="boolean",
                    columns=["aux05_h"],
                    values=[safe_str(row.get("aux05_h"))],
                    derived_by="rule:any(aux05_h != '') in code group",
                    ui_badge="除外",
                )
            )

        basic_mask = group["is_basic_medicine"].map(value_is_true)
        if bool(basic_mask.any()):
            row = group[basic_mask].iloc[0]
            conf = to_optional_float(row.get("kiso_match_confidence"))
            flags.append(
                build_flag_item(
                    owner_type="price_item",
                    owner_id=price_item_id,
                    flag_type="is_basic_medicine",
                    value=True,
                    value_type="boolean",
                    columns=["category", "ingredient", "spec", "manufacturer", "price"],
                    values=[
                        safe_str(row.get("category")),
                        safe_str(row.get("ingredient")),
                        safe_str(row.get("spec")),
                        safe_str(row.get("manufacturer")),
                        decimal_key(row.get("price")),
                    ],
                    derived_by=f"rule:{safe_str(row.get('kiso_match_rule')) or 'unknown'}",
                    confidence=conf,
                    ui_badge="基礎的",
                )
            )

    return flags

def build_receipt_code_maps(merged_df: pd.DataFrame) -> list[ReceiptCodeMap]:
    _ = merged_df
    # TODO:
    #   現時点の入力Excel群には、レセプト電算コードへ確実に接続できる列を指定していない。
    #   不確実な推定マップを作るより、空配列として明示する。
    #   導入時は source_name / mapping_confidence / mapping_status を必ず付与する。
    return []

def build_generic_name_maps(price_items: list[PriceItem]) -> list[GenericNameMap]:
    result: list[GenericNameMap] = []
    for price_item in price_items:
        item = build_generic_name_map(price_item)
        if item:
            result.append(item)
    return result


def build_generic_master_items(df: pd.DataFrame) -> list[GenericMasterItem]:
    if df is None or df.empty:
        return []
    result: list[GenericMasterItem] = []
    for _, row in df.iterrows():
        source_row = int(row.get("source_excel_row_number") or 0)
        master_type = safe_str(row.get("master_type"))
        generic_code = safe_str(row.get("generic_code"))
        source_file = safe_str(row.get("source_file"))
        result.append(GenericMasterItem(
            generic_master_item_id=make_generic_master_item_id(
                master_type, generic_code, source_file, source_row
            ),
            generic_code=generic_code,
            standard_name=safe_str(row.get("standard_name")),
            ingredient=safe_str(row.get("ingredient")) or None,
            spec=safe_str(row.get("spec")) or None,
            category=safe_str(row.get("category")) or None,
            master_type=master_type,
            status=safe_str(row.get("status")),
            addition_target=safe_str(row.get("addition_target")) or None,
            exception_code=safe_str(row.get("exception_code")) or None,
            minimum_price=safe_str(row.get("minimum_price")) or None,
            remarks=safe_str(row.get("remarks")) or None,
            source_file=source_file or None,
            source_sheet=safe_str(row.get("source_sheet")) or None,
            source_excel_row_number=source_row or None,
        ))
    return result


def build_generic_family_registry(
    generic_items: list[GenericMasterItem],
    bio_items: list[GenericMasterItem],
    deleted_items: list[GenericMasterItem],
) -> tuple[list[GenericFamilyRegistryItem], dict[str, Any]]:
    all_items = [*generic_items, *bio_items, *deleted_items]
    groups: dict[str, list[GenericMasterItem]] = {}
    for item in all_items:
        groups.setdefault(item.generic_code, []).append(item)

    registry: list[GenericFamilyRegistryItem] = []
    conflict_codes: list[str] = []
    active_and_deleted_codes: list[str] = []

    for generic_code in sorted(groups):
        items = groups[generic_code]
        active = [x for x in items if x.status == "active"]
        deleted = [x for x in items if x.status == "deleted"]
        preferred = active[0] if active else items[0]

        active_names = sorted({nfkc(x.standard_name) for x in active if x.standard_name})
        if len(active_names) > 1:
            conflict_codes.append(generic_code)
        if active and deleted:
            active_and_deleted_codes.append(generic_code)

        notes: list[str] = []
        if len(active_names) > 1:
            notes.append("conflicting active standard names across sources")
        if active and deleted:
            notes.append("code appears in both active master and deletion history; active takes precedence")

        registry.append(GenericFamilyRegistryItem(
            generic_family_id=generic_code,
            current_status="active" if active else "deleted",
            ever_existed=True,
            has_deleted_history=bool(deleted),
            master_types=sorted({x.master_type for x in items}),
            official_standard_name=preferred.standard_name,
            display_name=normalize_text(preferred.standard_name),
            ingredient=preferred.ingredient,
            spec=preferred.spec,
            category=preferred.category,
            source_item_ids=[x.generic_master_item_id for x in items],
            active_source_item_ids=[x.generic_master_item_id for x in active],
            deleted_source_item_ids=[x.generic_master_item_id for x in deleted],
            notes=notes,
        ))

    report = {
        "registry_rows": len(registry),
        "active_rows": sum(1 for x in registry if x.current_status == "active"),
        "deleted_only_rows": sum(1 for x in registry if x.current_status == "deleted"),
        "active_definition_conflict_count": len(conflict_codes),
        "active_definition_conflict_samples": conflict_codes[:20],
        "active_and_deleted_history_count": len(active_and_deleted_codes),
        "active_and_deleted_history_samples": active_and_deleted_codes[:20],
    }
    return registry, report


def annotate_generic_name_maps_with_registry(
    generic_name_maps: list[GenericNameMap],
    registry: list[GenericFamilyRegistryItem],
    exception_mappings: pd.DataFrame,
) -> dict[str, Any]:
    registry_map = {x.generic_family_id: x for x in registry}
    exception_map: dict[str, str] = {}
    if exception_mappings is not None and not exception_mappings.empty:
        exception_map = {
            safe_str(r["mhlw_code"]): safe_str(r["generic_code"])
            for _, r in exception_mappings.iterrows()
        }

    counts = {
        "active": 0,
        "deleted": 0,
        "unmatched": 0,
        "unverified": 0,
        "official_exception_mapping": 0,
        "direct_family9": 0,
    }
    unmatched_samples: list[dict[str, str]] = []

    for g in generic_name_maps:
        if not registry:
            g.registry_match_status = "unverified"
            g.registry_match_rule = None
            counts["unverified"] += 1
            continue

        official_code = exception_map.get(g.mhlw_code)
        if official_code:
            rule = "official_exception_mapping"
            counts["official_exception_mapping"] += 1
        else:
            official_code = g.generic_code
            rule = "direct_family9"
            counts["direct_family9"] += 1

        g.official_generic_code = official_code
        g.generic_family_id = official_code if official_code in registry_map else None
        g.registry_match_rule = rule

        family = registry_map.get(official_code)
        if family is None:
            g.registry_match_status = "unmatched"
            counts["unmatched"] += 1
            if len(unmatched_samples) < 30:
                unmatched_samples.append({
                    "mhlw_code": g.mhlw_code,
                    "derived_generic_code": g.generic_code,
                    "official_candidate_code": official_code,
                    "ingredient": g.ingredient,
                    "spec": g.spec,
                })
            continue

        g.registry_match_status = family.current_status
        g.official_standard_name = family.official_standard_name
        g.registry_source_types = list(family.master_types)
        if family.current_status == "active":
            counts["active"] += 1
        else:
            counts["deleted"] += 1
            g.notes.append("official generic family exists only in the deletion history list")

    return {
        "price_item_mapping_counts": counts,
        "exception_mapping_input_rows": int(len(exception_mappings)) if exception_mappings is not None else 0,
        "unmatched_samples": unmatched_samples,
    }


def build_family_layers(
    price_items: list[PriceItem],
    brand_items: list[BrandItem],
    generic_name_maps: list[GenericNameMap],
    generic_family_registry: list[GenericFamilyRegistryItem],
) -> tuple[list[PriceFamily], list[FamilyMembership], list[DisplayFamily], dict[str, Any]]:
    """
    v7.1 family model.

    - price family: MHLW code[:9]
    - generic family: official generic family registry, including deleted history
    - display family: (price_family_id, generic_family_id) intersection
    - registry unmatched/unverified items remain explicit fallback groups; they are never promoted
      to an official generic family by inference.
    """
    price_map = {p.price_item_id: p for p in price_items}
    brand_map = {b.brand_item_id: b for b in brand_items}
    registry_map = {g.generic_family_id: g for g in generic_family_registry}

    generic_maps_by_price: dict[str, list[GenericNameMap]] = {}
    generic_map_by_id = {g.generic_name_map_id: g for g in generic_name_maps}
    for g in generic_name_maps:
        generic_maps_by_price.setdefault(g.price_item_id, []).append(g)

    for p in price_items:
        p.family_membership_ids = []

    memberships: list[FamilyMembership] = []
    for p in price_items:
        gmaps = generic_maps_by_price.get(p.price_item_id, [])
        if not gmaps:
            membership = FamilyMembership(
                family_membership_id=make_family_membership_id(
                    p.price_item_id, None, None, None
                ),
                price_item_id=p.price_item_id,
                price_family_id=p.price_family_id,
                generic_name_map_id=None,
                generic_family_id=None,
                generic_candidate_code=None,
                generic_family_status="unmapped",
                mapping_rule="no_generic_name_map",
                mapping_confidence=None,
            )
            memberships.append(membership)
            p.family_membership_ids.append(membership.family_membership_id)
            continue

        for g in gmaps:
            candidate_code = g.official_generic_code or g.generic_code or None
            membership = FamilyMembership(
                family_membership_id=make_family_membership_id(
                    p.price_item_id,
                    g.generic_name_map_id,
                    g.generic_family_id,
                    candidate_code,
                ),
                price_item_id=p.price_item_id,
                price_family_id=p.price_family_id,
                generic_name_map_id=g.generic_name_map_id,
                generic_family_id=g.generic_family_id,
                generic_candidate_code=candidate_code,
                generic_family_status=g.registry_match_status or "unverified",
                mapping_rule=g.registry_match_rule or g.mapping_type or "unverified",
                mapping_confidence=g.mapping_confidence,
            )
            memberships.append(membership)
            p.family_membership_ids.append(membership.family_membership_id)

    memberships.sort(key=lambda x: x.family_membership_id)
    membership_by_id = {m.family_membership_id: m for m in memberships}
    memberships_by_price_family: dict[str, list[FamilyMembership]] = {}
    memberships_by_display_key: dict[tuple[str, str], list[FamilyMembership]] = {}

    for m in memberships:
        memberships_by_price_family.setdefault(m.price_family_id, []).append(m)
        target = m.generic_family_id or m.generic_candidate_code or "none"
        memberships_by_display_key.setdefault((m.price_family_id, target), []).append(m)

    price_families: list[PriceFamily] = []
    price_family_map: dict[str, PriceFamily] = {}
    price_items_by_family: dict[str, list[PriceItem]] = {}
    for p in price_items:
        price_items_by_family.setdefault(p.price_family_id, []).append(p)

    for price_family_id in sorted(price_items_by_family):
        members = price_items_by_family[price_family_id]
        family_memberships = memberships_by_price_family.get(price_family_id, [])
        category_values = [x.category for x in members if x.category]
        ingredient_values = [x.ingredient for x in members if x.ingredient]
        category = category_values[0] if category_values else ""
        ingredient = ingredient_values[0] if ingredient_values else ""

        family = PriceFamily(
            price_family_id=price_family_id,
            category=category,
            ingredient=ingredient,
            specs=sorted({x.spec for x in members if x.spec}),
            price_item_ids=sorted(x.price_item_id for x in members),
            generic_family_ids=sorted({
                x.generic_family_id for x in family_memberships if x.generic_family_id
            }),
            family_membership_ids=sorted(x.family_membership_id for x in family_memberships),
            display_family_ids=[],
        )
        price_families.append(family)
        price_family_map[price_family_id] = family

    display_families: list[DisplayFamily] = []

    def brand_sort_key(brand_id: str) -> tuple[Any, ...]:
        b = brand_map.get(brand_id)
        if b is None:
            return (float("inf"), 9, 9, "", "", brand_id)
        return (
            -float(b.sort_keys.price_desc),
            int(b.sort_keys.originator_first),
            int(b.sort_keys.generic_equivalent_first),
            normalize_name(b.sort_keys.name),
            normalize_manufacturer(b.sort_keys.manufacturer),
            brand_id,
        )

    for (price_family_id, target), group_memberships in memberships_by_display_key.items():
        group_price_item_ids = sorted({m.price_item_id for m in group_memberships})
        group_price_items = [price_map[x] for x in group_price_item_ids if x in price_map]
        official_family_ids = sorted({
            m.generic_family_id for m in group_memberships if m.generic_family_id
        })
        generic_family_id = official_family_ids[0] if len(official_family_ids) == 1 else None
        candidate_codes = sorted({
            m.generic_candidate_code for m in group_memberships if m.generic_candidate_code
        })
        generic_candidate_code = candidate_codes[0] if len(candidate_codes) == 1 else None

        registry_item = registry_map.get(generic_family_id) if generic_family_id else None
        if registry_item is not None:
            display_name = registry_item.display_name or registry_item.official_standard_name
            display_name_source = "official_generic_family"
            generic_family_status = registry_item.current_status
        else:
            gmap_candidates: list[GenericNameMap] = []
            for m in group_memberships:
                if m.generic_name_map_id and m.generic_name_map_id in generic_map_by_id:
                    gmap_candidates.append(generic_map_by_id[m.generic_name_map_id])
            display_candidates = [g.generic_display_name for g in gmap_candidates if g.generic_display_name]
            if display_candidates:
                display_name = display_candidates[0]
                display_name_source = "derived_generic_name_map"
            elif group_price_items:
                p0 = group_price_items[0]
                # 【般】はUI上の一般名見出しとして残す。
                display_name = f"【般】{p0.ingredient}{p0.spec}"
                display_name_source = "derived_price_item_fallback"
            else:
                display_name = "【般】"
                display_name_source = "empty_fallback"

            statuses = sorted({m.generic_family_status for m in group_memberships if m.generic_family_status})
            generic_family_status = statuses[0] if len(statuses) == 1 else "mixed"

        category_values = [p.category for p in group_price_items if p.category]
        ingredient_values = [p.ingredient for p in group_price_items if p.ingredient]
        category = category_values[0] if category_values else ""
        ingredient = ingredient_values[0] if ingredient_values else ""
        specs = sorted({p.spec for p in group_price_items if p.spec})

        brand_ids: list[str] = []
        for p in group_price_items:
            brand_ids.extend(p.brand_item_ids)
        brand_ids = sorted(set(brand_ids), key=brand_sort_key)

        display_family = DisplayFamily(
            display_family_id=make_display_family_id(
                price_family_id, generic_family_id, generic_candidate_code
            ),
            price_family_id=price_family_id,
            generic_family_id=generic_family_id,
            generic_candidate_code=generic_candidate_code,
            display_name=display_name,
            display_name_source=display_name_source,
            generic_family_status=generic_family_status,
            category=category,
            ingredient=ingredient,
            specs=specs,
            price_item_ids=group_price_item_ids,
            brand_item_ids=brand_ids,
            family_membership_ids=sorted(m.family_membership_id for m in group_memberships),
            search_text=" ".join(dict.fromkeys(filter(None, [
                display_name,
                ingredient,
                *specs,
                *[brand_map[b].name for b in brand_ids if b in brand_map],
                *[brand_map[b].manufacturer for b in brand_ids if b in brand_map],
            ]))),
        )
        display_families.append(display_family)
        if price_family_id in price_family_map:
            price_family_map[price_family_id].display_family_ids.append(display_family.display_family_id)

    for pf in price_families:
        pf.display_family_ids = sorted(set(pf.display_family_ids))

    display_families.sort(key=lambda x: (normalize_name(x.display_name), x.display_family_id))

    split_families = [
        pf for pf in price_families if len(pf.generic_family_ids) > 1
    ]
    status_counts: dict[str, int] = {}
    for m in memberships:
        status_counts[m.generic_family_status] = status_counts.get(m.generic_family_status, 0) + 1

    report = {
        "price_family_rows": len(price_families),
        "family_membership_rows": len(memberships),
        "display_family_rows": len(display_families),
        "price_families_with_multiple_official_generic_families": len(split_families),
        "split_price_family_samples": [
            {
                "price_family_id": pf.price_family_id,
                "ingredient": pf.ingredient,
                "generic_family_ids": pf.generic_family_ids,
                "display_family_ids": pf.display_family_ids,
            }
            for pf in split_families[:30]
        ],
        "membership_status_counts": status_counts,
        "official_display_family_rows": sum(
            1 for x in display_families if x.display_name_source == "official_generic_family"
        ),
        "fallback_display_family_rows": sum(
            1 for x in display_families if x.display_name_source != "official_generic_family"
        ),
        "policy": (
            "UI grouping uses the intersection of price_family_id and official generic_family_id. "
            "If the official generic family is unmatched/unverified, the derived generic label is kept "
            "as an explicit fallback without promoting it to an official family. 【般】 is preserved."
        ),
    }

    # Defensive sanity: every PriceItem relation created above must resolve.
    membership_id_set = set(membership_by_id)
    for p in price_items:
        missing = [x for x in p.family_membership_ids if x not in membership_id_set]
        if missing:
            raise ValueError(f"price item family membership build failed: {p.price_item_id}: {missing}")

    return price_families, memberships, display_families, report


def rebuild_family_layers(bundle: MasterBundle) -> dict[str, Any]:
    price_families, memberships, display_families, report = build_family_layers(
        bundle.price_items,
        bundle.brand_items,
        bundle.generic_name_maps,
        bundle.generic_family_registry,
    )
    bundle.price_families = price_families
    bundle.family_memberships = memberships
    bundle.display_families = display_families
    bundle.reports.join_report["family_layer_report"] = report
    return report


def attach_generic_master_registry_to_bundle(
    bundle: MasterBundle,
    *,
    generic_df: pd.DataFrame,
    bio_df: pd.DataFrame,
    deleted_df: pd.DataFrame,
    exception_mappings: pd.DataFrame,
) -> None:
    bundle.generic_master_items = build_generic_master_items(generic_df)
    bundle.bio_generic_master_items = build_generic_master_items(bio_df)
    bundle.generic_master_deleted_items = build_generic_master_items(deleted_df)
    registry, registry_report = build_generic_family_registry(
        bundle.generic_master_items,
        bundle.bio_generic_master_items,
        bundle.generic_master_deleted_items,
    )
    bundle.generic_family_registry = registry
    mapping_report = annotate_generic_name_maps_with_registry(
        bundle.generic_name_maps, registry, exception_mappings
    )
    bundle.reports.join_report["generic_family_registry_report"] = {
        "source_counts": {
            "generic_master_items": len(bundle.generic_master_items),
            "bio_generic_master_items": len(bundle.bio_generic_master_items),
            "generic_master_deleted_items": len(bundle.generic_master_deleted_items),
        },
        **registry_report,
        **mapping_report,
        "policy": (
            "現行一般名・バイオ一般名を active、削除リストのみのコードを deleted として履歴保持。"
            "PriceItem は公式例外対照表を最優先し、通常は薬価コード上9桁+ZZZで照合する。"
            "現行マスタに無いこと自体は薬価データのエラーとはしない。"
            "一般名の【般】表記はUI識別子として保持する。"
        ),
    }
    # 公式registry照合後に family layer を再構築し、UI用交差familyを確定する。
    rebuild_family_layers(bundle)


def attach_relations(
    price_items: list[PriceItem],
    brand_items: list[BrandItem],
    receipt_code_maps: list[ReceiptCodeMap],
    generic_name_maps: list[GenericNameMap],
    flags: list[FlagItem],
) -> None:
    price_map = {p.price_item_id: p for p in price_items}
    brand_map = {b.brand_item_id: b for b in brand_items}

    for b in brand_items:
        if b.price_item_id in price_map:
            if b.brand_item_id not in price_map[b.price_item_id].brand_item_ids:
                price_map[b.price_item_id].brand_item_ids.append(b.brand_item_id)

    for r in receipt_code_maps:
        if r.price_item_id in price_map:
            if r.receipt_code_map_id not in price_map[r.price_item_id].receipt_code_ids:
                price_map[r.price_item_id].receipt_code_ids.append(r.receipt_code_map_id)

    for g in generic_name_maps:
        if g.price_item_id in price_map:
            if g.generic_name_map_id not in price_map[g.price_item_id].generic_name_map_ids:
                price_map[g.price_item_id].generic_name_map_ids.append(g.generic_name_map_id)

    for f in flags:
        if f.owner_type == "price_item" and f.owner_id in price_map:
            if f.flag_id not in price_map[f.owner_id].flag_ids:
                price_map[f.owner_id].flag_ids.append(f.flag_id)
        elif f.owner_type == "brand_item" and f.owner_id in brand_map:
            if f.flag_id not in brand_map[f.owner_id].flag_ids:
                brand_map[f.owner_id].flag_ids.append(f.flag_id)

def build_master_bundle(
    merged_df: pd.DataFrame,
    addon_exclusion_df: pd.DataFrame,
    join_report: dict[str, Any],
) -> MasterBundle:
    price_items = build_price_items(merged_df)
    brand_items = build_brand_items(merged_df)

    raw_flags = build_flags(merged_df, brand_items)
    flags, flag_dedupe_report = dedupe_flags(raw_flags)

    receipt_code_maps = build_receipt_code_maps(merged_df)
    generic_name_maps = build_generic_name_maps(price_items)
    addon_exclusion_items = build_addon_exclusion_items(addon_exclusion_df)
    addon_exclusion_maps, addon_exclusion_report = build_addon_exclusion_maps(
        addon_exclusion_df, addon_exclusion_items, merged_df
    )

    join_report = dict(join_report)
    join_report["addon_exclusion_report"] = addon_exclusion_report
    join_report["flag_dedupe_report"] = flag_dedupe_report
    join_report["implementation_notes"] = {
        "receipt_code_maps": "未実装。入力ソース未指定のため空配列。",
        "price_json_type": "string Decimal。Swift側では Decimal(string:) 推奨。",
        "is_basic_medicine": "true=一致、false=明確な非一致、null=曖昧で未解決。",
        "addon_exclusion_06": join_report.get("addon_exclusion_policy"),
        "addon_exclusion_unified_name_mapping": (
            "_06 の個別商品名が _05 除外対象の複数 price_item に候補化された場合、"
            "後発品指定かつメーカー空欄の統一名収載相当候補を選別する。"
            "候補が1件なら unified_name_unique、複数なら番号・剤形の構造化トークンで"
            "一意になる場合のみ unified_name_variant_unique として確定する。"
            "BrandItem の復元には使用しない。"
        ),
        "aux05_d": "aux05_d は読込済みだが、1/2/3/☆/★ の正式フラグ化は次版以降。現時点の後発品関連判定は主に base 表の raw_j/raw_k/raw_l に基づく。",
        "aux05_dedupe": "aux05 は code 単位で先頭1件に dedupe。重複状況は aux05_duplicate_report を参照。",
        "schema_2_2": (
            "2.1系の一般名family registryに加え、price_families / family_memberships / "
            "display_familiesを追加。UIの主要グループは薬価family×一般名familyの交差。"
        ),
        "family_ui_policy": (
            "コードは内部参照として保持し、UI見出しは一般名を使用する。【般】は保持。"
            "旧display_group_key系はfallback/QA用途として継続。"
        ),
    }

    attach_relations(
        price_items=price_items,
        brand_items=brand_items,
        receipt_code_maps=receipt_code_maps,
        generic_name_maps=generic_name_maps,
        flags=flags,
    )

    bundle = MasterBundle(
        meta=MetaInfo(
            schema_version=SCHEMA_VERSION,
            generated_at="",
            generator=GENERATOR_NAME,
            converter_version=CONVERTER_VERSION,
            build_id=BUILD_ID,
            source_files=[],
        ),
        price_items=price_items,
        brand_items=brand_items,
        receipt_code_maps=receipt_code_maps,
        generic_name_maps=generic_name_maps,
        flags=flags,
        addon_exclusion_items=addon_exclusion_items,
        addon_exclusion_maps=addon_exclusion_maps,
        reports=ReportBundle(join_report=join_report),
    )
    # registry読込前でも fallback family を作り、bundle単体で参照整合性を保つ。
    rebuild_family_layers(bundle)
    return bundle

def build_master_bundle_from_merged(
    merged_df: pd.DataFrame,
    addon_exclusion_df: pd.DataFrame,
    source_files: list[str],
    join_report: dict[str, Any],
) -> MasterBundle:
    bundle = build_master_bundle(
        merged_df=merged_df,
        addon_exclusion_df=addon_exclusion_df,
        join_report=join_report,
    )
    bundle.meta = build_meta_info(source_files)
    bundle.reports.join_report["bundle_validation"] = validate_bundle(bundle)
    return bundle

# =========================================================
# Human audit
# =========================================================

def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()

def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()

def build_human_audit_mapping_snapshot(
    addon_maps: list[AddonExclusionMap],
) -> tuple[list[dict[str, Any]], str]:
    """
    人間監査対象となる統一名一意化マッピングだけを canonical 化する。
    confidence / notes は説明文変更で揺れ得るため fingerprint には含めず、
    対応関係そのもの（map/item/rule/target/candidates）を固定する。
    """
    rows: list[dict[str, Any]] = []
    allowed = set(HUMAN_AUDIT_MAPPING_RULES)
    for mapping in addon_maps:
        if mapping.mapping_rule not in allowed:
            continue
        rows.append({
            "addon_exclusion_map_id": mapping.addon_exclusion_map_id,
            "addon_exclusion_item_id": mapping.addon_exclusion_item_id,
            "mapping_rule": mapping.mapping_rule,
            "price_item_id": mapping.price_item_id,
            "candidate_price_item_ids": list(mapping.candidate_price_item_ids),
        })
    rows.sort(key=lambda x: x["addon_exclusion_map_id"])
    canonical = json.dumps(
        rows,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
        allow_nan=False,
    ).encode("utf-8")
    return rows, _sha256_bytes(canonical)

def _human_audit_target_name(bundle: MasterBundle, price_item_id: str) -> str:
    # 統一名収載行はメーカー空欄の BrandItem 名を監査表示名として優先する。
    names = sorted({
        b.name
        for b in bundle.brand_items
        if b.price_item_id == price_item_id and not b.manufacturer.strip() and b.name.strip()
    })
    if len(names) == 1:
        return names[0]
    price = next((p for p in bundle.price_items if p.price_item_id == price_item_id), None)
    return price.group_label if price is not None else ""

def build_human_audit_report(
    bundle: MasterBundle,
    audit_path: Optional[Path],
) -> dict[str, Any]:
    snapshot, fingerprint = build_human_audit_mapping_snapshot(bundle.addon_exclusion_maps)
    current_targets: dict[str, dict[str, Any]] = {}
    for row in snapshot:
        target = safe_str(row.get("price_item_id"))
        if not target:
            continue
        info = current_targets.setdefault(target, {"mapping_count": 0, "mapping_rules": set()})
        info["mapping_count"] += 1
        info["mapping_rules"].add(safe_str(row.get("mapping_rule")))

    base = {
        "audit_schema_version": HUMAN_AUDIT_SCHEMA_VERSION,
        "status": "not_provided",
        "mapping_rules": list(HUMAN_AUDIT_MAPPING_RULES),
        "current_mapping_set_sha256": fingerprint,
        "current_mapping_count": len(snapshot),
        "current_target_price_item_count": len(current_targets),
    }
    if audit_path is None and any(("20261014" in x or "20261204" in x) for x in bundle.meta.source_files):
        review_rows = []
        for target_id, details in sorted(current_targets.items()):
            review_rows.append({
                "price_item_id": target_id,
                "reviewed_name": _human_audit_target_name(bundle, target_id),
                "source_row_count": details["mapping_count"],
                "mapping_rules": sorted(details["mapping_rules"]),
                "decision": "pending",
            })
        return {
            **base,
            "status": "pending_review" if review_rows else "not_required",
            "audit_id": None,
            "audit_source": None,
            "decision_counts": {"OK": 0, "problem": 0, "later": len(review_rows)},
            "all_current_targets_reviewed": False if review_rows else True,
            "all_decisions_ok": False if review_rows else True,
            "decisions": [],
            "review_candidates": review_rows,
            "note": "旧版の目視監査は2026-12-04版に自動継承しない。新しい_06の対象とfingerprintを再監査する。--human-audit に明示的な新監査JSONを指定した場合のみ承認を検証する。",
        }
    if audit_path is None:
        try:
            payload = json.loads(EMBEDDED_HUMAN_AUDIT_JSON)
        except Exception as e:
            raise ValueError(f"embedded human audit JSON could not be read: {e}") from e
        audit_source = {
            "file_name": EMBEDDED_HUMAN_AUDIT_FILE_NAME,
            "sha256": EMBEDDED_HUMAN_AUDIT_SHA256,
            "file_size_bytes": len(EMBEDDED_HUMAN_AUDIT_JSON.encode("utf-8")),
            "embedded": True,
        }
    else:
        if not audit_path.exists():
            raise FileNotFoundError(f"human audit file not found: {audit_path}")
        try:
            payload = json.loads(audit_path.read_text(encoding="utf-8"))
        except Exception as e:
            raise ValueError(f"human audit JSON could not be read: {audit_path}: {e}") from e
        audit_source = {
            "file_name": audit_path.name,
            "sha256": _sha256_file(audit_path),
            "file_size_bytes": audit_path.stat().st_size,
            "embedded": False,
        }
    if not isinstance(payload, dict):
        raise ValueError("human audit JSON root must be an object")
    if payload.get("audit_schema_version") != HUMAN_AUDIT_SCHEMA_VERSION:
        raise ValueError(
            "human audit schema mismatch: "
            f"expected {HUMAN_AUDIT_SCHEMA_VERSION}, got {payload.get('audit_schema_version')}"
        )

    scope = payload.get("scope")
    if not isinstance(scope, dict):
        raise ValueError("human audit scope must be an object")
    expected_fingerprint = safe_str(scope.get("mapping_set_sha256"))
    if expected_fingerprint != fingerprint:
        raise ValueError(
            "human audit mapping_set_sha256 does not match current unified-name mapping set; "
            "the audit is stale or belongs to another dataset/mapping revision"
        )
    if int(scope.get("expected_mapping_count", -1)) != len(snapshot):
        raise ValueError("human audit expected_mapping_count does not match current mapping count")
    if int(scope.get("expected_target_price_item_count", -1)) != len(current_targets):
        raise ValueError("human audit expected_target_price_item_count does not match current target count")
    scope_rules = scope.get("mapping_rules", [])
    if sorted(scope_rules) != sorted(HUMAN_AUDIT_MAPPING_RULES):
        raise ValueError("human audit mapping_rules do not match the V7 auditable rule set")

    decisions = payload.get("decisions")
    if not isinstance(decisions, list):
        raise ValueError("human audit decisions must be an array")

    seen: set[str] = set()
    verified_decisions: list[dict[str, Any]] = []
    decision_counts = {"OK": 0, "problem": 0, "later": 0}
    allowed_decisions = set(decision_counts)
    for raw in decisions:
        if not isinstance(raw, dict):
            raise ValueError("each human audit decision must be an object")
        price_item_id = safe_str(raw.get("price_item_id"))
        if not price_item_id or price_item_id in seen:
            raise ValueError(f"human audit duplicate or empty price_item_id: {price_item_id!r}")
        seen.add(price_item_id)
        if price_item_id not in current_targets:
            raise ValueError(f"human audit target is not in current auditable mapping set: {price_item_id}")

        decision = safe_str(raw.get("decision"))
        if decision not in allowed_decisions:
            raise ValueError(
                f"human audit decision for {price_item_id} must be one of "
                f"{sorted(allowed_decisions)}, got {decision!r}"
            )
        decision_counts[decision] += 1

        actual = current_targets[price_item_id]
        expected_count = raw.get("source_row_count")
        if not isinstance(expected_count, int) or expected_count != actual["mapping_count"]:
            raise ValueError(
                f"human audit source_row_count mismatch for {price_item_id}: "
                f"audit={expected_count}, current={actual['mapping_count']}"
            )
        expected_rules = raw.get("mapping_rules", [])
        if sorted(expected_rules) != sorted(actual["mapping_rules"]):
            raise ValueError(f"human audit mapping_rules mismatch for {price_item_id}")

        reviewed_name = safe_str(raw.get("reviewed_name"))
        current_name = _human_audit_target_name(bundle, price_item_id)
        if reviewed_name and normalize_text(reviewed_name) != normalize_text(current_name):
            raise ValueError(
                f"human audit reviewed_name mismatch for {price_item_id}: "
                f"audit={reviewed_name!r}, current={current_name!r}"
            )

        verified_decisions.append({
            "price_item_id": price_item_id,
            "reviewed_name": reviewed_name or current_name,
            "source_row_count": actual["mapping_count"],
            "mapping_rules": sorted(actual["mapping_rules"]),
            "decision": decision,
            "note": raw.get("note"),
        })

    missing_targets = sorted(set(current_targets) - seen)
    if missing_targets:
        raise ValueError(
            "human audit does not cover all current target price items: "
            + ", ".join(missing_targets[:20])
        )

    if decision_counts["problem"]:
        audit_status = "attention_required"
    elif decision_counts["later"]:
        audit_status = "incomplete"
    else:
        audit_status = "passed"

    return {
        "audit_schema_version": HUMAN_AUDIT_SCHEMA_VERSION,
        "status": audit_status,
        "audit_id": safe_str(payload.get("audit_id")) or None,
        "reviewed_at": safe_str(payload.get("reviewed_at")) or None,
        "review_method": safe_str(payload.get("review_method")) or None,
        "reviewer": safe_str(payload.get("reviewer")) or None,
        "audit_source": audit_source,
        "mapping_rules": list(HUMAN_AUDIT_MAPPING_RULES),
        "current_mapping_set_sha256": fingerprint,
        "current_mapping_count": len(snapshot),
        "current_target_price_item_count": len(current_targets),
        "decision_counts": decision_counts,
        "all_current_targets_reviewed": True,
        "all_decisions_ok": decision_counts["OK"] == len(current_targets),
        "decisions": verified_decisions,
    }

def attach_human_audit_report(bundle: MasterBundle, audit_path: Optional[Path]) -> None:
    report = build_human_audit_report(bundle, audit_path)
    bundle.reports.human_audit = report
    bundle.reports.join_report["human_audit"] = {
        "status": report.get("status"),
        "audit_id": report.get("audit_id"),
        "reviewed_at": report.get("reviewed_at"),
        "mapping_set_sha256": report.get("current_mapping_set_sha256"),
        "audited_mapping_count": report.get("current_mapping_count"),
        "audited_target_price_item_count": report.get("current_target_price_item_count"),
        "decision_counts": report.get("decision_counts"),
        "all_current_targets_reviewed": report.get("all_current_targets_reviewed", False),
        "all_decisions_ok": report.get("all_decisions_ok", False),
        "output_file": "human_audit.json",
    }

# =========================================================
# Bundle validation
# =========================================================

def _duplicate_values(values: list[str]) -> list[str]:
    counts: dict[str, int] = {}
    for value in values:
        counts[value] = counts.get(value, 0) + 1
    return sorted([value for value, count in counts.items() if count > 1])


def validate_bundle(bundle: MasterBundle) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []

    price_ids = [p.price_item_id for p in bundle.price_items]
    brand_ids = [b.brand_item_id for b in bundle.brand_items]
    receipt_ids = [r.receipt_code_map_id for r in bundle.receipt_code_maps]
    generic_ids = [g.generic_name_map_id for g in bundle.generic_name_maps]
    generic_master_ids = [g.generic_master_item_id for g in bundle.generic_master_items]
    bio_generic_master_ids = [g.generic_master_item_id for g in bundle.bio_generic_master_items]
    generic_deleted_ids = [g.generic_master_item_id for g in bundle.generic_master_deleted_items]
    generic_family_ids = [g.generic_family_id for g in bundle.generic_family_registry]
    price_family_ids = [x.price_family_id for x in bundle.price_families]
    family_membership_ids = [x.family_membership_id for x in bundle.family_memberships]
    display_family_ids = [x.display_family_id for x in bundle.display_families]
    flag_ids = [f.flag_id for f in bundle.flags]
    addon_item_ids = [i.addon_exclusion_item_id for i in bundle.addon_exclusion_items]
    addon_map_ids = [m.addon_exclusion_map_id for m in bundle.addon_exclusion_maps]

    duplicate_map = {
        "price_item_ids": _duplicate_values(price_ids),
        "brand_item_ids": _duplicate_values(brand_ids),
        "receipt_code_map_ids": _duplicate_values(receipt_ids),
        "generic_name_map_ids": _duplicate_values(generic_ids),
        "generic_master_item_ids": _duplicate_values(generic_master_ids),
        "bio_generic_master_item_ids": _duplicate_values(bio_generic_master_ids),
        "generic_master_deleted_item_ids": _duplicate_values(generic_deleted_ids),
        "generic_family_ids": _duplicate_values(generic_family_ids),
        "price_family_ids": _duplicate_values(price_family_ids),
        "family_membership_ids": _duplicate_values(family_membership_ids),
        "display_family_ids": _duplicate_values(display_family_ids),
        "flag_ids": _duplicate_values(flag_ids),
        "addon_exclusion_item_ids": _duplicate_values(addon_item_ids),
        "addon_exclusion_map_ids": _duplicate_values(addon_map_ids),
    }
    for label, duplicates in duplicate_map.items():
        if duplicates:
            errors.append(f"duplicate {label}: {duplicates[:20]}")

    price_set = set(price_ids)
    brand_set = set(brand_ids)
    receipt_set = set(receipt_ids)
    generic_set = set(generic_ids)
    generic_master_set = set(generic_master_ids)
    bio_generic_master_set = set(bio_generic_master_ids)
    generic_deleted_set = set(generic_deleted_ids)
    generic_source_item_set = generic_master_set | bio_generic_master_set | generic_deleted_set
    generic_family_set = set(generic_family_ids)
    price_family_set = set(price_family_ids)
    family_membership_set = set(family_membership_ids)
    display_family_set = set(display_family_ids)
    flag_set = set(flag_ids)
    addon_item_set = set(addon_item_ids)
    addon_map_set = set(addon_map_ids)

    price_map = {p.price_item_id: p for p in bundle.price_items}
    brand_map = {b.brand_item_id: b for b in bundle.brand_items}
    receipt_map = {r.receipt_code_map_id: r for r in bundle.receipt_code_maps}
    generic_map = {g.generic_name_map_id: g for g in bundle.generic_name_maps}
    price_family_map = {x.price_family_id: x for x in bundle.price_families}
    family_membership_map = {x.family_membership_id: x for x in bundle.family_memberships}
    display_family_map = {x.display_family_id: x for x in bundle.display_families}
    flag_map = {f.flag_id: f for f in bundle.flags}
    addon_item_map = {i.addon_exclusion_item_id: i for i in bundle.addon_exclusion_items}

    invalid_mhlw_codes: list[str] = []
    invalid_prices: list[dict[str, Any]] = []
    invalid_structured_dosage_forms: list[dict[str, Any]] = []
    empty_required_price_items: list[str] = []
    empty_manufacturer_brand_ids: list[str] = []
    relation_errors: list[str] = []

    mhlw_code_re = re.compile(r"^[0-9A-Z]{12}$")

    for p in bundle.price_items:
        if not mhlw_code_re.fullmatch(p.mhlw_code):
            invalid_mhlw_codes.append(p.mhlw_code)
        if not p.category or not p.ingredient or not p.spec:
            empty_required_price_items.append(p.price_item_id)
        expected_price_family_id = derive_price_family_id(p.mhlw_code)
        if not expected_price_family_id or p.price_family_id != expected_price_family_id:
            relation_errors.append(
                f"price_item {p.price_item_id} invalid price_family_id {p.price_family_id} "
                f"(expected={expected_price_family_id})"
            )
        elif p.price_family_id not in price_family_set:
            relation_errors.append(
                f"price_item {p.price_item_id} -> missing price_family {p.price_family_id}"
            )
        if p.price is None:
            invalid_prices.append({"price_item_id": p.price_item_id, "price": None})
        else:
            try:
                d = Decimal(p.price)
                if not d.is_finite() or d < 0:
                    raise InvalidOperation
            except Exception:
                invalid_prices.append({"price_item_id": p.price_item_id, "price": p.price})

        structured_values = [p.dosage_form_base, p.dosage_form_detail, p.dosage_form_display]
        structured_present = any(v is not None for v in structured_values)
        if structured_present and not all(v is not None and safe_str(v) != "" for v in structured_values):
            invalid_structured_dosage_forms.append({
                "price_item_id": p.price_item_id,
                "base": p.dosage_form_base,
                "detail": p.dosage_form_detail,
                "display": p.dosage_form_display,
                "reason": "partial structured dosage-form assignment",
            })
        if p.dosage_form_detail == "その他" or p.dosage_form_display == "その他":
            invalid_structured_dosage_forms.append({
                "price_item_id": p.price_item_id,
                "detail": p.dosage_form_detail,
                "display": p.dosage_form_display,
                "reason": "structured dosage form must use null, not その他",
            })
        if p.display_group_key_v7_preview is not None and p.dosage_form_display is None:
            invalid_structured_dosage_forms.append({
                "price_item_id": p.price_item_id,
                "preview_key": p.display_group_key_v7_preview,
                "reason": "preview key without dosage_form_display",
            })
        if p.administration_routes and p.category not in {"注射薬", "外用薬"}:
            invalid_structured_dosage_forms.append({
                "price_item_id": p.price_item_id,
                "administration_routes": p.administration_routes,
                "reason": "administration route extraction is restricted to injection and external eye/ear/nose products",
            })

        for brand_id in p.brand_item_ids:
            brand = brand_map.get(brand_id)
            if brand is None:
                relation_errors.append(f"price_item {p.price_item_id} -> missing brand {brand_id}")
            elif brand.price_item_id != p.price_item_id:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> brand {brand_id} points back to {brand.price_item_id}"
                )
        for receipt_id in p.receipt_code_ids:
            receipt = receipt_map.get(receipt_id)
            if receipt is None:
                relation_errors.append(f"price_item {p.price_item_id} -> missing receipt map {receipt_id}")
            elif receipt.price_item_id != p.price_item_id:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> receipt map {receipt_id} points back to {receipt.price_item_id}"
                )
        for generic_id in p.generic_name_map_ids:
            generic = generic_map.get(generic_id)
            if generic is None:
                relation_errors.append(f"price_item {p.price_item_id} -> missing generic map {generic_id}")
            elif generic.price_item_id != p.price_item_id:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> generic map {generic_id} points back to {generic.price_item_id}"
                )
        for membership_id in p.family_membership_ids:
            membership = family_membership_map.get(membership_id)
            if membership is None:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> missing family membership {membership_id}"
                )
            elif membership.price_item_id != p.price_item_id:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> family membership {membership_id} points back to "
                    f"{membership.price_item_id}"
                )
        for flag_id in p.flag_ids:
            flag = flag_map.get(flag_id)
            if flag is None:
                relation_errors.append(f"price_item {p.price_item_id} -> missing flag {flag_id}")
            elif flag.owner_type != "price_item" or flag.owner_id != p.price_item_id:
                relation_errors.append(
                    f"price_item {p.price_item_id} -> flag {flag_id} points back to "
                    f"{flag.owner_type}:{flag.owner_id}"
                )

        if len(p.brand_item_ids) != len(set(p.brand_item_ids)):
            relation_errors.append(f"price_item {p.price_item_id} has duplicate brand relations")
        if len(p.receipt_code_ids) != len(set(p.receipt_code_ids)):
            relation_errors.append(f"price_item {p.price_item_id} has duplicate receipt relations")
        if len(p.generic_name_map_ids) != len(set(p.generic_name_map_ids)):
            relation_errors.append(f"price_item {p.price_item_id} has duplicate generic relations")
        if len(p.family_membership_ids) != len(set(p.family_membership_ids)):
            relation_errors.append(f"price_item {p.price_item_id} has duplicate family membership relations")
        if len(p.flag_ids) != len(set(p.flag_ids)):
            relation_errors.append(f"price_item {p.price_item_id} has duplicate flag relations")

    for b in bundle.brand_items:
        owner_price = price_map.get(b.price_item_id)
        if owner_price is None:
            relation_errors.append(f"brand_item {b.brand_item_id} -> missing price_item {b.price_item_id}")
        elif b.brand_item_id not in owner_price.brand_item_ids:
            relation_errors.append(
                f"brand_item {b.brand_item_id} -> price_item {b.price_item_id} missing reverse brand relation"
            )
        if not b.name:
            errors.append(f"brand_item name is empty: {b.brand_item_id}")
        if not b.manufacturer:
            empty_manufacturer_brand_ids.append(b.brand_item_id)
        for flag_id in b.flag_ids:
            flag = flag_map.get(flag_id)
            if flag is None:
                relation_errors.append(f"brand_item {b.brand_item_id} -> missing flag {flag_id}")
            elif flag.owner_type != "brand_item" or flag.owner_id != b.brand_item_id:
                relation_errors.append(
                    f"brand_item {b.brand_item_id} -> flag {flag_id} points back to "
                    f"{flag.owner_type}:{flag.owner_id}"
                )
        if len(b.flag_ids) != len(set(b.flag_ids)):
            relation_errors.append(f"brand_item {b.brand_item_id} has duplicate flag relations")

    for r in bundle.receipt_code_maps:
        owner_price = price_map.get(r.price_item_id)
        if owner_price is None:
            relation_errors.append(f"receipt map {r.receipt_code_map_id} -> missing price_item {r.price_item_id}")
        elif r.receipt_code_map_id not in owner_price.receipt_code_ids:
            relation_errors.append(
                f"receipt map {r.receipt_code_map_id} -> price_item {r.price_item_id} "
                "missing reverse receipt relation"
            )
        if r.brand_item_id is not None and r.brand_item_id not in brand_set:
            relation_errors.append(f"receipt map {r.receipt_code_map_id} -> missing brand_item {r.brand_item_id}")

    for g in bundle.generic_name_maps:
        owner_price = price_map.get(g.price_item_id)
        if owner_price is None:
            relation_errors.append(f"generic map {g.generic_name_map_id} -> missing price_item {g.price_item_id}")
        elif g.generic_name_map_id not in owner_price.generic_name_map_ids:
            relation_errors.append(
                f"generic map {g.generic_name_map_id} -> price_item {g.price_item_id} "
                "missing reverse generic relation"
            )
        if g.generic_family_id is not None and g.generic_family_id not in generic_family_set:
            relation_errors.append(
                f"generic map {g.generic_name_map_id} -> missing generic family {g.generic_family_id}"
            )
        if g.official_generic_code is not None and not GENERIC_CODE_RE.fullmatch(g.official_generic_code):
            errors.append(
                f"generic map {g.generic_name_map_id} has invalid official generic code {g.official_generic_code}"
            )

    for item in [
        *bundle.generic_master_items,
        *bundle.bio_generic_master_items,
        *bundle.generic_master_deleted_items,
    ]:
        if not GENERIC_CODE_RE.fullmatch(item.generic_code):
            errors.append(f"generic master item invalid code: {item.generic_master_item_id}")
        if not item.standard_name:
            errors.append(f"generic master item required field empty: {item.generic_master_item_id}")
        if item.status == "active" and (not item.ingredient or not item.spec):
            errors.append(f"generic master active item ingredient/spec empty: {item.generic_master_item_id}")
        if item.status not in {"active", "deleted"}:
            errors.append(f"generic master item invalid status: {item.generic_master_item_id}:{item.status}")

    for family in bundle.generic_family_registry:
        if not GENERIC_CODE_RE.fullmatch(family.generic_family_id):
            errors.append(f"generic family invalid code: {family.generic_family_id}")
        if family.current_status not in {"active", "deleted"}:
            errors.append(f"generic family invalid status: {family.generic_family_id}:{family.current_status}")
        for source_id in family.source_item_ids:
            if source_id not in generic_source_item_set:
                relation_errors.append(
                    f"generic family {family.generic_family_id} -> missing source item {source_id}"
                )
        if set(family.active_source_item_ids) - generic_source_item_set:
            relation_errors.append(f"generic family {family.generic_family_id} has missing active source refs")
        if set(family.deleted_source_item_ids) - generic_source_item_set:
            relation_errors.append(f"generic family {family.generic_family_id} has missing deleted source refs")

    price_family_id_re = re.compile(r"^[0-9A-Z]{9}$")

    for pf in bundle.price_families:
        if not price_family_id_re.fullmatch(pf.price_family_id):
            errors.append(f"invalid price family id: {pf.price_family_id}")
        for price_item_id in pf.price_item_ids:
            price_item = price_map.get(price_item_id)
            if price_item is None:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> missing price_item {price_item_id}"
                )
            elif price_item.price_family_id != pf.price_family_id:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> price_item {price_item_id} points to "
                    f"{price_item.price_family_id}"
                )
        for generic_family_id in pf.generic_family_ids:
            if generic_family_id not in generic_family_set:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> missing generic_family {generic_family_id}"
                )
        for membership_id in pf.family_membership_ids:
            membership = family_membership_map.get(membership_id)
            if membership is None:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> missing family_membership {membership_id}"
                )
            elif membership.price_family_id != pf.price_family_id:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> family_membership {membership_id} points to "
                    f"{membership.price_family_id}"
                )
        for display_family_id in pf.display_family_ids:
            display_family = display_family_map.get(display_family_id)
            if display_family is None:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> missing display_family {display_family_id}"
                )
            elif display_family.price_family_id != pf.price_family_id:
                relation_errors.append(
                    f"price_family {pf.price_family_id} -> display_family {display_family_id} points to "
                    f"{display_family.price_family_id}"
                )

    allowed_family_statuses = {"active", "deleted", "unmatched", "unverified", "unmapped", "mixed"}
    for membership in bundle.family_memberships:
        price_item = price_map.get(membership.price_item_id)
        if price_item is None:
            relation_errors.append(
                f"family_membership {membership.family_membership_id} -> missing price_item "
                f"{membership.price_item_id}"
            )
        elif membership.family_membership_id not in price_item.family_membership_ids:
            relation_errors.append(
                f"family_membership {membership.family_membership_id} missing reverse relation from "
                f"price_item {membership.price_item_id}"
            )
        if membership.price_family_id not in price_family_set:
            relation_errors.append(
                f"family_membership {membership.family_membership_id} -> missing price_family "
                f"{membership.price_family_id}"
            )
        elif price_item is not None and price_item.price_family_id != membership.price_family_id:
            relation_errors.append(
                f"family_membership {membership.family_membership_id} price family mismatch"
            )
        if membership.generic_name_map_id is not None:
            gmap = generic_map.get(membership.generic_name_map_id)
            if gmap is None:
                relation_errors.append(
                    f"family_membership {membership.family_membership_id} -> missing generic_name_map "
                    f"{membership.generic_name_map_id}"
                )
            elif gmap.price_item_id != membership.price_item_id:
                relation_errors.append(
                    f"family_membership {membership.family_membership_id} generic map price mismatch"
                )
        if membership.generic_family_id is not None and membership.generic_family_id not in generic_family_set:
            relation_errors.append(
                f"family_membership {membership.family_membership_id} -> missing generic_family "
                f"{membership.generic_family_id}"
            )
        if membership.generic_candidate_code is not None and not GENERIC_CODE_RE.fullmatch(
            membership.generic_candidate_code
        ):
            errors.append(
                f"family_membership {membership.family_membership_id} invalid generic candidate code "
                f"{membership.generic_candidate_code}"
            )
        if membership.generic_family_status not in allowed_family_statuses:
            errors.append(
                f"family_membership {membership.family_membership_id} invalid status "
                f"{membership.generic_family_status}"
            )
        if membership.mapping_confidence is not None and not (0.0 <= membership.mapping_confidence <= 1.0):
            errors.append(
                f"family_membership {membership.family_membership_id} invalid confidence "
                f"{membership.mapping_confidence}"
            )

    for display_family in bundle.display_families:
        if display_family.price_family_id not in price_family_set:
            relation_errors.append(
                f"display_family {display_family.display_family_id} -> missing price_family "
                f"{display_family.price_family_id}"
            )
        else:
            pf = price_family_map[display_family.price_family_id]
            if display_family.display_family_id not in pf.display_family_ids:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} missing reverse relation from "
                    f"price_family {display_family.price_family_id}"
                )
        if display_family.generic_family_id is not None and display_family.generic_family_id not in generic_family_set:
            relation_errors.append(
                f"display_family {display_family.display_family_id} -> missing generic_family "
                f"{display_family.generic_family_id}"
            )
        if display_family.generic_candidate_code is not None and not GENERIC_CODE_RE.fullmatch(
            display_family.generic_candidate_code
        ):
            errors.append(
                f"display_family {display_family.display_family_id} invalid generic candidate code "
                f"{display_family.generic_candidate_code}"
            )
        if not display_family.display_name:
            errors.append(f"display_family name is empty: {display_family.display_family_id}")
        if display_family.generic_family_status not in allowed_family_statuses:
            errors.append(
                f"display_family {display_family.display_family_id} invalid status "
                f"{display_family.generic_family_status}"
            )
        display_price_set = set(display_family.price_item_ids)
        for price_item_id in display_family.price_item_ids:
            if price_item_id not in price_set:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} -> missing price_item {price_item_id}"
                )
        for brand_id in display_family.brand_item_ids:
            brand = brand_map.get(brand_id)
            if brand is None:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} -> missing brand_item {brand_id}"
                )
            elif brand.price_item_id not in display_price_set:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} -> brand_item {brand_id} belongs to "
                    f"outside price_item {brand.price_item_id}"
                )
        for membership_id in display_family.family_membership_ids:
            membership = family_membership_map.get(membership_id)
            if membership is None:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} -> missing family_membership "
                    f"{membership_id}"
                )
            elif membership.price_family_id != display_family.price_family_id:
                relation_errors.append(
                    f"display_family {display_family.display_family_id} membership price family mismatch"
                )

    for f in bundle.flags:
        if f.owner_type == "price_item":
            owner = price_map.get(f.owner_id)
            if owner is None:
                relation_errors.append(f"flag {f.flag_id} -> missing price_item owner {f.owner_id}")
            elif f.flag_id not in owner.flag_ids:
                relation_errors.append(
                    f"flag {f.flag_id} -> price_item {f.owner_id} missing reverse flag relation"
                )
        elif f.owner_type == "brand_item":
            owner = brand_map.get(f.owner_id)
            if owner is None:
                relation_errors.append(f"flag {f.flag_id} -> missing brand_item owner {f.owner_id}")
            elif f.flag_id not in owner.flag_ids:
                relation_errors.append(
                    f"flag {f.flag_id} -> brand_item {f.owner_id} missing reverse flag relation"
                )
        else:
            relation_errors.append(f"flag {f.flag_id} has unknown owner_type {f.owner_type}")

    addon_mapping_status_counts: dict[str, int] = {}
    invalid_addon_items: list[str] = []
    invalid_addon_maps: list[str] = []

    for item in bundle.addon_exclusion_items:
        if not item.category or not item.name or not item.ingredient or not item.spec:
            invalid_addon_items.append(item.addon_exclusion_item_id)
        for map_id in item.mapping_ids:
            if map_id not in addon_map_set:
                relation_errors.append(
                    f"addon exclusion item {item.addon_exclusion_item_id} -> missing map {map_id}"
                )

    for mapping in bundle.addon_exclusion_maps:
        addon_mapping_status_counts[mapping.mapping_status] = (
            addon_mapping_status_counts.get(mapping.mapping_status, 0) + 1
        )
        item = addon_item_map.get(mapping.addon_exclusion_item_id)
        if item is None:
            relation_errors.append(
                f"addon exclusion map {mapping.addon_exclusion_map_id} -> missing item "
                f"{mapping.addon_exclusion_item_id}"
            )
        elif mapping.addon_exclusion_map_id not in item.mapping_ids:
            relation_errors.append(
                f"addon exclusion map {mapping.addon_exclusion_map_id} missing reverse relation "
                f"from item {mapping.addon_exclusion_item_id}"
            )

        if mapping.price_item_id is not None and mapping.price_item_id not in price_set:
            relation_errors.append(
                f"addon exclusion map {mapping.addon_exclusion_map_id} -> missing price_item "
                f"{mapping.price_item_id}"
            )
        for candidate_id in mapping.candidate_price_item_ids:
            if candidate_id not in price_set:
                relation_errors.append(
                    f"addon exclusion map {mapping.addon_exclusion_map_id} -> missing candidate "
                    f"price_item {candidate_id}"
                )

        if mapping.mapping_confidence is not None and not (0.0 <= mapping.mapping_confidence <= 1.0):
            invalid_addon_maps.append(mapping.addon_exclusion_map_id)
        if mapping.mapping_status == "matched":
            if mapping.price_item_id is None or mapping.price_item_id not in mapping.candidate_price_item_ids:
                invalid_addon_maps.append(mapping.addon_exclusion_map_id)
        elif mapping.mapping_status == "ambiguous":
            if mapping.price_item_id is not None or len(mapping.candidate_price_item_ids) < 2:
                invalid_addon_maps.append(mapping.addon_exclusion_map_id)
        elif mapping.mapping_status == "unresolved":
            if mapping.price_item_id is not None or mapping.candidate_price_item_ids:
                invalid_addon_maps.append(mapping.addon_exclusion_map_id)
        else:
            invalid_addon_maps.append(mapping.addon_exclusion_map_id)

    if invalid_addon_items:
        errors.append(f"invalid addon exclusion items: {invalid_addon_items[:20]}")
    if invalid_addon_maps:
        errors.append(f"invalid addon exclusion maps: {sorted(set(invalid_addon_maps))[:20]}")

    if invalid_mhlw_codes:
        errors.append(f"invalid MHLW codes: {invalid_mhlw_codes[:20]}")
    if invalid_prices:
        errors.append(f"invalid prices: {invalid_prices[:20]}")
    if invalid_structured_dosage_forms:
        errors.append(f"invalid structured dosage forms: {invalid_structured_dosage_forms[:20]}")
    if empty_required_price_items:
        errors.append(f"price_item required field empty: {empty_required_price_items[:20]}")
    if relation_errors:
        errors.extend(relation_errors[:50])

    conflict_price_items = sum(1 for p in bundle.price_items if p.source_summary.conflicts)
    if conflict_price_items:
        warnings.append(f"price_item source conflicts detected: {conflict_price_items}")
    if empty_manufacturer_brand_ids:
        warnings.append(
            f"brand_item manufacturer empty: {len(empty_manufacturer_brand_ids)} "
            f"(samples={empty_manufacturer_brand_ids[:10]})"
        )

    # Full-bundle JSON serializability is checked when master_bundle.json is written.
    # Do not deep-copy the entire bundle here: dataclasses.asdict(bundle) is very costly
    # once the official generic-name master tables are loaded.

    report = {
        "status": "passed" if not errors else "failed",
        "schema_version": bundle.meta.schema_version,
        "counts": {
            "price_items": len(bundle.price_items),
            "brand_items": len(bundle.brand_items),
            "receipt_code_maps": len(bundle.receipt_code_maps),
            "generic_name_maps": len(bundle.generic_name_maps),
            "generic_master_items": len(bundle.generic_master_items),
            "bio_generic_master_items": len(bundle.bio_generic_master_items),
            "generic_master_deleted_items": len(bundle.generic_master_deleted_items),
            "generic_family_registry": len(bundle.generic_family_registry),
            "price_families": len(bundle.price_families),
            "family_memberships": len(bundle.family_memberships),
            "display_families": len(bundle.display_families),
            "flags": len(bundle.flags),
            "addon_exclusion_items": len(bundle.addon_exclusion_items),
            "addon_exclusion_maps": len(bundle.addon_exclusion_maps),
            "price_items_with_source_conflicts": conflict_price_items,
            "brand_items_with_empty_manufacturer": len(empty_manufacturer_brand_ids),
        },
        "duplicate_ids": {k: len(v) for k, v in duplicate_map.items()},
        "invalid_mhlw_code_count": len(invalid_mhlw_codes),
        "invalid_price_count": len(invalid_prices),
        "invalid_structured_dosage_form_count": len(invalid_structured_dosage_forms),
        "relation_error_count": len(relation_errors),
        "bidirectional_relation_validation": {
            "enabled": True,
            "price_to_brand": True,
            "price_to_receipt": True,
            "price_to_generic": True,
            "price_to_flag": True,
            "brand_to_price": True,
            "brand_to_flag": True,
            "receipt_to_price": True,
            "generic_to_price": True,
            "price_to_price_family": True,
            "price_to_family_membership": True,
            "price_family_to_price": True,
            "price_family_to_generic_family": True,
            "price_family_to_display_family": True,
            "family_membership_to_price": True,
            "family_membership_to_generic_map": True,
            "family_membership_to_generic_family": True,
            "display_family_to_price_family": True,
            "display_family_to_generic_family": True,
            "display_family_to_price_and_brand": True,
            "flag_to_owner": True,
            "addon_item_to_map": True,
            "addon_map_to_item": True,
            "addon_map_to_price_candidates": True,
        },
        "addon_exclusion_mapping_status": addon_mapping_status_counts,
        "warnings": warnings,
        "error_samples": errors[:50],
    }

    if errors:
        raise ValueError(
            "bundle validation failed: "
            + " | ".join(errors[:10])
        )

    return report

# =========================================================
# App runtime generator (v7.2.1)
# =========================================================

def _runtime_flag_index(bundle: MasterBundle) -> dict[tuple[str, str], list[FlagItem]]:
    result: dict[tuple[str, str], list[FlagItem]] = {}
    for flag in bundle.flags:
        result.setdefault((flag.owner_type, flag.owner_id), []).append(flag)
    return result


def _runtime_flag_true(flags: list[FlagItem], flag_type: str) -> bool:
    return any(
        f.flag_type == flag_type and f.value_type == "boolean" and value_is_true(f.value)
        for f in flags
    )


def _runtime_optional_text(value: Any) -> Optional[str]:
    text = safe_str(value).strip()
    return text or None


def _runtime_flag_string(flags: list[FlagItem], flag_type: str) -> Optional[str]:
    for f in flags:
        if f.flag_type == flag_type and f.value_type == "string":
            value = _runtime_optional_text(f.value)
            if value:
                return value
    return None


def _runtime_flag_string_list(flags: list[FlagItem], flag_type: str) -> list[str]:
    values: list[str] = []
    for f in flags:
        if f.flag_type != flag_type:
            continue
        if isinstance(f.value, list):
            for value in f.value:
                text = _runtime_optional_text(value)
                if text and text not in values:
                    values.append(text)
        else:
            text = _runtime_optional_text(f.value)
            if text and text not in values:
                values.append(text)
    return values


def _runtime_basic_medicine_status(
    price_item: PriceItem,
    combined_flags: list[FlagItem],
) -> str:
    # positive flag が最優先。
    if _runtime_flag_true(combined_flags, "is_basic_medicine"):
        return "yes"

    # kiso join が曖昧なまま未解決の場合は false に潰さない。
    # v7.1 master では unresolved_ambiguous は SourceSummary.kiso_match_rule=None。
    if price_item.source_summary.kiso_match_rule is None:
        return "unknown"

    return "no"


def _runtime_badges(
    *,
    generic_price_marker: Optional[str],
    is_jp: bool,
    is_narcotic: bool,
    basic_medicine_status: str,
    is_transitional: bool,
    is_originator_designated: bool,
    is_generic_designated: bool,
    has_generic_equivalent: bool,
    excluded_from_addon: bool,
    other_marks: list[str],
) -> list[str]:
    badges: list[str] = []

    # UI上よく確認する記号を先頭へ。★/☆などの原文記号をそのまま保持する。
    if generic_price_marker:
        badges.append(generic_price_marker)
    if is_jp:
        badges.append("局")
    if is_narcotic:
        badges.append("麻")
    if basic_medicine_status == "yes":
        badges.append("基礎的")
    if is_transitional:
        badges.append("経過措置")

    # 先発/後発系は公式列由来の designation を簡潔なUI表記へ落とす。
    if is_originator_designated:
        badges.append("先発")
    if is_generic_designated:
        badges.append("後発")
    if has_generic_equivalent:
        badges.append("後発あり")
    if excluded_from_addon:
        badges.append("除外")

    for mark in other_marks:
        if mark and mark not in badges:
            badges.append(mark)

    return badges




def attach_audited_addon_brands(
    bundle: MasterBundle,
    families: list[AppRuntimeFamily],
) -> dict[str, Any]:
    """Populate first-party supplemental brands from audited _06 mapping rows.

    The parent price item is a SEARCH/GROUPING REFERENCE ONLY. The source row
    does not certify a branded price, YJ code, receipt code, or manufacturer role.
    The source listed company is preserved verbatim and never conflated with
    the legal manufacturer/marketing authorization holder.
    """
    audit = bundle.reports.human_audit or {}
    status = audit.get("status", "not_provided")
    result = {
        "status": "skipped_audit_not_passed",
        "human_audit_status": status,
        "audited_target_count": 0,
        "audited_source_row_count": 0,
        "supplemental_brands_added": 0,
        "supplemental_family_count": 0,
        "price_inferences": 0,
        "original_products_modified": 0,
        "source_files": [],
        "price_policy": "no_individual_price_inferred",
    }
    # Importantly, an unaudited month is not accidentally represented as a
    # completed audit. --require-human-audit-passed remains the release gate.
    if status != "passed":
        return result
    if audit.get("all_decisions_ok") is not True:
        raise ValueError("supplemental brands: passed audit has non-OK decisions")

    source_maps = [
        row for row in bundle.addon_exclusion_maps
        if row.mapping_rule in HUMAN_AUDIT_MAPPING_RULES
    ]
    snapshot, fingerprint = build_human_audit_mapping_snapshot(bundle.addon_exclusion_maps)
    if fingerprint != audit.get("current_mapping_set_sha256"):
        raise ValueError("supplemental brands: audit fingerprint mismatch")
    if len(source_maps) != audit.get("current_mapping_count"):
        raise ValueError("supplemental brands: audit mapping count mismatch")
    if len(snapshot) != len(source_maps):
        raise ValueError("supplemental brands: snapshot length mismatch")

    decisions = audit.get("decisions", [])
    decisions_by_target = {d["price_item_id"]: d for d in decisions}
    if len(decisions_by_target) != len(decisions):
        raise ValueError("supplemental brands: duplicate audited target")
    if len(decisions_by_target) != audit.get("current_target_price_item_count"):
        raise ValueError("supplemental brands: audited target count mismatch")
    if any(d.get("decision") != "OK" for d in decisions):
        raise ValueError("supplemental brands: not all decisions are OK")
    if {m.price_item_id for m in source_maps} != set(decisions_by_target):
        raise ValueError("supplemental brands: target set mismatch")

    item_by_id = {x.addon_exclusion_item_id: x for x in bundle.addon_exclusion_items}
    price_by_id = {x.price_item_id: x for x in bundle.price_items}
    family_by_id = {x.id: x for x in families}
    if len(item_by_id) != len(bundle.addon_exclusion_items):
        raise ValueError("supplemental brands: duplicated source IDs")
    if len(price_by_id) != len(bundle.price_items):
        raise ValueError("supplemental brands: duplicated parent price IDs")
    if len(family_by_id) != len(families):
        raise ValueError("supplemental brands: duplicated family IDs")

    family_for_price: dict[str, str] = {}
    for group in bundle.display_families:
        for pid in group.price_item_ids:
            if pid in family_for_price:
                raise ValueError("supplemental brands: price in multiple families: " + pid)
            family_for_price[pid] = group.display_family_id

    items_seen: set[str] = set()
    maps_seen: set[str] = set()
    per_target: dict[str, list[AddonExclusionMap]] = {}
    additions: dict[str, list[dict[str, Any]]] = {}
    source_files: set[str] = set()
    for mapping in source_maps:
        pid = mapping.price_item_id
        sid = mapping.addon_exclusion_item_id
        mid = mapping.addon_exclusion_map_id
        if mapping.mapping_status != "matched" or not pid:
            raise ValueError("supplemental brands: mapping not matched: " + mid)
        if sid in items_seen or mid in maps_seen:
            raise ValueError("supplemental brands: duplicated mapped source: " + sid)
        items_seen.add(sid)
        maps_seen.add(mid)
        item = item_by_id.get(sid)
        parent = price_by_id.get(pid)
        if item is None or parent is None:
            raise ValueError("supplemental brands: unmapped source or parent: " + mid)
        if mid not in item.mapping_ids:
            raise ValueError("supplemental brands: item/map back-reference mismatch: " + mid)
        if item.source_row is None:
            raise ValueError("supplemental brands: source file/row missing: " + sid)
        source_files.add(item.source_row.source_file)
        if item.source_row.source_file not in bundle.meta.source_files:
            raise ValueError("supplemental brands: unexpected source file: " + sid)
        for key in ("ingredient_normalized", "spec_normalized", "category_normalized"):
            if getattr(item, key) != getattr(parent, key):
                raise ValueError("supplemental brands: " + key + " mismatch: " + sid)
        fid = family_for_price.get(pid)
        if fid not in family_by_id:
            raise ValueError("supplemental brands: missing display family: " + pid)
        per_target.setdefault(pid, []).append(mapping)
        additions.setdefault(fid, []).append({
            "id": "supplemental:" + sid,
            "name": item.name,
            "manufacturer": item.manufacturer,
            "manufacturer_role": "source_listed",
            "spec": item.spec,
            "price_item_id": pid,
            "price": None,
            "yj_code": None,
            "receipt_code": None,
            "mapping_id": mid,
            "mapping_rule": mapping.mapping_rule,
            "mapping_confidence": mapping.mapping_confidence,
            "source_kind": "addon_exclusion_06",
            "source_file": item.source_row.source_file,
            "source_row_number": item.source_row.excel_row_number,
            "is_audited": True,
            "excluded_from_addon": True,
        })

    for pid, decision in decisions_by_target.items():
        actual = per_target.get(pid, [])
        if len(actual) != decision.get("source_row_count"):
            raise ValueError("supplemental brands: audit row count differs: " + pid)
        if sorted({m.mapping_rule for m in actual}) != sorted(decision.get("mapping_rules", [])):
            raise ValueError("supplemental brands: mapping rule differs: " + pid)

    for fid, entries in additions.items():
        family = family_by_id[fid]
        if family.supplemental_brands:
            raise ValueError("supplemental brands: runtime already populated: " + fid)
        entries.sort(key=lambda e: (e["source_row_number"], e["id"]))
        family.supplemental_brands = entries
        tokens = " ".join(e["name"] + " " + e["manufacturer"] for e in entries)
        family.search_text = (family.search_text.rstrip() + " " + tokens).strip()

    added = sum(len(v) for v in additions.values())
    if added != len(source_maps):
        raise ValueError("supplemental brands: missing added rows")
    result.update({
        "status": "passed",
        "audited_target_count": len(decisions_by_target),
        "audited_source_row_count": len(source_maps),
        "supplemental_brands_added": added,
        "supplemental_family_count": len(additions),
        "audit_id": audit.get("audit_id"),
        "mapping_set_sha256": fingerprint,
        "source_files": sorted(source_files),
    })
    return result

def build_app_runtime(bundle: MasterBundle) -> tuple[AppRuntimeBundle, dict[str, Any]]:
    """
    MasterBundle から SwiftUI 実行時専用の軽量JSON構造を生成する。

    方針:
      - UI grouping の正本は bundle.display_families。
      - Swift側で table join をしない。各 family に products[] を埋め込む。
      - display_name の 【般】 は削除しない。
      - generic family が公式か fallback かは display_name_source / status で保持する。
      - 監査情報、source manifest、mapping根拠、receipt code等は runtime へ持ち込まない。
    """
    price_map = {x.price_item_id: x for x in bundle.price_items}
    brand_map = {x.brand_item_id: x for x in bundle.brand_items}
    flag_index = _runtime_flag_index(bundle)

    families: list[AppRuntimeFamily] = []
    basic_status_counts = {"yes": 0, "no": 0, "unknown": 0}
    family_status_counts: dict[str, int] = {}
    badge_counts: dict[str, int] = {}
    empty_manufacturer_count = 0
    missing_ref_errors: list[str] = []
    price_order_violation_count = 0
    product_occurrences: dict[str, int] = {}

    for display_family in bundle.display_families:
        products: list[AppRuntimeProduct] = []
        previous_price: Optional[Decimal] = None

        for brand_id in display_family.brand_item_ids:
            brand = brand_map.get(brand_id)
            if brand is None:
                missing_ref_errors.append(
                    f"display_family {display_family.display_family_id} -> missing brand {brand_id}"
                )
                continue

            price_item = price_map.get(brand.price_item_id)
            if price_item is None:
                missing_ref_errors.append(
                    f"brand {brand_id} -> missing price_item {brand.price_item_id}"
                )
                continue

            combined_flags = (
                flag_index.get(("price_item", price_item.price_item_id), [])
                + flag_index.get(("brand_item", brand.brand_item_id), [])
            )

            is_originator = _runtime_flag_true(combined_flags, "is_originator_designated")
            is_generic = _runtime_flag_true(combined_flags, "is_generic_designated")
            has_generic = _runtime_flag_true(combined_flags, "has_generic_equivalent")
            generic_marker = _runtime_flag_string(combined_flags, "generic_price_marker")
            is_jp = _runtime_flag_true(combined_flags, "mark_jp")
            is_narcotic = _runtime_flag_true(combined_flags, "mark_narcotic")
            is_transitional = _runtime_flag_true(combined_flags, "is_transitional")
            excluded_from_addon = _runtime_flag_true(combined_flags, "excluded_from_addon")
            other_marks = _runtime_flag_string_list(combined_flags, "mark_other")
            basic_status = _runtime_basic_medicine_status(price_item, combined_flags)

            badges = _runtime_badges(
                generic_price_marker=generic_marker,
                is_jp=is_jp,
                is_narcotic=is_narcotic,
                basic_medicine_status=basic_status,
                is_transitional=is_transitional,
                is_originator_designated=is_originator,
                is_generic_designated=is_generic,
                has_generic_equivalent=has_generic,
                excluded_from_addon=excluded_from_addon,
                other_marks=other_marks,
            )

            product = AppRuntimeProduct(
                id=brand.brand_item_id,
                name=brand.display_name or brand.name,
                manufacturer=brand.manufacturer,
                spec=price_item.spec,
                price=price_item.price,
                currency=price_item.currency,
                is_originator_designated=is_originator,
                is_generic_designated=is_generic,
                has_generic_equivalent=has_generic,
                generic_price_marker=generic_marker,
                is_jp=is_jp,
                is_narcotic=is_narcotic,
                basic_medicine_status=basic_status,
                is_transitional=is_transitional,
                transitional_deadline=price_item.transitional_deadline_text,
                excluded_from_addon=excluded_from_addon,
                other_marks=other_marks,
                badges=badges,
                remarks=price_item.remarks_text,
            )
            products.append(product)

            basic_status_counts[basic_status] = basic_status_counts.get(basic_status, 0) + 1
            if not brand.manufacturer:
                empty_manufacturer_count += 1
            for badge in badges:
                badge_counts[badge] = badge_counts.get(badge, 0) + 1
            product_occurrences[brand.brand_item_id] = product_occurrences.get(brand.brand_item_id, 0) + 1

            # DisplayFamily.brand_item_ids は既に薬価降順のはず。runtimeでも崩れていないか確認する。
            current_price: Optional[Decimal] = None
            if price_item.price is not None:
                try:
                    current_price = Decimal(str(price_item.price))
                except Exception:
                    current_price = None
            if previous_price is not None and current_price is not None and current_price > previous_price:
                price_order_violation_count += 1
            if current_price is not None:
                previous_price = current_price

        is_official = bool(
            display_family.generic_family_id
            and display_family.display_name_source == "official_generic_family"
        )
        family_status_counts[display_family.generic_family_status] = (
            family_status_counts.get(display_family.generic_family_status, 0) + 1
        )

        families.append(
            AppRuntimeFamily(
                id=display_family.display_family_id,
                display_name=display_family.display_name,  # 【般】を保持
                display_name_source=display_family.display_name_source,
                generic_family_status=display_family.generic_family_status,
                is_official_generic_family=is_official,
                category=display_family.category,
                ingredient=display_family.ingredient,
                specs=list(display_family.specs),
                products=products,
                search_text=display_family.search_text,
            )
        )

    if missing_ref_errors:
        raise ValueError(
            "app_runtime relation build failed: " + " | ".join(missing_ref_errors[:20])
        )

    family_ids = [x.id for x in families]
    duplicate_family_ids = _duplicate_values(family_ids)
    duplicate_product_across_families = sorted(
        product_id for product_id, count in product_occurrences.items() if count > 1
    )

    if duplicate_family_ids:
        raise ValueError(f"app_runtime duplicate family ids: {duplicate_family_ids[:20]}")

    product_count = sum(len(x.products) for x in families)
    supplemental_report = attach_audited_addon_brands(bundle, families)
    runtime = AppRuntimeBundle(
        meta=AppRuntimeMeta(
            schema_version=APP_RUNTIME_SCHEMA_VERSION,
            generated_at=bundle.meta.generated_at,
            generator=GENERATOR_NAME,
            converter_version=CONVERTER_VERSION,
            source_master_schema_version=bundle.meta.schema_version,
            source_build_id=bundle.meta.build_id,
            family_count=len(families),
            product_count=product_count,
            supplemental_status=supplemental_report["status"],
            supplemental_brand_count=supplemental_report["supplemental_brands_added"],
            supplemental_family_count=supplemental_report["supplemental_family_count"],
            supplemental_audit_id=supplemental_report.get("audit_id"),
            supplemental_mapping_set_sha256=supplemental_report.get("mapping_set_sha256"),
            supplemental_source_files=supplemental_report["source_files"],
        ),
        families=families,
    )

    compact_bytes = len(
        json.dumps(
            clean_json_value(asdict(runtime)),
            ensure_ascii=False,
            separators=(",", ":"),
            allow_nan=False,
        ).encode("utf-8")
    )

    report = {
        "runtime_schema_version": APP_RUNTIME_SCHEMA_VERSION,
        "family_rows": len(families),
        "product_rows": product_count,
        "supplemental_brands": supplemental_report,
        "official_family_rows": sum(1 for x in families if x.is_official_generic_family),
        "fallback_family_rows": sum(1 for x in families if not x.is_official_generic_family),
        "family_status_counts": family_status_counts,
        "basic_medicine_status_counts": basic_status_counts,
        "badge_counts": badge_counts,
        "empty_manufacturer_rows": empty_manufacturer_count,
        "price_order_violation_count": price_order_violation_count,
        "duplicate_product_ids_across_families_count": len(duplicate_product_across_families),
        "duplicate_product_ids_across_families_samples": duplicate_product_across_families[:30],
        "compact_json_bytes_estimate": compact_bytes,
        "compact_json_megabytes_estimate": round(compact_bytes / (1024 * 1024), 3),
        "policy": (
            "app_runtime is a denormalized SwiftUI runtime artifact. DisplayFamily is the UI grouping source; "
            "products are embedded in existing brand sort order. 【般】 is preserved. "
            "Basic medicine status is tri-state yes/no/unknown so unresolved ambiguous joins are not coerced to false."
        ),
    }

    return runtime, report



def validate_app_runtime(runtime: AppRuntimeBundle, bundle: MasterBundle, report: dict[str, Any]) -> None:
    """Fail closed for structural corruption; does not infer unreviewed medical equivalence."""
    required = len(bundle.brand_items)
    found = report["product_rows"]
    failures = []
    if found != required:
        failures.append(f"product count {found} != brand count {required}")
    if report["family_rows"] != len(bundle.display_families):
        failures.append("display family count mismatch")
    if report["duplicate_product_ids_across_families_count"]:
        failures.append("duplicate brand product across runtime families")
    if report["price_order_violation_count"]:
        failures.append("prices out of descending order")
    if not runtime.families:
        failures.append("empty runtime families")
    supplemental = report.get("supplemental_brands", {})
    actual_supplemental = sum(len(f.supplemental_brands) for f in runtime.families)
    if runtime.meta.supplemental_brand_count != actual_supplemental:
        failures.append("supplemental count/meta mismatch")
    if actual_supplemental != supplemental.get("supplemental_brands_added", 0):
        failures.append("supplemental count/report mismatch")
    if bundle.reports.human_audit.get("status") == "passed":
        if actual_supplemental != bundle.reports.human_audit.get("current_mapping_count"):
            failures.append("passed human audit but supplemental rows missing")
    if failures:
        raise ValueError("app_runtime validation failed: " + "; ".join(failures))

# =========================================================
# Writer
# =========================================================

def write_json_safe(data: Any, out_path: Path) -> None:
    clean_data = clean_json_value(data)
    # json.dump(indent=2) emits many small writes on 80MB bundles.
    # Serialize in memory and make one buffered write for faster monthly refresh.
    out_path.write_text(
        json.dumps(clean_data, ensure_ascii=False, indent=2, allow_nan=False),
        encoding="utf-8",
    )

def write_master_bundle_json(bundle: MasterBundle, out_path: Path) -> None:
    write_json_safe(asdict(bundle), out_path)

def write_table_json(records: list[Any], out_path: Path) -> None:
    write_json_safe([asdict(x) for x in records], out_path)

def write_report_json(report: dict[str, Any], out_path: Path) -> None:
    write_json_safe(report, out_path)

def write_bundle_outputs(
    bundle: MasterBundle,
    output_dir: Path,
    bundle_only: bool = False,
    app_runtime: Optional[AppRuntimeBundle] = None,
) -> None:
    """Serialize dataclasses once. Separate table writes reuse the converted tree.

    v7.1.0 converted millions of fields repeatedly when writing each table, and
    json.dump generated many tiny writes. This is expensive for monthly releases.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    document = clean_json_value(asdict(bundle))

    def write_prepared(name: str, obj: Any, *, pretty: bool = False) -> None:
        path = output_dir / name
        temp = path.with_name(path.name + ".tmp")
        payload = json.dumps(
            obj, ensure_ascii=False, allow_nan=False,
            indent=2 if pretty else None,
            separators=None if pretty else (",", ":"),
        )
        temp.write_text(payload, encoding="utf-8")
        temp.replace(path)

    write_prepared("master_bundle.json", document, pretty=True)
    write_prepared("human_audit.json", document["reports"]["human_audit"], pretty=True)
    write_prepared("join_report.json", document["reports"]["join_report"], pretty=True)
    # Runtime is a compact, standalone mobile artifact in normal and --bundle-only modes.
    if app_runtime is not None:
        write_prepared("app_runtime.json", clean_json_value(asdict(app_runtime)))
    if not bundle_only:
        sections = [
            "price_items", "brand_items", "receipt_code_maps", "generic_name_maps",
            "generic_master_items", "bio_generic_master_items", "generic_master_deleted_items",
            "generic_family_registry", "price_families", "family_memberships",
            "display_families", "flags", "addon_exclusion_items", "addon_exclusion_maps",
        ]
        for label in sections:
            write_prepared(label + ".json", document[label])

# =========================================================
# CLI
# =========================================================

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="MHLW Excel -> JSON converter")
    parser.add_argument("--input-dir", type=Path, default=Path("."), help="Excelファイルのあるディレクトリ")
    parser.add_argument("--output-dir", type=Path, default=Path("output"), help="出力ディレクトリ")
    parser.add_argument("--manual-aliases", type=Path, default=None, help="manual_aliases.json のパス")
    parser.add_argument("--bundle-only", action="store_true", help="master_bundle.json、app_runtime.jsonと監査レポートのみ出力（高速）")
    parser.add_argument("--require-human-audit-passed", action="store_true", help="human_audit.status=passed以外は失敗させる（リリース用）")
    parser.add_argument("--config", type=Path, default=None, help="入力ファイル名設定JSONのパス。未指定なら2026-12-04系のファイル名を内蔵設定で使用")
    parser.add_argument(
        "--dosage-form-dictionary",
        type=Path,
        default=None,
        help="V7構造化剤形辞書JSON。未指定なら内蔵辞書を使用",
    )
    parser.add_argument(
        "--human-audit",
        type=Path,
        default=None,
        help="統一名マッピングの人間目視監査JSON。未指定なら内蔵監査を使用",
    )
    return parser.parse_args()

def ensure_input_files(input_dir: Path, file_config: InputFileConfig) -> None:
    required = list(file_config.base_files) + [file_config.aux05_file, file_config.kiso_file]
    if file_config.addon_exclusion_file:
        required.append(file_config.addon_exclusion_file)
    for name in [
        file_config.generic_master_file,
        file_config.bio_generic_master_file,
        file_config.generic_master_deleted_file,
    ]:
        if name:
            required.append(name)
    missing = [name for name in required if not (input_dir / name).exists()]
    if missing:
        raise FileNotFoundError(
            "必要ファイルが見つかりません:\n" + "\n".join(f" - {name}" for name in missing)
        )

# =========================================================
# Runner
# =========================================================

def run_converter(args: argparse.Namespace) -> None:
    print(f"{GENERATOR_NAME} version={CONVERTER_VERSION} schema={SCHEMA_VERSION} build={BUILD_ID}", flush=True)
    print("[1/8] config / input check", flush=True)
    file_config = load_input_file_config(args.config)
    if args.config is None:
        # Finderの重複DL名(1)にも対応。Excelの実名は変更しない。
        for i, fname in enumerate(file_config.base_files):
            if fname == "tp20260401-01_04.xlsx" and not (args.input_dir / fname).exists():
                alt = "tp20260401-01_04(1).xlsx"
                if (args.input_dir / alt).exists():
                    file_config.base_files[i] = alt
        if not (args.input_dir / file_config.kiso_file).exists():
            alt = "tp2026_kiso(1).xlsx"
            if (args.input_dir / alt).exists():
                file_config.kiso_file = alt
    ensure_input_files(args.input_dir, file_config)

    print("[2/8] loading Excel sources", flush=True)
    loaded = load_all_sources(
        input_dir=args.input_dir,
        manual_aliases_path=args.manual_aliases,
        file_config=file_config,
    )

    print("[3/8] merging source tables", flush=True)
    merged_df, join_report = merge_source_tables(loaded)

    print("[4/8] structured dosage-form assignment", flush=True)
    dosage_dictionary, dosage_dictionary_meta = load_dosage_form_dictionary(args.dosage_form_dictionary)
    merged_df, dosage_form_report = add_structured_dosage_form_fields(
        merged_df, dosage_dictionary, dosage_dictionary_meta
    )
    join_report = dict(join_report)
    join_report["dosage_form_v7_parallel_report"] = dosage_form_report

    print("[5/8] building bundle / generic family registry / UI family layers", flush=True)
    bundle = build_master_bundle_from_merged(
        merged_df=merged_df,
        addon_exclusion_df=loaded.get("addon_exclusion", pd.DataFrame()),
        source_files=loaded["source_files"],
        join_report=join_report,
    )
    attach_generic_master_registry_to_bundle(
        bundle,
        generic_df=loaded.get("generic_master", pd.DataFrame()),
        bio_df=loaded.get("bio_generic_master", pd.DataFrame()),
        deleted_df=loaded.get("generic_master_deleted", pd.DataFrame()),
        exception_mappings=loaded.get("generic_exception_mappings", pd.DataFrame()),
    )

    print("[6/8] validating relations / human audit", flush=True)
    # registry 追加後の新規テーブル・参照も含めて再検証する。
    bundle.reports.join_report["bundle_validation"] = validate_bundle(bundle)
    attach_human_audit_report(bundle, args.human_audit)
    if args.require_human_audit_passed and bundle.reports.human_audit.get("status") != "passed":
        raise ValueError(
            "release gate: human audit is not passed: "
            + str(bundle.reports.human_audit.get("status"))
        )

    print("[7/8] building / validating compact app_runtime.json", flush=True)
    app_runtime, runtime_report = build_app_runtime(bundle)
    validate_app_runtime(app_runtime, bundle, runtime_report)
    bundle.reports.join_report["app_runtime_report"] = runtime_report

    print("[8/8] writing JSON outputs", flush=True)
    write_bundle_outputs(
        bundle, args.output_dir,
        bundle_only=args.bundle_only, app_runtime=app_runtime,
    )

    print("done", flush=True)
    print(json.dumps(clean_json_value(bundle.reports.join_report), ensure_ascii=False, indent=2, allow_nan=False))

def main() -> int:
    args = parse_args()

    try:
        run_converter(args)
        return 0
    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        return 1

if __name__ == "__main__":
    raise SystemExit(main())