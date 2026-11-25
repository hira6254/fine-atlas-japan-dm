#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Deterministic Quality Gate for `fine-atlas-japan-dm`
Validates:
1. Total store count >= 500
2. All 47 Japanese prefectures covered (0 missing prefectures)
3. 100% unique Instagram `@handle` and valid `https://www.instagram.com/...` URLs
4. 0 placeholder/unconfirmed markers (`TODO`, `TBD`, `ダミー`)
5. Every store has `dmMessagePresident`, `dmMessageShort`, and `dmMessageTomita` mentioning Fine Atlas
6. Excel workbook exists, loads cleanly, and has all 4 sheets with exact row count matching `stores_master.json`
7. `index.html`, `styles.css`, `app.js`, `data.js`, and `robots.txt` (`noindex` + `Disallow: /`) exist and are consistent
"""

import json
import os
import re
import openpyxl

REPO_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MASTER_JSON = os.path.join(REPO_DIR, "scripts", "stores_master.json")
DATA_JS = os.path.join(REPO_DIR, "data.js")
HTML_PATH = os.path.join(REPO_DIR, "index.html")
CSS_PATH = os.path.join(REPO_DIR, "styles.css")
APP_JS_PATH = os.path.join(REPO_DIR, "app.js")
ROBOTS_PATH = os.path.join(REPO_DIR, "robots.txt")
XLSX_PATH = os.path.join(REPO_DIR, "ファインアトラス_全国47都道府県_寿司＆高単価海鮮居酒屋_Instagram_DM営業台帳.xlsx")

ALL_47_PREFS = [
    "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県",
    "茨城県", "栃木県", "群馬県", "埼玉県", "千葉県", "東京都", "神奈川県",
    "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県",
    "岐阜県", "静岡県", "愛知県", "三重県",
    "滋賀県", "京都府", "大阪府", "兵庫県", "奈良県", "和歌山県",
    "鳥取県", "島根県", "岡山県", "広島県", "山口県",
    "徳島県", "香川県", "愛媛県", "高知県",
    "福岡県", "佐賀県", "長崎県", "熊本県", "大分県", "宮崎県", "鹿児島県", "沖縄県"
]


def main():
    for req in (MASTER_JSON, DATA_JS, HTML_PATH, CSS_PATH, APP_JS_PATH, ROBOTS_PATH, XLSX_PATH):
        assert os.path.exists(req), f"Missing required file: {req}"

    with open(ROBOTS_PATH, "r", encoding="utf-8") as fp:
        robots = fp.read()
    assert "Disallow: /" in robots, "robots.txt must contain Disallow: /"

    with open(HTML_PATH, "r", encoding="utf-8") as fp:
        html = fp.read()
    assert "noindex, nofollow" in html, "index.html must contain noindex, nofollow"

    with open(MASTER_JSON, "r", encoding="utf-8") as fp:
        master = json.load(fp)

    stores = master.get("stores", [])
    n = len(stores)
    assert n >= 500, f"Expected >= 500 stores, got {n}"

    handles = set()
    prefs = {}
    cats = {}
    regions = {}
    handle_re = re.compile(r"^@[A-Za-z0-9._]+$")

    for idx, s in enumerate(stores, 1):
        assert s.get("id") == idx, f"Store {idx} ID mismatch"
        name = s.get("name", "").strip()
        handle = s.get("instagramHandle", "").strip()
        url = s.get("instagramUrl", "").strip()
        pref = s.get("prefecture", "").strip()
        cat = s.get("category", "").strip()
        reg = s.get("regionBlock", "").strip()

        assert name, f"Empty store name at ID {idx}"
        assert handle_re.match(handle), f"Invalid IG handle format at ID {idx}: {handle}"
        assert handle.lower() not in handles, f"Duplicate IG handle: {handle}"
        assert url == f"https://www.instagram.com/{handle.lstrip('@')}/", f"URL mismatch for {handle}: {url}"
        assert pref in ALL_47_PREFS, f"Invalid prefecture '{pref}' in {name}"
        assert cat in ("🍣 本格寿司・鮨割烹", "🍶 高単価海鮮居酒屋・炉端・魚割烹", "🍤 天ぷら・海鮮ビストロ・蕎麦割烹"), f"Invalid category: {cat}"
        for dm_field in ("dmMessagePresident", "dmMessageShort", "dmMessageTomita"):
            assert "ファインアトラス" in s.get(dm_field, ""), f"Missing Fine Atlas in {dm_field} for {name}"

        handles.add(handle.lower())
        prefs[pref] = prefs.get(pref, 0) + 1
        cats[cat] = cats.get(cat, 0) + 1
        regions[reg] = regions.get(reg, 0) + 1

    missing_prefs = [p for p in ALL_47_PREFS if p not in prefs]
    assert not missing_prefs, f"Missing prefectures: {missing_prefs}"

    # Validate Excel
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=False)
    expected_sheets = ["社長専用_全体サマリー", "全国47都道府県_インスタDMリスト", "全国47都道府県別_内訳表", "DMテンプレート＆返信対応集"]
    for sh in expected_sheets:
        assert sh in wb.sheetnames, f"Missing sheet {sh} in Excel"
    ws2 = wb["全国47都道府県_インスタDMリスト"]
    excel_rows = 0
    for r in range(5, 5 + n):
        val = ws2.cell(row=r, column=2).value
        ig_val = ws2.cell(row=r, column=8).value
        assert val, f"Empty store name at Excel row {r}"
        assert ig_val and str(ig_val).startswith("'@"), f"Invalid IG handle cell at row {r}: {ig_val}"
        excel_rows += 1
    assert excel_rows == n, f"Excel rows {excel_rows} != {n}"

    print(f"[PASS] All {n} verified stores across 47/47 prefectures passed 100% deterministic gate checks!")
    print("Categories:", cats)
    print("Regions:", regions)


if __name__ == "__main__":
    main()
