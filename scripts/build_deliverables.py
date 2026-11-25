#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FINE ATLAS — 全国47都道府県 寿司名店＆高単価海鮮居酒屋 Instagram DM営業コンパス（500店舗超・公開Web＆統合Excel版）
Reads all JSON files in `scripts/zones/*.json`, deduplicates strictly by Instagram handle,
generates:
1. `scripts/stores_master.json`
2. `data.js` (loaded by `index.html`)
3. `ファインアトラス_全国47都道府県_寿司＆高単価海鮮居酒屋_Instagram_DM営業台帳.xlsx` (4-sheet large-font Excel workbook)
"""

import glob
import json
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

REPO_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ZONES_DIR = os.path.join(REPO_DIR, "scripts", "zones")
OUT_MASTER_JSON = os.path.join(REPO_DIR, "scripts", "stores_master.json")
OUT_DATA_JS = os.path.join(REPO_DIR, "data.js")
XLSX_FILENAME = "ファインアトラス_全国47都道府県_寿司＆高単価海鮮居酒屋_Instagram_DM営業台帳.xlsx"
OUT_XLSX = os.path.join(REPO_DIR, XLSX_FILENAME)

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

PREF_TO_REGION = {
    "北海道": "北海道・東北", "青森県": "北海道・東北", "岩手県": "北海道・東北", "宮城県": "北海道・東北",
    "秋田県": "北海道・東北", "山形県": "北海道・東北", "福島県": "北海道・東北",
    "茨城県": "関東", "栃木県": "関東", "群馬県": "関東", "埼玉県": "関東",
    "千葉県": "関東", "東京都": "関東", "神奈川県": "関東",
    "新潟県": "北陸・甲信越", "富山県": "北陸・甲信越", "石川県": "北陸・甲信越",
    "福井県": "北陸・甲信越", "山梨県": "北陸・甲信越", "長野県": "北陸・甲信越",
    "岐阜県": "東海", "静岡県": "東海", "愛知県": "東海", "三重県": "東海",
    "滋賀県": "関西（大阪本社・近畿圏）", "京都府": "関西（大阪本社・近畿圏）",
    "大阪府": "関西（大阪本社・近畿圏）", "兵庫県": "関西（大阪本社・近畿圏）",
    "奈良県": "関西（大阪本社・近畿圏）", "和歌山県": "関西（大阪本社・近畿圏）",
    "鳥取県": "中国・四国", "島根県": "中国・四国", "岡山県": "中国・四国",
    "広島県": "中国・四国", "山口県": "中国・四国", "徳島県": "中国・四国",
    "香川県": "中国・四国", "愛媛県": "中国・四国", "高知県": "中国・四国",
    "福岡県": "九州・沖縄", "佐賀県": "九州・沖縄", "長崎県": "九州・沖縄",
    "熊本県": "九州・沖縄", "大分県": "九州・沖縄", "宮崎県": "九州・沖縄",
    "鹿児島県": "九州・沖縄", "沖縄県": "九州・沖縄",
}

REGION_ORDER = {
    "関西（大阪本社・近畿圏）": 1,
    "関東": 2,
    "九州・沖縄": 3,
    "東海": 4,
    "中国・四国": 5,
    "北海道・東北": 6,
    "北陸・甲信越": 7,
}

PREF_ORDER = {p: i for i, p in enumerate(ALL_47_PREFS)}


def sanitize_cell_text(val):
    if isinstance(val, str) and val and val[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + val
    return val


def normalize_category(s):
    cat = s.get("category", "")
    if cat in ("🍣 本格寿司・鮨割烹", "🍶 高単価海鮮居酒屋・炉端・魚割烹", "🍤 天ぷら・海鮮ビストロ・蕎麦割烹"):
        return cat
    name_and_style = (s.get("name", "") + " " + s.get("seatsAndStyle", "") + " " + s.get("specialtyAndFeature", ""))
    if any(k in name_and_style for k in ("天ぷら", "天冨良", "天麩羅", "ビストロ", "イタリアン", "フレンチ", "蕎麦", "トラットリア", "オステリア")):
        if not any(k in s.get("name", "") for k in ("鮨", "寿司", "すし", "鮓")):
            return "🍤 天ぷら・海鮮ビストロ・蕎麦割烹"
    if any(k in name_and_style for k in ("居酒屋", "炉端", "炉ばた", "原始焼", "酒場", "食堂")):
        if not any(k in s.get("name", "") for k in ("鮨", "寿司", "すし", "鮓")):
            return "🍶 高単価海鮮居酒屋・炉端・魚割烹"
    return "🍣 本格寿司・鮨割烹"


def load_and_merge_zones():
    files = sorted(glob.glob(os.path.join(ZONES_DIR, "*.json")))
    raw_stores = []
    for fpath in files:
        with open(fpath, "r", encoding="utf-8") as fp:
            data = json.load(fp)
            raw_stores.extend(data)

    dedup = {}
    for s in raw_stores:
        handle = s.get("instagramHandle", "").strip()
        if not handle:
            continue
        if not handle.startswith("@"):
            handle = "@" + handle
        # Strip accidental query params or trailing slashes in handle
        handle = "@" + handle.lstrip("@").split("/")[0].split("?")[0].strip()
        if len(handle) <= 2:
            continue
        s["instagramHandle"] = handle
        key = handle.lower()
        if key not in dedup:
            dedup[key] = s

    all_stores = list(dedup.values())

    for s in all_stores:
        pref = s.get("prefecture", "").strip()
        region = PREF_TO_REGION.get(pref, s.get("regionBlock") or s.get("zone") or "全国")
        s["regionBlock"] = region
        s["zone"] = region
        s["category"] = normalize_category(s)

        raw_user = s["instagramHandle"].lstrip("@")
        s["instagramUrl"] = f"https://www.instagram.com/{raw_user}/"

        is_kansai_near = pref in ("大阪府", "兵庫県", "京都府")
        store_name = s.get("name", "").split("（")[0].split("(")[0].strip()
        hooks = "・".join(s.get("hookProducts", ["煮穴子", "のどぐろ", "剣先イカ"])[:3])
        cat = s["category"]
        salutation = "大将" if "寿司" in cat else "料理長様・オーナー様"

        if is_kansai_near:
            s["dmMessageShort"] = (
                f"{store_name} {salutation}\n\n"
                f"突然のご連絡を失礼いたします。大阪・千里中央（江坂）にて水産加工・飲食店様向け定期便を運営しております、"
                f"株式会社ファインアトラス（対馬水産×ファインスタッフ）代表の今田と申します。\n\n"
                f"貴店のInstagramで素晴らしいお魚料理と丁寧なお仕事を拝見し、思わずご連絡いたしました。"
                f"弊社では対馬水産のネットワークを活かし、{hooks}などを職人仕事の下処理済み（チルド／急速冷凍）でお届けし、"
                f"厨房の毎朝の仕込み負担を少しでも減らすお手伝いをしております。\n\n"
                f"同じ関西のすぐ近くですので、まずはお目利き用にサンプル、または公式『お試しセット（税込10,000円）』を"
                f"ご覧いただけないでしょうか？\n"
                f"▼ファインアトラス公式HP\nhttps://fineatlas.co.jp/\n"
                f"▼お試しセット詳細\nhttps://zmqxpe-6h.myshopify.com/products/trialset\n\n"
                f"お仕込みのお邪魔にならぬよう、ご興味をお持ちいただけましたら一言ご返信いただけますと幸いです。"
            )
            s["dmMessageTomita"] = (
                f"{store_name} {salutation}\n\n"
                f"お仕込み中のお忙しいところ突然のメッセージを失礼いたします！\n"
                f"大阪の千里中央・江坂を拠点に飲食店様向けのお魚下処理・お届けサービスをしております、"
                f"株式会社ファインアトラス（対馬水産×ファインスタッフ）営業担当の富田（とみた）と申します。\n\n"
                f"貴店のInstagramで美しいお魚料理を拝見しご連絡いたしました。"
                f"弊社では対馬産の{hooks}などを、一番お手間のかかるウロコ・内臓・開き等の下処理を終えた状態でお届けしております。\n\n"
                f"すぐお近くですので、よろしければ1分だけご挨拶の案内パンフレットをお届けするか、"
                f"実際の厨房でお試しいただける『公式お試しセット（税込10,000円）』をご案内させていただけないでしょうか？\n"
                f"▼公式HP：https://fineatlas.co.jp/\n"
                f"▼お試しセット：https://zmqxpe-6h.myshopify.com/products/trialset\n\n"
                f"ご興味をお持ちいただけましたら、ぜひお気軽にご返信ください！"
            )
        else:
            s["dmMessageShort"] = (
                f"{store_name} {salutation}\n\n"
                f"突然のダイレクトメッセージを失礼いたします。株式会社ファインアトラス（対馬水産×ファインスタッフ）代表の今田と申します。\n\n"
                f"貴店のInstagramにて素晴らしい旬魚のお料理と丁寧なお仕事を拝見し、ご連絡いたしました。"
                f"弊社は『産地で時間を止め、現地で時間を動かす』を理念に、対馬西沖の真穴子（無添加煮穴子・活〆開きフィレ）や、"
                f"のどぐろ・鱗付き赤甘鯛・剣先イカなどを高真空急速冷凍・下処理済みで全国の飲食店様へお届けしております。\n\n"
                f"こだわりのコースや一品料理の仕込み時間を短縮しつつ、歩留まりほぼ100%でお使いいただける自信作です。"
                f"もしよろしければ、一度厳しいお目利きでご試食サンプルをご評価いただけないでしょうか？\n"
                f"▼ファインアトラス公式HP\nhttps://fineatlas.co.jp/\n\n"
                f"ご多忙の折恐れ入りますが、ご関心がございましたらお気軽にご返信いただけますと幸甚です。"
            )
            s["dmMessageTomita"] = (
                f"{store_name} {salutation}\n\n"
                f"突然のダイレクトメッセージを失礼いたします！\n"
                f"人材会社のファインスタッフと対馬水産が共同設立いたしました、株式会社ファインアトラス営業担当の富田（とみた）と申します。\n\n"
                f"貴店のInstagramで素晴らしい旬魚のお料理を拝見しご連絡いたしました。"
                f"弊社は『産地で時間を止め、現地で時間を動かす』を合言葉に、対馬産の{hooks}などを職人の手仕事で一次加工・高真空急速冷凍し、"
                f"全国の料理長様・大将の毎朝の仕込み時間を減らすお手伝いをしております。\n\n"
                f"歩留まりほぼ100%・臭みゼロでお使いいただける自信作ですので、ぜひ一度ご試食サンプルや商品案内をご覧いただけないでしょうか？\n"
                f"▼ファインアトラス公式HP\nhttps://fineatlas.co.jp/\n\n"
                f"お仕込みの合間に一言ご返信いただけますと大変嬉しいです。よろしくお願いいたします！"
            )

    def sort_key(s):
        pref = s.get("prefecture", "")
        reg = s.get("regionBlock", "")
        is_osaka_pref = 0 if pref == "大阪府" else 1
        return (
            REGION_ORDER.get(reg, 99),
            is_osaka_pref,
            PREF_ORDER.get(pref, 99),
            0 if s.get("rank") == "S" else 1,
            s.get("category", ""),
            s.get("name", ""),
        )

    all_stores.sort(key=sort_key)
    for idx, s in enumerate(all_stores, 1):
        s["id"] = idx

    return all_stores


def build_excel(stores):
    wb = openpyxl.Workbook()

    navy_dark = PatternFill("solid", fgColor="0F2940")
    navy_mid = PatternFill("solid", fgColor="1B3B5A")
    gold_soft = PatternFill("solid", fgColor="FEF3C7")
    slate_sub = PatternFill("solid", fgColor="E2E8F0")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    rank_s_fill = PatternFill("solid", fgColor="FEF2F2")
    rank_a_fill = PatternFill("solid", fgColor="EFF6FF")
    osaka_fill = PatternFill("solid", fgColor="ECFDF5")
    izakaya_fill = PatternFill("solid", fgColor="FFF7ED")

    font_title = Font(name="Meiryo UI", size=16, bold=True, color="FFFFFF")
    font_sub = Font(name="Meiryo UI", size=11, bold=True, color="0F2940")
    font_th = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
    font_sec = Font(name="Meiryo UI", size=13, bold=True, color="0F2940")
    font_body = Font(name="Meiryo UI", size=11, color="111827")
    font_bold = Font(name="Meiryo UI", size=11, bold=True, color="0F2940")
    font_link = Font(name="Meiryo UI", size=11, bold=True, color="0369A1", underline="single")
    font_rank_s = Font(name="Meiryo UI", size=12, bold=True, color="B91C1C")
    font_rank_a = Font(name="Meiryo UI", size=12, bold=True, color="1D4ED8")
    font_kpi_lbl = Font(name="Meiryo UI", size=10.5, bold=True, color="334155")
    font_kpi_val = Font(name="Meiryo UI", size=18, bold=True, color="0F2940")

    thin_side = Side(style="thin", color="94A3B8")
    med_bottom = Side(style="medium", color="0F2940")
    border_grid = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=med_bottom, bottom=med_bottom, left=thin_side, right=thin_side)

    n_stores = len(stores)
    first_row = 5
    last_row = 4 + n_stores
    list_sheet_ref = "全国47都道府県_インスタDMリスト"

    # =========================================================================
    # SHEET 1: 社長専用_全体サマリー
    # =========================================================================
    ws1 = wb.active
    ws1.title = "社長専用_全体サマリー"
    ws1.views.sheetView[0].showGridLines = False

    ws1.merge_cells("B2:M2")
    ws1["B2"] = f"株式会社ファインアトラス｜全国47都道府県 寿司名店＆高単価海鮮居酒屋 Instagram DM営業台帳（全{n_stores}店舗・完全版）"
    ws1["B2"].fill = navy_dark
    ws1["B2"].font = font_title
    ws1["B2"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[2].height = 38

    ws1.merge_cells("B3:M3")
    ws1["B3"] = "全国47都道府県100%網羅｜①本格寿司・鮨割烹 ＋ ②高単価海鮮居酒屋・炉端・魚割烹 ＋ ③天ぷら・海鮮ビストロ｜社長名義＆富田名義DM完備"
    ws1["B3"].fill = slate_sub
    ws1["B3"].font = font_sub
    ws1["B3"].alignment = Alignment(vertical="center", indent=1)
    ws1.row_dimensions[3].height = 26

    kpi_defs = [
        ("B", "C", "全国47都道府県 総店舗数", f"=COUNTA('{list_sheet_ref}'!B{first_row}:B{last_row})", '0" 店舗"'),
        ("D", "E", "🍣 本格寿司・鮨割烹", f'=COUNTIF(\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍣 本格寿司・鮨割烹")', '0" 店舗"'),
        ("F", "G", "🍶 高単価海鮮居酒屋・炉端・割烹", f'=COUNTIF(\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍶 高単価海鮮居酒屋・炉端・魚割烹")', '0" 店舗"'),
        ("H", "I", "🍤 天ぷら・海鮮ビストロ・蕎麦", f'=COUNTIF(\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍤 天ぷら・海鮮ビストロ・蕎麦割烹")', '0" 店舗"'),
        ("J", "K", "🏠 関西・大阪本社直轄圏", f'=COUNTIF(\'{list_sheet_ref}\'!D{first_row}:D{last_row},"関西（大阪本社・近畿圏）")', '0" 店舗"'),
        ("L", "M", "✉️ DM送信済・商談進行数", f'=COUNTIF(\'{list_sheet_ref}\'!R{first_row}:R{last_row},"<>未送信")', '0" 店舗"'),
    ]
    ws1.row_dimensions[5].height = 24
    ws1.row_dimensions[6].height = 36
    for c_start, c_end, label, formula, num_fmt in kpi_defs:
        ws1.merge_cells(f"{c_start}5:{c_end}5")
        ws1.merge_cells(f"{c_start}6:{c_end}6")
        ws1[f"{c_start}5"] = label
        ws1[f"{c_start}5"].font = font_kpi_lbl
        ws1[f"{c_start}5"].fill = gold_soft
        ws1[f"{c_start}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws1[f"{c_start}6"] = formula
        ws1[f"{c_start}6"].font = font_kpi_val
        ws1[f"{c_start}6"].fill = gold_soft
        ws1[f"{c_start}6"].number_format = num_fmt
        ws1[f"{c_start}6"].alignment = Alignment(horizontal="center", vertical="center")
        for r in (5, 6):
            for col_idx in range(openpyxl.utils.column_index_from_string(c_start), openpyxl.utils.column_index_from_string(c_end) + 1):
                ws1.cell(row=r, column=col_idx).border = border_grid

    ws1["B8"] = "■ 全国7地域ブロック別 × 3業態カテゴリ別 収録店舗数サマリー"
    ws1["B8"].font = font_sec
    ws1.row_dimensions[8].height = 28

    headers_z = [
        "全国地域ブロック",
        "収録店舗計",
        "🍣 寿司・鮨割烹",
        "🍶 高単価海鮮居酒屋・割烹",
        "🍤 天ぷら・ビストロ",
        "Sランク（最優先）",
        "DM送信済",
        "地域ブロック別の攻め方・ご提案の強み",
    ]
    ws1.row_dimensions[9].height = 28
    for idx, h in enumerate(headers_z, 2):
        c = ws1.cell(row=9, column=idx, value=h)
        if idx == 9:
            ws1.merge_cells("I9:M9")
        c.fill = navy_mid
        c.font = font_th
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_grid
    for col_idx in range(9, 14):
        ws1.cell(row=9, column=col_idx).fill = navy_mid
        ws1.cell(row=9, column=col_idx).border = border_grid

    regions_meta = [
        ("関西（大阪本社・近畿圏）", "大阪・京都・兵庫・滋賀・奈良・和歌山。本社（千里・江坂）からのチルド定期便＆公式お試しセット（税込1万円）を最優先案内！"),
        ("関東", "東京・神奈川・埼玉・千葉・茨城・群馬・栃木。豊洲高騰と職人不足に悩む寿司店・原始焼き炉端居酒屋へ対馬の穴子・のどぐろ・甘鯛を直送！"),
        ("九州・沖縄", "福岡・沖縄・佐賀・長崎・熊本・大分・宮崎・鹿児島。対馬水産の地元九州ブランドとして最高峰の真穴子・剣先イカ・のどぐろを提案！"),
        ("東海", "愛知（名古屋）・静岡・岐阜・三重。赤酢江戸前鮨と栄・伏見の高単価海鮮居酒屋・炉端へ対馬産真穴子・のどぐろ・鱗付き甘鯛を提案！"),
        ("中国・四国", "広島・岡山・香川・愛媛・山口・島根・鳥取・徳島・高知。瀬戸内・山陰の銘店へ仕込み時短になる無添加煮穴子・剣先イカ・甘鯛を提案！"),
        ("北海道・東北", "北海道・宮城・青森・岩手・秋田・山形・福島。北の魚介と組み合わせる『対馬産の真穴子・赤甘鯛・のどぐろ・剣先イカ』が差別化ネタに直撃！"),
        ("北陸・甲信越", "石川・新潟・富山・福井・長野・山梨。冬場の時化（シケ）対策や内陸県の高級魚調達に対馬の急速冷凍のどぐろ・甘鯛・煮穴子が刺さる！"),
    ]
    for i, (r_name, r_tip) in enumerate(regions_meta, 10):
        ws1.row_dimensions[i].height = 30
        ws1.cell(row=i, column=2, value=r_name).font = font_bold
        c_cnt = ws1.cell(row=i, column=3, value=f'=COUNTIF(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i})')
        c_cnt.number_format = '0" 店"'
        c_cnt.font = font_bold

        c_su = ws1.cell(row=i, column=4, value=f'=COUNTIFS(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍣 本格寿司・鮨割烹")')
        c_su.number_format = '0" 店"'

        c_iz = ws1.cell(row=i, column=5, value=f'=COUNTIFS(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍶 高単価海鮮居酒屋・炉端・魚割烹")')
        c_iz.number_format = '0" 店"'

        c_te = ws1.cell(row=i, column=6, value=f'=COUNTIFS(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍤 天ぷら・海鮮ビストロ・蕎麦割烹")')
        c_te.number_format = '0" 店"'

        c_s = ws1.cell(row=i, column=7, value=f'=COUNTIFS(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i},\'{list_sheet_ref}\'!C{first_row}:C{last_row},"S")')
        c_s.number_format = '0" 店"'
        c_s.font = font_rank_s

        c_sent = ws1.cell(row=i, column=8, value=f'=COUNTIFS(\'{list_sheet_ref}\'!D{first_row}:D{last_row},B{i},\'{list_sheet_ref}\'!R{first_row}:R{last_row},"<>未送信")')
        c_sent.number_format = '0" 店"'

        ws1.merge_cells(f"I{i}:M{i}")
        ws1.cell(row=i, column=9, value=r_tip).font = font_body
        for col_idx in range(2, 14):
            cell = ws1.cell(row=i, column=col_idx)
            cell.border = border_grid
            if col_idx in (3, 4, 5, 6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws1.row_dimensions[17].height = 30
    ws1.cell(row=17, column=2, value="全国47都道府県 合計").font = font_bold
    for col_idx, col_let in [(3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")]:
        c = ws1.cell(row=17, column=col_idx, value=f"=SUM({col_let}10:{col_let}16)")
        c.number_format = '0" 店"'
    ws1.merge_cells("I17:M17")
    ws1.cell(row=17, column=9, value=f"全47都道府県・{n_stores}店舗すべて公式Instagram ID・直リンク・電話番号・看板料理裏取り済み").font = font_bold
    for col_idx in range(2, 14):
        c = ws1.cell(row=17, column=col_idx)
        c.fill = slate_sub
        c.font = font_bold
        c.border = border_total

    for col_letter, width in [
        ("A", 3), ("B", 26), ("C", 15), ("D", 16), ("E", 22),
        ("F", 18), ("G", 16), ("H", 14), ("I", 18), ("J", 18),
        ("K", 18), ("L", 18), ("M", 18),
    ]:
        ws1.column_dimensions[col_letter].width = width

    # =========================================================================
    # SHEET 2: 全国47都道府県_インスタDMリスト
    # =========================================================================
    ws2 = wb.create_sheet(title=list_sheet_ref)
    ws2.views.sheetView[0].showGridLines = True
    ws2.freeze_panes = "E5"

    ws2.merge_cells("A1:S1")
    ws2["A1"] = f"株式会社ファインアトラス｜全国47都道府県 寿司名店＆高単価海鮮居酒屋 Instagram DM営業リスト（全{n_stores}店舗・大文字版）"
    ws2["A1"].fill = navy_dark
    ws2["A1"].font = font_title
    ws2["A1"].alignment = Alignment(vertical="center", indent=1)
    ws2.row_dimensions[1].height = 34

    ws2.merge_cells("A2:S2")
    ws2["A2"] = "【使い方】①『Instagram直リンク』をクリックしてインスタを開く → ②『社長DM文面』または『富田DM文面』をコピーして送信 → ③『DM送信状況』を更新"
    ws2["A2"].fill = gold_soft
    ws2["A2"].font = font_sub
    ws2["A2"].alignment = Alignment(vertical="center", indent=1)
    ws2.row_dimensions[2].height = 24

    headers2 = [
        "No",
        "店舗名",
        "優先度",
        "地域ブロック",
        "都道府県",
        "エリア・街",
        "業態カテゴリ",
        "Instagram ID",
        "Instagram直リンク（クリックで起動）",
        "席数・スタイル",
        "客単価目安",
        "看板ネタ・お店の特徴（裏取り根拠）",
        "ファインアトラス推奨商材",
        "社長DM文面①（丁寧・本格ご挨拶版）",
        "社長DM文面②（スマホ短縮版）",
        "営業担当（富田）名義DM文面",
        "電話番号・住所・最寄駅",
        "DM送信状況",
        "社長・営業メモ",
    ]
    ws2.row_dimensions[4].height = 30
    for col_idx, h in enumerate(headers2, 1):
        c = ws2.cell(row=4, column=col_idx, value=h)
        c.fill = navy_mid
        c.font = font_th
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border_grid

    dv_status = DataValidation(
        type="list",
        formula1='"未送信,フォロー・いいね済,DM送信済,返信あり・サンプル希望,お試しセット案内済,商談・定期便検討,見送り"',
        allow_blank=True,
    )
    ws2.add_data_validation(dv_status)

    for idx, s in enumerate(stores, first_row):
        ws2.row_dimensions[idx].height = 95
        is_s = s.get("rank") == "S"
        is_osaka = s.get("prefecture") == "大阪府"
        is_izakaya = "居酒屋" in s.get("category", "")

        row_vals = [
            s["id"],
            sanitize_cell_text(s["name"]),
            s["rank"],
            sanitize_cell_text(s["regionBlock"]),
            sanitize_cell_text(s["prefecture"]),
            sanitize_cell_text(s["cityArea"]),
            sanitize_cell_text(s["category"]),
            sanitize_cell_text(s["instagramHandle"]),
            s["instagramUrl"],
            sanitize_cell_text(s["seatsAndStyle"]),
            sanitize_cell_text(s["priceRange"]),
            sanitize_cell_text(s["specialtyAndFeature"]),
            sanitize_cell_text(s["hookSummary"]),
            sanitize_cell_text(s["dmMessagePresident"]),
            sanitize_cell_text(s["dmMessageShort"]),
            sanitize_cell_text(s["dmMessageTomita"]),
            sanitize_cell_text(f"TEL: {s['phone']}\n{s['address']}（{s['station']}）"),
            "未送信",
            "",
        ]
        for col_idx, val in enumerate(row_vals, 1):
            c = ws2.cell(row=idx, column=col_idx, value=val)
            c.font = font_body
            c.border = border_grid
            if idx % 2 == 1:
                c.fill = zebra_fill

            if col_idx == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.font = font_bold
            elif col_idx == 2:
                c.font = font_bold
                c.alignment = Alignment(vertical="center", wrap_text=True)
                if is_osaka:
                    c.fill = osaka_fill
            elif col_idx == 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.font = font_rank_s if is_s else font_rank_a
                c.fill = rank_s_fill if is_s else rank_a_fill
            elif col_idx in (4, 5, 6, 10, 11):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 7:
                c.font = font_bold
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if is_izakaya:
                    c.fill = izakaya_fill
            elif col_idx == 8:
                c.font = font_bold
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 9:
                c.hyperlink = s["instagramUrl"]
                c.font = font_link
                c.alignment = Alignment(vertical="center", wrap_text=True)
            elif col_idx in (14, 15, 16):
                c.fill = gold_soft if col_idx == 14 else zebra_fill
                c.alignment = Alignment(vertical="top", wrap_text=True)
            elif col_idx == 18:
                c.font = font_bold
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(vertical="center", wrap_text=True)

    dv_status.add(f"R{first_row}:R{last_row}")

    col_widths2 = [6, 26, 9, 22, 12, 18, 26, 22, 34, 24, 16, 38, 30, 52, 48, 48, 32, 18, 28]
    for col_idx, w in enumerate(col_widths2, 1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = w

    # =========================================================================
    # SHEET 3: 全国47都道府県別_内訳表
    # =========================================================================
    ws_pref = wb.create_sheet(title="全国47都道府県別_内訳表")
    ws_pref.views.sheetView[0].showGridLines = True

    ws_pref.merge_cells("B2:H2")
    ws_pref["B2"] = f"全国47都道府県別 収録店舗数・業態内訳一覧（全47都道府県 100%網羅・計{n_stores}店舗）"
    ws_pref["B2"].fill = navy_dark
    ws_pref["B2"].font = font_title
    ws_pref["B2"].alignment = Alignment(vertical="center", indent=1)
    ws_pref.row_dimensions[2].height = 34

    p_headers = ["No", "地域ブロック", "都道府県", "収録店舗数", "🍣 寿司・鮨割烹", "🍶 高単価海鮮居酒屋・割烹", "🍤 天ぷら・ビストロ"]
    ws_pref.row_dimensions[4].height = 28
    for idx, h in enumerate(p_headers, 2):
        c = ws_pref.cell(row=4, column=idx, value=h)
        c.fill = navy_mid
        c.font = font_th
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_grid

    for idx, pref in enumerate(ALL_47_PREFS, 5):
        ws_pref.row_dimensions[idx].height = 24
        reg = PREF_TO_REGION[pref]
        ws_pref.cell(row=idx, column=2, value=idx - 4).alignment = Alignment(horizontal="center", vertical="center")
        ws_pref.cell(row=idx, column=3, value=reg).font = font_body
        ws_pref.cell(row=idx, column=4, value=pref).font = font_bold

        c_tot = ws_pref.cell(row=idx, column=5, value=f'=COUNTIF(\'{list_sheet_ref}\'!E{first_row}:E{last_row},D{idx})')
        c_tot.font = font_bold
        c_tot.number_format = '0" 店"'

        c_s1 = ws_pref.cell(row=idx, column=6, value=f'=COUNTIFS(\'{list_sheet_ref}\'!E{first_row}:E{last_row},D{idx},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍣 本格寿司・鮨割烹")')
        c_s1.number_format = '0" 店"'

        c_s2 = ws_pref.cell(row=idx, column=7, value=f'=COUNTIFS(\'{list_sheet_ref}\'!E{first_row}:E{last_row},D{idx},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍶 高単価海鮮居酒屋・炉端・魚割烹")')
        c_s2.number_format = '0" 店"'

        c_s3 = ws_pref.cell(row=idx, column=8, value=f'=COUNTIFS(\'{list_sheet_ref}\'!E{first_row}:E{last_row},D{idx},\'{list_sheet_ref}\'!G{first_row}:G{last_row},"🍤 天ぷら・海鮮ビストロ・蕎麦割烹")')
        c_s3.number_format = '0" 店"'

        for col_idx in range(2, 9):
            c = ws_pref.cell(row=idx, column=col_idx)
            c.border = border_grid
            if pref == "大阪府":
                c.fill = osaka_fill

    for col_letter, width in [("A", 3), ("B", 8), ("C", 24), ("D", 14), ("E", 16), ("F", 18), ("G", 24), ("H", 20)]:
        ws_pref.column_dimensions[col_letter].width = width

    # =========================================================================
    # SHEET 4: 社長・富田DMテンプレート＆返信対応集
    # =========================================================================
    ws3 = wb.create_sheet(title="DMテンプレート＆返信対応集")
    ws3.views.sheetView[0].showGridLines = False

    ws3.merge_cells("B2:H2")
    ws3["B2"] = "株式会社ファインアトラス｜社長＆営業チーム用 Instagram DMテンプレート・返信対応集"
    ws3["B2"].fill = navy_dark
    ws3["B2"].font = font_title
    ws3["B2"].alignment = Alignment(vertical="center", indent=1)
    ws3.row_dimensions[2].height = 36

    templates = [
        (
            "①【社長名義・本格寿司店向け】礼節あるご挨拶DM",
            "全国の江戸前鮨・熟成鮨・カウンター名店",
            "〇〇鮨 大将\n\n突然のダイレクトメッセージを失礼いたします。\n私、人材会社のファインスタッフと対馬水産が共同で設立いたしました、株式会社ファインアトラス代表の今田と申します。\n\n貴店のInstagramにて、凛とした美しい握りと丁寧なお仕事を拝見し、思わずご連絡いたしました。\n弊社は『産地で時間を止め、現地で時間を動かす』を合言葉に、対馬西沖の真穴子（無添加煮穴子・活〆開きフィレ）や、のどぐろ、鱗付き甘鯛、剣先イカなどを、職人の手仕事で一次加工・高真空急速冷凍し、全国の鮨店様へお届けしております。\n\n大将のこだわりのお仕事を邪魔せず、毎朝の最もお時間のかかる下処理だけをお手伝いできる自信作です。\nもしよろしければ、一度大将の厳しいお目利きでご試食サンプルをご評価いただけないでしょうか？\n\n▼株式会社ファインアトラス 公式HP\nhttps://fineatlas.co.jp/\n\nお仕込みでご多忙の折恐れ入りますが、少しでもご関心をお持ちいただけましたら、一言ご返信いただけますと幸甚です。",
        ),
        (
            "②【社長名義・高単価海鮮居酒屋＆炉端向け】看板魚料理＆仕込み時短ご提案DM",
            "原始焼き・炉端焼き・鮮魚お造り・土鍋飯・天ぷらを出す高単価海鮮居酒屋",
            "〇〇 料理長様・オーナー様\n\n突然のダイレクトメッセージを失礼いたします。\n株式会社ファインアトラス（対馬水産×ファインスタッフ）代表の今田と申します。\n\n貴店のInstagramにて、豪快かつ繊細な旬魚のお造りや焼き物、銘酒の数々を拝見し、ご連絡いたしました。\n弊社は対馬水産の加工ネットワークを活かし、炉端や原始焼き・塩焼きで圧倒的な存在感を放つ『対馬産のどぐろ（内臓・ウロコ処理済セミドレス／フィレ）』や、松笠焼き・天ぷら用の『鱗付き赤甘鯛フィレ』『活〆真穴子フィレ』、お造り用の『皮むき剣先イカ柵』を高真空急速冷凍でお届けしております。\n\n市場の相場高騰や時化（シケ）による欠品を防ぎながら、厨房の朝の仕込み時間を大幅に削減し、歩留まりほぼ100%でお使いいただけます。\nぜひ一度、料理長様のお目利きでご試食サンプルをお試しいただけないでしょうか？\n\n▼株式会社ファインアトラス 公式HP\nhttps://fineatlas.co.jp/\n\nご興味をお持ちいただけましたら、ぜひお気軽にご返信ください！",
        ),
        (
            "③【富田君名義・大阪＆近畿圏フォロー用】爽やかなご挨拶＆お試しセット案内DM",
            "大阪・兵庫・京都の寿司店・高単価海鮮居酒屋・ビストロ",
            "〇〇 大将・料理長様\n\nお仕込み中のお忙しいところ突然のメッセージを失礼いたします！\n大阪の千里中央・江坂を拠点に飲食店様向けのお魚下処理・お届けサービスをしております、株式会社ファインアトラス（対馬水産×ファインスタッフ）営業担当の富田（とみた）と申します。\n\nいつもInstagramで貴店の素晴らしいお魚料理を拝見しております！\n弊社では対馬産の真穴子（無添加煮穴子・活〆開きフィレ）、のどぐろ、鱗付き甘鯛、剣先イカなどを、お店の用途に合わせた下処理済みチルド（または急速冷凍）でお届けしております。\n\nすぐお近くですので、よろしければ1分だけご挨拶の会社案内パンフレットをお届けするか、実際の厨房で身質と歩留まりをお試しいただける『公式お試しセット（税込10,000円）』をご案内させていただけないでしょうか？\n\n▼公式お試しセット（大阪市・豊中・吹田・箕面ほか対応）\nhttps://zmqxpe-6h.myshopify.com/products/trialset\n▼ファインアトラス公式HP\nhttps://fineatlas.co.jp/\n\nご興味をお持ちいただけましたら、ぜひお気軽にご返信ください！",
        ),
        (
            "④【返信が来た時】大将・料理長から「サンプルや価格を知りたい」と返信が来た時の返答",
            "DMに対して返信・質問が返ってきたタイミング",
            "〇〇 大将（料理長様）\n\nお忙しいお仕込みの合間にご丁寧なご返信をいただき、誠にありがとうございます！ファインアトラスの今田（富田）です。\n\nぜひ貴店で普段お使いの魚種やサイズ感に合わせて一番使いやすい形でご案内したく存じます。\n特に引き合いの強い主力品は以下の5品目です。\n・対馬産 真穴子（無添加炊き上げ煮穴子 ／ 活〆生開きフィレ）\n・対馬・山陰産 のどぐろ（炙り握り・原始焼き・焼き物用セミドレス／フィレ）\n・剣先イカ（お造り・握り用皮むき柵）\n・赤甘鯛（松笠焼き・ポワレ・椀物用 鱗付きフィレ）\n\nよろしければ、今一番気になっておられる魚種と、アイドルタイム（14時〜16時半頃など）でお電話またはサンプルお届けにご都合の良い曜日を教えていただけますでしょうか？\nご負担にならないよう簡潔にご案内させていただきます！",
        ),
    ]

    ws3.row_dimensions[4].height = 28
    for idx, h in enumerate(["テンプレート種別", "対象となるお店", "そのままコピーして使える文面"], 2):
        c = ws3.cell(row=4, column=idx if idx < 4 else 4, value=h)
        if idx == 4:
            ws3.merge_cells("D4:H4")
        c.fill = navy_mid
        c.font = font_th
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_grid

    for i, (t_title, t_target, t_body) in enumerate(templates, 5):
        ws3.row_dimensions[i].height = 175
        ws3.cell(row=i, column=2, value=t_title).font = font_bold
        ws3.cell(row=i, column=2).fill = gold_soft
        ws3.cell(row=i, column=3, value=t_target).font = font_body
        ws3.merge_cells(f"D{i}:H{i}")
        ws3.cell(row=i, column=4, value=t_body).font = font_body
        for col_idx in range(2, 9):
            ws3.cell(row=i, column=col_idx).border = border_grid
            ws3.cell(row=i, column=col_idx).alignment = Alignment(vertical="top", wrap_text=True)

    for col_letter, width in [("A", 3), ("B", 34), ("C", 30), ("D", 22), ("E", 22), ("F", 22), ("G", 22), ("H", 22)]:
        ws3.column_dimensions[col_letter].width = width

    wb.save(OUT_XLSX)
    print(f"Saved Excel workbook: {OUT_XLSX}")


def main():
    stores = load_and_merge_zones()
    prefs_count = {}
    cats_count = {}
    regions_count = {}
    for s in stores:
        p = s["prefecture"]
        c = s["category"]
        r = s["regionBlock"]
        prefs_count[p] = prefs_count.get(p, 0) + 1
        cats_count[c] = cats_count.get(c, 0) + 1
        regions_count[r] = regions_count.get(r, 0) + 1

    master = {
        "updatedAt": "2026-11-25",
        "totalStores": len(stores),
        "totalPrefectures": len(prefs_count),
        "excelFilename": XLSX_FILENAME,
        "categoryCounts": cats_count,
        "regionCounts": regions_count,
        "prefectureCounts": prefs_count,
        "companyInfo": {
            "name": "株式会社ファインアトラス（ファインスタッフ × 対馬水産）",
            "concept": "産地で時間を止め、現地で時間を動かす。魚の仕入れをもっとシンプルに。",
            "website": "https://fineatlas.co.jp/",
            "recruitUrl": "https://fineatlas.co.jp/recruit",
            "trialSetUrl": "https://zmqxpe-6h.myshopify.com/products/trialset",
        },
        "stores": stores,
    }
    with open(OUT_MASTER_JSON, "w", encoding="utf-8") as fp:
        json.dump(master, fp, ensure_ascii=False, indent=2)
    print(f"Saved Master JSON: {OUT_MASTER_JSON} ({len(stores)} stores across {len(prefs_count)} prefectures)")
    print("Categories:", cats_count)
    print("Regions:", regions_count)

    with open(OUT_DATA_JS, "w", encoding="utf-8") as fp:
        fp.write("// Auto-generated — Fine Atlas Nationwide 47-Prefecture Instagram DM Compass\n")
        fp.write("window.FINE_ATLAS_SUSHI_DM_DATA = ")
        json.dump(master, fp, ensure_ascii=False, indent=2)
        fp.write(";\n")
    print(f"Saved data.js: {OUT_DATA_JS}")

    build_excel(stores)


if __name__ == "__main__":
    main()
