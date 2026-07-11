#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FBMツール - Amazon FBM注文処理スクリプト

郵便書簡とクリックポスト用の出力ファイルを自動生成します。

使用方法:
    python FBM_tool.py

必要なライブラリ:
    openpyxl（pip install openpyxl）
"""

import os
import sys
import csv
import re
import unicodedata
from datetime import datetime
from collections import defaultdict

# ============================================================
# 設定（変更時はここを修正）
# ============================================================

# --- Amazon TSV カラム名（フォーマット変更時に修正） ---
COL_ORDER_ID  = 'order-id'
COL_RECIPIENT = 'recipient-name'
COL_POSTAL    = 'ship-postal-code'
COL_STATE     = 'ship-state'
COL_CITY      = 'ship-city'
COL_ADDR1     = 'ship-address-1'
COL_ADDR2     = 'ship-address-2'
COL_ADDR3     = 'ship-address-3'
COL_BUYER     = 'buyer-name'

# --- ブラックリスト設定 ---
BLACKLIST_FILENAME = 'blacklist.xlsx'

# --- 価格リスト用カラム名（金額取得元） ---
COL_PRICE     = 'item-price'        # 単価（quantity-purchasedは使わない）
COL_SHIPPING  = 'shipping-price'

# --- 発送判断基準（デフォルト値） ---
# input/config.txt が存在すればそちらを優先。なければ以下のデフォルト値を使用。
DEFAULT_PRICE_THRESHOLD_BY_DAY = {
    0: 1100,  # 月曜日
    1: 1100,  # 火曜日
    2: 1100,  # 水曜日
    3: 1100,  # 木曜日
    4: 1100,  # 金曜日
    5: 1100,  # 土曜日
    6: 1100,  # 日曜日
}
DEFAULT_DAY_CUTOFF_HOUR = 20

# --- 設定ファイル名 ---
CONFIG_FILENAME = 'config.ini'

# --- 出荷確認URL（URL変更時に修正） ---
BULK_CONFIRM_BASE_URL = 'https://sellercentral.amazon.co.jp/orders-v3/bulk-confirm-shipment/'
ORDERS_PER_URL = 40      # 1URLあたりの最大注文件数

# --- クリックポストCSV 列インデックス（0始まり）（列順変更時に修正） ---
CLICKPOST_COL_POSTAL    = 0   # 郵便番号
CLICKPOST_COL_NAME      = 1   # 氏名
CLICKPOST_COL_HONORIFIC = 2   # 敬称
CLICKPOST_COL_ADDR1     = 3   # 住所1行目
CLICKPOST_COL_ADDR2     = 4   # 住所2行目
CLICKPOST_COL_ADDR3     = 5   # 住所3行目
CLICKPOST_COL_ADDR4     = 6   # 住所4行目（空：機能しないため）
CLICKPOST_COL_CONTENTS  = 7   # 内容品

# --- クリックポストCSV 固定値（変更時に修正） ---
CLICKPOST_HONORIFIC = '様'
CLICKPOST_CONTENTS  = 'トレーディングカード'

# --- 住所分割設定 ---
ADDR_MAX_WIDTH = 19      # 1行あたりの最大全角単位数（全角=1、半角=0.5）
ADDR_MAX_LINES = 3       # 最大行数（住所4行目は機能しないため3行まで）

# ============================================================
# 設定ここまで
# ============================================================

DAY_NAMES_JA = ['月', '火', '水', '木', '金', '土', '日']
DAY_NAME_TO_INDEX = {name: i for i, name in enumerate(DAY_NAMES_JA)}


def load_config(input_dir):
    """
    input/config.txt から設定を読み込む

    ファイルが存在しない場合はデフォルト値を返す。
    書式:
        カットオフ時刻=20
        月=1100
        火=1100
        ...

    Returns:
        (price_threshold_by_day: dict, day_cutoff_hour: int)
    """
    config_path = os.path.join(input_dir, CONFIG_FILENAME)

    threshold_by_day = dict(DEFAULT_PRICE_THRESHOLD_BY_DAY)
    cutoff_hour = DEFAULT_DAY_CUTOFF_HOUR

    if not os.path.exists(config_path):
        return threshold_by_day, cutoff_hour

    try:
        with open(config_path, encoding='utf-8-sig') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#'):
                    continue
                if '=' not in line:
                    continue
                key, _, value = line.partition('=')
                key = key.strip()
                value = value.strip()

                if key == 'カットオフ時刻':
                    cutoff_hour = int(value)
                elif key in DAY_NAME_TO_INDEX:
                    idx = DAY_NAME_TO_INDEX[key]
                    threshold_by_day[idx] = int(value)

        print(f"  設定ファイル読み込み: input/{CONFIG_FILENAME}")
    except Exception as e:
        print(f"  警告: 設定ファイル読み込みエラー（デフォルト値を使用）: {e}")
        threshold_by_day = dict(DEFAULT_PRICE_THRESHOLD_BY_DAY)
        cutoff_hour = DEFAULT_DAY_CUTOFF_HOUR

    return threshold_by_day, cutoff_hour


def get_work_day_and_threshold(now=None, price_threshold_by_day=None,
                               day_cutoff_hour=None):
    """
    現在日時から作業曜日と金額基準を決定する

    day_cutoff_hour 以降は翌日の作業として扱う。
    例: 火曜 21時 → 水曜扱い

    Args:
        now: datetime（テスト用。省略時は現在日時）
        price_threshold_by_day: 曜日別金額基準（省略時はデフォルト）
        day_cutoff_hour: カットオフ時刻（省略時はデフォルト）

    Returns:
        (work_weekday: int, threshold: int, work_day_name: str)
        work_weekday: 0=月 ... 6=日
    """
    if now is None:
        now = datetime.now()
    if price_threshold_by_day is None:
        price_threshold_by_day = DEFAULT_PRICE_THRESHOLD_BY_DAY
    if day_cutoff_hour is None:
        day_cutoff_hour = DEFAULT_DAY_CUTOFF_HOUR

    work_weekday = now.weekday()  # 0=月 ... 6=日
    if now.hour >= day_cutoff_hour:
        work_weekday = (work_weekday + 1) % 7

    threshold = price_threshold_by_day.get(work_weekday, 1100)
    day_name = DAY_NAMES_JA[work_weekday]

    return work_weekday, threshold, day_name


def to_hankaku(text):
    """数字とアルファベットのみ半角変換（カタカナ・その他は変換しない）"""
    if not text:
        return text or ''
    result = []
    for ch in text:
        code = ord(ch)
        if 0xFF10 <= code <= 0xFF19:    # 全角数字 ０-９
            result.append(chr(code - 0xFEE0))
        elif 0xFF21 <= code <= 0xFF3A:  # 全角大文字 Ａ-Ｚ
            result.append(chr(code - 0xFEE0))
        elif 0xFF41 <= code <= 0xFF5A:  # 全角小文字 ａ-ｚ
            result.append(chr(code - 0xFEE0))
        else:
            result.append(ch)           # カタカナ等はそのまま
    return ''.join(result)


def format_postal_code(postal):
    """郵便番号をXXX-XXXX形式に変換"""
    if not postal:
        return postal or ''
    digits = re.sub(r'[^0-9]', '', postal)
    if len(digits) == 7:
        return digits[:3] + '-' + digits[3:]
    return postal  # 7桁以外はそのまま返す


def char_width(ch):
    """文字の表示幅を返す（全角=1.0、半角=0.5）"""
    eaw = unicodedata.east_asian_width(ch)
    if eaw in ('W', 'F'):
        return 1.0
    return 0.5


def str_width(text):
    """文字列の全角換算幅を計算"""
    return sum(char_width(c) for c in (text or ''))


def excel_safe_addr(value):
    """
    住所セルの値をExcelの日付自動変換から保護する

    「42-4-1」のように数字で始まる値はExcelが自動的に日付として解釈するため、
    先頭にタブ文字を付加してテキストとして扱わせる。
    クリックポストシステムは先頭タブを無視する。
    """
    if value and value[0].isdigit():
        return '\t' + value
    return value


def split_address_chunks(address, max_width=ADDR_MAX_WIDTH, max_lines=ADDR_MAX_LINES):
    """
    住所文字列を全角単位で分割する（数字・英字の途中では切断しない）

    Args:
        address: 住所文字列（半角変換済み）
        max_width: 1行あたりの最大全角単位数
        max_lines: 最大行数

    Returns:
        チャンクのリスト（最大max_lines個）
    """
    if not address:
        return ['']

    # ASCII英数字の連続をひとかたまりのトークンとして扱う
    tokens = re.findall(r'[A-Za-z0-9]+|[^A-Za-z0-9]', address)

    chunks = []
    current = ''
    current_width = 0.0
    overflow_warned = False

    for token in tokens:
        token_width = sum(char_width(c) for c in token)

        # チャンクに追加すると超過する AND まだ新しい行を開始できる AND 現行のchunkが空でない
        if (current and
                current_width + token_width > max_width and
                len(chunks) < max_lines - 1):
            # 現在のチャンクを確定し、新しいチャンクを開始
            chunks.append(current.rstrip())
            current = token
            current_width = token_width
        else:
            # 最終行のオーバーフロー or まだ余裕あり → そのまま追加
            if (len(chunks) >= max_lines - 1 and
                    current_width + token_width > max_width and not overflow_warned):
                overflow_warned = True
            current += token
            current_width += token_width

    if current.strip():
        chunks.append(current.rstrip())

    return chunks if chunks else ['']


def split_at_width_boundary(text, max_width=ADDR_MAX_WIDTH):
    """
    テキストをmax_width全角単位で前半と残りに分割する（ASCII英数字の途中では切断しない）

    Args:
        text: 分割対象の文字列
        max_width: 前半の最大全角単位数

    Returns:
        (first_part, remainder) のタプル。remainder は空文字の場合もある
    """
    if not text:
        return '', ''

    tokens = re.findall(r'[A-Za-z0-9]+|[^A-Za-z0-9]', text)
    first = ''
    first_width = 0.0
    split_idx = len(tokens)  # デフォルト: 全トークンを first に含める

    for i, token in enumerate(tokens):
        token_width = sum(char_width(c) for c in token)
        if first and first_width + token_width > max_width:
            # このトークンを追加すると超過する → ここで切断
            split_idx = i
            break
        first += token
        first_width += token_width

    remainder = ''.join(tokens[split_idx:]).lstrip()
    return first.rstrip(), remainder


def split_clickpost_address(state, city, addr1, addr2, addr3):
    """
    クリックポストCSV用の3行住所を生成する（双方向オーバーフロー）

    初期割り当て:
        行1 = state + city + addr1
        行2 = addr2
        行3 = addr3

    オーバーフロールール:
        行1 超過 → 行2の先頭に繰り越し
        行2 超過 → 行1の末尾に余裕があれば行1に追加、なければ行3の先頭に繰り越し
        行3 超過 → 行2の末尾に余裕があれば行2に追加、なければ行3にそのまま格納（呼び出し元で警告）

    Args:
        state, city, addr1, addr2, addr3: Amazon TSVの各フィールド

    Returns:
        [line1, line2, line3] の文字列リスト
    """
    MAX = ADDR_MAX_WIDTH

    # 初期セグメント
    s0 = build_address_string(state, city, addr1)
    s1 = to_hankaku((addr2 or '').strip())
    s2 = to_hankaku((addr3 or '').strip())

    # --- 行1処理: 超過分を行2の先頭に繰り越し（前方のみ） ---
    line1, carry1 = split_at_width_boundary(s0, MAX)
    if carry1:
        s1 = (carry1 + ' ' + s1).strip() if s1 else carry1

    # --- 行2処理: 超過分を行1末尾 or 行3先頭に振り分け ---
    line2, carry2 = split_at_width_boundary(s1, MAX)
    if carry2:
        line1_remaining = MAX - str_width(line1)
        carry2_w = str_width(carry2)
        sep_w = 0.5 if line1 else 0.0  # スペース区切りの幅
        if carry2_w + sep_w <= line1_remaining:
            # 行1の末尾に収まる → 行1に追加
            line1 = (line1 + ' ' + carry2).rstrip() if line1 else carry2
        else:
            # 行3の先頭に繰り越し
            s2 = (carry2 + ' ' + s2).strip() if s2 else carry2

    # --- 行3処理: 超過分を行2末尾 or 行3にそのまま格納 ---
    line3, carry3 = split_at_width_boundary(s2, MAX)
    if carry3:
        line2_remaining = MAX - str_width(line2)
        carry3_w = str_width(carry3)
        sep_w = 0.5 if line2 else 0.0
        if carry3_w + sep_w <= line2_remaining:
            # 行2の末尾に収まる → 行2に追加
            line2 = (line2 + ' ' + carry3).rstrip() if line2 else carry3
        else:
            # 収まらない → 行3にそのまま格納（超過を含む）、呼び出し元で警告
            line3 = s2

    return [line1, line2, line3]


def build_address_string(*parts):
    """
    住所パーツを連結（空のパーツはスキップ、半角変換適用、スペース区切り）
    """
    non_empty = [to_hankaku(p.strip()) for p in parts if p and p.strip()]
    return ' '.join(non_empty)


def normalize_japanese_address(text):
    """
    住所の揺らぎを吸収するための正規化

    変換例:
        "東京都新宿区西新宿1丁目2番地3号 〇〇マンション101号室"
        → "東京都新宿区西新宿1-2-3-101"

        "東京都新宿区西新宿1-2-3-101"
        → "東京都新宿区西新宿1-2-3-101"（同一結果）
    """
    if not text:
        return ''

    s = to_hankaku(text.strip())

    # 全角ハイフン類を半角に統一
    s = re.sub(r'[ー－―‐–—]', '-', s)
    # 全角スペースを半角に
    s = s.replace('\u3000', ' ')

    # 日本語住所サフィックスを数字-数字形式に変換（長いパターンから順に適用）
    # 「1丁目2番地3号」→「1-2-3」
    s = re.sub(r'(\d+)\s*丁目\s*(\d+)\s*番地?\s*(\d+)\s*号?(?!室)', r'\1-\2-\3', s)
    # 「1丁目2番地」→「1-2」
    s = re.sub(r'(\d+)\s*丁目\s*(\d+)\s*番地?', r'\1-\2', s)
    # 「1丁目」→「1-」
    s = re.sub(r'(\d+)\s*丁目', r'\1-', s)
    # 「2番地3号」→「2-3」
    s = re.sub(r'(\d+)\s*番地?\s*(\d+)\s*号?(?!室)', r'\1-\2', s)
    # 「2番地」→「2」
    s = re.sub(r'(\d+)\s*番地', r'\1', s)

    # 建物名を除去し、部屋番号を保持する
    # 方針: カタカナ2文字以上を含む部分を建物名とみなし除去。部屋番号は保持。
    room_number = None

    # 部屋番号パターンを先に抽出: 「101号室」
    room_match = re.search(r'(\d+)\s*号室', s)
    if room_match:
        room_number = room_match.group(1)
        s = s[:room_match.start()] + s[room_match.end():]

    # 建物名パターン: カタカナ2文字以上を含むブロック（＋前後の非数字テキスト）
    # 例: 「セザール藤代」「グランドタワー」「ABCマンション」
    # 建物名の後に部屋番号が続く場合はそれも抽出
    bldg_with_room = re.search(
        r'\s+[^\d\s]*[ァ-ヴー]{2,}[^\d]*?\s*(\d+)\s*号?\s*$', s
    )
    if bldg_with_room:
        if room_number is None:
            room_number = bldg_with_room.group(1)
        s = s[:bldg_with_room.start()]
    else:
        # 部屋番号なしの建物名だけ除去
        bldg_only = re.search(
            r'\s+[^\d\s]*[ァ-ヴー]{2,}[^\d]*$', s
        )
        if bldg_only:
            s = s[:bldg_only.start()]

    # 部屋番号をハイフンで付加
    if room_number:
        s = s.rstrip(' -') + '-' + room_number

    # 連続ハイフンの整理、末尾ハイフン除去
    s = re.sub(r'-{2,}', '-', s)
    s = re.sub(r'-\s+', '-', s)
    s = s.rstrip('-')
    # 複数スペースを1つに
    s = re.sub(r'\s+', ' ', s).strip()
    # 小文字に統一（ローマ字住所対応）
    s = s.lower()

    return s


def normalize_buyer_name(name):
    """購入者名を正規化（半角変換+strip+小文字）"""
    if not name:
        return ''
    return to_hankaku(name.strip()).lower()


def load_blacklist(input_dir):
    """
    input/blacklist.xlsx からブラックリストを読み込む

    Returns:
        (blacklist_buyer_names: set, blacklist_addresses: set)
        ファイルが存在しない場合は空のセットを返す
    """
    bl_path = os.path.join(input_dir, BLACKLIST_FILENAME)
    if not os.path.exists(bl_path):
        return set(), set()

    try:
        import openpyxl
    except ImportError:
        print("  警告: openpyxlがインストールされていないためブラックリストを読み込めません")
        return set(), set()

    buyer_names = set()
    addresses = set()

    try:
        wb = openpyxl.load_workbook(bl_path, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 5:
                continue
            # C列: 正規化住所
            norm_addr = row[2]
            if norm_addr and str(norm_addr).strip():
                addresses.add(str(norm_addr).strip())
            # E列: 購入者名前
            buyer = row[4]
            if buyer and str(buyer).strip():
                buyer_names.add(normalize_buyer_name(str(buyer)))
        wb.close()
    except Exception as e:
        print(f"  警告: ブラックリスト読み込みエラー: {e}")
        return set(), set()

    return buyer_names, addresses


def filter_blacklisted_orders(rows, blacklist_buyers, blacklist_addrs):
    """
    ブラックリストに一致する注文を除外する

    判定条件:
        1. 購入者名（buyer-name）がブラックリストと完全一致（正規化後）
        2. 配送先住所がブラックリストと一致（正規化後、建物名除去）

    Returns:
        (filtered_rows, blacklisted_orders)
        blacklisted_orders: [{'order_id': ..., 'reason': ..., 'detail': ...}, ...]
    """
    if not blacklist_buyers and not blacklist_addrs:
        return rows, []

    filtered = []
    blacklisted = []

    for row in rows:
        order_id = row.get(COL_ORDER_ID, '').strip()
        excluded = False

        # 購入者名チェック
        buyer = normalize_buyer_name(row.get(COL_BUYER, ''))
        if buyer and buyer in blacklist_buyers:
            blacklisted.append({
                'order_id': order_id,
                'reason': '購入者名一致',
                'detail': row.get(COL_BUYER, '').strip(),
            })
            excluded = True

        # 住所チェック（購入者名で既に除外済みでも記録のため両方チェック）
        if not excluded:
            addr = build_address_string(
                row.get(COL_STATE, ''), row.get(COL_CITY, ''),
                row.get(COL_ADDR1, ''), row.get(COL_ADDR2, ''),
                row.get(COL_ADDR3, ''),
            )
            norm_addr = normalize_japanese_address(addr)
            if norm_addr and norm_addr in blacklist_addrs:
                blacklisted.append({
                    'order_id': order_id,
                    'reason': '住所一致',
                    'detail': addr,
                })
                excluded = True

        if not excluded:
            filtered.append(row)

    return filtered, blacklisted


def _read_first_line(filepath):
    """ファイルの1行目を読み取る（エンコーディング自動判定）"""
    for enc in ['cp932', 'utf-8-sig', 'utf-8', 'latin-1']:
        try:
            with open(filepath, encoding=enc, errors='strict') as f:
                return f.readline()
        except (UnicodeDecodeError, UnicodeError):
            continue
    return ''


def find_input_files(folder):
    """
    入力ファイルを検索する

    フォルダ構成:
        folder/input/    ← 2つの .txt ファイル（送付リスト＋価格リスト）
        folder/template/ ← .xlsm と template.csv

    送付リストの判定:
        1行目のヘッダーに 'verge-of-lateShipment' が含まれるファイル

    Returns:
        (send_txt_path, price_txt_path, xlsm_path, csv_path)
    """
    input_dir    = os.path.join(folder, 'input')
    template_dir = os.path.join(folder, 'template')

    # --- input/ 内の .txt を判別 ---
    send_txt  = None   # 送付リスト（verge-of-lateShipment あり）
    price_txt = None   # 価格リスト（verge-of-lateShipment なし）

    if os.path.isdir(input_dir):
        txt_files = [os.path.join(input_dir, f) for f in os.listdir(input_dir)
                     if f.lower().endswith('.txt')]
        for path in txt_files:
            header = _read_first_line(path)
            if 'verge-of-lateShipment' in header:
                send_txt = path
            else:
                price_txt = path

    # --- template/ 内のテンプレートファイル ---
    xlsm_path = None
    csv_path  = os.path.join(template_dir, 'template.csv')

    if os.path.isdir(template_dir):
        xlsm_files = [os.path.join(template_dir, f) for f in os.listdir(template_dir)
                      if f.lower().endswith('.xlsm')]
        xlsm_path = max(xlsm_files, key=os.path.getmtime) if xlsm_files else None

    return send_txt, price_txt, xlsm_path, csv_path


def read_orders(filepath):
    """
    Amazon TSVファイルを読み込む（エンコーディング自動判定）

    Returns:
        list of dict（各行をヘッダーにマッピング）
    """
    encodings = ['cp932', 'utf-8-sig', 'utf-8', 'latin-1']

    for enc in encodings:
        try:
            with open(filepath, encoding=enc, errors='strict', newline='') as f:
                reader = csv.DictReader(f, delimiter='\t')
                rows = list(reader)
            if rows:
                print(f"テキストファイル読み込み完了（エンコーディング: {enc}）")
                print(f"  行数: {len(rows)}")
                return rows
        except (UnicodeDecodeError, UnicodeError):
            continue
        except Exception as e:
            print(f"  警告: {enc}での読み込みエラー: {e}")
            continue

    # フォールバック: Shift-JIS で errors='replace'
    with open(filepath, encoding='cp932', errors='replace', newline='') as f:
        reader = csv.DictReader(f, delimiter='\t')
        rows = list(reader)
    print(f"テキストファイル読み込み完了（Shift-JIS、文字置換あり）")
    print(f"  行数: {len(rows)}")
    return rows


def build_price_lookup(rows):
    """
    価格リストの全行から order-id ごとの合計金額を算出する

    同一 order-id に複数行（複数アイテム）がある場合は合算する。

    Args:
        rows: 価格リストの全行（list of dict）

    Returns:
        dict: { order_id: total_price }
    """
    lookup = defaultdict(float)
    for row in rows:
        oid = row.get(COL_ORDER_ID, '').strip()
        if not oid:
            continue
        price    = float(row.get(COL_PRICE,    '0') or '0')
        shipping = float(row.get(COL_SHIPPING, '0') or '0')
        lookup[oid] += price + shipping
    return dict(lookup)


def group_and_classify(rows, price_lookup, price_threshold=1100):
    """
    注文をグループ化・分類する（配送先単位）

    同一配送先の注文をまとめ、金額を合算して分類する。
    同一 order-id が送付リストに複数行ある場合（複数アイテム）、
    金額は1回だけ加算する（price_lookup で既に合算済み）。

    Args:
        rows:            送付リストの全行（list of dict）
        price_lookup:    { order_id: total_price } 価格リストから構築した辞書
        price_threshold: 金額基準（この金額以上→クリックポスト、未満→郵便書簡）

    Returns:
        (clickpost_groups, miniletter_groups, duplicates, skipped_orders)
    """
    raw_groups = {}         # address_key -> group dict
    skipped_orders = []     # price_lookup にない order-id のリスト
    skipped_set = set()     # 重複排除用

    for row in rows:
        try:
            order_id = row.get(COL_ORDER_ID, '').strip()
            if not order_id:
                continue

            # 価格リストに存在しない場合はスキップ
            if order_id not in price_lookup:
                if order_id not in skipped_set:
                    print(f"  スキップ: 価格データなし（order-id={order_id}）")
                    skipped_orders.append(order_id)
                    skipped_set.add(order_id)
                continue

            recipient = row.get(COL_RECIPIENT, '').strip()
            postal    = row.get(COL_POSTAL,    '').strip()
            state     = row.get(COL_STATE,     '').strip()
            city      = row.get(COL_CITY,      '').strip()
            addr1     = row.get(COL_ADDR1,     '').strip()
            addr2     = row.get(COL_ADDR2,     '').strip()
            addr3     = row.get(COL_ADDR3,     '').strip()

            # 重複排除キー（配送先単位）
            key = (postal, recipient, addr1, addr2, addr3)

            if key not in raw_groups:
                raw_groups[key] = {
                    'total_price': 0.0,
                    'order_ids': [],
                    'postal': postal,
                    'name': recipient,
                    'state': state,
                    'city': city,
                    'addr1': addr1,
                    'addr2': addr2,
                    'addr3': addr3,
                }

            g = raw_groups[key]
            # 同一 order-id の金額は1回だけ加算（送付リストに複数行あっても二重カウントしない）
            if order_id not in g['order_ids']:
                g['total_price'] += price_lookup[order_id]
                g['order_ids'].append(order_id)

        except (ValueError, KeyError) as e:
            print(f"  警告: 行の処理でエラー"
                  f"（order-id={row.get(COL_ORDER_ID, '?')}）: {e}")

    # --- 分類（配送先単位で判定）---
    clickpost_groups = []
    miniletter_groups = []
    duplicates = []

    for key, g in raw_groups.items():
        # 複数の異なる order-id が同一配送先に集約された場合は記録
        if len(g['order_ids']) > 1:
            duplicates.append({
                'name':      g['name'],
                'postal':    g['postal'],
                'order_ids': g['order_ids'],
                'count':     len(g['order_ids']),
                'prices':    [price_lookup[oid] for oid in g['order_ids']],
            })

        if g['total_price'] >= price_threshold:
            clickpost_groups.append(g)
        else:
            miniletter_groups.append(g)

    print(f"\n【分類結果】")
    print(f"  クリックポスト : {len(clickpost_groups)} 件")
    print(f"  郵便書簡       : {len(miniletter_groups)} 件")
    if duplicates:
        print(f"  重複注文（同一配送先に複数注文） : {len(duplicates)} 件")
    if skipped_orders:
        print(f"  スキップ（価格データなし）: {len(skipped_orders)} 件")

    return clickpost_groups, miniletter_groups, duplicates, skipped_orders


def write_clickpost_csv(groups, template_path, output_path):
    """クリックポストCSV出力（Shift-JIS）"""

    # template.csv からヘッダー行を取得
    header = None
    if os.path.exists(template_path):
        for enc in ['cp932', 'utf-8-sig', 'utf-8']:
            try:
                with open(template_path, encoding=enc, errors='strict', newline='') as f:
                    reader = csv.reader(f)
                    header = next(reader)
                break
            except (UnicodeDecodeError, StopIteration):
                continue

    if header is None:
        # デフォルトヘッダー
        header = [
            'お届け先郵便番号', 'お届け先氏名', 'お届け先敬称',
            'お届け先住所1行目', 'お届け先住所2行目', 'お届け先住所3行目',
            'お届け先住所4行目', '内容品'
        ]
        print("  警告: template.csvのヘッダーを取得できなかったためデフォルト値を使用します")

    num_cols = len(header)
    overflow_list = []

    with open(output_path, 'w', encoding='cp932', errors='replace', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(header)

        for g in groups:
            postal = format_postal_code(g['postal'])
            name   = to_hankaku(g['name'])

            # 住所をフィールド境界ベースで3行に分割（オーバーフローは次行に繰り越し）
            addr_lines = split_clickpost_address(
                g['state'], g['city'], g['addr1'], g['addr2'], g['addr3']
            )

            # 住所3行目が19単位を超える場合は警告（行4は機能しないため）
            if addr_lines[2]:
                line3_w = sum(char_width(c) for c in addr_lines[2])
                if line3_w > ADDR_MAX_WIDTH:
                    overflow_list.append(
                        f"  警告 住所3行目が{line3_w:.0f}単位（上限{ADDR_MAX_WIDTH}）超過: "
                        f"{g['name']} ({g['postal']})"
                    )

            # CSV行を生成（列数に合わせて初期化）
            row = [''] * num_cols
            if CLICKPOST_COL_POSTAL    < num_cols: row[CLICKPOST_COL_POSTAL]    = postal
            if CLICKPOST_COL_NAME      < num_cols: row[CLICKPOST_COL_NAME]      = name
            if CLICKPOST_COL_HONORIFIC < num_cols: row[CLICKPOST_COL_HONORIFIC] = CLICKPOST_HONORIFIC
            # excel_safe_addr: 数字始まりの住所セルをExcelの日付変換から保護
            if CLICKPOST_COL_ADDR1     < num_cols: row[CLICKPOST_COL_ADDR1]     = excel_safe_addr(addr_lines[0])
            if CLICKPOST_COL_ADDR2     < num_cols: row[CLICKPOST_COL_ADDR2]     = excel_safe_addr(addr_lines[1])
            if CLICKPOST_COL_ADDR3     < num_cols: row[CLICKPOST_COL_ADDR3]     = excel_safe_addr(addr_lines[2])
            if CLICKPOST_COL_ADDR4     < num_cols: row[CLICKPOST_COL_ADDR4]     = ''
            if CLICKPOST_COL_CONTENTS  < num_cols: row[CLICKPOST_COL_CONTENTS]  = CLICKPOST_CONTENTS

            writer.writerow(row)

    for w in overflow_list:
        print(w)

    print(f"  → クリックポストCSV出力: {os.path.basename(output_path)}")


def write_miniletter_excel(groups, template_xlsm_path, output_path):
    """
    郵便書簡Excel出力（openpyxlを使用）

    注意: openpyxlはDrawingオブジェクト（マクロ実行ボタン等）を保持しない。
    出力ファイルでマクロを実行する場合は、Excelの「開発」タブ等から
    マクロを手動で呼び出すこと。
    """
    try:
        import openpyxl
    except ImportError:
        print("  エラー: openpyxlがインストールされていません")
        print("  pip install openpyxl を実行してください")
        return

    n = len(groups)
    print(f"  郵便書簡: {n}件をExcelに書き込みます")

    # テンプレートを読み込む（VBAマクロを保持）
    wb = openpyxl.load_workbook(template_xlsm_path, keep_vba=True)
    ws_input = wb['Input']

    # ── テンプレートの A列 最大行を取得 ──────────────────────────
    template_max_row = 0
    for row_idx in range(1, ws_input.max_row + 1):
        if ws_input['A' + str(row_idx)].value is not None:
            template_max_row = row_idx

    # ── Input シート A列・B列にデータを書き込む ──────────────────
    for i, g in enumerate(groups, start=1):
        postal  = format_postal_code(g['postal'])
        name    = to_hankaku(g['name'])
        address = build_address_string(
            g['state'], g['city'], g['addr1'], g['addr2'], g['addr3']
        )
        # A列: 連番
        ws_input['A' + str(i)] = i
        # B列: 郵便番号\n住所\n\n宛名（様は印刷シートの数式が自動付与）
        ws_input['B' + str(i)] = '{}\n{}\n\n{}'.format(postal, address, name)

    # ── N+1行目以降の A列・B列をクリア（マクロが余分な行を処理しないように）
    clear_end = max(template_max_row, n)
    for i in range(n + 1, clear_end + 1):
        ws_input['A' + str(i)] = None
        ws_input['B' + str(i)] = None

    # ── 印刷シートの調整 ─────────────────────────────────────────
    print_nums = sorted(int(s) for s in wb.sheetnames if s.isdigit())
    current_max = print_nums[-1] if print_nums else 0

    if n < current_max:
        # N+1 以降のシートを削除
        for snum in range(n + 1, current_max + 1):
            sname = str(snum)
            if sname in wb.sheetnames:
                del wb[sname]

    elif n > current_max and current_max > 0:
        # 最後の印刷シートをコピーして追加
        last_ws = wb[str(current_max)]
        for new_num in range(current_max + 1, n + 1):
            new_ws = wb.copy_worksheet(last_ws)
            new_ws.title = str(new_num)
            # 数式内の Input!B{current_max} → Input!B{new_num} に更新
            old_ref = 'Input!B{}'.format(current_max)
            new_ref = 'Input!B{}'.format(new_num)
            for row in new_ws.iter_rows():
                for cell in row:
                    if (isinstance(cell.value, str) and
                            cell.value.startswith('=') and
                            old_ref in cell.value):
                        cell.value = cell.value.replace(old_ref, new_ref)

    wb.save(output_path)
    print(f"  → 郵便書簡Excel出力: {os.path.basename(output_path)}")
    print("  ※ マクロ実行ボタンは出力ファイルに含まれません。マクロは手動で実行してください。")


def write_result_text(clickpost_groups, miniletter_groups, duplicates,
                      skipped_orders, blacklisted_orders, output_path,
                      price_threshold=1100, work_day_name=None):
    """
    結果テキスト出力（UTF-8 BOM）

    出力内容:
    - クリックポスト/郵便書簡 件数
    - スキップした注文（価格データなし）
    - 重複注文コメント（同一配送先に複数注文がある場合）
    - Amazon出荷確認URL（40件ごと）
    """

    def make_urls(groups):
        """グループから出荷確認URLを生成（40件ごと）"""
        all_ids = []
        seen = set()
        for g in groups:
            for oid in g['order_ids']:
                if oid and oid not in seen:
                    all_ids.append(oid)
                    seen.add(oid)

        urls = []
        for i in range(0, max(len(all_ids), 1), ORDERS_PER_URL):
            batch = all_ids[i:i + ORDERS_PER_URL]
            if batch:
                url = BULK_CONFIRM_BASE_URL + ';'.join(batch) + ';'
                urls.append(url)
        return urls

    cp_urls  = make_urls(clickpost_groups)
    ml_urls  = make_urls(miniletter_groups)

    lines = []
    if work_day_name:
        lines.append(f"作業曜日：{work_day_name}曜日（金額基準: {price_threshold}円以上→クリックポスト）")
    lines.append(f"クリックポスト：{len(clickpost_groups)}件")
    lines.append(f"郵便書簡：{len(miniletter_groups)}件")
    if blacklisted_orders:
        # 重複order-idを除いてユニーク件数を算出
        bl_unique = {bl['order_id'] for bl in blacklisted_orders}
        lines.append(f"ブラックリスト除外：{len(bl_unique)}件")
    if skipped_orders:
        lines.append(f"スキップ：{len(skipped_orders)}件")

    # スキップした注文
    if skipped_orders:
        lines.append("")
        lines.append("【スキップ（価格データなし）】")
        for oid in skipped_orders:
            lines.append(f"  {oid}")

    # ブラックリスト除外
    if blacklisted_orders:
        lines.append("")
        lines.append("【ブラックリスト除外】")
        seen_bl = set()
        for bl in blacklisted_orders:
            if bl['order_id'] not in seen_bl:
                lines.append(f"  {bl['order_id']} → {bl['reason']}: {bl['detail']}")
                seen_bl.add(bl['order_id'])

    # 重複注文コメント（同一配送先に複数注文）
    if duplicates:
        lines.append("")
        lines.append("【重複注文（同一配送先に複数注文）】")
        for dup in duplicates:
            lines.append(f"{dup['name']}様（{dup['postal']}）: {dup['count']}件")
            for i, oid in enumerate(dup['order_ids']):
                price = dup['prices'][i]
                kind = 'クリックポスト' if price >= price_threshold else '郵便書簡'
                lines.append(f"  {oid} → {price:.0f}円（{kind}）")

    # クリックポスト URL
    lines.append("")
    lines.append("【クリックポスト URL】")
    if cp_urls:
        for i, url in enumerate(cp_urls, start=1):
            batch_start = (i - 1) * ORDERS_PER_URL + 1
            batch_end   = min(i * ORDERS_PER_URL, len(clickpost_groups))
            lines.append(f"{i}: {url}")
            lines.append(f"   （{batch_start}〜{batch_end}件目）")
    else:
        lines.append("（なし）")

    # 郵便書簡 URL
    lines.append("")
    lines.append("【郵便書簡 URL】")
    if ml_urls:
        for i, url in enumerate(ml_urls, start=1):
            batch_start = (i - 1) * ORDERS_PER_URL + 1
            batch_end   = min(i * ORDERS_PER_URL, len(miniletter_groups))
            lines.append(f"{i}: {url}")
            lines.append(f"   （{batch_start}〜{batch_end}件目）")
    else:
        lines.append("（なし）")

    content = '\n'.join(lines) + '\n'

    # UTF-8 BOM で書き込み（Windows Notepad / Mac テキストエディタ両対応）
    with open(output_path, 'w', encoding='utf-8-sig') as f:
        f.write(content)

    print(f"  → 結果テキスト出力: {os.path.basename(output_path)}")
    print()
    print("=" * 60)
    print(content)
    print("=" * 60)


def main():
    folder = os.path.dirname(os.path.abspath(__file__))

    print("=" * 60)
    print("FBMツール - Amazon FBM注文処理スクリプト")
    print("=" * 60)
    print(f"処理フォルダ: {folder}")

    # --- 設定ファイルの読み込み ---
    input_dir = os.path.join(folder, 'input')
    price_threshold_by_day, day_cutoff_hour = load_config(input_dir)

    # --- 作業曜日・金額基準の決定 ---
    now = datetime.now()
    work_weekday, price_threshold, work_day_name = get_work_day_and_threshold(
        now, price_threshold_by_day, day_cutoff_hour
    )
    print(f"実行日時: {now.strftime('%Y-%m-%d %H:%M')}")
    print(f"作業曜日: {work_day_name}曜日"
          f"{'（' + str(day_cutoff_hour) + '時以降のため翌日扱い）' if now.hour >= day_cutoff_hour else ''}")
    print(f"金額基準: {price_threshold}円以上 → クリックポスト / 未満 → 郵便書簡")
    print()

    # --- 入力ファイルの検索 ---
    send_txt, price_txt, xlsm_path, csv_path = find_input_files(folder)

    if not send_txt:
        print("エラー: 送付リスト（verge-of-lateShipment あり）が見つかりません")
        print("  input/ フォルダに .txt ファイルを2つ入れてください")
        sys.exit(1)
    if not price_txt:
        print("エラー: 価格リスト（verge-of-lateShipment なし）が見つかりません")
        print("  input/ フォルダに .txt ファイルを2つ入れてください")
        sys.exit(1)
    if not xlsm_path:
        print("エラー: .xlsmファイルが見つかりません")
        print("  template/ フォルダに郵便書簡テンプレートを入れてください")
        sys.exit(1)
    if not os.path.exists(csv_path):
        print("警告: template.csvが見つかりません（デフォルトヘッダーを使用）")

    print("入力ファイル:")
    print(f"  送付リスト      : input/{os.path.basename(send_txt)}")
    print(f"  価格リスト      : input/{os.path.basename(price_txt)}")
    print(f"  Excelテンプレート: template/{os.path.basename(xlsm_path)}")
    print(f"  CSVテンプレート  : template/{os.path.basename(csv_path)}")
    print()

    # --- 送付リストの読み込み（発送対象の注文＋住所データ） ---
    print("【送付リスト読み込み】")
    send_rows = read_orders(send_txt)
    if not send_rows:
        print("エラー: 送付リストにデータがありません")
        sys.exit(1)

    # --- 価格リストの読み込み（金額データ） ---
    print("【価格リスト読み込み】")
    price_rows = read_orders(price_txt)
    if not price_rows:
        print("エラー: 価格リストにデータがありません")
        sys.exit(1)

    # --- 価格ルックアップテーブルの構築 ---
    price_lookup = build_price_lookup(price_rows)
    print(f"  価格データ: {len(price_lookup)} 件のorder-id")

    # --- ブラックリスト除外 ---
    blacklist_buyers, blacklist_addrs = load_blacklist(input_dir)
    if blacklist_buyers or blacklist_addrs:
        print(f"\n【ブラックリスト】")
        print(f"  ブラックリスト読み込み: 購入者名 {len(blacklist_buyers)} 件、住所 {len(blacklist_addrs)} 件")
        send_rows, blacklisted_orders = filter_blacklisted_orders(
            send_rows, blacklist_buyers, blacklist_addrs
        )
        bl_unique = {bl['order_id'] for bl in blacklisted_orders}
        if blacklisted_orders:
            print(f"  ブラックリスト除外: {len(bl_unique)} 件")
    else:
        blacklisted_orders = []
        bl_path = os.path.join(input_dir, BLACKLIST_FILENAME)
        if not os.path.exists(bl_path):
            print(f"\nブラックリスト: なし（input/{BLACKLIST_FILENAME} が見つかりません）")

    # --- グループ化・分類 ---
    clickpost_groups, miniletter_groups, duplicates, skipped_orders = \
        group_and_classify(send_rows, price_lookup, price_threshold)

    # --- 出力ファイル名の生成 ---
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    csv_output  = os.path.join(folder, f'output_clickpost_{timestamp}.csv')
    xlsm_output = os.path.join(folder, f'output_miniletter_{timestamp}.xlsm')
    txt_output  = os.path.join(folder, f'output_result_{timestamp}.txt')

    print()
    print("【出力処理】")

    # --- クリックポストCSV ---
    if clickpost_groups:
        write_clickpost_csv(clickpost_groups, csv_path, csv_output)
    else:
        print("  クリックポスト対象なし（CSV出力スキップ）")

    # --- 郵便書簡Excel ---
    if miniletter_groups:
        write_miniletter_excel(miniletter_groups, xlsm_path, xlsm_output)
    else:
        print("  郵便書簡対象なし（Excel出力スキップ）")

    # --- 結果テキスト ---
    write_result_text(clickpost_groups, miniletter_groups, duplicates,
                      skipped_orders, blacklisted_orders, txt_output,
                      price_threshold, work_day_name)

    print()
    print("処理完了！")


if __name__ == '__main__':
    main()
