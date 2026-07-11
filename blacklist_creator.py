#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ブラックリスト作成ツール

注文番号をまとめたExcelファイルから、注文情報TSVを検索し、
ブラックリスト用のExcelファイル（input/blacklist.xlsx）を生成します。

使用方法:
    1. このスクリプトと同じフォルダに注文番号を記載した.xlsxファイルを配置
       （A列に注文番号、ヘッダーなし）
    2. python blacklist_creator.py を実行
    3. input/blacklist.xlsx が生成される

必要なライブラリ:
    openpyxl（pip install openpyxl）
"""

import os
import sys
import csv
import re


# ============================================================
# 設定
# ============================================================

# Amazon TSV カラム名
COL_ORDER_ID  = 'order-id'
COL_RECIPIENT = 'recipient-name'
COL_BUYER     = 'buyer-name'
COL_POSTAL    = 'ship-postal-code'
COL_STATE     = 'ship-state'
COL_CITY      = 'ship-city'
COL_ADDR1     = 'ship-address-1'
COL_ADDR2     = 'ship-address-2'
COL_ADDR3     = 'ship-address-3'

# 出力先
OUTPUT_DIR  = 'input'
OUTPUT_FILE = 'blacklist.xlsx'


# ============================================================
# ユーティリティ関数（FBM_tool.py と同等）
# ============================================================

def to_hankaku(text):
    """数字とアルファベットのみ半角変換"""
    if not text:
        return text or ''
    result = []
    for ch in text:
        code = ord(ch)
        if 0xFF10 <= code <= 0xFF19:
            result.append(chr(code - 0xFEE0))
        elif 0xFF21 <= code <= 0xFF3A:
            result.append(chr(code - 0xFEE0))
        elif 0xFF41 <= code <= 0xFF5A:
            result.append(chr(code - 0xFEE0))
        else:
            result.append(ch)
    return ''.join(result)


def format_postal_code(postal):
    """郵便番号をXXX-XXXX形式に変換"""
    if not postal:
        return postal or ''
    digits = re.sub(r'[^0-9]', '', postal)
    if len(digits) == 7:
        return digits[:3] + '-' + digits[3:]
    return postal


def build_address_string(*parts):
    """住所パーツを連結（空のパーツはスキップ、半角変換適用、スペース区切り）"""
    non_empty = [to_hankaku(p.strip()) for p in parts if p and p.strip()]
    return ' '.join(non_empty)


def normalize_japanese_address(text):
    """
    住所の揺らぎを吸収するための正規化

    変換例:
        "東京都新宿区西新宿1丁目2番地3号 〇〇マンション101号室"
        → "東京都新宿区西新宿1-2-3-101"
    """
    if not text:
        return ''

    s = to_hankaku(text.strip())

    # 全角ハイフン類を半角に統一
    s = re.sub(r'[ー－―‐–—]', '-', s)
    s = s.replace('\u3000', ' ')

    # 日本語住所サフィックスを数字-数字形式に変換
    s = re.sub(r'(\d+)\s*丁目\s*(\d+)\s*番地?\s*(\d+)\s*号?(?!室)', r'\1-\2-\3', s)
    s = re.sub(r'(\d+)\s*丁目\s*(\d+)\s*番地?', r'\1-\2', s)
    s = re.sub(r'(\d+)\s*丁目', r'\1-', s)
    s = re.sub(r'(\d+)\s*番地?\s*(\d+)\s*号?(?!室)', r'\1-\2', s)
    s = re.sub(r'(\d+)\s*番地', r'\1', s)

    # 建物名を除去し、部屋番号を保持する
    room_number = None

    room_match = re.search(r'(\d+)\s*号室', s)
    if room_match:
        room_number = room_match.group(1)
        s = s[:room_match.start()] + s[room_match.end():]

    # 建物名パターン: カタカナ2文字以上を含むブロック
    bldg_with_room = re.search(
        r'\s+[^\d\s]*[ァ-ヴー]{2,}[^\d]*?\s*(\d+)\s*号?\s*$', s
    )
    if bldg_with_room:
        if room_number is None:
            room_number = bldg_with_room.group(1)
        s = s[:bldg_with_room.start()]
    else:
        bldg_only = re.search(
            r'\s+[^\d\s]*[ァ-ヴー]{2,}[^\d]*$', s
        )
        if bldg_only:
            s = s[:bldg_only.start()]

    if room_number:
        s = s.rstrip(' -') + '-' + room_number

    s = re.sub(r'-{2,}', '-', s)
    s = re.sub(r'-\s+', '-', s)
    s = s.rstrip('-')
    s = re.sub(r'\s+', ' ', s).strip()
    s = s.lower()

    return s


# ============================================================
# メイン処理
# ============================================================

def find_input_excel(folder):
    """
    ツールと同じフォルダにある注文番号Excelファイルを検出する

    blacklist.xlsx および output_* を除外し、残りの .xlsx を入力として扱う。
    """
    candidates = []
    for f in os.listdir(folder):
        if not f.lower().endswith('.xlsx'):
            continue
        if f.lower() == OUTPUT_FILE.lower():
            continue
        if f.lower().startswith('output_'):
            continue
        candidates.append(os.path.join(folder, f))

    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]

    # 複数ある場合は最新のファイルを使用
    return max(candidates, key=os.path.getmtime)


def read_order_numbers(excel_path):
    """注文番号ExcelのA列から注文番号を読み取る（ヘッダーなし）"""
    import openpyxl

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    ws = wb.active

    order_numbers = []
    for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
        val = row[0]
        if val is not None:
            order_num = str(val).strip()
            if order_num:
                order_numbers.append(order_num)

    wb.close()
    return order_numbers


def find_tsv_files_recursive(root_folder):
    """ルートフォルダ以下を再帰的に探索し、TSVファイル(.txt)のパスを返す"""
    tsv_files = []
    for dirpath, dirnames, filenames in os.walk(root_folder):
        for f in filenames:
            if f.lower().endswith('.txt'):
                tsv_files.append(os.path.join(dirpath, f))
    return tsv_files


def read_tsv_file(filepath):
    """TSVファイルを読み込む（エンコーディング自動判定）"""
    encodings = ['cp932', 'utf-8-sig', 'utf-8', 'latin-1']

    for enc in encodings:
        try:
            with open(filepath, encoding=enc, errors='strict', newline='') as f:
                reader = csv.DictReader(f, delimiter='\t')
                rows = list(reader)
            if rows and COL_ORDER_ID in rows[0]:
                return rows
        except (UnicodeDecodeError, UnicodeError):
            continue
        except Exception:
            continue

    # フォールバック
    try:
        with open(filepath, encoding='cp932', errors='replace', newline='') as f:
            reader = csv.DictReader(f, delimiter='\t')
            rows = list(reader)
        if rows and COL_ORDER_ID in rows[0]:
            return rows
    except Exception:
        pass

    return []


def load_all_order_data(tsv_files):
    """全TSVファイルを読み込み、order-idでインデックスした辞書を返す"""
    order_data = {}
    files_loaded = 0

    for path in tsv_files:
        rows = read_tsv_file(path)
        if not rows:
            continue
        files_loaded += 1
        for row in rows:
            oid = row.get(COL_ORDER_ID, '').strip()
            if oid and oid not in order_data:
                order_data[oid] = row

    print(f"  TSVファイル読み込み: {files_loaded} ファイル、{len(order_data)} 件の注文データ")
    return order_data


def create_blacklist(order_numbers, order_data, output_path):
    """ブラックリストExcelを生成する"""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ブラックリスト'

    # ヘッダー
    headers = ['郵便番号', '住所', '正規化住所', '配送先名前', '購入者名前', '注文番号']
    ws.append(headers)

    found_count = 0
    not_found = []

    for order_num in order_numbers:
        row = order_data.get(order_num)
        if row is None:
            not_found.append(order_num)
            continue

        found_count += 1

        postal = format_postal_code(row.get(COL_POSTAL, '').strip())
        state = row.get(COL_STATE, '').strip()
        city = row.get(COL_CITY, '').strip()
        addr1 = row.get(COL_ADDR1, '').strip()
        addr2 = row.get(COL_ADDR2, '').strip()
        addr3 = row.get(COL_ADDR3, '').strip()
        recipient = row.get(COL_RECIPIENT, '').strip()
        buyer = row.get(COL_BUYER, '').strip()

        # 住所を結合
        full_address = build_address_string(state, city, addr1, addr2, addr3)
        # 正規化住所
        normalized = normalize_japanese_address(full_address)

        ws.append([postal, full_address, normalized, recipient, buyer, order_num])

    # 列幅の調整
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 50
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 25

    # 出力ディレクトリが存在しない場合は作成
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.isdir(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    wb.save(output_path)

    print(f"\n【結果】")
    print(f"  入力注文番号: {len(order_numbers)} 件")
    print(f"  ブラックリスト登録: {found_count} 件")
    if not_found:
        print(f"  見つからなかった注文番号: {len(not_found)} 件")
        for nf in not_found:
            print(f"    {nf}")
    print(f"\n  → 出力: {output_path}")


def main():
    folder = os.path.dirname(os.path.abspath(__file__))

    print("=" * 60)
    print("ブラックリスト作成ツール")
    print("=" * 60)
    print(f"処理フォルダ: {folder}")
    print()

    # --- 入力Excelの検索 ---
    input_excel = find_input_excel(folder)
    if not input_excel:
        print("エラー: 注文番号を記載した .xlsx ファイルが見つかりません")
        print("  このスクリプトと同じフォルダに .xlsx ファイルを配置してください")
        print("  （A列に注文番号、ヘッダーなし）")
        sys.exit(1)

    print(f"入力ファイル: {os.path.basename(input_excel)}")

    # --- 注文番号の読み込み ---
    try:
        import openpyxl
    except ImportError:
        print("エラー: openpyxlがインストールされていません")
        print("  pip install openpyxl を実行してください")
        sys.exit(1)

    order_numbers = read_order_numbers(input_excel)
    if not order_numbers:
        print("エラー: 注文番号が見つかりません")
        print("  Excelファイルの A列に注文番号を記載してください")
        sys.exit(1)

    print(f"注文番号: {len(order_numbers)} 件")
    print()

    # --- TSVファイルの検索と読み込み ---
    print("【注文データ検索】")
    tsv_files = find_tsv_files_recursive(folder)
    if not tsv_files:
        print("エラー: .txt ファイル（注文情報TSV）が見つかりません")
        sys.exit(1)

    print(f"  .txt ファイル検出: {len(tsv_files)} ファイル")
    order_data = load_all_order_data(tsv_files)

    if not order_data:
        print("エラー: 注文データが読み込めませんでした")
        sys.exit(1)

    # --- ブラックリスト生成 ---
    output_path = os.path.join(folder, OUTPUT_DIR, OUTPUT_FILE)
    create_blacklist(order_numbers, order_data, output_path)

    print()
    print("処理完了！")


if __name__ == '__main__':
    main()
