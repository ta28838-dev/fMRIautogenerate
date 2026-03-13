#!/usr/bin/env python3
"""
Nicolet .e ファイル → 発作時脳波シート 自動入力ツール（GUI版）

使い方:
    VS Codeで▶ボタンを押すだけ
    1. テンプレート .xlsx ファイルを選択（発作2シートを含むもの）
    2. .e ファイルを複数選択
    3. 保存先 .xlsx ファイル名を指定
    4. .eファイルごとにシートが作成され、C列にTime of Dayが書き込まれる

ラベルルール:
    Aa → C3（Aの上段）, Ab → C4（Aの下段）
    Ba → C5（Bの上段）, Bb → C6（Bの下段）
    ... Na → C29（Nの上段）, Nb → C30（Nの下段）

必要ライブラリ:
    pip install openpyxl
"""

import struct
import sys
import os
from datetime import datetime, timedelta
from tkinter import Tk, filedialog, messagebox

try:
    from openpyxl import load_workbook
except ImportError:
    print("openpyxl が必要です。以下を実行してください:")
    print("  pip install openpyxl")
    sys.exit(1)


# ============================================================
# ラベル → 行番号マッピング
# Aa=3, Ab=4, Ba=5, Bb=6, ... Na=29, Nb=30
# ============================================================

LABEL_TO_ROW = {}
for i, ch in enumerate('ABCDEFGHIJKLMN'):
    LABEL_TO_ROW[ch + 'a'] = 3 + i * 2      # 上段
    LABEL_TO_ROW[ch + 'b'] = 3 + i * 2 + 1  # 下段


# ============================================================
# Nicolet .e パーサー
# ============================================================

EVENT_GUID = bytes([
    0x80, 0xf6, 0x99, 0xb7, 0xa4, 0x72, 0xd3, 0x11,
    0x93, 0xd3, 0x00, 0x50, 0x04, 0x00, 0xc1, 0x48
])
RECORD_SIZE = 272


def ole_to_datetime(ole_date):
    base = datetime(1899, 12, 30)
    return base + timedelta(days=ole_date)


def find_event_data_offset(data):
    num_entries = struct.unpack_from('<I', data, 16)[0]
    data_index_offset = struct.unpack_from('<Q', data, 24)[0]

    event_data_idx = None
    table_start = 172
    for i in range(num_entries):
        entry_offset = table_start + i * 84
        if entry_offset + 84 > len(data):
            break
        idx = struct.unpack_from('<I', data, entry_offset)[0]
        name_bytes = data[entry_offset + 4: entry_offset + 84]
        try:
            name = name_bytes.decode('utf-16-le').split('\x00')[0]
        except:
            continue
        if name == 'EventData':
            event_data_idx = idx
            break

    if event_data_idx is None:
        raise ValueError("EventDataセクションが見つかりません")

    idx_data = data[data_index_offset:]
    for i in range(0, min(len(idx_data), 100000) - 16, 4):
        val = struct.unpack_from('<I', idx_data, i)[0]
        if val == event_data_idx:
            file_offset = struct.unpack_from('<Q', idx_data, i + 4)[0]
            if 0 < file_offset < len(data):
                if data[file_offset:file_offset + 16] == EVENT_GUID:
                    return file_offset

    pos = 0
    while True:
        pos = data.find(EVENT_GUID, pos)
        if pos == -1:
            break
        next_pos = data.find(EVENT_GUID, pos + RECORD_SIZE - 10)
        if next_pos != -1 and next_pos - pos == RECORD_SIZE:
            return pos
        pos += 1

    raise ValueError("EventDataレコードが見つかりません")


def extract_markers(filepath):
    with open(filepath, 'rb') as f:
        data = f.read()

    ed_start = find_event_data_offset(data)
    ed_data = data[ed_start:]

    all_positions = []
    start = 0
    while True:
        pos = ed_data.find(EVENT_GUID, start)
        if pos == -1 or pos > 1000000:
            break
        all_positions.append(pos)
        start = pos + 1

    positions = [all_positions[0]] if all_positions else []
    for i in range(1, len(all_positions)):
        if all_positions[i] - all_positions[i - 1] == RECORD_SIZE:
            positions.append(all_positions[i])
        else:
            break

    if not positions:
        return [], None

    ref_ts = struct.unpack_from('<d', ed_data, positions[0] + 32)[0]
    ref_dt = ole_to_datetime(ref_ts)

    markers = []
    for pos in positions:
        record = ed_data[pos:pos + RECORD_SIZE]
        if len(record) < RECORD_SIZE:
            break

        ts = struct.unpack_from('<d', record, 32)[0]
        frac_sec = struct.unpack_from('<d', record, 40)[0]

        try:
            label = record[264:272].decode('utf-16-le').split('\x00')[0]
        except:
            label = ""

        if not label or label in ['Nicolet', 'Natus']:
            continue

        dt = ole_to_datetime(ts) + timedelta(seconds=frac_sec)

        markers.append({
            'label': label,
            'datetime': dt,
        })

    return markers, ref_dt


# ============================================================
# シートへの書き込み
# ============================================================

def datetime_to_excel_time(dt):
    """datetime → Excel時刻シリアル値（0〜1の小数）"""
    total_seconds = dt.hour * 3600 + dt.minute * 60 + dt.second + dt.microsecond / 1e6
    return total_seconds / 86400.0


def fill_sheet(ws, markers, template_ws):
    """テンプレートシートにマーカーデータを書き込む"""

    # D列の数式を修正（C列が空のとき #VALUE! にならないよう空チェック追加）
    for row in range(3, 31):
        ws.cell(row=row, column=4).value = f'=IF(C{row}="","",C{row}-$C$1)'

    # C列にTime of Dayを書き込む
    written = []
    skipped = []
    for marker in markers:
        label = marker['label']
        if label not in LABEL_TO_ROW:
            skipped.append(label)
            continue
        row = LABEL_TO_ROW[label]
        c_cell = ws.cell(row=row, column=3)
        c_cell.value = datetime_to_excel_time(marker['datetime'])
        # フォーマットはテンプレートから引き継がれるが念のため設定
        c_cell.number_format = 'h:mm:ss.00'
        written.append(label)
    # 条件付き書式をテンプレートからコピー
    for cf_range, rules in template_ws.conditional_formatting._cf_rules.items():
        for rule in rules:
            ws.conditional_formatting.add(cf_range, rule)

    return written, skipped


# ============================================================
# GUI メイン
# ============================================================

def main():
    root = Tk()
    root.withdraw()

    # 1. テンプレート .xlsx 選択
    template_path = filedialog.askopenfilename(
        title="テンプレート Excel ファイルを選択（発作2シートを含むもの）",
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
    )
    if not template_path:
        messagebox.showinfo("キャンセル", "テンプレートが選択されませんでした。")
        return

    # 2. .e ファイル選択（複数可）
    e_files = filedialog.askopenfilenames(
        title="Nicolet .e ファイルを選択（複数可）",
        filetypes=[("Nicolet EEG files", "*.e"), ("All files", "*.*")],
    )
    if not e_files:
        messagebox.showinfo("キャンセル", "ファイルが選択されませんでした。")
        return

    # 3. 保存先選択
    output_path = filedialog.asksaveasfilename(
        title="出力ファイルを保存",
        defaultextension=".xlsx",
        initialfile="seizure_output.xlsx",
        filetypes=[("Excel files", "*.xlsx")],
    )
    if not output_path:
        messagebox.showinfo("キャンセル", "保存先が選択されませんでした。")
        return

    # 4. テンプレート読み込み
    print(f"\nテンプレート読み込み: {template_path}")
    try:
        wb = load_workbook(template_path)
    except Exception as e:
        messagebox.showerror("エラー", f"テンプレート読み込みエラー:\n{e}")
        return

    if '発作2' not in wb.sheetnames:
        messagebox.showerror("エラー", "テンプレートに「発作2」シートが見つかりません。")
        return

    template_ws = wb['発作2']

    # 5. 各 .e ファイルを処理
    print(f"処理開始: {len(e_files)} ファイル")
    print("=" * 60)

    errors = []
    results = []

    for filepath in e_files:
        filename = os.path.basename(filepath)
        import re
        base_name = os.path.splitext(filename)[0]
        match = re.search(r'SZ(\d+)', base_name, re.IGNORECASE)
        sheet_name = f"発作{int(match.group(1))}" if match else base_name[:31]
        try:
            markers, rec_start = extract_markers(filepath)
            print(f"  ✓ {filename}: {len(markers)} マーカー検出")

            # テンプレートシートをコピー
            new_ws = wb.copy_worksheet(template_ws)
            new_ws.title = sheet_name

            # データ書き込み
            written, skipped = fill_sheet(new_ws, markers, template_ws)
            print(f"    書き込み: {written}")
            if skipped:
                print(f"    スキップ（マッピング外ラベル）: {skipped}")

            results.append((filename, len(written), skipped))

        except Exception as e:
            errors.append((filename, str(e)))
            print(f"  ✗ {filename}: エラー - {e}")

    # 6. テンプレートシート（発作2）を削除
    wb.remove(template_ws)

    # 7. 保存
    if results:
        wb.save(output_path)
        print("=" * 60)
        print(f"\n保存完了: {output_path}")

        msg = f"処理完了!\n\n成功: {len(results)} ファイル\n"
        for fname, n_written, skipped in results:
            msg += f"\n  {fname}: {n_written} 件書き込み"
            if skipped:
                msg += f"\n    スキップ: {skipped}"
        if errors:
            msg += f"\n\nエラー: {len(errors)} ファイル"
            for fname, err in errors:
                msg += f"\n  {fname}: {err}"
        msg += f"\n\n保存先: {output_path}"
        messagebox.showinfo("完了", msg)
    else:
        messagebox.showerror("エラー", "すべてのファイルでエラーが発生しました。")

    root.destroy()


if __name__ == '__main__':
    main()
