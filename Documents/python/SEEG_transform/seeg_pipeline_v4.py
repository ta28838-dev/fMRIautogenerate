#!/usr/bin/env python3
"""
SEEG 一括処理パイプライン v4
=========================
.e ファイル群 → Excel(xlsm上書き) → PPTX(上書き) を1画面GUIで一括実行

v3からの主な変更点:
  - xlsmファイルを直接上書き（出力Excel指定が不要に）
  - テンプレートシートを「発作」に変更（発作1との名前衝突を回避）
  - 既存「発作〇」シートを実行前に全削除して再生成
  - PPTXも同一ファイルに上書き（出力PPTX指定が不要に）
  - 実行前に既存の「発作〇」タイトルのスライドを削除して再生成
  - GUIを5行→3行にスリム化、.xlsm対応

必要ライブラリ:
    pip install openpyxl python-pptx lxml Pillow
"""

import struct, sys, os, re, shutil, tempfile, zipfile, uuid, datetime, platform
from datetime import datetime as dt, timedelta
import tkinter as tk
from tkinter import filedialog, scrolledtext, ttk

try:
    from openpyxl import load_workbook
    from lxml import etree
    from pptx import Presentation
    from pptx.dml.color import RGBColor
except ImportError as e:
    import tkinter.messagebox as mb
    mb.showerror("依存ライブラリ不足", f"{e}\npip install openpyxl python-pptx lxml Pillow")
    sys.exit(1)


# ================================================================
# 定数（v3から変更なし）
# ================================================================

LABEL_TO_ROW = {}
for _i, _ch in enumerate('ABCDEFGHIJKLMN'):
    LABEL_TO_ROW[_ch + 'a'] = 3 + _i * 2
    LABEL_TO_ROW[_ch + 'b'] = 3 + _i * 2 + 1

EVENT_GUID = bytes([0x80,0xf6,0x99,0xb7,0xa4,0x72,0xd3,0x11,
                    0x93,0xd3,0x00,0x50,0x04,0x00,0xc1,0x48])
RECORD_SIZE = 272

CIRCLED_TO_LETTER = {chr(c): chr(c - 0x24B6 + ord('A')) for c in range(0x24B6, 0x24CF+1)}

TRIANGLE_W, TRIANGLE_H = 165735, 142875
MARKER_OFFSET_X, MARKER_OFFSET_Y = 160000, -60000

RANK_COLORS = [
    (0xFF, 0x00, 0x00),  # 1位: 赤
    (0xFF, 0x86, 0x0D),  # 2位: オレンジ
    (0xFF, 0xD3, 0x19),  # 3位: ゴールド
    (0xFF, 0xFF, 0x66),  # 4位: 黄
    (0xFF, 0xFF, 0xE1),  # 5位以降: 淡黄
]

NS_P   = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A   = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R   = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_A16 = 'http://schemas.microsoft.com/office/drawing/2014/main'

TABLE_X           = 50000
TABLE_Y           = 2950000
TABLE_IMG_W       = 2900000
TABLE_IMG_H       = 3700000
HEADER_COLOR_RGB  = (0xE8, 0x83, 0x3A)
NO_DATA_ROW_COLOR = 'FFD8CC'

TEMPLATE_SHEET = '発作'   # v4: テンプレートシート名を定数化（発作1との衝突回避）

if platform.system() == 'Windows':
    JP_FONT_CANDIDATES = [
        'C:/Windows/Fonts/meiryo.ttc',
        'C:/Windows/Fonts/msgothic.ttc',
        'C:/Windows/Fonts/YuGothM.ttc',
        'C:/Windows/Fonts/arial.ttf',
    ]
else:
    JP_FONT_CANDIDATES = [
        '/usr/share/fonts/opentype/ipafont-gothic/ipagp.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    ]


# ================================================================
# Part 1: Nicolet .e → Excel
# ================================================================

def ole_to_datetime(ole_date):
    return dt(1899,12,30) + timedelta(days=ole_date)

def find_event_data_offset(data):
    num_entries = struct.unpack_from('<I', data, 16)[0]
    data_index_offset = struct.unpack_from('<Q', data, 24)[0]
    event_data_idx = None
    table_start = 172
    for i in range(num_entries):
        eo = table_start + i*84
        if eo+84 > len(data): break
        idx = struct.unpack_from('<I', data, eo)[0]
        try:
            name = data[eo+4:eo+84].decode('utf-16-le').split('\x00')[0]
        except: continue
        if name == 'EventData':
            event_data_idx = idx; break
    if event_data_idx is None:
        raise ValueError("EventDataセクションが見つかりません")
    idx_data = data[data_index_offset:]
    for i in range(0, min(len(idx_data),100000)-16, 4):
        val = struct.unpack_from('<I', idx_data, i)[0]
        if val == event_data_idx:
            fo = struct.unpack_from('<Q', idx_data, i+4)[0]
            if 0 < fo < len(data) and data[fo:fo+16] == EVENT_GUID:
                return fo
    pos = 0
    while True:
        pos = data.find(EVENT_GUID, pos)
        if pos == -1: break
        nxt = data.find(EVENT_GUID, pos+RECORD_SIZE-10)
        if nxt != -1 and nxt-pos == RECORD_SIZE: return pos
        pos += 1
    raise ValueError("EventDataレコードが見つかりません")

def extract_markers(filepath):
    with open(filepath,'rb') as f:
        data = f.read()
    ed_start = find_event_data_offset(data)
    ed_data = data[ed_start:]
    all_pos, start = [], 0
    while True:
        p = ed_data.find(EVENT_GUID, start)
        if p == -1 or p > 1000000: break
        all_pos.append(p); start = p+1
    positions = [all_pos[0]] if all_pos else []
    for i in range(1, len(all_pos)):
        if all_pos[i]-all_pos[i-1] == RECORD_SIZE: positions.append(all_pos[i])
        else: break
    if not positions: return [], None
    markers = []
    for pos in positions:
        rec = ed_data[pos:pos+RECORD_SIZE]
        if len(rec) < RECORD_SIZE: break
        ts   = struct.unpack_from('<d', rec, 32)[0]
        frac = struct.unpack_from('<d', rec, 40)[0]
        try:    label = rec[264:272].decode('utf-16-le').split('\x00')[0]
        except: label = ""
        if not label or label in ['Nicolet','Natus']: continue
        markers.append({'label': label, 'datetime': ole_to_datetime(ts)+timedelta(seconds=frac)})
    return markers, None

def datetime_to_excel_time(d):
    t = d.hour*3600 + d.minute*60 + d.second + d.microsecond/1e6
    return t/86400.0

def fill_sheet(ws, markers, template_ws):
    for row in range(3,31):
        ws.cell(row=row, column=4).value = f'=IF(C{row}="","",C{row}-$C$1)'
    written, skipped = [], []
    for m in markers:
        lbl = m['label']
        if lbl not in LABEL_TO_ROW: skipped.append(lbl); continue
        c = ws.cell(row=LABEL_TO_ROW[lbl], column=3)
        c.value = datetime_to_excel_time(m['datetime'])
        c.number_format = 'h:mm:ss.00'
        written.append(lbl)
    for cf_range, rules in template_ws.conditional_formatting._cf_rules.items():
        for rule in rules:
            ws.conditional_formatting.add(cf_range, rule)
    return written, skipped

# ----------------------------------------------------------------
# v4変更: output_xlsx引数を削除、xlsmを直接上書き
# ----------------------------------------------------------------
def run_e_to_excel(xlsm_file, e_files, log):
    """
    v4: xlsmファイルに直接上書き保存。
    - keep_vba=True でVBAバイナリを保持
    - TEMPLATE_SHEET（発作1）をテンプレートとして使用
    - 既存の「発作〇」シート（発作1以外）を全削除してから再生成
    """
    log("=== Step 1: .e → Excel (xlsm上書き) ===")
    wb = load_workbook(xlsm_file)

    if TEMPLATE_SHEET not in wb.sheetnames:
        raise ValueError(f"xlsmに「{TEMPLATE_SHEET}」シートがありません")
    template_ws = wb[TEMPLATE_SHEET]

    # v4: 既存の「発作〇」シート（テンプレート「発作」以外）を全削除
    sheets_to_delete = [s for s in wb.sheetnames
                        if re.match(r'^発作\d+$', s)]
    for s in sheets_to_delete:
        wb.remove(wb[s])
        log(f"  削除: {s}")

    results, errors = [], []
    for fp in e_files:
        fn = os.path.basename(fp)
        base = os.path.splitext(fn)[0]
        m = re.search(r'SZ(\d+)', base, re.IGNORECASE)
        sheet_name = f"発作{int(m.group(1))}" if m else base[:31]
        try:
            markers, _ = extract_markers(fp)
            log(f"  ✓ {fn}: {len(markers)} マーカー検出")

            # v4: テンプレート「発作」からコピーして発作Nシートを作成
            new_ws = wb.copy_worksheet(template_ws)
            new_ws.title = sheet_name

            written, skipped = fill_sheet(new_ws, markers, template_ws)
            log(f"    書き込み: {written}")
            if skipped: log(f"    スキップ: {skipped}")
            results.append((fn, len(written), skipped))
        except Exception as e:
            errors.append((fn, str(e)))
            log(f"  ✗ {fn}: {e}")

    # v4: 同一ファイルに上書き保存（output_xlsxは不要）
    wb.save(xlsm_file)
    log(f"  → xlsm上書き保存: {xlsm_file}")
    return results, errors


# ================================================================
# Part 2: Excel → PPTX
# ================================================================

def hex_to_rgb(hex_str):
    return (int(hex_str[0:2],16), int(hex_str[2:4],16), int(hex_str[4:6],16))

def render_table_image(excel_file, sheet_name, output_path):
    """Excel COMでシートの表範囲を図としてコピー→PNG保存"""
    import win32com.client, win32clipboard
    from PIL import Image
    import io, time

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(os.path.abspath(excel_file))
        ws = wb.Sheets(sheet_name)
        ws.Range("A1:E30").CopyPicture(Format=2)
        time.sleep(0.3)
        win32clipboard.OpenClipboard()
        try:
            data = win32clipboard.GetClipboardData(win32clipboard.CF_DIB)
        finally:
            win32clipboard.CloseClipboard()
        img = Image.open(io.BytesIO(data))
        img.save(output_path, 'PNG')
        wb.Close(False)
    finally:
        excel.Quit()

def make_pic_xml(x, y, cx, cy, pic_id, r_id, img_name):
    return f'''<p:pic xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">
  <p:nvPicPr>
    <p:cNvPr id="{pic_id}" name="{img_name}">
      <a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}">
        <a16:creationId xmlns:a16="{NS_A16}" id="{make_creation_id()}"/>
      </a:ext></a:extLst>
    </p:cNvPr>
    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
    <p:nvPr/>
  </p:nvPicPr>
  <p:blipFill>
    <a:blip r:embed="{r_id}"/>
    <a:stretch><a:fillRect/></a:stretch>
  </p:blipFill>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
  </p:spPr>
</p:pic>'''

def make_creation_id():
    return '{' + str(uuid.uuid4()).upper() + '}'

def make_triangle_sp(x, y, w, h, rgb_hex, sp_id):
    return f'''<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">
  <p:nvSpPr>
    <p:cNvPr id="{sp_id}" name="二等辺三角形 {sp_id - 1}">
      <a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}">
        <a16:creationId xmlns:a16="{NS_A16}" id="{make_creation_id()}"/>
      </a:ext></a:extLst>
    </p:cNvPr>
    <p:cNvSpPr/><p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="triangle"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{rgb_hex}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:style>
    <a:lnRef idx="2"><a:schemeClr val="accent6"><a:shade val="50000"/></a:schemeClr></a:lnRef>
    <a:fillRef idx="1"><a:schemeClr val="accent6"/></a:fillRef>
    <a:effectRef idx="0"><a:schemeClr val="accent6"/></a:effectRef>
    <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
  </p:style>
  <p:txBody>
    <a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/>
    <a:p><a:pPr algn="ctr"/>
      <a:endParaRPr kumimoji="1" lang="ja-JP" altLang="en-US" sz="800" dirty="0">
        <a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
        <a:latin typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/>
        <a:cs typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/>
      </a:endParaRPr>
    </a:p>
  </p:txBody>
</p:sp>'''

def make_textbox_sp(x, y, text, sp_id):
    tw = 235963 if len(text) <= 1 else 364202
    th = 215444
    return f'''<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">
  <p:nvSpPr>
    <p:cNvPr id="{sp_id}" name="テキスト ボックス {sp_id - 1}">
      <a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}">
        <a16:creationId xmlns:a16="{NS_A16}" id="{make_creation_id()}"/>
      </a:ext></a:extLst>
    </p:cNvPr>
    <p:cNvSpPr txBox="1"/><p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{tw}" cy="{th}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="none" rtlCol="0"><a:spAutoFit/></a:bodyPr>
    <a:lstStyle/>
    <a:p><a:pPr algn="ctr"/>
      <a:r><a:rPr kumimoji="1" lang="en-US" altLang="ja-JP" sz="800" dirty="0">
          <a:latin typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/>
          <a:cs typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/>
        </a:rPr><a:t>{text}</a:t></a:r>
    </a:p>
  </p:txBody>
</p:sp>'''

def make_marker_group(abs_x, abs_y, tri_w, tri_h, rgb_hex, text, grp_id):
    tw = 235963 if len(text) <= 1 else 364202
    th = 215444
    grp_w = max(tri_w, tw)
    grp_h = max(tri_h, th)
    tri_local_x = (grp_w - tri_w) // 2
    tri_local_y = grp_h - tri_h
    tri_sp = make_triangle_sp(tri_local_x, tri_local_y, tri_w, tri_h, rgb_hex, grp_id+1)
    txt_sp = make_textbox_sp(0, 0, text, grp_id+2)
    return f'''<p:grpSp xmlns:p="{NS_P}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">
  <p:nvGrpSpPr>
    <p:cNvPr id="{grp_id}" name="グループ化 {grp_id - 1}">
      <a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}">
        <a16:creationId xmlns:a16="{NS_A16}" id="{make_creation_id()}"/>
      </a:ext></a:extLst>
    </p:cNvPr>
    <p:cNvGrpSpPr/><p:nvPr/>
  </p:nvGrpSpPr>
  <p:grpSpPr>
    <a:xfrm>
      <a:off x="{abs_x}" y="{abs_y}"/><a:ext cx="{grp_w}" cy="{grp_h}"/>
      <a:chOff x="0" y="0"/><a:chExt cx="{grp_w}" cy="{grp_h}"/>
    </a:xfrm>
  </p:grpSpPr>
  {tri_sp}
  {txt_sp}
</p:grpSp>'''

def lerp_color(c1, c2, t):
    return tuple(int(a + (b - a) * t) for a, b in zip(c1, c2))

def time_s_to_color(time_s, t_min, t_mid, t_max):
    COLOR_MIN = (0xFF, 0x00, 0x00)
    COLOR_MID = (0xFF, 0x86, 0x0D)
    COLOR_MAX = (0xFF, 0xFF, 0xE1)
    if t_max == t_min:
        return COLOR_MIN
    if time_s <= t_mid:
        t = (time_s - t_min) / (t_mid - t_min) if t_mid != t_min else 0.0
        return lerp_color(COLOR_MIN, COLOR_MID, t)
    else:
        t = (time_s - t_mid) / (t_max - t_mid) if t_max != t_mid else 1.0
        return lerp_color(COLOR_MID, COLOR_MAX, t)

def assign_rank_colors(seizure_data):
    if not seizure_data: return seizure_data
    times = [d['time_s'] for d in seizure_data]
    t_min = min(times)
    t_max = max(times)
    t_mid = sorted(times)[len(times) // 2]
    for d in seizure_data:
        d['color'] = time_s_to_color(d['time_s'], t_min, t_mid, t_max)
    return seizure_data

def extract_electrode_positions(pptx_file):
    prs = Presentation(pptx_file)
    slide = prs.slides[0]   # v4: 明示的に1枚目を使用
    positions = {'upper':{}, 'lower':{}}
    for shape in slide.shapes:
        if shape.shape_type == 6 and shape.width == 441146 and shape.height == 400110:
            label = color_cat = None
            for child in shape.shapes:
                if hasattr(child, 'text_frame'):
                    for para in child.text_frame.paragraphs:
                        for run in para.runs:
                            t = run.text.strip()
                            if t in CIRCLED_TO_LETTER:
                                label = CIRCLED_TO_LETTER[t]
                                try:
                                    rgb = str(run.font.color.rgb)
                                    if rgb == '4DA571': color_cat = 'upper'
                                    elif rgb == '6875B4': color_cat = 'lower'
                                except: pass
            if label and color_cat:
                positions[color_cat][label] = (shape.left, shape.top)
    return positions

# ----------------------------------------------------------------
# v4変更: 発作1（テンプレート）を除外して返す
# ----------------------------------------------------------------
def get_seizure_sheet_names(excel_file):
    wb = load_workbook(excel_file, read_only=True)
    # v4: テンプレート「発作」を除外、「発作N」（数字付き）のみ対象
    sheets = [s for s in wb.sheetnames
              if re.match(r'^発作\d+$', s)]
    wb.close()
    return sheets

def time_to_seconds(t):
    if isinstance(t, datetime.time):
        return t.hour*3600 + t.minute*60 + t.second + t.microsecond/1e6
    elif isinstance(t, datetime.datetime):
        return t.hour*3600 + t.minute*60 + t.second + t.microsecond/1e6
    elif isinstance(t, datetime.timedelta):
        return t.total_seconds()
    elif isinstance(t, (int, float)):
        return float(t)
    return None

def extract_seizure_data(excel_file, sheet_name):
    wb_val = load_workbook(excel_file, data_only=True)
    wb_raw = load_workbook(excel_file, data_only=False)
    ws_val = wb_val[sheet_name]
    ws_raw = wb_raw[sheet_name]

    en_time_sec = time_to_seconds(ws_val.cell(1,3).value)

    all_times = {}
    for row in range(3, ws_raw.max_row+1):
        if not ws_raw.cell(row,1).value: continue
        tod = ws_val.cell(row,3).value if ws_val.cell(row,3).value is not None else ws_raw.cell(row,3).value
        s = time_to_seconds(tod)
        if s is not None: all_times[row] = s

    if en_time_sec is None and all_times:
        en_time_sec = min(all_times.values())

    en_time_str = ''
    if en_time_sec is not None:
        h = int(en_time_sec // 3600)
        m = int((en_time_sec % 3600) // 60)
        s = en_time_sec % 60
        en_time_str = f'{h}:{m:02d}:{s:05.2f}'

    data = []; table_rows = []; ch_count = {}
    for row in range(3, ws_raw.max_row+1):
        ch    = ws_val.cell(row,1).value or ws_raw.cell(row,1).value
        if not ch: continue
        ch_count[ch] = ch_count.get(ch,0) + 1
        pos   = 'upper' if ch_count[ch] == 1 else 'lower'
        elect = ws_val.cell(row,2).value or ws_raw.cell(row,2).value

        time_s = None
        d_val = ws_val.cell(row,4).value
        if d_val is not None:
            time_s = d_val.total_seconds() if hasattr(d_val,'total_seconds') else float(d_val)
        if time_s is None and row in all_times and en_time_sec is not None:
            time_s = all_times[row] - en_time_sec

        tod_str = ''
        if row in all_times:
            sec = all_times[row]
            hh = int(sec // 3600); mm = int((sec % 3600) // 60); ss = sec % 60
            tod_str = f'{hh}:{mm:02d}:{ss:05.2f}'

        time_s_str = ''; within_1s = ''
        if time_s is not None:
            time_s = round(time_s, 2)
            time_s_str = f'{time_s:.2f}'
            within_1s  = '1' if time_s <= 1.0 else '0'

        table_rows.append({
            'ch': str(ch),
            'elect': str(elect) if elect else '',
            'tod_str': tod_str,
            'time_s_str': time_s_str,
            'within_1s': within_1s,
            'row_color_hex': NO_DATA_ROW_COLOR,
            'time_s': time_s,
        })
        if time_s is not None:
            data.append({'ch':ch, 'pos':pos, 'time_s':time_s, 'elect':elect, 'color':None})

    wb_val.close(); wb_raw.close()
    return data, table_rows, en_time_str


# ----------------------------------------------------------------
# v4新規: 「発作〇」タイトルのスライドを選択的に削除
# ----------------------------------------------------------------
def _slide_has_seizure_title(slide_xml_path):
    """スライドXML内の全テキスト要素を走査し、「発作N」パターンに一致するものがあればそのテキストを返す"""
    try:
        tree = etree.parse(slide_xml_path)
        for t_el in tree.getroot().iter(f'{{{NS_A}}}t'):
            text = (t_el.text or '').strip()
            if re.match(r'^発作\d+$', text):
                return text
    except:
        pass
    return ''

def _delete_seizure_slides(tmpdir, log):
    """
    v4新規: tmpdir内のPPTX展開済みデータから
    タイトルが「発作〇」にマッチするスライドを削除する。
    slide1（テンプレート）は番号チェックで保護。
    presentation.xml / _rels / Content_Types.xml の参照も合わせて除去。
    """
    slides_dir = os.path.join(tmpdir, 'ppt', 'slides')
    rels_dir   = os.path.join(slides_dir, '_rels')
    pres_path  = os.path.join(tmpdir, 'ppt', 'presentation.xml')
    prels_path = os.path.join(tmpdir, 'ppt', '_rels', 'presentation.xml.rels')
    ct_path    = os.path.join(tmpdir, '[Content_Types].xml')

    pres_tree  = etree.parse(pres_path)
    prels_tree = etree.parse(prels_path)
    ct_tree    = etree.parse(ct_path)
    pres_root  = pres_tree.getroot()
    prels_root = prels_tree.getroot()
    ct_root    = ct_tree.getroot()

    sldIdLst = pres_root.find(f'.//{{{NS_P}}}sldIdLst')

    # スライドファイルを番号順にソート
    slide_files = sorted(
        [f for f in os.listdir(slides_dir) if f.startswith('slide') and f.endswith('.xml')],
        key=lambda x: int(re.search(r'\d+', x).group())
    )

    to_delete_files = []
    to_delete_rids  = []

    for slide_file in slide_files:
        snum = int(re.search(r'\d+', slide_file).group())
        if snum == 1:
            continue  # slide1はテンプレートとして必ず保持

        slide_path = os.path.join(slides_dir, slide_file)
        title = _slide_has_seizure_title(slide_path)

        if title:
            log(f"  削除スライド: {slide_file}（タイトル: {title}）")
            to_delete_files.append(slide_file)
            # 対応するrIdを探す
            for rel in prels_root:
                target = rel.get('Target', '')
                if f'slides/{slide_file}' in target:
                    to_delete_rids.append(rel.get('Id'))

    if not to_delete_files:
        log("  削除対象の発作スライドなし（初回実行）")
        return

    # sldIdLst から除去
    for rid in to_delete_rids:
        for sld_el in list(sldIdLst):
            if sld_el.get(f'{{{NS_R}}}id') == rid:
                sldIdLst.remove(sld_el)

    # presentation.xml.rels から除去
    for rid in to_delete_rids:
        for rel in list(prels_root):
            if rel.get('Id') == rid:
                prels_root.remove(rel)

    # Content_Types.xml から除去
    for slide_file in to_delete_files:
        for el in list(ct_root):
            if f'/ppt/slides/{slide_file}' in el.get('PartName', ''):
                ct_root.remove(el)

    # 実ファイルを削除
    for slide_file in to_delete_files:
        for path in [
            os.path.join(slides_dir, slide_file),
            os.path.join(rels_dir, f'{slide_file}.rels'),
        ]:
            if os.path.exists(path):
                os.remove(path)

    # XMLを書き戻し
    pres_tree.write(pres_path,   xml_declaration=True, encoding='UTF-8', standalone=True)
    prels_tree.write(prels_path, xml_declaration=True, encoding='UTF-8', standalone=True)
    ct_tree.write(ct_path,       xml_declaration=True, encoding='UTF-8', standalone=True)

    log(f"  {len(to_delete_files)}枚の発作スライドを削除しました")


def _insert_table_image(spTree, rels_dir, media_dir, snum, excel_file, sheet_name, id_counter, log):
    img_filename = f'table_slide{snum}.png'
    img_path = os.path.join(media_dir, img_filename)
    render_table_image(excel_file, sheet_name, img_path)
    slide_rels_file = os.path.join(rels_dir, f'slide{snum}.xml.rels')
    srels_tree = etree.parse(slide_rels_file)
    srels_root = srels_tree.getroot()
    max_srid = max((int(r.get('Id','rId0').replace('rId','')) for r in srels_root), default=0)
    img_rid = f'rId{max_srid+1}'
    etree.SubElement(srels_root, 'Relationship').attrib.update({
        'Id': img_rid,
        'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        'Target': f'../media/{img_filename}',
    })
    srels_tree.write(slide_rels_file, xml_declaration=True, encoding='UTF-8', standalone=True)
    from PIL import Image as _PILImage
    with _PILImage.open(img_path) as _im:
        pw, ph = _im.size
    scale = min(TABLE_IMG_W / pw, TABLE_IMG_H / ph)
    actual_w = int(pw * scale)
    actual_h = int(ph * scale)
    spTree.append(etree.fromstring(
        make_pic_xml(TABLE_X, TABLE_Y, actual_w, actual_h, id_counter, img_rid, img_filename)
    ))
    log(f"    テーブル画像追加完了")
    return id_counter + 1

# ----------------------------------------------------------------
# v4変更: output_pptx引数を削除、同一ファイルに上書き
#          発作スライドの削除→再生成フローを追加
# ----------------------------------------------------------------
def run_excel_to_pptx(excel_file, pptx_file, log):
    """
    v4: PPTXファイルを直接上書き保存。
    - 実行前に「発作〇」タイトルのスライドを削除
    - slide1をテンプレートとして新しい発作スライドを追加
    - 無関係なスライドはそのまま保持
    """
    log("=== Step 2: Excel → PPTX（上書き） ===")
    log("  電極座標を抽出中...")
    positions = extract_electrode_positions(pptx_file)
    log(f"  上段: {len(positions['upper'])}個  下段: {len(positions['lower'])}個")
    seizure_sheets = get_seizure_sheet_names(excel_file)
    log(f"  発作シート: {seizure_sheets}")

    tmpdir = tempfile.mkdtemp()
    total_markers = 0
    try:
        with zipfile.ZipFile(pptx_file, 'r') as z: z.extractall(tmpdir)

        slides_dir = os.path.join(tmpdir, 'ppt', 'slides')
        rels_dir   = os.path.join(slides_dir, '_rels')
        media_dir  = os.path.join(tmpdir, 'ppt', 'media')
        os.makedirs(media_dir, exist_ok=True)

        # v4: 既存の「発作〇」スライドを削除してからXMLを再読み込み
        log("  既存の発作スライドを確認・削除中...")
        _delete_seizure_slides(tmpdir, log)

        pres_path  = os.path.join(tmpdir, 'ppt', 'presentation.xml')
        prels_path = os.path.join(tmpdir, 'ppt', '_rels', 'presentation.xml.rels')
        ct_path    = os.path.join(tmpdir, '[Content_Types].xml')
        pres_tree  = etree.parse(pres_path)
        prels_tree = etree.parse(prels_path)
        ct_tree    = etree.parse(ct_path)
        pres_root  = pres_tree.getroot()
        prels_root = prels_tree.getroot()
        ct_root    = ct_tree.getroot()

        sldIdLst = pres_root.find(f'.//{{{NS_P}}}sldIdLst')
        max_sid  = max(int(el.get('id','0')) for el in sldIdLst)
        max_rid  = max(int(r.get('Id','rId0').replace('rId','')) for r in prels_root)

        existing  = [f for f in os.listdir(slides_dir) if f.startswith('slide') and f.endswith('.xml')]
        next_num  = len(existing) + 1

        ct_ns = ct_root.tag.split('}')[0]+'}' if '}' in ct_root.tag else ''
        has_png = any(el.get('Extension') == 'png' for el in ct_root if el.get('Extension'))
        if not has_png:
            ext_el = etree.SubElement(ct_root, f'{ct_ns}Default')
            ext_el.set('Extension', 'png')
            ext_el.set('ContentType', 'image/png')

        id_counter = 9000

        for i, sheet_name in enumerate(seizure_sheets):
            snum = next_num + i
            slide_file = os.path.join(slides_dir, f'slide{snum}.xml')
            shutil.copy2(os.path.join(slides_dir, 'slide1.xml'), slide_file)
            shutil.copy2(os.path.join(rels_dir, 'slide1.xml.rels'),
                         os.path.join(rels_dir, f'slide{snum}.xml.rels'))

            rid = f'rId{max_rid+1+i}'
            new_sld_el = etree.Element(f'{{{NS_P}}}sldId')
            new_sld_el.set('id', str(max_sid+1+i))
            new_sld_el.set(f'{{{NS_R}}}id', rid)
            sldIdLst.insert(1 + i, new_sld_el)  # slide1直後に順番に挿入
            etree.SubElement(prels_root, 'Relationship').attrib.update({
                'Id': rid,
                'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
                'Target': f'slides/slide{snum}.xml',
            })
            ov = etree.SubElement(ct_root, f'{ct_ns}Override')
            ov.set('PartName', f'/ppt/slides/slide{snum}.xml')
            ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml')

            log(f"  --- {sheet_name} (slide{snum}) ---")
            seizure_data, table_rows, en_time_str = extract_seizure_data(excel_file, sheet_name)
            seizure_data = assign_rank_colors(seizure_data)
            log(f"    データ: {len(seizure_data)}件")

            slide_tree = etree.parse(slide_file)
            spTree = slide_tree.getroot().find(f'.//{{{NS_P}}}cSld/{{{NS_P}}}spTree')

            for t_el in spTree.iter(f'{{{NS_A}}}t'):
                if t_el.text and t_el.text.strip() == '発作':
                    t_el.text = sheet_name; break

            if not seizure_data:
                log("    （データなし）")
                id_counter = _insert_table_image(
                    spTree, rels_dir, media_dir, snum, excel_file, sheet_name, id_counter, log)
                slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)
                continue

            placed = 0
            for d in seizure_data:
                ch, pos = d['ch'], d['pos']
                if ch not in positions[pos]:
                    log(f"    ✗ {ch} ({pos}) - 電極なし"); continue
                ex, ey = positions[pos][ch]
                mx, my = ex + MARKER_OFFSET_X, ey + MARKER_OFFSET_Y
                text = '0' if d['time_s'] == 0.0 else f'{d["time_s"]:.2f}'
                r, g, b = d['color']
                rgb_hex = f'{r:02X}{g:02X}{b:02X}'
                spTree.append(etree.fromstring(
                    make_marker_group(mx, my, TRIANGLE_W, TRIANGLE_H, rgb_hex, text, id_counter)))
                id_counter += 3
                placed += 1
                log(f"    ✓ {ch} ({pos}) {d['elect']}: {d['time_s']:.2f}s #{rgb_hex}")
            total_markers += placed

            id_counter = _insert_table_image(
                spTree, rels_dir, media_dir, snum, excel_file, sheet_name, id_counter, log)

            slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)

        pres_tree.write(pres_path,   xml_declaration=True, encoding='UTF-8', standalone=True)
        prels_tree.write(prels_path, xml_declaration=True, encoding='UTF-8', standalone=True)
        ct_tree.write(ct_path,       xml_declaration=True, encoding='UTF-8', standalone=True)

        # v4: 同一ファイルに上書き保存
        with zipfile.ZipFile(pptx_file, 'w', zipfile.ZIP_DEFLATED) as zout:
            for rd, dirs, files in os.walk(tmpdir):
                for f in files:
                    full = os.path.join(rd, f)
                    zout.write(full, os.path.relpath(full, tmpdir))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    log(f"  → PPTX上書き保存: {pptx_file}  ({len(seizure_sheets)}シート, {total_markers}マーカー)")
    return total_markers


# ================================================================
# GUI（v4: 5行→3行にスリム化）
# ================================================================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SEEG 一括処理パイプライン v4")
        self.resizable(True, True)
        self.configure(padx=14, pady=14)
        self._build_ui()

    def _build_ui(self):
        frame = tk.LabelFrame(self, text="ファイル設定", padx=8, pady=8)
        frame.pack(fill='x', pady=(0,10))

        self.vars = {}
        # v4: 出力ファイル指定を削除し3行に
        rows = [
            ("xlsm_file", "① 対象xlsxファイル（上書き）",   "xlsx_rw"),
            ("e_files",   "② Nicolet .e ファイル (複数可)", "e_multi"),
            ("pptx_file", "③ 対象PPTXファイル（上書き）",   "pptx"),
        ]
        for key, label, mode in rows:
            r = tk.Frame(frame)
            r.pack(fill='x', pady=2)
            tk.Label(r, text=label, width=28, anchor='w').pack(side='left')
            var = tk.StringVar()
            self.vars[key] = var
            tk.Entry(r, textvariable=var, width=46).pack(side='left', padx=(4,4))
            tk.Button(r, text="参照", width=6,
                      command=lambda m=mode, v=var: self._browse(m, v)).pack(side='left')

        self.run_btn = tk.Button(self, text="▶ 実行", width=20, height=2,
                                  bg='#2d7dd2', fg='white', font=('', 11, 'bold'),
                                  command=self._run)
        self.run_btn.pack(pady=(4,10))

        log_frame = tk.LabelFrame(self, text="ログ", padx=6, pady=6)
        log_frame.pack(fill='both', expand=True)
        self.log_box = scrolledtext.ScrolledText(log_frame, height=18, font=('Courier', 9),
                                                  state='disabled', bg='#1e1e1e', fg='#d4d4d4')
        self.log_box.pack(fill='both', expand=True)

        self.progress = ttk.Progressbar(self, mode='indeterminate')
        self.progress.pack(fill='x', pady=(6,0))

    def _browse(self, mode, var):
        if mode == 'xlsx_rw':
            p = filedialog.askopenfilename(
                filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        elif mode == 'e_multi':
            files = filedialog.askopenfilenames(filetypes=[("Nicolet EEG", "*.e"), ("All", "*.*")])
            p = '|'.join(files)
        elif mode == 'pptx':
            p = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx"), ("All", "*.*")])
        else:
            p = ''
        if p: var.set(p)

    def _log(self, msg):
        self.log_box.configure(state='normal')
        self.log_box.insert('end', msg + '\n')
        self.log_box.see('end')
        self.log_box.configure(state='disabled')
        self.update_idletasks()

    def _run(self):
        v = {k: self.vars[k].get().strip() for k in self.vars}
        if not v['xlsm_file'] or not os.path.exists(v['xlsm_file']):
            self._log("⚠ xlsmファイルを選択してください"); return
        if not v['e_files']:
            self._log("⚠ .eファイルを選択してください"); return
        if not v['pptx_file'] or not os.path.exists(v['pptx_file']):
            self._log("⚠ PPTXファイルを選択してください"); return

        e_files = [f for f in v['e_files'].split('|') if f and os.path.exists(f)]
        if not e_files:
            self._log("⚠ 有効な.eファイルがありません"); return

        self.run_btn.config(state='disabled')
        self.progress.start(10)
        self._log(f"\n{'='*50}")
        self._log(f"開始: {dt.now().strftime('%H:%M:%S')}")
        self._log(f"  .eファイル: {len(e_files)} 個")

        try:
            run_e_to_excel(v['xlsm_file'], e_files, self._log)
            run_excel_to_pptx(v['xlsm_file'], v['pptx_file'], self._log)
            self._log(f"\n✅ 完了! {dt.now().strftime('%H:%M:%S')}")
            self._log(f"  Excel: {v['xlsm_file']}")
            self._log(f"  PPTX:  {v['pptx_file']}")
        except Exception as e:
            self._log(f"\n❌ エラー: {e}")
            import traceback; self._log(traceback.format_exc())
        finally:
            self.progress.stop()
            self.run_btn.config(state='normal')


if __name__ == '__main__':
    app = App()
    app.mainloop()
