#!/usr/bin/env python3
"""
SEEG 一括処理パイプライン
=========================
.e ファイル群 → Excel → PPTX を1画面GUIで一括実行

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
# 定数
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

NS_P  = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A  = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_A16 = 'http://schemas.microsoft.com/office/drawing/2014/main'

# テーブル画像定数
TABLE_X       = 50000
TABLE_Y       = 2950000
TABLE_IMG_W   = 2900000
TABLE_IMG_H   = 3700000
HEADER_COLOR_RGB  = (0xE8, 0x83, 0x3A)
NO_DATA_ROW_COLOR = 'FFD8CC'

# 日本語フォント候補（OS別）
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

def run_e_to_excel(template_xlsx, e_files, output_xlsx, log):
    log("=== Step 1: .e → Excel ===")
    wb = load_workbook(template_xlsx)
    if '発作2' not in wb.sheetnames:
        raise ValueError("テンプレートに「発作2」シートがありません")
    template_ws = wb['発作2']
    results, errors = [], []
    for fp in e_files:
        fn = os.path.basename(fp)
        base = os.path.splitext(fn)[0]
        m = re.search(r'SZ(\d+)', base, re.IGNORECASE)
        sheet_name = f"発作{int(m.group(1))}" if m else base[:31]
        try:
            markers, _ = extract_markers(fp)
            log(f"  ✓ {fn}: {len(markers)} マーカー検出")
            new_ws = wb.copy_worksheet(template_ws)
            new_ws.title = sheet_name
            written, skipped = fill_sheet(new_ws, markers, template_ws)
            log(f"    書き込み: {written}")
            if skipped: log(f"    スキップ: {skipped}")
            results.append((fn, len(written), skipped))
        except Exception as e:
            errors.append((fn, str(e)))
            log(f"  ✗ {fn}: {e}")
    wb.remove(template_ws)
    wb.save(output_xlsx)
    log(f"  → Excel保存: {output_xlsx}")
    return results, errors


# ================================================================
# Part 2: Excel → PPTX
# ================================================================

def hex_to_rgb(hex_str):
    return (int(hex_str[0:2],16), int(hex_str[2:4],16), int(hex_str[4:6],16))

def render_table_image(table_rows, en_time_str, output_path):
    """テーブルを画像としてレンダリングして保存"""
    from PIL import Image, ImageDraw, ImageFont
    fp = next((c for c in JP_FONT_CANDIDATES if os.path.exists(c)), JP_FONT_CANDIDATES[-1])
    font    = ImageFont.truetype(fp, 14)
    font_sm = ImageFont.truetype(fp, 12)
    row_h=20; hdr_h=22; en_h=22; pad_x=5
    col_widths = [30, 130, 100, 55, 50]
    total_w = sum(col_widths)
    total_h = en_h + hdr_h + row_h * len(table_rows) + 2
    img  = Image.new('RGBA', (total_w, total_h), (255,255,255,255))
    draw = ImageDraw.Draw(img)
    y = 0
    # EN time行
    draw.rectangle([0,y,total_w,y+en_h], fill=(255,255,255))
    draw.text((pad_x, y+3), '■EN time', fill='black', font=font)
    draw.text((95,    y+3), en_time_str, fill='black', font=font)
    y += en_h
    # ヘッダー
    headers = ['Ch.','Elect.#','Time of Day','Time (s)','1秒以内']
    x = 0
    for hdr, cw in zip(headers, col_widths):
        draw.rectangle([x,y,x+cw-1,y+hdr_h-1], fill=HEADER_COLOR_RGB)
        draw.rectangle([x,y,x+cw-1,y+hdr_h-1], outline=(180,180,180))
        draw.text((x+pad_x, y+3), hdr, fill='white', font=font)
        x += cw
    y += hdr_h
    # データ行
    for row in table_rows:
        fill_rgb = hex_to_rgb(row.get('row_color_hex', NO_DATA_ROW_COLOR))
        values   = [row['ch'], row['elect'], row['tod_str'], row['time_s_str'], row['within_1s']]
        x = 0
        for val, cw in zip(values, col_widths):
            draw.rectangle([x,y,x+cw-1,y+row_h-1], fill=fill_rgb)
            draw.rectangle([x,y,x+cw-1,y+row_h-1], outline=(210,210,210))
            draw.text((x+pad_x, y+2), str(val), fill='black', font=font_sm)
            x += cw
        y += row_h
    # 2倍解像度
    scale = 2
    img = img.resize((total_w*scale, total_h*scale), Image.LANCZOS)
    img.save(output_path, 'PNG')

def make_pic_xml(x, y, cx, cy, pic_id, r_id, img_name):
    """画像挿入用 p:pic XML"""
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

def assign_rank_colors(seizure_data):
    if not seizure_data: return seizure_data
    unique_times = sorted(set(d['time_s'] for d in seizure_data))
    rank_map = {t: RANK_COLORS[min(i, len(RANK_COLORS)-1)] for i, t in enumerate(unique_times)}
    for d in seizure_data:
        d['color'] = rank_map[d['time_s']]
    return seizure_data

def extract_electrode_positions(pptx_file):
    prs = Presentation(pptx_file)
    slide = prs.slides[0]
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

def get_seizure_sheet_names(excel_file):
    wb = load_workbook(excel_file, read_only=True)
    sheets = [s for s in wb.sheetnames if s.startswith('発作') and s != '発作記録']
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
    """D列キャッシュ未計算でもC列から自動計算。table_rows/en_time_strも返す"""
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

def _insert_table_image(spTree, rels_dir, media_dir, snum, table_rows, en_time_str, id_counter, log):
    """テーブル画像を生成してスライドに挿入。使用後のid_counterを返す"""
    img_filename = f'table_slide{snum}.png'
    img_path = os.path.join(media_dir, img_filename)
    render_table_image(table_rows, en_time_str, img_path)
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
    spTree.append(etree.fromstring(
        make_pic_xml(TABLE_X, TABLE_Y, TABLE_IMG_W, TABLE_IMG_H, id_counter, img_rid, img_filename)
    ))
    log(f"    テーブル画像追加: {len(table_rows)}行")
    return id_counter + 1

def run_excel_to_pptx(excel_file, pptx_template, output_pptx, log):
    log("=== Step 2: Excel → PPTX ===")
    log("  電極座標を抽出中...")
    positions = extract_electrode_positions(pptx_template)
    log(f"  上段: {len(positions['upper'])}個  下段: {len(positions['lower'])}個")
    seizure_sheets = get_seizure_sheet_names(excel_file)
    log(f"  発作シート: {seizure_sheets}")

    tmpdir = tempfile.mkdtemp()
    total_markers = 0
    try:
        with zipfile.ZipFile(pptx_template,'r') as z: z.extractall(tmpdir)
        slides_dir = os.path.join(tmpdir,'ppt','slides')
        rels_dir   = os.path.join(slides_dir,'_rels')
        media_dir  = os.path.join(tmpdir,'ppt','media')
        os.makedirs(media_dir, exist_ok=True)

        existing  = [f for f in os.listdir(slides_dir) if f.startswith('slide') and f.endswith('.xml')]
        next_num  = len(existing) + 1

        pres_path  = os.path.join(tmpdir,'ppt','presentation.xml')
        pres_tree  = etree.parse(pres_path)
        sldIdLst   = pres_tree.getroot().find(f'.//{{{NS_P}}}sldIdLst')
        max_sid    = max(int(el.get('id','0')) for el in sldIdLst)

        prels_path = os.path.join(tmpdir,'ppt','_rels','presentation.xml.rels')
        prels_tree = etree.parse(prels_path)
        prels_root = prels_tree.getroot()
        max_rid    = max(int(r.get('Id','rId0').replace('rId','')) for r in prels_root)

        ct_path = os.path.join(tmpdir,'[Content_Types].xml')
        ct_tree = etree.parse(ct_path)
        ct_root = ct_tree.getroot()
        ct_ns   = ct_root.tag.split('}')[0]+'}' if '}' in ct_root.tag else ''

        # PNG Content Type が未登録なら追加
        has_png = any(el.get('Extension') == 'png' for el in ct_root if el.get('Extension'))
        if not has_png:
            ext_el = etree.SubElement(ct_root, f'{ct_ns}Default')
            ext_el.set('Extension', 'png')
            ext_el.set('ContentType', 'image/png')

        id_counter = 9000

        for i, sheet_name in enumerate(seizure_sheets):
            snum = next_num + i
            slide_file = os.path.join(slides_dir, f'slide{snum}.xml')
            shutil.copy2(os.path.join(slides_dir,'slide1.xml'), slide_file)
            shutil.copy2(os.path.join(rels_dir,'slide1.xml.rels'),
                         os.path.join(rels_dir, f'slide{snum}.xml.rels'))

            rid = f'rId{max_rid+1+i}'
            etree.SubElement(sldIdLst, f'{{{NS_P}}}sldId').attrib.update(
                {'id': str(max_sid+1+i), f'{{{NS_R}}}id': rid})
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

            # テーブル行に順位色を反映
            rank_map = {}
            if seizure_data:
                for rank, t in enumerate(sorted(set(d['time_s'] for d in seizure_data))):
                    r2, g2, b2 = RANK_COLORS[min(rank, len(RANK_COLORS)-1)]
                    rank_map[t] = f'{r2:02X}{g2:02X}{b2:02X}'
            for tr in table_rows:
                if tr['time_s'] is not None:
                    tr['row_color_hex'] = rank_map.get(tr['time_s'], NO_DATA_ROW_COLOR)

            slide_tree = etree.parse(slide_file)
            spTree = slide_tree.getroot().find(f'.//{{{NS_P}}}cSld/{{{NS_P}}}spTree')

            # タイトル更新（「発作」完全一致のテキストを探す）
            for t_el in spTree.iter(f'{{{NS_A}}}t'):
                if t_el.text and t_el.text.strip() == '発作':
                    t_el.text = sheet_name; break

            if not seizure_data:
                log("    （データなし）")
                id_counter = _insert_table_image(
                    spTree, rels_dir, media_dir, snum, table_rows, en_time_str, id_counter, log)
                slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)
                continue

            # マーカー配置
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

            # テーブル画像を挿入
            id_counter = _insert_table_image(
                spTree, rels_dir, media_dir, snum, table_rows, en_time_str, id_counter, log)

            slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)

        pres_tree.write(pres_path,  xml_declaration=True, encoding='UTF-8', standalone=True)
        prels_tree.write(prels_path, xml_declaration=True, encoding='UTF-8', standalone=True)
        ct_tree.write(ct_path,      xml_declaration=True, encoding='UTF-8', standalone=True)

        with zipfile.ZipFile(output_pptx,'w',zipfile.ZIP_DEFLATED) as zout:
            for rd, dirs, files in os.walk(tmpdir):
                for f in files:
                    full = os.path.join(rd, f)
                    zout.write(full, os.path.relpath(full, tmpdir))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    log(f"  → PPTX保存: {output_pptx}  ({len(seizure_sheets)}シート, {total_markers}マーカー)")
    return total_markers


# ================================================================
# GUI
# ================================================================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SEEG 一括処理パイプライン")
        self.resizable(True, True)
        self.configure(padx=14, pady=14)
        self._build_ui()

    def _build_ui(self):
        frame = tk.LabelFrame(self, text="ファイル設定", padx=8, pady=8)
        frame.pack(fill='x', pady=(0,10))

        self.vars = {}
        rows = [
            ("template_xlsx", "① Excelテンプレート (.xlsx)",   "xlsx"),
            ("e_files",       "② Nicolet .e ファイル (複数可)", "e_multi"),
            ("pptx_template", "③ PPTXテンプレート (.pptx)",     "pptx"),
            ("output_xlsx",   "④ 出力 Excel (.xlsx)",           "xlsx_save"),
            ("output_pptx",   "⑤ 出力 PPTX (.pptx)",           "pptx_save"),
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
        if mode == 'xlsx':
            p = filedialog.askopenfilename(filetypes=[("Excel","*.xlsx"),("All","*.*")])
        elif mode == 'e_multi':
            files = filedialog.askopenfilenames(filetypes=[("Nicolet EEG","*.e"),("All","*.*")])
            p = '|'.join(files)
        elif mode == 'pptx':
            p = filedialog.askopenfilename(filetypes=[("PowerPoint","*.pptx"),("All","*.*")])
        elif mode == 'xlsx_save':
            p = filedialog.asksaveasfilename(defaultextension='.xlsx',
                filetypes=[("Excel","*.xlsx")], initialfile='seizure_output.xlsx')
        elif mode == 'pptx_save':
            p = filedialog.asksaveasfilename(defaultextension='.pptx',
                filetypes=[("PowerPoint","*.pptx")], initialfile='mapping_output.pptx')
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
        if not v['template_xlsx'] or not os.path.exists(v['template_xlsx']):
            self._log("⚠ Excelテンプレートを選択してください"); return
        if not v['e_files']:
            self._log("⚠ .eファイルを選択してください"); return
        if not v['pptx_template'] or not os.path.exists(v['pptx_template']):
            self._log("⚠ PPTXテンプレートを選択してください"); return
        if not v['output_xlsx']:
            self._log("⚠ 出力Excelのパスを指定してください"); return
        if not v['output_pptx']:
            self._log("⚠ 出力PPTXのパスを指定してください"); return

        e_files = [f for f in v['e_files'].split('|') if f and os.path.exists(f)]
        if not e_files:
            self._log("⚠ 有効な.eファイルがありません"); return

        self.run_btn.config(state='disabled')
        self.progress.start(10)
        self._log(f"\n{'='*50}")
        self._log(f"開始: {dt.now().strftime('%H:%M:%S')}")
        self._log(f"  .eファイル: {len(e_files)} 個")

        try:
            run_e_to_excel(v['template_xlsx'], e_files, v['output_xlsx'], self._log)
            run_excel_to_pptx(v['output_xlsx'], v['pptx_template'], v['output_pptx'], self._log)
            self._log(f"\n✅ 完了! {dt.now().strftime('%H:%M:%S')}")
            self._log(f"  Excel: {v['output_xlsx']}")
            self._log(f"  PPTX:  {v['output_pptx']}")
        except Exception as e:
            self._log(f"\n❌ エラー: {e}")
            import traceback; self._log(traceback.format_exc())
        finally:
            self.progress.stop()
            self.run_btn.config(state='normal')


if __name__ == '__main__':
    app = App()
    app.mainloop()
