#!/usr/bin/env python3
"""
SEEG発作データ自動マッピングツール v4.1
========================================
v4.1: D列が数式キャッシュ未計算の場合でもC列から自動計算

使い方:
  GUI:  python seeg_mapping_v4.py
  CLI:  python seeg_mapping_v4.py 入力.xlsx テンプレート.pptx 出力.pptx

必要: pip install python-pptx openpyxl lxml Pillow
"""

import sys, os, zipfile, shutil, tempfile, uuid, datetime
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
import openpyxl

# ===== 定数 =====
TRIANGLE_W = 165735
TRIANGLE_H = 142875
MARKER_OFFSET_X = 160000
MARKER_OFFSET_Y = -60000

CIRCLED_TO_LETTER = {
    chr(c): chr(c - 0x24B6 + ord('A'))
    for c in range(0x24B6, 0x24CF + 1)
}
DEFAULT_MARKER_COLOR = (0xFF, 0x86, 0x0D)

# 色分けルール（順位ベース）
RANK_COLORS = [
    (0xFF, 0x00, 0x00),  # 1位: 赤
    (0xFF, 0x86, 0x0D),  # 2位: オレンジ
    (0xFF, 0xD3, 0x19),  # 3位: ゴールド
    (0xFF, 0xFF, 0x66),  # 4位: 黄
    (0xFF, 0xFF, 0xE1),  # 5位以降: 淡黄
]

def assign_rank_colors(seizure_data):
    """発作データに順位ベースで色を割り当て"""
    if not seizure_data:
        return seizure_data
    # ユニークな秒数を昇順ソート → 順位マップ作成
    unique_times = sorted(set(d['time_s'] for d in seizure_data))
    rank_map = {}
    for rank, t in enumerate(unique_times):
        color_idx = min(rank, len(RANK_COLORS) - 1)
        rank_map[t] = RANK_COLORS[color_idx]
    # 各データに色を割り当て
    for d in seizure_data:
        d['color'] = rank_map[d['time_s']]
    return seizure_data

NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_A16 = 'http://schemas.microsoft.com/office/drawing/2014/main'

# テーブル定数
TABLE_X = 50000
TABLE_Y = 2950000
TABLE_IMG_W = 2900000  # EMU
TABLE_IMG_H = 3700000  # EMU
HEADER_COLOR_RGB = (0xE8, 0x83, 0x3A)
NO_DATA_ROW_COLOR = 'FFD8CC'
NO_DATA_ROW_RGB = (0xFF, 0xD8, 0xCC)

# 日本語フォント（OS別）
import platform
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

def hex_to_rgb(hex_str):
    return (int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16))

def render_table_image(table_rows, en_time_str, output_path):
    """テーブルを画像としてレンダリング"""
    from PIL import Image, ImageDraw, ImageFont
    import os

    # フォント読み込み
    fp = None
    for candidate in JP_FONT_CANDIDATES:
        if os.path.exists(candidate):
            fp = candidate
            break
    if fp is None:
        fp = JP_FONT_CANDIDATES[-1]  # フォールバック
    font = ImageFont.truetype(fp, 14)
    font_bold = ImageFont.truetype(fp, 14)
    font_sm = ImageFont.truetype(fp, 12)
    font_en_title = ImageFont.truetype(fp, 14)

    # レイアウト定数
    row_h = 20
    hdr_h = 22
    en_h = 22
    pad_x = 5
    col_widths = [30, 130, 100, 55, 50]  # px
    total_w = sum(col_widths)
    total_h = en_h + hdr_h + row_h * len(table_rows) + 2

    img = Image.new('RGBA', (total_w, total_h), (255, 255, 255, 255))
    draw = ImageDraw.Draw(img)

    y = 0
    # EN time行
    draw.rectangle([0, y, total_w, y + en_h], fill=(255, 255, 255))
    draw.text((pad_x, y + 3), '■EN time', fill='black', font=font_en_title)
    draw.text((95, y + 3), en_time_str, fill='black', font=font)
    y += en_h

    # ヘッダー行
    headers = ['Ch.', 'Elect.#', 'Time of Day', 'Time (s)', '1秒以内']
    x = 0
    for hdr, cw in zip(headers, col_widths):
        draw.rectangle([x, y, x + cw - 1, y + hdr_h - 1], fill=HEADER_COLOR_RGB)
        draw.rectangle([x, y, x + cw - 1, y + hdr_h - 1], outline=(180, 180, 180))
        draw.text((x + pad_x, y + 3), hdr, fill='white', font=font_bold)
        x += cw
    y += hdr_h

    # データ行
    for row in table_rows:
        fill_hex = row.get('row_color_hex', NO_DATA_ROW_COLOR)
        fill_rgb = hex_to_rgb(fill_hex)
        values = [row['ch'], row['elect'], row['tod_str'], row['time_s_str'], row['within_1s']]
        x = 0
        for val, cw in zip(values, col_widths):
            draw.rectangle([x, y, x + cw - 1, y + row_h - 1], fill=fill_rgb)
            draw.rectangle([x, y, x + cw - 1, y + row_h - 1], outline=(210, 210, 210))
            # テキスト描画（長い文字列は縮小）
            draw.text((x + pad_x, y + 2), str(val), fill='black', font=font_sm)
            x += cw
        y += row_h

    # 高解像度にスケールアップ（2x）
    scale = 2
    img = img.resize((total_w * scale, total_h * scale), Image.LANCZOS)
    img.save(output_path, 'PNG')
    return total_w * scale, total_h * scale

def make_pic_xml(x, y, cx, cy, pic_id, r_id, img_name):
    """画像挿入用のp:pic XML"""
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


# ===== PowerPoint互換マーカーXML =====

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
    tri_sp = make_triangle_sp(tri_local_x, tri_local_y, tri_w, tri_h, rgb_hex, grp_id + 1)
    txt_sp = make_textbox_sp(0, 0, text, grp_id + 2)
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


# ===== 電極座標抽出 =====

def extract_electrode_positions(pptx_file):
    prs = Presentation(pptx_file)
    slide = prs.slides[0]
    positions = {'upper': {}, 'lower': {}}
    for shape in slide.shapes:
        if shape.shape_type == 6 and shape.width == 441146 and shape.height == 400110:
            label = color_category = None
            for child in shape.shapes:
                if hasattr(child, 'text_frame'):
                    for para in child.text_frame.paragraphs:
                        for run in para.runs:
                            text = run.text.strip()
                            if text in CIRCLED_TO_LETTER:
                                label = CIRCLED_TO_LETTER[text]
                                try:
                                    rgb = str(run.font.color.rgb)
                                    if rgb == '4DA571': color_category = 'upper'
                                    elif rgb == '6875B4': color_category = 'lower'
                                except: pass
            if label and color_category:
                positions[color_category][label] = (shape.left, shape.top)
    return positions


# ===== Excel抽出（v4.1: 数式キャッシュなし対応） =====

def time_to_seconds(t):
    """datetime.time → その日の0:00からの秒数"""
    if isinstance(t, datetime.time):
        return t.hour * 3600 + t.minute * 60 + t.second + t.microsecond / 1_000_000
    elif isinstance(t, datetime.datetime):
        return t.hour * 3600 + t.minute * 60 + t.second + t.microsecond / 1_000_000
    elif isinstance(t, datetime.timedelta):
        return t.total_seconds()
    elif isinstance(t, (int, float)):
        return float(t)
    return None

def get_cell_color_tuple(cell):
    try:
        rgb_str = str(cell.fill.start_color.rgb)
        if isinstance(rgb_str, str) and len(rgb_str) == 8 and rgb_str != '00000000':
            return (int(rgb_str[2:4], 16), int(rgb_str[4:6], 16), int(rgb_str[6:8], 16))
    except: pass
    return None

def get_seizure_sheet_names(excel_file):
    wb = openpyxl.load_workbook(excel_file, read_only=True)
    sheets = [s for s in wb.sheetnames if s.startswith('発作') and s != '発作記録']
    wb.close()
    return sheets

def extract_seizure_data(excel_file, sheet_name):
    """v4.1: D列(Time(s))が数式キャッシュ未計算でもC列(Time of Day)から自動計算"""
    wb_val = openpyxl.load_workbook(excel_file, data_only=True)
    wb_raw = openpyxl.load_workbook(excel_file, data_only=False)
    ws_val = wb_val[sheet_name]
    ws_raw = wb_raw[sheet_name]

    # EN time (基準時刻) を取得
    en_time_cell = ws_val.cell(1, 3).value
    en_time_sec = time_to_seconds(en_time_cell) if en_time_cell else None

    # C列の全Time of Day値を先に読む
    all_times = {}
    for row in range(3, ws_raw.max_row + 1):
        ch = ws_raw.cell(row, 1).value
        if not ch: continue
        tod_raw = ws_raw.cell(row, 3).value
        tod_val = ws_val.cell(row, 3).value
        tod = tod_val if tod_val is not None else tod_raw
        sec = time_to_seconds(tod)
        if sec is not None:
            all_times[row] = sec

    if en_time_sec is None and all_times:
        en_time_sec = min(all_times.values())
        print(f'    [自動検出] EN time = {en_time_sec:.3f}s')

    # データ抽出
    data = []
    table_rows = []  # テーブル表示用の全行データ
    ch_count = {}
    
    # EN time文字列を取得
    en_time_str = ''
    if en_time_sec is not None:
        h = int(en_time_sec // 3600)
        m = int((en_time_sec % 3600) // 60)
        s = en_time_sec % 60
        en_time_str = f'{h}:{m:02d}:{s:05.2f}'

    for row in range(3, ws_raw.max_row + 1):
        ch_raw = ws_raw.cell(row, 1).value
        ch_val = ws_val.cell(row, 1).value
        ch = ch_val if ch_val is not None else ch_raw
        elect_raw = ws_raw.cell(row, 2).value
        elect_val = ws_val.cell(row, 2).value
        elect = elect_val if elect_val is not None else elect_raw
        if not ch: continue

        ch_count[ch] = ch_count.get(ch, 0) + 1
        pos = 'upper' if ch_count[ch] == 1 else 'lower'

        # Time(s)を取得
        time_s = None
        d_val = ws_val.cell(row, 4).value
        if d_val is not None:
            if hasattr(d_val, 'total_seconds'):
                time_s = d_val.total_seconds()
            elif isinstance(d_val, (int, float)):
                time_s = float(d_val)
        if time_s is None and row in all_times and en_time_sec is not None:
            time_s = all_times[row] - en_time_sec

        # Time of Day文字列
        tod_str = ''
        if row in all_times:
            sec = all_times[row]
            h = int(sec // 3600)
            m = int((sec % 3600) // 60)
            s = sec % 60
            tod_str = f'{h}:{m:02d}:{s:05.2f}'

        # テーブル行データ
        time_s_str = ''
        within_1s = ''
        if time_s is not None:
            time_s = round(time_s, 2)
            time_s_str = f'{time_s:.2f}'
            within_1s = '1' if time_s <= 1.0 else '0'

        table_rows.append({
            'ch': str(ch),
            'elect': str(elect) if elect else '',
            'tod_str': tod_str,
            'time_s_str': time_s_str,
            'within_1s': within_1s,
            'row_color_hex': NO_DATA_ROW_COLOR,  # 後で上書き
            'time_s': time_s,  # 色計算用
        })

        if time_s is not None:
            data.append({
                'ch': ch, 'pos': pos, 'time_s': time_s,
                'elect': elect, 'color': None,
            })

    wb_val.close()
    wb_raw.close()
    return data, table_rows, en_time_str


# ===== メイン処理 =====

def process(excel_file, pptx_file, output_file):
    print('=' * 60)
    print('SEEG発作データ自動マッピングツール v4.3')
    print('=' * 60)

    print('\n[1/4] 電極座標を抽出中...')
    positions = extract_electrode_positions(pptx_file)
    print(f'  上段: {len(positions["upper"])}個  下段: {len(positions["lower"])}個')
    if not positions['upper'] and not positions['lower']:
        print('  ⚠ 電極なし'); return False

    print('\n[2/4] 発作シート検出中...')
    seizure_sheets = get_seizure_sheet_names(excel_file)
    print(f'  {len(seizure_sheets)}シート: {seizure_sheets}')
    if not seizure_sheets:
        print('  ⚠ 発作シートなし'); return False

    print(f'\n[3/4] スライド複製 + マーカー注入...')
    tmpdir = tempfile.mkdtemp()
    try:
        with zipfile.ZipFile(pptx_file, 'r') as z:
            z.extractall(tmpdir)

        slides_dir = os.path.join(tmpdir, 'ppt', 'slides')
        rels_dir = os.path.join(slides_dir, '_rels')
        media_dir = os.path.join(tmpdir, 'ppt', 'media')
        os.makedirs(media_dir, exist_ok=True)
        existing = [f for f in os.listdir(slides_dir) if f.startswith('slide') and f.endswith('.xml')]
        next_num = len(existing) + 1

        pres_path = os.path.join(tmpdir, 'ppt', 'presentation.xml')
        pres_tree = etree.parse(pres_path)
        sldIdLst = pres_tree.getroot().find(f'.//{{{NS_P}}}sldIdLst')
        max_sid = max(int(el.get('id', '0')) for el in sldIdLst)

        prels_path = os.path.join(tmpdir, 'ppt', '_rels', 'presentation.xml.rels')
        prels_tree = etree.parse(prels_path)
        prels_root = prels_tree.getroot()
        max_rid = max(int(r.get('Id', 'rId0').replace('rId', '')) for r in prels_root)

        ct_path = os.path.join(tmpdir, '[Content_Types].xml')
        ct_tree = etree.parse(ct_path)
        ct_root = ct_tree.getroot()
        ct_ns = ct_root.tag.split('}')[0] + '}' if '}' in ct_root.tag else ''
        # PNG Content Typeが無ければ追加
        has_png = any(el.get('Extension') == 'png' for el in ct_root if el.get('Extension'))
        if not has_png:
            ext_el = etree.SubElement(ct_root, f'{ct_ns}Default')
            ext_el.set('Extension', 'png')
            ext_el.set('ContentType', 'image/png')

        total_markers = 0
        id_counter = 9000

        for i, sheet_name in enumerate(seizure_sheets):
            snum = next_num + i
            slide_file = os.path.join(slides_dir, f'slide{snum}.xml')
            shutil.copy2(os.path.join(slides_dir, 'slide1.xml'), slide_file)
            shutil.copy2(os.path.join(rels_dir, 'slide1.xml.rels'),
                         os.path.join(rels_dir, f'slide{snum}.xml.rels'))

            rid = f'rId{max_rid + 1 + i}'
            etree.SubElement(sldIdLst, f'{{{NS_P}}}sldId').attrib.update(
                {'id': str(max_sid + 1 + i), f'{{{NS_R}}}id': rid})
            etree.SubElement(prels_root, 'Relationship').attrib.update(
                {'Id': rid, 'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
                 'Target': f'slides/slide{snum}.xml'})
            ov = etree.SubElement(ct_root, f'{ct_ns}Override')
            ov.set('PartName', f'/ppt/slides/slide{snum}.xml')
            ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml')

            print(f'\n  --- {sheet_name} (slide{snum}) ---')
            seizure_data, table_rows, en_time_str = extract_seizure_data(excel_file, sheet_name)
            seizure_data = assign_rank_colors(seizure_data)
            print(f'    データ: {len(seizure_data)}件')

            # テーブル行に色を反映
            rank_map = {}
            if seizure_data:
                unique_times = sorted(set(d['time_s'] for d in seizure_data))
                for rank, t in enumerate(unique_times):
                    color_idx = min(rank, len(RANK_COLORS) - 1)
                    r, g, b = RANK_COLORS[color_idx]
                    rank_map[t] = f'{r:02X}{g:02X}{b:02X}'
            for tr in table_rows:
                if tr['time_s'] is not None:
                    tr['row_color_hex'] = rank_map.get(tr['time_s'], NO_DATA_ROW_COLOR)

            if not seizure_data:
                print('    （データなし）')
                slide_tree = etree.parse(slide_file)
                spTree = slide_tree.getroot().find(f'.//{{{NS_P}}}cSld/{{{NS_P}}}spTree')
                for t_el in spTree.iter(f'{{{NS_A}}}t'):
                    if t_el.text and t_el.text.strip() == '発作':
                        t_el.text = sheet_name; break
                # テーブル画像を追加
                img_filename = f'table_slide{snum}.png'
                img_path = os.path.join(tmpdir, 'ppt', 'media', img_filename)
                render_table_image(table_rows, en_time_str, img_path)
                # slide relsに画像リレーションを追加
                slide_rels_file = os.path.join(rels_dir, f'slide{snum}.xml.rels')
                srels_tree = etree.parse(slide_rels_file)
                srels_root = srels_tree.getroot()
                max_srid = max((int(r.get('Id', 'rId0').replace('rId', '')) for r in srels_root), default=0)
                img_rid = f'rId{max_srid + 1}'
                etree.SubElement(srels_root, 'Relationship').attrib.update({
                    'Id': img_rid,
                    'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                    'Target': f'../media/{img_filename}'})
                srels_tree.write(slide_rels_file, xml_declaration=True, encoding='UTF-8', standalone=True)
                pic_xml = make_pic_xml(TABLE_X, TABLE_Y, TABLE_IMG_W, TABLE_IMG_H,
                                       id_counter, img_rid, img_filename)
                id_counter += 1
                spTree.append(etree.fromstring(pic_xml))
                slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)
                continue

            slide_tree = etree.parse(slide_file)
            spTree = slide_tree.getroot().find(f'.//{{{NS_P}}}cSld/{{{NS_P}}}spTree')

            # タイトル更新（「発作」完全一致のテキストを探す）
            for t_el in spTree.iter(f'{{{NS_A}}}t'):
                if t_el.text and t_el.text.strip() == '発作':
                    t_el.text = sheet_name; break

            placed = 0
            for d in seizure_data:
                ch, pos = d['ch'], d['pos']
                if ch not in positions[pos]:
                    print(f'    ✗ {ch} ({pos}) - 電極なし'); continue
                ex, ey = positions[pos][ch]
                mx, my = ex + MARKER_OFFSET_X, ey + MARKER_OFFSET_Y
                text = '0' if d['time_s'] == 0.0 else f'{d["time_s"]:.2f}'
                r, g, b = d['color']
                rgb_hex = f'{r:02X}{g:02X}{b:02X}'
                grp_xml = make_marker_group(mx, my, TRIANGLE_W, TRIANGLE_H, rgb_hex, text, id_counter)
                id_counter += 3
                spTree.append(etree.fromstring(grp_xml))
                placed += 1
                print(f'    ✓ {ch} ({pos}) {d["elect"]}: {d["time_s"]:.2f}s #{rgb_hex}')
            total_markers += placed

            # テーブル画像を追加
            img_filename = f'table_slide{snum}.png'
            img_path = os.path.join(tmpdir, 'ppt', 'media', img_filename)
            render_table_image(table_rows, en_time_str, img_path)
            # slide relsに画像リレーションを追加
            slide_rels_file = os.path.join(rels_dir, f'slide{snum}.xml.rels')
            srels_tree = etree.parse(slide_rels_file)
            srels_root = srels_tree.getroot()
            max_srid = max((int(r.get('Id', 'rId0').replace('rId', '')) for r in srels_root), default=0)
            img_rid = f'rId{max_srid + 1}'
            etree.SubElement(srels_root, 'Relationship').attrib.update({
                'Id': img_rid,
                'Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                'Target': f'../media/{img_filename}'})
            srels_tree.write(slide_rels_file, xml_declaration=True, encoding='UTF-8', standalone=True)
            pic_xml = make_pic_xml(TABLE_X, TABLE_Y, TABLE_IMG_W, TABLE_IMG_H,
                                   id_counter, img_rid, img_filename)
            id_counter += 1
            spTree.append(etree.fromstring(pic_xml))
            print(f'    テーブル画像追加: {len(table_rows)}行')

            slide_tree.write(slide_file, xml_declaration=True, encoding='UTF-8', standalone=True)

        pres_tree.write(pres_path, xml_declaration=True, encoding='UTF-8', standalone=True)
        prels_tree.write(prels_path, xml_declaration=True, encoding='UTF-8', standalone=True)
        ct_tree.write(ct_path, xml_declaration=True, encoding='UTF-8', standalone=True)

        print(f'\n[4/4] PPTX生成中...')
        with zipfile.ZipFile(output_file, 'w', zipfile.ZIP_DEFLATED) as zout:
            for root_dir, dirs, files in os.walk(tmpdir):
                for f in files:
                    full = os.path.join(root_dir, f)
                    zout.write(full, os.path.relpath(full, tmpdir))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

    print(f'\n{"=" * 60}')
    print(f'完了！ {len(seizure_sheets)}シート, {total_markers}マーカー')
    print(f'出力: {output_file}')
    return True


# ===== GUI =====

def select_files_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
    messagebox.showinfo('SEEG', '① Excelファイルを選択')
    ep = filedialog.askopenfilename(title='Excel', filetypes=[('Excel', '*.xlsx'), ('All files', '*.*')])
    if not ep: root.destroy(); return None
    messagebox.showinfo('SEEG', '② テンプレートPPTXを選択')
    tp = filedialog.askopenfilename(title='PPTX', filetypes=[('PowerPoint', '*.pptx'), ('All files', '*.*')],
                                     initialdir=os.path.dirname(ep))
    if not tp: root.destroy(); return None
    dn = os.path.splitext(os.path.basename(ep))[0] + '_マッピング結果.pptx'
    op = filedialog.asksaveasfilename(title='出力', defaultextension='.pptx', initialfile=dn,
                                       filetypes=[('PowerPoint', '*.pptx'), ('All files', '*.*')], initialdir=os.path.dirname(ep))
    if not op: root.destroy(); return None
    root.destroy()
    return (ep, tp, op)

def main():
    if len(sys.argv) == 4:
        ef, pf, of = sys.argv[1], sys.argv[2], sys.argv[3]
    else:
        r = select_files_gui()
        if not r: print('キャンセル'); return
        ef, pf, of = r
    success = process(ef, pf, of)
    if len(sys.argv) != 4:
        import tkinter as tk; from tkinter import messagebox
        if success: messagebox.showinfo('完了', f'出力: {of}')
        else: messagebox.showerror('エラー', 'エラー発生')

if __name__ == '__main__':
    main()
