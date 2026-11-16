from pathlib import Path
from zipfile import ZipFile
from io import BytesIO
import json
import posixpath
import re
import xml.etree.ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from PIL import Image

ROOT = Path('/Users/cc/Documents/GitHub/shangpin_system/outputs/20261116_christmas_purchase_sheet/imports')
SOURCE = Path('/Users/cc/Library/Containers/com.tencent.xinWeChat/Data/Documents/xwechat_files/wxid_w8kup0qd3ph512_efbd/temp/drag')
NS = {
    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
}
SPECS = [
    ('tutu_christmas', '11.13商品图片名称SKU对照表_追加11.9商品.xlsx', 2, 33),
    ('kaixuan_christmas', '11.13二店铺货对货单.xlsx', 2, 29),
]


def color_value(c):
    if c is None:
        return None
    return {'type': c.type, 'value': c.value, 'tint': c.tint}


def border_side(s):
    return {'style': s.style, 'color': color_value(s.color)} if s else None


def style_of(c):
    return {
        'style_id': c.style_id,
        'number_format': c.number_format,
        'font': {
            'name': c.font.name, 'size': c.font.sz, 'bold': c.font.b,
            'italic': c.font.i, 'underline': c.font.u,
            'color': color_value(c.font.color),
        },
        'fill': {
            'pattern': c.fill.patternType,
            'foreground': color_value(c.fill.fgColor),
            'background': color_value(c.fill.bgColor),
        },
        'alignment': {
            'horizontal': c.alignment.horizontal,
            'vertical': c.alignment.vertical,
            'wrap_text': c.alignment.wrapText,
            'rotation': c.alignment.textRotation,
            'shrink_to_fit': c.alignment.shrinkToFit,
            'indent': c.alignment.indent,
        },
        'border': {k: border_side(getattr(c.border, k)) for k in ['left', 'right', 'top', 'bottom']},
    }


def resolve_target(part, target):
    if target.startswith('/'):
        return target.lstrip('/')
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def relationship_map(z, part):
    relpath = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    tree = ET.fromstring(z.read(relpath))
    return {x.attrib['Id']: resolve_target(part, x.attrib['Target']) for x in tree}


def drawing_images(z):
    rows = {}
    for part in z.namelist():
        if not re.fullmatch(r'xl/drawings/drawing\d+\.xml', part):
            continue
        rels = relationship_map(z, part)
        tree = ET.fromstring(z.read(part))
        for anchor in tree:
            start = anchor.find('xdr:from', NS)
            pic = anchor.find('xdr:pic', NS)
            if start is None or pic is None:
                continue
            marker = {x.tag.split('}')[-1]: int(x.text) for x in start}
            row = marker['row'] + 1
            col = marker['col'] + 1
            assert row not in rows, ('Multiple images at row', row)
            blip = pic.find('.//a:blip', NS)
            image_part = rels[blip.attrib['{' + NS['r'] + '}embed']]
            ext = anchor.find('xdr:ext', NS)
            rows[row] = {
                'source_kind': 'drawing', 'source_zip_part': image_part,
                'anchor_column': get_column_letter(col), 'anchor_row': row,
                'anchor_type': anchor.tag.split('}')[-1], 'anchor_marker_zero_based': marker,
                'display_extent_emu': dict(ext.attrib) if ext is not None else None,
            }
    return rows


def wps_images(z):
    part = 'xl/cellimages.xml'
    if part not in z.namelist():
        return {}
    tree = ET.fromstring(z.read(part))
    rels = relationship_map(z, part)
    result = {}
    for pic in tree.findall('.//xdr:pic', NS):
        meta = pic.find('xdr:nvPicPr/xdr:cNvPr', NS)
        blip = pic.find('.//a:blip', NS)
        result[meta.attrib['name']] = {
            'source_kind': 'wps_dispimg',
            'source_zip_part': rels[blip.attrib['{' + NS['r'] + '}embed']],
            'wps_id': meta.attrib['name'], 'description': meta.attrib.get('descr', ''),
        }
    return result


def extract_table(key, filename, start, end):
    path = SOURCE / filename
    book = load_workbook(path, data_only=False)
    cached = load_workbook(path, data_only=True)
    sheet = book.active
    cache_sheet = cached[sheet.title]
    table_dir = ROOT / key
    table_dir.mkdir(parents=True, exist_ok=True)
    with ZipFile(path) as z:
        images = drawing_images(z)
        wps = wps_images(z)
        records = []
        for rownum in range(start, end + 1):
            cells = []
            image = images.get(rownum)
            for col in range(1, sheet.max_column + 1):
                c = sheet.cell(rownum, col)
                cells.append({'coordinate': c.coordinate, 'column': get_column_letter(col),
                              'value': c.value, 'type': c.data_type,
                              'cached_value': cache_sheet.cell(rownum, col).value,
                              'style': style_of(c)})
                if c.data_type == 'f' and 'DISPIMG' in c.value:
                    image_id = re.search(r'DISPIMG\("([^"]+)"', c.value).group(1)
                    assert image is None, ('Duplicate native/drawing image', rownum)
                    image = dict(wps[image_id], anchor_column=get_column_letter(col), anchor_row=rownum)
            assert image is not None, (key, rownum, 'Missing image')
            assert image['anchor_column'] == 'B'
            raw = z.read(image['source_zip_part'])
            suffix = Path(image['source_zip_part']).suffix
            img_path = table_dir / f'row-{rownum:02d}{suffix}'
            img_path.write_bytes(raw)
            with Image.open(BytesIO(raw)) as im:
                image = dict(image, file=str(img_path), format=im.format, width_px=im.width, height_px=im.height)
            records.append({
                'source_row': rownum,
                'values': [c['value'] for c in cells],
                'cells': cells,
                'height_points': sheet.row_dimensions[rownum].height,
                'row_hidden': sheet.row_dimensions[rownum].hidden,
                'image': image,
            })
    headers = [{'coordinate': sheet.cell(1, c).coordinate, 'value': sheet.cell(1, c).value,
                'style': style_of(sheet.cell(1, c))} for c in range(1, sheet.max_column + 1)]
    columns = []
    for c in range(1, sheet.max_column + 1):
        letter = get_column_letter(c)
        dim = sheet.column_dimensions[letter]
        columns.append({'letter': letter, 'width': dim.width, 'hidden': dim.hidden,
                        'best_fit': dim.bestFit, 'min': dim.min, 'max': dim.max})
    return {
        'key': key, 'source_file': str(path), 'source_sheet': sheet.title,
        'source_dimension': sheet.calculate_dimension(),
        'selected_source_rows': [start, end], 'row_count': len(records),
        'source_total_product_rows': sheet.max_row - 1,
        'headers': headers, 'header_height_points': sheet.row_dimensions[1].height,
        'columns': columns, 'merged_ranges': list(map(str, sheet.merged_cells.ranges)),
        'freeze_panes': str(sheet.freeze_panes) if sheet.freeze_panes else None,
        'default_row_height': sheet.sheet_format.defaultRowHeight,
        'default_column_width': sheet.sheet_format.defaultColWidth,
        'auto_filter_ref': sheet.auto_filter.ref,
        'rows': records,
    }


if __name__ == '__main__':
    ROOT.mkdir(parents=True, exist_ok=True)
    tables = [extract_table(*spec) for spec in SPECS]
    assert [t['row_count'] for t in tables] == [32, 28]
    assert len({r['image']['file'] for t in tables for r in t['rows']}) == 60
    payload = {
        'tables': tables,
        'notes': [
            '只提取第一附件行2–33的32款圣诞商品，未导入行34–43的10个11.9商品。',
            '第一附件B列原值4和两条DISPIMG公式均保留在values/cells；真实图片另存image.file。',
            '没有改写来源工作簿、店铺名称、SKU、备注或没同款原值。',
        ],
    }
    dest = ROOT / 'source_data.json'
    dest.write_text(json.dumps(payload, ensure_ascii=False, indent=2))
    print(dest)
    for table in tables:
        kinds = {}
        for row in table['rows']:
            k = row['image']['source_kind']
            kinds[k] = kinds.get(k, 0) + 1
        print(table['key'], table['source_sheet'], table['row_count'], kinds)
