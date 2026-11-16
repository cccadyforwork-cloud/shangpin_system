"""Center native XLSX pictures using the exported Normal Carlito 11 metrics.

Usage: python3 fix_native_anchors.py /absolute/path/to/final.xlsx

Only drawing oneCellAnchor/from/colOff values are changed.  Worksheet cells,
column widths, row heights, styles, picture bytes, rowOff and extents stay intact.
The workbook is replaced atomically, then read again and checked independently.
"""

import json
import math
import os
import posixpath
import re
import sys
from pathlib import Path
from zipfile import ZipFile

from lxml import etree


NS = {
    's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
}
EMU_PER_PIXEL = 9525
MDW = 7
EXPECTED_IMAGES = 90
TOLERANCE_PIXELS = 1


def parse(blob):
    return etree.fromstring(blob, etree.XMLParser(remove_blank_text=False))


def resolve_target(part, target):
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath(
        posixpath.join(posixpath.dirname(part), target)
    )


def relationships(parts, part):
    relpath = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    if relpath not in parts:
        return {}
    return {
        item.get('Id'): resolve_target(part, item.get('Target'))
        for item in parse(parts[relpath])
        if item.get('TargetMode') != 'External'
    }


def letter(index):
    value = ''
    while index:
        index, digit = divmod(index - 1, 26)
        value = chr(65 + digit) + value
    return value


def col_index(value):
    result = 0
    for char in value:
        result = result * 26 + ord(char.upper()) - 64
    return result


def column_pixels(width):
    if width >= 1:
        return math.floor(width * MDW + 5)
    return math.floor(width * (MDW + 5))


def verify_normal_font(parts):
    styles = parse(parts['xl/styles.xml'])
    named = styles.find('s:cellStyles', NS)
    normal = next((x for x in named if x.get('name') == 'Normal'), None) if named is not None else None
    xf_id = int(normal.get('xfId', '0')) if normal is not None else 0
    xfs = styles.find('s:cellStyleXfs', NS)
    font_id = int(xfs[xf_id].get('fontId', '0')) if xfs is not None else 0
    font = styles.find('s:fonts', NS)[font_id]
    name = font.find('s:name', NS).get('val')
    size = float(font.find('s:sz', NS).get('val'))
    if name != 'Carlito' or size != 11:
        raise ValueError(f'Expected Normal Carlito 11 for MDW=7, found {name} {size}.')


def sheets_geometry(parts):
    book = parse(parts['xl/workbook.xml'])
    rels = relationships(parts, 'xl/workbook.xml')
    result = []
    for node in book.find('s:sheets', NS):
        part = rels[node.get('{' + NS['r'] + '}id')]
        sheet = parse(parts[part])
        dimension = sheet.find('s:dimension', NS)
        tail = (dimension.get('ref', 'A1') if dimension is not None else 'A1').split(':')[-1]
        match = re.fullmatch(r'([A-Za-z]+)(\d+)', tail)
        max_col = col_index(match.group(1))
        max_row = int(match.group(2))
        # Artifact exports can omit <dimension>; derive real bounds from cells.
        for cell in sheet.findall('s:sheetData/s:row/s:c', NS):
            address=re.fullmatch(r'([A-Za-z]+)(\d+)',cell.get('r',''))
            if address:
                max_col=max(max_col,col_index(address.group(1)))
                max_row=max(max_row,int(address.group(2)))
        fmt = sheet.find('s:sheetFormatPr', NS)
        default_col = float(fmt.get('defaultColWidth', '8.43')) if fmt is not None else 8.43
        default_row = float(fmt.get('defaultRowHeight', '15')) if fmt is not None else 15
        column_defs = sheet.findall('s:cols/s:col', NS)
        columns = []
        for index in range(1, max_col + 1):
            definition = next((x for x in column_defs if int(x.get('min')) <= index <= int(x.get('max'))), None)
            width = float(definition.get('width', default_col)) if definition is not None else default_col
            if definition is not None and definition.get('hidden') == '1':
                raise ValueError(f'{node.get("name")} column {letter(index)} is hidden.')
            columns.append({'letter': letter(index), 'width': width, 'pixels': column_pixels(width)})
        row_defs = {int(x.get('r')): x for x in sheet.findall('s:sheetData/s:row', NS)}
        rows = []
        for index in range(1, max_row + 1):
            definition = row_defs.get(index)
            height = float(definition.get('ht', default_row)) if definition is not None else default_row
            if definition is not None and definition.get('hidden') == '1':
                raise ValueError(f'{node.get("name")} row {index} is hidden.')
            rows.append({'row': index, 'height_points': height, 'pixels': height * 4 / 3})
        sheet_rels = relationships(parts, part)
        drawings = [sheet_rels[x.get('{' + NS['r'] + '}id')] for x in sheet.findall('s:drawing', NS)]
        result.append({'name': node.get('name'), 'max_row': max_row, 'max_col': max_col,
                       'columns': columns, 'rows': rows, '_drawing_parts': drawings})
    return result


def anchor_state(anchor):
    marker = anchor.find('xdr:from', NS)
    extent = anchor.find('xdr:ext', NS)
    if marker is None or extent is None or etree.QName(anchor).localname != 'oneCellAnchor':
        raise ValueError('Only native oneCellAnchor pictures with fixed extents are supported.')
    return {
        'col': int(marker.find('xdr:col', NS).text),
        'row': int(marker.find('xdr:row', NS).text),
        'colOff': int(marker.find('xdr:colOff', NS).text),
        'rowOff': int(marker.find('xdr:rowOff', NS).text),
        'cx': int(extent.get('cx')), 'cy': int(extent.get('cy')),
    }


def check_anchor(state, geometry):
    if state['col'] != 1:
        raise ValueError(f'{geometry["name"]}: image is not anchored in column B.')
    cell_width = geometry['columns'][1]['pixels'] * EMU_PER_PIXEL
    row = state['row'] + 1
    cell_height = geometry['rows'][row - 1]['pixels'] * EMU_PER_PIXEL
    left, top, width, height = (state[k] for k in ['colOff', 'rowOff', 'cx', 'cy'])
    if width > cell_width or height > cell_height:
        raise ValueError(f'{geometry["name"]} row {row}: image exceeds native cell size.')
    if left < 0 or top < 0 or left + width > cell_width or top + height > cell_height:
        raise ValueError(f'{geometry["name"]} row {row}: image spills outside column B or its row.')
    dx = abs(left + width / 2 - cell_width / 2) / EMU_PER_PIXEL
    dy = abs(top + height / 2 - cell_height / 2) / EMU_PER_PIXEL
    if dx > TOLERANCE_PIXELS or dy > TOLERANCE_PIXELS:
        raise ValueError(f'{geometry["name"]} row {row}: image not centered, dx={dx}, dy={dy}.')


def main():
    if len(sys.argv) != 2:
        raise SystemExit('Usage: python3 fix_native_anchors.py /absolute/path/to/final.xlsx')
    path = Path(sys.argv[1]).expanduser().resolve()
    with ZipFile(path) as zin:
        if zin.testzip() is not None:
            raise ValueError('Source XLSX ZIP is corrupt.')
        infos = zin.infolist()
        parts = {item.filename: zin.read(item.filename) for item in infos}
    verify_normal_font(parts)
    geometries = sheets_geometry(parts)
    replacements = {}
    before = {}
    total = 0
    for geometry in geometries:
        count = 0
        max_width = 0
        for part in geometry['_drawing_parts']:
            drawing = parse(parts[part])
            for index, anchor in enumerate(drawing):
                if anchor.find('xdr:pic', NS) is None:
                    continue
                state = anchor_state(anchor)
                if state['col'] != 1:
                    raise ValueError(f'{geometry["name"]}: image is outside B.')
                native_width = geometry['columns'][1]['pixels'] * EMU_PER_PIXEL
                if state['cx'] > native_width:
                    raise ValueError(f'{geometry["name"]}: image is wider than native B, resizing forbidden.')
                before[(part, index)] = state
                anchor.find('xdr:from/xdr:colOff', NS).text = str((native_width - state['cx']) // 2)
                check_anchor(anchor_state(anchor), geometry)
                max_width = max(max_width, state['cx'] / EMU_PER_PIXEL)
                count += 1
            replacements[part] = etree.tostring(drawing, encoding='UTF-8', xml_declaration=True, standalone=True)
        geometry['image_count'] = count
        geometry['max_image_width_pixels'] = max_width
        total += count
    if total != EXPECTED_IMAGES:
        raise ValueError(f'Expected {EXPECTED_IMAGES} pictures, found {total}.')
    temp = path.with_name(path.name + '.native-anchors.tmp')
    try:
        with ZipFile(temp, 'w') as zout:
            for info in infos:
                zout.writestr(info, replacements.get(info.filename, parts[info.filename]))
        with ZipFile(temp) as test:
            if test.testzip() is not None:
                raise ValueError('Patched XLSX ZIP is corrupt.')
        os.replace(temp, path)
    finally:
        if temp.exists():
            temp.unlink()
    # Read back the actual replaced file. Verify every unchanged part byte-for-byte.
    with ZipFile(path) as final:
        if set(final.namelist()) != set(parts):
            raise ValueError('Package part list changed.')
        for name, original in parts.items():
            if name not in replacements and final.read(name) != original:
                raise ValueError(f'Unexpected non-drawing change: {name}')
        for geometry in geometries:
            for part in geometry['_drawing_parts']:
                drawing = parse(final.read(part))
                for index, anchor in enumerate(drawing):
                    if anchor.find('xdr:pic', NS) is None:
                        continue
                    state = anchor_state(anchor)
                    old = before[(part, index)]
                    if any(state[key] != old[key] for key in ['row', 'col', 'rowOff', 'cx', 'cy']):
                        raise ValueError(f'Row anchor or extent changed in {part}.')
                    check_anchor(state, geometry)
    for geometry in geometries:
        geometry.pop('_drawing_parts')
    geometry_path = path.parent / 'native_geometry.json'
    geometry_path.write_text(json.dumps({'sheets': geometries}, ensure_ascii=False, indent=2))
    print(json.dumps({'xlsx': str(path), 'native_geometry': str(geometry_path), 'images_checked': total,
                      'sheets': [{'name': x['name'], 'B_pixels': x['columns'][1]['pixels'],
                                  'images': x['image_count'], 'max_image_pixels': x['max_image_width_pixels']}
                                 for x in geometries]}, ensure_ascii=False))


if __name__ == '__main__':
    main()
