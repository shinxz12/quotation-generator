import os, re, zipfile, subprocess
from datetime import datetime
from openpyxl import load_workbook
from collections import defaultdict, OrderedDict

UNPACK = '/sessions/amazing-compassionate-hopper/mnt/.claude/skills/docx/scripts/office/unpack.py'
HD_TMPL  = '/sessions/amazing-compassionate-hopper/mnt/baogia/hop_dong.docx'
BB_TMPL  = '/sessions/amazing-compassionate-hopper/mnt/baogia/bien_ban_nghiem_thu.docx'
BG_TMPL  = '/sessions/amazing-compassionate-hopper/mnt/baogia/bao_gia.xlsx'
OUT_BASE = '/sessions/amazing-compassionate-hopper/mnt/baogia/output'
DATA_FILE = '/sessions/amazing-compassionate-hopper/mnt/baogia/data_2.xlsx'

# ============================================================
# ADDRESSES
# ============================================================
ADDRESSES = {
    # Nguồn: PLO.vn - địa chỉ mới sau sáp nhập (dùng tên phường/xã mới, bỏ cấp quận/huyện)
    'UBND Phường Tân Hưng':    'Số 9 Đường 2A, Phường Tân Hưng, TP. Hồ Chí Minh',
    'UBND Nhuận Đức':          'Số 1A Đường Bà Thiên, Xã Nhuận Đức, TP. Hồ Chí Minh',
    'UBND xã Củ Chi':          'Số 314 Đường Phan Văn Khải, Xã Củ Chi, TP. Hồ Chí Minh',
    'UBND Tân Vĩnh Lộc':      'Số 2206 Đường Trần Văn Giàu, Xã Tân Vĩnh Lộc, TP. Hồ Chí Minh',
    'UBND Bình Qưới':          'Số 1 Khu Hành Chính Thanh Đa, Phường Bình Quới, TP. Hồ Chí Minh',
    'UBND Tân Mỹ':             'Số 7 Tân Phú, Phường Tân Mỹ, TP. Hồ Chí Minh',
    'UBND Thới An':            'Số 340 Lê Văn Khương, Phường Thới An, TP. Hồ Chí Minh',
    'UBND An Đông':            'Số 209 An Dương Vương, Phường An Đông, TP. Hồ Chí Minh',
    'UBND Phú Định':           'Số 184 Lưu Hữu Phước, Phường Phú Định, TP. Hồ Chí Minh',
    'UBND Bàn Cờ':             'Số 296-298 Nguyễn Thiện Thuật, Phường Bàn Cờ, TP. Hồ Chí Minh',
    'UBND Bình Tiên':          'Số 107 Cao Văn Lầu, Phường Bình Tiên, TP. Hồ Chí Minh',
    'UBND Thông Tây Hội':      'Số 175 Nguyễn Văn Khối, Phường Thông Tây Hội, TP. Hồ Chí Minh',
    'UBND Vườn Lài':           'Số 168 Hùng Vương, Phường Vườn Lài, TP. Hồ Chí Minh',
    'UBND Tân Hòa':            'Số 356A Bắc Hải, Phường Tân Hòa, TP. Hồ Chí Minh',
    'UBND Phú Thọ Hòa':       'Số 146 Độc Lập, Phường Phú Thọ Hòa, TP. Hồ Chí Minh',
    'UBND Chợ Quán':           'Số 462-464 An Dương Vương, Phường Chợ Quán, TP. Hồ Chí Minh',
    'UBND Tăng Nhơn Phú':     'Số 29 Lê Văn Việt, Phường Tăng Nhơn Phú, TP. Hồ Chí Minh',
    'UBND Tân Sơn Hòa':       'Số 291 Lê Văn Sỹ, Phường Tân Sơn Hòa, TP. Hồ Chí Minh',
    'UBND Minh Phụng':        'Số 139B Thuận Kiều, Phường Minh Phụng, TP. Hồ Chí Minh',
    'UBND Phú Hòa Đông':      'Số 269 Tỉnh Lộ 8, Xã Phú Hòa Đông, TP. Hồ Chí Minh',
    'UBND Tân Thuận':          'Số 342 Huỳnh Tấn Phát, Phường Tân Thuận, TP. Hồ Chí Minh',
    'UBND Cầu Ông Lãnh':      'Số 105 Trần Đình Xu, Phường Cầu Ông Lãnh, TP. Hồ Chí Minh',
    'UBND Chánh Hưng':        'Số 39 Dương Bạch Mai, Phường Chánh Hưng, TP. Hồ Chí Minh',
    'UBND Tân Bình':           'Số 387A Trường Chinh, Phường Tân Bình, TP. Hồ Chí Minh',
    'UBND Tân Sơn':            'Số 822 Trường Chinh, Phường Tân Sơn, TP. Hồ Chí Minh',
    'UBND Thạnh Mỹ Tây':      'Số 85/16 Phạm Viết Chánh, Phường Thạnh Mỹ Tây, TP. Hồ Chí Minh',
    'UBND Bình Tây':           'Số 178/7R Hậu Giang, Phường Bình Tây, TP. Hồ Chí Minh',
    'UBND Bảy Hiền':           'Số 1129/20 Lạc Long Quân, Phường Bảy Hiền, TP. Hồ Chí Minh',
    'UBND Bình Phú':           'Số 15 Đường Chợ Lớn, Phường Bình Phú, TP. Hồ Chí Minh',
    'UBND An Hội Tây':         'Số 397 Phan Huy Ích, Phường An Hội Tây, TP. Hồ Chí Minh',
    'UBND Xuân Thới Sơn':     'Số 1A Đường Lê Thị Kim, Xã Xuân Thới Sơn, TP. Hồ Chí Minh',
    'UBND Xã Bình Chánh':     'Số 345 Đường Trịnh Như Khuê, Xã Bình Chánh, TP. Hồ Chí Minh',
    'UBND Phường Phú Thọ':    'Số 233-235 Lê Đại Hành, Phường Phú Thọ, TP. Hồ Chí Minh',
    'UBND Phường Phú Hòa Đông':'Số 269 Tỉnh Lộ 8, Xã Phú Hòa Đông, TP. Hồ Chí Minh',
    'UBND Phường Thới An':    'Số 340 Lê Văn Khương, Phường Thới An, TP. Hồ Chí Minh',
    'Trung Tâm Hành Chính Công': 'Số 86 Lê Thánh Tôn, Phường Bến Nghé, TP. Hồ Chí Minh',
    'UBND Gia Định':           'Số 58 Hoàng Hoa Thám, Phường Gia Định, TP. Hồ Chí Minh',
    'UBND Bà Điểm':            'Số 14/9 Phan Văn Hớn, Xã Bà Điểm, TP. Hồ Chí Minh',
    'UBND Phường Bình Dã':    'Hàng 1, Ấp Vĩnh Bình, Xã Bình Giã, TP. Hồ Chí Minh',
    'UBND Bàn cờ':             'Số 296-298 Nguyễn Thiện Thuật, Phường Bàn Cờ, TP. Hồ Chí Minh',
    'UBND Xuân Hòa':           'Số 99-99A Trần Quốc Thảo, Phường Xuân Hòa, TP. Hồ Chí Minh',
    'UBND Phường Bình Hưng':  'Số A10/26A Đường Số 10, Xã Bình Hưng, TP. Hồ Chí Minh',
    'UBND Phường Hưng Long':  'Số 564 Đoàn Nguyễn Tuấn, Xã Hưng Long, TP. Hồ Chí Minh',
    'UBND Hạnh Thông':        'Số 306 Nguyễn Văn Nghi, Phường Hạnh Thông, TP. Hồ Chí Minh',
    'UBND Phường Cầu Ông Lãnh':'Số 105 Trần Đình Xu, Phường Cầu Ông Lãnh, TP. Hồ Chí Minh',
    'UBND Tân Định':           'Số 58B Nguyễn Đình Chiểu, Phường Tân Định, TP. Hồ Chí Minh',
    'UBND Phường Dĩ An':      'Đường Số 10, Phường Dĩ An, TP. Hồ Chí Minh',
    'UBND Phường Lái Thiêu':  'Khu Phố Chợ, Phường Lái Thiêu, TP. Hồ Chí Minh',
    'UBND Phường Xóm Chiếu':  'Số 18 Đoàn Như Hài, Phường Xóm Chiếu, TP. Hồ Chí Minh',
    'UBND Phường Phú Nhuận':  'Số 159 Nguyễn Văn Trỗi, Phường Phú Nhuận, TP. Hồ Chí Minh',
    'UBND Phường Sài Gòn':    'Số 45-47 Lê Duẩn, Phường Sài Gòn, TP. Hồ Chí Minh',
}

# ============================================================
# VIETNAMESE NUMBER TO WORDS
# ============================================================
ONES = ['', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín']
TENS = ['', 'mười', 'hai mươi', 'ba mươi', 'bốn mươi', 'năm mươi',
        'sáu mươi', 'bảy mươi', 'tám mươi', 'chín mươi']

def say_hundreds(n):
    if n == 0: return ''
    h, r = divmod(n, 100)
    t, o = divmod(r, 10)
    res = ONES[h] + ' trăm' if h else ''
    if t:
        res += (' ' if res else '') + TENS[t]
        if o == 1 and t > 1: res += ' mốt'
        elif o == 4 and t > 0: res += ' tư'
        elif o == 5: res += ' lăm'
        elif o: res += ' ' + ONES[o]
    elif o:
        res += (' lẻ ' if h else '') + ONES[o]
    return res.strip()

def number_to_vn(n):
    n = int(round(n))
    if n == 0: return 'Không đồng'
    parts = []
    if n >= 1_000_000_000:
        parts.append(say_hundreds(n // 1_000_000_000) + ' tỷ')
        n %= 1_000_000_000
    if n >= 1_000_000:
        parts.append(say_hundreds(n // 1_000_000) + ' triệu')
        n %= 1_000_000
    if n >= 1_000:
        parts.append(say_hundreds(n // 1_000) + ' nghìn')
        n %= 1_000
    if n:
        parts.append(say_hundreds(n))
    result = ' '.join(p for p in parts if p)
    return result[0].upper() + result[1:] + ' đồng'

def fmt(n): return f"{int(round(n)):,}".replace(',', '.')

# ============================================================
# DATA PARSING
# ============================================================
def get_row_refs(formula):
    """Get all row numbers referenced in a formula like =SUM(G5:G9) or =G34+G37+G46."""
    s = str(formula or '')
    rows = set()
    # Handle ranges first (A1:A10)
    for m in re.finditer(r'[A-Za-z]+(\d+):[A-Za-z]+(\d+)', s):
        for r in range(int(m.group(1)), int(m.group(2))+1):
            rows.add(r)
    # Single refs not inside a range expression
    stripped = re.sub(r'[A-Za-z]+\d+:[A-Za-z]+\d+', '', s)
    for m in re.finditer(r'[A-Za-z]+(\d+)', stripped):
        rows.add(int(m.group(1)))
    return sorted(rows)


def enrich_units_with_structure(units):
    """
    For each unit, parse data_2.xlsx formulas to get:
      - Correct items per section (traced from formula rows)
      - Correct financial values: tt/thue/sau from UBND formula row G/H/I
    Populates unit['financials'] = {sections, tt, thue, sau, tong, phi}
    """
    wb_f = load_workbook(DATA_FILE, data_only=False)
    wb_v = load_workbook(DATA_FILE, data_only=True)

    for unit in units:
        sh = unit.get('sheet', '')
        xlsx_row = unit.get('xlsx_row')
        if not xlsx_row or sh not in wb_f:
            continue

        ws_f = wb_f[sh]
        ws_v = wb_v[sh]

        tt    = float(ws_v.cell(xlsx_row, 7).value or 0)
        thue  = float(ws_v.cell(xlsx_row, 8).value or 0)
        sau   = float(ws_v.cell(xlsx_row, 9).value or 0)

        ubnd_formula = str(ws_f.cell(xlsx_row, 7).value or '')
        level1_rows  = get_row_refs(ubnd_formula)

        sections   = []   # list of {name, subtotal, items, is_phi}
        leaf_items = []   # items directly in UBND formula (not via section header)

        for lr in level1_rows:
            b = str(ws_f.cell(lr, 2).value or '').strip().rstrip()
            c = str(ws_f.cell(lr, 3).value or '').strip()
            g_val     = float(ws_v.cell(lr, 7).value or 0)
            g_formula = str(ws_f.cell(lr, 7).value or '')
            c_upper   = c.upper()

            if b in ('I', 'II', 'III', 'IV', 'V'):
                # Section header row
                is_phi   = 'PHÍ DỊCH VỤ' in c_upper
                sub_rows = get_row_refs(g_formula)
                # If sub_rows = {lr} only → leaf section (e.g. PHÍ DV with =E*F formula)
                is_leaf  = (sub_rows == [lr])

                items = []
                if not is_leaf and not is_phi:
                    for ir in sub_rows:
                        if ir == lr: continue
                        cv = ws_v.cell(ir, 3).value
                        dv = ws_v.cell(ir, 4).value
                        ev = ws_v.cell(ir, 5).value
                        fv = ws_v.cell(ir, 6).value
                        if cv and dv:
                            sl = float(ev or 0)
                            dg = float(fv or 0)
                            items.append({
                                'section': c_upper,
                                'noi_dung': str(cv).strip(),
                                'dvt': str(dv).strip(),
                                'sl': sl, 'don_gia': dg,
                                'thanh_tien': sl * dg  # for display
                            })

                sections.append({'name': c_upper, 'subtotal': g_val,
                                 'items': items, 'is_phi': is_phi})
            else:
                # Leaf item directly in UBND formula (e.g. Bình Qưới row 97)
                cv = ws_v.cell(lr, 3).value
                dv = ws_v.cell(lr, 4).value
                ev = ws_v.cell(lr, 5).value
                fv = ws_v.cell(lr, 6).value
                if cv and dv:
                    sl = float(ev or 0)
                    dg = float(fv or 0)
                    leaf_items.append({
                        'g_val': g_val,
                        'section': 'VẬT TƯ',
                        'noi_dung': str(cv).strip(),
                        'dvt': str(dv).strip(),
                        'sl': sl, 'don_gia': dg,
                        'thanh_tien': sl * dg
                    })

        # Merge leaf items into VT section (or append new section)
        if leaf_items:
            vt_sec = next((s for s in sections if 'VẬT TƯ' in s['name']), None)
            if vt_sec:
                vt_sec['items'].extend(leaf_items)
                vt_sec['subtotal'] += sum(i['g_val'] for i in leaf_items)
            else:
                sections.append({'name': 'VẬT TƯ',
                                 'subtotal': sum(i['g_val'] for i in leaf_items),
                                 'items': leaf_items, 'is_phi': False})

        tong = sum(s['subtotal'] for s in sections if not s['is_phi'])
        phi  = tt - tong

        unit['financials'] = {
            'sections': sections,
            'tt': tt, 'thue': thue, 'sau': sau,
            'tong': tong, 'phi': phi
        }


def parse_data():
    wb = load_workbook(DATA_FILE, data_only=True)

    def clean_name(name):
        name = re.sub(r'^\d+\.\s*', '', str(name).strip())
        name = re.sub(r'\s*\([^)]*(?:HỖ TRỢ|LINE|SỢI)[^)]*\)\s*$', '', name, flags=re.IGNORECASE)
        return name.strip()

    def parse_sheet(ws):
        units, current_unit, current_section = [], None, None
        merged_A = {}
        for merge in ws.merged_cells.ranges:
            if merge.min_col == 1 and merge.max_col == 1:
                v = ws.cell(merge.min_row, 1).value
                for r in range(merge.min_row, merge.max_row + 1):
                    merged_A[r] = v

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
            ri = row[0].row
            col_a = row[0].value
            if isinstance(col_a, datetime): current_date = col_a
            elif ri in merged_A and isinstance(merged_A[ri], datetime): current_date = merged_A[ri]

            col_b = row[1].value if len(row) > 1 else None
            col_c = row[2].value if len(row) > 2 else None
            col_d = row[3].value if len(row) > 3 else None
            col_e = row[4].value if len(row) > 4 else None
            col_f = row[5].value if len(row) > 5 else None
            if col_b is None and col_c is None: continue

            b_cell = row[1] if len(row) > 1 else None
            is_hdr = False
            if b_cell:
                fill = b_cell.fill
                bg = fill.fgColor.rgb if fill and fill.fgColor and fill.fgColor.type == 'rgb' else None
                if bg == 'FFFFFF00' and b_cell.font and b_cell.font.bold and isinstance(col_b, str): is_hdr = True

            if is_hdr:
                if current_unit: units.append(current_unit)
                current_unit = {'raw_name': str(col_b).strip(), 'name': clean_name(str(col_b).strip()),
                                'date': current_date, 'items': [], 'xlsx_row': ri}
                current_section = None
                continue
            if current_unit is None: continue

            b_str = str(col_b).strip() if col_b else ''
            if b_str.rstrip() in ['I','II','III','IV']:
                current_section = (str(col_c).strip() if col_c else '').upper()
                continue

            if col_c and col_d:
                sl = float(col_e or 0)
                dg = float(col_f or 0)
                current_unit['items'].append({
                    'section': current_section, 'noi_dung': str(col_c).strip(),
                    'dvt': str(col_d).strip(), 'sl': sl, 'don_gia': dg, 'thanh_tien': sl*dg
                })
        if current_unit: units.append(current_unit)
        return units

    all_units = []
    for sh in wb.sheetnames:
        if sh not in wb: continue
        units = parse_sheet(wb[sh])
        for u in units: u['sheet'] = sh
        all_units.extend(units)
    return all_units

def assign_contract_numbers(units):
    date_groups = defaultdict(list)
    for u in units: date_groups[u['date']].append(u)
    for d, group in date_groups.items():
        for i, u in enumerate(group):
            ds = d.strftime('%d%m') if d else '0000'
            stt = str(i+1).zfill(2)
            u['contract_no'] = f"{stt}{ds}/2026/HDDV/SUNEDU - TECHINO"
            u['stt'] = stt; u['date_str'] = ds
            u['day1'] = ds[0]; u['day2'] = ds[1]

def calc_f(unit):
    if 'financials' in unit:
        fin = unit['financials']
        secs = fin['sections']
        nc_sec = next((s for s in secs if 'NHÂN CÔNG' in s['name']), None)
        vt_sec = next((s for s in secs if 'VẬT TƯ'   in s['name']), None)
        return {
            'nc':   nc_sec['subtotal'] if nc_sec else 0,
            'vt':   vt_sec['subtotal'] if vt_sec else 0,
            'tong': fin['tong'], 'phi':  fin['phi'],
            'tt':   fin['tt'],   'thue': fin['thue'], 'sau': fin['sau']
        }
    # Fallback (non-data_2 sheets without struct)
    nc  = sum(i['thanh_tien'] for i in unit['items'] if i['section'] and 'NHÂN CÔNG' in i['section'])
    vt  = sum(i['thanh_tien'] for i in unit['items'] if i['section'] and 'VẬT TƯ'   in i['section'])
    oth = sum(i['thanh_tien'] for i in unit['items']
              if i['section'] and all(k not in i['section'] for k in ['NHÂN CÔNG','VẬT TƯ','PHÍ DỊCH VỤ']))
    tong = nc + vt + oth
    phi  = round(tong * 0.12)
    tt   = tong + phi
    thue = round(tt * 0.08)
    sau  = tt + thue
    return {'nc': nc, 'vt': vt, 'tong': tong, 'phi': phi, 'tt': tt, 'thue': thue, 'sau': sau}

# ============================================================
# TABLE ROW XML TEMPLATES
# ============================================================
SEC_ROW = '<w:tr w:rsidR="00510546" w14:paraId="4853F582" w14:textId="77777777" w:rsidTr="00510546"><w:trPr><w:trHeight w:val="705"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="388" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:noWrap/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__R__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3449" w:type="pct"/><w:gridSpan w:val="4"/><w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:noWrap/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">__SN__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1163" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:noWrap/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve"> __ST__ </w:t></w:r></w:p></w:tc></w:tr>'

ITEM_ROW = '<w:tr w:rsidR="00510546" w14:paraId="3A29924B" w14:textId="77777777" w:rsidTr="00510546"><w:trPr><w:trHeight w:val="715"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="388" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__IS__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1564" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:widowControl/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">__IN__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="598" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__DV__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="598" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__SL__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="985" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__DG__</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1163" w:type="pct"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders><w:shd w:val="clear" w:color="000000" w:fill="FFFFFF"/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr><w:p><w:pPr><w:widowControl/><w:jc w:val="center"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>__TT__</w:t></w:r></w:p></w:tc></w:tr>'

ROMAN = ['I','II','III','IV','V','VI']
def xe(s): return str(s).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')

def mk_sec(r, name, total):
    return SEC_ROW.replace('__R__',r).replace('__SN__',xe(name)).replace('__ST__',fmt(total))

def mk_item(stt, nd, dv, sl, dg, tt):
    sl_s = str(int(sl)) if sl==int(sl) else str(sl)
    return (ITEM_ROW.replace('__IS__',str(stt)).replace('__IN__',xe(nd))
            .replace('__DV__',xe(dv)).replace('__SL__',sl_s)
            .replace('__DG__',fmt(dg)).replace('__TT__',fmt(tt)))

def build_rows(unit):
    rows = []
    if 'financials' in unit:
        non_phi = [s for s in unit['financials']['sections'] if not s['is_phi']]
        for ri, sec in enumerate(non_phi):
            rows.append(mk_sec(ROMAN[ri], sec['name'], sec['subtotal']))
            for j, it in enumerate(sec['items']):
                rows.append(mk_item(j+1, it['noi_dung'], it['dvt'], it['sl'], it['don_gia'], it['thanh_tien']))
        return '\n'.join(rows)
    # Fallback
    secs = OrderedDict()
    for item in unit['items']:
        sec = (item['section'] or 'KHÁC').upper()
        if 'PHÍ DỊCH VỤ' in sec: continue
        secs.setdefault(sec, []).append(item)
    for ri, (sn, items) in enumerate(secs.items()):
        rows.append(mk_sec(ROMAN[ri], sn, sum(i['thanh_tien'] for i in items)))
        for j, it in enumerate(items):
            rows.append(mk_item(j+1, it['noi_dung'], it['dvt'], it['sl'], it['don_gia'], it['thanh_tien']))
    return '\n'.join(rows)

# ============================================================
# DOCX MODIFICATION (uses merged XML)
# ============================================================
def modify(xml, unit, f, is_bbnt=False):
    c = xml
    name = unit['name']
    addr = ADDRESSES.get(name, 'TP. Hồ Chí Minh, Việt Nam')
    stt  = unit['stt']
    d1, d2 = unit['day1'], unit['day2']
    ds   = unit['date_str']
    dobj = unit['date']

    # Contract number
    if not is_bbnt:
        # hop_dong: 4 separate runs: stt, day1, day2, "06/2026/HDDV"
        c = re.sub(
            r'(<w:t>)01(</w:t>)(.{10,600}?)(<w:t>)1(</w:t>)(.{10,600}?)(<w:t>)2(</w:t>)(.{10,600}?)(<w:t>06/2026/HDDV</w:t>)',
            lambda m: m.group(1)+stt+m.group(2)+m.group(3)+m.group(4)+d1+m.group(5)+m.group(6)+m.group(7)+d2+m.group(8)+m.group(9)+m.group(10),
            c, count=1, flags=re.DOTALL)
    else:
        # bbnt: 2 runs per occurrence (appears twice)
        c = re.sub(
            r'(<w:t[^>]*>)(\s*)01(\s*</w:t>)(.{10,400}?)(<w:t>)1206/2026/HDDV/SUNEDU - TECHINO(</w:t>)',
            lambda m: m.group(1)+m.group(2)+stt+m.group(3)+m.group(4)+m.group(5)+ds+'/2026/HDDV/SUNEDU - TECHINO'+m.group(6),
            c, flags=re.DOTALL)

    # UBND name
    if not is_bbnt:
        # hop_dong: single merged run "Địa điểm: UBND An Hội Tây"
        c = c.replace('Địa điểm: UBND An Hội Tây', f'Địa điểm: {name}')
    else:
        # bbnt: second run is " UBND An Hội Tây "
        c = c.replace(' UBND An Hội Tây ', f' {name} ')

    # Address
    c = c.replace('397 Phan Huy Ích', addr)
    c = c.replace(', An Hội Tây, Thành phố Hồ Chí Minh, Việt Nam.', '.')
    c = c.replace(', An Hội Tây,  Thành phố Hồ Chí Minh, Việt Nam.', '.')

    # Date
    if dobj:
        d = dobj.day
        c = c.replace('Hôm nay, ngày    tháng    năm 2026 giữa:',
                       f'Hôm nay, ngày {d} tháng 06 năm 2026 giữa:')
        if not is_bbnt:
            c = c.replace('Hôm nay, ngày   tháng  06  năm  2026,  chúng tôi gồm các bên:',
                           f'Hôm nay, ngày {d} tháng 06 năm 2026, chúng tôi gồm các bên:')
        else:
            c = c.replace('Hôm nay, ngày   tháng  06  năm  2026,  chúng tôi gồm các bên:',
                           'Hôm nay, ngày ....... tháng ....... năm 2026, chúng tôi gồm các bên:')
        c = re.sub(r'ký ngày\s*[…\.]+\s*tháng', f'ký ngày {d} tháng', c)

    # Financial summary values — replace both dot-format (hop_dong) and comma-format (bbnt)
    new_vals = [fmt(f['tong']), fmt(f['phi']), fmt(f['tt']), fmt(f['thue']), fmt(f['sau'])]
    dot_vals   = ['7.252.000', '870.240', '8.122.240', '649.779', '8.772.019']
    comma_vals = ['7,252,000', '870,240', '8,122,240', '649,779', '8,772,019']
    for dot, comma, nv in zip(dot_vals, comma_vals, new_vals):
        c = c.replace(dot, nv)
        c = c.replace(comma, nv)
    # Bằng chữ
    c = c.replace('Tám triệu bảy trăm bảy mươi hai nghìn không trăm mười chín đồng',
                  number_to_vn(f['sau']))
    return c

def replace_last_wt(row, val):
    """Replace the content of the last <w:t> element in a row."""
    matches = list(re.finditer(r'<w:t[^>]*>[^<]*</w:t>', row))
    if not matches: return row
    last = matches[-1]
    new_inner = re.sub(r'(>)[^<]*(</w:t>)', r'\g<1>' + val + r'\2', last.group())
    return row[:last.start()] + new_inner + row[last.end():]

def replace_table(xml, unit, f):
    c = xml
    idx = c.find('<w:t>STT</w:t>')
    if idx < 0: return c
    ts = c.rfind('<w:tbl>', 0, idx)
    te = c.find('</w:tbl>', idx) + len('</w:tbl>')
    rows = re.findall(r'<w:tr[ >].*?</w:tr>', c[ts:te], re.DOTALL)
    if len(rows) < 6: return c

    vals = [fmt(f['tong']), fmt(f['phi']), fmt(f['tt']), fmt(f['thue']), fmt(f['sau'])]
    updated_sum = [replace_last_wt(row, vals[i]) for i, row in enumerate(rows[-5:])]

    new_tbl = (c[ts:c.find(rows[0], ts)] +
               rows[0] + '\n' +
               build_rows(unit) + '\n' +
               '\n'.join(updated_sum) +
               '\n</w:tbl>')
    return c[:ts] + new_tbl + c[te:]

def gen_docx(tmpl_path, merged_xml, output_path, unit, f, is_bbnt=False):
    xml = modify(merged_xml, unit, f, is_bbnt)
    xml = replace_table(xml, unit, f)
    with zipfile.ZipFile(tmpl_path, 'r') as zin:
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == 'word/document.xml':
                    zout.writestr(item, xml.encode('utf-8'))
                else:
                    zout.writestr(item, zin.read(item.filename))

# ============================================================
# XLSX GENERATION
# ============================================================
def gen_bao_gia(unit, f, output_path):
    wb = load_workbook(BG_TMPL)
    ws = wb.active
    dobj = unit['date']
    ws.title = (f"{dobj.strftime('%d.%m') if dobj else ''} {unit['name']}")[:31]

    data_rows = []
    if 'financials' in unit:
        non_phi = [s for s in unit['financials']['sections'] if not s['is_phi']]
        for ri, sec in enumerate(non_phi):
            data_rows.append(('S', ROMAN[ri], sec['name'], sec['subtotal']))
            for j, it in enumerate(sec['items']):
                data_rows.append(('I', j+1, it['noi_dung'], it['dvt'], it['sl'], it['don_gia'], it['thanh_tien']))
    else:
        secs = OrderedDict()
        for item in unit['items']:
            sec = (item['section'] or 'KHÁC').upper()
            if 'PHÍ DỊCH VỤ' in sec: continue
            secs.setdefault(sec, []).append(item)
        for ri, (sn, items) in enumerate(secs.items()):
            data_rows.append(('S', ROMAN[ri], sn, sum(i['thanh_tien'] for i in items)))
            for j, it in enumerate(items):
                data_rows.append(('I', j+1, it['noi_dung'], it['dvt'], it['sl'], it['don_gia'], it['thanh_tien']))

    SR, TR = 21, 9
    # Unmerge data+summary area
    for m in [str(m) for m in ws.merged_cells.ranges if m.min_row >= SR]:
        try: ws.unmerge_cells(m)
        except: pass

    diff = len(data_rows) - TR
    if diff > 0: ws.insert_rows(SR, amount=diff)
    elif diff < 0: ws.delete_rows(SR, amount=-diff)

    for i, rd in enumerate(data_rows):
        r = SR + i
        if rd[0] == 'S':
            ws.cell(r,2).value=rd[1]; ws.cell(r,3).value=rd[2]
            for c in (4,5,6): ws.cell(r,c).value=None
            ws.cell(r,7).value=int(round(rd[3]))
        else:
            ws.cell(r,2).value=rd[1]; ws.cell(r,3).value=rd[2]; ws.cell(r,4).value=rd[3]
            ws.cell(r,5).value=rd[4]; ws.cell(r,6).value=int(round(rd[5])); ws.cell(r,7).value=int(round(rd[6]))

    sr = SR + len(data_rows)
    for i,(lbl,val) in enumerate([('TỔNG TIỀN',f['tong']),('PHÍ DỊCH VỤ',f['phi']),
                                   ('TỔNG TIỀN TRƯỚC THUẾ',f['tt']),('THUẾ VAT (8%)',f['thue']),
                                   ('THÀNH TIỀN SAU THUẾ',f['sau'])]):
        r=sr+i; ws.cell(r,2).value=lbl
        for c in (3,4,5,6): ws.cell(r,c).value=None
        ws.cell(r,7).value=int(round(val))

    for i, rd in enumerate(data_rows):
        if rd[0]=='S': ws.merge_cells(f'C{SR+i}:F{SR+i}')
    for i in range(5): ws.merge_cells(f'B{sr+i}:F{sr+i}')
    wb.save(output_path)

# ============================================================
# MAIN
# ============================================================
def main():
    # Pre-unpack templates to get merged XML
    print("Unpacking templates...")
    subprocess.run(['python3', UNPACK, HD_TMPL, '/tmp/hd_merged/'], check=True, capture_output=True)
    subprocess.run(['python3', UNPACK, BB_TMPL, '/tmp/bb_merged/'], check=True, capture_output=True)
    with open('/tmp/hd_merged/word/document.xml') as f: hd_xml = f.read()
    with open('/tmp/bb_merged/word/document.xml') as f: bb_xml = f.read()
    print("Templates ready.")

    print("Parsing data.xlsx...")
    units = parse_data()
    assign_contract_numbers(units)
    print(f"Found {len(units)} UBNDs")
    print("Loading formula structure from xlsx...")
    enrich_units_with_structure(units)
    enriched = sum(1 for u in units if 'financials' in u)
    print(f"Enriched {enriched}/{len(units)} units with xlsx formula structure")

    os.makedirs(OUT_BASE, exist_ok=True)
    errors = []
    for i, unit in enumerate(units):
        name = unit['name']
        d = unit['date']
        dp = d.strftime('%d%m') if d else '0000'
        safe = re.sub(r'[<>:"/\\|?*]', '', name).strip()[:60]
        folder = os.path.join(OUT_BASE, f"{dp}_{safe}")
        os.makedirs(folder, exist_ok=True)
        try:
            f = calc_f(unit)
            safe_name = re.sub(r'[<>:"/\\|?*]', '', name).strip()[:50]
            fn_hddv = f"{dp}_{safe_name}_HDDV.docx"
            fn_bbnt = f"{dp}_{safe_name}_BBNT.docx"
            fn_bg   = f"{dp}_{safe_name}_BG.xlsx"
            gen_docx(HD_TMPL, hd_xml, os.path.join(folder, fn_hddv), unit, f, False)
            gen_docx(BB_TMPL, bb_xml, os.path.join(folder, fn_bbnt), unit, f, True)
            gen_bao_gia(unit, f, os.path.join(folder, fn_bg))
            print(f"  [{i+1:2}/{len(units)}] OK {name} | {unit['contract_no']} | {fmt(f['sau'])}d")
        except Exception as e:
            import traceback
            errors.append((name, str(e)))
            print(f"  [{i+1:2}/{len(units)}] ERROR {name}: {e}")
            traceback.print_exc()

    print(f"\nDone! {len(units)-len(errors)}/{len(units)} success")
    if errors:
        for n, e in errors: print(f"  ERROR {n}: {e}")

    # Generate bang theo doi
    print("\nGenerating bang theo doi...")
    try:
        from openpyxl import load_workbook, Workbook
        from openpyxl.utils import get_column_letter
        from copy import copy

        def cp_style(src, dst):
            if src.font:          dst.font          = copy(src.font)
            if src.fill:          dst.fill          = copy(src.fill)
            if src.border:        dst.border        = copy(src.border)
            if src.alignment:     dst.alignment     = copy(src.alignment)
            if src.number_format: dst.number_format = src.number_format

        btd_tmpl = os.path.join(os.path.dirname(DATA_FILE), 'bang_theo_doi_2_final.xlsx')
        btd_out  = os.path.join(OUT_BASE, 'bang_theo_doi_2.xlsx')

        wb_tmpl = load_workbook(btd_tmpl)
        ws_tmpl = wb_tmpl.active

        wb = Workbook(); ws = wb.active
        ws.title = '2. Cap quang (2)'

        ws.merge_cells('A1:I1')
        c = ws['A1']; c.value = ws_tmpl['A1'].value; cp_style(ws_tmpl['A1'], c)

        for col, tc in enumerate(list(ws_tmpl.iter_rows(min_row=2, max_row=2))[0], 1):
            dc = ws.cell(row=2, column=col); dc.value = tc.value; cp_style(tc, dc)

        data_start, data_end = 4, 3 + len(units)
        for col, tc in enumerate(list(ws_tmpl.iter_rows(min_row=3, max_row=3))[0], 1):
            cp_style(tc, ws.cell(row=3, column=col))
        ws['A3'].value = 'TONG CONG'
        ws['E3'].value = f'=SUM(E{data_start}:E{data_end})'
        ws['F3'].value = f'=SUM(F{data_start}:F{data_end})'
        ws['G3'].value = f'=SUM(G{data_start}:G{data_end})'

        tmpl_dr = list(ws_tmpl.iter_rows(min_row=4, max_row=4))[0]
        for i, unit in enumerate(units):
            fi = calc_f(unit)
            rn = data_start + i
            for col, tc in enumerate(tmpl_dr, 1):
                cp_style(tc, ws.cell(row=rn, column=col))
            ws.cell(row=rn, column=1).value = unit.get('date')
            ws.cell(row=rn, column=2).value = unit.get('contract_no', '')
            ws.cell(row=rn, column=4).value = unit.get('name', '')
            ws.cell(row=rn, column=5).value = fi['tong']
            ws.cell(row=rn, column=6).value = fi['thue']
            ws.cell(row=rn, column=7).value = fi['sau']

        for col in range(1, 10):
            ltr = get_column_letter(col)
            dim = ws_tmpl.column_dimensions.get(ltr)
            if dim and dim.width: ws.column_dimensions[ltr].width = dim.width

        wb.save(btd_out)
        total_sau = sum(calc_f(u)['sau'] for u in units)
        print(f"Bang theo doi saved -> {btd_out}")
        print(f"Tong sau thue: {fmt(total_sau)}d")
    except Exception as e:
        import traceback
        print(f"ERROR generating bang theo doi: {e}")
        traceback.print_exc()

if __name__ == '__main__':
    main()
