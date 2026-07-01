"""Surgically write cell values into specific tabs of an .xlsx WITHOUT disturbing
anything else (charts, drawings, tables, other tabs, formulas, styles). Works by
rewriting only the target worksheet XML parts inside the zip and stream-copying
every other part byte-for-byte."""
import zipfile, re
from lxml import etree

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XMLNS = 'http://www.w3.org/XML/1998/namespace'

def col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def col_num(ref):
    letters = re.match(r'([A-Z]+)', ref).group(1)
    n = 0
    for ch in letters: n = n * 26 + (ord(ch) - 64)
    return n

def map_sheets(zf):
    """Return {sheet_name: 'xl/worksheets/sheetN.xml'}."""
    rels = etree.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
    rid2t = {r.get('Id'): r.get('Target') for r in rels}
    wb = etree.fromstring(zf.read('xl/workbook.xml'))
    out = {}
    for sh in wb.find(f'{{{MAIN}}}sheets'):
        tgt = rid2t[sh.get(f'{{{REL}}}id')]
        out[sh.get('name')] = tgt if tgt.startswith('xl/') else 'xl/' + tgt.lstrip('/')
    return out

def _set_value(c, val):
    """Set a <c> cell's value; preserve its style attr (s=), replace type+content."""
    for ch in list(c): c.remove(ch)              # drop old <v>/<is>/<f>
    c.attrib.pop('s', None)                      # drop inherited style (avoids date/other misformat)
    if val is None or val == '':
        c.attrib.pop('t', None)
        return
    if isinstance(val, bool):
        val = int(val)
    if isinstance(val, (int, float)):
        c.attrib.pop('t', None)                  # numeric = no type attr
        v = etree.SubElement(c, f'{{{MAIN}}}v')
        v.text = repr(val) if isinstance(val, float) else str(val)
    else:
        c.set('t', 'inlineStr')                  # inline string = don't touch sharedStrings
        is_ = etree.SubElement(c, f'{{{MAIN}}}is')
        t = etree.SubElement(is_, f'{{{MAIN}}}t')
        t.text = str(val)
        t.set(f'{{{XMLNS}}}space', 'preserve')

def edit_sheet(xml_bytes, writes, start_row):
    """writes = {col_num: [values]}. Write each column's values from start_row down,
    then blank that column in any stale rows below the new data. Everything else is
    left exactly as-is."""
    root = etree.fromstring(xml_bytes)
    sd = root.find(f'{{{MAIN}}}sheetData')
    rows = {int(r.get('r')): r for r in sd.findall(f'{{{MAIN}}}row')}

    def get_row(rn):
        if rn in rows: return rows[rn]
        r = etree.SubElement(sd, f'{{{MAIN}}}row'); r.set('r', str(rn))
        rows[rn] = r
        # keep <row> elements ordered by row number
        sd[:] = sorted(sd, key=lambda e: int(e.get('r')))
        return r

    def get_cell(row_el, cn, rn):
        ref = col_letter(cn) + str(rn)
        for c in row_el.findall(f'{{{MAIN}}}c'):
            if c.get('r') == ref: return c
        c = etree.SubElement(row_el, f'{{{MAIN}}}c'); c.set('r', ref)
        row_el[:] = sorted(row_el, key=lambda e: col_num(e.get('r')))  # cells ordered by column
        return c

    # find each column's current last non-empty row (to clear stale rows beyond new data)
    old_last = {cn: start_row - 1 for cn in writes}
    for rn, rel in rows.items():
        if rn < start_row: continue
        for c in rel.findall(f'{{{MAIN}}}c'):
            cn = col_num(c.get('r'))
            if cn in writes and (c.find(f'{{{MAIN}}}v') is not None or c.find(f'{{{MAIN}}}is') is not None):
                old_last[cn] = max(old_last[cn], rn)

    for cn, vals in writes.items():
        for i, val in enumerate(vals):
            rn = start_row + i
            _set_value(get_cell(get_row(rn), cn, rn), val)
        for rn in range(start_row + len(vals), old_last[cn] + 1):   # blank stale tail
            if rn in rows:
                for c in rows[rn].findall(f'{{{MAIN}}}c'):
                    if col_num(c.get('r')) == cn:
                        _set_value(c, None)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def surgical_write(src_path, dst_path, sheet_updates):
    """sheet_updates = {sheet_name: {'start_row': int, 'writes': {col_num: [values]}}}.
    Rewrites only those sheets; copies every other zip part unchanged."""
    with zipfile.ZipFile(src_path) as zin:
        name2path = map_sheets(zin)
        targets = {}
        for sheet, spec in sheet_updates.items():
            if sheet in name2path:                       # skip sheets that don't exist (e.g. no CA tab)
                targets[name2path[sheet]] = edit_sheet(zin.read(name2path[sheet]),
                                                       spec['writes'], spec['start_row'])
        with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = targets.get(item.filename)
                zout.writestr(item, data if data is not None else zin.read(item.filename))
    return list(targets)
