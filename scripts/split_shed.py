# -*- coding: utf-8 -*-
"""SPLIT SHED: cut one SHED NO. (0332 LKB, 0110 BMT, 0302 SCT) out of the whole-vessel
CLIS txt/xml, MF.xls and CNTRS.xls, the way the port system prints a per-delivery copy.

usage: python -X utf8 split_shed.py <job folder> [--shed 0332] [--gate 2|8] [--out <folder>]
Reads <job>/input (or <job>), writes <job>/output (or --out).
"""
import argparse, datetime, os, re, sys

import xlrd

SHEDS = {
    # shed: (file code, place of delivery, red note)
    '0332': ('lkb', 'THLKR', None),           # note from --gate
    '0110': ('bmt', 'THBMT', '/ BMT'),         # BMT / SCT: red "/ BMT" after LAEM CHABANG (PORT OF DISCHARGE)
    '0302': ('sct', 'THSCT', '/ SCT'),
}
GATES = {'2': '(ESCO GATE 2)', '8': '(TIFFA GATE 8)'}   # MF: 'LKB ' + gate, CNTRS: gate under THLKR

CNTR_RE = re.compile(r'^[A-Z]{4}\d{7}$')


def now_th():
    n = datetime.datetime.now()
    return n, n.strftime('%d/%m/') + str(n.year + 543) + n.strftime(' %H:%M:%S')


# ------------------------------------------------------------------ find files
def find_inputs(job):
    folder = os.path.join(job, 'input') if os.path.isdir(os.path.join(job, 'input')) else job
    found = {'txt775': [], 'txt325': [], 'xml': [], 'mman_txt': [], 'mman_xml': [], 'mf': None, 'cntrs': None}
    for name in sorted(os.listdir(folder)):
        p = os.path.join(folder, name)
        low = name.lower()
        if low.endswith('.txt'):
            with open(p, 'r', encoding='latin-1', newline='') as f:
                first = f.readline()
            if first.startswith('PSKV') and len(first.rstrip('\r\n')) < 200:
                # 775-wide CLIS (header PSKV + container lines) - an MMAN also starts with PSKV
                with open(p, 'r', encoding='latin-1', newline='') as f:
                    f.readline(); second = f.readline()
                if len(second.rstrip('\r\n')) == 775:
                    found['txt775'].append(p)
                elif re.match(r'^\S+\s+[A-Z]{5}TH[A-Z]{3}[A-Z]{5}\d{4}', second[:60]):
                    found['mman_txt'].append(p)          # MMAN: B/L lines + container lines
            elif len(first.rstrip('\r\n')) == 325:
                found['txt325'].append(p)
        elif low.endswith('.xml'):
            with open(p, 'r', encoding='utf-8', errors='replace') as f:
                head = f.read(400)
            if 'CustomsContainerList' in head:
                found['xml'].append(p)
            elif 'CustomsMasterSeaCargoManifest' in head:
                found['mman_xml'].append(p)
        elif low.endswith(('.xls', '.xlsx')):
            try:
                sh = xlrd.open_workbook(p, logfile=open(os.devnull, 'w')).sheet_by_index(0)
            except Exception:
                continue
            text = ' '.join(str(sh.cell_value(r, c)) for r in range(min(8, sh.nrows)) for c in range(sh.ncols))
            if 'CARGO MANIFEST' in text and not found['mf']:
                found['mf'] = p
            elif 'CONTAINER LIST FOR FEEDER' in text and not found['cntrs']:
                found['cntrs'] = p
    return folder, found


def clis_prefix(path):
    base = os.path.basename(path)
    m = re.match(r'^(clis)_', base, re.I)
    return m.group(1) if m else 'clis'


# ------------------------------------------------------------------ CLIS txt / xml
# REMARK field: 775 col 263 (35 wide), 325 col 276-296 (21 wide), xml <Remark>
REM775 = (262, 35)
REM325 = (275, 21)


def remark_rule(deliv, dg, reefer):
    """LKR: general cargo BY TRAIN, DG / reefer BY TRUCK; BMT BY BARGE; SCT BY TRUCK"""
    if deliv == 'THLKR':
        return 'BY TRUCK' if (dg or reefer) else 'BY TRAIN'
    return {'THBMT': 'BY BARGE', 'THSCT': 'BY TRUCK'}.get(deliv, '')


def read_clis(found, shed):
    """container -> {remark, dg, reefer, gw} of the shed, from the CLIS files (xml first)"""
    out = {}
    for p in found['xml']:
        for g in re.findall(r'<GoodsShipment>.*?</GoodsShipment>', open(p, encoding='utf-8').read(), re.S):
            if '<ShedNumberReleasePort>%s<' % shed not in g:
                continue
            no = re.search(r'<Number>(.*?)<', g).group(1)
            rem = re.search(r'<Remark>(.*?)</Remark>', g)
            size = re.search(r'<SizeAndTypeCode>(.*?)<', g)
            gw = re.search(r'<Weight>([\d.]+)<', g)
            out[no] = {'remark': rem.group(1).strip() if rem else '', 'dg': '<UNDGNumber>' in g,
                       'reefer': bool(size and size.group(1)[2:3] == 'R') or '<ReeferTemperature>' in g,
                       'gw': float(gw.group(1)) if gw else None}
    for p in found['txt775']:
        for l in open(p, encoding='latin-1').read().splitlines()[1:]:
            if l[60:64] != shed:
                continue
            no = l[:11]
            d = out.setdefault(no, {'remark': '', 'dg': False, 'reefer': False, 'gw': None})
            d['remark'] = d['remark'] or l[REM775[0]:REM775[0] + REM775[1]].strip()
            d['dg'] = d['dg'] or bool(l[200:205].strip())
            d['reefer'] = d['reefer'] or l[135:136] == 'R'
    for p in found['txt325']:
        for l in open(p, encoding='latin-1').read().splitlines():
            if l[298:302] != shed:
                continue
            no = l[39:50]
            d = out.setdefault(no, {'remark': '', 'dg': False, 'reefer': False, 'gw': None})
            d['remark'] = d['remark'] or l[REM325[0]:REM325[0] + REM325[1]].strip()
    return out


def put(line, start, width, text):
    return line[:start] + text[:width].ljust(width) + line[start + width:]


def split_txt(path, shed, pos, has_header, stamp, out_path, remarks=None):
    with open(path, 'r', encoding='latin-1', newline='') as f:
        raw = f.read()
    eol = '\r\n' if '\r\n' in raw else '\n'
    lines = raw.split(eol)
    if lines and lines[-1] == '':
        lines.pop()
    head = lines[:1] if has_header else []
    body = lines[1:] if has_header else lines
    keep = [l for l in body if l[pos:pos + 4] == shed]
    if not keep:
        return 0
    for i, l in enumerate(keep):        # REMARK filled / chosen by the user
        no, (st, w) = (l[:11], REM775) if has_header else (l[39:50], REM325)
        if remarks and remarks.get(no):
            keep[i] = put(l, st, w, remarks[no])
    if has_header:      # 775: last char = last-entry flag
        keep = [l[:-1] + 'N' for l in keep]
        keep[-1] = keep[-1][:-1] + 'Y'
    else:               # 325: print stamp yyyymmddHHMMSS + '0' at the end
        keep = [l[:-15] + stamp + '0' for l in keep]
    with open(out_path, 'w', encoding='latin-1', newline='') as f:
        f.write(eol.join(head + keep) + eol)
    return len(keep)


def set_xml_remark(g, text):
    if '<Remark>' in g:
        return re.sub(r'<Remark>.*?</Remark>', '<Remark>%s</Remark>' % text, g, count=1)
    return g.replace('</TotalGrossWeightInfo>', '</TotalGrossWeightInfo><Remark>%s</Remark>' % text, 1)


def split_xml(path, shed, out_path, remarks=None):
    with open(path, 'r', encoding='utf-8', newline='') as f:
        a = f.read()
    gs = re.findall(r'<GoodsShipment>.*?</GoodsShipment>', a, re.S)
    keep = [g for g in gs if '<ShedNumberReleasePort>%s<' % shed in g]
    if not keep:
        return 0
    if remarks:
        for i, g in enumerate(keep):
            no = re.search(r'<Number>(.*?)<', g).group(1)
            if remarks.get(no):
                keep[i] = set_xml_remark(g, remarks[no])
    keep = [g.replace('<LastEntry>Y</LastEntry>', '<LastEntry>N</LastEntry>') for g in keep]
    keep[-1] = keep[-1].replace('<LastEntry>N</LastEntry>', '<LastEntry>Y</LastEntry>')
    i = a.index('<GoodsShipment>')
    j = a.rindex('</GoodsShipment>') + len('</GoodsShipment>')
    with open(out_path, 'w', encoding='utf-8', newline='') as f:
        f.write(a[:i] + ''.join(keep) + a[j:])
    return len(keep)


# ------------------------------------------------------------------ MMAN txt / xml
def clis_recv_no(found):
    """ReceivedControlNumber given by customs to the CLIS (17 chars), e.g. 23691130100000005"""
    for p in found['xml']:
        m = re.search(r'<ReceivedControlNumber>(\d{17})<', open(p, encoding='utf-8').read(2000))
        if m:
            return m.group(1)
    for p in found['txt775']:
        h = open(p, encoding='latin-1').readline()
        if h[13:30].isdigit():
            return h[13:30]
    return None


def split_mman_txt(path, shed, out_path, recv=None):
    """header kept (ReceivedControlNumber, col 14-30, = the CLIS one when given);
    each B/L line (shed at col 51-54) with its container lines;
    the B/L line's last char = last-B/L flag: N, the last kept B/L Y"""
    with open(path, 'r', encoding='latin-1', newline='') as f:
        raw = f.read()
    eol = '\r\n' if '\r\n' in raw else '\n'
    lines = raw.split(eol)
    if lines and lines[-1] == '':
        lines.pop()
    head, blocks = lines[0], []
    if recv:
        head = head[:13] + recv + head[30:]
    for l in lines[1:]:
        if len(l) > 100:                      # B/L line
            blocks.append([l])
        elif blocks:
            blocks[-1].append(l)
    keep = [b for b in blocks if b[0][50:54] == shed]
    if not keep:
        return 0, 0
    for b in keep:
        b[0] = b[0][:-1] + 'N'
    keep[-1][0] = keep[-1][0][:-1] + 'Y'
    with open(out_path, 'w', encoding='latin-1', newline='') as f:
        f.write(eol.join([head] + [l for b in keep for l in b]) + eol)
    return len(keep), sum(len(b) - 1 for b in keep)


def split_mman_xml(path, shed, out_path, recv=None):
    with open(path, 'r', encoding='utf-8', newline='') as f:
        a = f.read()
    if recv:
        a = re.sub(r'<ReceivedControlNumber>.*?</ReceivedControlNumber>',
                   '<ReceivedControlNumber>%s</ReceivedControlNumber>' % recv, a, count=1)
    gs = re.findall(r'<GoodsShipment>.*?</GoodsShipment>', a, re.S)
    keep = [g for g in gs if '<ShedNumberReleasePort>%s<' % shed in g]
    if not keep:
        return 0, 0

    def flag(g, yn):                          # B/L-level LastEntry = the last one before <ContainerDetail>
        k = g.find('<ContainerDetail>')
        k = len(g) if k < 0 else k
        i = g.rfind('<LastEntry>', 0, k)
        if i < 0:
            return g
        return g[:i] + '<LastEntry>%s</LastEntry>' % yn + g[i + len('<LastEntry>Y</LastEntry>'):]
    keep = [flag(g, 'N') for g in keep]
    keep[-1] = flag(keep[-1], 'Y')
    i = a.index('<GoodsShipment>')
    j = a.rindex('</GoodsShipment>') + len('</GoodsShipment>')
    with open(out_path, 'w', encoding='utf-8', newline='') as f:
        f.write(a[:i] + ''.join(keep) + a[j:])
    return len(keep), sum(g.count('<ContainerDetail>') for g in keep)


# ------------------------------------------------------------------ Excel helpers
def s(v):
    return '' if v is None else str(v).strip()


def footer_text(old, deliv, stamp_th):
    m = re.match(r'(PortOfDischarge:\s*\S+)\s.*?(RecvControlNo:.*?)Print Date\s*:.*$', old)
    if not m:
        return old
    return '%s PlaceDelivery: %s %sPrint Date  : %s' % (m.group(1), deliv, m.group(2), stamp_th)


class Sheet:
    """Builds the output sheet row by row in a copy of the source sheet."""

    def __init__(self, xl, src_ws):
        self.s = src_ws
        src_ws.Copy()
        self.wb = xl.ActiveWorkbook
        try:                                  # the system's custom palette (grey total bands)
            self.wb.Colors = src_ws.Parent.Colors
        except Exception:
            pass
        self.d = self.wb.Worksheets(1)
        self.d.Cells.Clear()
        while self.d.Shapes.Count:
            self.d.Shapes(1).Delete()
        self.d.ResetAllPageBreaks()
        self.row = 1          # next free 1-based row
        self.page_h = 0.0
        self.page_starts = []

    def copy(self, src_row, shapes=False):
        n0 = self.d.Shapes.Count
        self.s.Rows(src_row).Copy(self.d.Rows(self.row))
        if not shapes:
            while self.d.Shapes.Count > n0:
                self.d.Shapes(self.d.Shapes.Count).Delete()
        self.d.Rows(self.row).RowHeight = self.s.Rows(src_row).RowHeight
        self.page_h += self.s.Rows(src_row).RowHeight
        self.row += 1
        return self.row - 1

    def copy_block(self, first, last):
        """copy rows first..last at once, shapes included"""
        n0 = self.d.Shapes.Count
        self.s.Range('%d:%d' % (first, last)).Copy(self.d.Range('A%d' % self.row))
        for i in range(n0 + 1, self.d.Shapes.Count + 1):     # dashed B/L lines: off the text
            shp = self.d.Shapes(i)
            if shp.Height == 0 and shp.Line.DashStyle != 1:
                shp.Top = shp.Top + 3.6
        for k in range(last - first + 1):
            h = self.s.Rows(first + k).RowHeight
            self.d.Rows(self.row + k).RowHeight = h
            self.page_h += h
        self.row += last - first + 1

    def blank(self, h=13.2):
        self.d.Rows(self.row).RowHeight = h
        self.page_h += h
        self.row += 1

    def hline(self, y, like):
        ln = self.d.Shapes.AddLine(0.6, y, 845.4, y)
        ln.Line.DashStyle = like.Line.DashStyle
        ln.Line.Weight = like.Line.Weight
        ln.Line.ForeColor.RGB = like.Line.ForeColor.RGB
        return ln

    def new_page(self):
        self.page_starts.append(self.row)
        self.page_h = 0.0

    def set_breaks(self):
        for r in self.page_starts[1:]:
            self.d.HPageBreaks.Add(self.d.Range('A%d' % r))


def export(sh, xls_path, pdf_path, notes, before_pdf=None):
    """save the .xls as built, then add the red notes and print to PDF (not saved)"""
    sh.set_breaks()
    if os.path.exists(xls_path):
        os.remove(xls_path)
    sh.wb.SaveAs(os.path.abspath(xls_path), FileFormat=56)
    if before_pdf:
        before_pdf(sh)
    for (r, c, text, size, *red_from) in notes:
        cell = sh.d.Cells(r, c)
        cell.Value = text
        if red_from:                    # only the tail red (LAEM CHABANG / BMT)
            f = cell.GetCharacters(red_from[0], len(text) - red_from[0] + 1).Font
        else:
            f = cell.Font
        if not red_from:                # the tail keeps the cell's font (Browallia), another font would push the line down
            f.Name = 'Angsana New'
        f.Size = size
        f.Color = 255                   # red
    ps = sh.d.PageSetup
    ps.LeftMargin = ps.RightMargin = 14
    ps.TopMargin = ps.BottomMargin = 14
    ps.HeaderMargin = ps.FooterMargin = 0
    ps.Orientation = 2
    ps.PaperSize = 9                    # A4
    # one system page per sheet: scale the tallest page to A4 landscape
    bounds = sh.page_starts + [sh.row]
    tallest = max(sum(sh.d.Rows(r).RowHeight for r in range(a, b)) for a, b in zip(bounds, bounds[1:]))
    width = max([sh.d.UsedRange.Width] + [s.Left + s.Width for s in sh.d.Shapes]) + 2   # lines / the gate textbox can stick out past the last column
    zoom = max(10, min(100, int(min((595 - 30) / tallest, (842 - 30) / width) * 100)))
    ps.CenterHorizontally = True
    # Excel prints columns a little wider than their nominal width (how much depends on the fonts / printer),
    # so a page can spill into a blank right-hand page: check the PDF and step the zoom down until it doesn't
    import pymupdf
    want = len(sh.page_starts)
    while True:
        ps.Zoom = zoom
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
        sh.d.ExportAsFixedFormat(0, os.path.abspath(pdf_path), IgnorePrintAreas=False)
        with pymupdf.open(pdf_path) as doc:
            got = len(doc)
        if got <= want or zoom <= 40:
            break
        zoom -= 2
    sh.wb.Close(False)


# ------------------------------------------------------------------ MF
MF_LIMIT = 605.0      # page height of the system print (header .. footer)


def split_mf(xl, path, shed, deliv, note, out_xls, out_pdf):
    xs = xlrd.open_workbook(path, logfile=open(os.devnull, 'w')).sheet_by_index(0)
    nr, nc = xs.nrows, xs.ncols
    A = lambda r: s(xs.cell_value(r, 0))
    rowtext = lambda r, skip=(): ''.join(s(xs.cell_value(r, c)) for c in range(nc) if c not in skip)

    footers = [r for r in range(nr) if A(r).startswith('PortOfDischarge')]
    headers = [r for r in range(nr) if A(r).startswith('VESSEL & VOYAGE')]
    hdr_rows = set()
    for h in headers:
        r = h
        while r < nr and not A(r).startswith('3) NOTIFY PARTY'):
            hdr_rows.add(r); r += 1
        hdr_rows.add(r)
    # one section per PORT OF LOADING, each ends with its own PORT TOTAL
    port_totals = [r for r in range(nr) if s(xs.cell_value(r, 1)).startswith('PORT TOTAL')]
    grand = next(r for r in range(nr) if s(xs.cell_value(r, 1)).startswith('GRAND TOTAL'))
    sec_of = lambda r: next(i for i, pt in enumerate(port_totals) if r < pt)
    sec_hdr = [min(h for h in headers if h > (port_totals[i - 1] if i else -1)) for i in range(len(port_totals))]

    # B/L blocks: start = col A filled and next col A starts with "S :"
    starts = [r for r in range(headers[0], port_totals[-1])
              if A(r) and r not in hdr_rows and not A(r).startswith(('S :', 'C :', 'N :', 'PortOfDischarge'))
              and r + 1 < nr and A(r + 1).startswith('S :')]
    note_re = re.compile(r'^[1-4]\)\s*(SHED NO|.*\(\w\w\)$|CARGO MOVEMENT|TAX ID)')
    blocks = []
    for i, st in enumerate(starts):
        end = min(starts[i + 1] if i + 1 < len(starts) else nr, port_totals[sec_of(st)])
        rows, shed_no = [], None
        for r in range(st, end):
            if r in hdr_rows or r in footers or A(r).startswith('PortOfDischarge'):
                continue
            p = s(xs.cell_value(r, 15))
            m = re.match(r'1\)\s*SHED NO\.?\s*(\d+)', p)
            if m:
                shed_no = m.group(1).zfill(4)
            clear_p = bool(note_re.match(p))
            if not rowtext(r, skip=(15,) if clear_p else ()):
                continue
            rows.append((r, clear_p))
        blocks.append({'bl': A(st), 'rows': rows, 'shed': shed_no, 'sec': sec_of(st)})
    keep = [b for b in blocks if b['shed'] == shed]
    if not keep:
        return None

    # totals (per PORT OF LOADING section and grand)
    def totals(bs):
        meas = gw = pk = 0.0
        for b in bs:
            r0 = b['rows'][0][0]
            gw += float(re.sub(r'[^\d.]', '', s(xs.cell_value(r0, 16)).split()[0]) or 0)
            r1 = b['rows'][1][0]
            meas += float(re.sub(r'[^\d.]', '', s(xs.cell_value(r1, 16)).split()[0] if s(xs.cell_value(r1, 16)) else '0') or 0)
            pk += float(re.sub(r'[^\d.]', '', s(xs.cell_value(r0, 10)).split()[0]) or 0)
        return '{:,.3f} MTQ'.format(meas), '{:,.3f} KGM'.format(gw), '{:,.0f} PACKAGES'.format(pk)
    t_meas, t_gw, t_pk = totals(keep)
    secs = sorted({b['sec'] for b in keep})

    _, stamp_th = now_th()
    wb = xl.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
    ws = wb.Worksheets(1)
    sep = ws.Shapes(1)
    for shp in ws.Shapes:                       # a dashed B/L separator line
        if shp.Height == 0 and shp.Line.DashStyle != 1:
            sep = shp; break
    sh = Sheet(xl, ws)
    old_footer = A(footers[0])
    A_pol = lambda h: s(xs.cell_value(h + 1, 2))
    ft_row = footers[0] + 1
    vessel_rows = []
    h_of = lambda r: ws.Rows(r + 1).RowHeight
    FOOT = ws.Rows(ft_row).RowHeight
    pages = 0

    def page_header(sec):
        nonlocal pages
        sh.new_page(); pages += 1
        h = sec_hdr[sec]                                    # 0-based VESSEL & VOYAGE row of that section
        if pages == 1:
            sh.copy_block(1, headers[0])                    # title + blank (1-based)
        else:
            sh.copy_block(h, h)                             # blank row above the header
        sh.copy_block(h + 1, h + 5)                         # VESSEL .. NOTIFY PARTY, that section's POL
        vessel_rows.append(sh.row - 5)

    def page_footer():
        while sh.page_h + 13.2 + FOOT <= MF_LIMIT:
            sh.blank()
        r = sh.copy(ft_row)
        sh.d.Cells(r, 1).Value = footer_text(old_footer, deliv, stamp_th)
        sh.d.Cells(r, 23).Value = pages

    for sec in secs:
        sk = [b for b in keep if b['sec'] == sec]
        page_header(sec)
        first_on_page = True
        for b in sk:
            hb = sum(h_of(r) for r, _ in b['rows'])
            if not first_on_page and sh.page_h + hb + FOOT > MF_LIMIT:
                page_footer(); page_header(sec); first_on_page = True
            if not first_on_page:
                sh.hline(sh.d.Rows(sh.row).Top + 1.2, sep)
            for r, clear_p in b['rows']:
                if sh.page_h + h_of(r) + FOOT > MF_LIMIT:      # block longer than a page
                    page_footer(); page_header(sec)
                dr = sh.copy(r + 1)
                if clear_p:
                    sh.d.Cells(dr, 16).Value = None
            first_on_page = False
        # PORT TOTAL of this section
        port_total = port_totals[sec]
        p_meas, p_gw, p_pk = totals(sk)
        pt_rows = [port_total - 1 + 1, port_total + 1, port_total + 2, port_total + 3]   # blank + 3 rows (1-based)
        need = sum(ws.Rows(r).RowHeight for r in pt_rows)
        if sh.page_h + need + FOOT > MF_LIMIT:
            page_footer(); page_header(sec)
        y = sh.d.Rows(sh.row).Top + 1.2
        sh.blank(ws.Rows(pt_rows[0]).RowHeight)
        sh.hline(y, sep)
        r = sh.copy(pt_rows[1]); sh.d.Cells(r, 8).Value = p_meas
        r = sh.copy(pt_rows[2]); sh.d.Cells(r, 8).Value = p_gw
        r = sh.copy(pt_rows[3]); sh.d.Cells(r, 8).Value = p_pk
        page_footer()
    # GRAND TOTAL page = the source's last page as it is
    last_start = max(f for f in footers if f < grand) + 2      # 1-based first row of that page
    last_end = max(footers) + 1
    sh.new_page(); pages += 1
    top = sh.row
    sh.copy_block(last_start, last_end)
    off = top - last_start
    vessel_rows.append(headers[-1] + 1 + off)
    sh.d.Cells(headers[-1] + 2 + off, 3).Value = A_pol(sec_hdr[secs[-1]])   # POL of the last kept section
    g = grand + 1 + off
    sh.d.Cells(g, 8).Value = t_meas
    sh.d.Cells(g + 1, 8).Value = t_gw
    sh.d.Cells(g + 2, 8).Value = t_pk
    sh.d.Cells(last_end + off, 1).Value = footer_text(old_footer, deliv, stamp_th)
    sh.d.Cells(last_end + off, 23).Value = pages
    # note on every page (black in the .xls, red in the PDF):
    # LKB beside the vessel ("LKB (ESCO GATE 2) "), BMT / SCT after the port of discharge ("LAEM CHABANG / BMT")
    pdf_notes = []
    for vr in vessel_rows:
        if note.startswith('/'):
            c = sh.d.Cells(vr + 1, 9)
            pod = str(c.Value or '').rstrip()
            c.Value = pod + ' ' + note
            pdf_notes.append((vr + 1, 9, pod + ' ' + note, 13, len(pod) + 2))
        else:
            c = sh.d.Cells(vr, 9)
            c.Value = note + ' '
            c.Font.Name = 'Angsana New'; c.Font.Size = 12
            pdf_notes.append((vr, 9, note + ' ', 16))
    wb.Close(False)
    export(sh, out_xls, out_pdf, pdf_notes)
    cn = []
    for b in keep:
        for r, _ in b['rows']:
            cn += re.findall(r'\b[A-Z]{4}\d{7}\b', s(xs.cell_value(r, 5)))
    return {'bl': [b['bl'] for b in keep], 'cntrs': cn, 'pages': pages, 'meas': t_meas, 'gw': t_gw, 'pk': t_pk}


# ------------------------------------------------------------------ CNTRS
CN_LIMIT = 700.0

WORDS = ['ZERO', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE', 'TEN',
         'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN']
TENS = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']


def words(n):
    if n < 20:
        return WORDS[n]
    if n < 100:
        return TENS[n // 10] + ('' if n % 10 == 0 else ' ' + WORDS[n % 10])
    return words(n // 100) + ' HUNDRED' + ('' if n % 100 == 0 else ' ' + words(n % 100))


def split_cntrs(xl, path, shed, deliv, note, out_xls, out_pdf, remarks=None):
    xs = xlrd.open_workbook(path, logfile=open(os.devnull, 'w')).sheet_by_index(0)
    nr, nc = xs.nrows, xs.ncols
    v = lambda r, c: s(xs.cell_value(r, c)) if c < nc else ''
    A = lambda r: v(r, 0)
    titles = [r for r in range(nr) if v(r, 14).startswith('HEUNG A LINE') and v(r, 27) == 'Page']
    footers = [r for r in range(nr) if v(r, 29).startswith('PortOfDischarge')]
    skip = set(footers)
    for t in titles:
        r = t
        while r < nr and v(r, 1) != 'CONTAINER NO.':
            skip.add(r); r += 1
        skip.add(r)
    hdr_len = (min(r for r in range(titles[0], nr) if v(r, 1) == 'CONTAINER NO.') - titles[0]) + 1

    def shed_of(r):
        x = xs.cell_value(r, 2)
        return str(int(x)).zfill(4) if isinstance(x, float) else s(x).zfill(4)

    sheds = [r for r in range(nr) if A(r) == 'SHED NUMBER:']
    srow = next((r for r in sheds if shed_of(r) == shed), None)
    if srow is None:
        return None
    sub = next(r for r in range(srow, nr) if v(r, 3).startswith("Total Container 20'"))
    # containers with their continuation rows
    cntrs = []
    for r in range(srow + 1, sub):
        if r in skip:
            continue
        if CNTR_RE.match(A(r)):
            cntrs.append([r])
        elif cntrs and any(v(r, c) for c in range(nc)):
            cntrs[-1].append(r)
    summ = next(r for r in range(nr) if v(r, 1) == 'Total Summary')
    agents = next(r for r in range(summ, nr) if v(r, 22) == 'As Agents')

    # counts for the summary
    n20 = n40 = noth = ts20 = ts40 = tr20 = tr40 = 0
    for c in cntrs:
        size = v(c[0], 7)
        rem = ' '.join(v(r, 22) for r in c).upper()
        k = '20' if "(20')" in size else '40' if "(40')" in size or "(45')" in size else 'o'
        if k == '20': n20 += 1
        elif k == '40': n40 += 1
        else: noth += 1
        if 'TRANSHIP' in rem:
            if k == '20': ts20 += 1
            elif k == '40': ts40 += 1
        elif 'TRANSIT' in rem:
            if k == '20': tr20 += 1
            elif k == '40': tr40 += 1

    _, stamp_th = now_th()
    wb = xl.Workbooks.Open(os.path.abspath(path), ReadOnly=True)
    ws = wb.Worksheets(1)
    sh = Sheet(xl, ws)
    old_footer = v(footers[0], 29)
    FOOT = ws.Rows(footers[0] + 1).RowHeight
    h_of = lambda r: ws.Rows(r + 1).RowHeight
    title_rows = []

    def page_header():
        sh.new_page()
        title_rows.append(sh.row)
        sh.copy_block(titles[0] + 1, titles[0] + hdr_len)
        sh.d.Cells(sh.row - hdr_len + 3, 29).Value = deliv       # Port Of Delivery

    def page_footer():
        while sh.page_h + 13.2 + FOOT <= CN_LIMIT - 60:
            sh.blank()
        r = sh.copy(footers[0] + 1)
        sh.d.Cells(r, 30).Value = footer_text(old_footer, deliv, stamp_th)

    page_header()
    sh.copy(srow + 1)
    for i, c in enumerate(cntrs, 1):
        hc = sum(h_of(r) for r in c)
        if sh.page_h + hc + FOOT > CN_LIMIT:
            page_footer(); page_header()
        for r in c:
            dr = sh.copy(r + 1)
            if r == c[0]:
                sh.d.Cells(dr, 3).Value = i
                rem = (remarks or {}).get(A(r))
                old = v(r, 22)
                if rem and not old.upper().endswith(rem.upper()):   # REMARK = CNTRS text + CLIS remark
                    base = re.sub(r'\s*BY (TRAIN|TRUCK|BARGE)\s*$', '', old)
                    sh.d.Cells(dr, 23).Value = (base + ' ' + rem).strip()
    # shed sub-total (blank + 3 rows) then Total Summary .. As Agents
    tail = list(range(sub - 1, sub + 3)) + list(range(summ - 1, agents + 1))
    if sh.page_h + sum(h_of(r) for r in tail) + FOOT > CN_LIMIT:
        page_footer(); page_header()
    sh.copy_block(sub - 1 + 1, sub + 3)
    top = sh.row
    sh.copy_block(summ - 1 + 1, agents + 1)
    srow1 = top + 1                      # 1-based row of "Total Summary" in the output
    sub1 = top - 3                       # 1-based row of the shed's "Total Container 20'"
    for k, (n, ts, tr) in enumerate([(n20, ts20, tr20), (n40, ts40, tr40), (noth, None, None)]):
        r = srow1 + 1 + k
        for c in range(1, 32):           # copy the count / words cells of the shed sub-total
            if c in (21, 27):
                continue
            val = sh.d.Cells(sub1 + k, c).Value
            if c > 4 and c < 19:
                sh.d.Cells(r, c).Value = val
        if ts is not None:
            for c, x in ((21, ts), (27, tr)):
                sh.d.Cells(r, c).Value = x
                sh.d.Cells(r, c).NumberFormat = '0'
    for k, (n, ts, tr) in enumerate([(n20, ts20, tr20), (n40, ts40, tr40)]):
        sh.d.Cells(sub1 + k, 21).Value = ts or '-'
        sh.d.Cells(sub1 + k, 27).Value = tr or '-'
    page_footer()
    total = len(sh.page_starts)
    for p, t in enumerate(title_rows, 1):
        sh.d.Cells(t, 29).Value = p
        sh.d.Cells(t, 31).Value = total
    wb.Close(False)
    # red note under the Port Of Delivery (LKR only): (ESCO GATE 2) / (TIFFA GATE 8)
    def gate_note(sh):
        """PDF only: THLKR, then the red gate on a 2nd line, then the header line (row made 16 pt taller)"""
        for t in title_rows:
            r = t + 3                                      # CONTAINER LIST FOR FEEDER ... Port Of Delivery row
            top0, h0 = sh.d.Rows(r).Top, sh.d.Rows(r).RowHeight
            lines = [x for x in sh.d.Shapes if x.Height == 0 and top0 <= x.Top <= top0 + h0]
            offs = [(x, x.Top - top0) for x in lines]
            sh.d.Rows(r).RowHeight = h0 + 16
            for x, o in offs:
                x.Top = top0 + o + 16
            c = sh.d.Cells(r, 29)                          # THLKR stays in the cell, the gate in a red borderless textbox below it
            tb = sh.d.Shapes.AddTextbox(1, c.Left + 1.5, top0 + 13, 62, 16)
            tb.Line.Visible = False; tb.Fill.Visible = False
            tf = tb.TextFrame
            tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
            tf.Characters().Text = note
            f = tf.Characters().Font
            f.Name = 'Angsana New'; f.Size = 13; f.Color = 255

    export(sh, out_xls, out_pdf, [], gate_note if note else None)
    return {'cntrs': [A(c[0]) for c in cntrs],
            'gw': {A(c[0]): xs.cell_value(c[0], 15) for c in cntrs},
            'remark': {A(c[0]): ((remarks or {}).get(A(c[0])) and
                                 (re.sub(r'\s*BY (TRAIN|TRUCK|BARGE)\s*$', '', v(c[0], 22)) + ' ' + remarks[A(c[0])]).strip())
                                or v(c[0], 22) for c in cntrs},
            'n20': n20, 'n40': n40, 'noth': noth,
            'transit': tr20 + tr40, 'tranship': ts20 + ts40, 'pages': total}


# ------------------------------------------------------------------ main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('job')
    ap.add_argument('--shed', default='0332')
    ap.add_argument('--gate', default='2', choices=['2', '8'])
    ap.add_argument('--out')
    ap.add_argument('--fill-remark', action='store_true',
                    help='empty REMARK -> BY TRAIN / BY TRUCK / BY BARGE by the rule')
    ap.add_argument('--remark', action='append', default=[], metavar='CNTR=TEXT',
                    help='set the REMARK of one container, e.g. --remark SKRU9100935="BY TRUCK"')
    a = ap.parse_args()
    shed = a.shed.zfill(4)
    if shed not in SHEDS:
        sys.exit('SHED %s not set up (known: %s)' % (shed, ', '.join(SHEDS)))
    code, deliv, note = SHEDS[shed]
    cn_note = GATES[a.gate] if shed == '0332' else ''
    note = note or 'LKB ' + GATES[a.gate]
    job = os.path.abspath(a.job)
    folder, f = find_inputs(job)
    out = os.path.abspath(a.out or os.path.join(job, 'output'))
    os.makedirs(out, exist_ok=True)
    n, _ = now_th()
    stamp = n.strftime('%Y%m%d%H%M%S')
    print('SHED %s -> %s (%s)  input: %s' % (shed, deliv, code.upper(), folder))

    # REMARK: must not be empty; fill by the rule (--fill-remark) or one by one (--remark)
    clis = read_clis(f, shed)
    remarks = {}
    for no, d in clis.items():
        if not d['remark'] and a.fill_remark:
            remarks[no] = remark_rule(deliv, d['dg'], d['reefer'])
    for kv in a.remark:
        no, _, text = kv.partition('=')
        remarks[no.strip().upper()] = text.strip().upper()
    empty = [no for no, d in clis.items() if not (remarks.get(no) or d['remark'])]
    for no, text in remarks.items():
        print('  REMARK %s -> %s' % (no, text))
    if empty:
        print('  !! REMARK empty (%d): %s' % (len(empty), ', '.join(
            '%s [%s]' % (no, remark_rule(deliv, clis[no]['dg'], clis[no]['reefer'])) for no in empty)))
        print('     run again with --fill-remark (rule in [ ]) or --remark CNTR="BY ..."')
    final_rem = {no: remarks.get(no) or d['remark'] for no, d in clis.items()}

    for p in f['txt325']:
        dst = os.path.join(out, '%s_%s (1).txt' % (clis_prefix(p), code))
        print('  %-28s %3d containers  <- %s' % (os.path.basename(dst), split_txt(p, shed, 298, False, stamp, dst, remarks), os.path.basename(p)))
    for p in f['txt775']:
        dst = os.path.join(out, '%s_%s (2).txt' % (clis_prefix(p), code))
        print('  %-28s %3d containers  <- %s' % (os.path.basename(dst), split_txt(p, shed, 60, True, stamp, dst, remarks), os.path.basename(p)))
    for p in f['xml']:
        dst = os.path.join(out, '%s_%s (1).xml' % (clis_prefix(p), code))
        print('  %-28s %3d containers  <- %s' % (os.path.basename(dst), split_xml(p, shed, dst, remarks), os.path.basename(p)))

    recv = clis_recv_no(f)
    if (f['mman_txt'] or f['mman_xml']) and not recv:
        print('  !! no CLIS ReceivedControlNumber found - MMAN header left as it is')
    for p in f['mman_txt']:
        dst = os.path.join(out, 'mman-%s.txt' % code)
        nb, nc = split_mman_txt(p, shed, dst, recv)
        print('  %-28s %3d B/L %3d containers  <- %s' % (os.path.basename(dst), nb, nc, os.path.basename(p)))
    for p in f['mman_xml']:
        dst = os.path.join(out, 'mman-%s.xml' % code)
        nb, nc = split_mman_xml(p, shed, dst, recv)
        print('  %-28s %3d B/L %3d containers  <- %s' % (os.path.basename(dst), nb, nc, os.path.basename(p)))

    mf_r = cn_r = None
    if f['mf'] or f['cntrs']:
        import pythoncom, win32com.client
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx('Excel.Application')
        xl.Visible = False; xl.DisplayAlerts = False; xl.ScreenUpdating = False
        try:
            if f['mf']:
                r = mf_r = split_mf(xl, f['mf'], shed, deliv, note,
                             os.path.join(out, 'mf-%s.xls' % code), os.path.join(out, 'mf-%s.pdf' % code))
                if r:
                    print('  mf-%s.xls/.pdf  %d B/L, %d pages: %s | %s | %s' % (code, len(r['bl']), r['pages'], r['meas'], r['gw'], r['pk']))
                    print('    B/L: ' + ', '.join(r['bl']))
                else:
                    print('  MF: no B/L with SHED NO. %s' % shed)
            if f['cntrs']:
                r = cn_r = split_cntrs(xl, f['cntrs'], shed, deliv, cn_note,
                                       os.path.join(out, 'cntrs-%s.xls' % code), os.path.join(out, 'cntrs-%s.pdf' % code),
                                       remarks)
                if r:
                    print("  cntrs-%s.xls/.pdf  20'x%d 40'x%d other %d transit %d tranship %d, %d pages"
                          % (code, r['n20'], r['n40'], r['noth'], r['transit'], r['tranship'], r['pages']))
                else:
                    print('  CNTRS: no SHED NUMBER %s' % shed)
        finally:
            xl.Quit()
    check(f, shed, clis, final_rem, mf_r, cn_r)


def check(f, shed, clis, rem, mf_r, cn_r):
    """every file must tell the same story: same containers, B/L, weights, REMARK"""
    sets = {'CLIS': set(clis)}
    mman_bl = set()
    for p in f['mman_txt']:
        blocks, cur = [], None
        for l in open(p, encoding='latin-1').read().splitlines()[1:]:
            if len(l) > 100:
                cur = l[50:54] == shed
                if cur:
                    mman_bl.add(l[:20].strip())
            elif cur:
                sets.setdefault('MMAN', set()).add(l[:11])
    if mf_r:
        sets['MF'] = set(mf_r['cntrs'])
    if cn_r:
        sets['CNTRS'] = set(cn_r['cntrs'])
    alls = set().union(*sets.values())
    bad = []
    for name, sset in sets.items():
        miss = sorted(alls - sset)
        if miss:
            bad.append('%s ไม่มีตู้ %s' % (name, ', '.join(miss)))
    if mf_r and mman_bl and set(mf_r['bl']) != mman_bl:
        bad.append('B/L MF กับ MMAN ไม่ตรง: MF เกิน %s / MMAN เกิน %s' % (
            sorted(set(mf_r['bl']) - mman_bl), sorted(mman_bl - set(mf_r['bl']))))
    if cn_r:
        for no, d in clis.items():
            g = cn_r['gw'].get(no)
            if d['gw'] is not None and g not in (None, '') and abs(float(g) - d['gw']) > 0.5:
                bad.append('%s น้ำหนัก CLIS %s ≠ CNTRS %s' % (no, d['gw'], g))
            if rem.get(no) and no in cn_r['remark'] and not cn_r['remark'][no].upper().endswith(rem[no].upper()):
                bad.append('%s REMARK CLIS "%s" ≠ CNTRS "%s"' % (no, rem[no], cn_r['remark'][no]))
    print('  CHECK: ' + ('ทุกไฟล์ตรงกัน (%d ตู้)' % len(alls) if not bad else ''))
    for b in bad:
        print('    !! ' + b)


if __name__ == '__main__':
    main()
