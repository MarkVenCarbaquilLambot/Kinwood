import csv
import io
import json
import os
import re
import secrets
import sys
import webbrowser
import zipfile
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

os.chdir(Path(__file__).resolve().parent)
file = Path('data/family.json')
token = secrets.token_urlsafe(32)
host = '127.0.0.1:8765'
url = 'http://' + host

EXCEL_HEADERS = [
    'First Name',
    'Middle Name',
    'Last Name',
    'Nickname',
    'Facebook link',
    'Birth Gender',
    'Birth date',
    'Birth Order',
    'Place Of Birth',
    'Deceased (yes/no)',
    'Death date (if yes)',
    'Partner',
    'Father',
    'Mother',
    'Location',
    'Phone',
    'Email',
    'Notes',
]

COL_WIDTHS = [16, 16, 16, 14, 28, 14, 13, 13, 22, 18, 18, 22, 22, 22, 24, 16, 24, 30]


def col_letter(idx):
    s = ''
    n = idx + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(ref):
    letters = ''.join(ch for ch in ref if ch.isalpha()).upper()
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return max(0, n - 1)


def sanitize_xml(val):
    if val is None:
        return ''
    s = str(val)
    # Strip invalid XML 1.0 control characters
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s)
    return xml_escape(s)


def build_xlsx(headers, rows):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            '[Content_Types].xml',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '</Types>',
        )
        zf.writestr(
            '_rels/.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            'xl/workbook.xml',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Family Members" sheetId="1" r:id="rId1"/></sheets>'
            '</workbook>',
        )
        zf.writestr(
            'xl/_rels/workbook.xml.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            'xl/styles.xml',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2">'
            '<font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            '</fonts>'
            '<fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF216449"/><bgColor indexed="64"/></patternFill></fill>'
            '</fills>'
            '<borders count="2">'
            '<border><left/><right/><top/><bottom/><diagonal/></border>'
            '<border><left style="thin"><color rgb="FFD5E0DA"/></left><right style="thin"><color rgb="FFD5E0DA"/></right><top style="thin"><color rgb="FFD5E0DA"/></top><bottom style="thin"><color rgb="FFD5E0DA"/></bottom><diagonal/></border>'
            '</borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
            '</cellXfs>'
            '</styleSheet>',
        )

        cols_xml = '<cols>' + ''.join(
            f'<col min="{i+1}" max="{i+1}" width="{COL_WIDTHS[i] if i < len(COL_WIDTHS) else 18}" customWidth="1"/>'
            for i in range(len(headers))
        ) + '</cols>'

        sheet_rows = []
        # Header row
        hcells = ''.join(
            f'<c r="{col_letter(ci)}1" t="inlineStr" s="1"><is><t xml:space="preserve">{sanitize_xml(h)}</t></is></c>'
            for ci, h in enumerate(headers)
        )
        sheet_rows.append(f'<row r="1" ht="24" customHeight="1">{hcells}</row>')

        # Data rows
        for ri, row in enumerate(rows, start=2):
            cells = ''.join(
                f'<c r="{col_letter(ci)}{ri}" t="inlineStr" s="0"><is><t xml:space="preserve">{sanitize_xml(val)}</t></is></c>'
                for ci, val in enumerate(row)
            )
            sheet_rows.append(f'<row r="{ri}">{cells}</row>')

        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews>'
            + cols_xml
            + '<sheetData>'
            + ''.join(sheet_rows)
            + '</sheetData>'
            '</worksheet>'
        )
        zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return buf.getvalue()


def excel_serial_to_iso(val):
    try:
        num = float(val)
        if 1 <= num <= 110000:
            base = datetime(1899, 12, 30)
            return (base + timedelta(days=int(num))).strftime('%Y-%m-%d')
    except Exception:
        pass
    return str(val)


def normalize_cell_str(raw, is_date_col=False):
    if raw is None:
        return ''
    s = str(raw).strip()
    if not s:
        return ''
    if is_date_col:
        if re.match(r'^\d{4}-\d{1,2}-\d{1,2}$', s):
            parts = s.split('-')
            return f'{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}'
        if re.match(r'^\d+(\.\d+)?$', s):
            return excel_serial_to_iso(s)
        for fmt in ('%m/%d/%Y', '%Y/%m/%d', '%d/%m/%Y', '%m-%d-%Y', '%d-%m-%Y', '%b %d, %Y', '%B %d, %Y', '%d %b %Y', '%d %B %Y'):
            try:
                return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
            except ValueError:
                pass
    return s


def read_shared_strings(zf):
    strings = []
    if 'xl/sharedStrings.xml' not in zf.namelist():
        return strings
    root = ET.fromstring(zf.read('xl/sharedStrings.xml'))
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    for si in root.findall('m:si', ns):
        parts = []
        for t in si.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t'):
            if t.text:
                parts.append(t.text)
        strings.append(''.join(parts))
    return strings


def first_sheet_path(zf):
    names = set(zf.namelist())
    if 'xl/workbook.xml' in names and 'xl/_rels/workbook.xml.rels' in names:
        try:
            rels_root = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
            rels = {}
            for rel in rels_root:
                rid = rel.attrib.get('Id')
                target = rel.attrib.get('Target', '').lstrip('/')
                if rid and target:
                    if not target.startswith('xl/'):
                        target = 'xl/' + target
                    rels[rid] = target
            wb_root = ET.fromstring(zf.read('xl/workbook.xml'))
            ns = {
                'm': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
                'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            }
            sheet = wb_root.find('.//m:sheet', ns)
            if sheet is not None:
                rid = sheet.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                if rid in rels and rels[rid] in names:
                    return rels[rid]
        except Exception:
            pass
    for candidate in sorted(names):
        if candidate.startswith('xl/worksheets/sheet') and candidate.endswith('.xml'):
            return candidate
    raise ValueError('No worksheet found in Excel file.')


def parse_xlsx(raw_bytes):
    with zipfile.ZipFile(io.BytesIO(raw_bytes), 'r') as zf:
        shared = read_shared_strings(zf)
        sheet_path = first_sheet_path(zf)
        root = ET.fromstring(zf.read(sheet_path))
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

        grid = []
        for row in root.findall('.//m:sheetData/m:row', ns):
            row_vals = {}
            max_col = -1
            for c in row.findall('m:c', ns):
                ref = c.attrib.get('r', '')
                ci = col_index(ref) if ref else (max_col + 1)
                if ci > max_col:
                    max_col = ci
                ctype = c.attrib.get('t', '')
                val = ''
                if ctype == 's':
                    v = c.find('m:v', ns)
                    if v is not None and v.text is not None:
                        idx = int(v.text)
                        val = shared[idx] if 0 <= idx < len(shared) else ''
                elif ctype == 'inlineStr':
                    parts = [t.text or '' for t in c.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t')]
                    val = ''.join(parts)
                elif ctype == 'b':
                    v = c.find('m:v', ns)
                    val = 'yes' if (v is not None and v.text == '1') else 'no'
                elif ctype == 'str':
                    v = c.find('m:v', ns)
                    val = v.text if (v is not None and v.text is not None) else ''
                else:
                    v = c.find('m:v', ns)
                    val = v.text if (v is not None and v.text is not None) else ''
                    if re.match(r'^-?\d+\.0$', val):
                        val = val[:-2]
                row_vals[ci] = val
            if max_col >= 0:
                grid.append([row_vals.get(i, '') for i in range(max_col + 1)])
        return rows_to_records(grid)


def parse_csv(raw_bytes):
    # If an .xlsx ZIP file was renamed to .csv, parse it as Excel automatically
    if raw_bytes.startswith((b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08')):
        return parse_xlsx(raw_bytes)
    text = raw_bytes.decode('utf-8-sig', errors='replace')
    reader = csv.reader(io.StringIO(text, newline=''))
    grid = [row for row in reader]
    return rows_to_records(grid)


def canonical_header(h):
    s = re.sub(r'[^a-z0-9]+', ' ', str(h or '').lower()).strip()
    if s in ('first name', 'first', 'fname', 'given name'):
        return 'first'
    if s in ('middle name', 'middle', 'mname'):
        return 'middle'
    if s in ('last name', 'last', 'lname', 'surname', 'family name'):
        return 'last'
    if s in ('nickname', 'nick', 'nick name', 'alias'):
        return 'nick'
    if s in ('facebook link', 'facebook', 'facebook url', 'fb link', 'fb', 'fb url'):
        return 'facebook'
    if s in ('birth gender', 'gender', 'sex', 'assigned gender', 'gender at birth'):
        return 'gender'
    if s in ('birth date', 'birthdate', 'birthday', 'dob', 'date of birth'):
        return 'birth'
    if s in ('birth order', 'order of birth', 'child order'):
        return 'birthOrder'
    if s in ('partner order', 'spouse order'):
        return 'partnerOrder'
    if s in ('place of birth', 'birthplace', 'birth place', 'pob', 'place born', 'born in'):
        return 'pob'
    if s.startswith('deceased') or s in ('dead', 'is deceased'):
        return 'dead'
    if s.startswith('death date') or s in ('date of death', 'deathdate', 'death', 'died'):
        return 'death'
    if s in ('partner', 'spouse', 'husband', 'wife'):
        return 'partner'
    if s in ('father', 'dad', 'father name'):
        return 'father'
    if s in ('mother', 'mom', 'mother name'):
        return 'mother'
    if s in ('location', 'place', 'address', 'city', 'coordinates', 'current location'):
        return 'place'
    if s in ('phone', 'phone number', 'mobile', 'tel', 'contact number', 'contact'):
        return 'phone'
    if s in ('email', 'email address', 'e mail'):
        return 'email'
    if s in ('notes', 'note', 'remarks', 'bio', 'about'):
        return 'notes'
    return ''


def rows_to_records(grid):
    while grid and not any(str(c).strip() for c in grid[0]):
        grid.pop(0)
    if not grid:
        return {'headers': [], 'rows': []}
    headers = [str(h).strip() for h in grid[0]]
    col_map = [canonical_header(h) for h in headers]
    if not any(col_map):
        raise ValueError('No recognized Kinwood columns found in the first row.')
    records = []
    for raw_row in grid[1:]:
        if not any(str(c).strip() for c in raw_row):
            continue
        rec = {
            'first': '',
            'middle': '',
            'last': '',
            'nick': '',
            'facebook': '',
            'gender': '',
            'birth': '',
            'birthOrder': '',
            'partnerOrder': '',
            'pob': '',
            'dead': False,
            'death': '',
            'partner': '',
            'father': '',
            'mother': '',
            'place': '',
            'phone': '',
            'email': '',
            'notes': '',
        }
        for i, key in enumerate(col_map):
            if not key or i >= len(raw_row):
                continue
            raw_val = raw_row[i]
            if key == 'dead':
                s = str(raw_val).strip().lower()
                rec['dead'] = s in ('yes', 'y', 'true', '1', 'deceased')
            elif key in ('birth', 'death'):
                rec[key] = normalize_cell_str(raw_val, is_date_col=True)
            else:
                rec[key] = normalize_cell_str(raw_val, is_date_col=False)
        if not rec['dead']:
            rec['death'] = ''
        records.append(rec)
    return {'headers': headers, 'rows': records}


def family_to_xlsx_bytes(data):
    people = data.get('people', [])
    by_id = {p.get('id'): p.get('name', '') for p in people}
    rows = []
    for p in people:
        first = p.get('first', '')
        middle = p.get('middle', '')
        last = p.get('last', '')
        if not first and p.get('name'):
            parts = p['name'].strip().split()
            last = parts.pop() if len(parts) > 1 else ''
            first = ' '.join(parts)
        parents = p.get('parents') or []
        father_id = p.get('father') if 'father' in p else (parents[0] if len(parents) > 0 else '')
        mother_id = p.get('mother') if 'mother' in p else (parents[1] if len(parents) > 1 else '')
        is_dead = bool(p.get('dead'))
        rows.append([
            first,
            middle,
            last,
            p.get('nick', ''),
            p.get('facebook', ''),
            p.get('gender', ''),
            p.get('birth', ''),
            p.get('birthOrder', ''),
            p.get('pob', ''),
            'yes' if is_dead else 'no',
            p.get('death', '') if is_dead else '',
            by_id.get(p.get('partner', ''), ''),
            by_id.get(father_id, ''),
            by_id.get(mother_id, ''),
            p.get('place', ''),
            p.get('phone', ''),
            p.get('email', ''),
            p.get('notes', ''),
        ])
    return build_xlsx(EXCEL_HEADERS, rows)


class App(BaseHTTPRequestHandler):
    def reply(self, b, t, extra_headers=None):
        self.send_response(200)
        self.send_header('Content-Type', t + ('; charset=utf-8' if t.startswith('text/') or t == 'application/json' else ''))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('Content-Length', str(len(b)))
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(b)

    def do_GET(self):
        if self.headers.get('Host') != host:
            return self.send_error(403)
        if self.path in ['/', '/editor']:
            return self.reply(Path('Viewer.html' if self.path == '/' else 'Developer.html').read_bytes(), 'text/html')
        if self.path == '/version':
            return self.reply(str(file.stat().st_mtime_ns).encode(), 'text/plain')
        if self.path == '/family.json':
            return self.reply(file.read_bytes(), 'application/json')
        if self.path == '/export.xlsx':
            data = json.loads(file.read_bytes())
            xlsx = family_to_xlsx_bytes(data)
            fname = f'Kinwood-{date.today().isoformat()}.xlsx'
            return self.reply(
                xlsx,
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                {'Content-Disposition': f'attachment; filename="{fname}"'},
            )
        if self.path == '/template.xlsx':
            xlsx = build_xlsx(EXCEL_HEADERS, [])
            return self.reply(
                xlsx,
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                {'Content-Disposition': 'attachment; filename="Kinwood-Members-Template.xlsx"'},
            )
        self.send_error(404)

    def do_POST(self):
        if self.headers.get('Host') != host or self.headers.get('Origin') != url or self.headers.get('Authorization') != 'Bearer ' + token:
            return self.send_error(403)
        if self.path == '/parse-excel':
            try:
                raw = self.rfile.read(int(self.headers['Content-Length']))
                fname = (self.headers.get('X-Filename') or '').lower()
                if raw.startswith((b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08')):
                    parsed = parse_xlsx(raw)
                elif fname.endswith('.csv'):
                    parsed = parse_csv(raw)
                else:
                    parsed = parse_xlsx(raw)
                return self.reply(json.dumps(parsed).encode('utf-8'), 'application/json')
            except Exception as e:
                err = json.dumps({'error': str(e)}).encode('utf-8')
                self.send_response(400)
                self.send_header('Content-Type', 'application/json; charset=utf-8')
                self.send_header('Content-Length', str(len(err)))
                self.end_headers()
                self.wfile.write(err)
                return
        if self.path != '/family.json':
            return self.send_error(404)
        if self.headers.get('Revision') != str(file.stat().st_mtime_ns):
            return self.send_error(409)
        try:
            raw = self.rfile.read(int(self.headers['Content-Length']))
            assert isinstance(json.loads(raw)['people'], list)
            temp = file.with_suffix('.tmp')
            temp.write_bytes(raw)
            temp.replace(file)
        except Exception:
            return self.send_error(400)
        self.reply(str(file.stat().st_mtime_ns).encode(), 'text/plain')



import uuid

DEFAULT_EXCEL_DIR = Path('data/default_excel')
DEFAULT_STATE_FILE = Path('data/.default_excel_state.json')


def norm_key(s):
    return re.sub(r'\s+', ' ', str(s or '').strip()).lower()


def records_to_family_data(records, title='Family Tree'):
    people = []
    by_key = {}
    pending = []
    for r in records:
        first = str(r.get('first', '')).strip()
        middle = str(r.get('middle', '')).strip()
        last = str(r.get('last', '')).strip()
        nick = str(r.get('nick', '')).strip()
        email = str(r.get('email', '')).strip()
        name = ' '.join(x for x in (first, middle, last) if x) or nick or email or 'Unnamed member'
        is_dead = bool(r.get('dead'))
        p = {
            'id': str(uuid.uuid4()),
            'first': first,
            'middle': middle,
            'last': last,
            'nick': nick,
            'name': name,
            'facebook': str(r.get('facebook', '')).strip(),
            'gender': str(r.get('gender', '')).strip(),
            'birth': str(r.get('birth', '')).strip(),
            'birthOrder': str(r.get('birthOrder', '')).strip(),
            'pob': str(r.get('pob', '')).strip(),
            'dead': is_dead,
            'death': str(r.get('death', '')).strip() if is_dead else '',
            'partner': '',
            'partnerOrder': str(r.get('partnerOrder', '')).strip(),
            'partners': [],
            'father': '',
            'mother': '',
            'parents': [],
            'place': str(r.get('place', '')).strip(),
            'phone': str(r.get('phone', '')).strip(),
            'email': email,
            'notes': str(r.get('notes', '')).strip(),
        }
        people.append(p)
        k = norm_key(name)
        if k:
            by_key[k] = p
        pending.append((p, r.get('partner', ''), r.get('father', ''), r.get('mother', '')))

    # Two-pass relationship linking
    for p, partner_name, father_name, mother_name in pending:
        pn = norm_key(partner_name)
        if pn and pn in by_key and by_key[pn]['id'] != p['id']:
            t = by_key[pn]
            p_ord = p.get('partnerOrder', '') or '1'
            if not any(x['id'] == t['id'] for x in p['partners']):
                p['partners'].append({'id': t['id'], 'order': p_ord})
            if not any(x['id'] == p['id'] for x in t['partners']):
                t['partners'].append({'id': p['id'], 'order': p_ord})
        fn = norm_key(father_name)
        if fn and fn in by_key and by_key[fn]['id'] != p['id']:
            p['father'] = by_key[fn]['id']
        mn = norm_key(mother_name)
        if mn and mn in by_key and by_key[mn]['id'] != p['id'] and by_key[mn]['id'] != p['father']:
            p['mother'] = by_key[mn]['id']
        p['parents'] = [x for x in (p['father'], p['mother']) if x]

    for p in people:
        p['partners'].sort(key=lambda x: int(x['order']) if str(x.get('order', '')).isdigit() else 9999)
        p['partner'] = p['partners'][0]['id'] if p['partners'] else ''
        p['partnerOrder'] = p['partners'][0]['order'] if p['partners'] else ''

    return {'title': title, 'people': people}


def maybe_load_default_excel():
    DEFAULT_EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    candidates = [
        p for p in DEFAULT_EXCEL_DIR.iterdir()
        if p.is_file()
        and not p.name.startswith('~$')
        and p.suffix.lower() in ('.xlsx', '.csv')
    ]
    if not candidates:
        return
    latest = max(candidates, key=lambda p: p.stat().st_mtime_ns)
    sig = {'name': latest.name, 'mtime_ns': latest.stat().st_mtime_ns, 'size': latest.stat().st_size}
    prev = None
    if DEFAULT_STATE_FILE.exists():
        try:
            prev = json.loads(DEFAULT_STATE_FILE.read_text(encoding='utf-8'))
        except Exception:
            prev = None
    # Auto-load if family.json missing/empty or a newer file was placed in data/default_excel/
    need_load = (not file.exists()) or (prev != sig)
    if not need_load:
        return
    try:
        raw = latest.read_bytes()
        if raw.startswith((b'PK\x03\x04', b'PK\x05\x06', b'PK\x07\x08')) or latest.suffix.lower() == '.xlsx':
            parsed = parse_xlsx(raw)
        else:
            parsed = parse_csv(raw)
        rows = parsed.get('rows', [])
        if not rows:
            return
        title = 'Family Tree'
        if file.exists():
            try:
                title = json.loads(file.read_text(encoding='utf-8')).get('title') or title
            except Exception:
                pass
        fam = records_to_family_data(rows, title=title)
        file.parent.mkdir(parents=True, exist_ok=True)
        file.write_text(json.dumps(fam, ensure_ascii=False), encoding='utf-8')
        DEFAULT_STATE_FILE.write_text(json.dumps(sig), encoding='utf-8')
        print(f'Loaded {len(rows)} members from default Excel: {latest.name}')
    except Exception as e:
        print(f'Warning: Could not auto-load {latest.name}: {e}')


if __name__ == '__main__':
    maybe_load_default_excel()
    server = HTTPServer(('127.0.0.1', 8765), App)
    print('Viewer', url, ' Keep this window open. Ctrl+C stops both apps.')
    webbrowser.open(url)
    if 'viewer' not in sys.argv:
        webbrowser.open_new_tab(url + '/editor#' + token)
    server.serve_forever()
