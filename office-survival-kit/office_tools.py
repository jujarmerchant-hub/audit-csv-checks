"""Local office utilities. See README for limitations."""
import argparse
import csv
import hashlib
import io
import json
import random
import re
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter


def excelorcist(path):
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        findings = []
        for sheet in book.worksheets:
            if sheet.sheet_state != 'visible':
                findings.append([sheet.title, '', 'hidden_sheet'])
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == 'e':
                        findings.append([sheet.title, cell.coordinate, 'error_cell'])
                    elif cell.data_type == 'f':
                        if '#REF!' in str(cell.value).upper():
                            findings.append([sheet.title, cell.coordinate, 'broken_reference'])
                        if re.search(r'\[[^\]]+\.(xlsx?|xlsm|xlsb)\]', str(cell.value), re.I):
                            findings.append([sheet.title, cell.coordinate, 'possible_external_link'])
                    elif cell.data_type == 'n' and cell.value is not None:
                        findings.append([sheet.title, cell.coordinate, 'numeric_constant'])
        return findings
    finally:
        book.close()


def final_final(folder):
    root = Path(folder)
    if not root.is_dir():
        raise ValueError('Choose a directory')
    hashes, versions = defaultdict(list), []
    for p in sorted(root.rglob('*')):
        if p.is_symlink() or not p.is_file():
            continue
        h = hashlib.sha256()
        with p.open('rb') as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b''):
                h.update(chunk)
        name = str(p.relative_to(root))
        hashes[h.hexdigest()].append(name)
        if re.search(r'\b(final|copy|revised|v\d+)\b', re.sub(r'[_-]', ' ', p.stem), re.I):
            versions.append(name)
    return {'duplicates': [v for v in hashes.values() if len(v) > 1], 'version_names': versions}


def _money(value):
    n = Decimal(str(value))
    if not n.is_finite() or abs(n) > Decimal('1e15') or n.as_tuple().exponent < -4:
        raise ValueError('Expected finite amount, max 10^15, up to four decimals')
    return n


def _csv(path, required):
    with open(path, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f, strict=True)
        headers = reader.fieldnames or []
        if len(set(headers)) != len(headers) or not set(required) <= set(headers):
            raise ValueError('Missing or duplicate headers')
        rows = list(reader)
        if any(None in r or None in r.values() for r in rows):
            raise ValueError('Incorrect row width')
        return rows


def trust_me(left, right, tolerance='0.01'):
    tol = _money(tolerance)
    if tol < 0:
        raise ValueError('Negative tolerance')
    def read(path):
        result = {}
        for r in _csv(path, ['id', 'amount']):
            key = r['id'].strip()
            if not key or key in result:
                raise ValueError('Missing or duplicate ID')
            result[key] = _money(r['amount'])
        return result
    a, b = read(left), read(right)
    differences = []
    for key in sorted(a.keys() | b.keys()):
        if key not in a or key not in b:
            differences.append([key, 'only_left' if key in a else 'only_right', str(a.get(key, b.get(key)))])
        elif a[key] != b[key]:
            delta = a[key] - b[key]
            differences.append([key, 'within_tolerance' if abs(delta) <= tol else 'mismatch', str(delta)])
    return {'net_difference': str(sum(a.values(), Decimal(0)) - sum(b.values(), Decimal(0))), 'exceptions': differences}


def pdf_frankenstein(inputs, output):
    inputs = list(inputs)
    out = Path(output)
    if not 1 <= len(inputs) <= 20 or out.suffix.lower() != '.pdf' or out.resolve() in {Path(p).resolve() for p in inputs}:
        raise ValueError('Choose 1-20 input PDFs and a new PDF output')
    docs = []
    for p in inputs:
        doc = PdfReader(p, strict=True)
        if doc.is_encrypted or doc.trailer['/Root'].get('/AcroForm') or not doc.pages:
            raise ValueError('Only nonempty, unencrypted, non-form PDFs')
        docs.append(doc)
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=letter)
    c.setFont('Helvetica-Bold', 22)
    c.drawString(54, 728, 'Document Pack')
    c.setFont('Helvetica', 11)
    start = 2
    for i, (p, doc) in enumerate(zip(inputs, docs), 1):
        title = Path(p).name.encode('ascii', 'replace').decode()[:65]
        c.drawString(54, 680-i*25, f'{i}. {title}  |  page {start}')
        start += len(doc.pages)
    c.showPage()
    c.save()
    writer = PdfWriter()
    writer.append(PdfReader(buffer), import_outline=False)
    for p, doc in zip(inputs, docs):
        writer.append(doc, outline_item=Path(p).name, import_outline=False)
    for i, page in enumerate(writer.pages, 1):
        # Overlay only on unrotated pages with origin at zero; otherwise retain page unchanged.
        box = page.mediabox
        if page.rotation or float(box.left) or float(box.bottom) or float(box.width) < 100 or float(box.height) < 50:
            continue
        stamp = io.BytesIO()
        c = canvas.Canvas(stamp, pagesize=(float(box.width), float(box.height)))
        c.setFont('Helvetica', 8)
        c.drawRightString(float(box.width)-18, 12, f'Pack page {i}')
        c.save()
        page.merge_page(PdfReader(stamp).pages[0])
    with out.open('xb') as f:
        try:
            writer.write(f)
        except Exception:
            f.close()
            out.unlink(missing_ok=True)
            raise
    return str(out)


def crime_scene(left, right):
    def snapshot(path):
        book = load_workbook(path, read_only=True, data_only=False)
        try:
            return {s.title: {c.coordinate: (c.data_type, str(c.value)) for row in s.iter_rows() for c in row if c.value is not None} for s in book.worksheets}
        finally:
            book.close()
    a, b = snapshot(left), snapshot(right)
    return {'added_sheets': sorted(b.keys()-a.keys()), 'removed_sheets': sorted(a.keys()-b.keys()),
            'changed_cells': [[s, k, a[s].get(k), b[s].get(k)] for s in sorted(a.keys() & b.keys()) for k in sorted(a[s].keys() | b[s].keys()) if a[s].get(k) != b[s].get(k)]}


def corporate_translator(text, dictionary=None):
    mapping = {'circle back': 'follow up', 'leverage synergies': 'work together', 'low-hanging fruit': 'easy improvements', 'move the needle': 'make a difference'} if dictionary is None else dictionary
    if not isinstance(mapping, dict) or any(not isinstance(k,str) or not k.strip() or not isinstance(v,str) for k,v in mapping.items()):
        raise ValueError('Dictionary must map nonempty strings to strings')
    lookup = {k.casefold():v for k,v in mapping.items()}
    if not lookup:
        return text
    pattern = r'(?<!\w)(?:' + '|'.join(re.escape(k) for k in sorted(lookup,key=len,reverse=True)) + r')(?!\w)'
    return re.sub(pattern, lambda m: lookup[m.group().casefold()], text, flags=re.I)


def attachment_police(body, attachments=(), recipients=()):
    issues = []
    if re.search(r'\b(attached|attachment|enclosed)\b', body, re.I) and not attachments:
        issues.append('attachment_mentioned_but_none_listed')
    if re.search(r'\b(TBD|TODO|XXX)\b|\[insert[^\]]*\]', body, re.I):
        issues.append('possible_placeholder')
    if re.search(r'\b(today|tomorrow|next week|ASAP)\b', body, re.I):
        issues.append('relative_deadline')
    if not recipients:
        issues.append('no_recipients_listed')
    return issues


def ctrl_alt_audit(path, size, seed, strata=None):
    required = ['id'] + ([strata] if strata else [])
    rows = _csv(path, required)
    ids = [r['id'].strip() for r in rows]
    if not all(ids) or len(set(ids)) != len(ids):
        raise ValueError('IDs must be nonempty and unique')
    if type(size) is not int or size < 1 or type(seed) is not int:
        raise ValueError('Positive integer sample size and integer seed required')
    groups = defaultdict(list)
    for r in rows:
        groups[r[strata] if strata else 'all'].append(r['id'].strip())
    if not groups or any(size > len(v) for v in groups.values()):
        raise ValueError('Sample size exceeds at least one population')
    rng = random.Random(seed)
    return {'seed': seed, 'per_group': size, 'samples': {k: rng.sample(sorted(v), size) for k,v in sorted(groups.items())}, 'population': {k: len(v) for k,v in sorted(groups.items())}}


def deadline_denial(path, as_of, hours_per_day=8):
    today = date.fromisoformat(as_of)
    capacity = _money(hours_per_day)
    if capacity <= 0:
        raise ValueError('Capacity must be positive')
    report = []
    for r in _csv(path, ['task', 'due', 'hours', 'status']):
        due = date.fromisoformat(r['due'])
        hours = _money(r['hours'])
        if hours < 0 or r['status'] not in ('open','done'):
            raise ValueError('Invalid task hours or status')
        if r['status'] == 'open':
            report.append((due, r['task'], hours))
    cumulative = Decimal(0)
    output = []
    for due, task, hours in sorted(report):
        cumulative += hours
        days = (due-today).days
        output.append({'task':task,'due':due.isoformat(),'overdue':days<0,'remaining_hours':str(hours),'cumulative_over_capacity':cumulative > capacity*max(0, days+1)})
    return output


def reply_all_survivor(path, limit=10):
    messages = json.loads(Path(path).read_text(encoding='utf-8'))
    if not isinstance(messages,list) or limit < 1:
        raise ValueError('Expected message array and positive limit')
    seen, issues = set(), []
    for i,m in enumerate(messages):
        if not isinstance(m,dict) or not isinstance(m.get('body'),str) or not isinstance(m.get('recipients'),list) or not all(isinstance(r,str) for r in m['recipients']):
            raise ValueError('Each message needs body and recipients')
        body = ' '.join(m['body'].split())
        if body and body in seen:
            issues.append([i,'repeated_body'])
        seen.add(body)
        if len({r.strip().casefold() for r in m['recipients'] if r.strip()}) > limit:
            issues.append([i,'many_recipients'])
        if '?' in body:
            issues.append([i,'contains_question'])
    return issues


def money_go(path):
    totals, recurring = defaultdict(Decimal), defaultdict(set)
    for r in _csv(path, ['date','merchant','category','amount']):
        day = date.fromisoformat(r['date'])
        amount = _money(r['amount'])
        totals[r['category'].strip() or 'Uncategorized'] += amount
        if amount > 0 and r['merchant'].strip():
            recurring[(r['merchant'].strip().casefold(),amount)].add(day.strftime('%Y-%m'))
    return {'category_totals': {k:str(v) for k,v in sorted(totals.items())}, 'total':str(sum(totals.values(),Decimal(0))), 'possible_recurring': [[k[0],str(k[1]),len(v)] for k,v in sorted(recurring.items()) if len(v)>=2]}


TOOLS = {'excelorcist':excelorcist,'final-final':final_final,'trust-me':trust_me,'pdf-frankenstein':pdf_frankenstein,'crime-scene':crime_scene,'corporate-translator':corporate_translator,'attachment-police':attachment_police,'ctrl-alt-audit':ctrl_alt_audit,'deadline-denial':deadline_denial,'reply-all-survivor':reply_all_survivor,'money-go':money_go}

def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('tool', choices=TOOLS)
    parser.add_argument('arguments', help='Path to JSON object of named arguments')
    args = parser.parse_args(argv)
    try:
        kwargs = json.loads(Path(args.arguments).read_text(encoding='utf-8'))
        if not isinstance(kwargs,dict):
            raise ValueError('Arguments must be a JSON object')
        print(json.dumps(TOOLS[args.tool](**kwargs), indent=2))
    except Exception as exc:
        parser.exit(2, f'Error: {exc}\n')
    return 0

if __name__ == '__main__':
    raise SystemExit(main())
