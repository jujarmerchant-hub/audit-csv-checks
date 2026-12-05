"""Local PDF utilities for ordinary unencrypted documents and simple AcroForms."""
import argparse
import json
import sys
from pathlib import Path
from pypdf import PdfReader, PdfWriter


def reader(path, plain=False):
    doc = PdfReader(path, strict=True)
    if doc.is_encrypted:
        raise ValueError("Encrypted PDFs are not supported")
    if plain and doc.trailer["/Root"].get("/AcroForm"):
        raise ValueError("Page operations do not support interactive forms")
    return doc


def save(writer, output, sources):
    path = Path(output)
    if path.suffix.lower() != ".pdf" or path.resolve() in {Path(p).resolve() for p in sources}:
        raise ValueError("Choose a new .pdf output path")
    with path.open("xb") as handle:
        try:
            writer.write(handle)
        except Exception:
            handle.close()
            path.unlink(missing_ok=True)
            raise
    return path


def merge(inputs, output):
    inputs = list(inputs)
    if len(inputs) < 2:
        raise ValueError("Select two or more PDFs")
    writer = PdfWriter()
    for path in inputs:
        writer.append(reader(path, plain=True), import_outline=False)
    return save(writer, output, inputs)


def parse_pages(spec, total):
    result = []
    for part in spec.split(","):
        bounds = part.strip().split("-")
        if len(bounds) not in (1, 2) or not all(n.isascii() and n.isdigit() for n in bounds):
            raise ValueError("Use page numbers or inclusive ranges, e.g. 1,3-5")
        start, end = int(bounds[0]), int(bounds[-1])
        if not 1 <= start <= end <= total:
            raise ValueError("Page range outside document or descending")
        result.extend(range(start - 1, end))
    if len(set(result)) != len(result):
        raise ValueError("Duplicate page selection")
    return result


def extract(source, output, pages):
    doc = reader(source, plain=True)
    writer = PdfWriter()
    writer.append(doc, pages=parse_pages(pages, len(doc.pages)), import_outline=False)
    return save(writer, output, [source])


def rotate(source, output, pages, degrees):
    if degrees not in (90, 180, 270):
        raise ValueError("Rotation must be 90, 180 or 270 degrees clockwise")
    doc = reader(source, plain=True)
    chosen = set(parse_pages(pages, len(doc.pages)))
    writer = PdfWriter()
    writer.append(doc, import_outline=False)
    for i in chosen:
        writer.pages[i].rotate(degrees)
    return save(writer, output, [source])


def text_export(source, output):
    doc = reader(source)
    path = Path(output)
    if path.suffix.lower() != ".txt" or path.resolve() == Path(source).resolve():
        raise ValueError("Choose a new .txt output path")
    text = "\n\n".join(f"--- Page {i} ---\n{page.extract_text() or ''}" for i, page in enumerate(doc.pages, 1))
    with path.open("x", encoding="utf-8") as handle:
        handle.write(text)
    return path


def form_fields(source):
    doc = reader(source)
    form = doc.trailer["/Root"].get("/AcroForm")
    if form and form.get_object().get("/XFA"):
        raise ValueError("XFA forms are not supported")
    return {name: {"type": str(field.get("/FT", "")), "value": str(field.get("/V", ""))}
            for name, field in (doc.get_fields() or {}).items()}


def fill_form(source, output, values):
    fields = form_fields(source)
    if not fields or not isinstance(values, dict) or not values:
        raise ValueError("A fillable AcroForm and a nonempty JSON object are required")
    for key, value in values.items():
        if key not in fields or fields[key]["type"] != "/Tx":
            raise ValueError(f"Unknown or unsupported text field: {key}")
        if not isinstance(value, str) or not value.isascii() or not value.isprintable():
            if value != "":
                raise ValueError(f"Field {key} requires printable ASCII text")
    doc = reader(source)
    raw = doc.get_fields()
    for key, value in values.items():
        field = raw[key]
        if int(field.get("/Ff", 0)) & 1:
            raise ValueError(f"Read-only field: {key}")
        # get_fields() may omit MaxLen; check widget dictionaries below.
        for page in doc.pages:
            for ref in page.get("/Annots", []):
                obj = ref.get_object()
                if obj.get("/Subtype") != "/Widget":
                    continue
                parent = obj.get("/Parent", obj).get_object()
                if obj.get("/T", parent.get("/T")) == key:
                    limit = obj.get("/MaxLen", parent.get("/MaxLen"))
                    if limit is not None and len(value) > int(limit):
                        raise ValueError(f"Field {key} exceeds maximum length")
    writer = PdfWriter(clone_from=doc)
    writer.update_page_form_field_values(None, values, auto_regenerate=False)
    return save(writer, output, [source])


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("merge", "extract", "rotate", "text", "fields", "fill"):
        cmd = sub.add_parser(name)
        cmd.add_argument("inputs" if name == "merge" else "source", **({"nargs": "+"} if name == "merge" else {}))
        if name != "fields":
            cmd.add_argument("-o", "--output", required=True)
        if name in ("extract", "rotate"):
            cmd.add_argument("--pages", required=True)
        if name == "rotate":
            cmd.add_argument("--degrees", type=int, required=True)
        if name == "fill":
            cmd.add_argument("--values", required=True, help="JSON file with field names and text values")
    a = parser.parse_args(argv)
    try:
        if a.command == "fields":
            print(json.dumps(form_fields(a.source), indent=2))
            return 0
        if a.command == "merge":
            result = merge(a.inputs, a.output)
        elif a.command == "extract":
            result = extract(a.source, a.output, a.pages)
        elif a.command == "rotate":
            result = rotate(a.source, a.output, a.pages, a.degrees)
        elif a.command == "text":
            result = text_export(a.source, a.output)
        else:
            result = fill_form(a.source, a.output, json.loads(Path(a.values).read_text(encoding="utf-8")))
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    print(f"Saved: {result}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
