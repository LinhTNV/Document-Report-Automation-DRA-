import re
from decimal import Decimal
from pathlib import Path

from docx import Document
from docx.table import Table
import pdfplumber

from narrative import parse_narrative, looks_like_record, starts_narrative


FIELDS = {
    "hs_code": ("hs code", "tariff code", "commodity code", "hs"),
    "description": ("goods description", "description", "product", "item"),
    "quantity": ("quantity", "qty", "units"),
    "value": ("declared value", "invoice value", "amount", "value"),
    "currency": ("currency", "ccy"),
}


def field_name(label):
    label = re.sub(r"[^a-z0-9]+", " ", label.lower()).strip()
    for field, aliases in FIELDS.items():
        if label in aliases:
            return field
    return None


def normalize_number(text):
    text = text.strip()
    if not text or not re.fullmatch(r"[0-9.,]+", text):
        raise ValueError("invalid number")

    if "," in text and "." in text:
        decimal = "," if text.rfind(",") > text.rfind(".") else "."
        thousands = "." if decimal == "," else ","
        whole, fraction = text.rsplit(decimal, 1)
        groups = whole.split(thousands)
        if (not fraction.isdigit() or not groups[0].isdigit()
                or not 1 <= len(groups[0]) <= 3
                or any(len(g) != 3 or not g.isdigit() for g in groups[1:])
                or len(groups) < 2):
            raise ValueError("invalid number grouping")
        text = "".join(groups) + "." + fraction

    elif "," in text or "." in text:
        separator = "," if "," in text else "."
        groups = text.split(separator)
        if not all(g.isdigit() for g in groups):
            raise ValueError("invalid number grouping")
        if len(groups) == 2:
            if len(groups[1]) == 3:
                raise ValueError("ambiguous decimal/thousands separator")
            text = ".".join(groups)
        elif 1 <= len(groups[0]) <= 3 and all(len(g) == 3 for g in groups[1:]):
            text = "".join(groups)
        else:
            raise ValueError("invalid number grouping")

    return format(Decimal(text), "f")


def validate_record(values, source):
    missing = [field for field in FIELDS if not values.get(field, "").strip()]
    if missing:
        return None, (source, "Missing: " + ", ".join(missing))

    code = re.sub(r"[ .-]", "", values["hs_code"].strip())
    if not re.fullmatch(r"[0-9]{6}", code):
        return None, (source, "HS code must contain exactly six digits")

    currency = values["currency"].strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", currency):
        return None, (source, "Currency must be a three-letter code")

    numbers = {}
    for field in ("quantity", "value"):
        try:
            numbers[field] = normalize_number(values[field])
        except ValueError as error:
            return None, (source, f"{field}: {error}")

    return {
        "hs_code": code,
        "description": " ".join(values["description"].split()),
        "quantity": numbers["quantity"],
        "value": numbers["value"],
        "currency": currency,
        "source": source,
    }, None


def collect(values, source, records, reviews):
    record, review = validate_record(values, source)
    if record:
        records.append(record)
    else:
        reviews.append(review)


def extract_table(rows, source, records, reviews):
    header_index = None
    mapping = {}
    for index, row in enumerate(rows[:3]):
        fields = [field_name(cell or "") for cell in row]
        if sum(field is not None for field in fields) >= 2:
            header_index = index
            matched = [field for field in fields if field]
            if len(matched) != len(set(matched)):
                reviews.append((source, "Duplicate or ambiguous column headers"))
                return
            mapping = {field: col for col, field in enumerate(fields) if field}
            break

    if header_index is None:
        reviews.append((source, "Unrecognized table headings"))
        return

    if len(rows) <= header_index + 1:
        reviews.append((source, "Table has no data rows"))
        return

    data_rows = 0
    for row_number, row in enumerate(rows[header_index + 1:], header_index + 2):
        if not any((cell or "").strip() for cell in row):
            continue
        if [field_name(cell or "") for cell in row] == [
                field_name(cell or "") for cell in rows[header_index]]:
            continue
        data_rows += 1
        values = {
            field: (row[col] or "").strip() if col < len(row) else ""
            for field, col in mapping.items()
        }
        collect(values, f"{source}:R{row_number}", records, reviews)
    if not data_rows:
        reviews.append((source, "Table has no data rows"))


def extract_text(lines, source, records, reviews, join_lines=False):
    values = {}
    pending = []
    first = last = 0
    paragraph_start = 0

    def flush_labels():
        if values:
            collect(values, f"{source}:L{first}-{last}", records, reviews)
            values.clear()

    def flush_narrative(end):
        if not pending:
            return
        paragraph = " ".join(pending)
        location = f"{source}:L{paragraph_start}-{end}"
        for sentence in re.split(r"(?<=[.!?])\s+", paragraph):
            record = parse_narrative(sentence)
            if record:
                collect(record, location, records, reviews)
            elif looks_like_record(sentence):
                reviews.append((location, "Unrecognized narrative; manual review needed"))
        pending.clear()

    for index, text in enumerate(lines, 1):
        line = text.strip()
        if not line:
            flush_labels()
            flush_narrative(index - 1)
            continue

        label, separator, value = line.partition(":")
        field = field_name(label) if separator else None
        if field:
            flush_narrative(index - 1)
            if field in values:
                flush_labels()
            if not values:
                first = index
            last = index
            values[field] = value.strip()
            if len(values) == len(FIELDS):
                flush_labels()
            continue

        flush_labels()
        # A new narrative can follow an unfamiliar PDF row without punctuation.
        # Keep the earlier row separate so a valid record is not swallowed.
        if join_lines and pending and starts_narrative(line):
            flush_narrative(index - 1)
        if not pending:
            if join_lines and not looks_like_record(line) and not line.lower().startswith(
                    ("during ", "the company ", "the supplier ", "for ")):
                continue
            paragraph_start = index
        pending.append(line)
        if not join_lines or line.endswith((".", "!", "?")):
            flush_narrative(index)

    flush_labels()
    flush_narrative(len(lines))


def extract_document(path, document_id):
    path = Path(path)
    records, reviews = [], []
    if path.suffix.lower() == ".docx":
        doc = Document(path)
        lines = []
        table_number = 0
        for block in doc.iter_inner_content():
            if isinstance(block, Table):
                table_number += 1
                rows = [[cell.text for cell in row.cells] for row in block.rows]
                extract_table(rows, f"{document_id}:T{table_number}", records, reviews)
                lines.append("")
            else:
                lines.append(block.text)
        extract_text(lines, document_id, records, reviews)

    elif path.suffix.lower() == ".pdf":
        with pdfplumber.open(path) as pdf:
            for number, page in enumerate(pdf.pages, 1):
                source = f"{document_id}:P{number}"
                before = len(records) + len(reviews)
                tables = page.find_tables()
                for index, table in enumerate(tables, 1):
                    extract_table(table.extract(), f"{source}:T{index}", records, reviews)

                def outside_tables(obj):
                    if obj["object_type"] != "char":
                        return True
                    x = (obj["x0"] + obj["x1"]) / 2
                    y = (obj["top"] + obj["bottom"]) / 2
                    return not any(left <= x <= right and top <= y <= bottom
                                   for left, top, right, bottom in
                                   (table.bbox for table in tables))

                text = page.filter(outside_tables).extract_text() if tables else page.extract_text()
                if text:
                    extract_text(text.splitlines(), source, records, reviews, join_lines=True)
                if len(records) + len(reviews) == before:
                    reason = "No recognized fields" if text else "No text layer; OCR not implemented"
                    reviews.append((source, reason))
                page.close()
    else:
        raise ValueError("Only DOCX and PDF files are supported")

    if not records and not reviews:
        reviews.append((document_id, "No recognized records"))
    return records, reviews
