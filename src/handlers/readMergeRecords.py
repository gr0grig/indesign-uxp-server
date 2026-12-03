"""Read the tabular source for an InDesign page template."""
import csv
import io
import json
from pathlib import Path
import sys
import xml.etree.ElementTree as ET


def read_records(path):
    if path.suffix.lower() == ".xml":
        rows = []
        columns = []
        for element in ET.parse(path).getroot():
            record = dict(element.attrib)
            for cell in element:
                if len(cell) or cell.tag in record:
                    raise ValueError("Expected distinct flat fields per XML record")
                record[cell.tag] = cell.text or ""
            if not record:
                raise ValueError("An XML record has no fields")
            for key in record:
                if key not in columns:
                    columns.append(key)
            rows.append(record)
        return columns, [[row.get(key, "") for key in columns] for row in rows]
    raw = path.read_bytes()
    text = raw.decode("utf-16" if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig")
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    try:
        dialect = csv.Sniffer().sniff(text[:16384], delimiters=",\t;")
        delimiter = dialect.delimiter
    except csv.Error:
        pass
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True)
    columns = [field.strip() for field in next(reader, [])]
    if not columns or not all(columns) or len(set(columns)) != len(columns):
        raise ValueError("Expected nonempty, unique column names")
    rows = []
    for row in reader:
        if not row:
            continue
        if len(row) != len(columns):
            raise ValueError(f"Wrong number of fields at line {reader.line_num}")
        rows.append(row)
    return columns, rows


try:
    fields, records = read_records(Path(sys.argv[1]))
    if not records:
        raise ValueError("Data source contains no records")
    print(json.dumps({"fields": fields, "records": records}, ensure_ascii=True))
except (OSError, ValueError, csv.Error, ET.ParseError) as error:
    sys.exit(str(error))

