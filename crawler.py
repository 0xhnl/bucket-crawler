#!/usr/bin/env python3
"""Crawl a public S3-compatible bucket listing (AWS S3, DigitalOcean Spaces,
MinIO, Wasabi, etc.) and export every object with full metadata to a clean,
styled .xlsx file.

The listing is the standard S3 ListBucketResult XML API, so the same script
works across providers -- only the endpoint URL changes:

    # DigitalOcean Spaces
    python3 script.py -u https://test.sgp1.digitaloceanspaces.com/ -o out.xlsx

    # AWS S3 (virtual-hosted style)
    python3 script.py -u https://my-bucket.s3.amazonaws.com/            -o out.xlsx
    python3 script.py -u https://my-bucket.s3.us-east-1.amazonaws.com/  -o out.xlsx

    # AWS S3 (path style)
    python3 script.py -u https://s3.us-east-1.amazonaws.com/my-bucket/  -o out.xlsx

Pagination is handled automatically (S3 v1 marker / NextMarker), so buckets
with more than 1000 objects are fully walked. The bucket must allow anonymous
listing (public s3:ListBucket).
"""

import argparse
import sys
import xml.etree.ElementTree as ET
from datetime import datetime, timezone
from urllib.parse import quote, urlsplit, urlunsplit

import requests

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Missing dependency: pip install openpyxl requests")

# S3 ListBucketResult namespace
NS = {"s3": "http://s3.amazonaws.com/doc/2006-03-01/"}

# (header, width, alignment) — order defines the columns written to the sheet.
COLUMNS = [
    ("Filename", 34, "left"),
    ("Full Path", 62, "left"),
    ("Directory", 26, "left"),
    ("Key", 44, "left"),
    ("Size (bytes)", 14, "right"),
    ("Size", 12, "right"),
    ("Last Modified", 21, "center"),
    ("ETag", 36, "left"),
    ("Storage Class", 14, "center"),
    ("Owner ID", 14, "center"),
    ("Owner Name", 16, "left"),
]


def normalize_base(url: str) -> str:
    """Return the base URL without query/fragment and with a trailing slash."""
    parts = urlsplit(url)
    if not parts.scheme:
        parts = urlsplit("https://" + url)
    base = urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))
    if not base.endswith("/"):
        base += "/"
    return base


def build_full_url(base: str, key: str) -> str:
    """Join the base endpoint with an object key, URL-encoding the key path."""
    return base + quote(key, safe="/")


def human_size(n: int) -> str:
    """Human-readable byte size (e.g. 1.7 KB)."""
    size = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB", "PB"):
        if size < 1024 or unit == "PB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024


def fmt_date(raw: str) -> str:
    """Turn an ISO8601 timestamp into a readable 'YYYY-MM-DD HH:MM:SS' string."""
    if not raw:
        return ""
    try:
        dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))
        return dt.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        return raw


def iter_objects(base: str, session: requests.Session):
    """Yield a dict of metadata per object, following pagination markers."""
    marker = ""
    while True:
        params = {"max-keys": "1000"}
        if marker:
            params["marker"] = marker

        resp = session.get(base, params=params, timeout=30)
        resp.raise_for_status()
        root = ET.fromstring(resp.content)

        last_key = None
        for c in root.findall("s3:Contents", NS):
            key = c.findtext("s3:Key", default="", namespaces=NS)
            if not key:
                continue
            last_key = key
            if key.endswith("/"):  # skip "folder" placeholder entries
                continue

            owner = c.find("s3:Owner", NS)
            key_clean = key.rstrip("/")
            directory = key_clean.rsplit("/", 1)[0] + "/" if "/" in key_clean else ""

            yield {
                "Filename": key_clean.rsplit("/", 1)[-1],
                "Full Path": build_full_url(base, key),
                "Directory": directory,
                "Key": key,
                "Size (bytes)": int(c.findtext("s3:Size", default="0", namespaces=NS)),
                "Last Modified": fmt_date(c.findtext("s3:LastModified", default="", namespaces=NS)),
                "ETag": c.findtext("s3:ETag", default="", namespaces=NS).strip('"'),
                "Storage Class": c.findtext("s3:StorageClass", default="", namespaces=NS),
                "Owner ID": owner.findtext("s3:ID", default="", namespaces=NS) if owner is not None else "",
                "Owner Name": owner.findtext("s3:DisplayName", default="", namespaces=NS) if owner is not None else "",
            }

        truncated = root.findtext("s3:IsTruncated", default="false", namespaces=NS)
        if truncated.strip().lower() != "true":
            break
        next_marker = root.findtext("s3:NextMarker", namespaces=NS)
        marker = next_marker or last_key
        if not marker:
            break


def style_sheet(ws, row_count: int):
    """Apply header styling, borders, alignment, widths, freeze panes, filter."""
    header_fill = PatternFill("solid", fgColor="1F6FEB")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    stripe = PatternFill("solid", fgColor="F3F6FB")

    align_map = {a: Alignment(horizontal=a, vertical="center") for a in ("left", "right", "center")}

    # Header row
    for col_idx, (header, width, _) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 22

    # Data rows
    for row in range(2, row_count + 2):
        for col_idx, (_, _, align) in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row, column=col_idx)
            cell.alignment = align_map[align]
            cell.border = border
            if row % 2 == 0:
                cell.fill = stripe

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{row_count + 1}"


def main():
    parser = argparse.ArgumentParser(
        description="Crawl an S3-compatible bucket (AWS S3, DigitalOcean Spaces, ...) and export objects to a styled xlsx."
    )
    parser.add_argument("-u", "--url", required=True, help="Bucket endpoint URL")
    parser.add_argument("-o", "--output", required=True, help="Output .xlsx path")
    args = parser.parse_args()

    base = normalize_base(args.url)

    session = requests.Session()
    session.headers.update({"User-Agent": "do-space-crawler/1.0"})

    wb = Workbook()
    ws = wb.active
    ws.title = "Objects"
    ws.append([c[0] for c in COLUMNS])

    count = 0
    for obj in iter_objects(base, session):
        obj["Size"] = human_size(obj["Size (bytes)"])
        ws.append([obj[h] for h, _, _ in COLUMNS])
        # Make the file path a clickable hyperlink.
        link_cell = ws.cell(row=count + 2, column=2)
        link_cell.hyperlink = obj["Full Path"]
        link_cell.font = Font(color="1F6FEB", underline="single")
        count += 1
        if count % 1000 == 0:
            print(f"  ...{count} objects", file=sys.stderr)

    style_sheet(ws, count)
    wb.save(args.output)
    print(f"Done. Wrote {count} objects to {args.output}")


if __name__ == "__main__":
    main()
