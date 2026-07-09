# bucket-crawler

Crawl a **public S3-compatible bucket listing** and export every object, with full metadata, into a clean, styled Excel (`.xlsx`) file.

Works with any provider that speaks the standard S3 `ListBucketResult` XML API:

- AWS S3
- DigitalOcean Spaces
- MinIO, Wasabi, Backblaze B2 (S3 endpoint), and other S3-compatible stores

The listing is walked automatically across pages (S3 v1 `marker` / `NextMarker`), so buckets with more than 1000 objects are fully enumerated.

---

## Features

- **One script, any S3-compatible provider** — only the endpoint URL changes.
- **Full object metadata** — 11 columns per object (see below), not just paths.
- **Automatic pagination** — walks every page until the listing is exhausted.
- **Clean, styled spreadsheet** — colored header, frozen header row, auto-filter, alternating row stripes, borders, sensible column widths.
- **Clickable Full Path** — each object's URL is a live hyperlink.
- **Human-friendly** — readable file sizes (`1.7 KB`) and timestamps (`2025-01-01 12:00:00`), folder placeholder entries skipped.

---

## Requirements

- Python 3.8+
- Dependencies:

```bash
pip install requests openpyxl
```

---

## Usage

```bash
python3 script.py -u <bucket-endpoint-url> -o output.xlsx
```

| Flag | Description |
|------|-------------|
| `-u`, `--url` | Bucket endpoint URL (required) |
| `-o`, `--output` | Output `.xlsx` path (required) |

### Examples

```bash
# DigitalOcean Spaces
python3 script.py -u https://my-space.sgp1.digitaloceanspaces.com/ -o out.xlsx

# AWS S3 — virtual-hosted style
python3 script.py -u https://my-bucket.s3.amazonaws.com/           -o out.xlsx
python3 script.py -u https://my-bucket.s3.us-east-1.amazonaws.com/ -o out.xlsx

# AWS S3 — path style
python3 script.py -u https://s3.us-east-1.amazonaws.com/my-bucket/ -o out.xlsx
```

---

## Output columns

| Column | Example |
|--------|---------|
| Filename | `example-file.pdf` |
| Full Path | `https://my-space.sgp1.digitaloceanspaces.com/documents/example-file.pdf` (hyperlink) |
| Directory | `documents/` |
| Key | `documents/example-file.pdf` |
| Size (bytes) | `1024` |
| Size | `1.0 KB` |
| Last Modified | `2025-01-01 12:00:00` |
| ETag | `0123456789abcdef0123456789abcdef` |
| Storage Class | `STANDARD` |
| Owner ID | `000000` |
| Owner Name | `example-owner` |

The `Full Path` column joins the endpoint with each object key, so it is correct for both URL styles:

- Virtual-hosted: `https://my-bucket.s3.amazonaws.com/documents/example-file.pdf`
- Path style: `https://s3.us-east-1.amazonaws.com/my-bucket/documents/example-file.pdf`

---

## Notes & limitations

- **Public listing only.** The bucket must allow anonymous `s3:ListBucket`. A private bucket returns HTTP `403 Forbidden`. Authenticated crawling (e.g. via `boto3` with credentials) is not implemented.
- **Folder placeholders skipped.** Zero-byte keys ending in `/` (e.g. `documents/`) are treated as pseudo-directories and excluded from the output.
- **Special characters** in keys (spaces, etc.) are URL-encoded in `Full Path`.
- This tool only **reads** the public listing; it does not download objects.

---

## License

MIT — use freely.
