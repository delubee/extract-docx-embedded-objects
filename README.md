[中文](README_zh.md) | **English**

# docx-object-extractor

A small Python tool for batch-extracting **images** and **embedded objects (OLE attachments)** from Word (.docx) documents, with a complete write-up of the underlying file formats and the pitfalls encountered along the way.

## Why this exists

Files embedded in Word via *Insert → Object → Create from File* (`.py`, `.whl`, `.pdf`, etc.) **cannot be batch-exported from Word itself** — you can only double-click each object and save it manually, one by one. This project parses the underlying structure of `.docx` (zip package + OLE compound file + `Ole10Native` stream) and extracts everything with a pure-Python script of about 100 lines.

## Repository layout

```text
.
├── README.md                          # English
├── README_zh.md                       # 中文
├── requirements.txt                   # Dependencies (only olefile)
├── scripts/
│   └── extract_docx_objects.py        # The extraction script (ready to run)
└── docs/
    ├── extract-docx-embedded-objects.md      # Full tutorial (Chinese)
    └── extract-docx-embedded-objects.en.md   # Full tutorial (English)
```

## Quick start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run (the second argument is an optional output directory,
#    defaulting to <document_name>_extracted)
python scripts/extract_docx_objects.py your_document.docx output_dir
```

Example output:

```text
[IMAGE] image1.png (118461 bytes)
[EMBEDDED] example.py (4647 bytes) <- oleObject2
```

## Supported embedding types

| Type | How it is handled |
|------|-------------------|
| Images | Extracted directly from `word/media/` |
| Files inserted as attachments (`Ole10Native` stream) | Stream structure is parsed; the original file and its filename are restored |
| Office documents embedded as objects (`Package` stream) | Saved as `_package.bin` |
| Other OLE objects (embedded Excel/Visio sheets, etc.) | Saved as-is to `.bin` (can be opened directly by the corresponding application) |

## How it works, in brief

1. A `.docx` file is essentially a zip package: images live in `word/media/`, embedded objects in `word/embeddings/*.bin`;
2. Each `.bin` is an OLE compound file (magic number `D0 CF 11 E0 A1 B1 1A E1`); the attachment is wrapped inside its `\x01Ole10Native` stream;
3. The binary layout of that stream (with corrections from real-world testing) is documented in the [tutorial](docs/extract-docx-embedded-objects.en.md).

For the full story, complete code and 6 recorded pitfalls, read **[docs/extract-docx-embedded-objects.en.md](docs/extract-docx-embedded-objects.en.md)**.

## ⚠️ Security notice

After extracting embedded objects from Office documents of **untrusted origin**, do not run the extracted executables or scripts directly — OLE attachments are a common delivery mechanism for malicious payloads.

## Requirements

- Python 3.8+
- olefile (`pip install olefile`)
