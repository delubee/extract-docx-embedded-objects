[中文](extract-docx-embedded-objects.md) | **English**

# How to Batch-Extract Embedded Objects (Attachments) from Word Documents — Doing What Word Can't, with ~100 Lines of Python

> **Abstract**: Files embedded in a Word document via *Insert → Object → Create from File* (`.py`, `.whl`, `.pdf`, etc.) have **no batch-export feature in Word** — you can only double-click each object to open it, then save it manually. This article documents the complete solution: exploiting the fact that a `.docx` file is a zip package and that embedded attachments live inside OLE compound files (`Ole10Native` streams), we extract every image and attachment with pure Python. Includes fully runnable code, the *empirically verified* binary layout of the `Ole10Native` stream, and every pitfall encountered along the way.

---

## 1. Background: a seemingly simple requirement

I received a `.docx` technical document containing 3 embedded objects:

- `quark_python-0.0.1-py3-none-any.whl` (a Python package)
- `python2quark.py` (sample code)
- `quark_connector_python.py` (sample code)

The requirement was simple: **extract those 3 files**.

### 1.1 Approaches tried inside Word (all failed or unacceptable)

| Approach | Result |
|----------|--------|
| Double-click the object → Save As | Works, but each object must be opened individually (requires the corresponding program installed) and saved manually — pure drudgery when there are many objects |
| "Save as Web Page (.htm)" | Only exports images and Package-wrapped objects; `Ole10Native` attachments are left behind as unusable `.bin` files |
| Rename `.docx` to `.zip` and unpack | You only get OLE compound files named `oleObject1.bin` etc. — **the attachment is wrapped inside**, still unreachable |
| Third-party "document extractor" utilities | Mostly paid, with inconsistent support for OLE attachments |

Conclusion: **Word itself provides no ability to batch-extract embedded attachments**. Time to switch tactics — parse the file format with code.

---

## 2. Principles: the three layers of a docx file

### 2.1 Layer 1: a docx is just a zip

`.docx` is the Office Open XML format — essentially a zip archive. Open it with any unzip tool (or Python's `zipfile`) and the typical structure is:

```text
├── [Content_Types].xml
├── _rels/.rels
├── docProps/                    # document metadata
└── word/
    ├── document.xml             # body content
    ├── _rels/document.xml.rels  # relationship table: object references in the body → actual files
    ├── media/                   # ★ all images live here
    │   ├── image1.png
    │   └── image3.emf           # preview images of OLE objects are images too
    └── embeddings/              # ★ all embedded objects live here
        ├── oleObject1.bin
        ├── oleObject2.bin
        └── oleObject3.bin
```

So extracting **images** is trivial: just read out everything under `word/media/`.

The real challenge is `word/embeddings/*.bin`.

### 2.2 Layer 2: the .bin files are OLE compound files

Checking the header of a `.bin` file, the first 8 bytes are always:

```text
D0 CF 11 E0 A1 B1 1A E1
```

This is the magic number of an **OLE2 Compound File** (Compound File Binary Format) — Microsoft's 1990s design for a "file system inside a file", with directories and multiple *streams* (equivalent to files). Python has a ready-made library for parsing it:

```bash
pip install olefile
```

Opening a `.bin` with `olefile` reveals its list of internal streams. For attachments inserted via *Create from File*, the content lives in a stream named **`\x01Ole10Native`** (the `\x01` is an invisible prefix character in the stream name).

### 2.3 Layer 3: the internal layout of the Ole10Native stream

This is the part with the least documentation online — and where most pitfalls were found. The `Ole10Native` stream has no strict public specification, and different sources give conflicting layouts. **I analyzed real files byte by byte**; the empirically verified format is:

```text
┌─────────────────────────────────────────────────────────────┐
│ 4 bytes  total length (little-endian)                        │
│ 2 bytes  flags                                               │
│ N bytes  label = original filename (ANSI encoding, \0-terminated) │
│ N bytes  original full path (ANSI encoding, \0-terminated)   │
│ 4 bytes  reserved (\x00\x00\x03\x00 in our samples)          │
│ 4 bytes  temp-path length                                    │
│ N bytes  temp path (where Word drops the attachment on open) │
│ 4 bytes  ★ real data length (the true byte count of the file)│
│ N bytes  ★ real attachment data                              │
│ rest     trailing metadata: several [4-byte length][UTF-16 string] fields │
└─────────────────────────────────────────────────────────────┘
```

Key points:

1. **The attachment's real length sits after the temp path**, not right after the first 4 bytes as many online tutorials claim — reading from the wrong offset mixes path strings into the attachment data;
2. **There is trailing metadata after the data** (UTF-16-encoded temp path, filename, source path). With a wrong length, this garbage gets glued onto the end of your attachment;
3. The string fields are **ANSI (system code page)** while the trailing metadata is **UTF-16** — two encodings intermixed.

---

## 3. The solution: complete code

The pipeline is three steps: unpack with `zipfile` → read streams with `olefile` → slice out the real data according to the verified layout.

> Note: the print messages below are translated into English for readability; the script shipped in `scripts/extract_docx_objects.py` prints in Chinese. Logic is identical.

```python
# -*- coding: utf-8 -*-
"""
Extract all embedded objects from a docx document: images, OLE embedded files (attachments), etc.

Usage:
    python scripts/extract_docx_objects.py <docx_path> [output_dir]

Dependencies:
    pip install olefile   # for parsing OLE compound files (embedded objects)
"""
import io
import os
import re
import sys
import zipfile

try:
    import olefile
except ImportError:
    olefile = None


def safe_filename(name: str) -> str:
    """Strip illegal characters from a filename"""
    return re.sub(r'[\\/:*?"<>|]', '_', name).strip() or 'unnamed'


def extract_images(zf: zipfile.ZipFile, out_dir: str) -> None:
    """Extract all images under word/media/"""
    img_dir = os.path.join(out_dir, 'images')
    count = 0
    for entry in zf.infolist():
        if entry.filename.startswith('word/media/'):
            os.makedirs(img_dir, exist_ok=True)
            fname = os.path.basename(entry.filename)
            with open(os.path.join(img_dir, fname), 'wb') as f:
                f.write(zf.read(entry.filename))
            print(f'  [IMAGE] {fname} ({entry.file_size} bytes)')
            count += 1
    if count == 0:
        print('  (no images found)')


def extract_ole_native(ole_bin: bytes, base_name: str, out_dir: str) -> None:
    """Parse an OLE compound file and extract the original embedded file (Ole10Native attachment)"""
    ole = olefile.OleFileIO(io.BytesIO(ole_bin))
    extracted = False

    # Case 1: file inserted as an attachment -> Ole10Native stream
    if ole.exists('\x01Ole10Native'):
        stream = ole.openstream('\x01Ole10Native').read()
        # Verified layout: 4B total length | 2B flags | label (ANSI, \0-terminated) | original path (ANSI, \0-terminated)
        #          | 4B reserved | 4B temp-path length | temp path | 4B real data length | data
        #          | trailing metadata (UTF-16 paths/filename)
        pos = 4  # skip total length
        pos += 2  # skip flags
        fields = []
        for _ in range(2):
            end = stream.index(b'\x00', pos)
            fields.append(stream[pos:end].decode('mbcs', 'replace') if os.name == 'nt'
                          else stream[pos:end].decode('utf-8', 'replace'))
            pos = end + 1
        # Scan forward from the current position: find the first DWORD such that
        # position+4+DWORD lands exactly on the start of the trailing UTF-16 metadata
        # (which begins with a \x00\x00 length prefix, or matches the label directly)
        label_u16 = fields[0].encode('utf-16-le')
        meta_start = stream.find(label_u16)
        data = None
        scan = pos
        while scan <= len(stream) - 4:
            cand_len = int.from_bytes(stream[scan:scan + 4], 'little')
            cand_end = scan + 4 + cand_len
            if 0 < cand_len < len(stream) and cand_end <= len(stream):
                if cand_end == meta_start:
                    data = stream[scan + 4:cand_end]
                    break
                nxt = stream[cand_end:cand_end + 6]
                # Each trailing-metadata field is [4-byte length][UTF-16 string];
                # its length prefix has non-zero low 2 bytes and zero high 2 bytes
                if len(nxt) >= 6 and nxt[0] != 0 and nxt[1] == 0 and nxt[2:4] == b'\x00\x00':
                    data = stream[scan + 4:cand_end]
                    break
            scan += 1
        if data is None:
            # Fallback: take everything after the next length field
            data = stream[pos + 4:]
            print(f'  [WARN] {base_name}: could not pinpoint the data boundary, using fallback')

        fname = safe_filename(os.path.basename(fields[0])) or f'{base_name}.bin'
        with open(os.path.join(out_dir, fname), 'wb') as f:
            f.write(data)
        print(f'  [EMBEDDED] {fname} ({len(data)} bytes) <- {base_name}')
        extracted = True

    # Case 2: Office document embedded as an object (Package stream)
    elif ole.exists('Package'):
        stream = ole.openstream('Package').read()
        with open(os.path.join(out_dir, f'{base_name}_package.bin'), 'wb') as f:
            f.write(stream)
        print(f'  [PACKAGE] {base_name}_package.bin ({len(stream)} bytes)')
        extracted = True

    # Case 3: other OLE objects (embedded Excel/Visio sheets, etc.) — save the whole compound file as-is
    if not extracted:
        streams = ['/'.join(s) for s in ole.listdir()]
        print(f'  [OLE OBJECT] {base_name} internal streams: {streams}, saved .bin as-is')

    ole.close()


def extract_ole_objects(zf: zipfile.ZipFile, out_dir: str) -> None:
    """Extract all OLE embedded objects under word/embeddings/"""
    emb_dir = os.path.join(out_dir, 'embeddings')
    count = 0
    for entry in zf.infolist():
        if entry.filename.startswith('word/embeddings/'):
            os.makedirs(emb_dir, exist_ok=True)
            data = zf.read(entry.filename)
            base_name = os.path.splitext(os.path.basename(entry.filename))[0]
            # Keep a copy of the raw .bin
            with open(os.path.join(emb_dir, os.path.basename(entry.filename)), 'wb') as f:
                f.write(data)
            count += 1

            if olefile and olefile.isOleFile(io.BytesIO(data)):
                extract_ole_native(data, base_name, emb_dir)
            else:
                print(f'  [EMBEDDED] {base_name}: not OLE format, saved as-is')
    if count == 0:
        print('  (no embedded objects found)')


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    docx_path = sys.argv[1]
    out_dir = sys.argv[2] if len(sys.argv) > 2 else docx_path + '_extracted'

    if olefile is None:
        print('Warning: olefile not installed; OLE objects can only be saved raw. Install with: pip install olefile')

    with zipfile.ZipFile(docx_path) as zf:
        print(f'Extracting images -> {os.path.join(out_dir, "images")}')
        extract_images(zf, out_dir)
        print(f'Extracting embedded objects -> {os.path.join(out_dir, "embeddings")}')
        extract_ole_objects(zf, out_dir)

    print(f'\nDone, output directory: {out_dir}')


if __name__ == '__main__':
    main()
```

Run it:

```bash
pip install olefile
python scripts/extract_docx_objects.py "your_document.docx" [output_dir]
```

### Actual extraction results

```text
Extracting images -> docx_extracted\images
  [IMAGE] image1.png (118461 bytes)
  [IMAGE] image2.png (149723 bytes)
  ...
Extracting embedded objects -> docx_extracted\embeddings
  [EMBEDDED] quark_python-0.0.1-py3-none-any.whl (53519 bytes) <- oleObject1
  [EMBEDDED] python2quark.py (4647 bytes) <- oleObject2
  [EMBEDDED] quark_connector_python.py (5034 bytes) <- oleObject3
```

Verification: both `.py` files pass `py_compile` syntax checks with Chinese comments intact; the `.whl` is a valid zip containing 26 files and passes CRC verification.

---

## 4. Pitfall log (the most valuable part of this article)

### Pitfall 1: the Ole10Native format circulating online is a "simplified" version

Many tutorials give the layout as `total length | flags | label | path | data length | data`. Following it, the extracted `.py` file has a **path string mixed into its beginning** and **several hundred bytes of garbage at its end** — editors then report "binary file or unsupported text encoding".

Testing revealed that the real format has, after the original path, a **4-byte reserved field + temp-path length + temp path**, with the true data-length field sitting further back; and the data's tail is followed by UTF-16-encoded metadata.

**Lesson: when parsing private/semi-private formats, don't trust tutorials blindly — verify byte by byte against real samples with a hex editor or a script.**

### Pitfall 2: false matches while scanning for the length field

Because the exact width of the reserved field was uncertain, the code uses a "scan forward for 4-byte length candidates" strategy. The first version's acceptance condition was too loose ("the byte after the data ends is `\x00`"), which matched the **temp-path length field** instead, yielding only 15–25 bytes.

The fix: every trailing-metadata field is `[4-byte length][UTF-16 string]`, whose length prefix necessarily satisfies "non-zero low 2 bytes, zero high 2 bytes" (a string of 1–65535 characters). Using this strong constraint makes the detection stable.

**Lesson: when locating fields in a binary stream by "guess + verify", make the verification condition as discriminative as possible.**

### Pitfall 3: encoding chaos (ANSI and UTF-16 intermixed)

The `Ole10Native` stream contains three encodings simultaneously:

- Header label and paths: **ANSI (system code page; GBK on Chinese Windows)** — decode with `decode('mbcs')`;
- Trailing metadata: **UTF-16-LE**;
- The attachment itself: preserve the original bytes, **never decode** (a `.py` source is UTF-8, a `.whl` is binary).

### Pitfall 4: editors reporting "binary file or unsupported text encoding"

The extracted `.py` content was perfectly correct (no NUL bytes, fully decodable as UTF-8) — but it had **no BOM**. On Chinese Windows, some editors open files as GBK by default; the UTF-8 Chinese bytes fail to decode, and the file is misjudged as binary.

Fix: prepend a UTF-8 BOM (`\xef\xbb\xbf`) to the file, or use the editor's "Reopen with Encoding → UTF-8" command.

### Pitfall 5: terminal mojibake ≠ file corruption

While running the script, the console printed mojibake like `ȡͼƬ -> ...`. This is a **display problem caused by the mismatch between the Windows console code page (GBK) and the script's UTF-8 output** — it has nothing to do with the extraction results. Run with `python -X utf8`, or switch the code page with `chcp 65001`.

### Pitfall 6: passing Chinese filenames through the shell

Some sandbox/terminal environments corrupt arguments containing Chinese characters (GBK bytes decoded as UTF-16), causing commands to hang or files to go missing. The robust approach is to match files with `glob` inside the script, avoiding Chinese text on the command line entirely.

---

## 5. Extensions and caveats

1. **Three embedding forms**: the code covers `Ole10Native` (attachments), `Package` (packaged objects), and other streams (e.g. embedded Excel worksheets, where the `.bin` itself is the OLE carrier of that document and can be opened directly in Excel).
2. **Security warning**: when extracting embedded objects from Office documents of untrusted origin, **never run** the extracted executables or scripts directly — OLE attachments are a common delivery vector for malicious payloads.
3. **Batch scenarios**: the script is naturally batch-friendly; wrap it in a directory walk to process a whole folder of docx files.
4. **Legacy `.doc`**: this article targets `.docx`. A legacy `.doc` is itself an OLE compound file — open it directly with `olefile`, then look for each object's `Ole10Native` stream under the `ObjectPool` storage. Same idea.

---

## 6. Summary

- A Word document = a zip package: images live in `word/media/`, embedded objects in `word/embeddings/`;
- Embedded attachments are wrapped in the `\x01Ole10Native` stream of OLE compound files;
- The real layout of that stream contains more than the version circulating online ("reserved field + temp path"), with UTF-16 metadata at the tail — **always verify against real samples**;
- ~100 lines of Python (`zipfile` + `olefile`) achieve the batch extraction that Word cannot.

When you hit a "the software doesn't provide an export feature" wall, go back to the file format itself — **most things that "can't be opened" are just bytes once you take them apart**.
