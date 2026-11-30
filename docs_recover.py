#!/usr/bin/env python3
"""
docs_recover.py - batch-salvage corrupted PDF and Word files (.pdf .docx .docm .doc).

PHASE 1 (fast, Python only)

  PDF
    ORIGINAL_OK        opens cleanly -> copied as is
    PDF_REPAIRED       opened after automatic repair -> recovered_<name>.pdf
    PDF_TOOL_REPAIRED  repaired by qpdf or Ghostscript (if on PATH)
    PDF_REBUILT        missing/damaged catalog ("table of contents") rebuilt
    IMAGES_ONLY        unreadable as a PDF, but embedded JPEG images (often the
                       scanned pages themselves) saved to <name>__images\\
  Word
    ORIGINAL_OK        opens cleanly -> copied as is
    DOC_REBUILT        .docx ZIP container rebuilt -> recovered_<name>.docx
    TEXT_ONLY          main text part damaged; surviving text -> <name>__text.txt
    DOC_FOUND          old-format .doc (also if disguised as .docx): header fixed
                       -> fixed_<name>.doc, rough text -> <name>__rough_text.txt
  FAILED / TIMEOUT / ERROR

PHASE 2 (slow) - Word "Open and Repair" on Word files phase 1 could not fully
recover, saved as <name>_word_repaired.docx. Successes become WORD_REPAIRED.

Resuming is automatic: files already in _report_docs.csv are skipped.
The source folder is NEVER modified.

Install:   pip install pymupdf pikepdf pywin32
           (PyMuPDF is the best PDF repairer and also extracts text)
Usage:     python docs_recover.py "C:\\path\\to\\folder"
Options:   --out FOLDER        output folder (default: '<source> - Recovered')
           --only pdf|word     process only one kind of file
           --no-word           skip phase 2
           --timeout SEC       time limit per file in phase 1 (default 180)
           --word-timeout SEC  time limit per Word attempt (default 60)
           --redo              ignore the existing report and redo everything
"""

import argparse
import base64
import csv
import html
import io
import multiprocessing as mp
import os
import queue
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import threading
import warnings
import zipfile
import zlib
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

warnings.filterwarnings("ignore")

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        fitz = None
try:
    import pikepdf
except ImportError:
    pikepdf = None

PDF_EXT = {".pdf"}
WORD_EXT = {".doc", ".docx", ".docm"}
OLE_SIG = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
WORD_NEEDED = {"DOC_FOUND", "TEXT_ONLY", "FAILED", "TIMEOUT", "ERROR"}
REPORT_FIELDS = ["file", "kind", "status", "details", "word"]


# =========================================================================== #
#  Shared: tolerant ZIP salvage (same technique as xlsx_recover.py)
# =========================================================================== #
def inflate(comp: bytes, method: int):
    if method == 0:
        return comp, True
    if method != 8:
        return b"", False
    d = zlib.decompressobj(-15)
    out = bytearray()
    k, step = 0, 4096
    while k < len(comp) and not d.eof:
        snapshot = d.copy()
        try:
            out += d.decompress(comp[k:k + step])
            k += step
        except zlib.error:
            if step == 1:
                return bytes(out) + snapshot.flush(), False
            d = snapshot
            step = max(1, step // 16)
    return bytes(out), d.eof


def scan_local_headers(data: bytes) -> dict:
    found = {}
    pos = 0
    while True:
        i = data.find(b"PK\x03\x04", pos)
        if i < 0 or i + 30 > len(data):
            break
        pos = i + 4
        (_, _, flag, method, _, _, crc, csize, _, nlen, xlen) = struct.unpack(
            "<4sHHHHHIIIHH", data[i:i + 30])
        if method not in (0, 8) or not (0 < nlen < 512):
            continue
        try:
            name = data[i + 30:i + 30 + nlen].decode("utf-8")
        except UnicodeDecodeError:
            continue
        if not name.isprintable():
            continue
        start = i + 30 + nlen + xlen
        if (flag & 0x08) or csize == 0:
            nxt = [p for p in (data.find(b"PK\x03\x04", start),
                               data.find(b"PK\x01\x02", start)) if p > 0]
            end = min(nxt) if nxt else len(data)
        else:
            end = min(start + csize, len(data))
        content, complete = inflate(data[start:end], method)
        if complete and crc and not (flag & 0x08):
            complete = (zlib.crc32(content) & 0xFFFFFFFF) == crc
        prev = found.get(name)
        if prev is None or (complete and not prev[1]) or \
                (complete == prev[1] and len(content) > len(prev[0])):
            found[name] = (content, complete)
    return found


def salvage_entries(data: bytes) -> dict:
    entries = {}
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                try:
                    entries[info.filename] = (z.read(info), True)
                except Exception:
                    pass
    except Exception:
        pass
    for name, val in scan_local_headers(data).items():
        cur = entries.get(name)
        if cur is None or (not cur[1] and (val[1] or len(val[0]) > len(cur[0]))):
            entries[name] = val
    return entries


def close_to(a: bytes, b: bytes, max_diff: int) -> bool:
    return len(a) >= len(b) and sum(x != y for x, y in zip(a, b)) <= max_diff


def mostly_empty(data: bytes) -> bool:
    if not data:
        return True
    sample = data[:: max(1, len(data) // 20000)]
    return sample.count(0) > 0.95 * len(sample) or sample.count(0xFF) > 0.95 * len(sample)


def safe_name(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", s)


# =========================================================================== #
#  PDF
# =========================================================================== #
def pdf_check(path: Path):
    """Open a PDF and check every page. Returns dict or None if unopenable."""
    if fitz is not None:
        try:
            fitz.TOOLS.mupdf_warnings(reset=True)
            doc = fitz.open(str(path))
            n = doc.page_count
            bad, text = 0, []
            for page in doc:
                try:
                    text.append(page.get_text())
                except Exception:
                    bad += 1
            warns = fitz.TOOLS.mupdf_warnings(reset=True)
            info = {"pages": n, "bad": bad, "repaired": bool(doc.is_repaired or warns),
                    "text": "\n\n".join(text), "lib": "pymupdf"}
            doc.close()
            return info if n > 0 else None
        except Exception:
            pass
    if pikepdf is not None:
        try:
            with pikepdf.open(str(path)) as pdf:
                n = len(pdf.pages)
                bad = 0
                for p in pdf.pages:
                    try:
                        c = p.obj.get("/Contents")
                        if isinstance(c, pikepdf.Array):
                            for s in c:
                                s.read_bytes()
                        elif c is not None:
                            c.read_bytes()
                    except Exception:
                        bad += 1
                warns = pdf.get_warnings()
            return ({"pages": n, "bad": bad, "repaired": bool(warns), "text": "", "lib": "pikepdf"}
                    if n > 0 else None)
        except Exception:
            pass
    return None


def pdf_save_repaired(src: Path, dst: Path) -> bool:
    try:
        if fitz is not None:
            doc = fitz.open(str(src))
            doc.save(str(dst), garbage=3, deflate=True)
            doc.close()
        elif pikepdf is not None:
            with pikepdf.open(str(src)) as pdf:
                pdf.save(str(dst))
        else:
            return False
        return pdf_check(dst) is not None
    except Exception:
        if dst.exists():
            dst.unlink()
        return False


def find_tool(*names):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def pdf_external_tools(src: Path, dst: Path):
    """Try qpdf, then Ghostscript. Runs in a temp folder with plain ASCII
    names, because some tools choke on paths with č, ć, š..."""
    tools = []
    q = find_tool("qpdf")
    if q:
        tools.append(("qpdf", lambda: [q, "in.pdf", "out.pdf"]))
    g = find_tool("gswin64c", "gswin32c", "gs")
    if g:
        tools.append(("Ghostscript", lambda: [g, "-q", "-dSAFER", "-o", "out.pdf",
                                              "-sDEVICE=pdfwrite", "in.pdf"]))
    for label, cmd in tools:
        with tempfile.TemporaryDirectory() as tmp:
            shutil.copy2(src, Path(tmp) / "in.pdf")
            try:
                subprocess.run(cmd(), cwd=tmp, capture_output=True, timeout=90)
            except Exception:
                continue
            out = Path(tmp) / "out.pdf"
            if out.exists() and out.stat().st_size > 0:
                if pdf_check(out) is not None or (fitz is None and pikepdf is None):
                    shutil.copy2(out, dst)
                    return label
    return None


OBJ_RE = re.compile(rb"(\d{1,7})\s+(\d{1,5})\s+obj\b")


def pdf_rebuild_catalog(data: bytes):
    """Append a fresh catalog (and if needed a fresh page list) pointing at the
    page objects still in the file. Returns (patched bytes, note) or None."""
    objs = []
    for m in OBJ_RE.finditer(data):
        head = data[m.end():m.end() + 4000]
        cuts = [x for x in (head.find(b"stream"), head.find(b"endobj")) if x >= 0]
        objs.append((int(m.group(1)), head[:min(cuts)] if cuts else head))
    if not objs:
        return None
    roots = []
    for n, h in objs:
        if re.search(rb"/Type\s*/Pages\b", h) and b"/Parent" not in h:
            c = re.search(rb"/Count\s+(\d+)", h)
            roots.append((int(c.group(1)) if c else 0, n))
    pages = [n for n, h in objs if re.search(rb"/Type\s*/Page(?![A-Za-z])", h)]
    new = max(n for n, _ in objs) + 1
    tail = b""
    if roots:
        count, root = max(roots)
        note = f"new catalog linked to existing page tree ({count} pages)"
    elif pages:
        kids = b" ".join(b"%d 0 R" % n for n in pages)
        tail += b"\n%d 0 obj\n<< /Type /Pages /Kids [%s] /Count %d >>\nendobj\n" % (
            new, kids, len(pages))
        root, new = new, new + 1
        note = f"new catalog and page list built from {len(pages)} page objects (check page order)"
    else:
        return None
    tail += b"\n%d 0 obj\n<< /Type /Catalog /Pages %d 0 R >>\nendobj\n" % (new, root)
    tail += b"trailer\n<< /Root %d 0 R /Size %d >>\nstartxref\n0\n%%%%EOF\n" % (new, new + 1)
    head = data
    if not head.startswith(b"%PDF-") and close_to(head[:5], b"%PDF-", 2):
        head = b"%PDF-" + head[5:]                  # fix a flipped header byte
    elif b"%PDF-" not in head[:1024]:
        head = b"%PDF-1.4\n" + head
    return head + tail, note


def pdf_carve_jpegs(data: bytes, out_dir: Path, stem: str) -> int:
    n = 0
    folder = out_dir / f"{stem}__images"
    for m in re.finditer(rb"/DCTDecode", data):
        s = data.find(b"stream", m.end())
        if s < 0 or s - m.end() > 3000 or data[s - 3:s] == b"end":
            continue
        s += 6
        if data[s:s + 2] == b"\r\n":
            s += 2
        elif data[s:s + 1] in (b"\n", b"\r"):
            s += 1
        e = data.find(b"endstream", s)
        img = data[s:e if e > 0 else len(data)].rstrip(b"\r\n")
        if not close_to(img[:3], b"\xFF\xD8\xFF", 1):
            # some PDF writers wrap the JPEG in ASCII85 text encoding
            try:
                a85 = img.strip()
                a85 = a85[:-2] if a85.endswith(b"~>") else a85
                img = base64.a85decode(a85, ignorechars=b" \t\n\r\x0b")
            except Exception:
                continue
        if len(img) < 2000 or not close_to(img[:3], b"\xFF\xD8\xFF", 1):
            continue
        folder.mkdir(parents=True, exist_ok=True)
        n += 1
        (folder / f"image_{n:03}.jpg").write_bytes(b"\xFF\xD8\xFF" + img[3:])
    return n


def write_text(out_dir: Path, stem: str, text: str, suffix="__text.txt") -> bool:
    if text and text.strip():
        (out_dir / f"{stem}{suffix}").write_text(text, encoding="utf-8")
        return True
    return False


def pdf_steps(src: Path, data: bytes, out_dir: Path) -> tuple:
    stem = src.stem
    if fitz is None and pikepdf is None:
        return "ERROR", "install a PDF library: pip install pymupdf pikepdf"
    if mostly_empty(data):
        return "FAILED", "file contains only zeros/blank data"

    dst = out_dir / f"recovered_{stem}.pdf"
    info = pdf_check(src)
    if info:
        if not info["repaired"] and info["bad"] == 0:
            shutil.copy2(src, out_dir / src.name)
            return "ORIGINAL_OK", f"{info['pages']} pages"
        if pdf_save_repaired(src, dst):
            check = pdf_check(dst) or info
            note = f"{check['pages']} pages"
            if info["bad"]:
                note += f"; {info['bad']} page(s) had damaged content - check them"
            if write_text(out_dir, stem, check.get("text", "")):
                note += "; text saved"
            return "PDF_REPAIRED", note

    tool = pdf_external_tools(src, dst)
    if tool:
        check = pdf_check(dst)
        note = f"repaired by {tool}"
        if check:
            note += f"; {check['pages']} pages"
            if write_text(out_dir, stem, check.get("text", "")):
                note += "; text saved"
        return "PDF_TOOL_REPAIRED", note

    rebuilt = pdf_rebuild_catalog(data)
    if rebuilt:
        patched, note = rebuilt
        with tempfile.TemporaryDirectory() as tmp:
            tmp_pdf = Path(tmp) / "patched.pdf"
            tmp_pdf.write_bytes(patched)
            if pdf_check(tmp_pdf) and pdf_save_repaired(tmp_pdf, dst):
                check = pdf_check(dst)
                if check:
                    note += f"; {check['pages']} pages open"
                    if write_text(out_dir, stem, check.get("text", "")):
                        note += "; text saved"
                return "PDF_REBUILT", note

    n = pdf_carve_jpegs(data, out_dir, stem)
    if n:
        return "IMAGES_ONLY", f"{n} JPEG image(s) saved to {stem}__images"
    return "FAILED", "no repairable PDF structure or JPEG images found"


# =========================================================================== #
#  Word
# =========================================================================== #
DOCX_TYPES = [
    (r"word/document\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
    (r"word/styles\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"),
    (r"word/settings\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"),
    (r"word/fontTable\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"),
    (r"word/webSettings\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"),
    (r"word/numbering\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"),
    (r"word/footnotes\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"),
    (r"word/endnotes\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"),
    (r"word/header\d+\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
    (r"word/footer\d+\.xml$", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    (r"word/theme/theme\d+\.xml$", "application/vnd.openxmlformats-officedocument.theme+xml"),
    (r"docProps/core\.xml$", "application/vnd.openxmlformats-package.core-properties+xml"),
    (r"docProps/app\.xml$", "application/vnd.openxmlformats-officedocument.extended-properties+xml"),
]
DOCX_DEFAULTS = {"rels": "application/vnd.openxmlformats-package.relationships+xml",
                 "xml": "application/xml", "png": "image/png", "jpeg": "image/jpeg",
                 "jpg": "image/jpeg", "gif": "image/gif", "emf": "image/x-emf",
                 "wmf": "image/x-wmf", "bmp": "image/bmp", "tif": "image/tiff",
                 "tiff": "image/tiff"}
DOCX_ROOT_RELS = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                  b'relationships/officeDocument" Target="word/document.xml"/></Relationships>')


def docx_content_types(names) -> bytes:
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">']
    exts = {n.rsplit(".", 1)[-1].lower() for n in names if "." in n}
    for e in sorted(exts | {"rels", "xml"}):
        if e in DOCX_DEFAULTS:
            parts.append(f'<Default Extension="{e}" ContentType="{DOCX_DEFAULTS[e]}"/>')
    for n in names:
        for pat, t in DOCX_TYPES:
            if re.match(pat, n):
                parts.append(f'<Override PartName="/{n}" ContentType="{t}"/>')
                break
    parts.append("</Types>")
    return "".join(parts).encode()


def docx_ok(path: Path) -> bool:
    try:
        with zipfile.ZipFile(path) as z:
            if z.testzip() is not None:
                return False
            ET.fromstring(z.read("word/document.xml"))
        return True
    except Exception:
        return False


WT_RE = re.compile(r"<w:t(?:\s[^>]*)?>([^<]*)</w:t>")


def docx_text(xml: str) -> str:
    paras = []
    for chunk in xml.split("</w:p>"):
        t = "".join(WT_RE.findall(chunk))
        if t.strip():
            paras.append(html.unescape(t))
    return "\n".join(paras)


U16_RUN = re.compile(rb"(?:[\x09\x0D\x20-\x7E][\x00]|[\x00-\x7F][\x01]){20,}")
B8_RUN = re.compile(rb"[\x09\x0D\x20-\x7E\x8A\x8E\x9A\x9E\xC0-\xFE]{40,}")


def rough_doc_text(data: bytes) -> str:
    """Very rough text pull from an old .doc: runs of readable UTF-16 and
    8-bit text, in file order. Includes some junk; it is a last resort."""
    found = []
    for m in U16_RUN.finditer(data):
        found.append((m.start(), m.group().decode("utf-16-le", "replace")))
    for m in B8_RUN.finditer(data):
        s = m.group().decode("cp1250", "replace")
        if s.count(" ") >= 5:
            found.append((m.start(), s))
    found.sort()
    return "\n".join(t.replace("\r", "\n").strip() for _, t in found)


def word_steps(src: Path, data: bytes, out_dir: Path) -> tuple:
    stem = src.stem
    # Old binary .doc (or one disguised as .docx), header possibly bit-flipped
    if close_to(data[:8], OLE_SIG, 2):
        fixed = out_dir / f"fixed_{stem}.doc"
        fixed.write_bytes(OLE_SIG + data[8:])
        note = f"old .doc format; header fixed -> {fixed.name}"
        if write_text(out_dir, stem, rough_doc_text(data), "__rough_text.txt"):
            note += "; rough text saved"
        return "DOC_FOUND", note

    if mostly_empty(data):
        return "FAILED", "file contains only zeros/blank data"
    if docx_ok(src):
        shutil.copy2(src, out_dir / src.name)
        return "ORIGINAL_OK", "file was not damaged"

    entries = salvage_entries(data)
    if not entries:
        return "FAILED", "no ZIP structure found"
    broken = [n for n, (_, ok) in entries.items() if not ok]
    good = {n: c for n, (c, ok) in entries.items() if ok}
    ext = ".docm" if src.suffix.lower() == ".docm" else ".docx"
    dst = out_dir / f"recovered_{stem}{ext}"

    if "word/document.xml" in good:
        good.setdefault("[Content_Types].xml", docx_content_types(good))
        good.setdefault("_rels/.rels", DOCX_ROOT_RELS)
        order = ["[Content_Types].xml", "_rels/.rels"]
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
            for n in order + sorted(set(good) - set(order)):
                z.writestr(n, good[n])
        if docx_ok(dst):
            note = f"{len(good)} parts recovered"
            if broken:
                note += f"; dropped damaged: {', '.join(broken)}"
            return "DOC_REBUILT", note
        dst.unlink()

    if "word/document.xml" in entries:
        text = docx_text(entries["word/document.xml"][0].decode("utf-8", "replace"))
        if write_text(out_dir, stem, text):
            state = "complete" if entries["word/document.xml"][1] else "PARTIAL"
            return "TEXT_ONLY", f"{state} text saved to {stem}__text.txt"
    return "FAILED", f"main document text not recoverable ({len(entries)} parts found)"


# =========================================================================== #
#  Phase 1 worker
# =========================================================================== #
def kind_of(path: Path) -> str:
    return "pdf" if path.suffix.lower() in PDF_EXT else "word"


def python_steps(src: Path, out_dir: Path) -> tuple:
    out_dir.mkdir(parents=True, exist_ok=True)
    data = src.read_bytes()
    if kind_of(src) == "pdf":
        return pdf_steps(src, data, out_dir)
    return word_steps(src, data, out_dir)


def _worker_loop(inq, outq):
    while True:
        job = inq.get()
        if job is None:
            break
        try:
            outq.put(python_steps(Path(job[0]), Path(job[1])))
        except Exception as e:
            outq.put(("ERROR", f"{e.__class__.__name__}: {str(e)[:150]}"))


class Worker:
    def __init__(self):
        self._spawn()

    def _spawn(self):
        self.inq, self.outq = mp.Queue(), mp.Queue()
        self.p = mp.Process(target=_worker_loop, args=(self.inq, self.outq), daemon=True)
        self.p.start()

    def run(self, src: Path, out_dir: Path, timeout: int) -> tuple:
        self.inq.put((str(src), str(out_dir)))
        try:
            return self.outq.get(timeout=timeout)
        except queue.Empty:
            self.p.terminate()
            self.p.join(5)
            self._spawn()
            return "TIMEOUT", f"gave up after {timeout}s"

    def close(self):
        try:
            self.inq.put(None)
            self.p.join(5)
        except Exception:
            pass
        if self.p.is_alive():
            self.p.terminate()


# =========================================================================== #
#  Phase 2: Word Open-and-Repair via COM, with a watchdog
# =========================================================================== #
def word_pids() -> set:
    try:
        r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                           capture_output=True, text=True)
        return {int(row[1]) for row in csv.reader(r.stdout.splitlines())
                if len(row) > 1 and row[1].isdigit()}
    except Exception:
        return set()


class WordRepairer:
    def __init__(self, timeout: int):
        self.timeout = timeout
        self.app = None
        self.pids = set()
        self.error = None
        self.killed = False
        self._start()

    def _start(self):
        self.app = None
        try:
            import win32com.client
            before = word_pids()
            self.app = win32com.client.DispatchEx("Word.Application")
            self.app.Visible = False
            self.app.DisplayAlerts = 0                  # wdAlertsNone
            self.app.AutomationSecurity = 3             # never run macros
            self.pids = word_pids() - before
        except Exception as e:
            self.app = None
            self.error = f"Word automation unavailable ({e.__class__.__name__})"

    def _alive(self) -> bool:
        try:
            _ = self.app.Version
            return True
        except Exception:
            return False

    def _kill(self):
        self.killed = True
        for pid in self.pids:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True)

    def repair(self, src: Path, out: Path):
        if self.app is None or not self._alive():
            self._kill()
            self._start()
            if self.app is None:
                return None, self.error
        self.killed = False
        timer = threading.Timer(self.timeout, self._kill)
        timer.start()
        try:
            doc = self.app.Documents.Open(
                FileName=str(src.resolve()), ConfirmConversions=False, ReadOnly=True,
                AddToRecentFiles=False, PasswordDocument="__none__",
                PasswordTemplate="__none__", WritePasswordDocument="__none__",
                Revert=False, Visible=False, OpenAndRepair=True, NoEncodingDialog=True)
            doc.SaveAs2(str(out.resolve()), FileFormat=16)   # 16 = .docx
            doc.Close(SaveChanges=0)
            timer.cancel()
            return out, "ok"
        except Exception as e:
            timer.cancel()
            if self.killed:
                self._start()
                return None, f"Word hung for {self.timeout}s and was restarted"
            return None, f"Word could not repair: {str(e).splitlines()[0][:120]}"

    def quit(self):
        if self.app is not None:
            try:
                self.app.Quit()
            except Exception:
                self._kill()


# =========================================================================== #
#  Report
# =========================================================================== #
def load_report(path: Path) -> dict:
    rows = {}
    if path.exists():
        with open(path, newline="", encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                if r.get("file"):
                    rows[r["file"]] = {k: r.get(k, "") for k in REPORT_FIELDS}
    return rows


_warned = False


def save_report(path: Path, rows: dict, order: list):
    global _warned
    tmp = path.with_suffix(".tmp")
    try:
        with open(tmp, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=REPORT_FIELDS)
            w.writeheader()
            for rel in order:
                if rel in rows:
                    w.writerow(rows[rel])
        os.replace(tmp, path)
    except PermissionError:
        if not _warned:
            print("\n  ! Can't write the report - is it open in Excel? Close it; "
                  "the script keeps going and saves again later.")
            _warned = True


# =========================================================================== #
#  Driver
# =========================================================================== #
def main():
    ap = argparse.ArgumentParser(description="Batch-recover corrupted PDF and Word files.")
    ap.add_argument("source")
    ap.add_argument("--out")
    ap.add_argument("--only", choices=["pdf", "word"])
    ap.add_argument("--no-word", action="store_true")
    ap.add_argument("--timeout", type=int, default=180)
    ap.add_argument("--word-timeout", type=int, default=60)
    ap.add_argument("--redo", action="store_true")
    args = ap.parse_args()

    src_root = Path(args.source)
    if not src_root.is_dir():
        sys.exit(f"Source folder not found: {src_root}")
    out_root = Path(args.out) if args.out else src_root.with_name(src_root.name + " - Recovered")
    out_root.mkdir(parents=True, exist_ok=True)

    exts = PDF_EXT if args.only == "pdf" else WORD_EXT if args.only == "word" else PDF_EXT | WORD_EXT
    files = sorted(p for p in src_root.rglob("*")
                   if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$"))
    if not files:
        sys.exit("No matching files found.")
    if fitz is None:
        print("NOTE: PyMuPDF not installed - PDF repair is weaker and no text is extracted. "
              "Run: pip install pymupdf")
    if fitz is None and pikepdf is None:
        print("WARNING: no PDF library installed - PDFs will be marked ERROR. "
              "Run: pip install pymupdf pikepdf")

    report = out_root / "_report_docs.csv"
    order = [str(f.relative_to(src_root)) for f in files]
    rows = {} if args.redo else load_report(report)
    todo = [f for f in files if str(f.relative_to(src_root)) not in rows]
    print(f"{len(files)} files found, {len(files) - len(todo)} already done, {len(todo)} to go\n")

    worker = Worker() if todo else None
    word = None
    try:
        if todo:
            print("PHASE 1 - Python recovery")
        for i, f in enumerate(todo, 1):
            rel = str(f.relative_to(src_root))
            print(f"[{i}/{len(todo)}] {rel} ... ", end="", flush=True)
            status, note = worker.run(f, out_root / Path(rel).parent, args.timeout)
            print(status)
            rows[rel] = {"file": rel, "kind": kind_of(f), "status": status,
                         "details": note, "word": ""}
            save_report(report, rows, order)
        if worker:
            worker.close()
            worker = None

        targets = [f for f in files
                   if (r := rows.get(str(f.relative_to(src_root)))) and r["kind"] == "word"
                   and r["status"] in WORD_NEEDED and not r["word"]]
        if targets and not args.no_word:
            print(f"\nPHASE 2 - Word repair on {len(targets)} file(s) "
                  f"(up to {args.word_timeout}s each)")
            word = WordRepairer(args.word_timeout)
            if word.app is None:
                print(f"  Skipped: {word.error}. Install with: pip install pywin32")
                targets = []
            for i, f in enumerate(targets, 1):
                rel = str(f.relative_to(src_root))
                out_dir = out_root / Path(rel).parent
                out_dir.mkdir(parents=True, exist_ok=True)
                fixed = out_dir / f"fixed_{f.stem}.doc"
                source = fixed if fixed.exists() else f
                print(f"[{i}/{len(targets)}] {rel} ... ", end="", flush=True)
                out, msg = word.repair(source, out_dir / f"{f.stem}_word_repaired.docx")
                row = rows[rel]
                if out is not None:
                    row["details"] += " | Word repaired it"
                    row["status"] = "WORD_REPAIRED"
                    row["word"] = "ok"
                    print("WORD_REPAIRED")
                else:
                    row["word"] = msg
                    print(f"no ({msg})")
                save_report(report, rows, order)
        elif targets:
            print(f"\n{len(targets)} Word file(s) could use Word repair - run again without --no-word.")
    except KeyboardInterrupt:
        print("\n\nStopped. Run the same command again to continue where it left off.")
    finally:
        save_report(report, rows, order)
        if worker:
            worker.close()
        if word:
            word.quit()

    print("\nSummary:")
    for (k, s), c in sorted(Counter((r["kind"], r["status"]) for r in rows.values()).items()):
        print(f"  {k:5} {s:18} {c}")
    print(f"\nOutput:  {out_root}\nReport:  {report}")


if __name__ == "__main__":
    main()
