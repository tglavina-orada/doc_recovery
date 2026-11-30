#!/usr/bin/env python3
"""
xlsx_recover.py - batch-salvage corrupted .xlsx / .xlsm files.

PHASE 1 (fast, Python only) - for every Excel file:
  ORIGINAL_OK     the file already opens fine -> copied as is
  ZIP_REBUILT     ZIP container rebuilt from every readable part
  ZIP_PARTIAL     rebuilt, but a damaged sheet was dropped -> its surviving
                  rows are also saved as CSV
  VALUES_ONLY     raw cell values pulled from the sheet XML into CSV
  XLS_VALUES      really an old .xls file: header fixed, saved as
                  fixed_<name>.xls, values exported to CSV (needs xlrd)
  XLS_FOUND       really an old .xls file: header fixed, saved as
                  fixed_<name>.xls, but values could not be read
  FAILED / TIMEOUT / ERROR

PHASE 2 (slow) - Excel "Open and Repair" / "Extract Data" is tried only on
files phase 1 could not fully recover. Successes become EXCEL_REPAIRED.

Resuming is automatic: files already listed in _report.csv are skipped, so
after a stop, just run the same command again. Use --redo to start over.
The source folder is NEVER modified.

Install:   pip install openpyxl pywin32 xlrd
Usage:     python xlsx_recover.py "C:\\path\\to\\folder"
Options:   --out FOLDER         output folder (default: '<source> - Recovered')
           --no-excel           skip phase 2
           --timeout SEC        time limit per file in phase 1 (default 120)
           --excel-timeout SEC  time limit per Excel attempt (default 60)
           --redo               ignore the existing report and redo everything
"""

import argparse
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
import threading
import zipfile
import zlib
from collections import Counter
from pathlib import Path

DEFAULT_SOURCE = r"C:\Users\TizianGlavina\Downloads\Gordana_usb"
EXTENSIONS = {".xlsx", ".xlsm"}

try:
    import openpyxl
except ImportError:
    openpyxl = None

OLE_SIG = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"   # start of every old .xls file
EXCEL_NEEDED = {"VALUES_ONLY", "XLS_VALUES", "XLS_FOUND", "FAILED", "TIMEOUT", "ERROR"}
REPORT_FIELDS = ["file", "status", "details", "excel"]


# --------------------------------------------------------------------------- #
#  Verification
# --------------------------------------------------------------------------- #
def opens_ok(path: Path) -> bool:
    if openpyxl is not None:
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            for ws in wb.worksheets:
                _ = ws.max_row
            wb.close()
            return True
        except Exception:
            return False
    try:
        with zipfile.ZipFile(path) as z:
            return z.testzip() is None and "xl/workbook.xml" in z.namelist()
    except Exception:
        return False


# --------------------------------------------------------------------------- #
#  Step 1: ZIP salvage
# --------------------------------------------------------------------------- #
def inflate(comp: bytes, method: int):
    """Decompress as much as possible. Returns (data, complete)."""
    if method == 0:
        return comp, True
    if method != 8:
        return b"", False
    d = zlib.decompressobj(-15)
    out = bytearray()
    k, step = 0, 4096
    # On an error, rewind and retry with smaller chunks so we keep everything
    # decoded right up to the damaged byte.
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
    """Find ZIP entries by scanning raw bytes for local file headers."""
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
    """name -> (bytes, complete)"""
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


def content_types_xml(names) -> bytes:
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    overrides = {"xl/workbook.xml": ct + "sheet.main+xml",
                 "xl/sharedStrings.xml": ct + "sharedStrings+xml",
                 "xl/styles.xml": ct + "styles+xml"}
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
             '<Default Extension="xml" ContentType="application/xml"/>']
    for n in names:
        t = overrides.get(n)
        if t is None and re.match(r"xl/worksheets/sheet\d+\.xml$", n):
            t = ct + "worksheet+xml"
        if t:
            parts.append(f'<Override PartName="/{n}" ContentType="{t}"/>')
    parts.append("</Types>")
    return "".join(parts).encode()


ROOT_RELS = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
             b'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')


def rebuild_zip(entries: dict, out_path: Path) -> bool:
    good = {n: c for n, (c, ok) in entries.items() if ok}
    if "xl/workbook.xml" not in good:
        return False
    good.setdefault("[Content_Types].xml", content_types_xml(good))
    good.setdefault("_rels/.rels", ROOT_RELS)
    order = ["[Content_Types].xml", "_rels/.rels"]
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in order + sorted(set(good) - set(order)):
            z.writestr(n, good[n])
    return True


# --------------------------------------------------------------------------- #
#  Step 3: raw value extraction to CSV
# --------------------------------------------------------------------------- #
T_RE = re.compile(r"<t[^>]*>([^<]*)</t>")
V_RE = re.compile(r"<v>([^<]*)</v>")


def text_of(xml: str) -> str:
    return html.unescape("".join(T_RE.findall(xml)))


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def split_tags(xml: str, tag: str, close: str, limit: int = 20000):
    """Yield (attrs, body) for each <tag ...>body</tag>. Linear time and safe
    on truncated or garbled XML (unlike a regex)."""
    for chunk in xml.split(tag)[1:]:
        gt = chunk.find(">")
        if gt < 0:
            continue
        attrs = chunk[:gt]
        if attrs.endswith("/"):
            yield attrs, ""
            continue
        end = chunk.find(close, gt)
        yield attrs, (chunk[gt + 1:end] if end >= 0 else chunk[gt + 1:gt + 1 + limit])


def sheet_names(entries: dict) -> dict:
    names = {}
    wb = entries.get("xl/workbook.xml", (b"", False))[0].decode("utf-8", "replace")
    rels = entries.get("xl/_rels/workbook.xml.rels", (b"", False))[0].decode("utf-8", "replace")
    targets = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        rid = re.search(r'Id="([^"]+)"', rel)
        tgt = re.search(r'Target="([^"]+)"', rel)
        if rid and tgt:
            t = tgt.group(1).lstrip("/")
            targets[rid.group(1)] = t if t.startswith("xl/") else "xl/" + t
    for sh in re.findall(r"<sheet\b[^>]*>", wb):
        nm = re.search(r'name="([^"]+)"', sh)
        rid = re.search(r'r:id="([^"]+)"', sh)
        if nm and rid and rid.group(1) in targets:
            names[targets[rid.group(1)]] = html.unescape(nm.group(1))
    return names


def extract_values(entries: dict, out_dir: Path, stem: str) -> int:
    ss_xml = entries.get("xl/sharedStrings.xml", (b"", False))[0].decode("utf-8", "replace")
    shared = [text_of(body) for _, body in split_tags(ss_xml, "<si>", "</si>")]
    names = sheet_names(entries)
    written = 0
    for part in sorted(p for p in entries if re.match(r"xl/worksheets/sheet\d+\.xml$", p)):
        xml = entries[part][0].decode("utf-8", "replace")
        cells = []
        for attrs, body in split_tags(xml, "<c ", "</c>"):
            ref = re.search(r'r="([A-Z]{1,3})(\d{1,7})"', attrs)
            if not ref or not body:
                continue
            t = re.search(r't="(\w+)"', attrs)
            t = t.group(1) if t else "n"
            v = V_RE.search(body)
            if t == "s" and v:
                i = int(v.group(1)) if v.group(1).isdigit() else -1
                val = shared[i] if 0 <= i < len(shared) else f"[missing string #{v.group(1)}]"
            elif t == "inlineStr":
                val = text_of(body)
            elif v:
                val = html.unescape(v.group(1))
            else:
                continue
            cells.append((int(ref.group(2)) - 1, col_index(ref.group(1)), val))
        if not cells:
            continue

        # Drop cells whose address was obviously garbled by a flipped bit:
        # a lone cell far to the right of everything else.
        col_counts = Counter(c for _, c, _ in cells)
        cells = [x for x in cells if x[1] < 100 or col_counts[x[1]] > 1]
        if not cells:
            continue
        # Map rows so huge gaps (also typical of garbled addresses) collapse
        # into one blank row instead of millions.
        row_map, out_row, prev = {}, 0, None
        for r in sorted({r for r, _, _ in cells}):
            if prev is not None:
                out_row += min(r - prev, 50)
            row_map[r] = out_row
            prev = r
        grid = {(row_map[r], c): val for r, c, val in cells}
        n_rows = max(row_map.values()) + 1
        n_cols = max(c for _, c in grid) + 1

        label = re.sub(r'[\\/:*?"<>|]', "_", names.get(part, Path(part).stem))
        with open(out_dir / f"{stem}__{label}.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            for r in range(n_rows):
                w.writerow([grid.get((r, c), "") for c in range(n_cols)])
        written += 1
    return written


# --------------------------------------------------------------------------- #
#  Old .xls files disguised as .xlsx
# --------------------------------------------------------------------------- #
def is_ole(head: bytes) -> bool:
    """True if this looks like an old .xls header, allowing for up to 2
    damaged bytes (flipped bits)."""
    return len(head) >= 8 and sum(a != b for a, b in zip(head[:8], OLE_SIG)) <= 2


def xls_steps(src: Path, data: bytes, out_dir: Path) -> tuple:
    fixed = out_dir / f"fixed_{src.stem}.xls"
    fixed.write_bytes(OLE_SIG + data[8:])
    note = f"old .xls file; header fixed -> {fixed.name}"
    try:
        import xlrd
    except ImportError:
        return "XLS_FOUND", note + " (pip install xlrd to extract values)"
    try:
        try:
            book = xlrd.open_workbook(str(fixed), ignore_workbook_corruption=True)
        except TypeError:                       # older xlrd without that option
            book = xlrd.open_workbook(str(fixed))
        n = 0
        for sh in book.sheets():
            if sh.nrows == 0:
                continue
            label = re.sub(r'[\\/:*?"<>|]', "_", sh.name)
            with open(out_dir / f"{src.stem}__{label}.csv", "w", newline="",
                      encoding="utf-8-sig") as f:
                w = csv.writer(f)
                for r in range(sh.nrows):
                    w.writerow(sh.row_values(r))
            n += 1
        if n:
            return "XLS_VALUES", note + f"; {n} sheet(s) exported to CSV"
        return "XLS_FOUND", note + "; no sheet data readable"
    except Exception as e:
        return "XLS_FOUND", note + f"; xlrd failed: {str(e)[:100]}"


# --------------------------------------------------------------------------- #
#  Phase 1: Python steps, in a worker process that can be killed on timeout
# --------------------------------------------------------------------------- #
def python_steps(src: Path, out_dir: Path) -> tuple:
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = src.stem
    data = src.read_bytes()

    if is_ole(data[:8]):
        return xls_steps(src, data, out_dir)

    if opens_ok(src):
        shutil.copy2(src, out_dir / src.name)
        return "ORIGINAL_OK", "file was not damaged"

    entries = salvage_entries(data)
    broken = [n for n, (_, ok) in entries.items() if not ok]
    rebuilt = out_dir / f"recovered_{stem}.xlsx"

    if rebuild_zip(entries, rebuilt) and opens_ok(rebuilt):
        note = f"{len(entries) - len(broken)} parts recovered"
        if broken:
            note += f"; dropped damaged: {', '.join(broken)}"
        if any("worksheets" in b or "sharedStrings" in b for b in broken):
            n = extract_values(entries, out_dir, stem)
            return "ZIP_PARTIAL", note + f"; {n} sheet(s) also exported to CSV - check them"
        return "ZIP_REBUILT", note
    if rebuilt.exists():
        rebuilt.unlink()

    n = extract_values(entries, out_dir, stem)
    if n:
        partial = [b for b in broken if "worksheets" in b or "sharedStrings" in b]
        note = f"{n} sheet(s) exported to CSV"
        if partial:
            note += f"; PARTIAL data from: {', '.join(partial)}"
        return "VALUES_ONLY", note
    if not entries:
        return "FAILED", "no ZIP structure found"
    return "FAILED", f"no readable sheet data ({len(entries)} parts found)"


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
    """One reusable background process; replaced if a file makes it hang."""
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


# --------------------------------------------------------------------------- #
#  Phase 2: Excel Open-and-Repair via COM, with a watchdog
# --------------------------------------------------------------------------- #
class ExcelRepairer:
    def __init__(self, timeout: int):
        self.timeout = timeout
        self.app = None
        self.pid = None
        self.error = None
        self.killed = False
        self._start()

    def _start(self):
        self.app = None
        try:
            import win32com.client
            import win32process
            self.app = win32com.client.DispatchEx("Excel.Application")
            self.app.Visible = False
            self.app.DisplayAlerts = False
            self.app.AskToUpdateLinks = False
            self.app.AutomationSecurity = 3          # never run macros
            _, self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)
        except Exception as e:
            self.app = None
            self.error = f"Excel automation unavailable ({e.__class__.__name__})"

    def _alive(self) -> bool:
        try:
            _ = self.app.Version
            return True
        except Exception:
            return False

    def _kill(self):
        self.killed = True
        if self.pid:
            subprocess.run(["taskkill", "/F", "/PID", str(self.pid)], capture_output=True)

    def repair(self, src: Path, out_base: Path):
        if self.app is None:
            self._start()
            if self.app is None:
                return None, self.error
        last = ""
        for mode, label in ((1, "repair"), (2, "extract")):  # xlRepairFile, xlExtractData
            if not self._alive():
                self._kill()
                self._start()
            out = out_base.with_name(f"{out_base.stem}_excel_{label}.xlsx")
            self.killed = False
            timer = threading.Timer(self.timeout, self._kill)
            timer.start()
            try:
                # A dummy password makes protected files fail instead of
                # opening an invisible password prompt that waits forever.
                wb = self.app.Workbooks.Open(
                    str(src.resolve()), UpdateLinks=0, ReadOnly=True,
                    Password="__none__", WriteResPassword="__none__",
                    IgnoreReadOnlyRecommended=True, CorruptLoad=mode)
                wb.SaveAs(str(out.resolve()), FileFormat=51)
                wb.Close(False)
                timer.cancel()
                return out, label
            except Exception as e:
                timer.cancel()
                if self.killed:
                    self._start()
                    return None, f"Excel hung for {self.timeout}s and was restarted"
                last = str(e).splitlines()[0][:120]
        return None, f"Excel could not repair: {last}"

    def quit(self):
        if self.app is not None:
            try:
                self.app.Quit()
            except Exception:
                self._kill()


# --------------------------------------------------------------------------- #
#  Report
# --------------------------------------------------------------------------- #
def load_report(path: Path) -> dict:
    rows = {}
    if not path.exists():
        return rows
    with open(path, newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            if r.get("file"):
                rows[r["file"]] = {
                    "file": r["file"], "status": r.get("status", ""),
                    "details": r.get("details", ""),
                    # rows from older script versions already had their Excel try
                    "excel": r.get("excel", "(earlier run)") if "excel" in r else "(earlier run)",
                }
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
            print("\n  ! Can't write _report.csv - is it open in Excel? Close it; "
                  "the script keeps going and saves again later.")
            _warned = True


# --------------------------------------------------------------------------- #
#  Driver
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Batch-recover corrupted Excel files.")
    ap.add_argument("source", nargs="?", default=DEFAULT_SOURCE)
    ap.add_argument("--out")
    ap.add_argument("--no-excel", action="store_true")
    ap.add_argument("--timeout", type=int, default=120)
    ap.add_argument("--excel-timeout", type=int, default=60)
    ap.add_argument("--redo", action="store_true")
    args = ap.parse_args()

    src_root = Path(args.source)
    if not src_root.is_dir():
        sys.exit(f"Source folder not found: {src_root}")
    out_root = Path(args.out) if args.out else src_root.with_name(src_root.name + " - Recovered")
    out_root.mkdir(parents=True, exist_ok=True)

    files = sorted(p for p in src_root.rglob("*")
                   if p.is_file() and p.suffix.lower() in EXTENSIONS
                   and not p.name.startswith("~$"))
    if not files:
        sys.exit("No .xlsx / .xlsm files found.")
    if openpyxl is None:
        print("NOTE: openpyxl not installed - checks are weaker. Run: pip install openpyxl")

    report = out_root / "_report.csv"
    order = [str(f.relative_to(src_root)) for f in files]
    rows = {} if args.redo else load_report(report)
    todo = [f for f in files if str(f.relative_to(src_root)) not in rows]
    print(f"{len(files)} files found, {len(files) - len(todo)} already done, {len(todo)} to go\n")

    worker = Worker() if todo else None
    excel = None
    try:
        # ---------------- Phase 1 ----------------
        if todo:
            print("PHASE 1 - Python recovery")
        for i, f in enumerate(todo, 1):
            rel = str(f.relative_to(src_root))
            print(f"[{i}/{len(todo)}] {rel} ... ", end="", flush=True)
            status, note = worker.run(f, out_root / Path(rel).parent, args.timeout)
            print(status)
            rows[rel] = {"file": rel, "status": status, "details": note, "excel": ""}
            save_report(report, rows, order)
        if worker:
            worker.close()
            worker = None

        # ---------------- Phase 2 ----------------
        targets = [f for f in files
                   if rows.get(str(f.relative_to(src_root)), {}).get("status") in EXCEL_NEEDED
                   and not rows[str(f.relative_to(src_root))]["excel"]]
        if targets and not args.no_excel:
            print(f"\nPHASE 2 - Excel repair on {len(targets)} file(s) "
                  f"(up to {args.excel_timeout}s each)")
            excel = ExcelRepairer(args.excel_timeout)
            if excel.app is None:
                print(f"  Skipped: {excel.error}. Install with: pip install pywin32")
                targets = []
            for i, f in enumerate(targets, 1):
                rel = str(f.relative_to(src_root))
                out_dir = out_root / Path(rel).parent
                fixed = out_dir / f"fixed_{f.stem}.xls"
                source = fixed if fixed.exists() else f   # Excel gets the fixed .xls
                print(f"[{i}/{len(targets)}] {rel} ... ", end="", flush=True)
                out, msg = excel.repair(source, out_dir / f.stem)
                row = rows[rel]
                if out is not None:
                    had_csv = row["status"] in ("VALUES_ONLY", "XLS_VALUES")
                    row["details"] += f" | Excel {msg} mode" + ("; CSV also saved" if had_csv else "")
                    row["status"] = "EXCEL_REPAIRED"
                    row["excel"] = "ok"
                    print("EXCEL_REPAIRED")
                else:
                    row["excel"] = msg
                    print(f"no ({msg})")
                save_report(report, rows, order)
        elif targets:
            print(f"\n{len(targets)} file(s) could use Excel repair - run again without --no-excel.")
    except KeyboardInterrupt:
        print("\n\nStopped. Run the same command again to continue where it left off.")
    finally:
        save_report(report, rows, order)
        if worker:
            worker.close()
        if excel:
            excel.quit()

    print("\nSummary:")
    for s, c in Counter(r["status"] for r in rows.values()).most_common():
        print(f"  {s:15} {c}")
    print(f"\nOutput:  {out_root}\nReport:  {report}")


if __name__ == "__main__":
    main()