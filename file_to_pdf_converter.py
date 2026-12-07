#!/usr/bin/env python3
"""
Batch File-to-PDF Converter
===========================
- Detects each file's REAL type from its content, so wrong extensions
  (e.g. a PDF saved as FILE0016.CHK) are handled correctly.
- Converts to PDF:
    PDF                     -> copied unchanged
    Images (JPG/PNG/TIFF..) -> PDF (multi-page TIFF supported)
    Text / CSV / logs       -> PDF
    Word, Excel, PowerPoint,
    RTF, HTML, OpenDocument,
    legacy .doc/.xls/.ppt   -> PDF via LibreOffice (must be installed)
- Sorts outputs into folders by detected type.
- Writes report.csv: one row per file with type, status and any error.
- Resumable: files converted successfully in an earlier run are skipped.
- Originals are never modified, moved or deleted.

Usage
    GUI:   python file_to_pdf_converter.py
    CLI:   python file_to_pdf_converter.py "C:\\Input" "C:\\Output"
           python file_to_pdf_converter.py "C:\\Input" "C:\\Output" --scan-only
"""

import os
import re
import csv
import sys
import time
import queue
import shutil
import hashlib
import zipfile
import tempfile
import threading
import subprocess
from collections import Counter
from pathlib import Path

CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

# kind -> (output folder, conversion method)
KIND_INFO = {
    "pdf":        ("PDF", "copy"),
    "image":      ("Images", "image"),
    "text":       ("Text", "text"),
    "html":       ("Web", "office"),
    "docx":       ("Word", "office"),
    "rtf":        ("Word", "office"),
    "odf":        ("OpenDocument", "office"),
    "xlsx":       ("Excel", "office"),
    "pptx":       ("PowerPoint", "office"),
    "ole":        ("Legacy Office", "office"),
    "zip":        ("Archives", None),
    "binary":     ("Other", None),
    "empty":      ("Empty", None),
    "unreadable": ("Errors", None),
}


# ---------------------------------------------------------------- detection

def _zip_kind(path):
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
    except (zipfile.BadZipFile, OSError):
        return "binary"
    if "word/document.xml" in names:
        return "docx"
    if "xl/workbook.xml" in names:
        return "xlsx"
    if "ppt/presentation.xml" in names:
        return "pptx"
    if "mimetype" in names and "content.xml" in names:
        return "odf"
    return "zip"


def sniff(path):
    """Return the file's real kind based on its first bytes (not its name)."""
    try:
        with open(path, "rb") as f:
            head = f.read(8192)
    except OSError:
        return "unreadable"
    if not head:
        return "empty"
    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image"
    if head.startswith(b"\xff\xd8\xff"):
        return "image"
    if head[:6] in (b"GIF87a", b"GIF89a"):
        return "image"
    if head[:2] == b"BM" and head[6:10] == b"\x00\x00\x00\x00":
        return "image"
    if head[:4] in (b"II*\x00", b"MM\x00*"):
        return "image"
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "image"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "ole"
    if head.startswith(b"{\\rtf"):
        return "rtf"
    if head.startswith(b"PK\x03\x04"):
        return _zip_kind(path)
    if b"\x00" in head:
        return "binary"
    control = sum(1 for b in head if b < 32 and b not in (9, 10, 12, 13))
    if control / len(head) > 0.05:
        return "binary"
    low = head.lstrip()[:1024].lower()
    if low.startswith(b"<!doctype html") or low.startswith(b"<html") or b"<html" in low:
        return "html"
    return "text"


# -------------------------------------------------------------- converters

def _to_rgb(im):
    from PIL import Image
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        return bg
    return im.convert("RGB")


def convert_image(src, dst):
    from PIL import Image, ImageOps, ImageSequence
    with Image.open(src) as img:
        pages = []
        for frame in ImageSequence.Iterator(img):
            frame = ImageOps.exif_transpose(frame) or frame   # fix sideways phone photos
            pages.append(_to_rgb(frame.copy()))
    if not pages:
        raise ValueError("image has no frames")
    pages[0].save(dst, "PDF", resolution=200.0,
                  save_all=len(pages) > 1, append_images=pages[1:])


def _decode_text(raw):
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", errors="replace")
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


_font_name = None


def _pick_font():
    """Use a Unicode TrueType font if one is available, so non-English text shows correctly."""
    global _font_name
    if _font_name:
        return _font_name
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    candidates = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\arialuni.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("ConvFont", path))
                _font_name = "ConvFont"
                return _font_name
            except Exception:
                pass
    _font_name = "Helvetica"
    return _font_name


def convert_text(src, dst):
    from xml.sax.saxutils import escape
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph
    text = _decode_text(Path(src).read_bytes()).replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)   # characters ReportLab cannot draw
    style = ParagraphStyle("body", fontName=_pick_font(), fontSize=10, leading=13)
    body = escape(text).replace("\n", "<br/>")
    doc = SimpleDocTemplate(str(dst), pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm,
                            topMargin=20 * mm, bottomMargin=20 * mm, title=Path(src).name)
    doc.build([Paragraph(body or "&nbsp;", style)])


def convert_office(src, dst, soffice, profile_dir):
    # Work on a copy so LibreOffice never writes lock files next to the originals.
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp, "in" + Path(src).suffix.lower())
        shutil.copyfile(src, work)
        cmd = [soffice, f"-env:UserInstallation={Path(profile_dir).as_uri()}",
               "--headless", "--norestore", "--convert-to", "pdf",
               "--outdir", tmp, str(work)]
        try:
            res = subprocess.run(cmd, capture_output=True, timeout=180,
                                 creationflags=CREATE_NO_WINDOW)
        except subprocess.TimeoutExpired:
            raise RuntimeError("LibreOffice timed out after 180 seconds")
        produced = Path(tmp, "in.pdf")
        if not produced.exists() or produced.stat().st_size == 0:
            err = (res.stderr or b"").decode("utf-8", "replace").strip()[:200]
            raise RuntimeError("LibreOffice produced no PDF. " + err)
        shutil.move(str(produced), dst)


def find_soffice():
    candidates = [
        shutil.which("soffice"),
        shutil.which("soffice.exe"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def _valid_pdf(path):
    try:
        with open(path, "rb") as f:
            return f.read(5) == b"%PDF-" and os.path.getsize(path) > 0
    except OSError:
        return False


# ---------------------------------------------------------------- engine

INVALID_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def output_name(rel_path):
    """Readable, unique, Windows-safe output name built from the relative path."""
    stem = "__".join(rel_path.with_suffix("").parts)
    stem = INVALID_CHARS.sub("_", stem).strip(" .")[:150] or "file"
    digest = hashlib.md5(str(rel_path).encode("utf-8")).hexdigest()[:8]
    return f"{stem}_{digest}.pdf"


def _list_files(root, exclude):
    result = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames
                             if Path(dirpath, d).resolve() != exclude)
        for name in sorted(filenames):
            result.append(Path(dirpath, name))
    return result


def _load_done(report_path):
    done = set()
    if report_path.exists():
        with open(report_path, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                status = row.get("status")
                out = row.get("output", "")
                if status == "unsupported":
                    done.add(row["source"])          # will never change; don't re-log it
                elif status == "ok" and out and Path(out).exists():
                    done.add(row["source"])
    return done


FIELDS = ["source", "detected_type", "category", "status", "method",
          "output", "error", "seconds"]


def run(input_dir, output_dir, scan_only=False, log=print, stop_event=None):
    src_root = Path(input_dir).resolve()
    out_root = Path(output_dir).resolve()
    if not src_root.is_dir():
        raise RuntimeError(f"Input folder not found: {src_root}")
    if src_root == out_root:
        raise RuntimeError("Output folder must be different from the input folder.")
    out_root.mkdir(parents=True, exist_ok=True)

    report_path = out_root / "report.csv"
    done = _load_done(report_path)
    soffice = find_soffice()
    profile_dir = Path(tempfile.gettempdir()) / "f2pdf_libreoffice_profile"
    files = _list_files(src_root, out_root)
    total = len(files)
    log(f"Found {total} files in {src_root}")
    if not soffice:
        log("NOTE: LibreOffice not found. Word/Excel/PowerPoint/HTML/RTF files will be "
            "reported as failed. Install LibreOffice to convert them.")

    counts = Counter()
    new_file = not report_path.exists() or report_path.stat().st_size == 0
    with open(report_path, "a", newline="", encoding="utf-8-sig") as rf:
        writer = csv.DictWriter(rf, fieldnames=FIELDS)
        if new_file:
            writer.writeheader()
        for i, src in enumerate(files, 1):
            if stop_event and stop_event.is_set():
                log("Stopped by user. Progress is saved; run again to resume.")
                break
            rel = src.relative_to(src_root)
            if str(src) in done:
                counts["already done"] += 1
                continue

            t0 = time.time()
            kind = sniff(src)
            category, method = KIND_INFO.get(kind, ("Other", None))
            row = {"source": str(src), "detected_type": kind, "category": category,
                   "status": "", "method": method or "", "output": "",
                   "error": "", "seconds": ""}

            if scan_only:
                row["status"] = "scanned"
            elif method is None:
                row["status"] = "unsupported"
            else:
                dst_dir = out_root / category
                dst_dir.mkdir(exist_ok=True)
                dst = dst_dir / output_name(rel)
                try:
                    if method == "copy":
                        shutil.copyfile(src, dst)
                    elif method == "image":
                        convert_image(src, dst)
                    elif method == "text":
                        convert_text(src, dst)
                    elif method == "office":
                        if not soffice:
                            raise RuntimeError("LibreOffice is not installed")
                        convert_office(src, dst, soffice, profile_dir)
                    if not _valid_pdf(dst):
                        raise RuntimeError("output PDF failed validation")
                    row["status"] = "ok"
                    row["output"] = str(dst)
                except Exception as e:
                    row["status"] = "failed"
                    row["error"] = f"{type(e).__name__}: {e}"[:300]
                    if dst.exists():
                        dst.unlink()

            row["seconds"] = f"{time.time() - t0:.2f}"
            writer.writerow(row)
            rf.flush()
            counts[row["status"]] += 1
            log(f"[{i}/{total}] {row['status']:<11} {rel}  ({kind})")

    summary = ", ".join(f"{k}: {v}" for k, v in sorted(counts.items())) or "nothing to do"
    log(f"Finished. {summary}")
    log(f"Report: {report_path}")
    return counts


# ------------------------------------------------------------------ front-ends

def _check_dependencies():
    missing = []
    for mod, pkg in (("PIL", "pillow"), ("reportlab", "reportlab")):
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    return missing


def main_cli(argv):
    import argparse
    ap = argparse.ArgumentParser(description="Convert a folder of mixed files to PDF.")
    ap.add_argument("input_dir")
    ap.add_argument("output_dir", nargs="?")
    ap.add_argument("--scan-only", action="store_true",
                    help="only detect file types and write the report; convert nothing")
    args = ap.parse_args(argv)
    out = args.output_dir or str(Path(args.input_dir).resolve()) + "_PDF"
    run(args.input_dir, out, scan_only=args.scan_only, log=print)


def launch_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    missing = _check_dependencies()
    root = tk.Tk()
    root.title("File to PDF Converter")
    root.geometry("800x560")
    if missing:
        messagebox.showerror("Missing packages",
                             "Install them with:\n\npip install " + " ".join(missing))

    in_var, out_var = tk.StringVar(), tk.StringVar()
    scan_var = tk.BooleanVar(value=False)
    stop = threading.Event()
    q = queue.Queue()

    def pick(var):
        d = filedialog.askdirectory()
        if d:
            var.set(d)

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="x")
    ttk.Label(frm, text="Input folder").grid(row=0, column=0, sticky="w")
    ttk.Entry(frm, textvariable=in_var, width=70).grid(row=0, column=1, padx=5)
    ttk.Button(frm, text="Browse", command=lambda: pick(in_var)).grid(row=0, column=2)
    ttk.Label(frm, text="Output folder").grid(row=1, column=0, sticky="w", pady=5)
    ttk.Entry(frm, textvariable=out_var, width=70).grid(row=1, column=1, padx=5)
    ttk.Button(frm, text="Browse", command=lambda: pick(out_var)).grid(row=1, column=2)
    ttk.Checkbutton(frm, text="Scan only (detect file types, convert nothing)",
                    variable=scan_var).grid(row=2, column=1, sticky="w")

    btns = ttk.Frame(root, padding=(10, 0))
    btns.pack(fill="x")
    start_btn = ttk.Button(btns, text="Start")
    stop_btn = ttk.Button(btns, text="Stop", state="disabled")
    start_btn.pack(side="left")
    stop_btn.pack(side="left", padx=8)
    bar = ttk.Progressbar(btns, mode="determinate", length=400)
    bar.pack(side="left", padx=10, fill="x", expand=True)

    logbox = tk.Text(root, height=24, wrap="word")
    logbox.pack(fill="both", expand=True, padx=10, pady=10)

    def worker():
        try:
            run(in_var.get(), out_var.get(), scan_only=scan_var.get(),
                log=lambda m: q.put(("log", m)), stop_event=stop)
        except Exception as e:
            q.put(("log", f"ERROR: {e}"))
        q.put(("done", None))

    def start():
        if not in_var.get() or not out_var.get():
            messagebox.showwarning("Missing folder", "Choose an input and an output folder.")
            return
        stop.clear()
        start_btn.config(state="disabled")
        stop_btn.config(state="normal")
        logbox.delete("1.0", "end")
        threading.Thread(target=worker, daemon=True).start()

    def stop_run():
        stop.set()
        q.put(("log", "Stopping after the current file..."))

    start_btn.config(command=start)
    stop_btn.config(command=stop_run)

    def poll():
        try:
            while True:
                kind, payload = q.get_nowait()
                if kind == "log":
                    logbox.insert("end", payload + "\n")
                    logbox.see("end")
                    if payload.startswith("[") and "/" in payload.split("]")[0]:
                        done_n, total_n = payload[1:].split("]")[0].split("/")
                        bar.config(maximum=int(total_n), value=int(done_n))
                elif kind == "done":
                    start_btn.config(state="normal")
                    stop_btn.config(state="disabled")
        except queue.Empty:
            pass
        root.after(100, poll)

    root.after(100, poll)
    root.mainloop()


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    if len(sys.argv) > 1:
        main_cli(sys.argv[1:])
    else:
        launch_gui()
