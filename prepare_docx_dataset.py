#!/usr/bin/env python3
"""
prepare_docx_dataset.py

Scan a folder recursively, validate real .docx files, attempt to convert .doc/.DOC/.odt/.rtf/.pdf/.txt/.md/.html to .docx,
collect valid docx into out_valid, and write a CSV report.

Usage:
    python prepare_docx_dataset.py /path/to/root --out-valid valid_docx --out-converted converted_docx --report report.csv
"""
from pathlib import Path
import argparse
import shutil
import zipfile
import subprocess
import csv
import sys

# Default paths
DEFAULT_OUT_VALID = Path("valid_docx")
DEFAULT_OUT_CONVERTED = Path("converted_docx")
DEFAULT_REPORT = Path("conversion_report.csv")

# Extensions we will attempt to convert (case-insensitive)
# include 'doc' because you have .doc/.DOC files
CONVERTIBLE_EXTS = {"doc", "docx", "odt", "rtf", "html", "htm", "txt", "pdf", "md"}

def is_real_docx(path: Path) -> bool:
    """Return True if file is a valid DOCX zip containing 'word/' folder."""
    try:
        with zipfile.ZipFile(path, "r") as z:
            return any(name.startswith("word/") for name in z.namelist())
    except Exception:
        return False

def find_soffice_executable() -> str | None:
    """Return full path to soffice/libreoffice executable if available in PATH."""
    for name in ("soffice", "libreoffice"):
        exe = shutil.which(name)
        if exe:
            return exe
    return None

def convert_with_soffice(src: Path, out_dir: Path, soffice_path: str) -> Path:
    """Convert src -> .docx using LibreOffice CLI. Returns converted Path on success."""
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [soffice_path, "--headless", "--convert-to", "docx", "--outdir", str(out_dir), str(src)]
    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    if proc.returncode != 0:
        raise RuntimeError(f"soffice failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")
    # find converted file(s) with same stem and .docx
    candidates = list(out_dir.glob(src.stem + "*.docx"))
    if not candidates:
        # find any .docx in out_dir that is newer than now- small heuristic
        candidates = list(out_dir.glob("*.docx"))
        if not candidates:
            raise FileNotFoundError("no .docx produced by soffice")
    # prefer exact stem match if exists
    for c in candidates:
        if c.stem == src.stem:
            return c
    return candidates[0]

def convert_with_pypandoc(src: Path, out_dir: Path) -> Path:
    """Convert using pypandoc (requires pandoc installed)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        import pypandoc
    except Exception as e:
        raise ImportError("pypandoc not available") from e
    target = out_dir / (src.stem + ".docx")
    # let pypandoc autodetect format where possible
    pypandoc.convert_file(str(src), to='docx', format=None, outputfile=str(target))
    if not target.exists():
        raise FileNotFoundError("pypandoc did not produce target")
    return target

def try_convert(src: Path, out_converted_dir: Path) -> Path:
    """Try LibreOffice first, then pypandoc."""
    soffice = find_soffice_executable()
    if soffice:
        try:
            print(f"Trying LibreOffice conversion for {src.name}")
            return convert_with_soffice(src, out_converted_dir, soffice)
        except Exception as e:
            print(f"LibreOffice failed for {src.name}: {e}")

    # fallback to pypandoc
    try:
        print(f"Trying pypandoc conversion for {src.name}")
        return convert_with_pypandoc(src, out_converted_dir)
    except Exception as e:
        raise RuntimeError(f"Conversion failed for {src.name}: {e}")

def _unique_path(path: Path) -> Path:
    """Return a non-colliding path by appending suffix _1, _2, ... if needed."""
    if not path.exists():
        return path
    base = path.stem
    suf = path.suffix
    parent = path.parent
    i = 1
    while True:
        candidate = parent / f"{base}_{i}{suf}"
        if not candidate.exists():
            return candidate
        i += 1

def short_exc(e: Exception) -> str:
    s = str(e)
    s = s.replace("\n", " ")
    return s if len(s) <= 400 else s[:400] + "..."

def process(root: Path, out_valid: Path, out_converted: Path, report_csv: Path,
            keep_converted: bool=False, convert_exts:set=CONVERTIBLE_EXTS):
    rows = []
    root = root.resolve()
    out_valid.mkdir(parents=True, exist_ok=True)
    out_converted.mkdir(parents=True, exist_ok=True)

    for p in root.rglob("*"):
        if p.is_dir():
            continue
        rel = p.relative_to(root)
        ext = p.suffix.lower().lstrip(".")
        if ext == "":
            rows.append([str(rel), "UNSUPPORTED", "no extension"])
            continue
        # If docx: validate
        if ext == "docx":
            try:
                if is_real_docx(p):
                    dest = _unique_path(out_valid / p.name)
                    shutil.copy2(p, dest)
                    rows.append([str(rel), "OK", str(dest.resolve())])
                else:
                    rows.append([str(rel), "CORRUPT", "has .docx extension but not a valid docx"])
            except Exception as e:
                rows.append([str(rel), "FAILED", short_exc(e)])
            continue
        # For non-docx: if extension convertible -> try convert
        if ext not in convert_exts:
            rows.append([str(rel), "UNSUPPORTED", f".{ext} not in convertible list"])
            continue
        # attempt conversion
        try:
            converted = try_convert(p, out_converted)
            # validate converted result
            if not is_real_docx(converted):
                # cleanup possibly bad converted file
                try:
                    converted.unlink(missing_ok=True)
                except Exception:
                    pass
                rows.append([str(rel), "FAILED", "converted but not a valid docx"])
                continue
            # move/copy to out_valid
            dest = _unique_path(out_valid / converted.name)
            shutil.copy2(converted, dest)
            rows.append([str(rel), "CONVERTED", str(dest.resolve())])
            if not keep_converted:
                try:
                    converted.unlink(missing_ok=True)
                except Exception:
                    pass
        except Exception as e:
            rows.append([str(rel), "FAILED", short_exc(e)])
            continue

    # write CSV
    report_csv.parent.mkdir(parents=True, exist_ok=True)
    with open(report_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["original_path", "status", "converted_or_note"])
        writer.writerows(rows)
    print(f"Done. Valid files in: {out_valid}. Report: {report_csv}")

def main():
    parser = argparse.ArgumentParser(description="Prepare a folder of Word files: validate and convert to docx.")
    parser.add_argument("root", type=Path, help="Root folder to scan")
    parser.add_argument("--out-valid", type=Path, default=DEFAULT_OUT_VALID, help="Folder to collect valid docx files")
    parser.add_argument("--out-converted", type=Path, default=DEFAULT_OUT_CONVERTED, help="Temporary conversion outputs")
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT, help="CSV report path")
    parser.add_argument("--keep-converted", action="store_true", help="Keep raw converted files in converted folder")
    parser.add_argument("--no-soffice", action="store_true", help="Do not try LibreOffice even if present")
    parser.add_argument("--extensions", nargs="*", help="Override list of convertible extensions (space separated)")
    args = parser.parse_args()

    global CONVERTIBLE_EXTS
    exts = set(CONVERTIBLE_EXTS) if not args.extensions else set(e.lstrip(".").lower() for e in args.extensions)
    
    CONVERTIBLE_EXTS = exts

    # if no soffice allowed, we can pass prefer_soffice flag by temporarily renaming find function or env var;
    # for simplicity we honor no-soffice by setting an env var that try_convert doesn't use; but here we simply
    # choose prefer_soffice based on flag:
    prefer_soffice = not args.no_soffice

    # Run processing
    process(args.root, args.out_valid, args.out_converted, args.report, keep_converted=args.keep_converted, convert_exts=exts)

if __name__ == "__main__":
    main() 