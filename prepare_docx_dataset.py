#!/usr/bin/env python3
"""
prepare_docx_dataset.py

Scan a folder recursively, convert .doc/.DOC files to .docx, handle zip/rar archives,
and write a CSV report with original_path, status, and converted_path.

Usage:
    python prepare_docx_dataset.py /path/to/root --output-dir output_dir --report report.csv
"""
from pathlib import Path
import argparse
import shutil
import zipfile
import subprocess
import csv
import sys
import tempfile
import os

# Default paths
DEFAULT_OUTPUT_DIR = Path("output_docx")
DEFAULT_REPORT = Path("conversion_report.csv")

# Word formats to convert
WORD_FORMATS = {"doc", "DOC"}

# All supported file formats
SUPPORTED_FORMATS = {"doc", "DOC", "docx", "DOCX", "db", "pdf", "dwg", "xls"}

# Archive formats
ARCHIVE_FORMATS = {"zip", "ZIP", "rar", "RAR"}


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
    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=300)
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


def try_convert_doc_to_docx(src: Path, out_dir: Path) -> Path:
    """Try to convert .doc/.DOC file to .docx using LibreOffice."""
    soffice = find_soffice_executable()
    if not soffice:
        raise RuntimeError("LibreOffice/soffice not found. Please install LibreOffice.")
    
    try:
        print(f"Converting {src.name} to docx...")
        return convert_with_soffice(src, out_dir, soffice)
    except Exception as e:
        raise RuntimeError(f"Conversion failed for {src.name}: {e}")


def extract_zip(archive_path: Path, extract_dir: Path) -> list[Path]:
    """Extract zip file and return list of extracted file paths."""
    try:
        extract_dir.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(archive_path, "r") as z:
            z.extractall(extract_dir)
            return list(extract_dir.rglob("*"))
    except Exception as e:
        raise RuntimeError(f"Failed to extract zip: {e}")


def extract_rar(archive_path: Path, extract_dir: Path) -> list[Path]:
    """Extract rar file using unrar command and return list of extracted file paths."""
    try:
        extract_dir.mkdir(parents=True, exist_ok=True)
        # Try unrar command
        unrar_cmd = shutil.which("unrar")
        if not unrar_cmd:
            # Try rar command
            unrar_cmd = shutil.which("rar")
            if not unrar_cmd:
                raise RuntimeError("unrar or rar command not found. Please install unrar.")
        
        cmd = [unrar_cmd, "x", "-y", str(archive_path), str(extract_dir)]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=300)
        if proc.returncode != 0:
            raise RuntimeError(f"unrar failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")
        
        return list(extract_dir.rglob("*"))
    except Exception as e:
        raise RuntimeError(f"Failed to extract rar: {e}")


def process_archive(archive_path: Path, root: Path, output_dir: Path, temp_dir: Path) -> list[tuple[str, str, str]]:
    """Process archive file (zip/rar) and return list of (original_path, status, converted_path) tuples."""
    rows = []
    ext = archive_path.suffix.lower().lstrip(".")
    
    # Create temporary extraction directory
    extract_dir = temp_dir / f"extract_{archive_path.stem}"
    
    try:
        # Extract archive
        if ext == "zip":
            extracted_files = extract_zip(archive_path, extract_dir)
        elif ext == "rar":
            extracted_files = extract_rar(archive_path, extract_dir)
        else:
            rows.append((str(archive_path.relative_to(root)), "corrupted", ""))
            return rows
        
        # Filter out directories
        extracted_files = [f for f in extracted_files if f.is_file()]
        
        if not extracted_files:
            rows.append((str(archive_path.relative_to(root)), "corrupted", ""))
            return rows
        
        # Process each extracted file
        for extracted_file in extracted_files:
            file_ext = extracted_file.suffix.lower().lstrip(".")
            rel_path = f"{archive_path.relative_to(root)}/{extracted_file.relative_to(extract_dir)}"
            
            # Process based on file type
            if file_ext in WORD_FORMATS:
                # Convert doc/DOC to docx
                try:
                    converted = try_convert_doc_to_docx(extracted_file, output_dir)
                    if is_real_docx(converted):
                        rows.append((rel_path, "converted", str(converted.resolve())))
                    else:
                        rows.append((rel_path, "corrupted", ""))
                except Exception as e:
                    print(f"Error converting {extracted_file.name}: {e}")
                    rows.append((rel_path, "corrupted", ""))
            elif file_ext == "docx":
                # Keep docx as-is
                try:
                    if is_real_docx(extracted_file):
                        # Copy to output directory
                        dest = output_dir / extracted_file.name
                        if dest.exists():
                            # Handle name collision
                            base = dest.stem
                            i = 1
                            while dest.exists():
                                dest = output_dir / f"{base}_{i}.docx"
                                i += 1
                        shutil.copy2(extracted_file, dest)
                        rows.append((rel_path, "not converted", str(dest.resolve())))
                    else:
                        rows.append((rel_path, "corrupted", ""))
                except Exception as e:
                    print(f"Error processing docx {extracted_file.name}: {e}")
                    rows.append((rel_path, "corrupted", ""))
            else:
                # Other file types - not converted
                rows.append((rel_path, "not converted", ""))
        
    except Exception as e:
        print(f"Error processing archive {archive_path.name}: {e}")
        rows.append((str(archive_path.relative_to(root)), "corrupted", ""))
    finally:
        # Cleanup extraction directory
        try:
            if extract_dir.exists():
                shutil.rmtree(extract_dir)
        except Exception:
            pass
    
    return rows


def process_file(file_path: Path, root: Path, output_dir: Path) -> tuple[str, str, str]:
    """Process a single file and return (original_path, status, converted_path) tuple."""
    rel_path = str(file_path.relative_to(root))
    ext = file_path.suffix.lower().lstrip(".")
    
    # Check if file is corrupted (can't be read)
    try:
        if not file_path.exists() or file_path.stat().st_size == 0:
            return (rel_path, "corrupted", "")
    except Exception:
        return (rel_path, "corrupted", "")
    
    # Handle Word formats that need conversion
    if ext in WORD_FORMATS:
        try:
            converted = try_convert_doc_to_docx(file_path, output_dir)
            if is_real_docx(converted):
                return (rel_path, "converted", str(converted.resolve()))
            else:
                return (rel_path, "corrupted", "")
        except Exception as e:
            print(f"Error converting {file_path.name}: {e}")
            return (rel_path, "corrupted", "")
    
    # Handle docx files - keep as-is
    elif ext == "docx":
        try:
            if is_real_docx(file_path):
                # Copy to output directory
                dest = output_dir / file_path.name
                if dest.exists():
                    # Handle name collision
                    base = dest.stem
                    i = 1
                    while dest.exists():
                        dest = output_dir / f"{base}_{i}.docx"
                        i += 1
                shutil.copy2(file_path, dest)
                return (rel_path, "not converted", str(dest.resolve()))
            else:
                return (rel_path, "corrupted", "")
        except Exception as e:
            print(f"Error processing docx {file_path.name}: {e}")
            return (rel_path, "corrupted", "")
    
    # Handle other file formats - not converted
    else:
        return (rel_path, "not converted", "")


def process(root: Path, output_dir: Path, report_csv: Path):
    """Process all files in root directory and generate CSV report."""
    rows = []
    root = root.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    
    # Create temporary directory for archive extraction
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        
        for file_path in root.rglob("*"):
            if file_path.is_dir():
                continue
            
            ext = file_path.suffix.lower().lstrip(".")
            
            # Skip files without extension or unsupported formats
            if ext == "" or (ext not in SUPPORTED_FORMATS and ext not in ARCHIVE_FORMATS):
                continue
            
            # Handle archive files
            if ext in ARCHIVE_FORMATS:
                print(f"Processing archive: {file_path.name}")
                archive_rows = process_archive(file_path, root, output_dir, temp_path)
                rows.extend(archive_rows)
            else:
                # Handle regular files
                print(f"Processing file: {file_path.name}")
                row = process_file(file_path, root, output_dir)
                rows.append(row)
    
    # Write CSV report
    report_csv.parent.mkdir(parents=True, exist_ok=True)
    with open(report_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["original_path", "status", "converted_path"])
        writer.writerows(rows)
    
    print(f"\nDone. Processed {len(rows)} files.")
    print(f"Output directory: {output_dir}")
    print(f"Report saved to: {report_csv}")


def main():
    parser = argparse.ArgumentParser(
        description="Prepare files for UnstructuredWordDocumentLoader: convert Word formats to docx and generate report."
    )
    parser.add_argument("root", type=Path, help="Root folder to scan")
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR, 
                       help="Folder to store converted docx files")
    parser.add_argument("--report", type=Path, default=DEFAULT_REPORT, 
                       help="CSV report path")
    args = parser.parse_args()
    
    if not args.root.exists():
        print(f"Error: Root directory does not exist: {args.root}")
        sys.exit(1)
    
    # Run processing
    process(args.root, args.output_dir, args.report)


if __name__ == "__main__":
    main()
