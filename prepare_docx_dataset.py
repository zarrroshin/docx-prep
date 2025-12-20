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
from concurrent.futures import ThreadPoolExecutor, as_completed
from functools import lru_cache
import hashlib
from threading import Lock, Semaphore
import threading
import time

# Default paths
DEFAULT_OUTPUT_DIR = Path("output_docx")
DEFAULT_REPORT = Path("conversion_report.csv")

# Word formats to convert
WORD_FORMATS = {"doc", "DOC"}

# All supported file formats
SUPPORTED_FORMATS = {"doc", "DOC", "docx", "DOCX", "db", "pdf", "dwg", "xls"}

# Archive formats
ARCHIVE_FORMATS = {"zip", "ZIP", "rar", "RAR"}

# Global cache for soffice path (set once at startup)
_SOFFICE_PATH = None
_OUTPUT_DIR_LOCK = Lock()
_NAME_COUNTER = {}
_DOCX_CACHE = {}  # Cache for docx validation
# Semaphore to limit concurrent LibreOffice conversions (avoid overwhelming it)
_SOFFICE_SEMAPHORE = None


def get_soffice_path():
    """Get cached soffice path."""
    global _SOFFICE_PATH
    if _SOFFICE_PATH is None:
        for name in ("soffice", "libreoffice"):
            exe = shutil.which(name)
            if exe:
                _SOFFICE_PATH = exe
                return _SOFFICE_PATH
        raise RuntimeError("LibreOffice/soffice not found. Please install LibreOffice.")
    return _SOFFICE_PATH


def get_unique_output_path(output_dir: Path, filename: str, source_path: Path) -> Path:
    """Get a unique output path using hash of source path to ensure uniqueness.
    
    Always uses source_path hash to prevent collisions even with same filenames.
    """
    # Always use hash to ensure uniqueness - this prevents overwrites
    path_hash = hashlib.md5(str(source_path.resolve()).encode()).hexdigest()[:8]
    base = Path(filename).stem
    ext = Path(filename).suffix
    unique_filename = f"{base}_{path_hash}{ext}"
    dest = output_dir / unique_filename
    
    # Double-check for collision (should be extremely rare with hash)
    if dest.exists():
        # If collision, add additional hash component
        path_hash2 = hashlib.md5(str(source_path.resolve()).encode() + b"_alt").hexdigest()[:8]
        unique_filename = f"{base}_{path_hash}_{path_hash2}{ext}"
        dest = output_dir / unique_filename
    
    return dest


@lru_cache(maxsize=1000)
def is_real_docx_cached(path_str: str) -> bool:
    """Cached version of is_real_docx for better performance."""
    try:
        path = Path(path_str)
        # Quick size check first
        if not path.exists() or path.stat().st_size < 100:
            return False
        with zipfile.ZipFile(path, "r") as z:
            return any(name.startswith("word/") for name in z.namelist())
    except Exception:
        return False


def is_real_docx(path: Path) -> bool:
    """Return True if file is a valid DOCX zip containing 'word/' folder."""
    return is_real_docx_cached(str(path.resolve()))


def convert_with_soffice(src: Path, out_dir: Path, soffice_path: str, max_retries: int = 2) -> Path:
    """Convert src -> .docx using LibreOffice CLI. Returns converted Path on success.
    
    Uses semaphore to limit concurrent conversions and includes retry logic.
    """
    # Acquire semaphore to limit concurrent LibreOffice processes
    global _SOFFICE_SEMAPHORE
    if _SOFFICE_SEMAPHORE:
        _SOFFICE_SEMAPHORE.acquire()
    
    # Initialize temp_conv_dir outside try block for cleanup in finally
    temp_conv_dir = None
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        
        # Use hash-based unique name to avoid collisions - always use full path hash
        path_hash = hashlib.md5(str(src.resolve()).encode()).hexdigest()[:8]
        expected_output = out_dir / f"{src.stem}_{path_hash}.docx"
        
        # If output already exists and is valid, reuse it (skip conversion)
        if expected_output.exists():
            try:
                if is_real_docx(expected_output):
                    return expected_output
            except Exception:
                pass
        
        # Use a unique temp directory per conversion to avoid conflicts
        # Include thread ID and timestamp to ensure uniqueness
        thread_id = threading.current_thread().ident
        timestamp = int(time.time() * 1000000)  # microseconds
        temp_conv_dir = out_dir / f".temp_{os.getpid()}_{thread_id}_{timestamp}_{path_hash}"
        temp_conv_dir.mkdir(exist_ok=True)
        
        last_error = None
        for attempt in range(max_retries + 1):
            try:
                # Add increasing delay between retries to let LibreOffice recover
                if attempt > 0:
                    delay = 1.5 * attempt  # 1.5s, 3s (faster retries)
                    time.sleep(delay)
                    # Clean up any leftover temp files from previous attempt
                    try:
                        for f in temp_conv_dir.glob("*.docx"):
                            f.unlink()
                    except Exception:
                        pass
                
                cmd = [soffice_path, "--headless", "--convert-to", "docx", "--outdir", str(temp_conv_dir), str(src)]
                # Use shorter timeout - if file is too large, it will retry
                # Most files should convert in 2-3 minutes max
                proc = subprocess.run(
                    cmd, 
                    stdout=subprocess.PIPE, 
                    stderr=subprocess.PIPE, 
                    text=True, 
                    timeout=180  # 3 minutes - much shorter to avoid hanging
                )
                
                if proc.returncode != 0:
                    error_msg = proc.stderr.strip() or proc.stdout.strip()
                    # Some LibreOffice errors are recoverable
                    if any(keyword in error_msg.lower() for keyword in ["locked", "busy", "already", "in use"]):
                        if attempt < max_retries:
                            last_error = RuntimeError(f"LibreOffice busy/locked, retrying... (attempt {attempt + 1}/{max_retries + 1})")
                            continue
                    raise RuntimeError(f"soffice failed (rc={proc.returncode}): {error_msg}")
                
                # Wait a moment for file system to sync (reduced to minimum)
                time.sleep(0.1)
                
                # Find the converted file
                candidates = list(temp_conv_dir.glob("*.docx"))
                if not candidates:
                    if attempt < max_retries:
                        last_error = FileNotFoundError("no .docx produced by soffice, retrying...")
                        continue
                    raise FileNotFoundError("no .docx produced by soffice")
                
                # Prefer exact stem match
                converted = None
                for c in candidates:
                    if c.stem == src.stem:
                        converted = c
                        break
                if not converted:
                    converted = candidates[0]
                
                # Validate the converted file
                if not is_real_docx(converted):
                    if attempt < max_retries:
                        last_error = RuntimeError("Converted file is not valid docx, retrying...")
                        try:
                            converted.unlink()
                        except Exception:
                            pass
                        continue
                    raise RuntimeError("Converted file is not a valid docx")
                
                # Move to final location atomically
                if converted != expected_output:
                    if expected_output.exists():
                        expected_output.unlink()
                    shutil.move(str(converted), str(expected_output))
                
                return expected_output
                
            except subprocess.TimeoutExpired as e:
                # Kill any hanging LibreOffice processes for this file
                try:
                    # Try to kill any soffice processes that might be hanging
                    subprocess.run(["pkill", "-f", f"soffice.*{src.name}"], 
                                 stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=5)
                except Exception:
                    pass
                if attempt < max_retries:
                    last_error = TimeoutError(f"Conversion timeout (attempt {attempt + 1}/{max_retries + 1})")
                    continue
                raise TimeoutError("Conversion timeout after retries") from e
            except Exception as e:
                if attempt < max_retries:
                    last_error = e
                    continue
                raise
        
        # If we get here, all retries failed
        if last_error:
            raise last_error
        raise RuntimeError("Conversion failed after retries")
        
    finally:
        # Release semaphore
        if _SOFFICE_SEMAPHORE:
            _SOFFICE_SEMAPHORE.release()
        
        # Cleanup temp directory
        try:
            if temp_conv_dir and temp_conv_dir.exists():
                shutil.rmtree(temp_conv_dir, ignore_errors=True)
        except Exception:
            pass


def try_convert_doc_to_docx(src: Path, out_dir: Path, soffice_path: str) -> Path:
    """Try to convert .doc/.DOC file to .docx using LibreOffice."""
    return convert_with_soffice(src, out_dir, soffice_path)


def extract_zip(archive_path: Path, extract_dir: Path) -> list[Path]:
    """Extract zip file and return list of extracted file paths."""
    extract_dir.mkdir(parents=True, exist_ok=True)
    extracted_files = []
    with zipfile.ZipFile(archive_path, "r") as z:
        # Extract and collect file paths in one pass
        for member in z.namelist():
            z.extract(member, extract_dir)
            file_path = extract_dir / member
            if file_path.is_file():
                extracted_files.append(file_path)
    return extracted_files


def extract_rar(archive_path: Path, extract_dir: Path) -> list[Path]:
    """Extract rar file using unrar command and return list of extracted file paths."""
    extract_dir.mkdir(parents=True, exist_ok=True)
    unrar_cmd = shutil.which("unrar") or shutil.which("rar")
    if not unrar_cmd:
        raise RuntimeError("unrar or rar command not found. Please install unrar.")
    
    cmd = [unrar_cmd, "x", "-y", str(archive_path), str(extract_dir)]
    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=300)
    if proc.returncode != 0:
        raise RuntimeError(f"unrar failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")
    
    return [f for f in extract_dir.rglob("*") if f.is_file()]


def process_single_file(file_path: Path, root: Path, output_dir: Path, soffice_path: str):
    """Process a single file. Designed for parallel execution."""
    rel_path = str(file_path.relative_to(root))
    ext = file_path.suffix.lower().lstrip(".")
    
    # Quick check if file is corrupted (fast path)
    try:
        if not file_path.exists():
            return (rel_path, "corrupted", "")
        stat = file_path.stat()
        if stat.st_size == 0:
            return (rel_path, "corrupted", "")
        # Skip very large files (>100MB) as they might hang LibreOffice
        if stat.st_size > 100 * 1024 * 1024:  # 100MB
            print(f"Warning: {file_path.name} is very large ({stat.st_size / 1024 / 1024:.1f}MB), might take long...")
    except (OSError, PermissionError) as e:
        return (rel_path, "corrupted", "")
    
    # Handle Word formats that need conversion
    if ext in WORD_FORMATS:
        try:
            # Print which file is being converted for better visibility
            print(f"Converting: {file_path.name}")
            converted = try_convert_doc_to_docx(file_path, output_dir, soffice_path)
            if is_real_docx(converted):
                print(f"✓ Converted: {file_path.name}")
                return (rel_path, "converted", str(converted.resolve()))
            else:
                # File converted but validation failed - mark as corrupted
                print(f"✗ Invalid conversion: {file_path.name}")
                return (rel_path, "corrupted", "")
        except (TimeoutError, subprocess.TimeoutExpired) as e:
            # Timeout errors - file might be too large or LibreOffice is overloaded
            # This is a conversion failure, not necessarily file corruption
            return (rel_path, "corrupted", "")
        except RuntimeError as e:
            error_str = str(e).lower()
            # Check if it's a LibreOffice conflict (busy/locked) vs actual file error
            if any(keyword in error_str for keyword in ["busy", "locked", "in use", "already"]):
                # LibreOffice conflict - conversion failure, not file corruption
                return (rel_path, "corrupted", "")
            # Other runtime errors might indicate file issues
            return (rel_path, "corrupted", "")
        except Exception as e:
            # Other exceptions - could be file corruption or system issues
            return (rel_path, "corrupted", "")
    
    # Handle docx files - keep as-is
    elif ext == "docx":
        try:
            if is_real_docx(file_path):
                dest = get_unique_output_path(output_dir, file_path.name, source_path=file_path)
                # Only copy if destination doesn't exist or is different (skip if same)
                if not dest.exists():
                    shutil.copy2(file_path, dest)
                elif dest.stat().st_size != stat.st_size or dest.stat().st_mtime < stat.st_mtime:
                    shutil.copy2(file_path, dest)
                return (rel_path, "not converted", str(dest.resolve()))
            else:
                return (rel_path, "corrupted", "")
        except Exception:
            return (rel_path, "corrupted", "")
    
    # Handle other file formats - not converted
    else:
        return (rel_path, "not converted", "")


def process_archive_file(extracted_file: Path, archive_rel_path: str, extract_dir: Path, output_dir: Path, soffice_path: str):
    """Process a single file from an archive. Designed for parallel execution."""
    file_ext = extracted_file.suffix.lower().lstrip(".")
    rel_path = f"{archive_rel_path}/{extracted_file.relative_to(extract_dir)}"
    
    # Quick size check
    try:
        if not extracted_file.exists() or extracted_file.stat().st_size == 0:
            return (rel_path, "corrupted", "")
    except Exception:
        return (rel_path, "corrupted", "")
    
    # Process based on file type
    if file_ext in WORD_FORMATS:
        try:
            converted = try_convert_doc_to_docx(extracted_file, output_dir, soffice_path)
            if is_real_docx(converted):
                return (rel_path, "converted", str(converted.resolve()))
            else:
                return (rel_path, "corrupted", "")
        except (TimeoutError, subprocess.TimeoutExpired):
            return (rel_path, "corrupted", "")
        except RuntimeError as e:
            error_str = str(e).lower()
            if any(keyword in error_str for keyword in ["busy", "locked", "in use", "already"]):
                return (rel_path, "corrupted", "")
            return (rel_path, "corrupted", "")
        except Exception as e:
            return (rel_path, "corrupted", "")
    elif file_ext == "docx":
        try:
            if is_real_docx(extracted_file):
                dest = get_unique_output_path(output_dir, extracted_file.name, source_path=extracted_file)
                # Only copy if needed
                if not dest.exists():
                    shutil.copy2(extracted_file, dest)
                return (rel_path, "not converted", str(dest.resolve()))
            else:
                return (rel_path, "corrupted", "")
        except Exception:
            return (rel_path, "corrupted", "")
    else:
        return (rel_path, "not converted", "")


def process_archive(archive_path: Path, root: Path, output_dir: Path, temp_dir: Path, soffice_path: str, max_workers: int = 4) -> list[tuple[str, str, str]]:
    """Process archive file (zip/rar) and return list of (original_path, status, converted_path) tuples."""
    rows = []
    ext = archive_path.suffix.lower().lstrip(".")
    archive_rel_path = str(archive_path.relative_to(root))
    
    # Create temporary extraction directory
    extract_dir = temp_dir / f"extract_{archive_path.stem}_{hashlib.md5(str(archive_path).encode()).hexdigest()[:8]}"
    
    try:
        # Extract archive
        if ext == "zip":
            extracted_files = extract_zip(archive_path, extract_dir)
        elif ext == "rar":
            extracted_files = extract_rar(archive_path, extract_dir)
        else:
            return [(archive_rel_path, "corrupted", "")]
        
        if not extracted_files:
            return [(archive_rel_path, "corrupted", "")]
        
        # Process files in parallel
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {executor.submit(process_archive_file, f, archive_rel_path, extract_dir, output_dir, soffice_path): f 
                      for f in extracted_files}
            for future in as_completed(futures):
                try:
                    rows.append(future.result())
                except Exception as e:
                    print(f"Error processing file from archive: {e}")
                    rows.append((archive_rel_path, "corrupted", ""))
        
    except Exception as e:
        print(f"Error processing archive {archive_path.name}: {e}")
        return [(archive_rel_path, "corrupted", "")]
    finally:
        # Cleanup extraction directory
        try:
            if extract_dir.exists():
                shutil.rmtree(extract_dir)
        except Exception:
            pass
    
    return rows


def process(root: Path, output_dir: Path, report_csv: Path, max_workers: int = None):
    """Process all files in root directory and generate CSV report."""
    rows = []
    root = root.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    
    # Get soffice path once
    try:
        soffice_path = get_soffice_path()
    except RuntimeError as e:
        print(f"Error: {e}")
        sys.exit(1)
    
    # Determine optimal worker count
    if max_workers is None:
        # Balance between parallelism and LibreOffice stability
        # More workers = better for non-conversion tasks, but we limit actual conversions
        # Reduce workers since we're limiting concurrent conversions anyway
        max_workers = min(os.cpu_count() or 4, 4)  # Reduced to 4 to match semaphore better
    
    # Initialize semaphore to limit concurrent LibreOffice conversions
    # Reduce to 2 to prevent LibreOffice from getting overwhelmed and hanging
    # Too many concurrent conversions cause LibreOffice to hang or become unresponsive
    global _SOFFICE_SEMAPHORE
    _SOFFICE_SEMAPHORE = Semaphore(2)  # Reduced to 2 to prevent hangs
    
    # Collect all files first (optimized - use os.walk for better performance on large dirs)
    print("Scanning files...")
    start_scan = time.time()
    
    files_to_process = []
    archives_to_process = []
    
    # Use os.walk for better performance on large directories
    for dirpath, dirnames, filenames in os.walk(root):
        dir_path = Path(dirpath)
        for filename in filenames:
            file_path = dir_path / filename
            ext = file_path.suffix.lower().lstrip(".")
            
            # Skip files without extension or unsupported formats
            if ext == "" or (ext not in SUPPORTED_FORMATS and ext not in ARCHIVE_FORMATS):
                continue
            
            if ext in ARCHIVE_FORMATS:
                archives_to_process.append(file_path)
            else:
                files_to_process.append(file_path)
    
    scan_time = time.time() - start_scan
    print(f"Found {len(files_to_process)} files and {len(archives_to_process)} archives in {scan_time:.1f}s.")
    
    # Create temporary directory for archive extraction
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        
        # Process regular files in parallel
        if files_to_process:
            print(f"Processing {len(files_to_process)} files with {max_workers} workers...")
            start_time = time.time()
            
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = {executor.submit(process_single_file, f, root, output_dir, soffice_path): f 
                          for f in files_to_process}
                completed = 0
                last_print = 0
                for future in as_completed(futures):
                    completed += 1
                    # Print progress more frequently for better feedback
                    should_print = (completed % max(5, len(files_to_process) // 20) == 0) or \
                                  (completed - last_print >= 50) or \
                                  (completed == len(files_to_process))
                    
                    if should_print:
                        elapsed = time.time() - start_time
                        rate = completed / elapsed if elapsed > 0 else 0
                        remaining = len(files_to_process) - completed
                        eta = remaining / rate if rate > 0 else 0
                        print(f"Processed {completed}/{len(files_to_process)} files "
                              f"({rate:.1f} files/sec, ~{eta:.0f}s remaining)...")
                        last_print = completed
                    
                    try:
                        rows.append(future.result())
                    except Exception as e:
                        file_path = futures[future]
                        rows.append((str(file_path.relative_to(root)), "corrupted", ""))
        
        # Process archives (sequentially to avoid conflicts, but files inside in parallel)
        if archives_to_process:
            print(f"Processing {len(archives_to_process)} archives...")
            for i, archive_path in enumerate(archives_to_process, 1):
                print(f"Processing archive {i}/{len(archives_to_process)}: {archive_path.name}")
                archive_rows = process_archive(archive_path, root, output_dir, temp_path, soffice_path, max_workers)
                rows.extend(archive_rows)
    
    # Write CSV report
    print("Writing report...")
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
    parser.add_argument("--workers", type=int, default=None,
                       help="Number of parallel workers (default: auto-detect)")
    args = parser.parse_args()
    
    if not args.root.exists():
        print(f"Error: Root directory does not exist: {args.root}")
        sys.exit(1)
    
    # Run processing
    process(args.root, args.output_dir, args.report, max_workers=args.workers)


if __name__ == "__main__":
    main()
