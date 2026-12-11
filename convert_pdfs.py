"""Convert PDFs in the assets folder to properly oriented, readable PNG images.

For each PDF page, the script detects whether the page content is upright (0 deg),
sideways (90/270 deg), or upside down (180 deg) using:
  1. Embedded text direction vectors (fast path for digital PDFs).
  2. Windows built-in OCR (Windows.Media.Ocr) across all 4 rotations with
     gibberish-resistant English readability scoring and automatic high-DPI
     re-probing for blurry/low-contrast scans.

Each page is then rendered to a crisp PNG in the upright orientation so text
can be easily read.
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import math
from pathlib import Path
import re
import subprocess
import tempfile
import time

import numpy as np
import pymupdf


# PowerShell helper that runs Windows.Media.Ocr over a batch of image paths
# and writes results directly to a UTF-8 JSON file (avoiding console codepage issues).
_PS_OCR_SCRIPT = r"""
param(
    [string]$ManifestPath,
    [string]$OutputJsonPath
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]

function Await-AsyncOp($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    try {
        $netTask.Wait(-1) | Out-Null
    } catch {
        throw $netTask.Exception.InnerException
    }
    return $netTask.Result
}

[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType = WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrResult, Windows.Media.Ocr, ContentType = WindowsRuntime] | Out-Null

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($null -eq $engine) {
    throw "Windows OCR engine is unavailable. Ensure an OCR language pack (e.g., en-US) is installed."
}

$paths = [System.IO.File]::ReadAllLines($ManifestPath, [System.Text.Encoding]::UTF8)
$results = @{}

foreach ($p in $paths) {
    if ([string]::IsNullOrWhiteSpace($p)) { continue }
    $fs = [System.IO.File]::OpenRead($p)
    try {
        $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
        $decoder = Await-AsyncOp ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ras)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await-AsyncOp ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $ocrResult = Await-AsyncOp ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @()
        foreach ($line in $ocrResult.Lines) {
            $lines += $line.Text
        }
        $results[$p] = $lines
    } finally {
        $fs.Dispose()
    }
}

$json = if ($results.Count -eq 0) { '{}' } else { $results | ConvertTo-Json -Depth 4 -Compress }
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($OutputJsonPath, $json, $utf8NoBom)
"""

# Common scanner watermarks and date stamps that may appear upright even on rotated scans.
_WATERMARK_RE = re.compile(
    r"(camscanner|scanned\s*with|\b20\d{2}[./-]\d{1,2}[./-]\d{1,2}\b)",
    re.IGNORECASE,
)

# Common English words used to boost genuine upright text over upside-down OCR noise.
_COMMON_WORDS = {
    "the", "and", "for", "with", "from", "that", "this", "are", "was", "not", "you", "all",
    "can", "had", "her", "one", "our", "out", "day", "get", "has", "him", "his", "how", "new",
    "now", "old", "see", "two", "way", "who", "its", "may", "part", "page", "date", "name",
    "total", "count", "item", "code", "area", "qty", "pcs", "pack", "form", "list", "note",
    "notes", "price", "amount", "number", "description", "summary", "report", "table",
    "document", "section", "title", "address", "phone", "email", "order", "invoice",
    "receipt", "account", "company", "store", "branch", "warehouse", "selling", "expiration",
    "barcode", "photo", "inventory", "original", "mild", "spicy", "hot", "sweet", "flavor",
    "milk", "tea", "drink", "noodle", "ramen", "soup", "sauce", "paste", "shampoo",
    "conditioner", "cream", "cheese", "chicken", "beef", "seafood", "korean", "japanese",
    "organic", "natural", "fresh", "white", "black", "green", "red", "blue", "gold",
    "small", "medium", "large", "mini", "extra", "super", "premium", "classic", "special",
    "regular", "single", "double", "multi", "cup", "bowl", "pouch", "bottle", "box", "bag",
    "jar", "of", "in", "to", "is", "by", "on", "at", "as", "or", "an", "be", "no",
}

# Map desired clockwise rotation (degrees) to numpy.rot90 k (counter-clockwise 90 deg steps).
_CW_TO_ROT90_K = {0: 0, 90: -1, 180: 2, 270: 1}

# Minimum OCR score required before rotating a page away from 0 deg.
_MIN_ROTATE_SCORE = 20.0
_MIN_ROTATE_MARGIN = 10.0
_LOW_CONFIDENCE_REPROBE_THRESHOLD = 35.0


def _is_clean_casing(token: str) -> bool:
    return token.isupper() or token.islower() or (token[0].isupper() and token[1:].islower())


def score_ocr_lines(lines: list[str]) -> float:
    """Score OCR text lines for plausible, upright English readability."""
    score = 0.0
    for line in lines:
        cleaned = _WATERMARK_RE.sub("", line).strip()
        if not cleaned:
            continue
        for raw_tok in cleaned.split():
            tok = raw_tok.strip(".,;:!?()[]{}'\"/\\|-_*~")
            if len(tok) < 2 or not tok.isascii() or not tok.isalpha():
                continue
            if not _is_clean_casing(tok):
                continue

            low = tok.lower()
            # Filter out repeated-character gibberish common in upside-down OCR (e.g., "nannanannca").
            if re.search(r"(.)\1\1", low):
                continue
            counts = Counter(low)
            top2_share = sum(c for _, c in counts.most_common(2)) / len(low)
            if len(low) >= 5 and top2_share >= 0.65:
                continue
            if len(low) >= 6 and len(counts) / len(low) < 0.45:
                continue

            vowels = sum(1 for c in low if c in "aeiouy")
            if len(low) >= 3 and vowels == 0:
                continue
            if len(low) >= 4 and not (0.15 <= vowels / len(low) <= 0.80):
                continue

            word_score = min(len(low), 10) * 1.0
            if low in _COMMON_WORDS:
                word_score *= 2.5
            score += word_score
    return score


def detect_embedded_text_rotation(page: pymupdf.Page) -> int | None:
    """Detect clockwise rotation needed for digital PDFs with embedded text.

    Returns 0, 90, 180, or 270 if sufficient non-watermark embedded text exists,
    otherwise returns None so the caller falls back to OCR-based detection.
    """
    direction_weights: dict[int, int] = {0: 0, 90: 0, 180: 0, 270: 0}
    total_chars = 0

    text_dict = page.get_text("dict")
    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            text = "".join(span.get("text", "") for span in line.get("spans", []))
            cleaned = _WATERMARK_RE.sub("", text)
            alpha_count = sum(1 for ch in cleaned if ch.isalpha())
            if alpha_count < 2:
                continue

            dx, dy = line.get("dir", (1.0, 0.0))
            angle = math.degrees(math.atan2(dy, dx))
            snapped = int(round(angle / 90.0) * 90) % 360
            cw_fix = (360 - snapped) % 360
            direction_weights[cw_fix] += alpha_count
            total_chars += alpha_count

    if total_chars < 30:
        return None
    return max(direction_weights, key=direction_weights.get)


def run_windows_ocr_batch(image_paths: list[Path], work_dir: Path) -> dict[str, list[str]]:
    """Run Windows built-in OCR on a batch of images via a single PowerShell call."""
    if not image_paths:
        return {}

    ps_script_path = work_dir / "run_ocr.ps1"
    manifest_path = work_dir / "manifest.txt"
    out_json_path = work_dir / "ocr_results.json"

    ps_script_path.write_text(_PS_OCR_SCRIPT, encoding="utf-8")
    manifest_path.write_text("\n".join(str(p) for p in image_paths), encoding="utf-8")

    proc = subprocess.run(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ps_script_path),
            str(manifest_path),
            str(out_json_path),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if proc.returncode != 0:
        err_msg = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(f"Windows OCR failed (exit code {proc.returncode}):\n{err_msg}")

    if not out_json_path.exists():
        return {}

    raw_text = out_json_path.read_text(encoding="utf-8").strip()
    raw = json.loads(raw_text) if raw_text else {}
    normalized: dict[str, list[str]] = {}
    for key, val in raw.items():
        if isinstance(val, list):
            normalized[key] = [str(item) for item in val]
        elif isinstance(val, str):
            normalized[key] = [val]
        else:
            normalized[key] = []
    return normalized


def _probe_pages_with_ocr(
    doc: pymupdf.Document,
    page_indices: list[int],
    probe_dpi: int,
    tmp_dir: Path,
    tag: str,
) -> dict[int, dict[int, float]]:
    """Render each page in `page_indices` at `probe_dpi` and OCR all 4 rotations."""
    probe_zoom = probe_dpi / 72.0
    manifest: list[Path] = []
    probe_lookup: dict[tuple[int, int], Path] = {}

    for idx in page_indices:
        page = doc[idx]
        rect = page.rect
        # Exclude the bottom 12% margin during probing to avoid scanner watermarks.
        clip = pymupdf.Rect(rect.x0, rect.y0, rect.x1, rect.y0 + rect.height * 0.88)
        base_pix = page.get_pixmap(
            matrix=pymupdf.Matrix(probe_zoom, probe_zoom),
            clip=clip,
            alpha=False,
        )
        base_arr = np.frombuffer(base_pix.samples, dtype=np.uint8).reshape(
            base_pix.height, base_pix.width, base_pix.n
        )

        for cw_rot in (0, 90, 180, 270):
            img_path = tmp_dir / f"{tag}_p{idx + 1:04d}_r{cw_rot}.jpg"
            if cw_rot == 0:
                base_pix.save(str(img_path), jpg_quality=88)
            else:
                rot_arr = np.ascontiguousarray(np.rot90(base_arr, k=_CW_TO_ROT90_K[cw_rot]))
                h, w, _ = rot_arr.shape
                rot_pix = pymupdf.Pixmap(pymupdf.csRGB, w, h, rot_arr.tobytes(), False)
                rot_pix.save(str(img_path), jpg_quality=88)
            manifest.append(img_path)
            probe_lookup[(idx, cw_rot)] = img_path

    ocr_map = run_windows_ocr_batch(manifest, tmp_dir)

    page_scores: dict[int, dict[int, float]] = {}
    for idx in page_indices:
        page_scores[idx] = {
            cw_rot: score_ocr_lines(ocr_map.get(str(probe_lookup[(idx, cw_rot)]), []))
            for cw_rot in (0, 90, 180, 270)
        }
    return page_scores


def detect_pdf_orientations(
    doc: pymupdf.Document,
    temp_parent: Path | None = None,
    probe_dpi: int = 144,
    high_probe_dpi: int = 220,
) -> list[tuple[int, str, float]]:
    """Return a list of (cw_rotation_deg, method, score) for every page in `doc`."""
    results: list[tuple[int, str, float] | None] = [None] * len(doc)
    ocr_pages: list[int] = []

    for idx, page in enumerate(doc):
        embedded_rot = detect_embedded_text_rotation(page)
        if embedded_rot is not None:
            results[idx] = (embedded_rot, "embedded-text", 1.0)
        else:
            ocr_pages.append(idx)

    if ocr_pages:
        tmp_parent_str = str(temp_parent) if temp_parent is not None else None
        with tempfile.TemporaryDirectory(prefix=".ocr_tmp_", dir=tmp_parent_str) as tmpdir:
            tmp = Path(tmpdir)
            scores_by_page = _probe_pages_with_ocr(doc, ocr_pages, probe_dpi, tmp, tag="low")

            # Re-probe blurry or low-contrast pages at a higher DPI for better OCR accuracy.
            low_conf_pages = [
                idx for idx in ocr_pages
                if max(scores_by_page[idx].values()) < _LOW_CONFIDENCE_REPROBE_THRESHOLD
            ]
            if low_conf_pages:
                hi_scores = _probe_pages_with_ocr(doc, low_conf_pages, high_probe_dpi, tmp, tag="hi")
                for idx in low_conf_pages:
                    if max(hi_scores[idx].values()) > max(scores_by_page[idx].values()):
                        scores_by_page[idx] = hi_scores[idx]

            for idx in ocr_pages:
                scores = scores_by_page[idx]
                best_rot = max(scores, key=scores.get)
                best_score = scores[best_rot]
                if best_score < _MIN_ROTATE_SCORE:
                    results[idx] = (0, "fallback", best_score)
                elif best_rot != 0 and (best_score - scores[0]) < _MIN_ROTATE_MARGIN:
                    results[idx] = (0, "fallback", best_score)
                else:
                    results[idx] = (best_rot, "ocr", best_score)

    return [r for r in results if r is not None]


def _safe_dir_name(stem: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "_", stem).strip().rstrip(".")
    return cleaned or "converted_pdf"


def convert_pdf_to_pngs(pdf_path: Path, output_dir: Path, dpi: int = 200) -> list[Path]:
    """Convert all pages of a PDF to upright PNGs in `output_dir / safe_stem`."""
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf_out_dir = output_dir / _safe_dir_name(pdf_path.stem)
    pdf_out_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    try:
        orientations = detect_pdf_orientations(doc, temp_parent=output_dir)
        zoom = dpi / 72.0
        saved_paths: list[Path] = []

        for idx, (page, (cw_rot, method, score)) in enumerate(zip(doc, orientations), start=1):
            mat = pymupdf.Matrix(zoom, zoom).prerotate(cw_rot)
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_file = pdf_out_dir / f"page_{idx:03d}.png"
            pix.save(str(out_file))
            saved_paths.append(out_file)
            print(
                f"  Page {idx:02d}/{len(doc):02d} | rotate {cw_rot:3d} deg CW "
                f"({method:13s}, score={score:5.1f}) | {pix.width}x{pix.height} -> {out_file.name}"
            )
        return saved_paths
    finally:
        doc.close()


def main() -> None:
    script_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Convert PDFs in the assets folder to properly oriented PNG images."
    )
    parser.add_argument(
        "-i", "--input",
        type=Path,
        default=script_dir / "assets",
        help="Folder containing input PDF files (default: ./assets)",
    )
    parser.add_argument(
        "-o", "--output",
        type=Path,
        default=script_dir / "output",
        help="Folder where output PNGs will be saved (default: ./output)",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=200,
        help="Output PNG resolution in DPI (default: 200)",
    )
    args = parser.parse_args()

    if not args.input.exists():
        raise FileNotFoundError(f"Input directory not found: {args.input}")

    pdf_files = sorted(args.input.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDF files found in {args.input}")
        return

    t0 = time.time()
    total_pages = 0
    failed_files: list[tuple[str, str]] = []
    print(f"Found {len(pdf_files)} PDF file(s) in {args.input}\n")

    for pdf_path in pdf_files:
        print(f"Converting: {pdf_path.name}")
        try:
            pages = convert_pdf_to_pngs(pdf_path, args.output, dpi=args.dpi)
            total_pages += len(pages)
        except Exception as exc:
            failed_files.append((pdf_path.name, str(exc)))
            print(f"  ERROR: Failed to convert {pdf_path.name}: {exc}")
        print()

    elapsed = time.time() - t0
    print(f"Done! Converted {total_pages} page(s) to PNG in {args.output} ({elapsed:.1f}s).")
    if failed_files:
        print(f"{len(failed_files)} file(s) failed:")
        for name, err in failed_files:
            print(f"  - {name}: {err}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
