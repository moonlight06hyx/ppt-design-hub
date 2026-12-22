#!/usr/bin/env python3
"""Cross-platform PPTX/PDF preview renderer with incremental page support."""

from __future__ import annotations

import argparse
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Set


def _find_soffice() -> Optional[str]:
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    for win_path in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if Path(win_path).exists():
            return win_path
    return None


def _parse_pages(spec: Optional[str], total: Optional[int] = None) -> Optional[List[int]]:
    if not spec:
        return None
    pages: Set[int] = set()
    for part in spec.split(","):
        token = part.strip()
        if not token:
            continue
        if "-" in token:
            bits = token.split("-", 1)
            if not all(bit.strip().isdigit() for bit in bits):
                raise ValueError(f"Invalid page range: {token}")
            start, end = (int(bit) for bit in bits)
            if start > end:
                raise ValueError(f"Invalid descending page range: {token}")
            pages.update(range(start, end + 1))
        elif token.isdigit():
            pages.add(int(token))
        else:
            raise ValueError(f"Invalid page number: {token}")
    if not pages or min(pages) < 1:
        raise ValueError("Pages must be positive integers")
    if total is not None and max(pages) > total:
        raise ValueError(f"Requested page {max(pages)} exceeds PDF page count {total}")
    return sorted(pages)


def _powerpoint_com_worker(pptx_path: str, pdf_path: str) -> int:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    ppt_app = None
    pres = None
    had_existing_presentations = False
    try:
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            had_existing_presentations = ppt_app.Presentations.Count > 0
        except Exception:
            had_existing_presentations = False
        pres = ppt_app.Presentations.Open(pptx_path, ReadOnly=True, Untitled=False, WithWindow=False)
        pres.SaveAs(pdf_path, 32)
        return 0 if Path(pdf_path).exists() else 1
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt_app is not None and not had_existing_presentations:
            try:
                if ppt_app.Presentations.Count == 0:
                    ppt_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _convert_pptx_to_pdf_powerpoint_com(pptx_path: Path, pdf_path: Path) -> Path:
    cmd = [sys.executable, str(Path(__file__).resolve()), "--_com-worker", str(pptx_path.resolve()), str(pdf_path.resolve())]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    except subprocess.TimeoutExpired as exc:
        raise TimeoutError("PowerPoint COM conversion timed out after 60 seconds") from exc
    if proc.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(f"PowerPoint COM conversion failed: {proc.stderr or proc.stdout}")
    return pdf_path


def _convert_with_soffice(pptx_path: Path, pdf_path: Path, out_dir: Path) -> Path:
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice executable not found")
    with tempfile.TemporaryDirectory(prefix="soffice-", dir=str(out_dir)) as profile_dir:
        user_profile = Path(profile_dir).as_uri()
        cmd = [soffice, f"-env:UserInstallation={user_profile}", "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        except subprocess.TimeoutExpired as exc:
            raise TimeoutError("LibreOffice conversion timed out after 60 seconds") from exc
    if proc.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {proc.stderr or proc.stdout}")
    if not pdf_path.exists():
        raise RuntimeError(f"Expected PDF not generated: {pdf_path}")
    return pdf_path


def _pdf_page_count(pdf_path: Path) -> Optional[int]:
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        with fitz.open(str(pdf_path)) as doc:
            return len(doc)
    except Exception:
        try:
            import pypdfium2 as pdfium  # type: ignore
            return len(pdfium.PdfDocument(str(pdf_path)))
        except Exception:
            return None


def _convert_pptx_to_pdf(pptx_path: Path, out_dir: Path) -> Path:
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    if sys.platform == "win32":
        try:
            return _convert_pptx_to_pdf_powerpoint_com(pptx_path, pdf_path)
        except (ImportError, RuntimeError, TimeoutError) as exc:
            print(f"[INFO] PowerPoint COM conversion failed ({exc}). Falling back to LibreOffice.", file=sys.stderr)
    try:
        return _convert_with_soffice(pptx_path, pdf_path, out_dir)
    except (RuntimeError, TimeoutError):
        raise RuntimeError("LibreOffice and PowerPoint COM conversion are unavailable or failed")


def _png_page_number(path: Path) -> Optional[int]:
    suffix = path.stem[6:] if path.stem.startswith("slide-") else ""
    return int(suffix) if suffix.isdigit() else None


def _clean_sheet_outputs(out_dir: Path) -> None:
    for pattern in ("contact_sheet*.png", "patch_sheet*.png"):
        for old in out_dir.glob(pattern):
            try:
                old.unlink()
            except OSError:
                pass


def _normalise_png_names(pngs: Iterable[Path], total: Optional[int] = None) -> List[Path]:
    paths = list(pngs)
    numbers = [(p, _png_page_number(p)) for p in paths]
    width = max(3, len(str(total or max((n or 0 for _, n in numbers), default=0))))
    result: List[Path] = []
    for old, number in numbers:
        if number is None:
            continue
        new = old.with_name(f"slide-{number:0{width}d}.png")
        if old != new:
            try:
                if new.exists():
                    new.unlink()
                old.replace(new)
            except OSError:
                continue
        result.append(new)
    return sorted(result, key=lambda p: _png_page_number(p) or 0)


def _render_pdf_to_pngs(pdf_path: Path, out_dir: Path, dpi: int = 150, pages: Optional[Sequence[int]] = None) -> List[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    requested = sorted(set(pages)) if pages else None
    total = _pdf_page_count(pdf_path)
    for old in out_dir.glob("slide-*.png"):
        number = _png_page_number(old)
        if total is not None and number is not None and number > total:
            try:
                old.unlink()
            except OSError:
                pass
            continue
        if requested and number not in requested:
            continue
        try:
            old.unlink()
        except OSError:
            pass
    rendered: List[Path] = []
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        if requested:
            # Render into an isolated directory so pdftoppm never overwrites
            # or removes unchanged pages already present in out_dir.
            with tempfile.TemporaryDirectory(prefix="pdftoppm-", dir=str(out_dir)) as render_dir:
                temp_dir = Path(render_dir)
                cmd = [pdftoppm, "-png", "-r", str(dpi), "-f", str(min(requested)), "-l", str(max(requested)), str(pdf_path), str(temp_dir / "slide")]
                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
                if proc.returncode == 0:
                    temp_pngs = sorted((p for p in temp_dir.glob("slide-*.png") if _png_page_number(p) is not None), key=lambda p: _png_page_number(p) or 0)
                    width = max(3, len(str(total or max(requested))))
                    for source in temp_pngs:
                        number = _png_page_number(source)
                        if number not in requested:
                            continue
                        target = out_dir / f"slide-{number:0{width}d}.png"
                        if target.exists():
                            target.unlink()
                        source.replace(target)
                        rendered.append(target)
                    if rendered:
                        return sorted(rendered, key=lambda p: _png_page_number(p) or 0)
        else:
            cmd = [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(out_dir / "slide")]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            if proc.returncode == 0:
                rendered = sorted((p for p in out_dir.glob("slide-*.png") if _png_page_number(p) is not None), key=lambda p: _png_page_number(p) or 0)
                if rendered:
                    return _normalise_png_names(rendered, total)
    try:
        import pypdfium2 as pdfium  # type: ignore
        pdf = pdfium.PdfDocument(str(pdf_path))
        selected = requested or list(range(1, len(pdf) + 1))
        for number in selected:
            output = out_dir / f"slide-{number:03d}.png"
            pdf[number - 1].render(scale=dpi / 72.0).to_pil().save(output)
            rendered.append(output)
        return _normalise_png_names(rendered, len(pdf))
    except ImportError:
        pass
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        with fitz.open(str(pdf_path)) as doc:
            selected = requested or list(range(1, len(doc) + 1))
            for number in selected:
                output = out_dir / f"slide-{number:03d}.png"
                doc[number - 1].get_pixmap(dpi=dpi).save(str(output))
                rendered.append(output)
            return _normalise_png_names(rendered, len(doc))
    except ImportError as exc:
        raise RuntimeError("No PDF renderer available. Install poppler (pdftoppm), pypdfium2, or PyMuPDF.") from exc


def _make_contact_sheet(pngs: List[Path], out_path: Path, cols: int = 3, thumb_w: int = 640) -> Optional[Path]:
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        return None
    if not pngs:
        return None
    thumbs, labels = [], []
    for path in pngs:
        with Image.open(path) as opened:
            im = opened.convert("RGB")
        ratio = thumb_w / im.width
        thumbs.append(im.resize((thumb_w, int(im.height * ratio)), Image.Resampling.LANCZOS))
        labels.append(_png_page_number(path) or len(labels) + 1)
    thumb_h = max(t.height for t in thumbs)
    pad, header_h = 24, 28
    rows = math.ceil(len(thumbs) / cols)
    sheet = Image.new("RGB", (cols * thumb_w + (cols + 1) * pad, rows * (thumb_h + header_h) + (rows + 1) * pad), (244, 246, 248))
    draw = ImageDraw.Draw(sheet)
    for idx, im in enumerate(thumbs):
        row, col = divmod(idx, cols)
        x = pad + col * (thumb_w + pad)
        y = pad + row * (thumb_h + header_h + pad)
        draw.text((x + 4, y + 4), f"Slide {labels[idx]:02d}", fill=(30, 34, 38))
        sheet.paste(im, (x, y + header_h))
        draw.rectangle([x, y + header_h, x + im.width, y + header_h + im.height], outline=(205, 210, 216), width=2)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path)
    return out_path


def _make_sheets(pngs: List[Path], out_dir: Path, max_slides: int, prefix: str) -> List[Path]:
    chunks = [pngs[i:i + max_slides] for i in range(0, len(pngs), max_slides)]
    outputs: List[Path] = []
    for index, chunk in enumerate(chunks, start=1):
        name = f"{prefix}.png" if len(chunks) == 1 else f"{prefix}_{index}.png"
        result = _make_contact_sheet(chunk, out_dir / name)
        if result:
            outputs.append(result)
    return outputs


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX/PDF slides to PNGs and adaptive contact sheets.")
    parser.add_argument("pptx", type=Path, help="Path to .pptx or .pdf file")
    parser.add_argument("--out", type=Path, default=Path("preview"))
    parser.add_argument("--dpi", type=int, default=150)
    parser.add_argument("--pages", help="Pages to render, for example 2,5-6")
    parser.add_argument("--sheet-max-slides", type=int, default=9)
    parser.add_argument("--_com-worker", nargs=2, metavar=("PPTX", "PDF"), help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args._com_worker:
        return _powerpoint_com_worker(*args._com_worker)
    if not args.pptx.exists():
        print(f"[ERROR] File not found: {args.pptx}", file=sys.stderr)
        return 2
    if args.sheet_max_slides < 1:
        print("[ERROR] --sheet-max-slides must be >= 1", file=sys.stderr)
        return 2
    args.out.mkdir(parents=True, exist_ok=True)
    pdf_path = args.pptx if args.pptx.suffix.lower() == ".pdf" else _convert_pptx_to_pdf(args.pptx, args.out)
    try:
        pages = _parse_pages(args.pages, _pdf_page_count(pdf_path))
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    _clean_sheet_outputs(args.out)
    selected_pngs = _render_pdf_to_pngs(pdf_path, args.out, dpi=args.dpi, pages=pages)
    all_pngs = sorted((p for p in args.out.glob("slide-*.png") if _png_page_number(p) is not None), key=lambda p: _png_page_number(p) or 0)
    _make_sheets(all_pngs if pages else selected_pngs, args.out, args.sheet_max_slides, "contact_sheet")
    if pages:
        _make_sheets(selected_pngs, args.out, args.sheet_max_slides, "patch_sheet")
    print(f"Rendered {len(selected_pngs)} slide PNG(s) in {args.out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
