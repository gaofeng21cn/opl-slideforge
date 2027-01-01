#!/usr/bin/env python3
import argparse
from contextlib import ExitStack, contextmanager
import fcntl
from io import BytesIO
import json
import os
import re
import shutil
import sys
import tempfile
import uuid
from pathlib import Path
from typing import Iterator

from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from .image_export_manifest import load_pages, pages_from_images, SLIDE_SIZE
from .image_export_readback import readback_pdf, readback_pptx, scan_qr


def fail(message: str) -> None:
    print(message, file=sys.stderr)
    raise SystemExit(1)


def _atomic_write_via_temp(target: Path, writer_fn) -> None:
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f'.{target.name}.tmp-',
        suffix=target.suffix,
        dir=str(target.parent),
    )
    tmp_path = Path(tmp_name)
    try:
        os.close(fd)
        writer_fn(tmp_path)
        with tmp_path.open('rb+') as handle:
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_path, target)
    except BaseException:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass
        raise


def _sync_directory(directory: Path) -> None:
    try:
        dir_fd = os.open(str(directory), os.O_RDONLY)
    except OSError:
        return
    try:
        os.fsync(dir_fd)
    except OSError:
        pass
    finally:
        os.close(dir_fd)


@contextmanager
def _exclusive_export_lock(targets: list[Path]) -> Iterator[None]:
    lock_paths = sorted({t.parent / f".{t.name}.export.lock" for t in targets}, key=lambda p: str(p))
    with ExitStack() as stack:
        for lp in lock_paths:
            lp.parent.mkdir(parents=True, exist_ok=True)
            fd = os.open(str(lp), os.O_CREAT | os.O_RDWR, 0o600)
            stack.callback(os.close, fd)
            fcntl.flock(fd, fcntl.LOCK_EX)
            stack.callback(fcntl.flock, fd, fcntl.LOCK_UN)
        yield


def _create_backup(dest: Path, backup_dir: Path) -> Path:
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup_path = backup_dir / f"old-{uuid.uuid4().hex}-{dest.name}"
    try:
        os.link(dest, backup_path)
    except OSError:
        shutil.copy2(dest, backup_path)
        with backup_path.open("rb+") as handle:
            handle.flush()
            os.fsync(handle.fileno())
    return backup_path


def _commit_artifact_pairs_atomic(pairs: list[tuple[Path, Path]]) -> None:
    """Commit one or more (staged, target) files atomically with rollback journal and cross-dir support."""
    targets = [dest for _, dest in pairs]
    pending_journal = targets[0].parent / f".{targets[0].stem}.export.pending.json"
    with _exclusive_export_lock(targets):
        # Recover any interrupted prior commit before staging a new delivery.
        if pending_journal.is_file():
            try:
                old_doc = json.loads(pending_journal.read_text(encoding="utf-8"))
                for entry in old_doc.get("entries", []):
                    dest = Path(entry["dest"])
                    backup = Path(entry["backup"]) if entry.get("backup") else None
                    new_tag = Path(entry["new_marker"]) if entry.get("new_marker") else None
                    if new_tag and new_tag.exists() and dest.exists():
                        try:
                            if not dest.samefile(new_tag):
                                continue
                        except OSError:
                            continue
                    if backup and backup.exists():
                        os.replace(backup, dest)
                    elif entry.get("existed") is False and new_tag and new_tag.exists() and dest.exists():
                        dest.unlink(missing_ok=True)
                    if new_tag:
                        new_tag.unlink(missing_ok=True)
                for bdir in {Path(e["backup_dir"]) for e in old_doc.get("entries", []) if e.get("backup_dir")}:
                    shutil.rmtree(bdir, ignore_errors=True)
            finally:
                pending_journal.unlink(missing_ok=True)
                _sync_directory(pending_journal.parent)

        backup_dirs: list[Path] = []
        journal_entries: list[dict[str, object]] = []
        replaced: list[tuple[Path, Path | None, bool, Path | None]] = []
        try:
            for staged, dest in pairs:
                with staged.open("rb") as handle:
                    os.fsync(handle.fileno())
                bdir = dest.parent / f".{dest.name}.rollback-{uuid.uuid4().hex[:8]}"
                bdir.mkdir(parents=True, exist_ok=True)
                backup_dirs.append(bdir)
                new_marker: Path | None = None
                try:
                    marker_cand = bdir / f"new-{dest.name}"
                    os.link(staged, marker_cand)
                    new_marker = marker_cand
                except OSError:
                    new_marker = None
                existed = dest.exists()
                backup_path = _create_backup(dest, bdir) if existed else None
                _sync_directory(bdir)
                journal_entries.append({
                    "dest": str(dest),
                    "backup": str(backup_path) if backup_path else None,
                    "new_marker": str(new_marker) if new_marker else None,
                    "backup_dir": str(bdir),
                    "existed": existed,
                })
            tmp_journal = pending_journal.with_name(f".{pending_journal.name}.tmp-{os.getpid()}")
            tmp_journal.write_text(json.dumps({"entries": journal_entries}), encoding="utf-8")
            with tmp_journal.open("rb+") as handle:
                handle.flush()
                os.fsync(handle.fileno())
            os.replace(tmp_journal, pending_journal)
            _sync_directory(pending_journal.parent)

            for (staged, dest), entry in zip(pairs, journal_entries):
                os.replace(staged, dest)
                replaced.append((
                    dest,
                    Path(entry["backup"]) if entry["backup"] else None,
                    bool(entry["existed"]),
                    Path(entry["new_marker"]) if entry["new_marker"] else None,
                ))
            for dest in targets:
                _sync_directory(dest.parent)
        except BaseException:
            for dest, backup_path, existed, new_marker in reversed(replaced):
                try:
                    if new_marker and new_marker.exists() and dest.exists():
                        if not dest.samefile(new_marker):
                            continue
                    if backup_path and backup_path.exists():
                        os.replace(backup_path, dest)
                    elif not existed:
                        dest.unlink(missing_ok=True)
                    _sync_directory(dest.parent)
                except OSError:
                    pass
            pending_journal.unlink(missing_ok=True)
            for bdir in backup_dirs:
                shutil.rmtree(bdir, ignore_errors=True)
            _sync_directory(pending_journal.parent)
            raise
        else:
            pending_journal.unlink(missing_ok=True)
            for bdir in backup_dirs:
                shutil.rmtree(bdir, ignore_errors=True)
            _sync_directory(pending_journal.parent)


def _stage_temp_artifact(target: Path) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f'.{target.name}.stage-',
        suffix=target.suffix,
        dir=str(target.parent),
    )
    os.close(fd)
    return Path(tmp_name)


def list_screenshots(screenshots_dir: Path):
    def natural_key(path):
        return [int(token) if token.isdigit() else token for token in re.split(r'(\d+)', path.name)]
    files = sorted((path for path in screenshots_dir.glob('*.png') if path.is_file()), key=natural_key)
    if not files:
        fail(f'No PNG screenshots found in {screenshots_dir}')
    return files


def build_pptx(images, output_pptx: Path):
    pages = images if images and isinstance(images[0], dict) else pages_from_images(images)
    prs = Presentation()
    prs.slide_width = Inches(16)
    prs.slide_height = Inches(9)
    for page in pages:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        shape = slide.shapes.add_picture(str(page['path']), 0, 0, width=prs.slide_width, height=prs.slide_height)
        shape.name = f"rca-page:{page['slide_id']}"
        for asset in page['overlays']:
            shape = slide.shapes.add_picture(str(asset['path']), *asset['geometry'])
            shape.name = f"rca-asset:{asset['asset_id']}"
            shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom = asset['crop_ltrb']
        if page['notes']:
            slide.notes_slide.notes_text_frame.text = page['notes']
    _atomic_write_via_temp(Path(output_pptx), lambda tmp_path: prs.save(str(tmp_path)))


def compose_page(page):
    with Image.open(page['path']) as source:
        canvas = Image.new('RGB', source.size, 'white')
        rgba = source.convert('RGBA')
        canvas.paste(rgba, (0, 0), rgba)
        rgba.close()
    for asset in page['overlays']:
        with Image.open(asset['path']) as source:
            left, top, right, bottom = asset['crop_ltrb']
            rgba = source.convert('RGBA')
            cropped = rgba.crop((round(left * source.width), round(top * source.height),
                                 round((1-right) * source.width), round((1-bottom) * source.height)))
            rgba.close()
            x, y, width, height = asset['geometry']
            sw, sh = SLIDE_SIZE
            box = (round(x / sw * canvas.width), round(y / sh * canvas.height))
            size = (max(1, round(width / sw * canvas.width)), max(1, round(height / sh * canvas.height)))
            layer = cropped.resize(size, Image.Resampling.LANCZOS)
            canvas.paste(layer, box, layer)
            layer.close()
            cropped.close()
    return canvas


def build_pdf(images, output_pdf: Path):
    from pypdf import PdfReader, PdfWriter

    pages = images if images and isinstance(images[0], dict) else pages_from_images(images)
    writer = PdfWriter()
    for page in pages:
        canvas = compose_page(page)
        # The PDF is a raster delivery; the PPTX retains original independent assets.
        with BytesIO() as buffer:
            canvas.save(buffer, format='PDF', resolution=canvas.width / 16, quality=100, subsampling=0)
            pdf_page = writer.add_page(PdfReader(buffer).pages[0])
            # Image tools can return near-16:9 integer dimensions. Match the PPTX
            # frame exactly without reencoding or resizing the original asset.
            pdf_page.scale_to(1152, 648)
        canvas.close()

    def _write_pdf(tmp_path: Path) -> None:
        with tmp_path.open('wb') as handle:
            writer.write(handle)

    _atomic_write_via_temp(Path(output_pdf), _write_pdf)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description='Export ppt_deck screenshots into PPTX/PDF artifacts.')
    inputs = parser.add_mutually_exclusive_group(required=True)
    inputs.add_argument('--page-manifest', type=Path, help='Explicit ordered pages, notes and verified layers')
    inputs.add_argument('--screenshots-dir', help='Legacy directory input; prefer --page-manifest')
    parser.add_argument('--asset-root', type=Path)
    parser.add_argument('--expected-slide-count', type=int)
    parser.add_argument('--allow-stale-review-binding', action='store_true',
                        help='Allow non-matching review_binding composition_sha256 during diagnostic readback')
    parser.add_argument('--output-pptx', required=True)
    parser.add_argument('--output-pdf')
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    staged_pptx = None
    staged_pdf = None
    try:
        if args.page_manifest:
            manifest = json.loads(args.page_manifest.read_text())
            pages = load_pages(
                manifest,
                args.asset_root or args.page_manifest.resolve().parent,
                require_matching_review_binding=not args.allow_stale_review_binding,
            )
        else:
            if args.asset_root:
                raise ValueError('--asset-root requires --page-manifest')
            pages = pages_from_images(list_screenshots(Path(args.screenshots_dir).resolve()))
        if args.expected_slide_count is not None and len(pages) != args.expected_slide_count:
            raise ValueError('Expected page count mismatch')
        output_pptx = Path(args.output_pptx).resolve()
        output_pdf = Path(args.output_pdf).resolve() if args.output_pdf else None
        inputs = {asset['path'] for page in pages for asset in [page, *page['overlays']]}
        if args.page_manifest:
            inputs.add(args.page_manifest.resolve())
        if output_pptx in inputs or output_pdf in inputs or output_pdf == output_pptx:
            raise ValueError('Output paths must be distinct from inputs and each other')

        staged_pptx = _stage_temp_artifact(output_pptx)
        build_pptx(pages, staged_pptx)
        package_readback = readback_pptx(staged_pptx, pages)
        package_readback['qr_checks'] = []
        for page in pages:
            if any(a['kind'] == 'qr' for a in page['overlays']):
                with compose_page(page) as composite:
                    package_readback['qr_checks'].extend(scan_qr(composite, page))
        package_readback['qr_check_surface'] = 'composed recipe with package-verified media and geometry'

        pdf_readback = None
        if output_pdf:
            staged_pdf = _stage_temp_artifact(output_pdf)
            build_pdf(pages, staged_pdf)
            pdf_readback = readback_pdf(staged_pdf, len(pages), pages)

        pairs = [(staged_pptx, output_pptx)]
        if output_pdf and staged_pdf is not None:
            pairs.append((staged_pdf, output_pdf))
        _commit_artifact_pairs_atomic(pairs)
        staged_pptx = None
        staged_pdf = None
    except (ValueError, TypeError, KeyError, OSError) as error:
        fail(f'Export rejected: {error}')
    finally:
        for temp_candidate in (staged_pptx, staged_pdf):
            if temp_candidate is not None:
                try:
                    if temp_candidate.exists():
                        temp_candidate.unlink()
                except OSError:
                    pass

    result = {
        'status': 'completed',
        'converter': {
            'kind': 'python_playwright_pptx',
            'input_mode': 'page_manifest' if args.page_manifest else 'legacy_directory',
        },
        'page_count': len(pages),
        'pptx_file': str(output_pptx),
        'pdf_file': str(output_pdf) if output_pdf else None,
        'package_readback': package_readback,
        'pdf_readback': pdf_readback,
        'editable': False,
    }
    print(json.dumps(result, ensure_ascii=False))


if __name__ == '__main__':
    main()
