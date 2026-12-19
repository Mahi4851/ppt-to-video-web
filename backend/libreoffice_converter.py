"""
Cloud Linux PPTX-to-Video converter using LibreOffice + Poppler + FFmpeg.

Optimized for low-memory cloud containers (such as Render Free Tier: 512 MB RAM,
0.1 CPU):
- Renders ONE slide PNG at a time using `pdfinfo` + `pdftoppm -f i -l i -singlefile`
  and immediately deletes the PNG after encoding so peak RAM/disk stays tiny.
- Encodes static slides with `-framerate 1` input + `-r <fps>` output,
  `-preset ultrafast -tune stillimage -threads 1`, and minimal x264 lookahead
  buffers so FFmpeg uses <100 MB RAM and finishes many times faster.

Note: Unlike native Microsoft PowerPoint COM automation on Windows, LibreOffice
renders each slide statically (text, images, charts, tables, layout) and does
not preserve PowerPoint animations, transitions, or embedded audio/video.
"""

from __future__ import annotations

import gc
import glob
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from typing import Callable, Optional

from ppt_converter import ConversionCancelledError, SlideExportOptions


RESOLUTION_MAP = {
    720: (1280, 720),
    1080: (1920, 1080),
    2160: (3840, 2160),
}


def _find_binary(names: list[str]) -> Optional[str]:
    for name in names:
        path = shutil.which(name)
        if path:
            return path
    return None


def check_libreoffice_environment() -> dict:
    """Check whether LibreOffice, pdftoppm, and ffmpeg are available."""
    soffice = _find_binary(["soffice", "libreoffice"])
    pdftoppm = _find_binary(["pdftoppm"])
    ffmpeg = _find_binary(["ffmpeg"])

    missing = []
    if not soffice:
        missing.append("libreoffice")
    if not pdftoppm:
        missing.append("poppler-utils (pdftoppm)")
    if not ffmpeg:
        missing.append("ffmpeg")

    available = len(missing) == 0
    return {
        "libreoffice_available": available,
        "detail": (
            "Ready (Cloud engine: LibreOffice + pdftoppm + FFmpeg; static slides, no animations)"
            if available
            else f"Missing cloud tools: {', '.join(missing)}"
        ),
    }


def _quality_to_crf(quality: int) -> int:
    """Map UI quality (1..100) to x264 CRF (34..20, lower is sharper)."""
    q = max(1, min(100, int(quality)))
    return int(round(34 - ((q - 1) / 99.0) * 14))


def _get_pdf_page_count(pdf_path: str) -> Optional[int]:
    """Read total page count from PDF using `pdfinfo` without rendering images."""
    pdfinfo = _find_binary(["pdfinfo"])
    if not pdfinfo:
        return None
    try:
        res = subprocess.run([pdfinfo, pdf_path], capture_output=True, text=True, timeout=30)
        if res.returncode == 0:
            match = re.search(r"^Pages:\s*(\d+)", res.stdout, re.MULTILINE)
            if match:
                return int(match.group(1))
    except Exception:
        return None
    return None


def _encode_png_to_mp4(
    ffmpeg: str,
    png_path: str,
    slide_output: str,
    width: int,
    height: int,
    fps: int,
    duration: float,
    crf: int,
    timeout_sec: int,
) -> None:
    """
    Encode a single static PNG into an exact HD MP4 using low-RAM, fast x264 settings.
    Reading the PNG at `-framerate 1` means FFmpeg decodes/scales only ~`duration`
    frames instead of `duration * fps` frames, then duplicates cleanly to output `-r fps`.
    """
    vf = (
        f"scale={width}:{height}:force_original_aspect_ratio=decrease,"
        f"pad={width}:{height}:(ow-iw)/2:(oh-ih)/2:black,"
        "format=yuv420p"
    )
    ffmpeg_cmd = [
        ffmpeg,
        "-y",
        "-loglevel",
        "error",
        "-framerate",
        "1",
        "-loop",
        "1",
        "-i",
        png_path,
        "-t",
        f"{duration:.2f}",
        "-vf",
        vf,
        "-r",
        str(fps),
        "-c:v",
        "libx264",
        "-preset",
        "ultrafast",
        "-tune",
        "stillimage",
        "-crf",
        str(crf),
        "-threads",
        "1",
        "-x264-params",
        "rc-lookahead=0:ref=1:bframes=0",
        "-movflags",
        "+faststart",
        "-an",
        slide_output,
    ]
    res = subprocess.run(ffmpeg_cmd, capture_output=True, text=True, timeout=timeout_sec)
    if res.returncode != 0:
        raise RuntimeError(f"FFmpeg failed: {res.stderr.strip()[-400:]}")


def _slide_sort_key(path: str) -> int:
    match = re.search(r"(\d+)\.png$", os.path.basename(path))
    return int(match.group(1)) if match else 0


def export_slides_with_libreoffice(
    ppt_file_path: str,
    output_dir: str,
    zip_output_path: str,
    options: SlideExportOptions,
    on_start: Optional[Callable[[int], None]] = None,
    on_slide_progress: Optional[Callable[[int, int, str], None]] = None,
    on_slide_done: Optional[Callable[[dict], None]] = None,
    is_cancelled: Optional[Callable[[], bool]] = None,
) -> list[dict]:
    """
    Convert PPTX/PPT slides to static HD MP4 videos on Linux/cloud hosts with minimal RAM.
    """
    soffice = _find_binary(["soffice", "libreoffice"])
    pdftoppm = _find_binary(["pdftoppm"])
    ffmpeg = _find_binary(["ffmpeg"])

    if not (soffice and pdftoppm and ffmpeg):
        raise RuntimeError(
            "Cloud engine tools missing. Install libreoffice, poppler-utils, and ffmpeg "
            "(or use the provided backend/Dockerfile)."
        )

    abs_ppt_path = os.path.abspath(ppt_file_path)
    abs_output_dir = os.path.abspath(output_dir)
    abs_zip_path = os.path.abspath(zip_output_path)
    os.makedirs(abs_output_dir, exist_ok=True)

    width, height = RESOLUTION_MAP.get(int(options.resolution), (1920, 1080))
    fps = int(options.fps)
    duration = max(1.0, float(options.min_duration))
    crf = _quality_to_crf(options.quality)
    scale_to = max(width, height)

    exported_slides: list[dict] = []

    with tempfile.TemporaryDirectory(prefix="slidemotion_") as work_dir:
        lo_profile_dir = os.path.join(work_dir, "lo_profile")
        os.makedirs(lo_profile_dir, exist_ok=True)

        if is_cancelled and is_cancelled():
            raise ConversionCancelledError("Job cancelled by user.")

        if on_slide_progress:
            on_slide_progress(0, 0, "Converting presentation to PDF...")

        # Step 1: PPTX -> PDF via headless LibreOffice
        pdf_cmd = [
            soffice,
            "--headless",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation=file://{lo_profile_dir}",
            "--convert-to",
            "pdf",
            "--outdir",
            work_dir,
            abs_ppt_path,
        ]
        res = subprocess.run(pdf_cmd, capture_output=True, text=True, timeout=300)
        if res.returncode != 0:
            raise RuntimeError(
                f"LibreOffice PDF conversion failed: {res.stderr.strip() or res.stdout.strip()}"
            )

        pdf_candidates = glob.glob(os.path.join(work_dir, "*.pdf"))
        if not pdf_candidates:
            raise RuntimeError("LibreOffice did not produce a PDF file.")
        pdf_path = pdf_candidates[0]

        # Clean up LibreOffice profile immediately to free RAM/disk
        shutil.rmtree(lo_profile_dir, ignore_errors=True)
        gc.collect()

        if is_cancelled and is_cancelled():
            raise ConversionCancelledError("Job cancelled by user.")

        # Step 2: Determine total page count so we can render ONE slide PNG at a time
        page_count = _get_pdf_page_count(pdf_path)

        if page_count and page_count > 0:
            total_slides = page_count
            if on_start:
                on_start(total_slides)

            for idx in range(1, total_slides + 1):
                if is_cancelled and is_cancelled():
                    raise ConversionCancelledError("Job cancelled by user.")

                if on_slide_progress:
                    on_slide_progress(
                        idx,
                        total_slides,
                        f"Slide {idx}/{total_slides}: Rendering & encoding {height}p {fps} FPS MP4 ({duration:g}s)...",
                    )

                png_prefix = os.path.join(work_dir, f"slide_{idx}")
                png_path = f"{png_prefix}.png"
                img_cmd = [
                    pdftoppm,
                    "-png",
                    "-scale-to",
                    str(scale_to),
                    "-f",
                    str(idx),
                    "-l",
                    str(idx),
                    "-singlefile",
                    pdf_path,
                    png_prefix,
                ]
                res = subprocess.run(img_cmd, capture_output=True, text=True, timeout=120)
                if res.returncode != 0 or not os.path.exists(png_path):
                    raise RuntimeError(
                        f"Failed to render Slide {idx} image: {res.stderr.strip() or 'no output'}"
                    )

                slide_filename = f"Slide_{idx}.mp4"
                slide_output = os.path.join(abs_output_dir, slide_filename)
                try:
                    _encode_png_to_mp4(
                        ffmpeg=ffmpeg,
                        png_path=png_path,
                        slide_output=slide_output,
                        width=width,
                        height=height,
                        fps=fps,
                        duration=duration,
                        crf=crf,
                        timeout_sec=options.max_wait_seconds_per_slide,
                    )
                finally:
                    # Immediately remove temporary PNG to keep memory/disk minimal
                    try:
                        if os.path.exists(png_path):
                            os.remove(png_path)
                    except OSError:
                        pass

                if not os.path.exists(slide_output) or os.path.getsize(slide_output) == 0:
                    raise RuntimeError(f"FFmpeg did not create {slide_filename}.")

                slide_info = {
                    "index": idx,
                    "filename": slide_filename,
                    "duration": round(duration, 2),
                    "size_bytes": os.path.getsize(slide_output),
                }
                exported_slides.append(slide_info)
                if on_slide_done:
                    on_slide_done(slide_info)
                gc.collect()
        else:
            # Fallback if pdfinfo is unavailable
            if on_slide_progress:
                on_slide_progress(0, 0, "Rendering slides to images...")
            png_prefix = os.path.join(work_dir, "slide")
            img_cmd = [pdftoppm, "-png", "-scale-to", str(scale_to), pdf_path, png_prefix]
            res = subprocess.run(img_cmd, capture_output=True, text=True, timeout=300)
            if res.returncode != 0:
                raise RuntimeError(
                    f"Slide image rendering failed: {res.stderr.strip() or res.stdout.strip()}"
                )

            png_files = sorted(glob.glob(os.path.join(work_dir, "slide-*.png")), key=_slide_sort_key)
            if not png_files:
                raise RuntimeError("No slides were rendered from the presentation.")

            total_slides = len(png_files)
            if on_start:
                on_start(total_slides)

            for idx, png_path in enumerate(png_files, start=1):
                if is_cancelled and is_cancelled():
                    raise ConversionCancelledError("Job cancelled by user.")

                slide_filename = f"Slide_{idx}.mp4"
                slide_output = os.path.join(abs_output_dir, slide_filename)
                if on_slide_progress:
                    on_slide_progress(
                        idx,
                        total_slides,
                        f"Slide {idx}/{total_slides}: Encoding {height}p {fps} FPS MP4 ({duration:g}s)...",
                    )
                try:
                    _encode_png_to_mp4(
                        ffmpeg=ffmpeg,
                        png_path=png_path,
                        slide_output=slide_output,
                        width=width,
                        height=height,
                        fps=fps,
                        duration=duration,
                        crf=crf,
                        timeout_sec=options.max_wait_seconds_per_slide,
                    )
                finally:
                    try:
                        if os.path.exists(png_path):
                            os.remove(png_path)
                    except OSError:
                        pass

                slide_info = {
                    "index": idx,
                    "filename": slide_filename,
                    "duration": round(duration, 2),
                    "size_bytes": os.path.getsize(slide_output),
                }
                exported_slides.append(slide_info)
                if on_slide_done:
                    on_slide_done(slide_info)
                gc.collect()

        if on_slide_progress:
            on_slide_progress(total_slides, total_slides, "Packaging all videos into ZIP archive...")

        with zipfile.ZipFile(abs_zip_path, mode="w", compression=zipfile.ZIP_STORED) as zf:
            for s in exported_slides:
                zf.write(os.path.join(abs_output_dir, s["filename"]), arcname=s["filename"])

    return exported_slides
