"""
Cloud Linux PPTX-to-Video converter using LibreOffice + Poppler (pdftoppm) + FFmpeg.

Allows public cloud deployment (Render, Railway, Fly.io, Google Cloud Run, etc.)
with zero local setup required for visitors.

Note: Unlike native Microsoft PowerPoint COM automation on Windows, LibreOffice
renders each slide statically (text, images, charts, tables, layout) and does
not preserve PowerPoint animations, transitions, or embedded audio/video.
"""

from __future__ import annotations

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


def _slide_sort_key(path: str) -> int:
    match = re.search(r"(\d+)\.png$", os.path.basename(path))
    return int(match.group(1)) if match else 0


def _quality_to_crf(quality: int) -> int:
    """Map UI quality (1..100) to x264 CRF (32..18, lower is sharper)."""
    q = max(1, min(100, int(quality)))
    return int(round(32 - ((q - 1) / 99.0) * 14))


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
    Convert PPTX/PPT slides to static HD MP4 videos on Linux/cloud hosts.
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
    dpi = 220 if height >= 2160 else 150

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
            f"-env:UserInstallation=file://{lo_profile_dir}",
            "--convert-to",
            "pdf",
            "--outdir",
            work_dir,
            abs_ppt_path,
        ]
        res = subprocess.run(pdf_cmd, capture_output=True, text=True, timeout=300)
        if res.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF conversion failed: {res.stderr.strip() or res.stdout.strip()}")

        pdf_candidates = glob.glob(os.path.join(work_dir, "*.pdf"))
        if not pdf_candidates:
            raise RuntimeError("LibreOffice did not produce a PDF file.")
        pdf_path = pdf_candidates[0]

        if is_cancelled and is_cancelled():
            raise ConversionCancelledError("Job cancelled by user.")

        if on_slide_progress:
            on_slide_progress(0, 0, "Rendering slides to high-resolution images...")

        # Step 2: PDF -> PNG per slide via pdftoppm
        png_prefix = os.path.join(work_dir, "slide")
        img_cmd = [pdftoppm, "-png", "-r", str(dpi), pdf_path, png_prefix]
        res = subprocess.run(img_cmd, capture_output=True, text=True, timeout=300)
        if res.returncode != 0:
            raise RuntimeError(f"Slide image rendering failed: {res.stderr.strip() or res.stdout.strip()}")

        png_files = sorted(glob.glob(os.path.join(work_dir, "slide-*.png")), key=_slide_sort_key)
        if not png_files:
            raise RuntimeError("No slides were rendered from the presentation.")

        total_slides = len(png_files)
        if on_start:
            on_start(total_slides)

        # Step 3: Encode each PNG into an exact HD MP4 using FFmpeg
        vf = (
            f"scale={width}:{height}:force_original_aspect_ratio=decrease,"
            f"pad={width}:{height}:(ow-iw)/2:(oh-ih)/2:black,"
            "format=yuv420p"
        )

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

            ffmpeg_cmd = [
                ffmpeg,
                "-y",
                "-loop",
                "1",
                "-i",
                png_path,
                "-t",
                f"{duration:.2f}",
                "-r",
                str(fps),
                "-vf",
                vf,
                "-c:v",
                "libx264",
                "-preset",
                "veryfast",
                "-crf",
                str(crf),
                "-movflags",
                "+faststart",
                "-an",
                slide_output,
            ]
            res = subprocess.run(
                ffmpeg_cmd,
                capture_output=True,
                text=True,
                timeout=options.max_wait_seconds_per_slide,
            )
            if res.returncode != 0:
                raise RuntimeError(
                    f"FFmpeg failed on Slide {idx}: {res.stderr.strip()[-400:]}"
                )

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

        if on_slide_progress:
            on_slide_progress(total_slides, total_slides, "Packaging all videos into ZIP archive...")

        with zipfile.ZipFile(abs_zip_path, mode="w", compression=zipfile.ZIP_STORED) as zf:
            for s in exported_slides:
                zf.write(os.path.join(abs_output_dir, s["filename"]), arcname=s["filename"])

    return exported_slides
