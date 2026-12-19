"""
Windows PowerPoint COM converter.

Uses Microsoft PowerPoint's native CreateVideo() API so that slide animations,
transitions, embedded media, and exact Office font rendering are preserved.
Must run inside a single dedicated STA COM worker thread on Windows.
"""

from __future__ import annotations

import gc
import os
import platform
import re
import time
import zipfile
from dataclasses import dataclass
from typing import Callable, Optional

# PowerPoint PpMediaTaskStatus enum values
PP_MEDIA_TASK_STATUS_NONE = 0
PP_MEDIA_TASK_STATUS_IN_PROGRESS = 1
PP_MEDIA_TASK_STATUS_QUEUED = 2
PP_MEDIA_TASK_STATUS_DONE = 3
PP_MEDIA_TASK_STATUS_FAILED = 4

# PowerPoint PpAlertLevel enum value
PP_ALERTS_NONE = 1


class ConversionCancelledError(Exception):
    """Raised when a job is cancelled by the user while rendering."""


@dataclass
class SlideExportOptions:
    min_duration: float = 10.0
    resolution: int = 1080
    fps: int = 30
    quality: int = 100
    max_wait_seconds_per_slide: int = 600


def sanitize_filename_stem(name: str, fallback: str = "presentation") -> str:
    """Turn an uploaded filename stem into a safe cross-platform name."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", name).strip(" .")
    cleaned = re.sub(r"\s+", "_", cleaned)
    return cleaned[:80] if cleaned else fallback


def check_powerpoint_environment() -> dict:
    """Return quick diagnostics about Windows + PowerPoint + pywin32 availability."""
    info = {
        "platform": platform.system(),
        "is_windows": platform.system() == "Windows",
        "pywin32_available": False,
        "powerpoint_available": False,
        "powerpoint_version": None,
        "detail": "",
    }
    if not info["is_windows"]:
        info["detail"] = "Microsoft PowerPoint COM automation requires Windows."
        return info

    try:
        import win32com.client  # noqa: F401
        import winreg

        info["pywin32_available"] = True
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CurVer") as key:
                prog_id, _ = winreg.QueryValueEx(key, "")
                info["powerpoint_available"] = True
                info["powerpoint_version"] = str(prog_id)
                info["detail"] = f"Ready ({prog_id})"
        except OSError:
            info["detail"] = "PowerPoint.Application COM registration not found. Install Microsoft PowerPoint."
    except ImportError:
        info["detail"] = "pywin32 is not installed. Run: pip install pywin32"

    return info


def export_slides_with_powerpoint(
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
    Convert each slide in a PowerPoint file into an individual MP4 video
    using native Microsoft PowerPoint CreateVideo() so animations & transitions
    are preserved identically to desktop PowerPoint.
    """
    if platform.system() != "Windows":
        raise RuntimeError(
            "This worker must run on Windows with Microsoft PowerPoint installed."
        )

    import pythoncom
    import win32com.client

    abs_ppt_path = os.path.abspath(ppt_file_path)
    abs_output_dir = os.path.abspath(output_dir)
    abs_zip_path = os.path.abspath(zip_output_path)
    os.makedirs(abs_output_dir, exist_ok=True)

    if not os.path.exists(abs_ppt_path):
        raise FileNotFoundError(f"Uploaded presentation not found: {abs_ppt_path}")

    pythoncom.CoInitialize()
    powerpoint = None
    presentation = None
    created_new_instance = False
    exported_slides: list[dict] = []

    try:
        # Prefer DispatchEx so we isolate our automation instance from any open
        # PowerPoint window the user may be actively editing.
        try:
            powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
            created_new_instance = True
        except Exception:
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            created_new_instance = False

        # PowerPoint CreateVideo requires a visible window context for reliable
        # rendering of animations and transitions.
        try:
            powerpoint.Visible = 1
        except Exception:
            pass

        try:
            powerpoint.DisplayAlerts = PP_ALERTS_NONE
        except Exception:
            pass

        presentation = powerpoint.Presentations.Open(
            abs_ppt_path,
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )

        total_slides = int(presentation.Slides.Count)
        if total_slides <= 0:
            raise ValueError("The uploaded presentation contains no slides.")

        if on_start:
            on_start(total_slides)

        min_dur = max(1.0, float(options.min_duration))
        default_dur_int = max(1, int(round(min_dur)))

        # Track original Hidden flags so we can leave state clean
        original_hidden = {}
        for j in range(1, total_slides + 1):
            original_hidden[j] = bool(presentation.Slides(j).SlideShowTransition.Hidden)

        for i in range(1, total_slides + 1):
            if is_cancelled and is_cancelled():
                raise ConversionCancelledError("Job cancelled by user.")

            # Skip slides that were originally hidden? No — match original script:
            # hide every slide except slide i so CreateVideo renders slide i only.
            for j in range(1, total_slides + 1):
                presentation.Slides(j).SlideShowTransition.Hidden = j != i

            slide = presentation.Slides(i)
            transition = slide.SlideShowTransition
            current_dur = float(transition.AdvanceTime) if transition.AdvanceOnTime else 0.0

            if current_dur < min_dur:
                transition.AdvanceOnTime = True
                transition.AdvanceTime = min_dur
                effective_dur = min_dur
            else:
                effective_dur = current_dur

            slide_filename = f"Slide_{i}.mp4"
            slide_output = os.path.join(abs_output_dir, slide_filename)
            if os.path.exists(slide_output):
                try:
                    os.remove(slide_output)
                except OSError:
                    pass

            if on_slide_progress:
                on_slide_progress(i, total_slides, f"Starting export for Slide {i} of {total_slides}...")

            # Exact native PowerPoint export:
            # CreateVideo(FileName, UseTimingsAndNarrations=-1, DefaultSlideDuration,
            #             VertResolution, FramesPerSecond, Quality)
            presentation.CreateVideo(
                slide_output,
                -1,
                default_dur_int,
                int(options.resolution),
                int(options.fps),
                int(options.quality),
            )

            # Give PowerPoint a moment to transition from None -> Queued/InProgress
            time.sleep(1.5)
            wait_seconds = 0
            status = int(presentation.CreateVideoStatus)

            # Wait while Queued (2) OR InProgress (1).
            # Fixes a bug in the original script that only checked status == 1.
            while status in (PP_MEDIA_TASK_STATUS_IN_PROGRESS, PP_MEDIA_TASK_STATUS_QUEUED):
                if is_cancelled and is_cancelled():
                    raise ConversionCancelledError("Job cancelled by user.")

                if wait_seconds >= options.max_wait_seconds_per_slide:
                    raise TimeoutError(
                        f"Timed out exporting Slide {i} after {options.max_wait_seconds_per_slide}s."
                    )

                label = "Queued" if status == PP_MEDIA_TASK_STATUS_QUEUED else "Rendering animations & video"
                if on_slide_progress:
                    on_slide_progress(
                        i,
                        total_slides,
                        f"Slide {i}/{total_slides}: {label} ({wait_seconds}s)",
                    )
                time.sleep(1)
                wait_seconds += 1
                status = int(presentation.CreateVideoStatus)

            if status == PP_MEDIA_TASK_STATUS_FAILED:
                raise RuntimeError(f"PowerPoint failed to export Slide {i} (CreateVideoStatus=4).")

            # Brief wait for filesystem flush after status reaches Done
            for _ in range(10):
                if os.path.exists(slide_output) and os.path.getsize(slide_output) > 0:
                    break
                time.sleep(0.5)

            if not os.path.exists(slide_output) or os.path.getsize(slide_output) == 0:
                raise RuntimeError(
                    f"Slide {i} finished with status {status}, but {slide_filename} was not created."
                )

            slide_info = {
                "index": i,
                "filename": slide_filename,
                "duration": round(effective_dur, 2),
                "size_bytes": os.path.getsize(slide_output),
            }
            exported_slides.append(slide_info)
            if on_slide_done:
                on_slide_done(slide_info)

        # Restore original Hidden flags before closing
        for j in range(1, total_slides + 1):
            try:
                presentation.Slides(j).SlideShowTransition.Hidden = original_hidden[j]
            except Exception:
                pass

        # Create ZIP archive containing all MP4 files.
        # Use ZIP_STORED because MP4 is already compressed — much faster & lower CPU.
        if on_slide_progress:
            on_slide_progress(total_slides, total_slides, "Packaging all videos into ZIP archive...")

        with zipfile.ZipFile(abs_zip_path, mode="w", compression=zipfile.ZIP_STORED) as zf:
            for s in exported_slides:
                mp4_path = os.path.join(abs_output_dir, s["filename"])
                zf.write(mp4_path, arcname=s["filename"])

        return exported_slides

    finally:
        if presentation is not None:
            try:
                presentation.Saved = True
            except Exception:
                pass
            try:
                presentation.Close()
            except Exception:
                pass
            del presentation

        if powerpoint is not None:
            try:
                should_quit = created_new_instance or int(powerpoint.Presentations.Count) == 0
                if should_quit:
                    powerpoint.Quit()
            except Exception:
                pass
            del powerpoint

        gc.collect()
        pythoncom.CoUninitialize()
