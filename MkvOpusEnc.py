#!/usr/bin/env python3
"""
Batch processes or downmixes MKV audio tracks to Opus using a clean,
zero-temp-FLAC streaming pipeline (ffmpeg -> opusenc -> mkvmerge).

Behavior:
- Scans the current directory for *.mkv files (ignoring temp-output-*).
- Stereo/mono AAC and Opus tracks are kept untouched (remuxed).
- Multi-channel (>2ch) AAC and Opus tracks are kept untouched unless --downmix
  is enabled, in which case they are downmixed to stereo Opus.
- All other audio codecs (DTS, DTS-HD, TrueHD, AC3, E-AC3, FLAC, PCM, etc.)
  are re-encoded to Opus using quality-focused VBR bitrates.
- Audio normalization uses two-pass ffmpeg loudnorm (LRA=50, TP=-1.5 dBTP,
  dual_mono=true for mono) with -23.0 LUFS default (-18.0 LUFS when --downmix
  is active), or can be skipped with --no-norm.
- Single high-quality 48 kHz resampling (soxr when available) with RFC 7845
  OpusHead Input Sample Rate tagging so the MKV header displays the source rate.
- Preserves BCP-47 language tags, track names, track flags (default, forced,
  commentary, hearing/visual impaired, original), exact track order, and
  timestamp sync via mkvmerge -J (no mediainfo dependency).
- Always remuxes through mkvmerge so MKV container/header issues are cleaned up.
"""

from __future__ import annotations

import argparse
import codecs
import json
import math
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------------------
# Loudness normalization & Opus encoding constants
# ---------------------------------------------------------------------------
DEFAULT_NORM_I = -23.0          # EBU R128 film/surround default (LUFS)
DEFAULT_DOWNMIX_NORM_I = -18.0  # Nightmode / TV / laptop downmix default (LUFS)
DEFAULT_NORM_TP = -1.5          # True-peak ceiling (dBTP)
LOUDNESS_LRA = 50.0             # ffmpeg loudnorm maximum LRA (prevents premature dynamic mode)

# Quality-first Opus VBR bitrates (kbps): ~64 kbps per full-range channel
OPUS_BITRATE_BY_CHANNELS = {
    1: 64,   # Mono (transparent)
    2: 128,  # Stereo (transparent sweet spot)
    3: 192,  # 3.0 / 2.1
    4: 256,  # 4.0 / 3.1 / quad
    5: 320,  # 5.0 (5 full-range channels)
    6: 320,  # 5.1 (opusenc default; matches stereo 128k parity)
    7: 384,  # 6.1 (6 full-range channels)
    8: 448,  # 7.1 (7 full-range channels; above opusenc 416k default)
}

DOWNMIX_MODES = ("nightmode", "balanced", "standard")

# Precomputed Ogg CRC-32 lookup table (polynomial 0x04C11DB7, MSB-first, no final XOR)
_OGG_CRC_TABLE = []
for _i in range(256):
    _r = _i << 24
    for _ in range(8):
        _r = ((_r << 1) ^ 0x04C11DB7) & 0xFFFFFFFF if (_r & 0x80000000) else ((_r << 1) & 0xFFFFFFFF)
    _OGG_CRC_TABLE.append(_r)


# ---------------------------------------------------------------------------
# Logging & subprocess helpers
# ---------------------------------------------------------------------------

class Tee:
    """Duplicates Python stdout/stderr writes to both terminal and log file."""

    def __init__(self, *files):
        self.files = files

    def write(self, obj: str) -> int:
        for f in self.files:
            f.write(obj)
            f.flush()
        return len(obj)

    def flush(self) -> None:
        for f in self.files:
            f.flush()

    def isatty(self) -> bool:
        return any(getattr(f, "isatty", lambda: False)() for f in self.files)

    @property
    def tty(self):
        for f in self.files:
            if getattr(f, "isatty", lambda: False)():
                return f
        return None


def tty_stream():
    out = sys.stdout
    if isinstance(out, Tee):
        return out.tty
    return out if getattr(out, "isatty", lambda: False)() else None


def _format_duration(seconds: float) -> str:
    secs = max(0, int(round(seconds)))
    hours, rem = divmod(secs, 3600)
    mins, secs = divmod(rem, 60)
    if hours:
        return f"{hours}:{mins:02d}:{secs:02d}"
    return f"{mins:02d}:{secs:02d}"


_HMS_RE = re.compile(r"^\s*(-?\d+):(\d{2}):(\d{2}(?:\.\d+)?)\s*$")
_FFMPEG_TIME_RE = re.compile(r"time=(-?\d+):(\d{2}):(\d{2}(?:\.\d+)?)")
_FFMPEG_SPEED_RE = re.compile(r"speed=\s*([0-9]+(?:\.[0-9]+)?)x")


def _parse_hms_seconds(raw: Any) -> float | None:
    if not raw:
        return None
    m = _HMS_RE.match(str(raw))
    if not m:
        return None
    val = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))
    return val if math.isfinite(val) and val > 0 else None


class _AudioProgress:
    """Single-line live TTY progress bar parsed from ffmpeg -stats stderr chunks."""

    def __init__(self, label: str, duration_sec: float | None = None):
        self.label = label
        self.duration_sec = duration_sec if (duration_sec and duration_sec > 0) else None
        self.tty = tty_stream()
        self.start = time.monotonic()
        self.last_draw = 0.0
        self.last_len = 0
        self._buf = ""

    def feed(self, text_chunk: str) -> None:
        if not self.tty or not text_chunk:
            return
        self._buf += text_chunk
        if "\r" not in self._buf and "\n" not in self._buf:
            return
        parts = re.split(r"[\r\n]+", self._buf)
        self._buf = parts[-1]
        for line in parts[:-1]:
            self._handle_line(line)

    def _handle_line(self, line: str) -> None:
        m_time = _FFMPEG_TIME_RE.search(line)
        if not m_time:
            return
        cur_sec = (
            int(m_time.group(1)) * 3600
            + int(m_time.group(2)) * 60
            + float(m_time.group(3))
        )
        if cur_sec < 0:
            return
        now = time.monotonic()
        if now - self.last_draw < 0.20:
            return
        m_speed = _FFMPEG_SPEED_RE.search(line)
        speed = float(m_speed.group(1)) if m_speed else None
        if speed is None or speed <= 0:
            elapsed = now - self.start
            speed = (cur_sec / elapsed) if elapsed >= 0.25 else None
        speed_str = f"{speed:.1f}x" if (speed and speed > 0) else "--x"
        if self.duration_sec:
            pct = min(100.0, 100.0 * cur_sec / self.duration_sec)
            if speed and speed > 0 and cur_sec < self.duration_sec:
                eta = _format_duration((self.duration_sec - cur_sec) / speed)
            elif cur_sec >= self.duration_sec:
                eta = "00:00"
            else:
                eta = "--:--"
            bar_w = 20
            filled = int(round(bar_w * pct / 100.0))
            bar = "#" * filled + "-" * (bar_w - filled)
            msg = (
                f"   {self.label}: [{bar}] {pct:5.1f}% "
                f"({_format_duration(cur_sec)} / {_format_duration(self.duration_sec)}, "
                f"{speed_str}, ETA {eta})"
            )
        else:
            msg = f"   {self.label}: {_format_duration(cur_sec)} ({speed_str})"
        cols = shutil.get_terminal_size(fallback=(80, 24)).columns
        if cols > 10 and len(msg) >= cols:
            msg = msg[: cols - 1]
        pad = max(0, self.last_len - len(msg))
        try:
            self.tty.write(f"\r{msg}{' ' * pad}")
            self.tty.flush()
        except Exception:
            pass
        self.last_len = len(msg)
        self.last_draw = now

    def clear(self) -> None:
        if not self.tty or not self.last_len:
            return
        try:
            self.tty.write(f"\r{' ' * self.last_len}\r")
            self.tty.flush()
        except Exception:
            pass
        self.last_len = 0


def _clean_console_lines(raw_text: str) -> list[str]:
    """Splits subprocess output into clean lines, dropping overwritten \\r spinner updates."""
    lines = []
    for raw_line in raw_text.splitlines():
        if "\r" in raw_line:
            parts = [p for p in raw_line.split("\r") if p.strip()]
            if not parts:
                continue
            line = parts[-1]
        else:
            line = raw_line
        stripped = line.rstrip()
        if stripped:
            lines.append(stripped)
    return lines


def check_tools() -> bool:
    """Checks required CLI tools on PATH and returns whether ffmpeg has libsoxr."""
    required_tools = ["ffmpeg", "ffprobe", "mkvmerge", "opusenc"]
    print("--- Prerequisite Check ---")
    all_found = True
    for tool in required_tools:
        if not shutil.which(tool):
            print(f"Error: Required tool '{tool}' not found.", file=sys.stderr)
            all_found = False
    if not all_found:
        sys.exit("Please install the missing tools and ensure they are in your system's PATH.")
    has_soxr = _ffmpeg_has_soxr()
    resampler_note = "soxr (high-precision)" if has_soxr else "swr (default)"
    print(f"All required tools found. Resampler: {resampler_note}")
    return has_soxr


def _ffmpeg_has_soxr() -> bool:
    """Checks whether the installed ffmpeg build includes libsoxr in aresample."""
    try:
        res = subprocess.run(
            ["ffmpeg", "-hide_banner", "-h", "filter=aresample"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=False,
        )
        return "soxr" in (res.stdout + res.stderr).lower()
    except OSError:
        return False


def run_capture(args: list[str], check: bool = True) -> subprocess.CompletedProcess[str]:
    """Runs a command capturing stdout/stderr as UTF-8 text."""
    return subprocess.run(
        args,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=check,
    )


def run_mkvmerge(args: list[str]) -> int:
    """Runs mkvmerge, logging warnings/summary to both terminal and log file.

    mkvmerge exit codes:
      0 = success
      1 = success with warnings (valid output!)
      2 = fatal error
    """
    proc = subprocess.Popen(
        args,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert proc.stdout is not None
    raw_output = proc.stdout.read()
    returncode = proc.wait()

    for line in _clean_console_lines(raw_output):
        # Skip noisy percentage-only progress lines in the log
        if line.startswith("Progress:"):
            continue
        print(f"   [mkvmerge] {line}")

    if returncode == 1:
        print("   [mkvmerge] Completed with warnings (exit code 1 — output is valid).")
    elif returncode != 0:
        raise RuntimeError(f"mkvmerge failed with exit code {returncode}.")
    return returncode


# ---------------------------------------------------------------------------
# Ogg Opus header helper (RFC 7845 Section 5.1)
# ---------------------------------------------------------------------------

def _ogg_crc32(data: bytes) -> int:
    """Computes the Ogg page CRC-32 checksum."""
    crc = 0
    for b in data:
        crc = ((crc << 8) ^ _OGG_CRC_TABLE[((crc >> 24) ^ b) & 0xFF]) & 0xFFFFFFFF
    return crc


def patch_opus_input_sample_rate(opus_path: Path, sample_rate: int) -> bool:
    """Patches OpusHead's informational Input Sample Rate field and Ogg page 0 CRC.

    Opus always encodes internally at 48 kHz. By resampling once directly to 48 kHz
    with ffmpeg (soxr) and recording the original source rate in OpusHead, we avoid
    an extra lossy resample inside opusenc while MKV headers still report the source
    sample rate accurately.
    """
    if sample_rate <= 0 or sample_rate == 48000:
        return False

    with open(opus_path, "r+b") as f:
        header = f.read(27)
        if len(header) < 27 or header[:4] != b"OggS":
            return False
        num_segments = header[26]
        seg_table = f.read(num_segments)
        if len(seg_table) < num_segments:
            return False
        body_size = sum(seg_table)
        body = f.read(body_size)
        if len(body) < 19 or body[:8] != b"OpusHead":
            return False

        page = bytearray(header + seg_table + body)
        header_len = 27 + num_segments
        # RFC 7845 Section 5.1: bytes 12..15 of OpusHead are Input Sample Rate (uint32 LE)
        struct.pack_into("<I", page, header_len + 12, sample_rate)
        # Recompute Ogg page 0 CRC with bytes 22..25 zeroed
        page[22:26] = b"\x00\x00\x00\x00"
        crc = _ogg_crc32(bytes(page))
        struct.pack_into("<I", page, 22, crc)

        f.seek(0)
        f.write(page)
    return True


# ---------------------------------------------------------------------------
# Loudness normalization helpers
# ---------------------------------------------------------------------------

def _parse_loudnorm_json(stderr_output: str) -> dict[str, Any]:
    """Extracts the loudnorm JSON block from ffmpeg stderr.

    Searches all balanced {...} blocks and returns the last valid JSON object
    containing 'input_i', so filenames containing '{edition-...}' or '{imdb-...}'
    in ffmpeg's header lines cannot break parsing.
    """
    decoder = json.JSONDecoder()
    last_match: dict[str, Any] | None = None
    pos = 0
    while True:
        idx = stderr_output.find("{", pos)
        if idx == -1:
            break
        try:
            obj, end = decoder.raw_decode(stderr_output, idx)
            if isinstance(obj, dict) and "input_i" in obj:
                last_match = obj
            pos = end
        except json.JSONDecodeError:
            pos = idx + 1

    if last_match is None:
        raise ValueError("No loudnorm JSON block containing 'input_i' found in ffmpeg stderr.")
    return last_match


def _finite_float(value: Any, fallback: float | None) -> float | None:
    """Returns fallback if value is NaN, ±inf, or unparseable."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return fallback
    return number if math.isfinite(number) else fallback


def _extract_loudnorm_summary(ffmpeg_stderr: str) -> list[str]:
    """Pulls the loudnorm Pass 2 summary lines out of ffmpeg stderr."""
    summary_prefixes = (
        "Input Integrated:",
        "Input True Peak:",
        "Input LRA:",
        "Input Threshold:",
        "Output Integrated:",
        "Output True Peak:",
        "Output LRA:",
        "Output Threshold:",
        "Normalization Type:",
        "Target Offset:",
    )
    results = []
    for line in ffmpeg_stderr.splitlines():
        stripped = line.strip()
        if stripped.startswith(summary_prefixes):
            results.append(stripped)
    return results


# ---------------------------------------------------------------------------
# Downmix & bitrate helpers
# ---------------------------------------------------------------------------

def get_opus_bitrate_kbps(channels: int) -> int:
    """Returns the target Opus VBR bitrate (in kbps) for the given channel count."""
    if channels in OPUS_BITRATE_BY_CHANNELS:
        return OPUS_BITRATE_BY_CHANNELS[channels]
    return max(64, min(channels * 64, 512))


def build_downmix_filter(channels: int, channel_layout: str, mode: str) -> str:
    """Builds a layout-aware stereo pan filter with '<' renormalization (cannot clip).

    Uses ffprobe's channel_layout so '5.1' (BL/BR) and '5.1(side)' (SL/SR) both map
    their surround channels properly instead of silently dropping BL/BR to zero.
    """
    layout = (channel_layout or "").strip().lower()

    if mode == "nightmode":
        # Jellyfin NightmodeDialogue (Collier / Harrelson): +10.5 dB center emphasis, no LFE rumble
        c_fl, c_sl, c_71_s, c_bc, c_quad = "0.30", "0.30", "0.30", "0.212", "0.50"
        if layout in ("5.1(side)", "5.0(side)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*SL|FR<FC+{c_fl}*FR+{c_sl}*SR"
        if layout in ("5.1", "5.1(back)", "5.0", "5.0(back)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*BL|FR<FC+{c_fl}*FR+{c_sl}*BR"
        if layout == "7.1":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*SL+{c_71_s}*BL|FR<FC+{c_fl}*FR+{c_71_s}*SR+{c_71_s}*BR"
        if layout == "7.1(wide)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*BL+{c_71_s}*FLC|FR<FC+{c_fl}*FR+{c_71_s}*BR+{c_71_s}*FRC"
        if layout == "7.1(wide-side)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*SL+{c_71_s}*FLC|FR<FC+{c_fl}*FR+{c_71_s}*SR+{c_71_s}*FRC"
        if layout in ("6.1", "6.1(front)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*SL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_sl}*SR+{c_bc}*BC"
        if layout == "6.1(back)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*BL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_sl}*BR+{c_bc}*BC"
        if layout in ("4.0", "4.1"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_bc}*BC"
        if layout == "quad":
            return f"pan=stereo|FL<FL+{c_quad}*BL|FR<FR+{c_quad}*BR"
        if layout == "quad(side)":
            return f"pan=stereo|FL<FL+{c_quad}*SL|FR<FR+{c_quad}*SR"
        if layout in ("3.0", "3.0(back)", "3.1"):
            return f"pan=stereo|FL<FC+{c_fl}*FL|FR<FC+{c_fl}*FR"
        if layout == "2.1":
            return "pan=stereo|FL<FL|FR<FR"
        # Positional fallbacks when channel_layout is omitted in container metadata
        if channels == 8:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_71_s}*c4+{c_71_s}*c6|c1<c2+{c_fl}*c1+{c_71_s}*c5+{c_71_s}*c7"
        if channels == 6:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_sl}*c4|c1<c2+{c_fl}*c1+{c_sl}*c5"
        if channels == 5:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_sl}*c3|c1<c2+{c_fl}*c1+{c_sl}*c4"

    elif mode == "balanced":
        # Dialogue-forward balanced mix: +6 dB center lift while preserving music & ambience
        c_fl, c_sl, c_71_s, c_bc, c_quad = "0.50", "0.40", "0.35", "0.28", "0.707"
        if layout in ("5.1(side)", "5.0(side)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*SL|FR<FC+{c_fl}*FR+{c_sl}*SR"
        if layout in ("5.1", "5.1(back)", "5.0", "5.0(back)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*BL|FR<FC+{c_fl}*FR+{c_sl}*BR"
        if layout == "7.1":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*SL+{c_71_s}*BL|FR<FC+{c_fl}*FR+{c_71_s}*SR+{c_71_s}*BR"
        if layout == "7.1(wide)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*BL+{c_71_s}*FLC|FR<FC+{c_fl}*FR+{c_71_s}*BR+{c_71_s}*FRC"
        if layout == "7.1(wide-side)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_71_s}*SL+{c_71_s}*FLC|FR<FC+{c_fl}*FR+{c_71_s}*SR+{c_71_s}*FRC"
        if layout in ("6.1", "6.1(front)"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*SL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_sl}*SR+{c_bc}*BC"
        if layout == "6.1(back)":
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_sl}*BL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_sl}*BR+{c_bc}*BC"
        if layout in ("4.0", "4.1"):
            return f"pan=stereo|FL<FC+{c_fl}*FL+{c_bc}*BC|FR<FC+{c_fl}*FR+{c_bc}*BC"
        if layout == "quad":
            return f"pan=stereo|FL<FL+{c_quad}*BL|FR<FR+{c_quad}*BR"
        if layout == "quad(side)":
            return f"pan=stereo|FL<FL+{c_quad}*SL|FR<FR+{c_quad}*SR"
        if layout in ("3.0", "3.0(back)", "3.1"):
            return f"pan=stereo|FL<FC+{c_fl}*FL|FR<FC+{c_fl}*FR"
        if layout == "2.1":
            return "pan=stereo|FL<FL+0.20*LFE|FR<FR+0.20*LFE"
        if channels == 8:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_71_s}*c4+{c_71_s}*c6|c1<c2+{c_fl}*c1+{c_71_s}*c5+{c_71_s}*c7"
        if channels == 6:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_sl}*c4|c1<c2+{c_fl}*c1+{c_sl}*c5"
        if channels == 5:
            return f"pan=stereo|c0<c2+{c_fl}*c0+{c_sl}*c3|c1<c2+{c_fl}*c1+{c_sl}*c4"

    elif mode == "standard":
        # Neutral ITU-R BS.775 / RFC 7845 stereo downmix with '<' clipping protection
        if layout in ("5.1(side)", "5.0(side)"):
            return "pan=stereo|FL<FL+0.707*FC+0.707*SL|FR<FR+0.707*FC+0.707*SR"
        if layout in ("5.1", "5.1(back)", "5.0", "5.0(back)"):
            return "pan=stereo|FL<FL+0.707*FC+0.707*BL|FR<FR+0.707*FC+0.707*BR"
        if layout == "7.1":
            return "pan=stereo|FL<FL+0.707*FC+0.50*SL+0.50*BL|FR<FR+0.707*FC+0.50*SR+0.50*BR"
        if layout == "7.1(wide)":
            return "pan=stereo|FL<FL+0.707*FC+0.50*BL+0.50*FLC|FR<FR+0.707*FC+0.50*BR+0.50*FRC"
        if layout == "7.1(wide-side)":
            return "pan=stereo|FL<FL+0.707*FC+0.50*SL+0.50*FLC|FR<FR+0.707*FC+0.50*SR+0.50*FRC"
        if layout in ("6.1", "6.1(front)"):
            return "pan=stereo|FL<FL+0.707*FC+0.707*SL+0.50*BC|FR<FR+0.707*FC+0.707*SR+0.50*BC"
        if layout == "6.1(back)":
            return "pan=stereo|FL<FL+0.707*FC+0.707*BL+0.50*BC|FR<FR+0.707*FC+0.707*BR+0.50*BC"
        if layout in ("4.0", "4.1"):
            return "pan=stereo|FL<FL+0.707*FC+0.50*BC|FR<FR+0.707*FC+0.50*BC"
        if layout == "quad":
            return "pan=stereo|FL<FL+0.707*BL|FR<FR+0.707*BR"
        if layout == "quad(side)":
            return "pan=stereo|FL<FL+0.707*SL|FR<FR+0.707*SR"
        if layout in ("3.0", "3.0(back)", "3.1"):
            return "pan=stereo|FL<FL+0.707*FC|FR<FR+0.707*FC"
        if layout == "2.1":
            return "pan=stereo|FL<FL+0.50*LFE|FR<FR+0.50*LFE"
        if channels == 8:
            return "pan=stereo|c0<c0+0.707*c2+0.50*c4+0.50*c6|c1<c1+0.707*c2+0.50*c5+0.50*c7"
        if channels == 6:
            return "pan=stereo|c0<c0+0.707*c2+0.707*c4|c1<c1+0.707*c2+0.707*c5"
        if channels == 5:
            return "pan=stereo|c0<c0+0.707*c2+0.707*c3|c1<c1+0.707*c2+0.707*c4"

    # Generic fallback for exotic layouts
    return "aresample=ochl=stereo"


def _build_resample_filter(has_soxr: bool) -> str:
    """Single-step resample to 48 kHz for Opus encoding."""
    if has_soxr:
        return "aresample=48000:resampler=soxr:precision=28"
    return "aresample=48000"


# ---------------------------------------------------------------------------
# Metadata extraction helpers (ffprobe + mkvmerge -J, no mediainfo)
# ---------------------------------------------------------------------------

def extract_stream_sample_rate(stream: dict[str, Any]) -> int:
    """Extracts integer sample rate in Hz from an already-loaded ffprobe stream dict."""
    try:
        rate = int(str(stream.get("sample_rate") or "0").split()[0])
        if rate > 0:
            return rate
    except (TypeError, ValueError):
        pass
    return 48000


def extract_stream_bitrate_label(stream: dict[str, Any], mkv_props: dict[str, Any]) -> str:
    """Gets a human-readable bitrate string from ffprobe and mkvmerge -J metadata."""
    candidates: list[Any] = [
        stream.get("bit_rate"),
        mkv_props.get("tag_bps"),
    ]
    tags = stream.get("tags") or {}
    for k, v in tags.items():
        if k.upper() == "BPS" or k.upper().startswith("BPS-"):
            candidates.append(v)

    for raw in candidates:
        if raw is None:
            continue
        try:
            bps = int(float(str(raw).strip()))
            if bps > 0:
                return f"{round(bps / 1000)}k"
        except (TypeError, ValueError):
            continue
    return "Unknown"


def extract_track_duration_sec(
    stream: dict[str, Any],
    mkv_props: dict[str, Any],
    mkv_info: dict[str, Any],
    ffprobe_info: dict[str, Any] | None = None,
) -> float | None:
    """Best-effort audio track duration in seconds from ffprobe + mkvmerge -J."""
    raw_dur = stream.get("duration")
    if raw_dur not in (None, "", "N/A"):
        try:
            val = float(raw_dur)
            if math.isfinite(val) and val > 0:
                return val
        except (TypeError, ValueError):
            pass
    tags = stream.get("tags") or {}
    for k, v in tags.items():
        ku = k.upper()
        if ku == "DURATION" or ku.startswith("DURATION-"):
            val = _parse_hms_seconds(v)
            if val:
                return val
    val = _parse_hms_seconds(mkv_props.get("tag_duration"))
    if val:
        return val
    container_ns = (mkv_info.get("container") or {}).get("properties", {}).get("duration")
    if container_ns is not None:
        try:
            val = int(container_ns) / 1_000_000_000.0
            if math.isfinite(val) and val > 0:
                return val
        except (TypeError, ValueError):
            pass
    fmt_dur = ((ffprobe_info or {}).get("format") or {}).get("duration")
    if fmt_dur not in (None, "", "N/A"):
        try:
            val = float(fmt_dur)
            if math.isfinite(val) and val > 0:
                return val
        except (TypeError, ValueError):
            pass
    return None


def extract_track_delay_ms(mkv_props: dict[str, Any]) -> int:
    """Extracts exact track start timestamp offset in milliseconds from mkvmerge -J."""
    min_ts = mkv_props.get("minimum_timestamp")
    if min_ts is None:
        return 0
    try:
        # minimum_timestamp is in nanoseconds
        return int(round(int(min_ts) / 1_000_000))
    except (TypeError, ValueError):
        return 0


def extract_track_language(mkv_props: dict[str, Any], stream: dict[str, Any]) -> str:
    """Returns BCP-47 language_ietf when available, falling back to ISO 639-2 / 'und'."""
    for candidate in (
        mkv_props.get("language_ietf"),
        mkv_props.get("language"),
        (stream.get("tags") or {}).get("language"),
    ):
        if candidate and str(candidate).strip():
            return str(candidate).strip()
    return "und"


# ---------------------------------------------------------------------------
# Streaming audio conversion pipeline (ffmpeg -> opusenc)
# ---------------------------------------------------------------------------

def _measure_loudnorm(
    source_file: Path,
    stream_index: int,
    downmix_filter: str | None,
    norm_i: float,
    norm_tp: float,
    is_mono: bool,
    duration_sec: float | None = None,
) -> dict[str, Any] | None:
    """Pass 1: measures integrated loudness, true peak, LRA, and threshold directly from MKV."""
    dual_mono_opt = ":dual_mono=true" if is_mono else ""
    ln_measure = f"loudnorm=I={norm_i}:LRA={LOUDNESS_LRA}:tp={norm_tp}{dual_mono_opt}:print_format=json"
    af_chain = f"{downmix_filter},{ln_measure}" if downmix_filter else ln_measure

    print("   [Norm] Pass 1 — measuring loudness & true peak directly from source MKV...")
    mono_note = ", dual_mono=true" if is_mono else ""
    print(f"   [Norm] Targets: I={norm_i} LUFS, TP={norm_tp} dBTP, LRA={LOUDNESS_LRA} LU{mono_note}")

    progress = _AudioProgress("Pass 1", duration_sec=duration_sec)
    stats_args = ["-stats", "-stats_period", "0.25"] if progress.tty else ["-nostats"]
    ff_proc = subprocess.Popen(
        [
            "ffmpeg", "-hide_banner", "-v", "info", *stats_args,
            "-drc_scale", "0",
            "-i", str(source_file),
            "-map", f"0:{stream_index}",
            "-af", af_chain,
            "-f", "null", "-",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        bufsize=0,
    )
    stderr_chunks: list[bytes] = []
    decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
    try:
        assert ff_proc.stderr is not None
        while True:
            chunk = ff_proc.stderr.read(1024)
            if not chunk:
                break
            stderr_chunks.append(chunk)
            progress.feed(decoder.decode(chunk, final=False))
        progress.feed(decoder.decode(b"", final=True))
        ff_rc = ff_proc.wait()
    except BaseException:
        if ff_proc.poll() is None:
            try:
                ff_proc.terminate()
            except OSError:
                pass
            try:
                ff_proc.wait(timeout=3)
            except Exception:
                try:
                    ff_proc.kill()
                    ff_proc.wait()
                except OSError:
                    pass
        raise
    finally:
        progress.clear()

    stderr_text = b"".join(stderr_chunks).decode("utf-8", errors="replace")
    if ff_rc != 0:
        for line in _clean_console_lines(stderr_text)[-20:]:
            print(f"   [ffmpeg] {line}", file=sys.stderr)
        raise RuntimeError(f"ffmpeg Pass 1 failed with exit code {ff_rc}.")

    try:
        stats = _parse_loudnorm_json(stderr_text)
    except Exception as exc:
        print(f"   [Norm] WARNING: Could not parse loudnorm JSON ({exc}). Encoding without gain adjustment.", file=sys.stderr)
        return None

    measured_i = _finite_float(stats.get("input_i"), None)
    if measured_i is None:
        print("   [Norm] WARNING: Track appears silent (non-finite integrated loudness). Skipping gain adjustment.")
        return None

    measured_tp = _finite_float(stats.get("input_tp"), -99.0)
    measured_lra = _finite_float(stats.get("input_lra"), 0.0)
    measured_thresh = _finite_float(stats.get("input_thresh"), -70.0)
    offset = _finite_float(stats.get("target_offset"), 0.0)
    assert measured_tp is not None and measured_lra is not None
    assert measured_thresh is not None and offset is not None

    gain_db = norm_i - measured_i
    projected_tp = measured_tp + gain_db
    print(
        f"   [Norm] Measured: I={measured_i:.2f} LUFS, TP={measured_tp:.2f} dBTP, "
        f"LRA={measured_lra:.2f} LU -> required gain {gain_db:+.2f} dB (offset {offset:+.2f})"
    )
    if projected_tp > norm_tp:
        print(
            f"   [Norm] Note: Linear gain would push true peak to {projected_tp:.2f} dBTP "
            f"(ceiling {norm_tp:.2f} dBTP); loudnorm will engage dynamic peak control."
        )
    elif measured_lra > LOUDNESS_LRA:
        print(
            f"   [Norm] Note: Source LRA ({measured_lra:.2f} LU) > {LOUDNESS_LRA:.1f} LU; "
            f"loudnorm may engage dynamic mode."
        )

    return {
        "measured_i": measured_i,
        "measured_tp": measured_tp,
        "measured_lra": measured_lra,
        "measured_thresh": measured_thresh,
        "offset": offset,
    }


def _pipe_ffmpeg_to_opusenc(
    ffmpeg_cmd: list[str],
    opusenc_cmd: list[str],
    expect_loudnorm_summary: bool,
    duration_sec: float | None = None,
) -> None:
    """Streams lossless FLAC from ffmpeg stdout directly into opusenc stdin.

    Drains ffmpeg stderr in a background thread to guarantee no pipe-buffer deadlock
    even on multi-hour tracks, renders live TTY progress, and logs summaries cleanly.
    """
    progress = _AudioProgress("Opus", duration_sec=duration_sec)
    ff_proc = subprocess.Popen(
        ffmpeg_cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        bufsize=0,
    )
    assert ff_proc.stdout is not None and ff_proc.stderr is not None

    ff_stderr_chunks: list[bytes] = []

    def _drain_ff_stderr() -> None:
        assert ff_proc.stderr is not None
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        while True:
            chunk = ff_proc.stderr.read(1024)
            if not chunk:
                break
            ff_stderr_chunks.append(chunk)
            progress.feed(decoder.decode(chunk, final=False))
        progress.feed(decoder.decode(b"", final=True))

    stderr_thread = threading.Thread(target=_drain_ff_stderr, daemon=True)
    stderr_thread.start()

    op_proc: subprocess.Popen[bytes] | None = None
    try:
        op_proc = subprocess.Popen(
            opusenc_cmd,
            stdin=ff_proc.stdout,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        # Close parent's handle so ffmpeg sees SIGPIPE immediately if opusenc fails
        ff_proc.stdout.close()

        op_stdout_bytes, op_stderr_bytes = op_proc.communicate()
        ff_rc = ff_proc.wait()
        stderr_thread.join()
    except BaseException:
        for proc in (op_proc, ff_proc):
            if proc is not None and proc.poll() is None:
                try:
                    proc.terminate()
                except OSError:
                    pass
        for proc in (op_proc, ff_proc):
            if proc is not None:
                try:
                    proc.wait(timeout=3)
                except Exception:
                    try:
                        proc.kill()
                        proc.wait()
                    except OSError:
                        pass
        stderr_thread.join(timeout=2)
        raise
    finally:
        progress.clear()

    ff_stderr_text = b"".join(ff_stderr_chunks).decode("utf-8", errors="replace")
    op_output_text = (op_stdout_bytes + op_stderr_bytes).decode("utf-8", errors="replace")

    if expect_loudnorm_summary:
        summary_lines = _extract_loudnorm_summary(ff_stderr_text)
        if summary_lines:
            print("   [Norm] Pass 2 result:")
            for line in summary_lines:
                print(f"          {line}")

    if ff_rc != 0 or op_proc.returncode != 0:
        if ff_stderr_text.strip():
            print("   [ffmpeg stderr]", file=sys.stderr)
            for line in _clean_console_lines(ff_stderr_text)[-25:]:
                print(f"     {line}", file=sys.stderr)
        if op_output_text.strip():
            print("   [opusenc stderr]", file=sys.stderr)
            for line in _clean_console_lines(op_output_text)[-25:]:
                print(f"     {line}", file=sys.stderr)
        raise RuntimeError(
            f"Encoding pipeline failed (ffmpeg exit={ff_rc}, opusenc exit={op_proc.returncode})."
        )

    for line in _clean_console_lines(op_output_text):
        # Skip raw progress bar lines that might survive
        if re.match(r"^\[[/\\|\-\s]\]\s+\d{2}:\d{2}:", line):
            continue
        print(f"   [opusenc] {line}")


def convert_audio_track(
    stream_index: int,
    channels: int,
    channel_layout: str,
    source_sample_rate: int,
    temp_dir: Path,
    source_file: Path,
    downmix_mode: str | None,
    bitrate_info: str,
    norm_i: float,
    norm_tp: float,
    no_norm: bool,
    has_soxr: bool,
    duration_sec: float | None = None,
) -> tuple[Path, int, int]:
    """Optionally downmixes & normalizes an audio stream and pipes straight to Opus."""
    final_opus = temp_dir / f"track_{stream_index}_final.opus"

    should_downmix = downmix_mode is not None and channels > 2
    final_channels = 2 if should_downmix else channels
    is_mono = final_channels == 1

    downmix_filter: str | None = None
    if should_downmix:
        assert downmix_mode is not None
        downmix_filter = build_downmix_filter(channels, channel_layout, downmix_mode)
        layout_desc = channel_layout or f"{channels}ch"
        print(f" - Downmix ({downmix_mode}): {layout_desc} -> stereo")
        print(f"   Filter: {downmix_filter}")
    else:
        layout_desc = channel_layout or f"{channels}ch"
        print(f" - Preserving channel layout ({layout_desc})")

    # Pass 1: loudness measurement (unless --no-norm)
    norm_stats: dict[str, Any] | None = None
    if no_norm:
        print(" - Normalization: disabled (--no-norm)")
    else:
        norm_stats = _measure_loudnorm(
            source_file=source_file,
            stream_index=stream_index,
            downmix_filter=downmix_filter,
            norm_i=norm_i,
            norm_tp=norm_tp,
            is_mono=is_mono,
            duration_sec=duration_sec,
        )

    # Pass 2 (or single-pass when --no-norm): filtergraph -> 48 kHz FLAC pipe -> opusenc
    af_parts: list[str] = []
    if downmix_filter:
        af_parts.append(downmix_filter)

    if norm_stats is not None:
        dual_mono_opt = ":dual_mono=true" if is_mono else ""
        af_parts.append(
            f"loudnorm=I={norm_i}:LRA={LOUDNESS_LRA}:tp={norm_tp}"
            f":measured_I={norm_stats['measured_i']:.2f}"
            f":measured_LRA={norm_stats['measured_lra']:.2f}"
            f":measured_TP={norm_stats['measured_tp']:.2f}"
            f":measured_thresh={norm_stats['measured_thresh']:.2f}"
            f":offset={norm_stats['offset']:.2f}"
            f":linear=true{dual_mono_opt}"
            f":print_format=summary"
        )
        # loudnorm internally outputs 192 kHz; resample once cleanly to 48 kHz
        af_parts.append(_build_resample_filter(has_soxr))
    elif source_sample_rate != 48000:
        af_parts.append(_build_resample_filter(has_soxr))

    af_parts.append("aformat=sample_fmts=s32:sample_rates=48000")

    bitrate_kbps = get_opus_bitrate_kbps(final_channels)
    print(f" - Streaming directly to Opus ({bitrate_kbps}k VBR, {final_channels}ch)...")
    print(f"   Source: {bitrate_info} ({source_sample_rate} Hz) -> Destination: Opus {bitrate_kbps}k ({final_channels}ch)")

    stats_args = ["-stats", "-stats_period", "0.25"] if tty_stream() else ["-nostats"]
    ffmpeg_cmd = [
        "ffmpeg", "-hide_banner",
        "-v", "info" if norm_stats is not None else "warning",
        *stats_args,
        "-drc_scale", "0",
        "-i", str(source_file),
        "-map", f"0:{stream_index}",
        "-map_metadata", "-1",
        "-af", ",".join(af_parts),
        "-ar", "48000",
        "-c:a", "flac",
        "-compression_level", "0",
        "-frame_size", "4096",
        "-bits_per_raw_sample", "24",
        "-fflags", "+bitexact",
        "-f", "flac",
        "-",
    ]
    opusenc_cmd = [
        "opusenc",
        "--vbr",
        "--bitrate", str(bitrate_kbps),
        "--discard-comments",
        "--discard-pictures",
        "-",
        str(final_opus),
    ]

    _pipe_ffmpeg_to_opusenc(
        ffmpeg_cmd=ffmpeg_cmd,
        opusenc_cmd=opusenc_cmd,
        expect_loudnorm_summary=(norm_stats is not None),
        duration_sec=duration_sec,
    )

    if source_sample_rate != 48000:
        if patch_opus_input_sample_rate(final_opus, source_sample_rate):
            print(
                f"   [Header] Tagged OpusHead Input Sample Rate = {source_sample_rate} Hz "
                f"(encoded natively at 48000 Hz, single resample)"
            )

    return final_opus, final_channels, bitrate_kbps


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    """Main batch processing logic."""
    parser = argparse.ArgumentParser(
        description=(
            "Batch processes MKV audio tracks to Opus using a streaming "
            "ffmpeg loudnorm -> opusenc -> mkvmerge pipeline."
        )
    )
    parser.add_argument(
        "--downmix",
        nargs="?",
        const="nightmode",
        default=None,
        choices=DOWNMIX_MODES,
        metavar="MODE",
        help=(
            "Downmix multi-channel (>2ch) tracks (including AAC/Opus) to stereo. "
            "Optional MODE: 'nightmode' (default, Jellyfin NightmodeDialogue), "
            "'balanced' (+6 dB dialogue lift, fuller music/ambience), or "
            "'standard' (neutral ITU/RFC 7845)."
        ),
    )
    parser.add_argument(
        "--norm-i",
        type=float,
        default=None,
        metavar="LUFS",
        help=(
            f"Target integrated loudness in LUFS "
            f"(default: {DEFAULT_DOWNMIX_NORM_I} with --downmix, {DEFAULT_NORM_I} otherwise)."
        ),
    )
    parser.add_argument(
        "--norm-tp",
        type=float,
        default=DEFAULT_NORM_TP,
        metavar="dBTP",
        help=f"True-peak ceiling in dBTP (default: {DEFAULT_NORM_TP}).",
    )
    parser.add_argument(
        "--no-norm",
        action="store_true",
        help="Disable loudness normalization completely (single-pass encode).",
    )
    args = parser.parse_args()

    # Resolve loudness target: explicit --norm-i wins; otherwise mode-appropriate default
    if args.norm_i is not None:
        norm_i = args.norm_i
    elif args.downmix is not None:
        norm_i = DEFAULT_DOWNMIX_NORM_I
    else:
        norm_i = DEFAULT_NORM_I

    has_soxr = check_tools()

    dir_completed = Path("completed")
    dir_original = Path("original")
    dir_logs = Path("conv_logs")
    current_dir = Path(".")

    files_to_process = sorted(
        f for f in current_dir.glob("*.mkv") if not f.name.startswith("temp-output-")
    )
    if not files_to_process:
        print("No MKV files found to process. Exiting.")
        return

    dir_completed.mkdir(exist_ok=True)
    dir_original.mkdir(exist_ok=True)
    dir_logs.mkdir(exist_ok=True)

    for file_path in files_to_process:
        log_file_path = dir_logs / f"{file_path.name}.log"
        log_file = open(log_file_path, "w", encoding="utf-8")
        original_stdout = sys.stdout
        original_stderr = sys.stderr
        sys.stdout = Tee(original_stdout, log_file)
        sys.stderr = Tee(original_stderr, log_file)

        intermediate_output_file = (current_dir / f"temp-output-{file_path.name}").resolve()
        source_abs = file_path.resolve()
        temp_dir: Path | None = None

        try:
            print("-" * shutil.get_terminal_size(fallback=(80, 24)).columns)
            print(f"Starting processing for: {file_path.name}")
            print(f"Log file: {log_file_path}")
            if args.no_norm:
                print("Normalization: DISABLED (--no-norm)")
            else:
                print(
                    f"Normalization target: {norm_i} LUFS  |  "
                    f"True-peak ceiling: {args.norm_tp} dBTP  |  LRA: {LOUDNESS_LRA} LU"
                )
            if args.downmix:
                print(f"Downmix mode: {args.downmix} (applies to all audio tracks with >2 channels)")

            start_time = datetime.now()
            temp_dir = Path(tempfile.mkdtemp(prefix="mkvopusenc_"))
            print(f"Temporary directory for encoded tracks: {temp_dir}")

            # --- Analyze source MKV (ffprobe + mkvmerge -J) ---
            print(f"Analyzing file: {file_path}")
            ffprobe_info = json.loads(
                run_capture([
                    "ffprobe", "-v", "quiet", "-print_format", "json",
                    "-show_streams", "-show_format", str(source_abs),
                ]).stdout
            )
            mkv_info = json.loads(
                run_capture(["mkvmerge", "-J", str(source_abs)]).stdout
            )

            audio_streams = [
                s for s in ffprobe_info.get("streams", []) if s.get("codec_type") == "audio"
            ]
            if not audio_streams:
                print(f"Warning: No audio streams found in '{file_path.name}'. Skipping file.")
                continue

            mkv_tracks_list = mkv_info.get("tracks", [])
            mkv_audio_tracks = [t for t in mkv_tracks_list if t.get("type") == "audio"]

            processed_audio_by_tid: dict[int, dict[str, Any]] = {}
            processed_audio_files: list[dict[str, Any]] = []
            tids_of_reencoded_tracks: list[str] = []

            print("\n=== Audio Track Analysis ===")
            for audio_stream_idx, stream in enumerate(audio_streams):
                stream_index = int(stream["index"])
                codec = (stream.get("codec_name") or "unknown").lower()
                channels = int(stream.get("channels") or 2)
                channel_layout = str(stream.get("channel_layout") or "")
                sample_rate = extract_stream_sample_rate(stream)

                if audio_stream_idx >= len(mkv_audio_tracks):
                    print(
                        f" -> Warning: Could not map ffprobe audio stream #{stream_index} "
                        f"to an mkvmerge track ID. Skipping this track."
                    )
                    continue

                mkv_track = mkv_audio_tracks[audio_stream_idx]
                track_id = mkv_track.get("id", -1)
                if track_id == -1:
                    print(
                        f" -> Warning: Invalid mkvmerge track ID for stream #{stream_index}. Skipping."
                    )
                    continue

                mkv_props = mkv_track.get("properties") or {}
                language = extract_track_language(mkv_props, stream)
                track_title = str(mkv_props.get("track_name") or "")
                track_delay_ms = extract_track_delay_ms(mkv_props)
                bitrate = extract_stream_bitrate_label(stream, mkv_props)
                duration_sec = extract_track_duration_sec(stream, mkv_props, mkv_info, ffprobe_info)

                layout_str = f"{channels}ch ({channel_layout})" if channel_layout else f"{channels}ch"
                track_info = (
                    f"Audio Stream #{stream_index} "
                    f"(TID: {track_id}, Codec: {codec}, Bitrate: {bitrate}, "
                    f"Channels: {layout_str}, Rate: {sample_rate} Hz)"
                )
                if track_title:
                    track_info += f", Title: '{track_title}'"
                if language != "und":
                    track_info += f", Language: {language}"
                if track_delay_ms != 0:
                    track_info += f", Delay: {track_delay_ms}ms"
                print(f"\nProcessing {track_info}")

                # Keep AAC/Opus untouched unless --downmix is enabled AND track has >2 channels
                keep_as_is = codec in {"aac", "opus"} and not (args.downmix and channels > 2)

                if keep_as_is:
                    print(f" -> Action: Remuxing track (keeping original {codec.upper()} {bitrate})")
                else:
                    bitrate_info = f"{codec.upper()} {bitrate}"
                    if codec in {"aac", "opus"}:
                        print(f" -> Action: Downmixing {channels}ch {codec.upper()} to stereo Opus ({args.downmix})")
                    else:
                        print(f" -> Action: Re-encoding '{codec}' to Opus")

                    opus_file, _, _ = convert_audio_track(
                        stream_index=stream_index,
                        channels=channels,
                        channel_layout=channel_layout,
                        source_sample_rate=sample_rate,
                        temp_dir=temp_dir,
                        source_file=source_abs,
                        downmix_mode=args.downmix,
                        bitrate_info=bitrate_info,
                        norm_i=norm_i,
                        norm_tp=args.norm_tp,
                        no_norm=args.no_norm,
                        has_soxr=has_soxr,
                        duration_sec=duration_sec,
                    )

                    entry = {
                        "TID": track_id,
                        "Path": opus_file.resolve(),
                        "Language": language,
                        "Title": track_title,
                        "Delay": track_delay_ms,
                        "Default": bool(mkv_props.get("default_track", False)),
                        "Forced": bool(mkv_props.get("forced_track", False)),
                        "HearingImpaired": mkv_props.get("flag_hearing_impaired"),
                        "VisualImpaired": mkv_props.get("flag_visual_impaired"),
                        "Commentary": mkv_props.get("flag_commentary"),
                        "Original": mkv_props.get("flag_original"),
                    }
                    processed_audio_files.append(entry)
                    processed_audio_by_tid[track_id] = entry
                    tids_of_reencoded_tracks.append(str(track_id))

            # --- Construct and Execute Final mkvmerge Command ---
            print("\n=== Final MKV Creation ===")
            print("Assembling final mkvmerge command...")
            mkvmerge_args = ["mkvmerge", "-o", str(intermediate_output_file)]

            if not processed_audio_files:
                # Always remux even when all audio is already AAC/Opus to repair container/header metadata
                print(" -> All audio tracks are already in target format. Performing a clean remux.")
                mkvmerge_args.append(str(source_abs))
            else:
                if len(tids_of_reencoded_tracks) == len(mkv_audio_tracks):
                    mkvmerge_args.append("--no-audio")
                else:
                    mkvmerge_args.extend(["--audio-tracks", "!" + ",".join(tids_of_reencoded_tracks)])
                mkvmerge_args.append(str(source_abs))

                # Input file index 0 is source_abs; replacement Opus files are indices 1..N
                tid_to_input_idx: dict[int, int] = {}
                for input_idx, file_info in enumerate(processed_audio_files, start=1):
                    tid_to_input_idx[file_info["TID"]] = input_idx
                    mkvmerge_args.extend(["--language", f"0:{file_info['Language']}"])
                    if file_info["Title"]:
                        mkvmerge_args.extend(["--track-name", f"0:{file_info['Title']}"])
                    mkvmerge_args.extend(["--default-track-flag", f"0:{1 if file_info['Default'] else 0}"])
                    mkvmerge_args.extend(["--forced-display-flag", f"0:{1 if file_info['Forced'] else 0}"])
                    if file_info["HearingImpaired"] is not None:
                        mkvmerge_args.extend(["--hearing-impaired-flag", f"0:{1 if file_info['HearingImpaired'] else 0}"])
                    if file_info["VisualImpaired"] is not None:
                        mkvmerge_args.extend(["--visual-impaired-flag", f"0:{1 if file_info['VisualImpaired'] else 0}"])
                    if file_info["Commentary"] is not None:
                        mkvmerge_args.extend(["--commentary-flag", f"0:{1 if file_info['Commentary'] else 0}"])
                    if file_info["Original"] is not None:
                        mkvmerge_args.extend(["--original-flag", f"0:{1 if file_info['Original'] else 0}"])
                    if file_info["Delay"] != 0:
                        mkvmerge_args.extend(["--sync", f"0:{file_info['Delay']}"])
                    mkvmerge_args.append(str(file_info["Path"]))

                # Restore exact original track order
                track_order_items = []
                for t in mkv_tracks_list:
                    tid = t.get("id")
                    if tid in tid_to_input_idx:
                        track_order_items.append(f"{tid_to_input_idx[tid]}:0")
                    elif tid is not None:
                        track_order_items.append(f"0:{tid}")
                if track_order_items:
                    mkvmerge_args.extend(["--track-order", ",".join(track_order_items)])

            print("Executing mkvmerge...")
            run_mkvmerge(mkvmerge_args)
            print("MKV creation complete.")

            # --- Move files to their final destinations ---
            print("\n=== File Management ===")
            dest_completed = dir_completed / file_path.name
            dest_original = dir_original / file_path.name
            print(f"Moving processed file to: {dest_completed}")
            shutil.move(str(intermediate_output_file), dest_completed)
            print(f"Moving original file to: {dest_original}")
            shutil.move(str(file_path), dest_original)

            runtime = datetime.now() - start_time
            print(f"\nTotal processing time: {str(runtime).split('.')[0]}")

        except Exception as exc:
            print(f"\nAn error occurred while processing '{file_path.name}': {exc}", file=sys.stderr)
            if intermediate_output_file.exists():
                intermediate_output_file.unlink()

        finally:
            print("\n=== Cleanup ===")
            print("Cleaning up temporary files...")
            if temp_dir is not None and temp_dir.exists():
                shutil.rmtree(temp_dir)
            print("Temporary directory removed.")

            sys.stdout = original_stdout
            sys.stderr = original_stderr
            log_file.close()


if __name__ == "__main__":
    main()
