#!/usr/bin/env python3
"""
Batch processes or downmixes MKV audio tracks to Opus using a clean,
zero-temp-FLAC streaming pipeline (ffmpeg -> opusenc -> mkvmerge).

Behavior:
- Scans the current directory for *.mkv files (ignoring temp-output-*).
- Keeps AAC and Opus untouched unless downmix or an applicable audio filter
  is requested. Preserved surround layouts incompatible with Opus are remuxed.
- Other audio tracks stream to Opus VBR. Optional restoration runs before
  downmix, and optional compression and limiting apply to mono/stereo output.
- Two-pass EBU R128 normalization measures the filtered signal, then applies
  linear gain. If peaks would exceed --norm-tp, the target is auto-lowered
  instead. Defaults: -23.0 LUFS (no downmix), -18.0 LUFS (nightmode/balanced),
  -20.0 LUFS (standard/lfe), -1.5 dBTP ceiling. Skip with --no-norm.
- Optional stereo downmix profiles, including 'lfe' (zero-phase 120 Hz
  4th-order Butterworth LFE low-pass + LFE-preserving fold-down matrix).
- Post-encode verification (default on, --no-verify to skip) re-measures every
  encoded Opus track and warns about clipping risk, loudness drift, silence/
  corruption and duration mismatches. Checks final MKV audio streams and A/V starts.
- Single high-quality 48 kHz resampling (soxr when available, skipped for
  native 48 kHz sources) with RFC 7845 OpusHead Input Sample Rate tagging so
  the MKV header displays the source rate.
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
from typing import Any, NamedTuple

# ---------------------------------------------------------------------------
# Loudness normalization & Opus encoding constants
# ---------------------------------------------------------------------------
# Two-pass EBU R128 normalization lowers the target when the measured peaks
# leave insufficient headroom for linear gain. DRC is a separate opt-in stage.
DEFAULT_NORM_I = -23.0  # No downmix: EBU R128 programme loudness for surround/film
DEFAULT_NORM_I_BY_DOWNMIX = {
    # Dialogue-forward stereo for TV / laptop / late-night listening: surrounds
    # and LFE are attenuated, so the peak-to-loudness ratio is low enough for -18.
    "nightmode": -18.0,
    "balanced": -18.0,
    # Full-range cinematic fold-downs (keep surround energy, 'lfe' keeps the
    # LFE): 2 dB more peak headroom so typical film PLRs (18-20 dB) still reach
    # the target linearly instead of being auto-lowered title by title.
    "standard": -20.0,
    "lfe": -20.0,
}
# True-peak ceiling. Measured Opus overshoot on band-limited programme material
# is ~0.1-0.7 dB (up to ~2 dB only on pathological full-band 20 kHz+ content),
# so -1.5 dBTP keeps the decoded output below 0 dBTP in practice while costing
# only 0.5 dB of loudness versus the -1.0 dBTP streaming norm. The post-encode
# verification pass flags the rare tracks that still overshoot.
DEFAULT_NORM_TP = -1.5
NORM_I_RANGE = (-70.0, -5.0)   # Accepted --norm-i values (LUFS)
NORM_TP_RANGE = (-20.0, 0.0)   # Accepted --norm-tp values (dBTP)
SILENCE_GATE_LUFS = -70.0      # BS.1770 absolute gate: ebur128 reports -70.0 when nothing passes
MIN_GAIN_DB = 1e-4             # Below this, Pass 2 skips the volume filter entirely

# Post-encode verification thresholds
VERIFY_TP_OVERSHOOT_DB = 1.0       # Warn when post-Opus TP > --norm-tp + this (normal overshoot is 0.1-0.7 dB)
VERIFY_LOUDNESS_TOLERANCE_LU = 1.0 # Warn when post-Opus I deviates from the effective target by more
VERIFY_DURATION_TOLERANCE_SEC = 0.25
VERIFY_AV_START_TOLERANCE_SEC = 0.050

# 'lfe' downmix: zero-phase 4th-order Butterworth magnitude response, -3 dB at 120 Hz.
LFE_LOWPASS_HZ = 120
LFE_LOWPASS_DELAY_SEC = 0.04  # Half FIR length; firequalizer emits this much pre-ringing at negative PTS

# Quality-first Opus VBR bitrates (kbps): ~64 kbps per full-range channel
OPUS_BITRATE_BY_CHANNELS = {
    1: 64,   # Mono (transparent)
    2: 128,  # Stereo (transparent sweet spot)
    3: 192,  # 3.0
    4: 256,  # quad
    5: 320,  # 5.0 (5 full-range channels)
    6: 320,  # 5.1 (opusenc default; matches stereo 128k parity)
    7: 384,  # 6.1 (6 full-range channels)
    8: 448,  # 7.1 (7 full-range channels; above opusenc 416k default)
}

DOWNMIX_MODES = ("nightmode", "balanced", "standard", "lfe")

AUDIO_DRC_PRESETS = {
    # threshold, ratio, attack (ms), release (ms)
    "mild": ("0.177", "1.5", 20, 250),
    "moderate": ("0.125", "2.5", 15, 220),
    "strong": ("0.063", "4.0", 10, 200),
}
AUDIO_RESTORE_FILTERS = {
    "declick": "adeclick",
    "declip": "adeclip",
    "fft": "afftdn=noise_reduction=10:noise_floor=-50",
    "nlmeans": "anlmdn=strength=0.00001:patch=0.002:research=0.006",
}

# FFmpeg standard channel layouts (`ffmpeg -layouts`) -> channel names in order.
_NAMED_LAYOUT_CHANNELS: dict[str, tuple[str, ...]] = {
    name: tuple(decomposition.split("+"))
    for name, decomposition in (
        ("mono", "FC"),
        ("stereo", "FL+FR"),
        ("2.1", "FL+FR+LFE"),
        ("3.0", "FL+FR+FC"),
        ("3.0(back)", "FL+FR+BC"),
        ("4.0", "FL+FR+FC+BC"),
        ("quad", "FL+FR+BL+BR"),
        ("quad(side)", "FL+FR+SL+SR"),
        ("3.1", "FL+FR+FC+LFE"),
        ("5.0", "FL+FR+FC+BL+BR"),
        ("5.0(back)", "FL+FR+FC+BL+BR"),
        ("5.0(side)", "FL+FR+FC+SL+SR"),
        ("4.1", "FL+FR+FC+LFE+BC"),
        ("5.1", "FL+FR+FC+LFE+BL+BR"),
        ("5.1(back)", "FL+FR+FC+LFE+BL+BR"),
        ("5.1(side)", "FL+FR+FC+LFE+SL+SR"),
        ("6.0", "FL+FR+FC+BC+SL+SR"),
        ("6.0(front)", "FL+FR+FLC+FRC+SL+SR"),
        ("3.1.2", "FL+FR+FC+LFE+TFL+TFR"),
        ("hexagonal", "FL+FR+FC+BL+BR+BC"),
        ("6.1", "FL+FR+FC+LFE+BC+SL+SR"),
        ("6.1(back)", "FL+FR+FC+LFE+BL+BR+BC"),
        ("6.1(front)", "FL+FR+LFE+FLC+FRC+SL+SR"),
        ("7.0", "FL+FR+FC+BL+BR+SL+SR"),
        ("7.0(front)", "FL+FR+FC+FLC+FRC+SL+SR"),
        ("7.1", "FL+FR+FC+LFE+BL+BR+SL+SR"),
        ("7.1(wide)", "FL+FR+FC+LFE+BL+BR+FLC+FRC"),
        ("7.1(wide-side)", "FL+FR+FC+LFE+FLC+FRC+SL+SR"),
        ("5.1.2", "FL+FR+FC+LFE+SL+SR+TFL+TFR"),
        ("5.1.2(back)", "FL+FR+FC+LFE+BL+BR+TFL+TFR"),
        ("octagonal", "FL+FR+FC+BL+BR+BC+SL+SR"),
        ("hexadecagonal", "FL+FR+FC+BL+BR+BC+SL+SR+TFL+TFC+TFR+TBL+TBC+TBR+WL+WR"),
        ("22.2", "FL+FR+FC+LFE+BL+BR+FLC+FRC+BC+SL+SR+TC+TFL+TFC+TFR+TBL+TBC+TBR+LFE2+TSL+TSR+BFC+BFL+BFR"),
        ("cube", "FL+FR+BL+BR+TFL+TFR+TBL+TBR"),
        ("5.1.4", "FL+FR+FC+LFE+SL+SR+TFL+TFR+TBL+TBR"),
        ("5.1.6", "FL+FR+FC+LFE+SL+SR+TC+TFL+TFC+TFR+TBL+TBR"),
        ("7.1.2", "FL+FR+FC+LFE+BL+BR+SL+SR+TFL+TFR"),
        ("7.1.4", "FL+FR+FC+LFE+BL+BR+SL+SR+TFL+TFR+TBL+TBR"),
        ("7.1.6", "FL+FR+FC+LFE+BL+BR+SL+SR+TC+TFL+TFC+TFR+TBL+TBR"),
        ("7.2.3", "FL+FR+FC+LFE+BL+BR+SL+SR+TFL+TFR+TBC+LFE2"),
        ("9.1.4", "FL+FR+FC+LFE+BL+BR+FLC+FRC+SL+SR+TFL+TFR+TBL+TBR"),
        ("9.1.6", "FL+FR+FC+LFE+BL+BR+FLC+FRC+SL+SR+TFL+TFR+TBL+TBR+TSL+TSR"),
    )
}
_KNOWN_CHANNEL_NAMES = frozenset(
    "FL FR FC LFE BL BR FLC FRC BC SL SR TC TFL TFC TFR TBL TBC TBR DL DR WL WR "
    "SDL SDR LFE2 TSL TSR BFC BFL BFR SSL SSR TTL TTR BIL BIR".split()
)
# Horizontal speakers covered by the downmix matrices, including optional LFE.
_LFE_MATRIX_CHANNELS = frozenset({"FL", "FR", "FC", "LFE", "FLC", "FRC", "SL", "SR", "BL", "BR", "BC"})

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


def _load_ffmpeg_layouts() -> None:
    """Use the installed FFmpeg speaker definitions (5.1.2/5.1.4 vary by version)."""
    try:
        listing = run_capture(["ffmpeg", "-hide_banner", "-layouts"]).stdout
    except (OSError, subprocess.CalledProcessError):
        return  # Keep the built-in layout table.
    for line in listing.splitlines():
        fields = line.split()
        if len(fields) == 2 and "+" in fields[1]:
            names = tuple(fields[1].split("+"))
            if _KNOWN_CHANNEL_NAMES.issuperset(names):
                _NAMED_LAYOUT_CHANNELS[fields[0].lower()] = names


def parse_audio_restore(value: str) -> tuple[str, ...]:
    tokens = {token.strip().lower() for token in value.split(",")}
    if tokens - AUDIO_RESTORE_FILTERS.keys():
        raise argparse.ArgumentTypeError("choose a comma-separated list from declick,declip,fft,nlmeans")
    return tuple(name for name in AUDIO_RESTORE_FILTERS if name in tokens)


def check_audio_filters(audio_drc: str, audio_restore: tuple[str, ...]) -> None:
    """Fail before processing any files if a requested FFmpeg filter is missing."""
    required = {"acompressor", "alimiter"} if audio_drc != "off" else set()
    required.update(AUDIO_RESTORE_FILTERS[token].split("=")[0] for token in audio_restore)
    if not required:
        return
    try:
        listing = run_capture(["ffmpeg", "-hide_banner", "-filters"]).stdout
    except (OSError, subprocess.CalledProcessError) as exc:
        sys.exit(f"Could not list FFmpeg filters ({exc}).")
    available = {
        fields[1] for line in listing.splitlines()
        if len(fields := line.split()) >= 3 and "->" in fields[2]
    }
    missing = sorted(required - available)
    if missing:
        sys.exit(f"Missing requested FFmpeg audio filters: {', '.join(missing)}.")


def check_tools(audio_drc: str = "off", audio_restore: tuple[str, ...] = ()) -> bool:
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
    check_audio_filters(audio_drc, audio_restore)
    _load_ffmpeg_layouts()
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

_EBUR128_SUMMARY_RE = re.compile(r"\[Parsed_ebur128_\d+ @ [^\]]*\] Summary:")
_EBUR128_FIELD_RES = {
    "i": re.compile(r"^\s*I:\s+(\S+)\s+LUFS", re.MULTILINE),
    "thresh": re.compile(r"^\s*Threshold:\s+(\S+)\s+LUFS", re.MULTILINE),
    "lra": re.compile(r"^\s*LRA:\s+(\S+)\s+LU\b", re.MULTILINE),
    "tp": re.compile(r"^\s*Peak:\s+(\S+)\s+dBFS", re.MULTILINE),
}


def _ebur128_meter(is_mono: bool) -> str:
    """EBU R128 meter (integrated, LRA, 4x-oversampled true peak) for -f null passes.

    framelog=verbose keeps the per-100 ms frame log below ffmpeg's -v info level;
    only the end-of-stream summary is printed. Mono is measured as dual-mono so a
    mono dialogue track lands at the same perceived loudness on stereo speakers.
    """
    return "ebur128=peak=true:framelog=verbose" + (":dualmono=true" if is_mono else "")


def _finite_float(value: Any, fallback: float | None) -> float | None:
    """Returns fallback if value is NaN, ±inf, or unparseable."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return fallback
    return number if math.isfinite(number) else fallback


def _parse_ebur128_summary(stderr_output: str) -> dict[str, float | None]:
    """Extracts integrated loudness, LRA, threshold and true peak from ebur128's summary.

    Only the text after the *last* '[Parsed_ebur128_N @ ...] Summary:' marker is
    parsed, so filenames echoed in ffmpeg's input banner can never be mistaken for
    meter output. Integrated loudness at/below the -70 LUFS absolute gate (nothing
    gated in: silent or near-silent track) and non-finite values map to None.
    """
    matches = list(_EBUR128_SUMMARY_RE.finditer(stderr_output))
    if not matches:
        raise ValueError("No ebur128 summary found in ffmpeg stderr.")
    block = stderr_output[matches[-1].end():]

    values: dict[str, float | None] = {}
    for key, pattern in _EBUR128_FIELD_RES.items():
        m = pattern.search(block)
        if not m:
            raise ValueError(f"ebur128 summary is missing the '{key}' field.")
        values[key] = _finite_float(m.group(1), None)

    integrated = values["i"]
    if integrated is not None and integrated <= SILENCE_GATE_LUFS + 0.05:
        values["i"] = None
    return values


def plan_linear_gain(
    measured_i: float | None,
    measured_tp: float | None,
    norm_i: float,
    norm_tp: float,
) -> dict[str, Any] | None:
    """Plans Pass 2's single linear gain from Pass 1 measurements.

    gain = min(norm_i - measured_i, norm_tp - measured_tp): the loudness target is
    reached exactly when the true peak allows it; otherwise the target is lowered
    to measured_i + gain so peaks land on the ceiling with zero compression.
    Returns None when the measurement cannot support a safe gain (silent track or
    non-finite true peak).
    """
    if measured_i is None or not math.isfinite(measured_i):
        return None
    if measured_tp is None or not math.isfinite(measured_tp):
        return None
    needed_gain = norm_i - measured_i
    max_linear_gain = norm_tp - measured_tp
    gain_db = min(needed_gain, max_linear_gain)
    if abs(gain_db) < MIN_GAIN_DB:
        gain_db = 0.0
    return {
        "gain_db": gain_db,
        "needed_gain": needed_gain,
        "max_linear_gain": max_linear_gain,
        "auto_lowered": needed_gain > max_linear_gain,
        "effective_target": measured_i + gain_db,
        "expected_tp": measured_tp + gain_db,
    }


# ---------------------------------------------------------------------------
# Downmix & bitrate helpers
# ---------------------------------------------------------------------------

def get_opus_bitrate_kbps(channels: int) -> int:
    """Returns the target Opus VBR bitrate (in kbps) for the given channel count."""
    if channels in OPUS_BITRATE_BY_CHANNELS:
        return OPUS_BITRATE_BY_CHANNELS[channels]
    return max(64, min(channels * 64, 512))


def layout_channel_names(channel_layout: str | None, channels: int | None = None) -> tuple[str, ...] | None:
    """Resolve an ffprobe channel_layout string to its ordered channel names.

    Handles FFmpeg's named layouts ('5.1(side)', '7.1', ...) and explicit channel
    lists ('FL+FR+FC+LFE+SL+SR' or '6 channels (FL+FR+...)'). Returns None for
    unnamed/unknown layouts ('unknown', '6 channels', '').
    """
    raw = (channel_layout or "").strip()
    named = _NAMED_LAYOUT_CHANNELS.get(raw.lower())
    if named is not None:
        return named if channels is None or len(named) == channels else None
    m = re.fullmatch(r"(?:\d+\s+channels\s*\(\s*)?([A-Za-z0-9]+(?:\+[A-Za-z0-9]+)+)\s*\)?", raw)
    if m:
        names = tuple(token.upper() for token in m.group(1).split("+"))
        if (channels is None or len(names) == channels) and all(name in _KNOWN_CHANNEL_NAMES for name in names):
            return names
    return None


def plan_opus_surround_layout(channel_layout: str, channels: int) -> tuple[str, str, str | None]:
    """Return (action, output layout, filter) for the FLAC -> Opus family 1 path."""
    canonical = {3: "3.0", 4: "quad", 5: "5.0", 6: "5.1", 7: "6.1", 8: "7.1"}.get(channels)
    names = layout_channel_names(channel_layout)
    if not canonical or (names and len(names) != channels):
        return "remux", channel_layout, None
    if not names:
        return "unknown", channel_layout, None
    target = _NAMED_LAYOUT_CHANNELS[canonical]
    if names == target:
        return "native", canonical, None

    # Only a single surround pair can be relabeled. In 6.1(back) BC must
    # move ahead of BL/BR to occupy the BC slot of the canonical 6.1 mask.
    alternate = {4: "quad(side)", 5: "5.0(side)", 6: "5.1(side)", 7: "6.1(back)"}.get(channels)
    if set(names) == set(target):
        order = target
    elif alternate and set(names) == set(_NAMED_LAYOUT_CHANNELS[alternate]):
        aliases = {"SL": "BL", "SR": "BR"} if channels == 7 else {"BL": "SL", "BR": "SR"}
        order = tuple(aliases.get(name, name) for name in target)
    else:
        return "remux", channel_layout, None
    mapping = "|".join(str(names.index(name)) for name in order)
    return "channelmap", canonical, f"channelmap={mapping}:{canonical}"


class AudioTrackPlan(NamedTuple):
    """Expected output for one source stream, in original audio track order."""

    keep_as_is: bool
    channels: int
    layout: str
    channelmap: str | None
    audio_drc: str


def plan_audio_track(
    codec: str,
    channels: int,
    channel_layout: str,
    downmix_mode: str | None,
    audio_drc: str,
    audio_restore: tuple[str, ...],
) -> AudioTrackPlan:
    """Resolve the actual output speakers and filters before deciding whether to encode."""
    if channels > 2 and downmix_mode is not None:
        return AudioTrackPlan(False, 2, "stereo", None, audio_drc)

    keep_codec = codec in {"aac", "opus"}
    layout, channelmap = channel_layout, None
    if channels > 2:
        if audio_drc != "off":
            print(" - Skipping --audio-drc for surround output to avoid linking gain to LFE.")
            audio_drc = "off"
        if keep_codec and not audio_restore:
            return AudioTrackPlan(True, channels, channel_layout, None, "off")
        action, layout, channelmap = plan_opus_surround_layout(channel_layout, channels)
        description = f"{codec.upper()} {channels}ch ({channel_layout or 'unreported layout'})"
        if action == "remux" or (action == "unknown" and keep_codec):
            reason = "incompatible with Opus mapping family 1" if action == "remux" else "unknown speaker order"
            bypass = ", bypassing audio filters" if audio_restore else ""
            print(
                f" - WARNING: {description}: {reason}. Remuxing untouched{bypass}.",
                file=sys.stderr,
            )
            return AudioTrackPlan(True, channels, channel_layout, None, "off")
        if action == "unknown":
            print(
                f" - WARNING: Unknown speaker order for {description}. Cannot confirm Opus mapping.",
                file=sys.stderr,
            )

    if keep_codec and not audio_restore and audio_drc == "off":
        return AudioTrackPlan(True, channels, channel_layout, None, "off")
    return AudioTrackPlan(False, channels, layout, channelmap, audio_drc)


def _lfe_lowpass_chain(channel_selector: str) -> str:
    """Zero-phase 120 Hz 4th-order Butterworth low-pass applied to the LFE channel only.

    - asetpts=PTS-STARTPTS rebases the track to t=0 first. zero_phase=on emits
      LFE_LOWPASS_DELAY_SEC of pre-ringing at negative PTS which atrim=start=0
      removes; without the rebase a track starting at +0.5 s would keep that
      pre-ringing (+40 ms A/V offset in the FLAC pipe) and a track starting at a
      negative PTS would lose real audio. Container delays are re-applied by
      mkvmerge --sync, so rebasing does not move the track.
    - The muted first amix input limits the filtered branch to the exact input
      length, discarding the matching FIR tail without needing container metadata.
    - channel_selector is 'eq(chid,3)' (AV_CHAN_LOW_FREQUENCY) for named layouts
      or 'eq(ch,3)' (positional) for unnamed layouts, whose chid is AV_CHAN_NONE.
    - Non-LFE channels get a unity-gain (pure delay) FIR, so they pass unchanged.
    """
    gain = f"1/sqrt(1+(f/{LFE_LOWPASS_HZ})^8)"
    return (
        "asetpts=PTS-STARTPTS,asplit[duration][signal];"
        f"[signal]firequalizer=gain='if({channel_selector},{gain},1)'"
        f":scale=linlin:multi=on:delay={LFE_LOWPASS_DELAY_SEC}:fixed=on:zero_phase=on,"
        "atrim=start=0[filtered];"
        "[duration][filtered]amix=duration=first:weights='0 1':normalize=0"
    )


def _build_lfe_downmix_filter(channels: int, channel_layout: str, float_headroom: bool) -> str:
    """LFE-preserving stereo fold-down ('--downmix lfe').

    Matrix per side: 1.0*front + 0.707*FC + 1.0*front-wide + 0.707*side + 0.707*back
    + 0.5*BC + 0.8*LFE (LFE low-passed at 120 Hz first). Channels absent from the
    layout are ignored by pan. With float_headroom the pan uses '=' (no
    renormalization): the float sum may exceed 0 dBFS, Pass 1 measures that true
    peak and Pass 2's linear gain brings it back under --norm-tp. Without a
    following measured gain (--no-norm / silent-track fallback) it uses '<' so
    24-bit output cannot clip.
    """
    op = "=" if float_headroom else "<"
    # Float pipeline: pan in an integer sample format would clip/renormalize in int math.
    chain = ["aformat=sample_fmts=fltp"]

    names = layout_channel_names(channel_layout, channels)
    if names is not None:
        if "LFE" in names:
            chain.append(_lfe_lowpass_chain("eq(chid,3)"))
        chain.append(
            f"pan=stereo"
            f"|FL{op}1.0*FL+0.707*FC+1.0*FLC+0.707*SL+0.707*BL+0.5*BC+0.8*LFE"
            f"|FR{op}1.0*FR+0.707*FC+1.0*FRC+0.707*SR+0.707*BR+0.5*BC+0.8*LFE"
        )
        return ",".join(chain)

    # Positional fallbacks when channel_layout is omitted in container metadata
    # (same channel-order assumptions as the other modes: 7.1 / 5.1 / 5.0).
    if channels == 8:
        chain.append(_lfe_lowpass_chain("eq(ch,3)"))
        chain.append(
            f"pan=stereo|c0{op}1.0*c0+0.707*c2+0.707*c4+0.707*c6+0.8*c3"
            f"|c1{op}1.0*c1+0.707*c2+0.707*c5+0.707*c7+0.8*c3"
        )
        return ",".join(chain)
    if channels == 6:
        chain.append(_lfe_lowpass_chain("eq(ch,3)"))
        chain.append(
            f"pan=stereo|c0{op}1.0*c0+0.707*c2+0.707*c4+0.8*c3"
            f"|c1{op}1.0*c1+0.707*c2+0.707*c5+0.8*c3"
        )
        return ",".join(chain)
    if channels == 5:
        chain.append(f"pan=stereo|c0{op}1.0*c0+0.707*c2+0.707*c3|c1{op}1.0*c1+0.707*c2+0.707*c4")
        return ",".join(chain)

    # Generic fallback for exotic unnamed layouts (consistent with other modes)
    return "aresample=ochl=stereo"


def downmix_unmixed_channels(names: tuple[str, ...], mode: str) -> list[str]:
    """Report omitted speakers, including LFE except in full-range or 2.1 mixes."""
    keep_lfe = mode == "lfe" or (mode != "nightmode" and set(names) == {"FL", "FR", "LFE"})
    return [name for name in names if name not in _LFE_MATRIX_CHANNELS or (name == "LFE" and not keep_lfe)]


def build_downmix_filter(
    channels: int,
    channel_layout: str,
    mode: str,
    float_headroom: bool = False,
) -> str:
    """Build a renormalized stereo pan from horizontal speakers present on each side."""
    if mode == "lfe":
        return _build_lfe_downmix_filter(channels, channel_layout, float_headroom)

    names = layout_channel_names(channel_layout, channels)
    positional = names is None
    if names is None:
        assumed = {5: "5.0", 6: "5.1", 8: "7.1"}.get(channels)
        if not assumed:
            return "aresample=ochl=stereo"
        names = _NAMED_LAYOUT_CHANNELS[assumed]

    # Front, single surround, paired surrounds, back center, quad surround, 2.1 LFE.
    front, single, paired, back_center, quad, bass = {
        "nightmode": ("0.30", "0.30", "0.30", "0.212", "0.50", None),
        "balanced":  ("0.50", "0.40", "0.35", "0.28", "0.707", "0.20"),
        "standard":  (None, "0.707", "0.50", "0.50", "0.707", "0.50"),
    }[mode]

    def side_mix(side: str) -> str:
        main, wide = "F" + side, "F" + side + "C"
        center = "FC" if "FC" in names else wide if wide in names else None
        surrounds = [sp for sp in ("S" + side, "B" + side, wide) if sp in names and sp != center]
        weight = paired if len(surrounds) > 1 else single if center else quad
        terms = []

        def add(speaker: str | None, coefficient: str | None = None) -> None:
            if speaker is not None and speaker in names:
                label = f"c{names.index(speaker)}" if positional else speaker
                terms.append(f"{coefficient}*{label}" if coefficient else label)

        if mode == "standard":
            add(main)
            add(center, "0.707")
        else:
            add(center)
            add(main, front if center else None)
        for speaker in surrounds:
            add(speaker, weight)
        add("BC", back_center)
        if bass and set(names) == {"FL", "FR", "LFE"}:
            add("LFE", bass)
        return "+".join(terms) or "0*" + names[0]

    left, right = ("c0", "c1") if positional else ("FL", "FR")
    return f"pan=stereo|{left}<{side_mix('L')}|{right}<{side_mix('R')}"


def _build_resample_filter(has_soxr: bool) -> str:
    """Single-step resample to 48 kHz for Opus encoding."""
    if has_soxr:
        return "aresample=48000:resampler=soxr:precision=28"
    return "aresample=48000"


def _restore_delay_sec(audio_restore: tuple[str, ...], sample_rate: int) -> float:
    """Match FFmpeg's whole-sample lookahead before resampling to 48 kHz."""
    # afftdn buffers two 12.5 ms hops. anlmdn rounds patch and research separately.
    samples = 2 * (sample_rate // 80) if "fft" in audio_restore else 0
    if "nlmeans" in audio_restore:
        samples += round(sample_rate * 0.002) + round(sample_rate * 0.006)
    return samples / sample_rate


def build_audio_pre_gain_filters(
    layout_filter: str | None,
    audio_restore: tuple[str, ...],
    audio_drc: str,
    source_sample_rate: int,
    has_soxr: bool,
) -> list[str]:
    """Common Pass 1 and Pass 2 signal path, up to the meter or gain stage."""
    filters = []
    if audio_restore or audio_drc != "off" or layout_filter or source_sample_rate != 48000:
        filters.append("aformat=sample_fmts=fltp")
    delay_sec = _restore_delay_sec(audio_restore, source_sample_rate)
    if delay_sec:
        # Pad the input so the denoisers flush real audio through the end of the track.
        filters.extend(["asetpts=PTS-STARTPTS", f"apad=pad_dur={delay_sec:.6f}"])
    filters.extend(spec for name, spec in AUDIO_RESTORE_FILTERS.items() if name in audio_restore)
    if delay_sec:
        filters.extend([f"atrim=start={delay_sec:.6f}", "asetpts=PTS-STARTPTS"])
    if layout_filter:
        # Reuse the float conversion and timestamp reset for the standalone LFE chain.
        if layout_filter.startswith("aformat=sample_fmts=fltp,"):
            layout_filter = layout_filter.split(",", 1)[1]
        if delay_sec and layout_filter.startswith("asetpts=PTS-STARTPTS,"):
            layout_filter = layout_filter.split(",", 1)[1]
        filters.append(layout_filter)
    if audio_drc != "off":
        threshold, ratio, attack, release = AUDIO_DRC_PRESETS[audio_drc]
        filters.append(
            f"acompressor=threshold={threshold}:ratio={ratio}:attack={attack}:release={release}"
            ":makeup=1:knee=2.82843:detection=rms:link=average"
        )
    if source_sample_rate != 48000:
        filters.append(_build_resample_filter(has_soxr))
    return filters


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
    track_only: bool = False,
) -> float | None:
    """Best-effort audio track duration in seconds from ffprobe + mkvmerge -J.

    With track_only=True, container-level durations (which may belong to a longer
    video track) are not used as a fallback.
    """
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
    if track_only:
        return None
    container_ns =(mkv_info.get("container") or {}).get("properties", {}).get("duration")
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


def source_duration_candidates(track_duration_sec: float | None, track_delay_ms: int) -> list[float]:
    """Plausible source track lengths for the post-encode duration check.

    mkvmerge's DURATION statistics tag is the track's own length, while ffmpeg's
    Matroska muxer writes the track's *end* timestamp (length + start delay), so
    for delayed tracks both interpretations are accepted.
    """
    if not track_duration_sec or track_duration_sec <= 0:
        return []
    candidates = [track_duration_sec]
    delay_sec = track_delay_ms / 1000.0
    if delay_sec > 0 and track_duration_sec - delay_sec > 0:
        candidates.append(track_duration_sec - delay_sec)
    return candidates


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

def _run_ffmpeg_analysis(
    ffmpeg_args: list[str],
    label: str,
    duration_sec: float | None = None,
) -> tuple[int, str]:
    """Runs an analysis-only ffmpeg command (`-f null`) with a live TTY progress bar.

    Returns (exit code, full stderr text).
    """
    progress = _AudioProgress(label, duration_sec=duration_sec)
    stats_args = ["-stats", "-stats_period", "0.25"] if progress.tty else ["-nostats"]
    ff_proc = subprocess.Popen(
        ["ffmpeg", "-hide_banner", "-v", "info", *stats_args, *ffmpeg_args],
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

    return ff_rc, b"".join(stderr_chunks).decode("utf-8", errors="replace")


def _fmt_level(value: float | None, unit: str, fmt: str = ".1f") -> str:
    return f"{value:{fmt}} {unit}" if value is not None else f"-inf {unit}"


def _measure_loudness(
    source_file: Path,
    stream_index: int,
    pre_gain_filters: list[str],
    is_mono: bool,
    duration_sec: float | None = None,
) -> dict[str, float | None] | None:
    """Pass 1: EBU R128 integrated loudness, LRA and true peak of exactly what Pass 2 encodes.

    The downmix filter (if any) runs before the meter, in float, so downmix peaks
    above 0 dBFS are measured unclipped. Returns {'i', 'tp', 'lra', 'thresh'} with
    'i' = None for silent/near-silent tracks, or None if the meter output could
    not be parsed.
    """
    af_chain = ",".join([*pre_gain_filters, _ebur128_meter(is_mono)])

    mono_note = " (mono measured as dual-mono)" if is_mono else ""
    print(f"   [Norm] Pass 1 — measuring loudness, true peak & LRA (EBU R128){mono_note}...")
    ff_rc, stderr_text = _run_ffmpeg_analysis(
        [
            "-drc_scale", "0",
            "-i", str(source_file),
            "-map", f"0:{stream_index}",
            "-af", af_chain,
            "-f", "null", "-",
        ],
        label="Pass 1",
        duration_sec=duration_sec,
    )
    if ff_rc != 0:
        for line in _clean_console_lines(stderr_text)[-20:]:
            print(f"   [ffmpeg] {line}", file=sys.stderr)
        raise RuntimeError(f"ffmpeg Pass 1 failed with exit code {ff_rc}.")

    try:
        stats = _parse_ebur128_summary(stderr_text)
    except ValueError as exc:
        print(
            f"   [Norm] WARNING: Could not parse the ebur128 summary ({exc}). "
            f"Encoding without gain adjustment.",
            file=sys.stderr,
        )
        return None

    print(
        f"   [Norm] Measured: I={_fmt_level(stats['i'], 'LUFS')}, "
        f"TP={_fmt_level(stats['tp'], 'dBTP')}, LRA={_fmt_level(stats['lra'], 'LU')}"
    )
    return stats


def _probe_duration_sec(media_path: Path) -> float | None:
    """Container duration of a single-stream file (e.g. Ogg Opus) via ffprobe."""
    try:
        res = run_capture(
            ["ffprobe", "-v", "error", "-show_entries", "format=duration",
             "-of", "default=noprint_wrappers=1:nokey=1", str(media_path)],
            check=False,
        )
    except OSError:
        return None
    return _finite_float(res.stdout.strip(), None)


def evaluate_verification(
    post_i: float | None,
    post_tp: float | None,
    encoded_duration: float | None,
    *,
    norm_tp: float,
    expected_i: float | None,
    source_silent: bool | None,
    source_durations: list[float],
    limiter: bool = False,
) -> tuple[list[str], list[str]]:
    """Turns post-Opus measurements into (warnings, notes).

    expected_i is the effective loudness target when a Pass 2 gain was applied
    (None with --no-norm or when no gain could be planned); only then are the
    --norm-tp overshoot and loudness-drift checks meaningful. source_silent is
    True/False from Pass 1, or None when unknown (--no-norm / unparsable meter).
    """
    warnings: list[str] = []
    notes: list[str] = []
    normalized = expected_i is not None

    # Silence / corruption
    if post_i is None:
        if source_silent:
            notes.append("Output is silent, matching the silent source track.")
        elif source_silent is False:
            warnings.append(
                "SILENT OUTPUT: encoded Opus has no measurable loudness although the "
                "source measured non-silent in Pass 1 — the encode is likely corrupt."
            )
        else:
            warnings.append(
                "SILENT OUTPUT: encoded Opus has no measurable loudness (-inf / below "
                "-70 LUFS gate). Check the source track if this is unexpected."
            )

    # True peak / clipping risk
    if post_tp is not None:
        if post_tp > 0.0:
            warnings.append(
                f"CLIPPING RISK: post-Opus true peak {post_tp:+.1f} dBTP exceeds 0.0 dBTP; "
                f"fixed-point decoders/outputs will clip. Lower --norm-tp "
                f"(currently {norm_tp:.1f}) or use a higher bitrate."
                if normalized else
                f"CLIPPING RISK: post-Opus true peak {post_tp:+.1f} dBTP exceeds 0.0 dBTP; "
                f"fixed-point decoders/outputs will clip. Enable normalization (drop "
                f"--no-norm) to keep peaks under --norm-tp."
            )
        elif normalized and post_tp > norm_tp + VERIFY_TP_OVERSHOOT_DB:
            warnings.append(
                f"TRUE-PEAK OVERSHOOT: post-Opus true peak {post_tp:+.1f} dBTP is "
                f"{post_tp - norm_tp:.1f} dB above the {norm_tp:.1f} dBTP ceiling "
                f"(Opus coding overshoot > {VERIFY_TP_OVERSHOOT_DB:.1f} dB)."
            )

    # Loudness drift (normalized tracks only)
    if normalized and post_i is not None:
        assert expected_i is not None
        drift = post_i - expected_i
        if limiter and drift < -VERIFY_LOUDNESS_TOLERANCE_LU:
            notes.append(f"Loudness is {abs(drift):.1f} LU below target. The DRC limiter can trim peaks.")
        elif abs(drift) > VERIFY_LOUDNESS_TOLERANCE_LU:
            warnings.append(
                f"LOUDNESS DRIFT: post-Opus integrated loudness {post_i:.1f} LUFS deviates "
                f"{drift:+.1f} LU from the expected {expected_i:.1f} LUFS "
                f"(tolerance ±{VERIFY_LOUDNESS_TOLERANCE_LU:.1f} LU)."
            )

    # Duration / sync sanity
    if encoded_duration is None:
        warnings.append("DURATION UNKNOWN: could not read the encoded Opus duration (file may be corrupt).")
    elif source_durations:
        reference = min(source_durations, key=lambda d: abs(encoded_duration - d))
        delta = encoded_duration - reference
        if abs(delta) > VERIFY_DURATION_TOLERANCE_SEC:
            warnings.append(
                f"DURATION MISMATCH: encoded {encoded_duration:.3f} s vs source "
                f"{reference:.3f} s ({delta:+.3f} s, tolerance ±{VERIFY_DURATION_TOLERANCE_SEC:.2f} s)."
            )
    else:
        notes.append("Duration check skipped (no per-track duration metadata in source).")

    return warnings, notes


def verify_opus_track(
    opus_path: Path,
    *,
    is_mono: bool,
    norm_tp: float,
    expected_i: float | None,
    source_silent: bool | None,
    source_durations: list[float],
    duration_sec: float | None = None,
    limiter: bool = False,
) -> dict[str, Any]:
    """Post-encode verification: re-measures the decoded Opus file (EBU R128 + duration)."""
    print(" - Verifying encoded Opus (EBU R128 loudness, true peak, LRA, duration)...")
    ff_rc, stderr_text = _run_ffmpeg_analysis(
        [
            "-i", str(opus_path),
            "-map", "0:a:0",
            "-af", _ebur128_meter(is_mono),
            "-f", "null", "-",
        ],
        label="Verify",
        duration_sec=duration_sec,
    )
    stats: dict[str, float | None] = {"i": None, "tp": None, "lra": None}
    decode_error: str | None = None
    if ff_rc != 0:
        decode_error = f"ffmpeg could not decode the encoded Opus file (exit code {ff_rc})"
    else:
        try:
            stats.update(_parse_ebur128_summary(stderr_text))
        except ValueError as exc:
            decode_error = f"no loudness summary from the encoded Opus file ({exc})"

    encoded_duration = _probe_duration_sec(opus_path)
    if decode_error is not None:
        warnings = [f"VERIFICATION FAILED: {decode_error} — the encoded track may be corrupt."]
        notes: list[str] = []
        if ff_rc != 0:
            for line in _clean_console_lines(stderr_text)[-10:]:
                print(f"   [ffmpeg] {line}", file=sys.stderr)
    else:
        warnings, notes = evaluate_verification(
            stats["i"], stats["tp"], encoded_duration,
            norm_tp=norm_tp,
            expected_i=expected_i,
            source_silent=source_silent,
            source_durations=source_durations,
            limiter=limiter,
        )

    dur_text = f"{encoded_duration:.3f} s" if encoded_duration is not None else "unknown"
    if encoded_duration is not None and source_durations:
        reference = min(source_durations, key=lambda d: abs(encoded_duration - d))
        dur_text += f" (source {reference:.3f} s, Δ {encoded_duration - reference:+.3f} s)"
    print(
        f"   [Verify] Post-Opus: I={_fmt_level(stats['i'], 'LUFS')}, "
        f"TP={_fmt_level(stats['tp'], 'dBTP')}, LRA={_fmt_level(stats['lra'], 'LU')}, "
        f"duration {dur_text}"
    )
    if expected_i is not None and stats["i"] is not None:
        print(f"   [Verify] Expected I={expected_i:.1f} LUFS (drift {stats['i'] - expected_i:+.1f} LU)")
    for note in notes:
        print(f"   [Verify] Note: {note}")
    for warning in warnings:
        print(f"   [Verify] !!! WARNING: {warning}", file=sys.stderr)
    if not warnings:
        print("   [Verify] OK")

    return {
        "i": stats["i"],
        "tp": stats["tp"],
        "lra": stats["lra"],
        "duration": encoded_duration,
        "warnings": warnings,
        "notes": notes,
    }


def _audio_starts(probe: dict[str, Any]) -> tuple[bool, list[tuple[dict[str, Any], float | None]]]:
    """Pair audio streams in mux order with their start relative to the first real video.

    For audio-only containers (no non-attached-pic video stream), returns each
    audio stream's own start_time so start offsets can still be checked directly.
    """
    streams = probe["streams"]
    video = next((
        s for s in streams
        if s.get("codec_type") == "video" and not s.get("disposition", {}).get("attached_pic")
    ), None)
    has_video = video is not None
    video_start = _finite_float(video.get("start_time"), None) if video is not None else None
    audio = []
    for stream in streams:
        if stream.get("codec_type") == "audio":
            start = _finite_float(stream.get("start_time"), None)
            if has_video:
                offset = start - video_start if start is not None and video_start is not None else None
            else:
                offset = start
            audio.append((stream, offset))
    return has_video, audio


def verify_final_mkv(
    source_info: dict[str, Any], muxed: Path, audio_plan: list[AudioTrackPlan],
) -> list[str]:
    """Compare final stream headers with the original probe and planned output."""
    warnings: list[str] = []
    unverified_layouts: list[str] = []
    has_video = False
    try:
        has_video_src, original = _audio_starts(source_info)
        probe = run_capture([
            "ffprobe", "-v", "quiet", "-print_format", "json", "-show_streams", str(muxed),
        ])
        has_video_dst, final = _audio_starts(json.loads(probe.stdout))
        has_video = has_video_src and has_video_dst
        if has_video_src != has_video_dst:
            warnings.append("Video stream presence changed between source and final MKV.")
        if len(final) != len(original):
            warnings.append(f"Expected {len(original)} audio streams, found {len(final)}.")
        for i, ((_, before), (dst, after), plan) in enumerate(zip(original, final, audio_plan), start=1):
            label = f"Audio #{i}"
            actual = dst.get("channel_layout")
            expected = layout_channel_names(plan.layout)
            if dst.get("channels") != plan.channels:
                warnings.append(f"{label} expected {plan.channels}ch, found {dst.get('channels')}ch.")
            elif expected:
                if expected != layout_channel_names(actual):
                    warnings.append(f"{label} expected {plan.layout}, found {actual or 'unknown layout'}.")
            else:
                unverified_layouts.append(f"{label} ({plan.channels}ch)")
            if has_video_src == has_video_dst:
                start_label = "A/V starts" if has_video else "audio starts"
                offset_label = "A/V offset" if has_video else "audio start"
                if before is None or after is None:
                    warnings.append(f"{label} cannot compare {start_label} (missing timestamp).")
                # Compare at ffprobe's microsecond precision to avoid rounding up exactly 50 ms.
                elif round(abs(after - before), 6) > VERIFY_AV_START_TOLERANCE_SEC:
                    warnings.append(f"{label} {offset_label} changed from {before:+.3f}s to {after:+.3f}s.")
    except Exception as exc:
        warnings.append(f"Could not complete final stream check ({exc}).")
    if unverified_layouts:
        print(f" - [Final MKV] Note: layout not verified (unknown source layout) for {', '.join(unverified_layouts)}.")
    for warning in warnings:
        print(f" - [Final MKV] WARNING: {warning}", file=sys.stderr)
    if not warnings:
        layout_desc = "known layouts" if unverified_layouts else "layouts"
        start_desc = "relative A/V starts" if has_video else "audio starts (audio-only MKV)"
        print(f" - [Final MKV] Audio stream count, {layout_desc} and {start_desc} OK.")
    return warnings


_GUESSED_LAYOUT_STREAM_RE = re.compile(r"Input Stream #0\.(\d+)\b")


def _pipe_ffmpeg_to_opusenc(
    ffmpeg_cmd: list[str],
    opusenc_cmd: list[str],
    duration_sec: float | None = None,
    stream_index: int | None = None,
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

    # A non-seekable pipe cannot rewrite its header, and many decoders have no
    # drc_scale option. Suppress only these expected notices and live progress.
    warning_count = 0
    warning_limit = 20
    for line in _clean_console_lines(ff_stderr_text):
        if re.match(r"^\s*(?:size|Lsize|frame)=", line) or line.endswith("unable to rewrite FLAC header."):
            continue
        if "Codec AVOption drc_scale" in line and "has not been used" in line:
            continue
        if stream_index is not None and "Guessed Channel Layout" in line:
            m_stream = _GUESSED_LAYOUT_STREAM_RE.search(line)
            if m_stream and int(m_stream.group(1)) != stream_index:
                continue
        warning_count += 1
        if warning_count <= warning_limit:
            print(f"   [ffmpeg] {line}", file=sys.stderr)
    if warning_count > warning_limit:
        print(f"   ... ({warning_count - warning_limit} more FFmpeg warning line(s) suppressed)", file=sys.stderr)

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
    verify: bool = True,
    source_durations: list[float] | None = None,
    audio_drc: str = "off",
    audio_restore: tuple[str, ...] = (),
    channelmap: str | None = None,
) -> tuple[Path, int, int, dict[str, Any] | None]:
    """Optionally downmixes & normalizes an audio stream, pipes it to Opus, then verifies it.

    Returns (opus path, output channels, bitrate kbps, verification result or None).
    """
    final_opus = temp_dir / f"track_{stream_index}_final.opus"

    should_downmix = downmix_mode is not None and channels > 2
    final_channels = 2 if should_downmix else channels
    is_mono = final_channels == 1
    layout_desc = channel_layout or f"{channels}ch"

    layout_filter = channelmap
    if should_downmix:
        assert downmix_mode is not None
        layout_filter = build_downmix_filter(channels, channel_layout, downmix_mode, float_headroom=not no_norm)
        print(f" - Downmix ({downmix_mode}): {layout_desc} -> stereo")
        names = layout_channel_names(channel_layout, channels)
        if names is None:
            fallback = "positional pan" if "pan=" in layout_filter else "generic stereo resampling"
            print(f"   WARNING: Unknown speaker layout ({layout_desc}), using {fallback}.", file=sys.stderr)
        else:
            dropped = downmix_unmixed_channels(names, downmix_mode)
            if dropped:
                print(f"   Channels dropped by {downmix_mode} downmix: {', '.join(dropped)}")
        if "firequalizer" in layout_filter:
            selector = "positional c3" if names is None else "LFE channel"
            print(f"   LFE low-pass: {LFE_LOWPASS_HZ} Hz zero-phase Butterworth ({selector}, delay-compensated)")
    elif channelmap:
        print(f" - Relabeling {layout_desc} for FLAC/Opus: {channelmap}")
    else:
        print(f" - Preserving channel layout ({layout_desc})")

    if audio_drc != "off" and final_channels > 2:
        print(" - Skipping --audio-drc for surround output to avoid linking gain to LFE.")
        audio_drc = "off"
    limiter = audio_drc != "off"
    delay_sec = _restore_delay_sec(audio_restore, source_sample_rate)
    if delay_sec:
        print(f" - Restore lookahead (~{delay_sec * 1000:.0f} ms) compensated via apad+atrim.")

    pre_gain = build_audio_pre_gain_filters(layout_filter, audio_restore, audio_drc, source_sample_rate, has_soxr)
    if pre_gain:
        print(f"   Pre-gain filters: {','.join(pre_gain)}")

    # Pass 1: loudness measurement (unless --no-norm)
    norm_stats: dict[str, float | None] | None = None
    gain_plan: dict[str, Any] | None = None
    source_silent: bool | None = None
    if no_norm:
        print(" - Normalization: disabled (--no-norm)")
    else:
        norm_stats = _measure_loudness(
            source_file=source_file,
            stream_index=stream_index,
            pre_gain_filters=pre_gain,
            is_mono=is_mono,
            duration_sec=duration_sec,
        )
        if norm_stats is not None:
            source_silent = norm_stats["i"] is None
            gain_plan = plan_linear_gain(norm_stats["i"], norm_stats["tp"], norm_i, norm_tp)
            if source_silent:
                print("   [Norm] Track is silent/near-silent (below the -70 LUFS gate). Skipping gain adjustment.")
            elif gain_plan is None:
                print("   [Norm] WARNING: True peak could not be measured. Skipping gain adjustment.", file=sys.stderr)

    if gain_plan is not None:
        assert norm_stats is not None and norm_stats["i"] is not None
        dynamics = f"{audio_drc} DRC, peak limiter" if limiter else "LRA preserved"
        print(f"   [Norm] Pass 2 — linear gain {gain_plan['gain_db']:+.2f} dB ({dynamics})")
        if gain_plan["auto_lowered"]:
            print(
                f"   [Norm] Target auto-lowered from {norm_i:.1f} to "
                f"{gain_plan['effective_target']:.1f} LUFS to stay "
                f"within {norm_tp:.1f} dBTP "
                f"(would need {gain_plan['needed_gain']:+.2f} dB, peak headroom allows "
                f"{gain_plan['max_linear_gain']:+.2f} dB)."
            )
        print(
            f"   [Norm] Expected output: I={gain_plan['effective_target']:.1f} LUFS, "
            f"TP={gain_plan['expected_tp']:.1f} dBTP, LRA={_fmt_level(norm_stats['lra'], 'LU')}"
        )
    elif should_downmix and downmix_mode == "lfe" and not no_norm:
        # No gain follows, so the '=' pan could exceed 0 dBFS: renormalize instead.
        safe_mix = build_downmix_filter(channels, channel_layout, downmix_mode, float_headroom=False)
        pre_gain = build_audio_pre_gain_filters(safe_mix, audio_restore, audio_drc, source_sample_rate, has_soxr)
        print("   [Norm] No linear gain will be applied. Using the renormalized '<' pan.")

    # Pass 2 (or single-pass when --no-norm): filtergraph -> 48 kHz FLAC pipe -> opusenc
    if "declip" in audio_restore and gain_plan is None and not limiter:
        print(
            "   [Restore] WARNING: 'declip' reconstructs peaks above 0 dBFS, which will "
            "re-clip on 24-bit integer export without normalization or --audio-drc. "
            "Drop --no-norm so two-pass linear gain can preserve the restored headroom.",
            file=sys.stderr,
        )
    af_parts = pre_gain.copy()
    if gain_plan is not None and gain_plan["gain_db"] != 0.0:
        af_parts.append(f"volume={gain_plan['gain_db']:.4f}dB")
    if limiter:
        limit = min(1.0, max(0.0625, 10 ** (norm_tp / 20)))
        af_parts.append(f"alimiter=limit={limit:.10g}:attack=5:release=50:level=false:latency=true")
    af_parts.append("aformat=sample_fmts=s32:sample_rates=48000")

    bitrate_kbps = get_opus_bitrate_kbps(final_channels)
    print(f" - Streaming directly to Opus ({bitrate_kbps}k VBR, {final_channels}ch)...")
    print(f"   Source: {bitrate_info} ({source_sample_rate} Hz) -> Destination: Opus {bitrate_kbps}k ({final_channels}ch)")
    print(f"   Pass 2 filter: {','.join(af_parts)}")

    stats_args = ["-stats", "-stats_period", "0.25"] if tty_stream() else ["-nostats"]
    ffmpeg_cmd = [
        "ffmpeg", "-hide_banner",
        "-v", "warning",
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
        duration_sec=duration_sec,
        stream_index=stream_index,
    )

    if source_sample_rate != 48000:
        if patch_opus_input_sample_rate(final_opus, source_sample_rate):
            print(
                f"   [Header] Tagged OpusHead Input Sample Rate = {source_sample_rate} Hz "
                f"(encoded natively at 48000 Hz, single resample)"
            )

    verification: dict[str, Any] | None = None
    if verify:
        verification = verify_opus_track(
            final_opus,
            is_mono=is_mono,
            norm_tp=norm_tp,
            expected_i=gain_plan["effective_target"] if gain_plan is not None else None,
            source_silent=source_silent,
            source_durations=source_durations or [],
            limiter=limiter,
            duration_sec=duration_sec,
        )

    return final_opus, final_channels, bitrate_kbps, verification


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def default_norm_i(downmix_mode: str | None) -> float:
    """Mode-appropriate default loudness target (LUFS)."""
    if downmix_mode is None:
        return DEFAULT_NORM_I
    return DEFAULT_NORM_I_BY_DOWNMIX.get(downmix_mode, DEFAULT_NORM_I)


def _print_verification_summary(results: list[dict[str, Any]]) -> None:
    """Per-file table of post-Opus measurements and any warnings."""
    print("\n=== Verification Summary (post-Opus, EBU R128) ===")
    for res in results:
        ver = res["verification"]
        dur = ver["duration"]
        dur_text = f"{dur:.3f} s" if dur is not None else "unknown"
        status = "OK" if not ver["warnings"] else f"{len(ver['warnings'])} WARNING(S)"
        print(
            f" TID {res['TID']} [{res['Desc']}]: I={_fmt_level(ver['i'], 'LUFS')} | "
            f"TP={_fmt_level(ver['tp'], 'dBTP')} | LRA={_fmt_level(ver['lra'], 'LU')} | "
            f"duration={dur_text} -> {status}"
        )
        for warning in ver["warnings"]:
            print(f"     !!! {warning}")


def main() -> None:
    """Main batch processing logic."""
    lfe_note = f"{LFE_LOWPASS_HZ} Hz"
    parser = argparse.ArgumentParser(
        description=(
            "Batch processes MKV audio tracks to Opus using a streaming "
            "ffmpeg -> opusenc -> mkvmerge pipeline with two-pass EBU R128 "
            "loudness normalization and verification of encoded tracks and the final MKV."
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
            "Optional MODE: 'nightmode' (default when MODE is omitted; Jellyfin "
            "NightmodeDialogue), 'balanced' (+6 dB dialogue lift, fuller music/"
            "ambience), 'standard' (neutral ITU/RFC 7845), or 'lfe' (cinematic "
            f"full-range fold-down that keeps the LFE: zero-phase {lfe_note} "
            "4th-order Butterworth LFE low-pass, LFE mixed at 0.8 / -1.9 dB)."
        ),
    )
    parser.add_argument(
        "--audio-drc",
        choices=("off", *AUDIO_DRC_PRESETS),
        default="off",
        help="Compress dynamics and limit peaks at --norm-tp for mono/stereo output (default: off).",
    )
    parser.add_argument(
        "--audio-restore",
        type=parse_audio_restore,
        default=(),
        metavar="FILTERS",
        help=(
            "Select comma-separated filters from declick,declip,fft,nlmeans (default: none). "
            "Restoration or active DRC re-encodes compatible AAC/Opus tracks."
        ),
    )
    parser.add_argument(
        "--norm-i",
        type=float,
        default=None,
        metavar="LUFS",
        help=(
            "Target integrated loudness in LUFS. Reached with one linear gain when "
            "the true-peak ceiling allows it, otherwise auto-lowered. "
            f"Default: {DEFAULT_NORM_I} without --downmix (EBU R128), "
            f"{DEFAULT_NORM_I_BY_DOWNMIX['nightmode']} for nightmode/balanced "
            f"(dialogue-forward TV/laptop), {DEFAULT_NORM_I_BY_DOWNMIX['standard']} "
            "for standard/lfe (cinematic full-range stereo)."
        ),
    )
    parser.add_argument(
        "--norm-tp",
        type=float,
        default=DEFAULT_NORM_TP,
        metavar="dBTP",
        help=(
            f"True-peak ceiling in dBTP (default: {DEFAULT_NORM_TP}; leaves headroom "
            "for Opus coding overshoot, typically 0.1-0.7 dB)."
        ),
    )
    parser.add_argument(
        "--no-norm",
        action="store_true",
        help="Skip loudness measurement and gain. Requested DRC and restoration still run.",
    )
    parser.add_argument(
        "--verify",
        dest="verify",
        action="store_true",
        default=True,
        help=(
            "Re-measure every encoded Opus track (loudness, true peak, LRA, duration) "
            "and warn about clipping risk, loudness drift, silence/corruption or "
            "duration mismatches. Check final MKV audio layouts and A/V starts (default: on)."
        ),
    )
    parser.add_argument(
        "--no-verify",
        dest="verify",
        action="store_false",
        help="Skip post-encode Opus measurements and final MKV stream checks.",
    )
    args = parser.parse_args()

    # Resolve loudness target: explicit --norm-i wins; otherwise mode-appropriate default
    norm_i = args.norm_i if args.norm_i is not None else default_norm_i(args.downmix)
    if not args.no_norm:
        if not (math.isfinite(norm_i) and NORM_I_RANGE[0] <= norm_i <= NORM_I_RANGE[1]):
            parser.error(f"--norm-i must be between {NORM_I_RANGE[0]} and {NORM_I_RANGE[1]} LUFS.")
    if not args.no_norm or args.audio_drc != "off":
        if not (math.isfinite(args.norm_tp) and NORM_TP_RANGE[0] <= args.norm_tp <= NORM_TP_RANGE[1]):
            parser.error(f"--norm-tp must be between {NORM_TP_RANGE[0]} and {NORM_TP_RANGE[1]} dBTP.")

    has_soxr = check_tools(args.audio_drc, args.audio_restore)
    batch_results: list[tuple[str, str]] = []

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
        file_status = "skipped (no audio streams)"

        try:
            print("-" * shutil.get_terminal_size(fallback=(80, 24)).columns)
            print(f"Starting processing for: {file_path.name}")
            print(f"Log file: {log_file_path}")
            if args.no_norm:
                print("Normalization: DISABLED (--no-norm)")
            else:
                print(
                    f"Normalization target: {norm_i} LUFS  |  "
                    f"True-peak ceiling: {args.norm_tp} dBTP  |  "
                    "Linear gain (target auto-lowered if peaks require)"
                )
            if args.audio_restore:
                print(f"Restoration: {', '.join(args.audio_restore)}")
            if args.audio_drc != "off":
                print(f"Mono/stereo DRC: {args.audio_drc}, limiter at {args.norm_tp} dBTP")
            if args.downmix:
                print(f"Downmix mode: {args.downmix} (applies to all audio tracks with >2 channels)")
            print(
                "Opus and final MKV verification: "
                + ("enabled" if args.verify else "DISABLED (--no-verify)")
            )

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

            audio_plan: list[AudioTrackPlan] = []
            processed_audio_files: list[dict[str, Any]] = []
            tids_of_reencoded_tracks: list[str] = []
            verification_results: list[dict[str, Any]] = []

            print("\n=== Audio Track Analysis ===")
            for audio_stream_idx, stream in enumerate(audio_streams):
                stream_index = int(stream["index"])
                codec = (stream.get("codec_name") or "unknown").lower()
                channels = int(stream.get("channels") or 2)
                channel_layout = str(stream.get("channel_layout") or "")
                sample_rate = extract_stream_sample_rate(stream)

                mkv_track = mkv_audio_tracks[audio_stream_idx] if audio_stream_idx < len(mkv_audio_tracks) else {}
                track_id = mkv_track.get("id")
                if track_id is None or track_id == -1:
                    print(
                        f" -> Warning: Could not map ffprobe audio stream #{stream_index} "
                        f"to an mkvmerge track ID. Skipping this track."
                    )
                    audio_plan.append(AudioTrackPlan(True, channels, channel_layout, None, "off"))
                    continue

                mkv_props = mkv_track.get("properties") or {}
                language = extract_track_language(mkv_props, stream)
                track_title = str(mkv_props.get("track_name") or "")
                track_delay_ms = extract_track_delay_ms(mkv_props)
                bitrate = extract_stream_bitrate_label(stream, mkv_props)
                duration_sec = extract_track_duration_sec(stream, mkv_props, mkv_info, ffprobe_info)
                track_duration_sec = extract_track_duration_sec(
                    stream, mkv_props, mkv_info, ffprobe_info, track_only=True
                )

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

                plan = plan_audio_track(
                    codec, channels, channel_layout, args.downmix, args.audio_drc, args.audio_restore,
                )
                audio_plan.append(plan)
                if plan.keep_as_is:
                    print(f" -> Action: Remuxing track (keeping original {codec.upper()} {bitrate})")
                else:
                    bitrate_info = f"{codec.upper()} {bitrate}"
                    print(f" -> Action: Re-encoding '{codec}' to Opus")

                    opus_file, out_channels, _, verification = convert_audio_track(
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
                        verify=args.verify,
                        audio_drc=plan.audio_drc,
                        audio_restore=args.audio_restore,
                        channelmap=plan.channelmap,
                        source_durations=source_duration_candidates(track_duration_sec, track_delay_ms),
                    )
                    if verification is not None:
                        verification_results.append({
                            "TID": track_id,
                            "Desc": f"{codec} {channel_layout or f'{channels}ch'} -> Opus {out_channels}ch",
                            "verification": verification,
                        })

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
                    tids_of_reencoded_tracks.append(str(track_id))

            # --- Construct and Execute Final mkvmerge Command ---
            print("\n=== Final MKV Creation ===")
            print("Assembling final mkvmerge command...")
            mkvmerge_args = ["mkvmerge", "-o", str(intermediate_output_file)]

            if not processed_audio_files:
                print(" -> Keeping all audio tracks untouched. Performing a clean remux.")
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

            warning_count = sum(len(r["verification"]["warnings"]) for r in verification_results)
            if verification_results:
                _print_verification_summary(verification_results)
            if args.verify:
                warning_count += len(verify_final_mkv(ffprobe_info, intermediate_output_file, audio_plan))
            if warning_count:
                file_status = f"DONE with {warning_count} verification warning(s) — see log"
            elif not processed_audio_files:
                file_status = "OK (remux only)"
            elif not args.verify:
                file_status = "OK (not verified)"
            else:
                file_status = "OK (verified)"
            print(f"File status: {file_status}")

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
            file_status = f"FAILED: {exc}"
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
            batch_results.append((file_path.name, file_status))

    print("\n=== Batch Summary ===")
    for name, status in batch_results:
        print(f" {name}: {status}")


if __name__ == "__main__":
    main()
