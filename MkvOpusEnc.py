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
- Two-pass EBU R128 normalization: Pass 1 measures integrated loudness, true
  peak and LRA with ffmpeg's ebur128 meter; Pass 2 applies one pure linear
  volume= gain (no compression, no limiting, LRA untouched). If reaching the
  target would push the true peak above --norm-tp, the target is auto-lowered
  instead. Defaults: -23.0 LUFS (no downmix), -18.0 LUFS (nightmode/balanced),
  -20.0 LUFS (standard/lfe), -1.5 dBTP ceiling. Skip with --no-norm.
- Optional stereo downmix profiles, including 'lfe' (zero-phase 120 Hz
  4th-order Butterworth LFE low-pass + LFE-preserving fold-down matrix).
- Post-encode verification (default on, --no-verify to skip) re-measures every
  encoded Opus track and warns about clipping risk, loudness drift, silence/
  corruption and duration mismatches.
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
from typing import Any

# ---------------------------------------------------------------------------
# Loudness normalization & Opus encoding constants
# ---------------------------------------------------------------------------
# Pass 2 applies pure linear gain only, so a target is reached only when the
# source's peak-to-loudness ratio leaves room under the true-peak ceiling;
# otherwise the target is auto-lowered (dynamics are never compressed).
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

# 'lfe' downmix: zero-phase 4th-order Butterworth magnitude response, -3 dB at 120 Hz.
LFE_LOWPASS_HZ = 120
LFE_LOWPASS_DELAY_SEC = 0.04  # Half FIR length; firequalizer emits this much pre-ringing at negative PTS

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

DOWNMIX_MODES = ("nightmode", "balanced", "standard", "lfe")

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
# Channels mixed by the 'lfe' universal fold-down matrix (anything else is dropped).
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


def layout_channel_names(channel_layout: str) -> tuple[str, ...] | None:
    """Resolves an ffprobe channel_layout string to its ordered channel names.

    Handles FFmpeg's named layouts ('5.1(side)', '7.1', ...) and explicit channel
    lists ('FL+FR+FC+LFE+SL+SR' or '6 channels (FL+FR+...)'). Returns None for
    unnamed/unknown layouts ('unknown', '6 channels', '').
    """
    raw = (channel_layout or "").strip()
    named = _NAMED_LAYOUT_CHANNELS.get(raw.lower())
    if named is not None:
        return named
    m = re.fullmatch(r"(?:\d+\s+channels\s*\(\s*)?([A-Za-z0-9]+(?:\+[A-Za-z0-9]+)+)\s*\)?", raw)
    if m:
        names = tuple(token.upper() for token in m.group(1).split("+"))
        if all(name in _KNOWN_CHANNEL_NAMES for name in names):
            return names
    return None


def _lfe_lowpass_chain(channel_selector: str) -> str:
    """Zero-phase 120 Hz 4th-order Butterworth low-pass applied to the LFE channel only.

    - asetpts=PTS-STARTPTS rebases the track to t=0 first. zero_phase=on emits
      LFE_LOWPASS_DELAY_SEC of pre-ringing at negative PTS which atrim=start=0
      removes; without the rebase a track starting at +0.5 s would keep that
      pre-ringing (+40 ms A/V offset in the FLAC pipe) and a track starting at a
      negative PTS would lose real audio. Container delays are re-applied by
      mkvmerge --sync, so rebasing does not move the track.
    - channel_selector is 'eq(chid,3)' (AV_CHAN_LOW_FREQUENCY) for named layouts
      or 'eq(ch,3)' (positional) for unnamed layouts, whose chid is AV_CHAN_NONE.
    - Non-LFE channels get a unity-gain (pure delay) FIR, so they pass unchanged.
    """
    gain = f"1/sqrt(1+(f/{LFE_LOWPASS_HZ})^8)"
    return (
        "asetpts=PTS-STARTPTS,"
        f"firequalizer=gain='if({channel_selector},{gain},1)'"
        f":scale=linlin:multi=on:delay={LFE_LOWPASS_DELAY_SEC}:fixed=on:zero_phase=on,"
        "atrim=start=0"
    )


def _build_lfe_downmix_filter(channels: int, channel_layout: str, float_headroom: bool) -> str:
    """LFE-preserving stereo fold-down ('--downmix lfe').

    Matrix per side: 1.0*front + 0.707*FC + 1.0*front-wide + 0.707*side + 0.707*back
    + 0.5*BC + 0.8*LFE (LFE low-passed at 120 Hz first). Channels absent from the
    layout are ignored by pan. With float_headroom the pan uses '=' (no
    renormalization): the float sum may exceed 0 dBFS, Pass 1 measures that true
    peak and Pass 2's linear gain brings it back under --norm-tp. Without a
    following measured gain (--no-norm) it uses '<' so 24-bit output cannot clip.
    """
    op = "=" if float_headroom else "<"
    # Float pipeline: pan in an integer sample format would clip/renormalize in int math.
    chain = ["aformat=sample_fmts=fltp"]

    names = layout_channel_names(channel_layout)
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


def lfe_downmix_unmixed_channels(channel_layout: str) -> list[str]:
    """Channels of a named layout that the 'lfe' matrix does not fold down (e.g. heights)."""
    names = layout_channel_names(channel_layout) or ()
    return [name for name in names if name not in _LFE_MATRIX_CHANNELS]


def build_downmix_filter(
    channels: int,
    channel_layout: str,
    mode: str,
    float_headroom: bool = False,
) -> str:
    """Builds a layout-aware stereo downmix filter.

    The nightmode/balanced/standard profiles use pan '<' renormalization (cannot
    clip). The 'lfe' profile uses '=' when float_headroom is set (a measured
    linear gain follows in Pass 2) and '<' otherwise; see _build_lfe_downmix_filter.

    Uses ffprobe's channel_layout so '5.1' (BL/BR) and '5.1(side)' (SL/SR) both map
    their surround channels properly instead of silently dropping BL/BR to zero.
    """
    if mode == "lfe":
        return _build_lfe_downmix_filter(channels, channel_layout, float_headroom)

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
    downmix_filter: str | None,
    is_mono: bool,
    duration_sec: float | None = None,
) -> dict[str, float | None] | None:
    """Pass 1: EBU R128 integrated loudness, LRA and true peak of exactly what Pass 2 encodes.

    The downmix filter (if any) runs before the meter, in float, so downmix peaks
    above 0 dBFS are measured unclipped. Returns {'i', 'tp', 'lra', 'thresh'} with
    'i' = None for silent/near-silent tracks, or None if the meter output could
    not be parsed.
    """
    meter = _ebur128_meter(is_mono)
    af_chain = f"{downmix_filter},{meter}" if downmix_filter else meter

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
        if abs(drift) > VERIFY_LOUDNESS_TOLERANCE_LU:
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


def _pipe_ffmpeg_to_opusenc(
    ffmpeg_cmd: list[str],
    opusenc_cmd: list[str],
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
    verify: bool = True,
    source_durations: list[float] | None = None,
) -> tuple[Path, int, int, dict[str, Any] | None]:
    """Optionally downmixes & normalizes an audio stream, pipes it to Opus, then verifies it.

    Returns (opus path, output channels, bitrate kbps, verification result or None).
    """
    final_opus = temp_dir / f"track_{stream_index}_final.opus"

    should_downmix = downmix_mode is not None and channels > 2
    final_channels = 2 if should_downmix else channels
    is_mono = final_channels == 1
    layout_desc = channel_layout or f"{channels}ch"

    # Pass 1 measures the float-headroom variant of the downmix ('lfe' pan '=');
    # Pass 2 keeps it only if a measured linear gain follows, else falls back to '<'.
    downmix_filter: str | None = None
    if should_downmix:
        assert downmix_mode is not None
        downmix_filter = build_downmix_filter(
            channels, channel_layout, downmix_mode, float_headroom=not no_norm
        )
        print(f" - Downmix ({downmix_mode}): {layout_desc} -> stereo")
        if downmix_mode == "lfe":
            names = layout_channel_names(channel_layout)
            if "firequalizer" in downmix_filter:
                selector = "positional c3" if names is None else "LFE channel"
                print(
                    f"   LFE low-pass: {LFE_LOWPASS_HZ} Hz 4th-order Butterworth, zero-phase "
                    f"({selector}; delay-compensated, no A/V shift)"
                )
            elif downmix_filter.startswith("aresample"):
                print("   LFE low-pass: skipped (unrecognized layout; generic aresample stereo fallback)")
            else:
                print("   LFE low-pass: skipped (layout has no LFE channel)")
            unmixed = lfe_downmix_unmixed_channels(channel_layout)
            if unmixed:
                print(
                    f"   Note: channels not covered by the lfe fold-down matrix are dropped: "
                    f"{', '.join(unmixed)}"
                )
        print(f"   Filter: {downmix_filter}")
    else:
        print(f" - Preserving channel layout ({layout_desc})")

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
            downmix_filter=downmix_filter,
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
        print(
            f"   [Norm] Pass 2 — pure linear gain {gain_plan['gain_db']:+.2f} dB "
            f"(no compression, no limiting; LRA preserved)"
        )
        if gain_plan["auto_lowered"]:
            print(
                f"   [Norm] Target auto-lowered from {norm_i:.1f} to "
                f"{gain_plan['effective_target']:.1f} LUFS to preserve dynamic range and stay "
                f"within {norm_tp:.1f} dBTP without dynamic compression "
                f"(would need {gain_plan['needed_gain']:+.2f} dB, peak headroom allows "
                f"{gain_plan['max_linear_gain']:+.2f} dB)."
            )
        print(
            f"   [Norm] Expected output: I={gain_plan['effective_target']:.1f} LUFS, "
            f"TP={gain_plan['expected_tp']:.1f} dBTP, LRA={_fmt_level(norm_stats['lra'], 'LU')}"
        )
    elif should_downmix and downmix_mode == "lfe" and not no_norm:
        assert downmix_mode is not None
        # No gain follows, so the '=' pan could exceed 0 dBFS: renormalize instead.
        downmix_filter = build_downmix_filter(channels, channel_layout, downmix_mode, float_headroom=False)
        print("   [Norm] No linear gain will be applied; using the renormalized '<' pan (cannot clip).")

    # Pass 2 (or single-pass when --no-norm): filtergraph -> 48 kHz FLAC pipe -> opusenc
    af_parts: list[str] = []
    if downmix_filter:
        af_parts.append(downmix_filter)
    if gain_plan is not None and gain_plan["gain_db"] != 0.0:
        af_parts.append(f"volume={gain_plan['gain_db']:.4f}dB")
    if source_sample_rate != 48000:
        # Only non-48 kHz sources are resampled (once, soxr when available)
        af_parts.append(_build_resample_filter(has_soxr))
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
            "pure-linear loudness normalization and post-encode verification."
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
        "--norm-i",
        type=float,
        default=None,
        metavar="LUFS",
        help=(
            "Target integrated loudness in LUFS. Reached with one linear gain when "
            "the true-peak ceiling allows it, otherwise auto-lowered (no compression). "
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
        help="Disable loudness normalization completely (single-pass encode).",
    )
    parser.add_argument(
        "--verify",
        dest="verify",
        action="store_true",
        default=True,
        help=(
            "Re-measure every encoded Opus track (loudness, true peak, LRA, duration) "
            "and warn about clipping risk, loudness drift, silence/corruption or "
            "duration mismatches (default: on)."
        ),
    )
    parser.add_argument(
        "--no-verify",
        dest="verify",
        action="store_false",
        help="Skip the post-encode verification pass for maximum speed.",
    )
    args = parser.parse_args()

    # Resolve loudness target: explicit --norm-i wins; otherwise mode-appropriate default
    norm_i = args.norm_i if args.norm_i is not None else default_norm_i(args.downmix)
    if not args.no_norm:
        if not (math.isfinite(norm_i) and NORM_I_RANGE[0] <= norm_i <= NORM_I_RANGE[1]):
            parser.error(f"--norm-i must be between {NORM_I_RANGE[0]} and {NORM_I_RANGE[1]} LUFS.")
        if not (math.isfinite(args.norm_tp) and NORM_TP_RANGE[0] <= args.norm_tp <= NORM_TP_RANGE[1]):
            parser.error(f"--norm-tp must be between {NORM_TP_RANGE[0]} and {NORM_TP_RANGE[1]} dBTP.")

    has_soxr = check_tools()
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
                    f"Pure linear gain (target auto-lowered if peaks require; LRA preserved)"
                )
            if args.downmix:
                print(f"Downmix mode: {args.downmix} (applies to all audio tracks with >2 channels)")
            print(
                "Post-encode verification: "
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

            processed_audio_by_tid: dict[int, dict[str, Any]] = {}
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

            warning_count = sum(len(r["verification"]["warnings"]) for r in verification_results)
            if verification_results:
                _print_verification_summary(verification_results)
            if not processed_audio_files:
                file_status = "OK (remux only)"
            elif not args.verify:
                file_status = "OK (not verified)"
            elif warning_count:
                file_status = f"DONE with {warning_count} verification warning(s) — see log"
            else:
                file_status = "OK (verified)"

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
