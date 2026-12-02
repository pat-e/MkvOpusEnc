# MkvOpusEnc

MkvOpusEnc is a batch MKV audio processing toolchain written in Python (`MkvOpusEnc.py`). It scans the current folder for `.mkv` files, normalizes and re-encodes audio to high-quality Opus via a streaming `ffmpeg → opusenc → mkvmerge` pipeline, preserves full track metadata and ordering, and organizes outputs automatically.

## What It Does

- Processes all `.mkv` files in the current directory (ignoring `temp-output-*`).
- **Smart codec handling:**
  - Keeps stereo/mono `aac` and `opus` tracks untouched (remuxed).
  - Keeps multi-channel (`>2ch`) `aac` and `opus` tracks untouched in normal mode, or downmixes them to stereo Opus when `--downmix` is enabled.
  - Re-encodes all other audio codecs (DTS, DTS-HD, TrueHD, AC3, E-AC3, FLAC, PCM, etc.) to Opus VBR.
  - Always runs a clean `mkvmerge` remux even when all audio tracks are already in the target format, repairing container/header issues (such as missing subtitle element counts).
- **Two-pass loudness normalization (`ffmpeg loudnorm`):**
  - Default target: **`-23.0 LUFS`** (EBU R128 film/surround standard) when preserving layouts, or **`-18.0 LUFS`** when `--downmix` is enabled.
  - `LRA = 50.0 LU` (FFmpeg's true maximum, avoiding unnecessary dynamic compression on cinematic mixes), `TP = -1.5 dBTP`, and `dual_mono=true` for mono tracks.
  - Logs Pass 2 output loudness, true peak, and actual normalization mode (`Linear` vs `Dynamic`).
  - Optional `--no-norm` flag for untouched levels (single-pass encode).
- **Zero multi-GB temp FLACs & single high-precision resample:**
  - Measures Pass 1 directly from the source MKV and pipes Pass 2 lossless 24-bit FLAC straight into `opusenc`.
  - Resamples once directly to 48 kHz using `soxr` (when built into FFmpeg) and tags the RFC 7845 `OpusHead` Input Sample Rate so the MKV header still reflects the original source sample rate without double resampling.
- **Layout-aware stereo downmixing (`--downmix`):**
  - Supports `nightmode` (default — Jellyfin `NightmodeDialogue` / Collier-Harrelson), `balanced` (+6 dB dialogue lift keeping music & ambience fuller), and `standard` (neutral ITU-R BS.775 / RFC 7845).
  - Uses `ffprobe`'s exact channel layout (`5.1` back vs `5.1(side)`, `5.0`, `6.1`, `7.1`, etc.) with `pan '<'` clipping protection.
- **Full MKV metadata & order preservation (no `mediainfo` needed):**
  - Uses `mkvmerge -J` and `ffprobe` to preserve BCP-47 language tags (`language_ietf`), track names, track flags (`default`, `forced`, `commentary`, `hearing_impaired`, `visual_impaired`, `original`), exact original `--track-order`, and exact timestamp sync (`minimum_timestamp`).
  - Treats `mkvmerge` exit code `1` (completed with warnings) properly without discarding valid output.
- Writes complete per-file logs (including `loudnorm`, `opusenc`, and `mkvmerge` summaries) to `conv_logs/`, moves processed MKVs to `completed/`, and moves source MKVs to `original/`.

## Opus VBR Bitrates (Quality-First)

| Channels | Typical Layout | Bitrate (VBR) |
|---|---|---:|
| 1 | Mono | `64 kbps` |
| 2 | Stereo | `128 kbps` |
| 3 | 3.0 / 2.1 | `192 kbps` |
| 4 | 4.0 / 3.1 / Quad | `256 kbps` |
| 5 | 5.0 | `320 kbps` |
| 6 | 5.1 | `320 kbps` |
| 7 | 6.1 | `384 kbps` |
| 8 | 7.1 | `448 kbps` |

## Requirements

1. Python 3.8+
2. `ffmpeg`
3. `ffprobe`
4. `mkvmerge` (MKVToolNix)
5. `opusenc` (opus-tools)

All tools must be available in your `PATH`. (`mediainfo` is no longer required.)

### Post-Install Check (PATH Validation)

```bash
ffmpeg -version
ffprobe -version
mkvmerge --version
opusenc --version
```

### Windows (winget)

```powershell
winget install Gyan.FFmpeg MoritzBunkus.MKVToolNix
```

For Opus tools (`opusenc`), install from:

- https://github.com/Chocobo1/opus-tools_win32-build

### Linux (Debian / Ubuntu example)

```bash
sudo apt-get update
sudo apt-get install ffmpeg mkvtoolnix opus-tools
```

## Usage

Run from a folder containing your `.mkv` files:

```bash
python MkvOpusEnc.py
```

With Nightmode Dialogue downmix (`-18.0 LUFS` default):

```bash
python MkvOpusEnc.py --downmix
```

With dialogue-forward balanced downmix (+6 dB center lift, richer music & ambience):

```bash
python MkvOpusEnc.py --downmix balanced
```

With standard neutral stereo downmix:

```bash
python MkvOpusEnc.py --downmix standard
```

Skip loudness normalization (single-pass encode):

```bash
python MkvOpusEnc.py --no-norm
```

Custom loudness targets:

```bash
python MkvOpusEnc.py --norm-i -20 --norm-tp -1.5
```

### CLI Options

- `--downmix [MODE]`: Downmix multi-channel (`>2ch`) tracks (including AAC/Opus) to stereo. `MODE` can be `nightmode` (default), `balanced`, or `standard`.
- `--norm-i LUFS`: Target integrated loudness in LUFS (default: `-23.0`, or `-18.0` when `--downmix` is set).
- `--norm-tp dBTP`: True-peak ceiling in dBTP (default: `-1.5`).
- `--no-norm`: Disable loudness normalization completely.

## Output Layout

When at least one input `.mkv` file is found, the script creates:

- `completed/` — processed MKV files
- `original/` — original source files
- `conv_logs/` — per-file conversion logs

## Legacy Scripts

Previous versions are archived in [legacy/](legacy/):

- [legacy/MkvOpusEnc.ps1](legacy/MkvOpusEnc.ps1) — archived Windows PowerShell version (unmaintained due to PowerShell binary piping / logging limitations).
- [legacy/MkvOpusEnc.py](legacy/MkvOpusEnc.py) — archived backup of the original Python script before the streaming pipeline & normalization overhaul.
