# MkvOpusEnc — Detailed Documentation

Full technical reference for [MkvOpusEnc.py](../MkvOpusEnc.py). For a quick start, see the main [README.md](../README.md).

## Pipeline Overview

MkvOpusEnc scans the current working directory for `*.mkv` files (ignoring `temp-output-*`) and processes each file through a streaming `ffmpeg → opusenc → mkvmerge` pipeline:

1. **Inspection (`ffprobe` + `mkvmerge -J`):** Reads codecs, channel counts, channel layouts, sample rates, bitrates, BCP-47 languages, track names, track flags, exact track order, and nanosecond timestamp offsets (`minimum_timestamp`) without requiring `mediainfo`.
2. **Track Decision:**
   - **Without `--downmix`:** All `aac` and `opus` tracks (mono, stereo, 5.1, 7.1, etc.) are remuxed untouched. All other codecs (DTS, DTS-HD, TrueHD, AC3, E-AC3, FLAC, PCM, etc.) are re-encoded to Opus VBR preserving their channel layout.
   - **With `--downmix`:** Stereo and mono (`<= 2ch`) `aac` and `opus` tracks are still remuxed untouched. Any multi-channel (`> 2ch`) audio track — including `aac` and `opus` — is downmixed to stereo Opus.
3. **Pass 1 — Loudness Analysis (skipped with `--no-norm`):**
   - Runs `ffmpeg` directly against the source MKV with `-drc_scale 0`, applying the selected downmix filter (if any) before `loudnorm=I=...:LRA=50.0:tp=-1.5[:dual_mono=true]:print_format=json`.
   - Extracts the last valid JSON block containing `"input_i"`, so filenames containing `{edition-...}` or `{imdb-...}` never break parsing.
4. **Pass 2 — Streaming Encode (`ffmpeg → opusenc`):**
   - Pipes lossless 24-bit FLAC (`-compression_level 0 -frame_size 4096 -fflags +bitexact`) straight from `ffmpeg` into `opusenc` with zero multi-GB temporary FLAC files on disk.
   - Resamples once directly to `48000 Hz` using `soxr` (`precision=28`) when available in FFmpeg, falling back to `aresample=48000` otherwise.
   - Passes `--discard-comments --discard-pictures` to `opusenc` so `Lavf`/`Lavc` tags do not leak into the Opus stream.
   - Logs `loudnorm`'s Pass 2 summary (including whether `Linear` or `Dynamic` mode ran) and `opusenc`'s encoding summary into `conv_logs/<file>.log`.
5. **Source Sample-Rate Header Tagging (RFC 7845):**
   - Opus always encodes internally at 48 kHz. For non-48 kHz sources (e.g., 44.1 kHz or 96 kHz), the script patches `OpusHead`'s informational `Input Sample Rate` field and recalculates Ogg page 0's CRC-32 so the final MKV header still reports the original source sample rate without forcing an extra lossy resample inside `opusenc`.
6. **Final Muxing (`mkvmerge`):**
   - Preserves BCP-47 language tags (`language_ietf`), track names, `default`, `forced`, `commentary`, `hearing_impaired`, `visual_impaired`, and `original` flags, exact original `--track-order`, and exact millisecond `--sync` derived from `minimum_timestamp`.
   - Always runs a clean `mkvmerge` remux even when all audio tracks are already in the target format, repairing container/header issues (such as missing subtitle element counts).
   - Treats `mkvmerge` exit code `1` (completed with warnings) as valid output while logging the warnings.

## Loudness Normalization

| Parameter | Default | Notes |
|---|---|---|
| `--norm-i` (normal mode) | `-23.0 LUFS` | EBU R128 film/surround standard |
| `--norm-i` (`--downmix` mode) | `-18.0 LUFS` | Better for TV / laptop / late-night stereo playback |
| `--norm-tp` | `-1.5 dBTP` | Headroom against Opus inter-sample peak overshoot |
| `LRA` | `50.0 LU` | FFmpeg's max LRA — avoids premature dynamic compression |
| Mono tracks (`1ch`) | `dual_mono=true` | Prevents mono dialogue from playing 3 dB louder on stereo speakers |
| `--no-norm` | Off | Disables normalization completely (single-pass encode) |

Passing `--norm-i` explicitly overrides the mode-specific default.

## Opus VBR Bitrates (Quality-First)

Allocated at ~64 kbps per full-range channel (matching transparent 128 kbps stereo parity):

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

## Downmix Profiles (`--downmix [MODE]`)

All modes read `ffprobe`'s exact `channel_layout` (`5.1` back `BL/BR` vs `5.1(side)` `SL/SR`, `5.0`, `6.1`, `7.1`, `4.0`, `quad`, `3.0`, `2.1`, etc.) and use FFmpeg `pan '<'` renormalization so the downmix cannot clip:

- **`nightmode`** *(default when `--downmix` is passed)* — Jellyfin `NightmodeDialogue` (Collier / Harrelson): `FC + 0.30*FL + 0.30*surround` (+10.5 dB center lift, LFE omitted). Maximizes dialogue intelligibility while taming loud action scenes.
- **`balanced`** — Dialogue-forward natural mix: `FC + 0.50*FL + 0.40*surround` (+6 dB center lift). Keeps voices clear over action while preserving fuller music and ambience.
- **`standard`** — Neutral ITU-R BS.775 / RFC 7845 surround-to-stereo downmix: `FL + 0.707*FC + 0.707*surround`.

## Installation

All required tools must be on `PATH`: Python 3.8+, `ffmpeg`, `ffprobe`, `mkvmerge`, and `opusenc`.

### Windows (`winget`)

```powershell
winget install Gyan.FFmpeg MoritzBunkus.MKVToolNix
```

Download `opusenc` from: https://github.com/Chocobo1/opus-tools_win32-build

### Linux (Debian / Ubuntu)

```bash
sudo apt-get update
sudo apt-get install ffmpeg mkvtoolnix opus-tools
```

### Verify PATH

```bash
ffmpeg -version
ffprobe -version
mkvmerge --version
opusenc --version
```

## CLI Reference

```bash
python MkvOpusEnc.py                           # Normal mode (-23.0 LUFS), remuxes AAC/Opus
python MkvOpusEnc.py --downmix                 # NightmodeDialogue downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix balanced        # Dialogue-forward balanced downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix standard        # Neutral ITU/RFC 7845 downmix (-18.0 LUFS)
python MkvOpusEnc.py --no-norm                 # Disable loudness normalization (single-pass)
python MkvOpusEnc.py --norm-i -20 --norm-tp -1.5
```

- `--downmix [MODE]`: Downmix multi-channel (`>2ch`) tracks (including AAC/Opus) to stereo (`nightmode`, `balanced`, `standard`).
- `--norm-i LUFS`: Target integrated loudness in LUFS (default: `-23.0`, or `-18.0` with `--downmix`).
- `--norm-tp dBTP`: True-peak ceiling in dBTP (default: `-1.5`).
- `--no-norm`: Skip loudness normalization completely.

## Output Layout

Created automatically when at least one `.mkv` file is present:

- `completed/` — processed MKV files
- `original/` — moved source MKV files
- `conv_logs/` — per-file logs (`loudnorm`, `opusenc`, and `mkvmerge` output)

## Legacy Scripts

Previous versions are archived in [legacy/](../legacy/):

- [legacy/MkvOpusEnc.ps1](../legacy/MkvOpusEnc.ps1) — archived Windows PowerShell version (unmaintained due to PowerShell binary piping / logging limitations).
- [legacy/MkvOpusEnc.py](../legacy/MkvOpusEnc.py) — archived backup of the original Python script prior to the streaming pipeline overhaul.
