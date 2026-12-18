# MkvOpusEnc

Batch MKV audio processor (`MkvOpusEnc.py`) that normalizes and encodes non-AAC/Opus audio tracks to high-quality Opus VBR via a streaming `ffmpeg → opusenc → mkvmerge` pipeline while preserving all track metadata, flags, sync, and track order.

For full technical details (loudness defaults, bitrate table, downmix formulas, verification checks, installation guides, and pipeline internals), see [docs/README.md](docs/README.md).

## Key Features

- **Smart codec handling:** Remuxes `aac` and `opus` untouched (or downmixes `>2ch` AAC/Opus when `--downmix` is used); encodes all other codecs to Opus VBR.
- **Two-pass, pure-linear EBU R128 normalization:** Pass 1 measures loudness, true peak, and LRA (`ebur128`); Pass 2 applies a single `volume=` gain — no compression, no limiting, LRA untouched. If the target would push peaks above `--norm-tp`, the target is **auto-lowered** instead. Defaults: `-23.0 LUFS` (no downmix), `-18.0 LUFS` (`nightmode`/`balanced`), `-20.0 LUFS` (`standard`/`lfe`), `-1.5 dBTP`.
- **Layout-aware stereo downmix:** `--downmix` supports `nightmode` (default, Jellyfin `NightmodeDialogue`), `balanced` (+6 dB dialogue lift), `standard` (neutral ITU/RFC 7845), and `lfe` (cinematic full-range fold-down that **keeps the LFE** through a zero-phase 120 Hz 4th-order Butterworth low-pass).
- **Post-encode verification (default on):** Re-measures every encoded Opus track and warns about clipping risk, true-peak overshoot, loudness drift, silent/corrupt output, and duration mismatches. Skip with `--no-verify`.
- **Fast & lossless piping:** Zero multi-GB temp FLACs; a single 48 kHz `soxr` resample only for non-48 kHz sources, with RFC 7845 `OpusHead` source sample-rate tagging.
- **Full MKV preservation:** Keeps BCP-47 languages, track names, flags (`default`, `forced`, `commentary`, `hearing_impaired`, `visual_impaired`, `original`), exact `--track-order`, and exact `--sync` via `mkvmerge -J`. Always runs a clean remux to repair container/header issues.

## Requirements

Python 3.8+, `ffmpeg`, `ffprobe`, `mkvmerge`, and `opusenc` on `PATH` (see [docs/README.md#installation](docs/README.md#installation)).

## Usage

Run from a folder containing your `.mkv` files:

```bash
python MkvOpusEnc.py                     # Preserve layouts (-23.0 LUFS), remux AAC/Opus
python MkvOpusEnc.py --downmix           # NightmodeDialogue stereo downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix balanced  # Dialogue-forward balanced downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix standard  # Neutral ITU/RFC 7845 stereo downmix (-20.0 LUFS)
python MkvOpusEnc.py --downmix lfe       # Cinematic LFE-preserving stereo downmix (-20.0 LUFS)
python MkvOpusEnc.py --no-norm           # Skip loudness normalization
python MkvOpusEnc.py --no-verify         # Skip the post-encode verification pass
```

| Option | Description |
|---|---|
| `--downmix [MODE]` | Downmix `>2ch` tracks (including AAC/Opus) to stereo: `nightmode` (default), `balanced`, `standard`, or `lfe`. |
| `--norm-i LUFS` | Target integrated loudness (default: `-23.0`; `-18.0` for `nightmode`/`balanced`; `-20.0` for `standard`/`lfe`). Auto-lowered when peaks require it. |
| `--norm-tp dBTP` | True-peak ceiling (default: `-1.5`). |
| `--no-norm` | Disable loudness normalization completely. |
| `--verify` / `--no-verify` | Enable (default) or skip post-encode verification. |

Outputs are organized into `completed/`, `original/`, and `conv_logs/`.

## Documentation & Legacy

- Detailed documentation: [docs/README.md](docs/README.md)
- Archived previous versions: [legacy/MkvOpusEnc.ps1](legacy/MkvOpusEnc.ps1), [legacy/MkvOpusEnc.py](legacy/MkvOpusEnc.py)
