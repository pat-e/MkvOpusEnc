# MkvOpusEnc

Batch MKV audio processor (`MkvOpusEnc.py`) that normalizes and encodes non-AAC/Opus audio tracks to high-quality Opus VBR via a streaming `ffmpeg → opusenc → mkvmerge` pipeline while preserving all track metadata, flags, sync, and track order.

For full technical details (loudness defaults, bitrate table, downmix formulas, installation guides, and pipeline internals), see [docs/README.md](docs/README.md).

## Key Features

- **Smart codec handling:** Remuxes `aac` and `opus` untouched (or downmixes `>2ch` AAC/Opus when `--downmix` is used); encodes all other codecs to Opus VBR.
- **Two-pass loudness normalization:** `ffmpeg loudnorm` (`-23.0 LUFS` default, `-18.0 LUFS` with `--downmix`, `LRA=50`, `TP=-1.5 dBTP`, `dual_mono=true` for mono), or `--no-norm` to skip.
- **Layout-aware stereo downmix:** `--downmix` supports `nightmode` (default, Jellyfin `NightmodeDialogue`), `balanced` (+6 dB dialogue lift), and `standard` (neutral ITU/RFC 7845).
- **Fast & lossless piping:** Zero multi-GB temp FLACs; single 48 kHz `soxr` resample with RFC 7845 `OpusHead` source sample-rate tagging.
- **Full MKV preservation:** Keeps BCP-47 languages, track names, flags (`default`, `forced`, `commentary`, `hearing_impaired`, `visual_impaired`, `original`), exact `--track-order`, and exact `--sync` via `mkvmerge -J`. Always runs a clean remux to repair container/header issues.

## Requirements

Python 3.8+, `ffmpeg`, `ffprobe`, `mkvmerge`, and `opusenc` on `PATH` (see [docs/README.md#installation](docs/README.md#installation)).

## Usage

Run from a folder containing your `.mkv` files:

```bash
python MkvOpusEnc.py                     # Preserve layouts (-23.0 LUFS), remux AAC/Opus
python MkvOpusEnc.py --downmix           # NightmodeDialogue stereo downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix balanced  # Dialogue-forward balanced downmix (-18.0 LUFS)
python MkvOpusEnc.py --downmix standard  # Neutral ITU/RFC 7845 stereo downmix
python MkvOpusEnc.py --no-norm           # Skip loudness normalization
```

| Option | Description |
|---|---|
| `--downmix [MODE]` | Downmix `>2ch` tracks (including AAC/Opus) to stereo: `nightmode` (default), `balanced`, or `standard`. |
| `--norm-i LUFS` | Target integrated loudness (default: `-23.0`, or `-18.0` with `--downmix`). |
| `--norm-tp dBTP` | True-peak ceiling (default: `-1.5`). |
| `--no-norm` | Disable loudness normalization completely. |

Outputs are organized into `completed/`, `original/`, and `conv_logs/`.

## Documentation & Legacy

- Detailed documentation: [docs/README.md](docs/README.md)
- Archived previous versions: [legacy/MkvOpusEnc.ps1](legacy/MkvOpusEnc.ps1), [legacy/MkvOpusEnc.py](legacy/MkvOpusEnc.py)
