# MkvOpusEnc

Batch-convert MKV audio to Opus VBR while keeping video, subtitles, track order, languages, flags, and sync. The script streams audio from FFmpeg to `opusenc`, so it needs no temporary FLAC files.

By default, MkvOpusEnc keeps surround sound, copies AAC and Opus tracks unchanged, and normalizes other audio before encoding. Surround layouts that Opus cannot represent are copied unchanged too.

## Quick start

Install Python 3.8+ and put `ffmpeg`, `ffprobe`, `mkvmerge`, and `opusenc` on your `PATH`. See the [installation guide](docs/README.md#installation) for platform-specific commands.

Run one of these commands from the folder containing your MKVs and the script. Each run processes **all** `.mkv` files in that folder.

```bash
python3 MkvOpusEnc.py                                  # Keep surround
python3 MkvOpusEnc.py --downmix                        # Stereo with clearer dialogue
python3 MkvOpusEnc.py --downmix lfe --audio-drc mild   # Keep bass and soften loud passages
python3 MkvOpusEnc.py --audio-restore declick,fft      # Reduce clicks and background noise
```

Successful runs write new MKVs to `completed/`, move the source files to `original/`, and save per-file logs in `conv_logs/`.

## Common options

- `--downmix [MODE]` converts surround tracks to stereo. Choose `nightmode` (when the mode is omitted), `balanced`, `standard`, or `lfe`.
- `--audio-drc` accepts `off` (default), `mild`, `moderate`, or `strong` for mono and stereo output. `--audio-restore` accepts a comma-separated selection of `declick,declip,fft,nlmeans`. Applying either option re-encodes affected AAC and Opus tracks.
- `--norm-i` sets the loudness target and `--norm-tp` sets the peak ceiling (default −1.5 dBTP). The target defaults to −23 LUFS with surround preserved, −18 for `nightmode` or `balanced`, and −20 for `standard` or `lfe`. Use `--no-norm` to skip normalization.
- Verification checks each encoded track and the finished MKV by default. Review warnings in the logs or use `--no-verify` to skip both checks.

See the [technical reference](docs/README.md) for speaker layouts, filter settings, and verification thresholds, or run `python3 MkvOpusEnc.py --help`. Older versions are in [legacy/](legacy/).
