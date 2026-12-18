# MkvOpusEnc — Detailed Documentation

Full technical reference for [MkvOpusEnc.py](../MkvOpusEnc.py). For a quick start, see the main [README.md](../README.md).

## Pipeline Overview

MkvOpusEnc scans the current working directory for `*.mkv` files (ignoring `temp-output-*`) and processes each file through a streaming `ffmpeg → opusenc → mkvmerge` pipeline:

1. **Inspection (`ffprobe` + `mkvmerge -J`):** Reads codecs, channel counts, channel layouts, sample rates, bitrates, BCP-47 languages, track names, track flags, exact track order, per-track durations, and nanosecond timestamp offsets (`minimum_timestamp`) without requiring `mediainfo`.
2. **Track Decision:**
   - **Without `--downmix`:** All `aac` and `opus` tracks (mono, stereo, 5.1, 7.1, etc.) are remuxed untouched. All other codecs (DTS, DTS-HD, TrueHD, AC3, E-AC3, FLAC, PCM, etc.) are re-encoded to Opus VBR preserving their channel layout.
   - **With `--downmix`:** Stereo and mono (`<= 2ch`) `aac` and `opus` tracks are still remuxed untouched. Any multi-channel (`> 2ch`) audio track — including `aac` and `opus` — is downmixed to stereo Opus.
3. **Pass 1 — Loudness Analysis (skipped with `--no-norm`):**
   - Runs `ffmpeg` directly against the source MKV with `-drc_scale 0`, applying the selected downmix filter (if any) before `ebur128=peak=true[:dualmono=true]`, so Pass 1 measures exactly the signal Pass 2 encodes (in float, so downmix peaks above 0 dBFS are measured unclipped).
   - Reports EBU R128 integrated loudness, 4× oversampled true peak, and EBU Tech 3342 LRA. Only the text after the last `[Parsed_ebur128_N @ …] Summary:` marker is parsed, so filenames containing `{edition-...}` or other odd characters never break parsing.
4. **Pass 2 — Pure Linear Gain + Streaming Encode (`ffmpeg → opusenc`):**
   - Applies one linear `volume=<gain>dB` (see [Loudness Normalization](#loudness-normalization)); no `loudnorm`, no compression, no limiter. The volume filter is omitted entirely when the gain is below `0.0001 dB`.
   - Pipes lossless 24-bit FLAC (`-compression_level 0 -frame_size 4096 -fflags +bitexact`) straight from `ffmpeg` into `opusenc` with zero multi-GB temporary FLAC files on disk.
   - Resamples **only non-48 kHz sources** (44.1 kHz, 96 kHz, …) once to `48000 Hz` using `soxr` (`precision=28`) when available in FFmpeg, falling back to `aresample=48000` otherwise. Native 48 kHz sources are never resampled.
   - Passes `--discard-comments --discard-pictures` to `opusenc` so `Lavf`/`Lavc` tags do not leak into the Opus stream.
   - Logs the planned gain, any auto-lowered target, the exact Pass 2 filter chain, and `opusenc`'s encoding summary into `conv_logs/<file>.log`.
5. **Source Sample-Rate Header Tagging (RFC 7845):**
   - Opus always encodes internally at 48 kHz. For non-48 kHz sources, the script patches `OpusHead`'s informational `Input Sample Rate` field and recalculates Ogg page 0's CRC-32 so the final MKV header still reports the original source sample rate without forcing an extra lossy resample inside `opusenc`.
6. **Post-Encode Verification (default on, `--no-verify` to skip):** Re-measures every encoded `.opus` file before muxing — see [Post-Encode Verification](#post-encode-verification).
7. **Final Muxing (`mkvmerge`):**
   - Preserves BCP-47 language tags (`language_ietf`), track names, `default`, `forced`, `commentary`, `hearing_impaired`, `visual_impaired`, and `original` flags, exact original `--track-order`, and exact millisecond `--sync` derived from `minimum_timestamp`.
   - Always runs a clean `mkvmerge` remux even when all audio tracks are already in the target format, repairing container/header issues (such as missing subtitle element counts).
   - Treats `mkvmerge` exit code `1` (completed with warnings) as valid output while logging the warnings.
   - Prints a per-file verification summary, and a batch summary (`OK (verified)`, `DONE with N verification warning(s)`, `FAILED: …`) after all files.

## Loudness Normalization

Pass 2 applies a **single linear gain** computed from the Pass 1 measurement:

```text
needed_gain     = norm_i  - measured_I
max_linear_gain = norm_tp - measured_TP
gain_db         = min(needed_gain, max_linear_gain)
```

- When the target can be reached without exceeding the true-peak ceiling, the output lands on `--norm-i` exactly.
- When it cannot (typical for wide-dynamic-range film mixes), the target is **auto-lowered** to `measured_I + gain_db` so the loudest peak lands on `--norm-tp`. The log states e.g. *“Target auto-lowered from -23.0 to -27.2 LUFS to preserve dynamic range and stay within -1.5 dBTP without dynamic compression.”*
- Because the gain is the same for every sample, LRA, transients and the mix balance are preserved bit-for-bit (apart from the gain itself). This replaces the previous `loudnorm … linear=true` Pass 2, which silently fell back to dynamic compression/limiting when the true peak did not fit, and forced an internal 192 kHz round-trip.
- Silent/near-silent tracks (no block above the BS.1770 −70 LUFS absolute gate) and tracks whose true peak cannot be measured are encoded without gain.

| Parameter | Default | Rationale |
|---|---|---|
| `--norm-i` (no `--downmix`) | `-23.0 LUFS` | EBU R128 programme loudness for surround/film. |
| `--norm-i` (`nightmode`, `balanced`) | `-18.0 LUFS` | Dialogue-forward stereo for TV / laptop / late-night listening. Surrounds and LFE are attenuated, so the peak-to-loudness ratio is low enough to reach −18 linearly. |
| `--norm-i` (`standard`, `lfe`) | `-20.0 LUFS` | Full-range cinematic fold-downs keep surround energy (and the LFE). 2 dB more peak headroom means typical film PLRs (18–20 dB) still reach the target linearly instead of being auto-lowered title by title. |
| `--norm-tp` | `-1.5 dBTP` | Headroom for Opus coding overshoot. Measured overshoot on band-limited programme material is ~0.1–0.7 dB (up to ~2 dB only on pathological full-band content), so −1.5 keeps the decoded output below 0 dBTP in practice while costing only 0.5 dB versus the −1.0 dBTP streaming norm. The verification pass flags the rare exceptions. |
| Mono tracks (`1ch`) | dual-mono | Measured as dual-mono so mono dialogue does not play 3 dB louder on stereo speakers. |
| `--no-norm` | Off | Disables normalization completely (single-pass encode). |

- Passing `--norm-i` explicitly overrides the mode-specific default. With `--downmix`, the mode's target also applies to re-encoded tracks that are not downmixed (e.g. a stereo DTS track).
- Accepted ranges: `--norm-i` from `-70` to `-5` LUFS, `--norm-tp` from `-20` to `0` dBTP.
- There is no LRA option: pure linear gain never changes LRA, so the old `LRA=50` `loudnorm` constant is gone.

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

All modes read `ffprobe`'s exact `channel_layout` (`5.1` back `BL/BR` vs `5.1(side)` `SL/SR`, `5.0`, `6.1`, `7.1`, `4.0`, `quad`, `3.0`, `2.1`, etc.). When the container omits the layout (e.g. PCM in MKV reports `unknown`), positional fallbacks assume FFmpeg's default 8ch = 7.1, 6ch = 5.1, 5ch = 5.0 channel order.

- **`nightmode`** *(default when `--downmix` is passed without MODE)* — Jellyfin `NightmodeDialogue` (Collier / Harrelson): `FC + 0.30*FL + 0.30*surround` (+10.5 dB center lift, LFE omitted). Maximizes dialogue intelligibility while taming loud action scenes. Uses `pan '<'` renormalization (cannot clip).
- **`balanced`** — Dialogue-forward natural mix: `FC + 0.50*FL + 0.40*surround` (+6 dB center lift). Keeps voices clear over action while preserving fuller music and ambience. Uses `pan '<'`.
- **`standard`** — Neutral ITU-R BS.775 / RFC 7845 surround-to-stereo downmix: `FL + 0.707*FC + 0.707*surround`. Uses `pan '<'`.
- **`lfe`** — Cinematic full-range fold-down that **keeps the LFE**:

  ```text
  L = 1.0*FL + 0.707*FC + 1.0*FLC + 0.707*SL + 0.707*BL + 0.5*BC + 0.8*LFE
  R = 1.0*FR + 0.707*FC + 1.0*FRC + 0.707*SR + 0.707*BR + 0.5*BC + 0.8*LFE
  ```

  - The same matrix serves every named layout; channels a layout does not have are simply ignored. Channels outside the matrix (e.g. height channels of `5.1.2`/`7.1.4`) are dropped and listed in the log.
  - The LFE is first band-limited by a **zero-phase 120 Hz 4th-order Butterworth low-pass** (`firequalizer`, gain `1/sqrt(1+(f/120)^8)`, `multi=on`, `delay=0.04`, `zero_phase=on`). Measured: −0.03 dB at 60 Hz, −3.0 dB at 120 Hz, −24 dB at 240 Hz, −74 dB at 1 kHz; all other channels pass through unchanged.
  - The filter selects the LFE by FFmpeg channel ID (`eq(chid,3)` = `AV_CHAN_LOW_FREQUENCY`) for named layouts, and by position (`eq(ch,3)`) for unnamed 6ch/8ch layouts, where FFmpeg reports no channel ID. Layouts without an LFE (`5.0`, `3.0`, `quad`, …) skip the filter entirely (no FFT work).
  - `asetpts=PTS-STARTPTS` runs before the filter and `atrim=start=0` after it: the zero-phase FIR emits 40 ms of pre-ringing at negative timestamps, which `atrim` removes, and the rebase guarantees this works for tracks with delayed (+) or negative initial timestamps (container delays are re-applied by `mkvmerge --sync`). Result: sample-exact sync; the track only gains a 40 ms decay tail at its very end.
  - With normalization on, `pan` uses `=` (no renormalization) in a float pipeline: the sum may exceed 0 dBFS, Pass 1 measures that true peak, and Pass 2's linear gain brings it under `--norm-tp`. With `--no-norm` (or when no gain can be applied, e.g. a silent track) it uses `<` so the 24-bit output cannot clip.

## Post-Encode Verification

Enabled by default; `--no-verify` skips it for maximum speed. After `opusenc` finishes, each encoded `.opus` file is decoded and measured with the same EBU R128 meter as Pass 1 (`ebur128=peak=true`, dual-mono for mono), and its duration is read with `ffprobe`. The log reports post-Opus **Integrated Loudness (LUFS)**, **True Peak (dBTP)**, **LRA (LU)**, and duration, followed by a per-file summary.

| Check | Warning when | Applies |
|---|---|---|
| Clipping risk | post-Opus true peak `> 0.0 dBTP` | always |
| True-peak overshoot | post-Opus true peak `> --norm-tp + 1.0 dB` (normal Opus overshoot is ~0.1–0.7 dB) | when a gain was applied |
| Loudness drift | post-Opus integrated loudness deviates `> 1.0 LU` from the effective (possibly auto-lowered) target | when a gain was applied |
| Silent / corrupt output | no measurable loudness although the source measured non-silent, or the file cannot be decoded | always (with `--no-norm`, any silent output is flagged because the source loudness is unknown) |
| Duration mismatch | encoded duration differs `> 0.25 s` from the source track's duration | when the source has per-track duration metadata |

Notes:

- Source durations come from per-track metadata (`DURATION` statistics tags). Because FFmpeg's Matroska muxer stores the track's *end* timestamp there while `mkvmerge` stores its length, both interpretations are accepted for delayed tracks. Container-level durations are never used for this check (they may belong to a longer video track).
- Verification warnings never abort processing; files with warnings are still muxed and reported as `DONE with N verification warning(s)` in the batch summary.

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
python MkvOpusEnc.py --downmix standard        # Neutral ITU/RFC 7845 downmix (-20.0 LUFS)
python MkvOpusEnc.py --downmix lfe             # Cinematic LFE-preserving downmix (-20.0 LUFS)
python MkvOpusEnc.py --no-norm                 # Disable loudness normalization (single-pass)
python MkvOpusEnc.py --no-verify               # Skip post-encode verification
python MkvOpusEnc.py --norm-i -20 --norm-tp -1.5
```

- `--downmix [MODE]`: Downmix multi-channel (`>2ch`) tracks (including AAC/Opus) to stereo (`nightmode`, `balanced`, `standard`, `lfe`).
- `--norm-i LUFS`: Target integrated loudness in LUFS (default: `-23.0`; `-18.0` for `nightmode`/`balanced`; `-20.0` for `standard`/`lfe`). Auto-lowered when the true-peak ceiling does not allow it.
- `--norm-tp dBTP`: True-peak ceiling in dBTP (default: `-1.5`).
- `--no-norm`: Skip loudness normalization completely.
- `--verify` / `--no-verify`: Enable (default) or skip post-encode verification.

## Output Layout

Created automatically when at least one `.mkv` file is present:

- `completed/` — processed MKV files
- `original/` — moved source MKV files
- `conv_logs/` — per-file logs (loudness measurements, gain plan, Pass 2 filter chain, `opusenc`, verification, and `mkvmerge` output)

## Legacy Scripts

Previous versions are archived in [legacy/](../legacy/):

- [legacy/MkvOpusEnc.ps1](../legacy/MkvOpusEnc.ps1) — archived Windows PowerShell version (unmaintained due to PowerShell binary piping / logging limitations).
- [legacy/MkvOpusEnc.py](../legacy/MkvOpusEnc.py) — archived backup of the original Python script prior to the streaming pipeline overhaul.
