# MkvOpusEnc technical reference

See the [quick start](../README.md) for typical commands. [MkvOpusEnc.py](../MkvOpusEnc.py) uses the Python standard library and four command-line tools.

## Installation

Use Python 3.8 or later. Make sure `ffmpeg`, `ffprobe`, `mkvmerge`, and `opusenc` are on `PATH`.

### Arch Linux

```bash
sudo pacman -S ffmpeg mkvtoolnix-cli opus-tools
```

### Debian and Ubuntu

```bash
sudo apt-get update
sudo apt-get install ffmpeg mkvtoolnix opus-tools
```

### Windows

```powershell
winget install Gyan.FFmpeg MoritzBunkus.MKVToolNix
```

Download [opus-tools for Windows](https://github.com/Chocobo1/opus-tools_win32-build) and add the folder containing `opusenc.exe` to `PATH`.

### Check the installation

```bash
ffmpeg -version
ffprobe -version
mkvmerge --version
opusenc --version
```

The script checks tool availability at startup. When you request compression or restoration, it also checks `ffmpeg -filters` for the required filters and stops before processing files if any are missing.

## CLI reference

```text
python3 MkvOpusEnc.py [--downmix [MODE]] [--audio-drc {off,mild,moderate,strong}]
                      [--audio-restore FILTERS] [--norm-i LUFS] [--norm-tp dBTP]
                      [--no-norm] [--verify | --no-verify]
```

For example, to make a stereo mix with moderate compression and a custom loudness target, run the following command in the input folder.

```bash
python3 MkvOpusEnc.py --downmix balanced --audio-drc moderate --norm-i -20 --norm-tp -2
```

## Which tracks are encoded?

The script scans the working directory for `*.mkv`, ignoring `temp-output-*`. It reads stream details from `ffprobe` and track IDs, flags, languages, and timing from `mkvmerge -J`. A remux copies the original audio without applying filters or normalization.

| Source audio | Default | With optional processing |
|---|---|---|
| Mono or stereo AAC and Opus | Remux | Re-encode for active DRC or restoration. Downmix alone has no effect. |
| Surround AAC and Opus | Remux | Downmix to stereo Opus with `--downmix`. Otherwise re-encode for restoration only if the layout is known and compatible. |
| Other codecs, including AC3, DTS, TrueHD, FLAC, and PCM | Encode to Opus unless the layout is incompatible | With `--downmix`, encode surround as stereo Opus. Apply requested filters where supported. |

### Surround layouts without downmix

Keeping surround is the default. The FLAC pipe and Opus mapping family 1 use fixed speaker positions for three through eight channels. For tracks that would be encoded, the script checks the reported speakers before sending samples to `opusenc`.

| Source layout | Handling |
|---|---|
| `3.0`, `quad`, `5.0`, `5.1`, `6.1`, `7.1` | Encode directly. If an explicit list gives the same speakers in another order, reorder them with `channelmap`. |
| `quad(side)`, `5.0(side)`, `5.1(side)` | Map the single surround pair to the back pair in `quad`, `5.0`, or `5.1`. |
| `6.1(back)` | Map to `6.1` with `channelmap=0\|1\|2\|3\|6\|4\|5:6.1`. This moves back center ahead of the surround pair. |
| `2.1`, `3.0(back)`, `3.1`, `4.0`, `4.1`, `6.0`, `7.0`, `7.1(wide)`, `7.1(wide-side)`, `5.1.2`, other incompatible speaker sets, or more than eight channels | Warn and remux untouched, even when restoration is requested. |
| Unknown or missing layout, three through eight channels | Remux AAC and Opus even with restoration. For other codecs, encode with a warning that speaker order cannot be confirmed. |

## Processing order

1. FFmpeg decodes the chosen stream with decoder DRC disabled (`-drc_scale 0`). Both passes use the same pre-gain chain, in order of restoration, downmix or channel mapping, compression, and resampling. Filtering runs in floating point so intermediate peaks above 0 dBFS are preserved for Pass 1 measurement and Pass 2 linear gain before the final 24-bit integer FLAC export.
2. Pass 1 uses `ebur128=peak=true` to measure integrated loudness, true peak, and loudness range (LRA). Mono uses `dualmono=true` to account for playback on two speakers. Only the final meter summary is parsed.
3. Pass 2 applies the planned linear gain, followed by a limiter if DRC is active. `--no-norm` skips Pass 1 and the gain stage. Requested filters, including the DRC limiter, still run.
4. FFmpeg sends lossless 24-bit FLAC directly to `opusenc` with `-compression_level 0 -frame_size 4096 -bits_per_raw_sample 24 -fflags +bitexact`. Metadata is stripped from the pipe, and `opusenc` discards comments and pictures. The script logs the filter graph and up to 20 lines of FFmpeg warnings even on success.
5. The script verifies encoded tracks, muxes the MKV, then checks the final audio streams. `--no-verify` skips both verification stages.

Only non-48 kHz sources need sample-rate conversion. FFmpeg uses `aresample=48000:resampler=soxr:precision=28` when available and `aresample=48000` otherwise. Resampling precedes the Pass 1 meter and Pass 2 gain. The pipe ends with `aformat=sample_fmts=s32:sample_rates=48000`. For other source rates, the script restores the informational input sample rate in `OpusHead` (RFC 7845 §5.1) and recalculates the first Ogg page’s CRC-32.

## Optional DRC and restoration

### Restoration

`--audio-restore FILTERS` accepts a comma-separated subset of the following names. The default is off. Repeated names run once, and filters run in table order before any downmix.

| Name | FFmpeg filter | Purpose |
|---|---|---|
| `declick` | `adeclick` | Remove isolated clicks |
| `declip` | `adeclip` | Repair clipped peaks |
| `fft` | `afftdn=noise_reduction=10:noise_floor=-50` | Reduce noise in the frequency domain |
| `nlmeans` | `anlmdn=strength=0.00001:patch=0.002:research=0.006` | Reduce broadband noise using non-local means |

At 48 kHz, `fft` buffers 25 ms and `nlmeans` buffers 8 ms. The script computes the combined delay in whole samples at the source rate. For `fft` it counts two 12.5 ms hops, and for `nlmeans` it rounds the 2 ms patch and 6 ms search windows separately. Before denoising, `apad` adds that much silence to flush the last real samples. Afterward `atrim` removes the delayed start and `asetpts` resets timestamps. The original MKV track offset is restored during muxing.

Because `declip` reconstructs clipped waveform peaks above 0 dBFS in floating point, running it with `--no-norm` (and without `--audio-drc`) prints a warning—without a linear gain or limiter before the 24-bit integer FLAC pipe, peaks above 0 dBFS will clip again.

### Dynamic range compression

`--audio-drc {off,mild,moderate,strong}` defaults to `off`. For mono, stereo, and downmixed output, FFmpeg applies `acompressor` with RMS detection after any downmix. Preserved surround skips DRC with a log message to avoid linking gain to the LFE channel.

| Preset | Threshold | Ratio | Attack | Release |
|---|---:|---:|---:|---:|
| `mild` | 0.177 | 1.5 | 20 ms | 250 ms |
| `moderate` | 0.125 | 2.5 | 15 ms | 220 ms |
| `strong` | 0.063 | 4.0 | 10 ms | 200 ms |

After gain, `alimiter` uses the amplitude corresponding to `--norm-tp`, a 5 ms attack, and a 50 ms release. `level=false:latency=true` disables automatic level boosting and compensates for limiter delay. Decoded Opus peaks can still exceed the target.

## Loudness normalization

The script applies a single gain to the measured signal. If the desired gain would exceed the peak ceiling, it lowers the effective target and logs the adjustment.

```text
needed_gain     = norm_i  - measured_I
max_linear_gain = norm_tp - measured_TP
gain_db         = min(needed_gain, max_linear_gain)
```

| Option | Default | Accepted values |
|---|---|---|
| `--norm-i` | −23 LUFS without downmix, −18 for `nightmode` or `balanced`, −20 for `standard` or `lfe` | −70 to −5 LUFS |
| `--norm-tp` | −1.5 dBTP to allow for Opus coding overshoot | −20 to 0 dBTP |

An explicit `--norm-i` overrides the mode default for every encoded track, including mono and stereo tracks. Linear gain preserves LRA. Compression and limiting only run with active DRC. Gain is omitted for tracks below the −70 LUFS gate, missing peak measurements, or gain magnitudes below 0.0001 dB.

## Downmix profiles

`--downmix [MODE]` converts tracks with more than two channels to stereo. With no mode argument it selects `nightmode`. Omit the option entirely to keep surround.

The script resolves `ffprobe` layout names using the installed `ffmpeg -layouts` definitions and a built-in fallback table. It also accepts explicit speaker lists such as `FL+FR+FC+LFE+SL+SR`. The matrix uses actual speakers, so `6.0` keeps back center (`BC`), `7.0` uses both side and back pairs, and `5.1.2` drops the height channels. The log lists omitted speakers.

For unknown layouts, the script warns and assumes positional `5.0`, `5.1`, or `7.1` order for five, six, or eight channels respectively. Other unknown layouts use FFmpeg’s `aresample=ochl=stereo` fallback.

The first three modes use FFmpeg’s `pan` operator `<` to renormalize each output. The table shows left-channel weights before renormalization. The right channel mirrors them.

| Mode | Front left | Center | One surround | Each of two surrounds | Back center | Quad surround | LFE on 2.1 |
|---|---:|---:|---:|---:|---:|---:|---:|
| `nightmode` | 0.30 | 1 | 0.30 | 0.30 | 0.212 | 0.50 | omitted |
| `balanced` | 0.50 | 1 | 0.40 | 0.35 | 0.28 | 0.707 | 0.20 |
| `standard` | 1 | 0.707 | 0.707 | 0.50 | 0.50 | 0.707 | 0.50 |

Without a center, front left and right have unit weight. Front-wide speakers substitute for a missing center on their respective sides or join the surrounds when a center is present. These modes omit LFE outside the 2.1 exception.

### LFE-preserving fold-down

`--downmix lfe` uses these weights for the speakers present in the input.

```text
L = 1.0*FL + 0.707*FC + 1.0*FLC + 0.707*SL + 0.707*BL + 0.5*BC + 0.8*LFE
R = 1.0*FR + 0.707*FC + 1.0*FRC + 0.707*SR + 0.707*BR + 0.5*BC + 0.8*LFE
```

- A zero-phase 120 Hz fourth-order Butterworth low-pass uses `firequalizer` with gain `1/sqrt(1+(f/120)^8)` on LFE only. It selects LFE by channel ID (`eq(chid,3)`) or position (`eq(ch,3)` for unnamed six- and eight-channel layouts). Inputs without LFE skip this stage.
- `asetpts=PTS-STARTPTS` rebases timestamps before the FIR filter and `atrim=start=0` removes 40 ms of negative-time pre-ringing. A muted copy of the input sets the exact length for `amix=duration=first`, cutting the 40 ms decay tail without relying on container duration.
- With normalization, the floating-point `pan` sum uses `=` so Pass 1 can measure peaks above 0 dBFS. With `--no-norm` or when no safe gain can be planned, the encoder uses the renormalized `<` matrix to protect the FLAC pipe.

## Opus VBR bitrates

| Channels | Typical layout | Bitrate |
|---|---|---:|
| 1 | Mono | 64 kbps |
| 2 | Stereo | 128 kbps |
| 3 | 3.0 | 192 kbps |
| 4 | Quad | 256 kbps |
| 5 | 5.0 | 320 kbps |
| 6 | 5.1 | 320 kbps |
| 7 | 6.1 | 384 kbps |
| 8 | 7.1 | 448 kbps |

## Post-encode verification

`--verify` is on by default. Each encoded Opus file is decoded and remeasured for integrated loudness, true peak, LRA, and duration before muxing.

| Check | Warning condition |
|---|---|
| Clipping risk | True peak above 0 dBTP |
| Peak overshoot | True peak more than 1 dB above `--norm-tp` on a normalized track |
| Loudness drift | More than 1 LU from the effective target. With DRC, a result below target by more than 1 LU is a note because the limiter can reduce loudness. |
| Silence or corruption | Decode or meter failure, or silence unless Pass 1 also measured silence. With `--no-norm`, source loudness is unknown. |
| Duration | Encoded duration unavailable or more than 0.25 s from the source track duration |

Duration comparisons use per-track metadata only. For delayed tracks, the script accepts either a track length or an end timestamp in the `DURATION` tag. It skips the comparison if track duration is missing.

### Final MKV

After `mkvmerge` finishes, `ffprobe` checks the final MKV, including remux-only files. The script compares the audio track count, channel counts, and known speaker layouts in order against the source and planned conversions (tracks whose source layout was unknown are noted as unverified). It checks each audio start relative to the first video stream, ignoring attached pictures—or compares audio start timestamps directly on audio-only MKVs. Missing timestamps or a change greater than 50 ms produce a warning.

Warnings appear under `[Final MKV]` in the log and count alongside Opus warnings in the per-file and batch summaries. Warnings do not prevent delivery. `--no-verify` skips both stages.

## Muxing and output

Every file with audio passes through `mkvmerge`, including files where all audio is copied. The script restores original track order, BCP-47 languages, titles, default and forced flags, accessibility flags, commentary and original flags, and millisecond offsets derived from `minimum_timestamp`. Exit code 1 from `mkvmerge` indicates completion with warnings.

- `completed/` contains the resulting MKVs.
- `original/` contains the moved source files.
- `conv_logs/` contains per-file logs with track decisions, filter graphs, measurements, warnings, and muxing output.

Previous [PowerShell](../legacy/MkvOpusEnc.ps1) and [Python](../legacy/MkvOpusEnc.py) versions are archived in [legacy/](../legacy/).
