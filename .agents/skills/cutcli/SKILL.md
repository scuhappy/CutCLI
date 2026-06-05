---
name: cutcli
description: Use when converting PPT, PPTX, or PDF lesson materials into narrated teaching videos; adding subtitles, multi-speaker narration, background music, fades, or simple video edits; or when Codex needs to install and call the CutCLI command-line video tool.
---

# CutCLI

Use the local `cutcli` command to turn lesson decks or PDFs into teaching videos and to perform simple video edits. The CLI is the execution layer; this skill only defines when and how to install, check, and call it.

## Check And Install

First check whether `cutcli` is available:

```bash
cutcli doctor
```

If `cutcli` is missing, install it from GitHub:

```bash
python3 -m pip install "git+https://github.com/scuhappy/CutCLI.git"
```

After installing, run:

```bash
cutcli doctor
```

If the install command fails because network or environment writes are restricted, request user approval instead of inventing another installer path.

## Conversion Workflow

For PPT/PPTX input, use PowerPoint-backed conversion. If PowerPoint is unavailable, tell the user that PPT/PPTX conversion depends on PowerPoint and ask for a PDF input instead.

For PDF input, render directly without PowerPoint:

```bash
cutcli render input.pdf output.mp4 --tts --subtitles both
```

For PPT/PPTX input:

```bash
cutcli render input.pptx output.mp4 --tts --subtitles both
```

For a higher-resolution teaching video:

```bash
cutcli render input.pptx output.mp4 --tts --subtitles both --size 1920x1080 --seconds-per-slide 5
```

## Narration And Subtitles

Use `--tts` when narration is requested. Use `--subtitles srt`, `--subtitles hard`, or `--subtitles both` based on the user's request.

For multi-speaker narration:

```bash
cutcli render input.pptx output.mp4 --tts --speaker-mode segment --speakers "Alice,Bob" --speaker-segment-mode segment --subtitles both
```

Use `--speaker-mode page` for alternating speakers by slide, and `--speaker-mode segment` for alternating speakers by text segment.

## Music And Edits

For background music:

```bash
cutcli render input.pptx output.mp4 --tts --subtitles both --bgm music.mp3 --bgm-volume 0.18
```

For simple trimming or resizing:

```bash
cutcli edit input.mp4 output.mp4 --start 00:00:10 --end 00:02:00 --scale 1280x720
```

Prefer keeping generated outputs in the user's requested path. If no output path is specified, choose a clear sibling filename such as `lesson-video.mp4`.
