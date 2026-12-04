---
name: dance-storyboard
description: >-
  Creates, updates, and compiles dance performance filming storyboards into 16:9
  light-mode PowerPoint (.pptx) decks in Korean (ko), English (en), and Japanese (ja)
  from Markdown specs and local cut images.
  Use this skill when the user asks to create a new dance storyboard project,
  update cut timecodes/camera directions, match captured cut images (e.g. 01.png,
  1-1.png, 1-2.png), or rebuild storyboard PPTXs in this workspace.
---

# Dance Performance Storyboard Skill

Use this skill to manage dance performance filming storyboards consistently across projects in this repository.

## Core Principles

1. **Multilingual Source of Truth (KO / EN / JA)**: Every project maintains **3 synchronized language specs** in `projects/<project-name>/`:
   - `storyboard.ko.md` (한국어)
   - `storyboard.en.md` (English)
   - `storyboard.ja.md` (日本語)
   All three files must keep identical cut numbers (`#01`, `#02`, ...), timecodes, and shot-size/camera terminology conventions (see [spec.md](./references/spec.md)).
2. **Manual Capture + Shared Image Matching**: Users capture exact reference frames once and save them into `projects/<project-name>/images/` using cut-number filenames (`01.png`, `1-1.png`, `1-2.png`, etc.). All 3 language PPTXs share the same `images/` folder. Never auto-extract frames from videos unless the user explicitly asks.
3. **1 Cut Per Slide, Light Mode (3 Language Decks)**: Default build outputs three 16:9 widescreen, print-friendly **light-mode** PowerPoint decks sharing one `images/` folder:
   - `output/storyboard_ko.pptx`
   - `output/storyboard_en.pptx`
   - `output/storyboard_ja.pptx`
4. **GitHub Size Discipline**: Heavy local images and `.pptx` outputs under `projects/` stay gitignored. Only lightweight docs, skills, `examples/`, and `storyboard.*.md` files are meant for GitHub.

## Workflow

### A. Starting a New Storyboard Project

1. Confirm or choose a slug project name (e.g., `2026-3-iconicbymistake`).
2. Create `projects/<project-name>/` along with `images/` and `output/` directories directly (include `.gitkeep` files if keeping empty folders tracked in Git).
3. Convert the user's audio recording, voice memo transcript, conversation notes, or draft table into **all 3 synchronized language files**:
   - `projects/<project-name>/storyboard.ko.md` (`lang: ko`)
   - `projects/<project-name>/storyboard.en.md` (`lang: en`)
   - `projects/<project-name>/storyboard.ja.md` (`lang: ja`)
   following the exact frontmatter, table columns, and checklist format in [spec.md](./references/spec.md).
4. Normalize shot sizes and camera moves using [camera-glossary.md](./references/camera-glossary.md) across all 3 languages.
5. Build all 3 initial `.pptx` decks even if no images exist yet (missing cuts render localized placeholder frames).

### B. Updating Text or Rebuilding After Adding Images

1. Whenever timecodes, sections, shot sizes, camera moves, directions, or checklists change, **keep `storyboard.ko.md`, `storyboard.en.md`, and `storyboard.ja.md` in sync** (same cut numbers and timecodes across all three).
2. Inspect `projects/<project-name>/images/` to verify filenames match the rules in [spec.md](./references/spec.md):
   - Single image: `1.png` or `01.png`
   - Multi-image sequence: `1-1.png`, `1-2.png` (or `01-1.png`, `01-2.png`, `01_1.png`, `01_2.png`)
   - Supported formats: `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`
   - If a user dropped files with non-standard names, report them clearly before renaming or ask how to map them.
3. Run the generator script (builds all available languages by default; use `--lang ko|en|ja` for a single language):
   ```powershell
   .venv\Scripts\python.exe .agents\skills\dance-storyboard\scripts\build_pptx.py projects\<project-name>
   ```
   *(If `.venv` is not present, create it and install `requirements.txt` first.)*

### C. Verification & Reporting

After running [build_pptx.py](./scripts/build_pptx.py), always verify and report to the user:
1. All generated output paths (`output/storyboard_ko.pptx`, `output/storyboard_en.pptx`, `output/storyboard_ja.pptx`) and file sizes.
2. Total slides generated per language (Cover + Cut slides + Checklist slide if present).
3. Image matching summary:
   - Number of cuts with 1 image, 2+ images, and 0 images (placeholders).
   - Any unmatched/ignored image files inside `images/` (to catch typos like `01a.png`).
4. Confirm no heavy binaries under `projects/` were accidentally staged if working with Git.
