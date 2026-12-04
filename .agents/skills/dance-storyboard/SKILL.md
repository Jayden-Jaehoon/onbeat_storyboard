---
name: dance-storyboard
description: >-
  Creates, updates, and compiles dance performance filming storyboards into 16:9
  light-mode PowerPoint (.pptx) decks from Markdown specs and local cut images.
  Use this skill when the user asks to create a new dance storyboard project,
  update cut timecodes/camera directions, match captured cut images (e.g. 01.png,
  1-1.png, 1-2.png), or rebuild a storyboard PPTX in this workspace.
---

# Dance Performance Storyboard Skill

Use this skill to manage dance performance filming storyboards consistently across projects in this repository.

## Core Principles

1. **Source of Truth**: Every project's text spec lives in `projects/<project-name>/storyboard.md` (see [spec.md](./references/spec.md)).
2. **Manual Capture + Filename Matching**: Users capture exact reference frames themselves and save them into `projects/<project-name>/images/` using cut-number filenames (`01.png`, `1-1.png`, `1-2.png`, etc.). Never auto-extract frames from videos unless the user explicitly asks.
3. **1 Cut Per Slide, Light Mode**: Default output is a 16:9 widescreen, print-friendly **light-mode** PowerPoint (`output/storyboard.pptx`), 1 cut per slide, supporting 1, 2, or up to 4 images per cut.
4. **GitHub Size Discipline**: Heavy local images and `.pptx` outputs under `projects/` stay gitignored. Only lightweight docs, templates, skills, `examples/`, and `storyboard.md` files are meant for GitHub.

## Workflow

### A. Starting a New Storyboard Project

1. Confirm or choose a slug project name (e.g., `2026-3-iconicbymistake`).
2. Copy `templates/project-template/` to `projects/<project-name>/` (ensuring `images/` and `output/` directories exist).
3. Convert the user's conversation notes or draft table into `projects/<project-name>/storyboard.md` following the exact frontmatter, table columns, and checklist format in [spec.md](./references/spec.md).
4. Normalize shot sizes and camera moves using [camera-glossary.md](./references/camera-glossary.md).
5. Build the initial `.pptx` even if no images exist yet (missing cuts render clean placeholder frames).

### B. Updating Text or Rebuilding After Adding Images

1. Edit `projects/<project-name>/storyboard.md` if timecodes, sections, shot sizes, camera moves, directions, or checklists changed.
2. Inspect `projects/<project-name>/images/` to verify filenames match the rules in [spec.md](./references/spec.md):
   - Single image: `1.png` or `01.png`
   - Multi-image sequence: `1-1.png`, `1-2.png` (or `01-1.png`, `01-2.png`, `01_1.png`, `01_2.png`)
   - Supported formats: `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`
   - If a user dropped files with non-standard names, report them clearly before renaming or ask how to map them.
3. Run the generator script:
   ```powershell
   .venv\Scripts\python.exe .agents\skills\dance-storyboard\scripts\build_pptx.py projects\<project-name>
   ```
   *(If `.venv` is not present, create it and install `requirements.txt` first.)*

### C. Verification & Reporting

After running [build_pptx.py](./scripts/build_pptx.py), always verify and report to the user:
1. Output path (`projects/<project-name>/output/storyboard.pptx`) and file size.
2. Total slides generated (Cover + Cut slides + Checklist slide if present).
3. Image matching summary:
   - Number of cuts with 1 image, 2+ images, and 0 images (placeholders).
   - Any unmatched/ignored image files inside `images/` (to catch typos like `01a.png`).
4. Confirm no heavy binaries under `projects/` were accidentally staged if working with Git.
