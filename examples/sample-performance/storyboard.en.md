---
title: sample-performance (Sample)
subtitle: OnBeat Lightweight Storyboard Demo (Single / Multi / Placeholder Frames)
lang: en
date: 2026-12-04
version: v1.0
runtime: 0:30
theme: light
cuts_per_slide: 1
---

# sample-performance — Sample Storyboard (English)

This folder is a **lightweight sample project** tracked in GitHub. Real local projects under `projects/` follow the same structure while keeping heavy capture images and generated `.pptx` files gitignored.

| Cut | Timecode / Section | Screen Sketch | Shot Size / Camera Work | Directing & Filming Notes |
| --- | --- | --- | --- | --- |
| **#01** | `0:00 - 0:08`<br>(Intro · Single Image Demo) | *(01.png)* | **FS → MS**<br>Dolly-in | Demonstrates how a single image (`01.png`) renders as one large centered 16:9 frame. |
| **#02** | `0:08 - 0:18`<br>(Transition · 2-Frame Sequence) | *(02-1.png, 02-2.png)* | **MS / MCU**<br>Pedestal Up → Down | Placing two images (`02-1.png`, `02-2.png`) automatically creates a side-by-side sequence (`Frame 1 → Frame 2`). |
| **#03** | `0:18 - 0:30`<br>(Verse · Placeholder Demo) | *(No image)* | **MS → BS**<br>Dolly-out | Cuts without captured frames render a clean placeholder box with filename hints instead of failing. |

---

### On-Set Filming Checklist (Sample)

* **Cut #02 (2-Frame Sequence):** Rehearse the vertical pedestal amplitude from the opening pose (`02-1`) through the downbeat hit (`02-2`).
* **Multilingual Workflow Tip:** `storyboard.ko.md`, `storyboard.en.md`, and `storyboard.ja.md` share a single `images/` folder; running `build_pptx.py` builds all three language `.pptx` decks at once.
