# India's Infrastructure & Investment Strategy — 20-Minute Presentation

**Topic:** *Investment & Infrastructure: Strengthening Connectivity, Capacity and Competitiveness*  
**Format:** 20-minute seminar presentation across **6 team members** (`3m 20s` / `200s` per speaker · **2,944 spoken words total**) paired with an **animated 30-slide PowerPoint deck** (`16:9` widescreen with native transitions, staggered build animations & Presenter Notes) and a companion silent animated video.

---

## Repository Contents

| File / Folder | Purpose |
| :--- | :--- |
| [India_Infrastructure_2047_Presentation.pptx](India_Infrastructure_2047_Presentation.pptx) | Animated 30-slide PowerPoint deck (one visual beat per slide, native transitions & entrance animations, plus full Presenter Notes) |
| [Presentation_Script_6_Members.pdf](Presentation_Script_6_Members.pdf) | Print-ready 7-page A4 cue sheet (Page 1: 20-min timeline + Q&A defense sheet; Pages 2–7: one standalone sheet per speaker) |
| [Presentation_Script_6_Members.md](Presentation_Script_6_Members.md) | Editable 6-speaker presentation script (`2,944` words) synced to `[Cue @ MM:SS]` slide transitions & `***[Our Analysis]***` critiques |
| [build_pptx.py](build_pptx.py) | Reproducible script (`python-pptx` + Microsoft PowerPoint COM) to rebuild the animated `.pptx` directly from `Presentation_Script_6_Members.md` and `assets/` |
| [generate_visual_assets.py](generate_visual_assets.py) & [assets/](assets/) | 300-DPI transparent analytical charts (`matplotlib`) and flat-vector editorial illustrations embedded across slides |
| [build_script_pdf.py](build_script_pdf.py) | Portable Playwright Chromium script to regenerate `Presentation_Script_6_Members.pdf` after Markdown edits |
| [Chapter09_Analytical_Review_BG_20min.mp4](Chapter09_Analytical_Review_BG_20min.mp4) | Original 20-minute (`1199.1s`) silent Manim background video + [video_src/](video_src/) Manim source scenes |

---

## 20-Minute Presentation Split

| Speaker | Time Window | Slides | Spoken Words | Analytical Scope |
| :--- | :---: | :---: | :---: | :--- |
| **Member 1** | `0:00 – 3:20` | `1–5` | 475 | Union capex waterfall & FY25 slowdown, GatiShakti/NLP/DPI stack, L1 execution friction, 2013 NIPFP multiplier critique |
| **Member 2** | `3:20 – 6:40` | `6–10` | 487 | Bank vs. NBFC credit shift (`43.3%` CAGR), SM REITs & RBI Project Finance Directions, PPPAC/VGF, greenfield risk & ULB bottlenecks |
| **Member 3** | `6:40 – 10:00` | `11–15` | 479 | Highways, Public InvIT & land-value capture, `4,938 km` FY26 execution lag, Rail DFCs/HSR, modal PPP gap & pricing critique |
| **Member 4** | `10:00 – 13:20` | `16–20` | 504 | Aviation density gap (`0.11/M`) & leasing Acts, Landlord Ports & TAMP exit, IWT & Kochi Water Metro, ₹69,725 cr Shipbuilding |
| **Member 5** | `13:20 – 16:40` | `21–25` | 497 | Rural power convergence (`12.5 → 22.6h`), DISCOM PAT vs. ₹7.26L cr debt, `49.8%` RE vs. `-29%` transmission drop, IES & federalism |
| **Member 6** | `16:40 – 20:00` | `26–30` | 502 | Telecom affordability vs. `4 GW` AI DC demand, Water/Tourism/Space frontiers, Scorecard, 4-Gap blind-spot audit & final verdict |

---

## Rebuilding Artifacts Locally

### Rebuild the Animated PowerPoint Deck
Requires Python with `python-pptx`, `pywin32`, and Microsoft PowerPoint installed on Windows:
```bash
python build_pptx.py
```

### Regenerate the Script PDF
Requires Python with `playwright` and Chromium installed:
```bash
python build_script_pdf.py
```
