# Economic Survey 2025–26 · Chapter 09 Analytical Review

**Topic:** *Investment and Infrastructure: Strengthening Connectivity, Capacity and Competitiveness* (`echap09.pdf`, pp. 339–376)  
**Format:** 20-minute seminar presentation across **6 team members** (`3m 20s` / `200s` per speaker · **2,949 spoken words total**) paired with a **silent animated background video** (`1280×720 @ 30fps`, **30 synced visual beats**).

---

## Repository Contents

| File / Folder | Purpose |
| :--- | :--- |
| [Presentation_Script_6_Members.pdf](Presentation_Script_6_Members.pdf) | Print-ready 7-page A4 cue sheet (Page 1: 20-min timeline + classroom Q&A defense sheet; Pages 2–7: one standalone sheet per member) |
| [Presentation_Script_6_Members.md](Presentation_Script_6_Members.md) | Full editable 6-speaker script with `[Cue @ MM:SS]` timestamps and highlighted `***[Our Analysis]***` sections |
| [Chapter09_Analytical_Review_BG_20min.mp4](Chapter09_Analytical_Review_BG_20min.mp4) | 20-minute (`1199.1s`) silent Manim background animation rendered in warm ruled-notebook style |
| [video_src/](video_src/) | Modular Manim source scenes (`eco_style.py`, `speaker_01.py`–`speaker_06.py`) and render/stitch automation |
| [build_script_pdf.py](build_script_pdf.py) | Portable Playwright Chromium script to regenerate `Presentation_Script_6_Members.pdf` after Markdown edits |

---

## 20-Minute Presentation Split

| Speaker | Time Window | Spoken Words | Analytical Scope |
| :--- | :---: | :---: | :--- |
| **Member 1** | `0:00 – 3:20` | 484 | Macro thesis, Chart IX.1 capex surge & FY25 dip, GatiShakti/NLP/DPI stack, Para 9.9 friction, 2013 NIPFP multiplier critique |
| **Member 2** | `3:20 – 6:40` | 491 | Bank credit vs. NBFC CAGR (Chart IX.2), SM REITs & RBI DCCO rules, PPPAC & VGF (Box IX.1), greenfield vs. brownfield paradox (Box IX.2), ULB finance |
| **Member 3** | `6:40 – 10:00` | 487 | Highways & ToT/Public InvIT (Box IX.3), PM-JANMAN/PMGSY-IV, `4,938 km` FY26 lag, Railways DFCs/HSR (Box IX.4), cross-subsidy critique |
| **Member 4** | `10:00 – 13:20` | 505 | Aviation density gap (`0.11/M`) & leasing Acts (Box IX.5), Landlord Ports & TAMP exit (Box IX.6), IWT/Kochi Water Metro (Boxes IX.7–8), ₹69,725 cr Shipbuilding (Box IX.9) |
| **Member 5** | `13:20 – 16:40` | 493 | Rural power convergence (Chart IX.16), DISCOM PAT vs. ₹7.26L cr debt (Box IX.10), `49.83%` RE vs. `-29%` transmission drop (Chart IX.15), India Energy Stack & federalism |
| **Member 6** | `16:40 – 20:00` | 489 | Telecom affordability vs. `4 GW` AI DC demand, JJM/Namami Gange/Tourism/Space (Boxes IX.13–14), Scorecard, 4-Gap unmeasured audit & final verdict |

---

## Rebuilding Artifacts Locally

### Regenerate the Script PDF
Requires Python with `playwright` and Chromium installed:
```bash
python build_script_pdf.py
```

### Re-render & Stitch the Background Video
Requires `manim` (Community v0.22+) and `ffmpeg` on your `PATH`:
```powershell
powershell -ExecutionPolicy Bypass -File .\video_src\render_and_stitch.ps1
```
