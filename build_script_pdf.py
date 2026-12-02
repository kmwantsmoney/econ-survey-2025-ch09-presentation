"""Convert Presentation_Script_6_Members.md into a crisp 7-page A4 presentation cue-sheet PDF."""

import html
import pathlib
import re
import tempfile
from playwright.sync_api import sync_playwright

ROOT_DIR = pathlib.Path(__file__).resolve().parent
MD_PATH = ROOT_DIR / "Presentation_Script_6_Members.md"
PDF_PATH = ROOT_DIR / "Presentation_Script_6_Members.pdf"

md_text = MD_PATH.read_text(encoding="utf-8")


def inline_md(s: str) -> str:
    s = html.escape(s)
    s = s.replace(
        "***[Our Analysis]***",
        '<span class="analysis-pill">OUR ANALYSIS</span>',
    )
    s = re.sub(r"\*\*\*([^*]+)\*\*\*", r"<strong><em>\1</em></strong>", s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", s)
    s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
    s = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r'<span class="link-ref">\1</span>', s)
    return s


def parse_table(lines: list[str]) -> str:
    rows = [l.strip() for l in lines if l.strip().startswith("|")]
    if len(rows) < 2:
        return ""
    headers = [c.strip() for c in rows[0].strip("|").split("|")]
    body_rows = rows[2:]
    out = ["<table><thead><tr>"]
    for h in headers:
        out.append(f"<th>{inline_md(h)}</th>")
    out.append("</tr></thead><tbody>")
    for r in body_rows:
        cols = [c.strip() for c in r.strip("|").split("|")]
        out.append("<tr>")
        for c in cols:
            out.append(f"<td>{inline_md(c)}</td>")
        out.append("</tr>")
    out.append("</tbody></table>")
    return "".join(out)


parts = re.split(r"\n---\n", md_text)
timeline_html = parse_table(parts[1].strip().splitlines())
member_blocks = parts[2:8]
qa_html = parse_table(parts[8].strip().splitlines())

accent_colors = ["#1E5BB8", "#6D3FA8", "#1E7B4C", "#0E7490", "#C97A00", "#C23B35"]
members_html = []

for idx, block in enumerate(member_blocks):
    col = accent_colors[idx]
    lines = block.strip().splitlines()
    heading = lines[0].lstrip("# ").strip()
    covers_line = lines[1].strip()
    m_head = re.match(r"^(Member \d+\s*\([^)]+\))\s*[—-]\s*(.+)$", heading)
    if m_head:
        sp_tag, sp_title = m_head.group(1), m_head.group(2)
    else:
        sp_tag, sp_title = f"Member {idx + 1}", heading

    beats = []
    cur_cue = None
    cur_dur = ""
    cur_paras = []
    for ln in lines[2:]:
        s = ln.strip()
        if not s:
            continue
        if s.startswith("- **`[Cue"):
            if cur_cue is not None:
                beats.append((cur_cue, cur_dur, cur_paras))
            m_cue = re.search(r"\[([^\]]+)\]", s)
            cur_cue = m_cue.group(1) if m_cue else s
            m_dur = re.search(r"\*\((\d+s)\s*·\s*(~?\d+w)\)\*", s)
            cur_dur = f"{m_dur.group(1)} · {m_dur.group(2)}" if m_dur else ""
            cur_paras = []
        else:
            cur_paras.append(s)
    if cur_cue is not None:
        beats.append((cur_cue, cur_dur, cur_paras))

    beat_cards = []
    for cue_txt, dur_txt, paras in beats:
        if "—" in cue_txt:
            time_part, title_part = [p.strip() for p in cue_txt.split("—", 1)]
        else:
            time_part, title_part = cue_txt, ""
        p_html = "".join(f"<p>{inline_md(p)}</p>" for p in paras)
        is_analysis = any("[Our Analysis]" in p for p in paras)
        card_cls = "beat-card analysis-card" if is_analysis else "beat-card"
        dur_html = f'<span class="dur-pill">{html.escape(dur_txt)}</span>' if dur_txt else ""
        beat_cards.append(
            f"""
            <div class="{card_cls}">
              <div class="beat-head">
                <div class="beat-head-left">
                  <span class="cue-badge" style="background:{col};">{html.escape(time_part)}</span>
                  <span class="beat-title">{html.escape(title_part)}</span>
                </div>
                {dur_html}
              </div>
              <div class="beat-body">{p_html}</div>
            </div>
            """
        )

    sp_tag_clean = sp_tag.replace("`", "")
    members_html.append(
        f"""
        <section class="member-page">
          <div class="member-banner" style="border-left: 5px solid {col};">
            <div class="member-top">
              <span class="member-tag" style="color:{col};">{html.escape(sp_tag_clean)}</span>
              <span class="member-meta">{inline_md(covers_line)}</span>
            </div>
            <h2>{html.escape(sp_title)}</h2>
          </div>
          <div class="beats-stack">
            {''.join(beat_cards)}
          </div>
        </section>
        """
    )

html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>Economic Survey 2025-26 Chapter 09 — 20-Minute Presentation Script</title>
<style>
  @page {{
    size: A4;
    margin: 13mm 14mm 13mm 14mm;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: "Segoe UI", Arial, sans-serif;
    color: #1B263B;
    font-size: 9.1pt;
    line-height: 1.36;
    background: #FFFFFF;
  }}
  .cover-page {{ page-break-after: always; }}
  .doc-header {{
    background: #FAF7F0;
    border: 1.5px solid #CFC6B4;
    border-top: 4px solid #1E5BB8;
    border-radius: 8px;
    padding: 12px 16px;
    margin-bottom: 12px;
  }}
  .eyebrow {{
    font-size: 8pt;
    font-weight: 700;
    letter-spacing: 0.08em;
    color: #1E5BB8;
    text-transform: uppercase;
    margin-bottom: 4px;
  }}
  h1 {{
    font-family: Georgia, serif;
    font-size: 16pt;
    margin: 0 0 6px 0;
    color: #1B263B;
  }}
  .meta-line {{
    font-size: 8.8pt;
    color: #465264;
    margin: 2px 0;
  }}
  .tip-box {{
    background: #EEF4FC;
    border-left: 4px solid #1E5BB8;
    padding: 8px 12px;
    border-radius: 4px;
    font-size: 8.8pt;
    margin-bottom: 12px;
  }}
  h3.sec-lbl {{
    font-size: 11pt;
    color: #1B263B;
    border-bottom: 1.5px solid #D8D1C3;
    padding-bottom: 3px;
    margin: 10px 0 7px 0;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 8.3pt;
    margin-bottom: 12px;
  }}
  th {{
    background: #1B263B;
    color: #FFFFFF;
    text-align: left;
    padding: 5px 7px;
    font-weight: 600;
  }}
  td {{
    border-bottom: 1px solid #E4DDD0;
    padding: 5px 7px;
    vertical-align: top;
  }}
  .timeline-wrap td:nth-child(1),
  .timeline-wrap td:nth-child(2),
  .timeline-wrap td:nth-child(3),
  .timeline-wrap td:nth-child(4) {{
    white-space: nowrap;
  }}
  tr:nth-child(even) td {{ background: #FAF8F3; }}
  code {{
    font-family: Consolas, monospace;
    font-size: 8pt;
    background: #F1ECE1;
    padding: 1px 4px;
    border-radius: 3px;
    color: #1B263B;
  }}
  .link-ref {{
    font-family: Consolas, monospace;
    font-size: 8.2pt;
    color: #1E5BB8;
    font-weight: 600;
  }}
  .member-page {{ page-break-after: always; }}
  .member-page:last-child {{ page-break-after: auto; }}
  .member-banner {{
    background: #FAF7F0;
    border: 1px solid #D7CFC0;
    border-radius: 6px;
    padding: 7px 12px;
    margin-bottom: 7px;
  }}
  .member-top {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    gap: 10px;
    margin-bottom: 2px;
  }}
  .member-tag {{ font-size: 10pt; font-weight: 700; }}
  .member-meta {{ font-size: 7.8pt; color: #5A6577; }}
  .member-banner h2 {{
    font-family: Georgia, serif;
    font-size: 12.2pt;
    margin: 0;
    color: #1B263B;
  }}
  .beats-stack {{ display: flex; flex-direction: column; gap: 6px; }}
  .beat-card {{
    border: 1px solid #E2DBCD;
    border-radius: 6px;
    padding: 6px 10px;
    background: #FFFFFF;
    page-break-inside: avoid;
  }}
  .analysis-card {{ background: #FAF6FE; border-color: #C9B2E6; }}
  .beat-head {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 4px;
  }}
  .beat-head-left {{ display: flex; align-items: center; gap: 7px; }}
  .dur-pill {{
    font-size: 7.3pt;
    color: #667085;
    background: #F4F1EA;
    border: 1px solid #DDD6C7;
    padding: 1px 6px;
    border-radius: 10px;
    white-space: nowrap;
  }}
  .cue-badge {{
    display: inline-block;
    color: #FFFFFF;
    font-size: 8pt;
    font-weight: 700;
    padding: 2px 7px;
    border-radius: 4px;
    white-space: nowrap;
  }}
  .beat-title {{ font-size: 9pt; font-weight: 700; color: #1B263B; }}
  .beat-body p {{ margin: 0 0 4px 0; text-align: left; }}
  .beat-body p:last-child {{ margin-bottom: 0; }}
  .analysis-pill {{
    display: inline-block;
    background: #6D3FA8;
    color: #FFFFFF;
    font-size: 7.4pt;
    font-weight: 700;
    letter-spacing: 0.04em;
    padding: 1px 6px;
    border-radius: 3px;
    margin-right: 4px;
    vertical-align: middle;
  }}
</style>
</head>
<body>

<section class="cover-page">
  <div class="doc-header">
    <div class="eyebrow">Economic Survey 2025–26 · Chapter 09 · Analytical Review Presentation Script</div>
    <h1>Investment &amp; Infrastructure: Strengthening Connectivity, Capacity &amp; Competitiveness</h1>
    <div class="meta-line"><strong>Reading Source:</strong> <code>echap09.pdf</code> (pp. 339–376) &nbsp;|&nbsp; <strong>Format:</strong> 6 Team Members · <strong>20:00 Total</strong> (3m 20s / 484–505 spoken words each · 2,949 words total)</div>
    <div class="meta-line"><strong>Synced Silent Background Video:</strong> <span class="link-ref">Chapter09_Analytical_Review_BG_20min.mp4</span> (1280×720 @ 30fps, 30 visual beats)</div>
  </div>

  <div class="tip-box">
    <strong>Delivery Guide:</strong> Speak at ~145–150 words/minute (484–505 spoken words per member = ~195s active speech + 5s transitions inside each 200s window). Follow the bottom bar on the background video (<code>Beat X.Y · [MM:SS-MM:SS]</code>). Highlighted <span class="analysis-pill">OUR ANALYSIS</span> sections deliver independent economic critique beyond the Survey's own narrative.
  </div>

  <h3 class="sec-lbl">20-Minute Presentation Timeline Overview</h3>
  <div class="timeline-wrap">{timeline_html}</div>

  <h3 class="sec-lbl">Classroom Q&amp;A Defense Cheat Sheet</h3>
  {qa_html}
</section>

{''.join(members_html)}

</body>
</html>
"""

with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as tmp:
    tmp.write(html_doc)
    tmp_path = pathlib.Path(tmp.name)

try:
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        page.goto(tmp_path.as_uri(), wait_until="networkidle")
        page.pdf(
            path=str(PDF_PATH),
            format="A4",
            print_background=True,
            display_header_footer=True,
            header_template="<span></span>",
            footer_template=(
                '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:7.5pt;color:#667085;'
                'width:100%;padding:0 14mm;display:flex;justify-content:space-between;">'
                '<span>Economic Survey 2025-26 · Chapter 09 Analytical Review (20-Min Script)</span>'
                '<span>Page <span class="pageNumber"></span> of <span class="totalPages"></span></span>'
                '</div>'
            ),
            margin={"top": "12mm", "bottom": "14mm", "left": "13mm", "right": "13mm"},
        )
        browser.close()
finally:
    tmp_path.unlink(missing_ok=True)

print("Generated PDF:", PDF_PATH, "size:", PDF_PATH.stat().st_size)
