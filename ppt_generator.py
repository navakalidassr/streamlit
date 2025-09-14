import os
import re
from typing import List, Dict, Any
from dotenv import load_dotenv
from anthropic import Anthropic
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

load_dotenv()
client = Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))

# ---------- LLM CALL ----------
def ask_llm(topic: str, target_slides: int = 6) -> str:
    """
    Ask Claude Sonnet 3.7 to create a deck in Markdown.
    - Uses '# <Deck Title>' once
    - Each slide starts with '## <Slide Title>'
    - Content can include paragraphs, bullets, and tables in Markdown
    """
    system = (
        "You are a presentation writer. "
        "ONLY output valid Markdown for a slide deck:\n"
        "1) Begin with a single '# <Deck Title>' line.\n"
        "2) Then for each slide use '## <Slide Title>'.\n"
        "3) Under each '##', include a mix of short paragraphs, bullet lists, "
        "and Markdown tables when useful.\n"
        "4) Keep each slide focused (3–7 concise points). No code fences, no HTML."
    )
    user = (
        f"Create about {target_slides} slides on: {topic}\n"
        "Prefer tables for comparisons, timelines, or metrics."
    )

    msg = client.messages.create(
        model="claude-3-7-sonnet-latest",
        max_tokens=2000,
        temperature=0.5,
        system=system,
        messages=[{"role": "user", "content": user}],
    )

    out = ""
    for block in msg.content:
        if block.type == "text":
            out += block.text + "\n"
    return out.strip()

# ---------- MARKDOWN → STRUCTURED SLIDES ----------
HEADER_H1 = re.compile(r"^\s*# (.+?)\s*$")
HEADER_H2 = re.compile(r"^\s*## (.+?)\s*$")
BULLET = re.compile(r"^\s*[-*] (.+?)\s*$")

def parse_markdown(md: str) -> Dict[str, Any]:
    """
    Returns:
      {
        "deck_title": str,
        "slides": [
          {"title": str, "paras": [str], "bullets": [str], "tables": [ [ [cells...] row...] ] }
        ]
      }
    """
    lines = [ln.rstrip() for ln in md.splitlines()]
    deck_title = "Report"
    slides: List[Dict[str, Any]] = []
    cur = None
    i = 0

    def start_slide(title: str):
        return {"title": title, "paras": [], "bullets": [], "tables": []}

    def parse_table(start_idx: int):
        """
        Parse a GitHub-style Markdown table starting at start_idx (the header row).
        Returns (table_matrix, next_index_after_table) or (None, start_idx).
        """
        tbl_lines = []
        idx = start_idx

        # Table must have at least header and a separator line
        # Collect contiguous lines containing '|' with at least 2 columns.
        while idx < len(lines):
            l = lines[idx].strip()
            if '|' in l and len([c for c in l if c == '|']) >= 2:
                tbl_lines.append(l)
                idx += 1
            else:
                break

        if len(tbl_lines) < 2:
            return None, start_idx

        # Verify second line is a separator like | --- | --- |
        sep = tbl_lines[1].strip().replace(':', '').replace(' ', '')
        if not all(chunk and set(chunk) <= {'-','|'} for chunk in [sep]) or '---' not in sep:
            return None, start_idx

        def split_row(row):
            # remove leading/trailing | and split
            row = row.strip()
            if row.startswith('|'): row = row[1:]
            if row.endswith('|'): row = row[:-1]
            return [cell.strip() for cell in row.split('|')]

        header = split_row(tbl_lines[0])
        # Skip separator (tbl_lines[1])
        body_rows = [split_row(r) for r in tbl_lines[2:]]

        # Normalize column counts
        cols = len(header)
        matrix = [header]
        for r in body_rows:
            if len(r) < cols:
                r += [''] * (cols - len(r))
            elif len(r) > cols:
                r = r[:cols]
            matrix.append(r)

        return matrix, idx

    while i < len(lines):
        line = lines[i]

        # Deck title
        m1 = HEADER_H1.match(line)
        if m1:
            deck_title = m1.group(1).strip() or deck_title
            i += 1
            continue

        # New slide
        m2 = HEADER_H2.match(line)
        if m2:
            if cur:
                slides.append(cur)
            cur = start_slide(m2.group(1).strip())
            i += 1
            continue

        if cur is None:
            i += 1
            continue

        # Table?
        if '|' in line and line.count('|') >= 2:
            table, next_i = parse_table(i)
            if table:
                cur["tables"].append(table)
                i = next_i
                continue

        # Bullet?
        mb = BULLET.match(line)
        if mb:
            cur["bullets"].append(mb.group(1).strip())
            i += 1
            continue

        # Paragraph
        if line.strip():
            cur["paras"].append(line.strip())

        i += 1

    if cur:
        slides.append(cur)

    return {"deck_title": deck_title, "slides": slides}

# ---------- STRUCTURED → POWERPOINT ----------
def add_title_slide(prs: Presentation, title: str, subtitle: str = ""):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = subtitle

def add_content_slide(prs: Presentation, s: Dict[str, Any]):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = s["title"] or " "

    body = slide.placeholders[1].text_frame
    body.clear()

    # paragraphs first (as short sentences)
    first = True
    for para in s["paras"]:
        if first and len(body.paragraphs):
            p = body.paragraphs[0]
        else:
            p = body.add_paragraph()
        p.text = para
        p.level = 0
        for r in p.runs:
            r.font.size = Pt(18)
        first = False

    # bullets
    for i, b in enumerate(s["bullets"]):
        p = body.paragraphs[0] if (first and len(body.paragraphs)) else body.add_paragraph()
        p.text = b
        p.level = 0
        for r in p.runs:
            r.font.size = Pt(20)
        first = False

    # tables (stacked below the text box)
    # crude layout: left=0.5", top ~4.5", width=9", height auto
    top = Inches(4.5)
    for tbl in s["tables"]:
        rows, cols = len(tbl), len(tbl[0]) if tbl else (0, 0)
        if rows == 0 or cols == 0:
            continue
        table_shape = slide.shapes.add_table(rows, cols, Inches(0.5), top, Inches(9.0), Inches(1.0))
        table = table_shape.table

        for r in range(rows):
            for c in range(cols):
                cell = table.cell(r, c)
                cell.text = tbl[r][c]
                # basic formatting
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.LEFT
                    for run in p.runs:
                        run.font.size = Pt(14)
                        if r == 0:  # header row bold
                            run.font.bold = True

        # nudge top down for next table
        top = Inches(top.inches + 1.2)

def markdown_to_ppt(md_text: str, outfile: str = "llm_report.pptx") -> str:
    structured = parse_markdown(md_text)
    prs = Presentation()

    # Title slide
    title = structured["deck_title"] or "Report"
    # Build a tiny subtitle from the first slide title if any
    subtitle = structured["slides"][0]["title"] if structured["slides"] else ""
    add_title_slide(prs, title, subtitle)

    # Content slides
    for s in structured["slides"]:
        add_content_slide(prs, s)

    prs.save(outfile)
    return outfile

# ---------- MAIN ----------
if __name__ == "__main__":
    topic = input("Enter topic for the deck: ").strip() or "AI Strategy Update"
    md = ask_llm(topic, target_slides=6)
    path = markdown_to_ppt(md, outfile="llm_report.pptx")
    print(f"✅ PowerPoint generated: {path}")
