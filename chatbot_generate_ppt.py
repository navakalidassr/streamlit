import io
import re
import textwrap
import streamlit as st
from typing import Dict, Any, List
from pptx import Presentation
from pptx.util import Pt, Inches

# -----------------------------
# Mock LLM: returns Markdown "slide deck"
# -----------------------------
def mock_llm(prompt: str) -> str:
    title = f"Report: {prompt[:60]}"
    return f"""# {title}

## Executive Summary
- Draft based on your request: **{prompt}**
- You can ask follow-up questions to refine this.
- Edit this content before exporting to PPT.

## Key Points
- Point A related to "{prompt}"
- Point B (risk/impact)
- Point C (recommendations)

## Comparison Table
| Option     | Pros                  | Cons             |
|------------|-----------------------|------------------|
| Approach A | Simple, quick start   | May not scale    |
| Approach B | Scalable, maintainable| More complexity  |

## Next Steps
- Validate assumptions
- Align stakeholders
- Define KPIs and timeline
"""

# -----------------------------
# Markdown → structured slides
# -----------------------------
HEADER_H1 = re.compile(r"^\s*# (.+?)\s*$")
HEADER_H2 = re.compile(r"^\s*## (.+?)\s*$")
BULLET = re.compile(r"^\s*[-*] (.+?)\s*$")

def parse_markdown(md: str) -> Dict[str, Any]:
    lines = [ln.rstrip() for ln in md.splitlines()]
    deck_title = "Report"
    slides: List[Dict[str, Any]] = []
    cur = None
    i = 0

    def new_slide(title: str):
        return {"title": title, "paras": [], "bullets": [], "tables": []}

    def parse_table(start_idx: int):
        tbl_lines, idx = [], start_idx
        while idx < len(lines):
            l = lines[idx].strip()
            if "|" in l and l.count("|") >= 2:
                tbl_lines.append(l)
                idx += 1
            else:
                break
        if len(tbl_lines) < 2:
            return None, start_idx

        def split_row(row):
            row = row.strip().strip("|")
            return [c.strip() for c in row.split("|")]

        header = split_row(tbl_lines[0])
        if len(tbl_lines) >= 2:
            sep = tbl_lines[1]
            body = [split_row(r) for r in tbl_lines[2:]]
        else:
            body = []
        return [header] + body, idx

    while i < len(lines):
        line = lines[i]
        if m := HEADER_H1.match(line):
            deck_title = m.group(1).strip()
        elif m := HEADER_H2.match(line):
            if cur: slides.append(cur)
            cur = new_slide(m.group(1).strip())
        elif cur:
            if "|" in line and line.count("|") >= 2:
                table, next_i = parse_table(i)
                if table:
                    cur["tables"].append(table)
                    i = next_i
                    continue
            elif BULLET.match(line):
                cur["bullets"].append(BULLET.match(line).group(1).strip())
            elif line.strip():
                cur["paras"].append(line.strip())
        i += 1
    if cur: slides.append(cur)
    return {"deck_title": deck_title, "slides": slides}

# -----------------------------
# Structured → PowerPoint (bytes)
# -----------------------------
def markdown_to_ppt(md_text: str) -> bytes:
    data = parse_markdown(md_text)
    prs = Presentation()

    title = data["deck_title"] or "Report"
    subtitle = data["slides"][0]["title"] if data["slides"] else ""

    # Title slide
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = title
    if len(s0.placeholders) > 1:
        s0.placeholders[1].text = subtitle

    # Content slides
    for s in data["slides"]:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = s["title"]

        body = slide.placeholders[1].text_frame
        body.clear()

        # paragraphs
        first = True
        for para in s["paras"]:
            p = body.paragraphs[0] if (first and body.paragraphs) else body.add_paragraph()
            p.text = para
            for r in p.runs:
                r.font.size = Pt(18)
            first = False

        # bullets
        for b in s["bullets"]:
            p = body.add_paragraph()
            p.text = b
            for r in p.runs:
                r.font.size = Pt(20)

        # tables (stacked below content)
        top = Inches(4.5)
        for tbl in s["tables"]:
            rows, cols = len(tbl), len(tbl[0]) if tbl else (0, 0)
            if rows == 0 or cols == 0:
                continue
            table_shape = slide.shapes.add_table(rows, cols, Inches(0.5), top, Inches(9.0), Inches(1.0))
            table = table_shape.table
            for r in range(rows):
                for c in range(cols):
                    table.cell(r, c).text = tbl[r][c]
            top = Inches(top.inches + 1.2)

    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio.read()

# -----------------------------
# Streamlit App (multi-turn chat + export)
# -----------------------------
st.set_page_config(page_title="Chatbot → Review → PowerPoint", page_icon="💬")
st.title("Chatbot → Review → PowerPoint")

# Init chat history
if "messages" not in st.session_state:
    st.session_state.messages = []  # list of {"role":"user"/"assistant","content": str}

# Sidebar controls
with st.sidebar:
    st.subheader("Session")
    if st.button("➕ New Chat"):
        st.session_state.messages = []
        st.experimental_rerun()
    st.caption("Ask multiple follow-ups until satisfied. Then export any assistant response as PPT.")

# Render chat history
for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        st.markdown(m["content"])

# Chat input
if user_query := st.chat_input("Ask a question or follow-up"):
    # Append user message
    st.session_state.messages.append({"role": "user", "content": user_query})
    with st.chat_message("user"):
        st.markdown(user_query)

    # Mock assistant reply
    assistant_reply = mock_llm(user_query)
    st.session_state.messages.append({"role": "assistant", "content": assistant_reply})
    with st.chat_message("assistant"):
        st.markdown(assistant_reply)

# -------- Export region (user chooses which message to export) --------
st.markdown("---")
st.subheader("Export to PowerPoint (optional)")

# Gather assistant messages to choose from
assistant_msgs = [(i, m["content"]) for i, m in enumerate(st.session_state.messages) if m["role"] == "assistant"]

if not assistant_msgs:
    st.info("Ask something first. When you see an assistant reply you like, select it here to export.")
else:
    # Build a readable label (first line or truncated)
    def label_for(idx: int, content: str) -> str:
        first_line = content.splitlines()[0] if content else "(empty)"
        return f"Assistant #{idx} — {textwrap.shorten(first_line, width=60)}"

    msg_labels = [label_for(i, c) for i, c in assistant_msgs]
    selected = st.selectbox("Pick an assistant response to export", options=range(len(assistant_msgs)),
                            format_func=lambda k: msg_labels[k], index=len(assistant_msgs)-1)

    selected_idx, selected_content = assistant_msgs[selected]

    st.caption("Review & edit the selected content (Markdown). This is what will be converted to slides.")
    edited = st.text_area("Editable content", value=selected_content, height=350, key=f"editable_{selected_idx}")

    if st.button("Generate PowerPoint from reviewed content"):
        try:
            ppt_bytes = markdown_to_ppt(edited)
            st.success("PowerPoint generated.")
            st.download_button(
                "⬇️ Download PPTX",
                data=ppt_bytes,
                file_name="chatbot_report.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
        except Exception as e:
            st.error(f"Failed to generate PPT: {e}")
