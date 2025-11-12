"""
Humanitarian CLA & Viral Content Generator (with Gradio UI)
- Persistent logs (configurable via CLA_LOG_ROOT; default /mnt/data/cla_logs)
- Aligned app CSS and Word DOCX styles (font: Lato; accent color: #0072BC)
- Robust JSON parsing & pretty rendering in the final docx (handles top-level arrays)
"""

import os
import json
import textwrap
import shutil
import re
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv

# crewai / LLM
from crewai import Agent, Task, Crew, LLM

# PDF and docx
import pypdf
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

# UI
import gradio as gr

# ---------- ENV ----------
load_dotenv()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
CLA_LOG_ROOT = os.getenv("CLA_LOG_ROOT", "cla_logs")  # persistent log root (change as needed)

os.makedirs(CLA_LOG_ROOT, exist_ok=True)

llm = LLM(
    model="gemini/gemini-2.5-pro",
    temperature=0.0,
    api_key=GEMINI_API_KEY,
)


# ---------- STYLING CONFIG ----------
ACCENT_HEX = "0072BC"
FONT_NAME = "Lato"
FONT_SIZE_PT = 11
HEADING_FONT_SIZE = {0: 20, 1: 14, 2: 12}

def hex_to_rgb_tuple(hexstr: str):
    h = hexstr.strip().lstrip("#")
    if len(h) == 6:
        return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))
    raise ValueError("HEX must be 6 digits")

ACCENT_RGB = hex_to_rgb_tuple(ACCENT_HEX)
NEUTRAL_RGB = (51, 51, 51)

# ---------- HELPERS ----------
def extract_pdf_text(pdf_path: str) -> str:
    try:
        reader = pypdf.PdfReader(pdf_path)
        return "\n".join([(page.extract_text() or "") for page in reader.pages])
    except Exception as e:
        print(f"PDF extraction error: {e}")
        return ""

def prettify_json_to_text(data, indent_level=0):
    """
    Convert nested dict/list JSON into clean bullet-style text lines.
    Returns a list of strings (lines).
    """
    output_lines = []
    indent = "  " * indent_level
    if isinstance(data, dict):
        for k, v in data.items():
            title = f"{indent}• {str(k).capitalize()}:"
            if isinstance(v, (dict, list)):
                output_lines.append(title)
                output_lines.extend(prettify_json_to_text(v, indent_level + 1))
            else:
                # break long strings into lines
                val = str(v)
                for sub in val.splitlines():
                    output_lines.append(f"{indent}  - {sub}")
    elif isinstance(data, list):
        for idx, item in enumerate(data, start=1):
            if isinstance(item, (dict, list)):
                output_lines.append(f"{indent}• Item {idx}:")
                output_lines.extend(prettify_json_to_text(item, indent_level + 1))
            else:
                for sub in str(item).splitlines():
                    output_lines.append(f"{indent}- {sub}")
    else:
        for line in str(data).splitlines():
            output_lines.append(f"{indent}{line}")
    return output_lines

def add_heading(doc: Document, text: str, level: int = 1):
    h = doc.add_heading(text, level=level)
    h.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in h.runs:
        run.font.name = FONT_NAME
        run.font.size = Pt(HEADING_FONT_SIZE.get(level, 12))
        run.font.color.rgb = RGBColor(*ACCENT_RGB)
    return h

def add_paragraph(doc: Document, text: str, bold: bool = False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE_PT)
    run.font.color.rgb = RGBColor(*NEUTRAL_RGB)
    return p

def configure_docx_styles(doc: Document):
    # Normal style
    try:
        normal = doc.styles["Normal"]
        normal.font.name = FONT_NAME
        normal.font.size = Pt(FONT_SIZE_PT)
        normal.font.color.rgb = RGBColor(*NEUTRAL_RGB)
    except Exception:
        pass
    # Heading styles
    for level, size in HEADING_FONT_SIZE.items():
        try:
            if level == 0:
                style = doc.styles["Title"]
            else:
                style = doc.styles[f"Heading {level}"]
            style.font.name = FONT_NAME
            style.font.size = Pt(size)
            style.font.color.rgb = RGBColor(*ACCENT_RGB)
        except Exception:
            pass

def extract_first_json_block(text: str):
    """
    Robustly extract the first JSON object/array block from text.
    - Strips common markdown code fences like ```json ... ```
    - Finds first '{' or '[' and scans forward, tracking nesting to find matching end.
    Returns: (json_str or None, remainder_text)
    """
    if not text or not isinstance(text, str):
        return None, text

    # remove ```json fences and other code fences (but keep internal braces)
    # If there are multiple fenced blocks, prefer the first fenced block content.
    fence_match = re.search(r"```(?:json)?\s*\n(.*?)\n```", text, flags=re.DOTALL | re.IGNORECASE)
    if fence_match:
        candidate = fence_match.group(1).strip()
        # if candidate looks like JSON, return it
        if candidate.startswith("{") or candidate.startswith("["):
            return candidate, text

    # Otherwise, find first brace/bracket
    start_idx = None
    for i, ch in enumerate(text):
        if ch in "{[":
            start_idx = i
            break
    if start_idx is None:
        return None, text

    # scan forward to find matching bracket
    stack = []
    pairs = {"{": "}", "[": "]"}
    i = start_idx
    while i < len(text):
        ch = text[i]
        if ch in "{[":
            stack.append(pairs[ch])
        elif ch in "}]":
            if not stack:
                # unmatched closing
                return None, text
            expected = stack.pop()
            if ch != expected:
                # mismatched bracket -> continue trying
                pass
            if not stack:
                # found full block
                end_idx = i + 1
                candidate = text[start_idx:end_idx].strip()
                return candidate, text
        i += 1

    # If we exit loop without closing, try to salvage by trimming trailing text and trying to parse progressively
    candidate = text[start_idx:].strip()
    return candidate, text

# ---------- SYSTEM PROMPT ----------
CLA_SYSTEM = """
You are an expert in Causal Layered Analysis (CLA) for humanitarian policy:
Level 1 – Litany
Level 2 – Systems
Level 3 – Worldviews
Level 4 – Myths & Metaphors
"""

# ---------- AGENTS ----------
extractor = Agent(
    role="Humanitarian Document Analyst",
    goal="Extract humanitarian claims and metaphors from the document.",
    backstory="Field analyst experienced in humanitarian reporting.",
    system=CLA_SYSTEM,
    llm=llm,
)
revealer = Agent(
    role="CLA Metaphor Revealer",
    goal="Identify the dominant metaphor shaping humanitarian discourse.",
    backstory="Discourse analyst exploring humanitarian narratives.",
    system=CLA_SYSTEM,
    llm=llm,
)
engineer = Agent(
    role="Humanitarian Re-framer",
    goal="Create alternative metaphors centered on dignity and agency.",
    backstory="Policy designer specializing in reframing crisis narratives.",
    system=CLA_SYSTEM,
    llm=llm,
)
reverser = Agent(
    role="CLA Reverse-Engineer",
    goal="Translate metaphors into full 4-level CLA stacks.",
    backstory="Systems theorist mapping myths to policy layers.",
    system=CLA_SYSTEM,
    llm=llm,
)
splitter = Agent(
    role="Humanitarian Story Strategist",
    goal="Turn each new litany into a 7-episode vertical video campaign.",
    backstory="Digital strategist turning empathy into engagement.",
    system=CLA_SYSTEM,
    llm=llm,
)

# ---------- TASKS ----------
def make_task(agent, description, expected_output, context=None, output_file=None):
    return Task(
        description=textwrap.dedent(description),
        agent=agent,
        expected_output=expected_output,
        context=context or [],
        output_file=output_file,
    )

task_extract = make_task(
    extractor,
    """
    Analyze the humanitarian document below and return JSON:
    {{
      "full_text": "<clean body>",
      "humanitarian_claims": ["<stat/quote1>", "..."],
      "section_titles": [...]
    }}
    --- DOCUMENT TEXT ---
    {document_text}
    --- END DOCUMENT TEXT ---
    """,
    "JSON containing full_text, humanitarian_claims, section_titles",
    output_file="logs/task_extract.json",
)

task_reveal = make_task(
    revealer,
    """
    Identify the dominant myth/metaphor shaping humanitarian action.
    Return JSON with dominant_myth, evidence (quotes), and 120-word summary.
    """,
    "JSON revealing myth, evidence, and summary",
    [task_extract],
    "logs/task_reveal.json",
)

task_alternatives = make_task(
    engineer,
    """
    Propose 3 alternative metaphors promoting dignity & equity.
    Return JSON with name, myth, why_better.
    """,
    "JSON listing 3 alternative myths",
    [task_reveal],
    "logs/task_alternative.json",
)

task_cla = make_task(
    reverser,
    """
    Build full CLA stacks (Myth → Worldview → Systems → Litany).
    Return JSON with cla_humanitarian array.
    """,
    "JSON with full CLA layers",
    [task_alternatives],
    "logs/task_cla.json",
)

task_viral = make_task(
    splitter,
    """
    Design 7-episode video micro-series for each new litany.
    Return JSON with campaigns, episodes, and hashtags.
    """,
    "JSON with viral video campaign plan",
    [task_cla],
    "logs/task_viral.json",
)

# ---------- MAIN ----------
def process_humanitarian_document(pdf_file):
    if pdf_file is None:
        return None, "Please upload a PDF document."

    original_pdf_name = Path(getattr(pdf_file, "name", "uploaded")).stem
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    logs_dir = os.path.join(CLA_LOG_ROOT, f"logs_{original_pdf_name}_{timestamp}")
    os.makedirs(logs_dir, exist_ok=True)

    # Save uploaded PDF (copy)
    if hasattr(pdf_file, "name") and os.path.exists(pdf_file.name):
        pdf_path = os.path.join(logs_dir, "input.pdf")
        try:
            shutil.copyfile(pdf_file.name, pdf_path)
        except Exception as e:
            return None, f"Failed to copy uploaded PDF: {e}"
    else:
        return None, "Invalid uploaded file object or missing file path."

    # Extract text from PDF
    FULL_TEXT = extract_pdf_text(pdf_path)
    if not FULL_TEXT.strip():
        return None, "Empty PDF text."

    # Prepare a truncated prompt for the extractor task
    truncated = FULL_TEXT[:10000]
    task_extract.description = task_extract.description.format(document_text=truncated)

    crew = Crew(
        agents=[extractor, revealer, engineer, reverser, splitter],
        tasks=[task_extract, task_reveal, task_alternatives, task_cla, task_viral],
        verbose=False,
    )

    try:
        result = crew.kickoff()

        # collect outputs
        outputs = []
        if hasattr(result, "tasks_output") and result.tasks_output:
            for t in result.tasks_output:
                if isinstance(t, dict):
                    outputs.append(t)
                elif hasattr(t, "output"):
                    outputs.append({"output": t.output})
                else:
                    outputs.append({"output": str(t)})
        else:
            outputs = [{"output": str(result)}]

        # Build DOCX
        doc = Document()
        configure_docx_styles(doc)

        # Title
        title = doc.add_heading("Humanitarian CLA & Viral Content Report", 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in title.runs:
            run.font.name = FONT_NAME
            run.font.size = Pt(HEADING_FONT_SIZE.get(0, 20))
            run.font.color.rgb = RGBColor(*ACCENT_RGB)

        add_paragraph(doc, f"Source document: {pdf_path}")
        add_paragraph(doc, f"Extracted {len(FULL_TEXT)} characters.\n")

        add_heading(doc, "About this Report", 1)
        add_paragraph(
            doc,
            "This report applies *Causal Layered Analysis (CLA)* to a humanitarian document "
            "to explore how surface narratives (litany) connect to deeper systems, worldviews, "
            "and underlying myths. The goal is to reveal and redesign the metaphors shaping "
            "humanitarian communication, ultimately reframing them into empathy-driven narratives "
            "suitable for modern media storytelling.",
        )
        doc.add_paragraph()

        # Per-task sections with robust JSON extraction
        for i, (task, out) in enumerate(zip(crew.tasks, outputs)):
            doc.add_page_break()
            add_heading(doc, f"Task {i+1}: {task.agent.role}", 1)
            add_paragraph(doc, f"Goal: {task.agent.goal}", bold=True)
            add_paragraph(doc, "")

            raw_text = out.get("output", out) if isinstance(out, dict) else str(out)
            # Save raw output to disk for debugging / inspection
            task_raw_path = os.path.join(logs_dir, f"task_{i+1}_raw.txt")
            try:
                with open(task_raw_path, "w", encoding="utf-8") as rf:
                    rf.write(str(raw_text))
            except Exception:
                pass

            # Attempt to extract a JSON block
            json_candidate, _ = extract_first_json_block(str(raw_text))

            parsed = None
            if json_candidate:
                # Try JSON parsing (with multiple attempts)
                try:
                    parsed = json.loads(json_candidate)
                    # save extracted json to disk
                    json_out_path = os.path.join(logs_dir, f"task_{i+1}_extracted.json")
                    with open(json_out_path, "w", encoding="utf-8") as jf:
                        json.dump(parsed, jf, indent=2, ensure_ascii=False)
                except Exception as e:
                    # Parsing failed: try to cleanup common issues (replace single quotes)
                    cleaned = json_candidate.strip()
                    cleaned = re.sub(r"(\n|\r)+", "\\n", cleaned)  # preserve newlines as \n for attempt
                    # last resort: try ast-like eval (unsafe for untrusted inputs; we avoid eval)
                    try:
                        parsed = json.loads(cleaned.replace("'", '"'))
                        json_out_path = os.path.join(logs_dir, f"task_{i+1}_extracted.json")
                        with open(json_out_path, "w", encoding="utf-8") as jf:
                            json.dump(parsed, jf, indent=2, ensure_ascii=False)
                    except Exception:
                        parsed = None

            # If no JSON extracted/parsed, attempt to parse raw if it's already a dict/list
            if parsed is None:
                if isinstance(raw_text, (dict, list)):
                    parsed = raw_text
                else:
                    # final attempt: if raw starts with { or [ try json.loads on the whole raw_text
                    txt = str(raw_text).strip()
                    if txt.startswith("{") or txt.startswith("["):
                        try:
                            parsed = json.loads(txt)
                            json_out_path = os.path.join(logs_dir, f"task_{i+1}_extracted.json")
                            with open(json_out_path, "w", encoding="utf-8") as jf:
                                json.dump(parsed, jf, indent=2, ensure_ascii=False)
                        except Exception:
                            parsed = None

            # Render to doc
            if isinstance(parsed, (dict, list)):
                lines = prettify_json_to_text(parsed)
                for line in lines:
                    add_paragraph(doc, line)
            else:
                # fallback: write raw text (multi-line)
                for line in str(raw_text).splitlines():
                    add_paragraph(doc, line)

        # Save docx in persistent logs dir
        output_docx = os.path.join(logs_dir, f"{original_pdf_name}_report.docx")
        doc.save(output_docx)

        return output_docx, "Report generated successfully!"

    except Exception as e:
        # write error log
        try:
            error_log_path = os.path.join(logs_dir, "error.log")
            with open(error_log_path, "w", encoding="utf-8") as ef:
                ef.write(str(e))
        except Exception:
            pass
        return None, f"Error: {str(e)}"

# ---------- GRADIO INTERFACE ----------
GRADIO_CSS = f"""
body {{
    font-family: '{FONT_NAME}', sans-serif;
    background-color: #f5f5f5;
    color: #333333;
    font-size: 22px;  /* overall base font size */
}}

.block {{
    background-color: white;
    border-radius: 8px;
    padding: 20px;
    margin-bottom: 20px;
    box-shadow: 0 2px 10px rgba(0, 0, 0, 0.08);
}}

#process-btn {{
    background-color: #{ACCENT_HEX} !important;
    color: white !important;
    font-weight: bold !important;
    font-size: 22px !important;  /* larger button text */
}}

#process-btn:enabled:hover {{
    background-color: #005a9e !important;
}}

#process-btn:disabled {{
    background-color: #cccccc !important;
}}
.gr-markdown, .gr-textbox, .gr-input, .gr-dropdown, .gr-button, .gr-label {{
    font-size: 18px !important;  /* main interface elements */
}}


"""

with gr.Blocks(css=GRADIO_CSS) as demo:

    with gr.Row():
        gr.Markdown(
        """
        # Humanitarian Causal Layered Analysis & Viral Content Generator

        This application leverages an Ai agentic system to performs a [Causal Layered Analysis](https://en.wikipedia.org/wiki/Causal_layered_analysis) of humanitarian documents. It aims to identify governing metaphors and reframe them into dignity-centered narratives.
                """
        )

    with gr.Row():        
        with gr.Column(): 
            gr.Markdown(
            """
            ## How it works:
            1. **Upload a PDF document** containing humanitarian policy or communication
            2. The system analyzes the document through four analytical lenses:
            - **Litany**: Surface-level narratives and calls to action
            - **Systems**: Policies, institutions, and resource flows
            - **Worldviews**: Underlying paradigms and ideologies
            - **Myths & Metaphors**: Fundamental narratives shaping understanding
            3. The system generates alternative metaphors and operationalizes them into actionable policy suggestions
            4. Finally, it creates a storytelling framework for modern media platforms
            """
            )

        with gr.Column():
            gr.Markdown(
            """
            ## Outputs:
            - A structured analysis of the document's humanitarian communication
            - Alternative metaphors that center human dignity
            - Viral content frameworks for modern media platforms

            ## References:

            If you detect an issue or have ideas please post an [issue here](https://github.com/Edouard-Legoupil/CausalLayerAnalysis/issues/new) or [contact the developper](mailto:legoupil@unhcr.org)
            
            """
            )

    with gr.Row():
        with gr.Column():
            pdf_input = gr.File(label="Upload a PDF Document", file_types=[".pdf"])
            process_btn = gr.Button("Generate Report", elem_id="process-btn")
        with gr.Column():
            output_docx = gr.File(label="Download Report")
            status = gr.Markdown("")

    process_btn.click(
        process_humanitarian_document,
        inputs=[pdf_input],
        outputs=[output_docx, status],
    )

# Launch Gradio app
if __name__ == "__main__":
    demo.launch(server_name="0.0.0.0", server_port=7860, share=True)
