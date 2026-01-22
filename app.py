import os
import tempfile
from datetime import datetime

import gradio as gr
import pdfplumber
from docx import Document


SUPPORTED_EXTENSIONS = {".pdf", ".txt", ".md", ".docx"}


def extract_text(file_path: str) -> str:
    _, ext = os.path.splitext(file_path.lower())

    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"Unsupported file type: {ext}. Supported: {sorted(SUPPORTED_EXTENSIONS)}"
        )

    if ext == ".pdf":
        parts = []
        with pdfplumber.open(file_path) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                text = text.strip()
                if text:
                    parts.append(f"[Page {i}]\n{text}")
        return "\n\n".join(parts).strip()

    if ext in (".txt", ".md"):
        with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read().strip()

    if ext == ".docx":
        # Extract text from existing docx, then rebuild a fresh docx (keeps output consistent)
        doc = Document(file_path)
        lines = []
        for p in doc.paragraphs:
            t = (p.text or "").strip()
            if t:
                lines.append(t)
        return "\n".join(lines).strip()

    return ""


def write_docx(text: str, original_name: str) -> str:
    doc = Document()
    doc.add_heading("Converted Document", level=1)

    meta = doc.add_paragraph()
    meta.add_run("Source: ").bold = True
    meta.add_run(original_name)

    meta2 = doc.add_paragraph()
    meta2.add_run("Generated: ").bold = True
    meta2.add_run(datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC"))

    doc.add_paragraph("")  # spacer

    if not text:
        doc.add_paragraph("No extractable text found in the file.")
    else:
        # Preserve paragraph breaks reasonably:
        for block in text.split("\n"):
            block = block.rstrip()
            if block.strip():
                doc.add_paragraph(block)
            else:
                doc.add_paragraph("")  # blank line

    safe_base = os.path.splitext(os.path.basename(original_name))[0]
    out_name = f"{safe_base}_converted.docx"

    out_dir = tempfile.mkdtemp()
    out_path = os.path.join(out_dir, out_name)
    doc.save(out_path)
    return out_path


def convert_to_word(uploaded_file):
    if uploaded_file is None:
        return None, "Upload a file first."

    # Gradio provides a tempfile-like object with a .name path
    file_path = uploaded_file.name
    original_name = os.path.basename(file_path)

    try:
        text = extract_text(file_path)
        out_path = write_docx(text, original_name)
        msg = "Conversion completed. Download the .docx file."
        return out_path, msg
    except Exception as e:
        return None, f"Error: {str(e)}"


with gr.Blocks(title="File → Editable Word (.docx)") as demo:
    gr.Markdown(
        "# File → Editable Word (.docx)\nUpload a supported file and download an editable Word document."
    )

    with gr.Row():
        inp = gr.File(label="Upload file", file_types=[".pdf", ".txt", ".md", ".docx"])
    with gr.Row():
        out = gr.File(label="Download .docx")
    status = gr.Textbox(label="Status", interactive=False)

    btn = gr.Button("Convert")
    btn.click(fn=convert_to_word, inputs=inp, outputs=[out, status])

demo.launch()
