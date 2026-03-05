from pydantic import BaseModel, Field
from typing import List
from openai import OpenAI
from dotenv import load_dotenv
from docx import Document
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import json
import os


class BulletRewrite(BaseModel):
    original: str = Field(..., min_length=5)
    rewrite: str = Field(..., min_length=5)


class ResumeEdits(BaseModel):
    bullet_rewrites: List[BulletRewrite]


load_dotenv()

OPENROUTER_KEY = os.getenv("OPENROUTER_KEY")

client = OpenAI(
    base_url="https://openrouter.ai/api/v1",
    api_key=OPENROUTER_KEY,
)


def get_prompt(resume_json, job_description):
    return f"""
Below is a structured resume and a job description.

RESUME (structured JSON):
{resume_json}

JOB DESCRIPTION:
{job_description}

Return suggested edits using the following rules:

EDIT RULES:
- Preserve original intent of every bullet
- Optimize for ATS keyword matching
- Prefer adding missing keywords over rewriting text
- Do not exceed 35 words per rewritten bullet
- Do not add leadership claims unless explicitly stated
- Add relevant keywords to bullets wherever possible

OUTPUT FORMAT:
Return ONLY valid JSON matching this schema:

{{
    "bullet_rewrites": [
    {{
        "original": string,
        "rewrite": string
    }}
    ],
    "languages": [string],
    "tools": [string]
}}
"""


SYSTEM_PROMPT = """
You are an ATS optimization assistant for technical engineering resumes.

Your task is to analyze a resume and a job description and SUGGEST edits.
You must NOT rewrite the resume directly.
You must NOT invent experience, skills, or metrics.
You must NOT change job titles, companies, or dates.

You only suggest ATS-focused improvements that preserve meaning.

You MUST output ONLY valid JSON that matches the provided schema exactly.
No markdown.
No commentary.
No explanations.
No additional fields.

If no changes are needed, return empty arrays.
"""


def call_llm(prompt):
    response = client.chat.completions.parse(
        model="google/gemini-3.1-flash-lite-preview",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ],
        response_format=ResumeEdits,
    )
    return response.choices[0].message.content


def get_structured_edits(prompt, max_retries=3):
    for _ in range(max_retries):
        output = call_llm(prompt)
        try:
            data = json.loads(output)
            return ResumeEdits(**data)
        except Exception:
            raise RuntimeError("LLM failed structured output")


SECTION_HEADERS = {
    "work experience",
    "education",
    "skills",
    "projects",
    "leadership",
}


def extract_paragraphs(doc):
    return [
        {
            "text": p.text.strip(),
            "style": p.style.name,
            "is_bullet": p.style.name.startswith("List"),
        }
        for p in doc.paragraphs
        if p.text.strip()
    ]


def is_section_header(p):
    text = p["text"].lower()
    return text in SECTION_HEADERS or p["style"].startswith("Heading") or text.isupper()


def group_by_section(paragraphs):
    sections = {}
    current = "unknown"

    for p in paragraphs:
        if is_section_header(p):
            current = p["text"]
            sections[current] = []
        else:
            sections.setdefault(current, []).append(p)

    return sections


def browse_resume():
    """Open a file dialog to select a Word resume."""
    path = filedialog.askopenfilename(
        title="Select resume",
        filetypes=[("Word Documents", "*.docx"), ("All files", "*")],
    )
    if path:
        resume_path_var.set(path)


def browse_folders():
    """Open a file dialog to select an output folder."""
    path = filedialog.askdirectory(title="Select output folder")
    if path:
        output_path_var.set(path)


def update_resume_docx(doc_path: str, edits: ResumeEdits, output_path: str):
    """
    Update a Word document with bullet rewrites, missing keywords, and skill additions.

    Args:
        doc_path: Path to the input Word (.docx) file.
        edits: ResumeEdits object containing all changes.
        output_path: Path to save the updated Word document.
    """
    doc = Document(doc_path)

    for para in doc.paragraphs:
        for run in para.runs:
            for bullet in edits.bullet_rewrites:
                if bullet.original in run.text:
                    print(
                        f"Rewriting bullet: '{bullet.original}' -> '{bullet.rewrite}'"
                    )
                    run.text = run.text.replace(bullet.original, bullet.rewrite)

    # Save the updated document
    doc.save(output_path)
    print(f"Document updated and saved to {output_path}")


def process_resume():
    """Load the selected resume and job description, then call the LLM."""
    path = resume_path_var.get().strip()
    job_desc = job_text.get("1.0", tk.END).strip()

    if not path:
        messagebox.showerror("Error", "Please select a resume file.")
        return
    if not job_desc:
        messagebox.showerror("Error", "Please enter a job description.")
        return
    if not output_path_var.get().strip():
        messagebox.showerror("Error", "Please select an output folder.")
        return

    try:
        document = Document(path)
    except Exception as exc:
        messagebox.showerror("Error", f"Failed to load document: {exc}")
        return

    sections = group_by_section(extract_paragraphs(document))
    resume_json = json.dumps(sections, indent=2)
    prompt = get_prompt(resume_json, job_desc)
    results = get_structured_edits(prompt)
    update_resume_docx(
        path, results, output_path_var.get().strip() + "/updated_resume.docx"
    )


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Resume Editor")
    root.geometry("800x400")

    frame = tk.Frame(root, padx=10, pady=10)
    frame.pack(fill=tk.BOTH, expand=True)

    # Resume selector
    resume_path_var = tk.StringVar()
    tk.Label(frame, text="Resume (Word .docx):").grid(row=0, column=0, sticky=tk.W)
    tk.Entry(frame, textvariable=resume_path_var, width=40).grid(
        row=0, column=1, padx=5
    )
    tk.Button(frame, text="Browse...", command=browse_resume).grid(row=0, column=2)

    # Job description
    tk.Label(frame, text="Job Description:").grid(
        row=1, column=0, sticky=tk.NW, pady=(10, 0)
    )
    job_text = scrolledtext.ScrolledText(frame, wrap=tk.WORD, width=70, height=10)
    job_text.grid(row=1, column=1, columnspan=2, pady=(10, 0))

    # Output selector
    output_path_var = tk.StringVar()
    tk.Label(frame, text="Output Folder:").grid(row=2, column=0, sticky=tk.W)
    tk.Entry(frame, textvariable=output_path_var, width=40).grid(
        row=2, column=1, padx=5
    )
    tk.Button(frame, text="Browse...", command=browse_folders).grid(row=2, column=2)

    # Process button
    tk.Button(frame, text="Analyze", command=process_resume).grid(
        row=3, column=0, columnspan=3, pady=10
    )

    tk.mainloop()
