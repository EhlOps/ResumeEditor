# Resume Editor

A simple GUI application to analyze Word resumes against job descriptions using an LLM for ATS optimization.

## Requirements

- Python 3.10+ (tkinter included with standard library)
- Dependencies listed in `pyproject.toml` (use `pip install -r requirements.txt` or equivalent)
- An OpenRouter API key set as `OPENROUTER_KEY` in a `.env` file

## Usage

```bash
python main.py
```

The app will open a window where you can:

1. **Browse** for a `.docx` resume file.
2. Enter the **job description** in the text area.
3. Click **Analyze** to send the data to the LLM and display suggested edits in JSON format.

The output appears in the lower text box, ready for copying.

---

This project is intended for local use and experimentation; modify as needed for your workflow.
