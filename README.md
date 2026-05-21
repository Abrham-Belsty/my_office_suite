# Python Office Suite

This workspace contains a simple Python office suite with three apps:

- Word Processor
- Spreadsheet
- Presentation

The project supports two UI backends:

- PyQt6 (preferred) — original apps: `word_processor.py`, `spreadsheet.py`, `presentation.py`.
- Tkinter fallback (used when PyQt6 is not available): `tk_word_processor.py`, `tk_spreadsheet.py`, `tk_presentation.py`.

Launcher

- Run the launcher with `python main.py`. It will use PyQt6 if installed, otherwise it falls back to Tkinter.

Quick start

```powershell
# Run launcher (uses Tkinter fallback if PyQt6 missing)
c:/python314/python.exe main.py
```

Requirements

- Python 3.8+ (tested on 3.14 here)
- Optional (for full features): `PyQt6`, `pandas`, `python-docx`

If you want the full PyQt6-based apps, install dependencies in your environment or the `.venv`:

```powershell
# Install into system Python
c:/python314/Scripts/pip.exe install PyQt6 pandas python-docx
# Or install into the workspace venv
.venv\Scripts\pip.exe install PyQt6 pandas python-docx
```

If network issues prevent installing PyQt6, the Tkinter fallbacks provide a usable experience.
