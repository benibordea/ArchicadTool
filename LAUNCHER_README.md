# Launcher README ✅

This folder contains `run_ARCHICAD_TOOL_toggle.bat` — a simple launcher for `ARCHICAD_TOOL_toggle.py`.

How it works:
- The batch file first tries to find a local virtual environment (`.venv`) in common parent locations and use its `python.exe`.
- If no venv is found, it falls back to the `python` available on PATH.
- Any command-line arguments passed to the `.bat` are forwarded to the Python script.

To run on another Windows PC:
1. Ensure **Python 3** is installed and available on PATH, or copy a `.venv` folder next to the workspace root (so the batch can find it).
2. Copy the entire `ARCHICAD_TOOL_BUTOANE` folder to the other PC (keep the `src` subfolder and script together).
3. Install requirements (if any):
   ```powershell
   pip install -r requirements.txt
   ```
   from the `ARCHICAD_TOOL_BUTOANE` folder — there is a `requirements.txt` in this project.
4. Double-click `run_ARCHICAD_TOOL_toggle.bat` or run it from a cmd prompt.

If you want a single-file `.exe` instead (no Python required on the target), consider using `PyInstaller`:
```powershell
pip install pyinstaller
pyinstaller --onefile --windowed --name ARCHICAD_TOOL_toggle src\ARCHICAD_TOOL_toggle.py
```
Problems & tips:
- If the launcher reports "Python not found", either install Python or create a `.venv` (recommended for reproducible dependencies).
- For distribution to users who have no Python, I can build a `--onefile` exe for you and test it.
