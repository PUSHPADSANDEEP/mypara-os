# HTML → Word (DOCX) — bundled with Electron

Windows + Microsoft Word COM. Electron auto-starts this on launch (`127.0.0.1:8082`) and stops it on quit.

Full desktop build / publish steps: [root README](../../README.md).

## Other PCs (no Python)

Target machines **do not need Python**. Ship a PyInstaller build:

```powershell
npm run build:html-to-word
# then
npm run dist:win
```

`dist:win` already runs `build:html-to-word` first. The installer gets `html-to-word.exe` (+ `_internal`) under `resources/services/html-to-word`.

**Still required on every PC:** Microsoft Word.

## Build machine (your PC)

Needs Python 3 once, to create the `.exe`:

```powershell
cd services\html-to-word
.\build-exe.ps1
```

## Dev without rebuilding exe

If `html-to-word.exe` is missing, Electron falls back to `py` / `python app.py` (Python + `pip install -r requirements.txt` on that machine).
