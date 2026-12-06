# MyPara OS

Windows desktop app for the MyPara Academy founder-admin UI. This repo is the **Electron shell** — installer, auto-update, and the local HTML→Word service.

Latest installer: [Releases](https://github.com/PUSHPADSANDEEP/mypara-os/releases)

Current version: **1.0.15** (`MyParaOS-Setup-1.0.15.exe`)

## How the pieces fit

| Piece | Where |
|---|---|
| Admin UI (React / Vite) | `C:\Users\Sandeep\Documents\All Apps\CRM\companyos-founder-admin` |
| Desktop shell (this repo) | `C:\Users\Sandeep\Documents\All Apps\companyos-electron` |
| GitHub | https://github.com/PUSHPADSANDEEP/mypara-os |

The UI is **not** built here. Build it in founder-admin, copy `dist/` into this project, then package the exe.

`dist/`, `release/`, and PyInstaller output are gitignored. Git tracks Electron source, version, and the html-to-word Python service.

## Requirements

**Every PC that runs the app**

- Windows 10/11 x64
- [Microsoft Word](https://www.microsoft.com/microsoft-365/word) (needed for HTML→Word)

Python is **not** required on other PCs if you ship `html-to-word.exe` inside the installer.

**Build machine**

- Node.js + npm
- Python 3 (only when rebuilding `html-to-word.exe`)
- `GH_TOKEN` with `repo` scope (for `dist:win` GitHub publish)

## Ship a new version

From founder-admin:

```powershell
cd "C:\Users\Sandeep\Documents\All Apps\CRM\companyos-founder-admin"
npm run build
```

Copy the UI into this repo (replace the old folder):

```powershell
$src = "C:\Users\Sandeep\Documents\All Apps\CRM\companyos-founder-admin\dist"
$dst = "C:\Users\Sandeep\Documents\All Apps\companyos-electron\dist"
if (Test-Path $dst) { Remove-Item -Recurse -Force $dst }
Copy-Item -Recurse -Force $src $dst
```

Bump `version` in `package.json` (for example `1.0.12` → `1.0.13`). Keep `package-lock.json` in sync.

Then, in this repo:

```powershell
cd "C:\Users\Sandeep\Documents\All Apps\companyos-electron"
npm install
```

### Publish installer to GitHub (normal)

Rebuilds html-to-word, packages NSIS, uploads the GitHub release (draft by default — publish the release so auto-update can see it):

```powershell
npm run dist:win
```

If html-to-word.exe is already built and unchanged:

```powershell
npm run dist:win:skip-python
```

Output:

- `release/MyParaOS-Setup-<version>.exe`
- GitHub release `v<version>` with `latest.yml` (used by electron-updater)

After `electron-builder` finishes, open the release and **undraft** it if it is still a draft, so installed apps can auto-update.

### Local exe only (no GitHub upload)

```powershell
npx cross-env NODE_ENV=production electron-builder -w --publish never
```

## Scripts

| Script | What it does |
|---|---|
| `npm run build:html-to-word` | PyInstaller: `services/html-to-word/dist/html-to-word/` |
| `npm run dist:win` | html-to-word + Windows installer + GitHub publish |
| `npm run dist:win:skip-python` | Installer + GitHub publish, skip Python rebuild |
| `npm run dist:clean` | Delete `release/` |

## HTML → Word service

Electron starts this on launch (`127.0.0.1:8082`) and stops it on quit.

- Packaged app: bundled `html-to-word.exe` under `resources/services/html-to-word`
- Dev / missing exe: falls back to `py` / `python app.py`

Details: [services/html-to-word/README.md](services/html-to-word/README.md)

First-time Python rebuild on the build PC:

```powershell
cd services\html-to-word
pip install -r requirements.txt
.\build-exe.ps1
```

## Auto-update

Installed apps check [GitHub Releases](https://github.com/PUSHPADSANDEEP/mypara-os/releases). A **published** (non-draft) release with `latest.yml` is required.

## Layout

```
electron/          main process + preload
dist/              copied Vite build (not in git)
services/html-to-word/   Word COM service source
release/           electron-builder output (not in git)
build/icon.ico     installer icon
```
