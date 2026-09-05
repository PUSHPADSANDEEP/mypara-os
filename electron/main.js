const { app, BrowserWindow, Menu, dialog, screen } = require('electron');
const { autoUpdater } = require('electron-updater');
const log = require('electron-log');
const { spawn } = require('child_process');
const fs = require('fs');
const http = require('http');
const path = require('path');

let mainWindow;
let isFullScreenMode = false;

let progressWindow = null;
/** @type {boolean} True while an update payload is being fetched / installed (UI guard). */
let updateDownloadActive = false;

/* ---------------- HTML → WORD LOCAL SERVICE (Windows + MS Word) ---------------- */

const HTML_TO_WORD_PORT = 8082;
const HTML_TO_WORD_HOST = '127.0.0.1';

/** @type {import('child_process').ChildProcess | null} */
let htmlToWordProc = null;
let htmlToWordStartedByUs = false;

function htmlToWordServiceDir() {
  // Packaged: resources/services/html-to-word (extraResources)
  // Dev: <project>/services/html-to-word
  if (app.isPackaged) {
    return path.join(process.resourcesPath, 'services', 'html-to-word');
  }
  return path.join(__dirname, '..', 'services', 'html-to-word');
}

function probeHtmlToWordHealth(timeoutMs = 800) {
  return new Promise((resolve) => {
    const req = http.get(
      {
        host: HTML_TO_WORD_HOST,
        port: HTML_TO_WORD_PORT,
        path: '/health',
        timeout: timeoutMs,
      },
      (res) => {
        res.resume();
        resolve(res.statusCode >= 200 && res.statusCode < 500);
      },
    );
    req.on('error', () => resolve(false));
    req.on('timeout', () => {
      req.destroy();
      resolve(false);
    });
  });
}

function attachHtmlToWordLogs(proc) {
  const write = (chunk) => {
    const text = String(chunk || '').trim();
    if (text) log.info(`[html-to-word] ${text}`);
  };
  proc.stdout?.on('data', write);
  proc.stderr?.on('data', write);
  proc.on('error', (err) => {
    log.error('[html-to-word] failed to start:', err.message);
  });
  proc.on('exit', (code, signal) => {
    log.info(`[html-to-word] exited code=${code} signal=${signal}`);
    if (htmlToWordProc === proc) {
      htmlToWordProc = null;
      htmlToWordStartedByUs = false;
    }
  });
}

async function startHtmlToWordService() {
  if (process.platform !== 'win32') {
    log.info('[html-to-word] skipped (Windows + Microsoft Word only)');
    return;
  }

  if (await probeHtmlToWordHealth()) {
    log.info(`[html-to-word] already running on ${HTML_TO_WORD_HOST}:${HTML_TO_WORD_PORT}`);
    return;
  }

  const serviceDir = htmlToWordServiceDir();
  const appPy = path.join(serviceDir, 'app.py');
  const bundledExe = path.join(serviceDir, 'html-to-word.exe');

  if (!fs.existsSync(serviceDir)) {
    log.error(`[html-to-word] service folder missing: ${serviceDir}`);
    return;
  }

  const env = {
    ...process.env,
    PORT: String(HTML_TO_WORD_PORT),
    PYTHONUNBUFFERED: '1',
  };

  /** @type {import('child_process').ChildProcess | null} */
  let proc = null;

  if (fs.existsSync(bundledExe)) {
    log.info(`[html-to-word] starting bundled exe: ${bundledExe}`);
    proc = spawn(bundledExe, [], {
      cwd: serviceDir,
      env,
      windowsHide: true,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
  } else if (fs.existsSync(appPy)) {
    const candidates = [
      { cmd: 'py', args: ['-3', 'app.py'] },
      { cmd: 'python', args: ['app.py'] },
      { cmd: 'python3', args: ['app.py'] },
    ];
    for (const { cmd, args } of candidates) {
      log.info(`[html-to-word] trying: ${cmd} ${args.join(' ')} (cwd=${serviceDir})`);
      try {
        proc = spawn(cmd, args, {
          cwd: serviceDir,
          env,
          windowsHide: true,
          stdio: ['ignore', 'pipe', 'pipe'],
        });
        const earlyFail = await new Promise((resolve) => {
          const onError = (err) => resolve(err);
          const onSpawn = () => resolve(null);
          proc.once('error', onError);
          proc.once('spawn', onSpawn);
          setTimeout(() => resolve(null), 400);
        });
        if (earlyFail) {
          log.warn(`[html-to-word] ${cmd} unavailable: ${earlyFail.message}`);
          proc = null;
          continue;
        }
        break;
      } catch (err) {
        log.warn(`[html-to-word] ${cmd} spawn threw: ${err && err.message ? err.message : err}`);
        proc = null;
      }
    }
  } else {
    log.error(`[html-to-word] neither app.py nor html-to-word.exe found in ${serviceDir}`);
    return;
  }

  if (!proc) {
    log.error(
      '[html-to-word] could not start — package html-to-word.exe (npm run build:html-to-word) or install Python 3 + pip deps',
    );
    return;
  }

  htmlToWordProc = proc;
  htmlToWordStartedByUs = true;
  attachHtmlToWordLogs(proc);

  for (let i = 0; i < 20; i += 1) {
    await new Promise((r) => setTimeout(r, 250));
    if (await probeHtmlToWordHealth(500)) {
      log.info(`[html-to-word] ready on http://${HTML_TO_WORD_HOST}:${HTML_TO_WORD_PORT}`);
      return;
    }
    if (!htmlToWordProc) return;
  }
  log.warn('[html-to-word] started but /health not ready yet (check Word / pip deps)');
}

function stopHtmlToWordService() {
  if (!htmlToWordStartedByUs || !htmlToWordProc) return;

  const proc = htmlToWordProc;
  const pid = proc.pid;
  htmlToWordProc = null;
  htmlToWordStartedByUs = false;

  if (!pid) return;

  if (process.platform === 'win32') {
    spawn('taskkill', ['/pid', String(pid), '/T', '/F'], {
      windowsHide: true,
      stdio: 'ignore',
    });
    log.info(`[html-to-word] stopped pid=${pid}`);
    return;
  }

  try {
    proc.kill('SIGTERM');
  } catch {
    // ignore
  }
}

/* ---------------- SINGLE INSTANCE ---------------- */
const gotTheLock = app.requestSingleInstanceLock();
if (!gotTheLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });
}

/* ---------------- LOGGING (electron-log) ---------------- */
log.transports.file.level = 'info';
log.transports.console.level = app.isPackaged ? 'info' : 'debug';

function logUpdater(scope, message, meta) {
  if (meta !== undefined) {
    log.info(`[updater] ${scope}: ${message}`, meta);
  } else {
    log.info(`[updater] ${scope}: ${message}`);
  }
}

/* ---------------- CREATE WINDOW ---------------- */
function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    frame: true,
    backgroundColor: '#ffffff',
    show: false,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      preload: path.join(__dirname, 'preload.js'),
      devTools: false
    }
  });

  Menu.setApplicationMenu(null);

  mainWindow.webContents.setZoomFactor(0.9);
  mainWindow.loadFile(path.join(__dirname, '../dist/index.html'));

  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
  });

  /* FULLSCREEN (KIOSK) TOGGLE */
  mainWindow.webContents.on('before-input-event', (event, input) => {
    // F11 → toggle true fullscreen (taskbar fully hidden)
    if (input.key === 'F11') {
      event.preventDefault();
      toggleFullScreen();
    }

    // Emergency exit shortcut (Ctrl + Shift + E)
    if (input.control && input.shift && input.key.toLowerCase() === 'e') {
      event.preventDefault();
      exitFullScreen();
    }
  });
}

/* ---------------- FULLSCREEN FUNCTIONS ---------------- */

function toggleFullScreen() {
  if (!mainWindow) return;

  isFullScreenMode = !isFullScreenMode;

  if (isFullScreenMode) {
    mainWindow.setKiosk(true);   // REAL fullscreen (taskbar never shows)
  } else {
    mainWindow.setKiosk(false);
  }
}

function exitFullScreen() {
  if (!mainWindow) return;

  isFullScreenMode = false;
  mainWindow.setKiosk(false);
}

/* ---------------- UPDATE PROGRESS UI (data URL, no extra deps) ---------------- */

const UPDATE_PROGRESS_PAGE = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'" />
  <title>Downloading update</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: system-ui, -apple-system, "Segoe UI", Roboto, sans-serif;
      background: linear-gradient(160deg, #0f172a 0%, #1e293b 50%, #0f172a 100%);
      color: #e2e8f0;
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 24px;
      -webkit-font-smoothing: antialiased;
    }
    .card {
      width: 100%;
      max-width: 380px;
      background: rgba(15, 23, 42, 0.85);
      border: 1px solid rgba(148, 163, 184, 0.2);
      border-radius: 14px;
      padding: 28px 24px 22px;
      box-shadow: 0 18px 50px rgba(0, 0, 0, 0.45);
    }
    .loader-row {
      display: flex;
      align-items: center;
      gap: 12px;
      margin-bottom: 18px;
    }
    .spinner {
      width: 22px;
      height: 22px;
      border: 3px solid rgba(59, 130, 246, 0.25);
      border-top-color: #3b82f6;
      border-radius: 50%;
      animation: spin 0.75s linear infinite;
      flex-shrink: 0;
    }
    @keyframes spin { to { transform: rotate(360deg); } }
    .status {
      font-size: 15px;
      font-weight: 600;
      letter-spacing: 0.02em;
      color: #f1f5f9;
    }
    .sub {
      font-size: 12px;
      color: #94a3b8;
      margin-top: 4px;
    }
    .track {
      height: 10px;
      background: rgba(51, 65, 85, 0.9);
      border-radius: 999px;
      overflow: hidden;
      margin-bottom: 14px;
    }
    .fill {
      height: 100%;
      width: 0%;
      border-radius: 999px;
      background: linear-gradient(90deg, #2563eb, #7c3aed, #2563eb);
      background-size: 200% 100%;
      animation: shimmer 1.4s ease infinite;
      transition: width 0.18s ease-out;
    }
    @keyframes shimmer {
      0% { background-position: 0% 50%; }
      100% { background-position: 200% 50%; }
    }
    .pct {
      font-size: 28px;
      font-weight: 700;
      font-variant-numeric: tabular-nums;
      color: #f8fafc;
      text-align: center;
      margin-bottom: 10px;
    }
    .stats {
      font-size: 12px;
      color: #cbd5e1;
      text-align: center;
      line-height: 1.55;
      font-variant-numeric: tabular-nums;
    }
    .hint {
      margin-top: 16px;
      font-size: 11px;
      color: #64748b;
      text-align: center;
    }
  </style>
</head>
<body>
  <div class="card">
    <div class="loader-row">
      <div class="spinner" aria-hidden="true"></div>
      <div>
        <div class="status">Downloading update…</div>
        <div class="sub">Please keep this window open</div>
      </div>
    </div>
    <div class="track" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="0" id="track">
      <div class="fill" id="fill"></div>
    </div>
    <div class="pct" id="pct">0%</div>
    <div class="stats" id="stats">0.00 MB / 0.00 MB · 0.00 MB/s</div>
    <div class="hint">Do not close the app until the download finishes.</div>
  </div>
  <script>
    window.__applyProgress = function (p) {
      var pct = Math.max(0, Math.min(100, Math.round(p.percent)));
      document.getElementById('fill').style.width = pct + '%';
      document.getElementById('pct').textContent = pct + '%';
      document.getElementById('track').setAttribute('aria-valuenow', String(pct));
      document.getElementById('stats').textContent =
        p.transferred + ' / ' + p.total + ' MB · ' + p.speed + ' MB/s';
    };
  </script>
</body>
</html>`;

function getDialogParent() {
  return mainWindow && !mainWindow.isDestroyed() ? mainWindow : undefined;
}

function ensureProgressWindow() {
  if (progressWindow && !progressWindow.isDestroyed()) {
    return progressWindow;
  }

  const iconPath = path.join(__dirname, '../build/icon.ico');

  progressWindow = new BrowserWindow({
    width: 460,
    height: 320,
    resizable: false,
    minimizable: false,
    maximizable: false,
    closable: false,
    show: false,
    parent: getDialogParent() || undefined,
    modal: !!getDialogParent(),
    backgroundColor: '#0f172a',
    title: `${app.getName()} — Update`,
    icon: iconPath,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: true,
      devTools: false
    }
  });

  progressWindow.setMenuBarVisibility(false);

  progressWindow.loadURL(
    'data:text/html;charset=utf-8,' + encodeURIComponent(UPDATE_PROGRESS_PAGE)
  );

  progressWindow.on('close', (event) => {
    if (updateDownloadActive) {
      event.preventDefault();
    }
  });

  progressWindow.once('ready-to-show', () => {
    positionProgressWindow();
    progressWindow.show();
  });

  return progressWindow;
}

function positionProgressWindow() {
  if (!progressWindow || progressWindow.isDestroyed()) return;

  const bounds = progressWindow.getBounds();
  const parent = getDialogParent();

  if (parent && !parent.isDestroyed()) {
    const mb = parent.getBounds();
    const x = Math.round(mb.x + (mb.width - bounds.width) / 2);
    const y = Math.round(mb.y + (mb.height - bounds.height) / 2);
    progressWindow.setPosition(x, y);
  } else {
    const { width: sw, height: sh } = screen.getPrimaryDisplay().workAreaSize;
    const x = Math.round((sw - bounds.width) / 2);
    const y = Math.round((sh - bounds.height) / 2);
    progressWindow.setPosition(x, y);
  }
}

function destroyProgressWindow() {
  updateDownloadActive = false;
  if (!progressWindow || progressWindow.isDestroyed()) {
    progressWindow = null;
    return;
  }
  try {
    progressWindow.removeAllListeners('close');
    progressWindow.destroy();
  } catch (e) {
    log.warn('[updater] Progress window destroy failed', e);
  }
  progressWindow = null;
}

function pushProgressToWindow(progressObj) {
  const percent = Number(progressObj.percent) || 0;
  const speed = (Number(progressObj.bytesPerSecond) / 1024 / 1024).toFixed(2);
  const transferred = (Number(progressObj.transferred) / 1024 / 1024).toFixed(2);
  const total = (Number(progressObj.total) / 1024 / 1024).toFixed(2);

  const payload = { percent, speed, transferred, total };
  const js = `window.__applyProgress && window.__applyProgress(${JSON.stringify(payload)})`;

  const win = ensureProgressWindow();
  if (!win || win.isDestroyed()) return;

  if (win.webContents.isLoading()) {
    win.webContents.once('did-finish-load', () => {
      if (!win.isDestroyed()) {
        win.webContents.executeJavaScript(js).catch(() => {});
      }
    });
  } else {
    win.webContents.executeJavaScript(js).catch(() => {});
  }
}

/* ---------------- AUTO UPDATER ---------------- */

function configureAutoUpdater() {
  autoUpdater.logger = log;
  autoUpdater.autoDownload = true;
  autoUpdater.allowDowngrade = false;

  autoUpdater.on('checking-for-update', () => {
    logUpdater('event', 'checking-for-update');
  });

  autoUpdater.on('update-available', (info) => {
    logUpdater('event', 'update-available', {
      version: info && info.version,
      releaseDate: info && info.releaseDate
    });
    updateDownloadActive = true;

    const parent = getDialogParent();
    dialog
      .showMessageBox(parent, {
        type: 'info',
        title: 'Update available',
        message: 'A new version of the application is available.',
        detail:
          info && info.version
            ? `Version ${info.version} will download automatically.`
            : 'The update will download automatically.',
        noLink: true
      })
      .catch((err) => log.warn('[updater] update-available dialog failed', err));
  });

  autoUpdater.on('update-not-available', (info) => {
    logUpdater('event', 'update-not-available', {
      version: info && info.version
    });
  });

  autoUpdater.on('download-progress', (progressObj) => {
    logUpdater('event', 'download-progress', {
      percent: progressObj.percent,
      transferred: progressObj.transferred,
      total: progressObj.total
    });
    pushProgressToWindow(progressObj);
  });

  autoUpdater.on('update-downloaded', (info) => {
    logUpdater('event', 'update-downloaded', {
      version: info && info.version
    });

    destroyProgressWindow();

    const parent = getDialogParent();
    const result = dialog.showMessageBoxSync(parent, {
      type: 'info',
      buttons: ['Restart Now', 'Later'],
      defaultId: 0,
      cancelId: 1,
      title: 'Update ready',
      message: 'The update has been downloaded successfully.',
      detail: 'Restart the application to install the new version.',
      noLink: true
    });

    if (result === 0) {
      try {
        autoUpdater.quitAndInstall(false, true);
      } catch (e) {
        log.error('[updater] quitAndInstall failed', e);
      }
    }
  });

  autoUpdater.on('error', (error, message) => {
    log.error('[updater] error:', message || error && error.message, error);

    destroyProgressWindow();

    if (!app.isPackaged) {
      return;
    }

    if (isNoPublishedVersionsError(error)) {
      log.info(
        '[updater] Skipping error dialog: no GitHub releases (publish a release with latest.yml + installer).'
      );
      return;
    }

    const parent = getDialogParent();
    dialog
      .showMessageBox(parent, {
        type: 'error',
        title: 'Update error',
        message: 'Could not check for updates or download the latest version.',
        detail: (error && (error.stack || error.message)) || String(message || 'Unknown error'),
        noLink: true
      })
      .catch(() => {});
  });
}

function isNoPublishedVersionsError(error) {
  if (!error) return false;
  const code = error.code || error.name;
  if (code === 'ERR_UPDATER_NO_PUBLISHED_VERSIONS') return true;
  const msg = String(error.message || '');
  return msg.includes('No published versions on GitHub');
}

function runUpdateCheck() {
  if (!app.isPackaged) {
    logUpdater('check', 'skipped (not packaged — use a built app for updates)');
    return;
  }

  logUpdater('check', 'starting checkForUpdatesAndNotify()');

  autoUpdater
    .checkForUpdatesAndNotify()
    .then((result) => {
      if (result && result.downloadPromise) {
        logUpdater('check', 'checkForUpdatesAndNotify resolved; download in progress');
      } else {
        logUpdater('check', 'checkForUpdatesAndNotify resolved; no download scheduled');
      }
    })
    .catch((err) => {
      if (isNoPublishedVersionsError(err)) {
        log.info(
          '[updater] No GitHub releases published yet — publish a release with electron-builder (or ignore until release exists).'
        );
        return;
      }
      log.error('[updater] checkForUpdatesAndNotify rejected', err);
    });
}

/* ---------------- APP READY ---------------- */

app.whenReady().then(async () => {
  configureAutoUpdater();
  await startHtmlToWordService();
  createWindow();
  runUpdateCheck();
});

app.on('before-quit', () => {
  stopHtmlToWordService();
});

app.on('window-all-closed', () => {
  stopHtmlToWordService();
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
