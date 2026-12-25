const { app, BrowserWindow, Menu, shell } = require('electron');
const http = require('http');
const fs = require('fs');
const path = require('path');

const DEFAULT_PORT = 41739; // Fixed localhost port so IndexedDB/localStorage/SQLite persist across restarts
const HOST = '127.0.0.1';

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.webmanifest': 'application/manifest+json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.wasm': 'application/wasm',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.txt': 'text/plain; charset=utf-8',
};

let mainWindow = null;
let staticServer = null;

function isSafeExternalUrl(rawUrl) {
  try {
    const parsed = new URL(rawUrl);
    return parsed.protocol === 'https:' || parsed.protocol === 'http:' || parsed.protocol === 'mailto:';
  } catch {
    return false;
  }
}

function resolveDistDir() {
  const packagedDist = path.join(__dirname, '..', 'dist');
  if (fs.existsSync(path.join(packagedDist, 'index.html'))) {
    return packagedDist;
  }
  return null;
}

function startStaticServer(distDir) {
  const resolvedRoot = path.resolve(distDir);

  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      const reqPath = (req.url || '/').split('?')[0].split('#')[0];
      let decodedPath = '/';
      try {
        decodedPath = decodeURIComponent(reqPath);
      } catch {
        res.writeHead(400);
        res.end('Bad Request');
        return;
      }

      const relativeTarget = decodedPath === '/' ? 'index.html' : decodedPath.replace(/^\/+/, '');
      let filePath = path.resolve(resolvedRoot, relativeTarget);

      // Strict path traversal protection
      if (!filePath.startsWith(resolvedRoot + path.sep) && filePath !== resolvedRoot) {
        res.writeHead(403);
        res.end('Forbidden');
        return;
      }

      // Serve index.html for SPA routes with no file extension
      if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
        const ext = path.extname(relativeTarget);
        if (!ext) {
          filePath = path.join(resolvedRoot, 'index.html');
        } else {
          res.writeHead(404);
          res.end('Not Found');
          return;
        }
      }

      const ext = path.extname(filePath).toLowerCase();
      const contentType = MIME_TYPES[ext] || 'application/octet-stream';

      fs.readFile(filePath, (err, data) => {
        if (err) {
          res.writeHead(500);
          res.end('Internal Server Error');
          return;
        }
        res.writeHead(200, {
          'Content-Type': contentType,
          'Cache-Control': ext === '.html' ? 'no-cache' : 'public, max-age=31536000, immutable',
        });
        res.end(data);
      });
    });

    server.on('error', (err) => {
      if (err.code === 'EADDRINUSE' && server.listening === false) {
        // Fallback to any free localhost port if default port is taken
        server.listen(0, HOST, () => {
          const addr = server.address();
          resolve({ server, url: `http://${HOST}:${addr.port}` });
        });
      } else {
        reject(err);
      }
    });

    server.listen(DEFAULT_PORT, HOST, () => {
      const addr = server.address();
      resolve({ server, url: `http://${HOST}:${addr.port}` });
    });
  });
}

function getAppIconPath() {
  const candidates = [
    path.join(__dirname, '..', 'dist', 'pwa-512x512.png'),
    path.join(__dirname, '..', 'public', 'pwa-512x512.png'),
  ];
  return candidates.find((p) => fs.existsSync(p));
}

async function resolveStartUrl() {
  if (process.env.SAM_ERP_URL) {
    return process.env.SAM_ERP_URL;
  }

  const distDir = resolveDistDir();
  if (distDir) {
    const started = await startStaticServer(distDir);
    staticServer = started.server;
    return started.url;
  }

  return 'http://localhost:3000';
}

async function createMainWindow() {
  const startUrl = await resolveStartUrl();
  const iconPath = getAppIconPath();

  Menu.setApplicationMenu(null);

  mainWindow = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 1024,
    minHeight: 700,
    title: 'SAM ERP',
    backgroundColor: '#f8fafc',
    autoHideMenuBar: true,
    show: false,
    ...(iconPath ? { icon: iconPath } : {}),
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  mainWindow.once('ready-to-show', () => {
    mainWindow.maximize();
    mainWindow.show();
  });

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    // Allow Firebase Auth popup flows or safe external links
    try {
      const parsed = new URL(url);
      if (
        parsed.hostname.endsWith('firebaseapp.com') ||
        parsed.hostname.endsWith('google.com') ||
        parsed.hostname.endsWith('googleapis.com')
      ) {
        return {
          action: 'allow',
          overrideBrowserWindowOptions: {
            width: 520,
            height: 680,
            autoHideMenuBar: true,
            webPreferences: {
              contextIsolation: true,
              nodeIntegration: false,
              sandbox: true,
            },
          },
        };
      }
    } catch {
      // Ignore malformed URLs
    }

    if (isSafeExternalUrl(url)) {
      shell.openExternal(url);
    }
    return { action: 'deny' };
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });

  if (process.env.SAM_ERP_DIST_ENTRY) {
    await mainWindow.loadFile(process.env.SAM_ERP_DIST_ENTRY);
  } else {
    await mainWindow.loadURL(startUrl);
  }
}

const gotSingleInstanceLock = app.requestSingleInstanceLock();
if (!gotSingleInstanceLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  app.whenReady().then(() => {
    createMainWindow().catch((err) => {
      console.error('Failed to launch SAM ERP desktop window:', err);
      app.quit();
    });

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) {
        createMainWindow();
      }
    });
  });

  app.on('before-quit', () => {
    if (staticServer) {
      try {
        staticServer.close();
      } catch {
        // Ignore close errors
      }
      staticServer = null;
    }
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') {
      app.quit();
    }
  });
}
