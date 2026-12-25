const { contextBridge } = require('electron');

contextBridge.exposeInMainWorld('samErpDesktop', {
  platform: process.platform,
  runtime: 'electron-windows',
  isDesktopApp: true,
});
