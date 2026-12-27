import { app, BrowserWindow, dialog, ipcMain, Menu, MenuItemConstructorOptions } from 'electron';
import fs from 'fs';
import path from 'path';

let mainWindow: BrowserWindow | null = null;
let pendingOpenFilePath: string | null = null;

function sendExternalFileToRenderer(filePath: string) {
  if (!mainWindow || mainWindow.isDestroyed()) {
    pendingOpenFilePath = filePath;
    return;
  }
  try {
    const buf = fs.readFileSync(filePath);
    mainWindow.webContents.send('office:open-external-file', {
      filePath,
      fileName: path.basename(filePath),
      data: new Uint8Array(buf),
    });
  } catch (err) {
    console.error('Failed to read external file:', err);
  }
}

function buildNativeMenu() {
  const isMac = process.platform === 'darwin';
  const send = (action: string) => mainWindow?.webContents.send('office:menu-action', action);

  const template: MenuItemConstructorOptions[] = [
    ...(isMac
      ? [
          {
            label: app.name,
            submenu: [
              { role: 'about' as const, label: '關於 MacOffice Studio' },
              { type: 'separator' as const },
              { role: 'services' as const, label: '服務' },
              { type: 'separator' as const },
              { role: 'hide' as const, label: '隱藏 MacOffice Studio' },
              { role: 'hideOthers' as const, label: '隱藏其他' },
              { role: 'unhide' as const, label: '全部顯示' },
              { type: 'separator' as const },
              { role: 'quit' as const, label: '結束 MacOffice Studio' },
            ],
          },
        ]
      : []),
    {
      label: '檔案',
      submenu: [
        { label: '返回首頁與範本庫', accelerator: 'CmdOrCtrl+Shift+H', click: () => send('go-hub') },
        { type: 'separator' },
        { label: '新增 Word 文件 (.docx)', accelerator: 'CmdOrCtrl+N', click: () => send('new-word') },
        { label: '新增 Excel 活頁簿 (.xlsx)', accelerator: 'CmdOrCtrl+Shift+E', click: () => send('new-excel') },
        { label: '新增 PowerPoint 簡報 (.pptx)', accelerator: 'CmdOrCtrl+Shift+P', click: () => send('new-ppt') },
        { type: 'separator' },
        { label: '開啟檔案…', accelerator: 'CmdOrCtrl+O', click: () => send('open-file') },
        { label: '儲存', accelerator: 'CmdOrCtrl+S', click: () => send('save-file') },
        { label: '另存新檔…', accelerator: 'CmdOrCtrl+Shift+S', click: () => send('save-file-as') },
        { type: 'separator' },
        { label: '匯出為 PDF…', accelerator: 'CmdOrCtrl+P', click: () => send('export-pdf') },
        ...(!isMac ? [{ type: 'separator' as const }, { role: 'quit' as const, label: '結束' }] : []),
      ],
    },
    {
      label: '編輯',
      submenu: [
        { role: 'undo', label: '復原' },
        { role: 'redo', label: '重做' },
        { type: 'separator' },
        { role: 'cut', label: '剪下' },
        { role: 'copy', label: '複製' },
        { role: 'paste', label: '貼上' },
        { role: 'selectAll', label: '全選' },
      ],
    },
    {
      label: '檢視',
      submenu: [
        { role: 'reload', label: '重新載入' },
        { role: 'toggleDevTools', label: '開發人員工具' },
        { type: 'separator' },
        { role: 'resetZoom', label: '實際大小' },
        { role: 'zoomIn', label: '放大' },
        { role: 'zoomOut', label: '縮小' },
        { type: 'separator' },
        { role: 'togglefullscreen', label: '進入全螢幕' },
      ],
    },
    {
      label: '視窗',
      submenu: [
        { role: 'minimize', label: '縮小' },
        { role: 'zoom', label: '縮放' },
        ...(isMac ? [{ type: 'separator' as const }, { role: 'front' as const, label: '將此程式所有視窗移至最前' }] : []),
      ],
    },
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function createWindow() {
  const isMac = process.platform === 'darwin';
  mainWindow = new BrowserWindow({
    width: 1420,
    height: 900,
    minWidth: 1024,
    minHeight: 680,
    title: 'MacOffice Studio',
    titleBarStyle: isMac ? 'hiddenInset' : 'default',
    trafficLightPosition: isMac ? { x: 14, y: 13 } : undefined,
    backgroundColor: '#e8e8e8',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    mainWindow.loadURL(devUrl);
  } else {
    mainWindow.loadFile(path.join(__dirname, '../dist/index.html'));
  }

  mainWindow.webContents.on('did-finish-load', () => {
    if (pendingOpenFilePath) {
      const target = pendingOpenFilePath;
      pendingOpenFilePath = null;
      sendExternalFileToRenderer(target);
    }
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

// IPC: Open native file dialog
ipcMain.handle('office:open-file', async (_evt, extensions: string[] = ['docx', 'xlsx', 'pptx']) => {
  const res = await dialog.showOpenDialog({
    title: '開啟 Office 檔案',
    properties: ['openFile'],
    filters: [
      { name: 'Microsoft Office 檔案', extensions },
      { name: 'Word 文件', extensions: ['docx'] },
      { name: 'Excel 活頁簿', extensions: ['xlsx'] },
      { name: 'PowerPoint 簡報', extensions: ['pptx'] },
    ],
  });
  if (res.canceled || res.filePaths.length === 0) {
    return { canceled: true };
  }
  const filePath = res.filePaths[0];
  const buf = fs.readFileSync(filePath);
  return {
    canceled: false,
    filePath,
    fileName: path.basename(filePath),
    data: new Uint8Array(buf),
  };
});

// IPC: Save native file dialog / direct overwrite
ipcMain.handle(
  'office:save-file',
  async (
    _evt,
    options: { defaultName: string; extension: string; data: Uint8Array; existingPath?: string }
  ) => {
    try {
      let targetPath = options.existingPath;
      if (!targetPath) {
        const res = await dialog.showSaveDialog({
          title: '儲存 Office 檔案',
          defaultPath: options.defaultName,
          filters: [{ name: `Office (.${options.extension})`, extensions: [options.extension] }],
        });
        if (res.canceled || !res.filePath) return { canceled: true };
        targetPath = res.filePath;
      }
      fs.writeFileSync(targetPath, Buffer.from(options.data));
      return {
        canceled: false,
        filePath: targetPath,
        fileName: path.basename(targetPath),
      };
    } catch (err) {
      return { error: String(err) };
    }
  }
);

// IPC: Native printToPDF
ipcMain.handle('office:export-pdf', async (_evt, defaultName: string) => {
  if (!mainWindow) return { canceled: true };
  const res = await dialog.showSaveDialog({
    title: '匯出為 PDF',
    defaultPath: defaultName,
    filters: [{ name: 'PDF 文件', extensions: ['pdf'] }],
  });
  if (res.canceled || !res.filePath) return { canceled: true };
  try {
    const pdfBuf = await mainWindow.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
    });
    fs.writeFileSync(res.filePath, pdfBuf);
    return { canceled: false, filePath: res.filePath };
  } catch (err) {
    return { error: String(err) };
  }
});

// macOS Finder double-click .docx/.xlsx/.pptx handler
app.on('open-file', (event, filePath) => {
  event.preventDefault();
  sendExternalFileToRenderer(filePath);
});

app.whenReady().then(() => {
  buildNativeMenu();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
