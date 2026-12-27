import { contextBridge, ipcRenderer } from 'electron';

contextBridge.exposeInMainWorld('macOffice', {
  platform: process.platform,
  isElectron: true,
  openFileDialog: (extensions?: string[]) => ipcRenderer.invoke('office:open-file', extensions),
  saveFileDialog: (options: {
    defaultName: string;
    extension: string;
    data: Uint8Array;
    existingPath?: string;
  }) => ipcRenderer.invoke('office:save-file', options),
  exportPdfDialog: (defaultName: string) => ipcRenderer.invoke('office:export-pdf', defaultName),
  onMenuAction: (callback: (action: string, payload?: unknown) => void) => {
    const listener = (_evt: Electron.IpcRendererEvent, action: string, payload?: unknown) => {
      callback(action, payload);
    };
    ipcRenderer.on('office:menu-action', listener);
    return () => ipcRenderer.removeListener('office:menu-action', listener);
  },
  onOpenExternalFile: (
    callback: (file: { filePath: string; fileName: string; data: Uint8Array }) => void
  ) => {
    const listener = (
      _evt: Electron.IpcRendererEvent,
      file: { filePath: string; fileName: string; data: Uint8Array }
    ) => {
      callback(file);
    };
    ipcRenderer.on('office:open-external-file', listener);
    return () => ipcRenderer.removeListener('office:open-external-file', listener);
  },
});
