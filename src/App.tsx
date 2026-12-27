import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  DocumentKind,
  OfficeAppType,
  OpenDocumentTab,
  RecentFileEntry,
  ThemeMode,
} from './types/office';
import { TitleBar } from './components/Shell/TitleBar';
import { StartHub } from './components/Shell/StartHub';
import { WordEditor } from './modules/word/WordEditor';
import { createWordTemplate } from './modules/word/wordTemplates';
import { exportWordToDocx, importDocxBuffer } from './modules/word/docxCodec';
import { ExcelEditor } from './modules/excel/ExcelEditor';
import { createExcelTemplate } from './modules/excel/excelTemplates';
import { exportExcelToXlsx, importXlsxBuffer } from './modules/excel/xlsxCodec';
import { PowerPointEditor } from './modules/powerpoint/PowerPointEditor';
import { createPptTemplate } from './modules/powerpoint/pptTemplates';
import { exportPptToPptx, importPptxBuffer } from './modules/powerpoint/pptxCodec';
import {
  detectKindFromFilename,
  exportDocumentToPdf,
  pickAndReadOfficeFile,
  saveBinaryFile,
} from './utils/fileBridge';

const RECENT_STORAGE_KEY = 'macoffice-recent-files-v1';

function loadRecentFiles(): RecentFileEntry[] {
  try {
    const raw = localStorage.getItem(RECENT_STORAGE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch {
    return [];
  }
}

export const App: React.FC = () => {
  const [theme, setTheme] = useState<ThemeMode>('light');
  const [tabs, setTabs] = useState<OpenDocumentTab[]>([]);
  const [activeTabId, setActiveTabId] = useState<string | null>(null);
  const [showHub, setShowHub] = useState(true);
  const [recentFiles, setRecentFiles] = useState<RecentFileEntry[]>(loadRecentFiles);
  const [toast, setToast] = useState<string | null>(null);
  const [isDraggingFile, setIsDraggingFile] = useState(false);

  const notify = useCallback((msg: string) => {
    setToast(msg);
  }, []);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 3200);
    return () => clearTimeout(t);
  }, [toast]);

  const activeTab = useMemo(
    () => (showHub ? null : tabs.find((t) => t.id === activeTabId) || null),
    [tabs, activeTabId, showHub]
  );

  const activeApp: OfficeAppType = activeTab ? activeTab.kind : 'hub';

  const recordRecent = useCallback((entry: Omit<RecentFileEntry, 'id' | 'updatedAt'>) => {
    setRecentFiles((prev) => {
      const filtered = prev.filter((p) => p.name !== entry.name);
      const next: RecentFileEntry[] = [
        {
          id: `rec-${Date.now()}`,
          updatedAt: Date.now(),
          ...entry,
        },
        ...filtered,
      ].slice(0, 12);
      try {
        localStorage.setItem(RECENT_STORAGE_KEY, JSON.stringify(next));
      } catch {
        // ignore storage quota
      }
      return next;
    });
  }, []);

  const openDocumentTab = useCallback(
    (tab: OpenDocumentTab) => {
      setTabs((prev) => [...prev, tab]);
      setActiveTabId(tab.id);
      setShowHub(false);
      recordRecent({ name: tab.title, kind: tab.kind, filePath: tab.filePath });
    },
    [recordRecent]
  );

  const handleCreateFromTemplate = useCallback(
    (templateId: string, kind: DocumentKind) => {
      const now = Date.now();
      const id = `doc-${kind}-${now}`;
      if (kind === 'word') {
        const tpl = createWordTemplate(templateId);
        openDocumentTab({
          id,
          kind: 'word',
          title: tpl.title,
          dirty: false,
          createdAt: now,
          updatedAt: now,
          wordData: tpl.data,
        });
      } else if (kind === 'excel') {
        const tpl = createExcelTemplate(templateId);
        openDocumentTab({
          id,
          kind: 'excel',
          title: tpl.title,
          dirty: false,
          createdAt: now,
          updatedAt: now,
          excelData: tpl.data,
        });
      } else {
        const tpl = createPptTemplate(templateId);
        openDocumentTab({
          id,
          kind: 'powerpoint',
          title: tpl.title,
          dirty: false,
          createdAt: now,
          updatedAt: now,
          pptData: tpl.data,
        });
      }
    },
    [openDocumentTab]
  );

  const handleQuickCreate = useCallback(
    (kind: DocumentKind) => {
      const defaultTpl =
        kind === 'word' ? 'word-proposal' : kind === 'excel' ? 'excel-budget' : 'ppt-business';
      handleCreateFromTemplate(defaultTpl, kind);
    },
    [handleCreateFromTemplate]
  );

  const openBinaryOfficeFile = useCallback(
    async (fileName: string, data: Uint8Array, filePath?: string) => {
      const kind = detectKindFromFilename(fileName);
      if (!kind) {
        notify('不支援的檔案格式，請開啟 .docx、.xlsx 或 .pptx 檔案');
        return;
      }

      try {
        const now = Date.now();
        const id = `doc-${kind}-${now}`;
        if (kind === 'word') {
          const wordData = await importDocxBuffer(data);
          openDocumentTab({
            id,
            kind: 'word',
            title: fileName,
            filePath,
            dirty: false,
            createdAt: now,
            updatedAt: now,
            wordData,
          });
          notify(`已開啟 Word 文件「${fileName}」（已保留排版與 OOXML 原始比對）`);
        } else if (kind === 'excel') {
          const excelData = await importXlsxBuffer(data);
          openDocumentTab({
            id,
            kind: 'excel',
            title: fileName,
            filePath,
            dirty: false,
            createdAt: now,
            updatedAt: now,
            excelData,
          });
          notify(`已開啟 Excel 活頁簿「${fileName}」（已載入 ${excelData.sheets.length} 個工作表與公式）`);
        } else {
          const pptData = await importPptxBuffer(data);
          openDocumentTab({
            id,
            kind: 'powerpoint',
            title: fileName,
            filePath,
            dirty: false,
            createdAt: now,
            updatedAt: now,
            pptData,
          });
          notify(`已開啟 PowerPoint 簡報「${fileName}」（共 ${pptData.slides.length} 張投影片）`);
        }
      } catch (err) {
        notify(`開啟檔案失敗：${err instanceof Error ? err.message : String(err)}`);
      }
    },
    [notify, openDocumentTab]
  );

  const handleOpenLocalFile = useCallback(
    async (extensions?: string[]) => {
      const picked = await pickAndReadOfficeFile(extensions);
      if (!picked) return;
      await openBinaryOfficeFile(picked.fileName, picked.data, picked.filePath);
    },
    [openBinaryOfficeFile]
  );

  const handleSaveActiveFile = useCallback(
    async (saveAs = false) => {
      if (!activeTab) return;
      try {
        let bytes: Uint8Array;
        let extension: 'docx' | 'xlsx' | 'pptx';

        if (activeTab.kind === 'word' && activeTab.wordData) {
          bytes = await exportWordToDocx(activeTab.wordData);
          extension = 'docx';
        } else if (activeTab.kind === 'excel' && activeTab.excelData) {
          bytes = await exportExcelToXlsx(activeTab.excelData);
          extension = 'xlsx';
        } else if (activeTab.kind === 'powerpoint' && activeTab.pptData) {
          bytes = await exportPptToPptx(activeTab.pptData);
          extension = 'pptx';
        } else {
          return;
        }

        const res = await saveBinaryFile({
          defaultName: activeTab.title,
          extension,
          data: bytes,
          existingPath: saveAs ? undefined : activeTab.filePath,
        });

        if (res.saved) {
          const updatedName = res.fileName || activeTab.title;
          setTabs((prev) =>
            prev.map((t) =>
              t.id === activeTab.id
                ? {
                    ...t,
                    title: updatedName,
                    filePath: res.filePath || t.filePath,
                    dirty: false,
                    updatedAt: Date.now(),
                  }
                : t
            )
          );
          recordRecent({
            name: updatedName,
            kind: activeTab.kind,
            filePath: res.filePath || activeTab.filePath,
          });
          notify(`已儲存標準 OOXML 檔案「${updatedName}」`);
        }
      } catch (err) {
        notify(`儲存失敗：${err instanceof Error ? err.message : String(err)}`);
      }
    },
    [activeTab, notify, recordRecent]
  );

  const handleExportPdf = useCallback(async () => {
    if (!activeTab) return;
    const pdfName = activeTab.title.replace(/\.(docx|xlsx|pptx)$/i, '') + '.pdf';
    const ok = await exportDocumentToPdf(pdfName);
    if (ok) notify(`已啟動 PDF 匯出 / 列印（${pdfName}）`);
  }, [activeTab, notify]);

  const handleCloseTab = (id: string) => {
    setTabs((prev) => {
      const remaining = prev.filter((t) => t.id !== id);
      if (activeTabId === id) {
        if (remaining.length > 0) {
          setActiveTabId(remaining[remaining.length - 1].id);
        } else {
          setActiveTabId(null);
          setShowHub(true);
        }
      }
      return remaining;
    });
  };

  // Global macOS & Windows shortcuts (⌘S, ⇧⌘S, ⌘O, ⌘P)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const mod = e.metaKey || e.ctrlKey;
      if (!mod) return;
      const key = e.key.toLowerCase();
      if (key === 's') {
        e.preventDefault();
        handleSaveActiveFile(e.shiftKey);
      } else if (key === 'o') {
        e.preventDefault();
        handleOpenLocalFile();
      } else if (key === 'p' && activeTab) {
        e.preventDefault();
        handleExportPdf();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleSaveActiveFile, handleOpenLocalFile, handleExportPdf, activeTab]);

  // Electron native macOS Menu bar & Finder open-file listener
  useEffect(() => {
    const offMenu = window.macOffice?.onMenuAction((action) => {
      if (action === 'new-word') handleCreateFromTemplate('word-blank', 'word');
      else if (action === 'new-excel') handleCreateFromTemplate('excel-blank', 'excel');
      else if (action === 'new-ppt') handleCreateFromTemplate('ppt-blank', 'powerpoint');
      else if (action === 'open-file') handleOpenLocalFile();
      else if (action === 'save-file') handleSaveActiveFile(false);
      else if (action === 'save-file-as') handleSaveActiveFile(true);
      else if (action === 'export-pdf') handleExportPdf();
      else if (action === 'go-hub') setShowHub(true);
    });
    const offExternal = window.macOffice?.onOpenExternalFile((file) => {
      const bytes = file.data instanceof Uint8Array ? file.data : new Uint8Array(file.data);
      openBinaryOfficeFile(file.fileName, bytes, file.filePath);
    });
    return () => {
      offMenu?.();
      offExternal?.();
    };
  }, [
    handleCreateFromTemplate,
    handleOpenLocalFile,
    handleSaveActiveFile,
    handleExportPdf,
    openBinaryOfficeFile,
  ]);

  // Drag & drop local .docx / .xlsx / .pptx onto the app window
  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setIsDraggingFile(false);
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    const buf = new Uint8Array(await file.arrayBuffer());
    await openBinaryOfficeFile(file.name, buf);
  };

  return (
    <div
      className="office-shell"
      data-theme={theme}
      data-app={activeApp}
      onDragOver={(e) => {
        e.preventDefault();
        setIsDraggingFile(true);
      }}
      onDragLeave={() => setIsDraggingFile(false)}
      onDrop={handleDrop}
    >
      <TitleBar
        activeApp={activeApp}
        tabs={tabs}
        activeTab={activeTab}
        theme={theme}
        onToggleTheme={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
        onGoHub={() => setShowHub(true)}
        onSelectTab={(id) => {
          setActiveTabId(id);
          setShowHub(false);
        }}
        onCloseTab={handleCloseTab}
        onQuickCreate={handleQuickCreate}
        onOpenFile={() => handleOpenLocalFile()}
        onSaveFile={handleSaveActiveFile}
        onExportPdf={handleExportPdf}
        onRenameActiveDoc={(newTitle) => {
          if (!activeTab) return;
          setTabs((prev) =>
            prev.map((t) => (t.id === activeTab.id ? { ...t, title: newTitle, dirty: true } : t))
          );
        }}
      />

      {showHub || !activeTab ? (
        <StartHub
          recentFiles={recentFiles}
          onCreateFromTemplate={handleCreateFromTemplate}
          onOpenLocalFile={handleOpenLocalFile}
        />
      ) : activeTab.kind === 'word' && activeTab.wordData ? (
        <WordEditor
          docId={activeTab.id}
          value={activeTab.wordData}
          onChange={(nextWord) => {
            setTabs((prev) =>
              prev.map((t) =>
                t.id === activeTab.id
                  ? { ...t, wordData: nextWord, dirty: true, updatedAt: Date.now() }
                  : t
              )
            );
          }}
          onNotify={notify}
        />
      ) : activeTab.kind === 'excel' && activeTab.excelData ? (
        <ExcelEditor
          docId={activeTab.id}
          value={activeTab.excelData}
          onChange={(nextExcel) => {
            setTabs((prev) =>
              prev.map((t) => {
                if (t.id !== activeTab.id) return t;
                const onlySheetSwitch = t.excelData?.sheets === nextExcel.sheets;
                return {
                  ...t,
                  excelData: nextExcel,
                  dirty: onlySheetSwitch ? t.dirty : true,
                  updatedAt: onlySheetSwitch ? t.updatedAt : Date.now(),
                };
              })
            );
          }}
          onNotify={notify}
        />
      ) : activeTab.kind === 'powerpoint' && activeTab.pptData ? (
        <PowerPointEditor
          docId={activeTab.id}
          value={activeTab.pptData}
          onChange={(nextPpt) => {
            setTabs((prev) =>
              prev.map((t) => {
                if (t.id !== activeTab.id) return t;
                const onlySlideSwitch =
                  t.pptData?.slides === nextPpt.slides &&
                  t.pptData?.aspect === nextPpt.aspect &&
                  t.pptData?.themeId === nextPpt.themeId;
                return {
                  ...t,
                  pptData: nextPpt,
                  dirty: onlySlideSwitch ? t.dirty : true,
                  updatedAt: onlySlideSwitch ? t.updatedAt : Date.now(),
                };
              })
            );
          }}
          onNotify={notify}
        />
      ) : null}

      {/* Drag & Drop File Overlay */}
      {isDraggingFile && (
        <div
          style={{
            position: 'fixed',
            inset: 0,
            zIndex: 950,
            background: 'rgba(24, 90, 189, 0.22)',
            backdropFilter: 'blur(4px)',
            border: '3px dashed #185abd',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            pointerEvents: 'none',
          }}
        >
          <div
            style={{
              background: '#ffffff',
              color: '#185abd',
              padding: '20px 32px',
              borderRadius: 12,
              fontWeight: 700,
              fontSize: 16,
              boxShadow: '0 10px 30px rgba(0,0,0,0.2)',
            }}
          >
            放開滑鼠即可開啟 .docx / .xlsx / .pptx 檔案
          </div>
        </div>
      )}

      {/* Toast Banner */}
      {toast && <div className="office-toast">{toast}</div>}
    </div>
  );
};

export default App;
