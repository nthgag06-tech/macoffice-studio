import React from 'react';
import {
  Save,
  FolderOpen,
  FileDown,
  Home,
  Sun,
  Moon,
  X,
  Plus,
} from 'lucide-react';
import { DocumentKind, OfficeAppType, OpenDocumentTab, ThemeMode } from '../../types/office';
import { isMacPlatform, isRunningInElectron } from '../../utils/fileBridge';

interface TitleBarProps {
  activeApp: OfficeAppType;
  tabs: OpenDocumentTab[];
  activeTab: OpenDocumentTab | null;
  theme: ThemeMode;
  onToggleTheme: () => void;
  onGoHub: () => void;
  onSelectTab: (id: string) => void;
  onCloseTab: (id: string) => void;
  onQuickCreate: (kind: DocumentKind) => void;
  onOpenFile: () => void;
  onSaveFile: (saveAs?: boolean) => void;
  onExportPdf: () => void;
  onRenameActiveDoc: (newTitle: string) => void;
}

const KIND_LETTER: Record<DocumentKind, string> = {
  word: 'W',
  excel: 'X',
  powerpoint: 'P',
};

export const TitleBar: React.FC<TitleBarProps> = ({
  activeApp,
  tabs,
  activeTab,
  theme,
  onToggleTheme,
  onGoHub,
  onSelectTab,
  onCloseTab,
  onQuickCreate,
  onOpenFile,
  onSaveFile,
  onExportPdf,
  onRenameActiveDoc,
}) => {
  const nativeMacInset = isRunningInElectron() && isMacPlatform();

  return (
    <>
      <header className={`mac-titlebar ${nativeMacInset ? 'native-mac-inset' : ''}`}>
        {/* Left: macOS Traffic Lights + Quick Access Toolbar */}
        <div className="mac-titlebar-left">
          {!nativeMacInset && (
            <div className="mac-traffic-lights" title="macOS 視窗控制列">
              <span className="traffic-dot red" />
              <span className="traffic-dot yellow" />
              <span className="traffic-dot green" />
            </div>
          )}

          <button
            type="button"
            className={`qat-btn ${activeApp === 'hub' ? 'active' : ''}`}
            onClick={onGoHub}
            title="首頁與範本庫"
          >
            <Home size={15} />
          </button>

          <span className="qat-divider" />

          <button
            type="button"
            className="qat-btn"
            onClick={onOpenFile}
            title="開啟本機檔案 (.docx / .xlsx / .pptx)  ⌘O"
          >
            <FolderOpen size={15} />
            <span>開啟</span>
          </button>

          {activeTab && (
            <>
              <button
                type="button"
                className="qat-btn"
                onClick={() => onSaveFile(false)}
                title="儲存檔案  ⌘S"
              >
                <Save size={15} />
                <span>儲存</span>
              </button>
              <button
                type="button"
                className="qat-btn"
                onClick={() => onSaveFile(true)}
                title="另存新檔 (.docx / .xlsx / .pptx)  ⇧⌘S"
              >
                <span>另存</span>
              </button>
              <button
                type="button"
                className="qat-btn"
                onClick={onExportPdf}
                title="匯出 PDF / 列印  ⌘P"
              >
                <FileDown size={15} />
                <span>PDF</span>
              </button>
            </>
          )}
        </div>

        {/* Center: Document Title (editable inline like Office for Mac) */}
        <div className="mac-titlebar-center">
          {activeTab ? (
            <>
              <input
                type="text"
                className="title-doc-input"
                value={activeTab.title}
                onChange={(e) => onRenameActiveDoc(e.target.value)}
                title="點擊即可重新命名檔案"
              />
              {activeTab.dirty && <span className="dirty-badge">未儲存</span>}
            </>
          ) : (
            <span style={{ fontWeight: 600, fontSize: 13, letterSpacing: 0.3 }}>
              MacOffice Studio — 專為 macOS 打造的 Word / Excel / PowerPoint 套裝
            </span>
          )}
        </div>

        {/* Right: Quick App Switcher + Theme */}
        <div className="mac-titlebar-right">
          <div className="app-switcher-pill">
            <button
              type="button"
              className={`app-pill-btn ${activeApp === 'word' ? 'active' : ''}`}
              onClick={() => {
                const existing = tabs.find((t) => t.kind === 'word');
                if (existing) onSelectTab(existing.id);
                else onQuickCreate('word');
              }}
              title="切換或新增 Word 文件"
            >
              Word
            </button>
            <button
              type="button"
              className={`app-pill-btn ${activeApp === 'excel' ? 'active' : ''}`}
              onClick={() => {
                const existing = tabs.find((t) => t.kind === 'excel');
                if (existing) onSelectTab(existing.id);
                else onQuickCreate('excel');
              }}
              title="切換或新增 Excel 活頁簿"
            >
              Excel
            </button>
            <button
              type="button"
              className={`app-pill-btn ${activeApp === 'powerpoint' ? 'active' : ''}`}
              onClick={() => {
                const existing = tabs.find((t) => t.kind === 'powerpoint');
                if (existing) onSelectTab(existing.id);
                else onQuickCreate('powerpoint');
              }}
              title="切換或新增 PowerPoint 簡報"
            >
              PowerPoint
            </button>
          </div>

          <button
            type="button"
            className="qat-btn"
            onClick={onToggleTheme}
            title={theme === 'light' ? '切換深色外觀 (macOS Dark Mode)' : '切換淺色外觀'}
          >
            {theme === 'light' ? <Moon size={15} /> : <Sun size={15} />}
          </button>
        </div>
      </header>

      {/* Multi-Document Tabs Bar (shown whenever at least 1 document is open) */}
      {tabs.length > 0 && (
        <div className="doc-tabs-bar">
          {tabs.map((tab) => {
            const isActive = activeTab?.id === tab.id && activeApp !== 'hub';
            return (
              <div
                key={tab.id}
                className={`doc-tab ${isActive ? 'active' : ''}`}
                onClick={() => onSelectTab(tab.id)}
              >
                <span className={`doc-tab-badge ${tab.kind}`}>{KIND_LETTER[tab.kind]}</span>
                <span className="doc-tab-title">
                  {tab.title}
                  {tab.dirty ? ' •' : ''}
                </span>
                <button
                  type="button"
                  className="doc-tab-close"
                  onClick={(e) => {
                    e.stopPropagation();
                    onCloseTab(tab.id);
                  }}
                  title="關閉分頁"
                >
                  <X size={12} />
                </button>
              </div>
            );
          })}
          <button
            type="button"
            className="ribbon-btn"
            style={{ height: 22, padding: '0 6px', marginBottom: 2, fontSize: 11 }}
            onClick={onGoHub}
            title="新增文件或選擇範本"
          >
            <Plus size={13} />
            新增
          </button>
        </div>
      )}
    </>
  );
};
