import React, { useState } from 'react';
import {
  Home,
  FilePlus2,
  FolderOpen,
  Clock,
  FileText,
  Table2,
  Presentation,
  Sparkles,
  CheckCircle2,
} from 'lucide-react';
import { DocumentKind, RecentFileEntry } from '../../types/office';

export interface HubTemplateItem {
  id: string;
  kind: DocumentKind;
  name: string;
  subtitle: string;
  accent: string;
  bgTint: string;
  badge: string;
}

export const HUB_TEMPLATES: HubTemplateItem[] = [
  {
    id: 'word-blank',
    kind: 'word',
    name: '空白文件',
    subtitle: '標準 A4 版面，完整 .docx 相容',
    accent: '#185abd',
    bgTint: '#f0f6ff',
    badge: 'DOCX',
  },
  {
    id: 'word-proposal',
    kind: 'word',
    name: '商業企劃書',
    subtitle: '含標題階層、重點表格與執行摘要',
    accent: '#185abd',
    bgTint: '#e8f0fe',
    badge: '企劃',
  },
  {
    id: 'word-resume',
    kind: 'word',
    name: '專業履歷表',
    subtitle: '現代簡潔雙欄經歷與技能表格',
    accent: '#2563eb',
    bgTint: '#eff6ff',
    badge: '履歷',
  },
  {
    id: 'word-minutes',
    kind: 'word',
    name: '專案會議紀錄',
    subtitle: '議題決議、待辦事項與負責人清單',
    accent: '#1d4ed8',
    bgTint: '#eef2ff',
    badge: '會議',
  },
  {
    id: 'excel-blank',
    kind: 'excel',
    name: '空白活頁簿',
    subtitle: '支援 380+ Excel 公式與 .xlsx 讀寫',
    accent: '#107c41',
    bgTint: '#edf8f1',
    badge: 'XLSX',
  },
  {
    id: 'excel-budget',
    kind: 'excel',
    name: '月度財務預算表',
    subtitle: '自動 SUM / IF / 達成率公式與條件標色',
    accent: '#107c41',
    bgTint: '#e6f4ea',
    badge: '財務',
  },
  {
    id: 'excel-sales',
    kind: 'excel',
    name: '銷售業績儀表板',
    subtitle: '多區業績統計公式搭配即時連動圖表',
    accent: '#0f766e',
    bgTint: '#e6f7f5',
    badge: '報表',
  },
  {
    id: 'ppt-blank',
    kind: 'powerpoint',
    name: '空白簡報 (16:9)',
    subtitle: '精準座標引擎，匯出 .pptx 不跑版',
    accent: '#c43e1c',
    bgTint: '#fdf0ec',
    badge: 'PPTX',
  },
  {
    id: 'ppt-business',
    kind: 'powerpoint',
    name: '年度商業策略簡報',
    subtitle: '3 頁完整佈局：封面、數據圖表、時程表',
    accent: '#c43e1c',
    bgTint: '#fce8e3',
    badge: '商業',
  },
  {
    id: 'ppt-product',
    kind: 'powerpoint',
    name: '新品發表會簡報',
    subtitle: '高對比深色現代風格與亮點卡片',
    accent: '#9a3412',
    bgTint: '#fff3eb',
    badge: '發表',
  },
];

interface StartHubProps {
  recentFiles: RecentFileEntry[];
  onCreateFromTemplate: (templateId: string, kind: DocumentKind) => void;
  onOpenLocalFile: (extensions?: string[]) => void;
}

export const StartHub: React.FC<StartHubProps> = ({
  recentFiles,
  onCreateFromTemplate,
  onOpenLocalFile,
}) => {
  const [filterKind, setFilterKind] = useState<'all' | DocumentKind>('all');

  const filteredTemplates =
    filterKind === 'all'
      ? HUB_TEMPLATES
      : HUB_TEMPLATES.filter((t) => t.kind === filterKind);

  return (
    <div className="hub-container">
      {/* Left Sidebar (Microsoft Office for Mac Gallery Sidebar) */}
      <aside className="hub-sidebar">
        <div className="hub-brand">
          <div className="hub-brand-icon">M</div>
          <div>
            <div style={{ fontWeight: 700, fontSize: 14 }}>MacOffice Studio</div>
            <div style={{ fontSize: 11, color: 'var(--text-muted)' }}>macOS 全能辦公套裝</div>
          </div>
        </div>

        <button
          type="button"
          className={`hub-nav-btn ${filterKind === 'all' ? 'active' : ''}`}
          onClick={() => setFilterKind('all')}
        >
          <Home size={16} />
          首頁總覽
        </button>
        <button
          type="button"
          className={`hub-nav-btn ${filterKind === 'word' ? 'active' : ''}`}
          onClick={() => setFilterKind('word')}
        >
          <FileText size={16} color="#185abd" />
          Word 文件 (.docx)
        </button>
        <button
          type="button"
          className={`hub-nav-btn ${filterKind === 'excel' ? 'active' : ''}`}
          onClick={() => setFilterKind('excel')}
        >
          <Table2 size={16} color="#107c41" />
          Excel 試算表 (.xlsx)
        </button>
        <button
          type="button"
          className={`hub-nav-btn ${filterKind === 'powerpoint' ? 'active' : ''}`}
          onClick={() => setFilterKind('powerpoint')}
        >
          <Presentation size={16} color="#c43e1c" />
          PowerPoint 簡報 (.pptx)
        </button>

        <div style={{ height: 1, background: 'var(--border-subtle)', margin: '8px 0' }} />

        <button
          type="button"
          className="hub-nav-btn"
          onClick={() => onOpenLocalFile(['docx', 'xlsx', 'pptx'])}
        >
          <FolderOpen size={16} />
          開啟本機檔案…
        </button>

        <div
          style={{
            marginTop: 'auto',
            padding: 12,
            borderRadius: 9,
            background: 'var(--bg-surface-alt)',
            border: '1px solid var(--border-subtle)',
            fontSize: 11.5,
            lineHeight: 1.55,
            color: 'var(--text-secondary)',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, marginBottom: 4, color: 'var(--text-primary)' }}>
            <CheckCircle2 size={14} color="#107c41" />
            OOXML 高保真格式引擎
          </div>
          完整讀寫 Word .docx、Excel .xlsx 與 PowerPoint .pptx，保留字型、邊框、公式、合併儲存格、圖表與精準版面配置。
        </div>
      </aside>

      {/* Main Gallery Area */}
      <main className="hub-main">
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: 12,
            marginBottom: 20,
          }}
        >
          <div>
            <h1 style={{ margin: 0, fontSize: 22, fontWeight: 700 }}>
              歡迎使用 MacOffice Studio
            </h1>
            <p style={{ margin: '4px 0 0', color: 'var(--text-secondary)', fontSize: 13 }}>
              熟悉的 Microsoft Office for Mac 操作介面，無縫開啟、編輯與匯出所有 Office 文件。
            </p>
          </div>
          <button
            type="button"
            onClick={() => onOpenLocalFile(['docx', 'xlsx', 'pptx'])}
            style={{
              display: 'inline-flex',
              alignItems: 'center',
              gap: 8,
              background: '#185abd',
              color: '#fff',
              border: 'none',
              borderRadius: 8,
              padding: '9px 16px',
              fontWeight: 600,
              fontSize: 13,
              cursor: 'pointer',
            }}
          >
            <FolderOpen size={16} />
            開啟 .docx / .xlsx / .pptx
          </button>
        </div>

        {/* 3 Hero App Launchers */}
        <div className="hub-hero-grid">
          <button
            type="button"
            className="hub-app-card word"
            onClick={() => onCreateFromTemplate('word-blank', 'word')}
          >
            <div className="hub-app-badge word">W</div>
            <div>
              <div style={{ fontWeight: 700, fontSize: 15 }}>新增 Word 文件</div>
              <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginTop: 3 }}>
                A4 精準頁面排版、尺規、表格、.docx 讀寫與原始比對預覽
              </div>
            </div>
          </button>

          <button
            type="button"
            className="hub-app-card excel"
            onClick={() => onCreateFromTemplate('excel-blank', 'excel')}
          >
            <div className="hub-app-badge excel">X</div>
            <div>
              <div style={{ fontWeight: 700, fontSize: 15 }}>新增 Excel 活頁簿</div>
              <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginTop: 3 }}>
                380+ 公式引擎、跨欄置中、凍結窗格、圖表與 .xlsx 樣式保留
              </div>
            </div>
          </button>

          <button
            type="button"
            className="hub-app-card powerpoint"
            onClick={() => onCreateFromTemplate('ppt-blank', 'powerpoint')}
          >
            <div className="hub-app-badge powerpoint">P</div>
            <div>
              <div style={{ fontWeight: 700, fontSize: 15 }}>新增 PowerPoint 簡報</div>
              <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginTop: 3 }}>
                16:9 / 4:3 精準座標畫布、圖表、轉場放映與 .pptx 讀寫
              </div>
            </div>
          </button>
        </div>

        {/* Built-in Templates */}
        <h2 className="hub-section-title">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}>
            <Sparkles size={16} color="#185abd" />
            精選專業範本
          </span>
          <span style={{ fontSize: 12, fontWeight: 400, color: 'var(--text-muted)' }}>
            點擊立即建立並套用完整排版
          </span>
        </h2>

        <div className="hub-template-grid">
          {filteredTemplates.map((tpl) => (
            <button
              key={tpl.id}
              type="button"
              className="hub-template-card"
              onClick={() => onCreateFromTemplate(tpl.id, tpl.kind)}
            >
              <div className="hub-template-thumb" style={{ background: tpl.bgTint }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span
                    style={{
                      fontSize: 10,
                      fontWeight: 700,
                      color: '#fff',
                      background: tpl.accent,
                      padding: '2px 7px',
                      borderRadius: 4,
                    }}
                  >
                    {tpl.badge}
                  </span>
                  <FilePlus2 size={15} color={tpl.accent} />
                </div>
                {/* Stylized miniature preview lines */}
                <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <div style={{ height: 7, width: '72%', borderRadius: 3, background: tpl.accent, opacity: 0.78 }} />
                  <div style={{ height: 5, width: '92%', borderRadius: 3, background: tpl.accent, opacity: 0.25 }} />
                  <div style={{ height: 5, width: '60%', borderRadius: 3, background: tpl.accent, opacity: 0.2 }} />
                </div>
              </div>
              <div className="hub-template-meta">
                <div style={{ fontWeight: 700, fontSize: 13 }}>{tpl.name}</div>
                <div style={{ fontSize: 11.5, color: 'var(--text-secondary)', marginTop: 3 }}>
                  {tpl.subtitle}
                </div>
              </div>
            </button>
          ))}
        </div>

        {/* Recent Files */}
        <h2 className="hub-section-title">
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 7 }}>
            <Clock size={16} color="var(--text-secondary)" />
            最近開啟與建立的檔案
          </span>
        </h2>

        {recentFiles.length === 0 ? (
          <div
            style={{
              padding: '22px 24px',
              borderRadius: 10,
              border: '1px dashed var(--border-strong)',
              color: 'var(--text-muted)',
              fontSize: 13,
              background: 'var(--bg-surface)',
            }}
          >
            尚無最近檔案紀錄。您可以從上方範本建立新檔案，或點擊「開啟本機檔案」直接編輯現有的 Microsoft Word / Excel / PowerPoint 檔案。
          </div>
        ) : (
          <div
            style={{
              background: 'var(--bg-surface)',
              border: '1px solid var(--border-subtle)',
              borderRadius: 10,
              overflow: 'hidden',
            }}
          >
            {recentFiles.map((item, idx) => (
              <div
                key={item.id}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  padding: '10px 16px',
                  borderBottom: idx < recentFiles.length - 1 ? '1px solid var(--border-subtle)' : 'none',
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                  <span className={`doc-tab-badge ${item.kind}`}>
                    {item.kind === 'word' ? 'W' : item.kind === 'excel' ? 'X' : 'P'}
                  </span>
                  <div>
                    <div style={{ fontWeight: 600, fontSize: 13 }}>{item.name}</div>
                    <div style={{ fontSize: 11, color: 'var(--text-muted)' }}>
                      {item.filePath || '工作區文件'}
                    </div>
                  </div>
                </div>
                <span style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>
                  {new Date(item.updatedAt).toLocaleString('zh-TW')}
                </span>
              </div>
            ))}
          </div>
        )}
      </main>
    </div>
  );
};
