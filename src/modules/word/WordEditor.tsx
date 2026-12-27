import React, { useEffect, useMemo, useRef, useState } from 'react';
import { useEditor, EditorContent } from '@tiptap/react';
import { renderAsync } from 'docx-preview';
import {
  Bold,
  Italic,
  Underline,
  Strikethrough,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  List,
  ListOrdered,
  CheckSquare,
  Undo2,
  Redo2,
  Highlighter,
  Palette,
  Table2,
  Image as ImageIcon,
  Minus,
  Link2,
  Search,
  Sidebar,
  Ruler,
  Eye,
  Edit3,
  Subscript as SubIcon,
  Superscript as SupIcon,
  RemoveFormatting,
  Quote,
  FileText,
  X,
} from 'lucide-react';
import { WordDocumentState, WordPageSetup } from '../../types/office';
import { createWordExtensions } from './extensions';
import { exportWordToDocx } from './docxCodec';
import { ColorPicker } from '../../components/Shell/ColorPicker';
import { pickImageAsDataUrl } from '../../utils/fileBridge';

interface WordEditorProps {
  docId: string;
  value: WordDocumentState;
  onChange: (next: WordDocumentState) => void;
  onNotify: (msg: string) => void;
}

const FONT_FAMILIES = [
  { label: '蘋方-繁 (PingFang TC)', value: 'PingFang TC' },
  { label: '微軟正黑體', value: 'Microsoft JhengHei' },
  { label: '標楷體 (DFKai-SB)', value: 'DFKai-SB' },
  { label: '思源黑體 (Noto Sans TC)', value: 'Noto Sans TC' },
  { label: 'Calibri', value: 'Calibri' },
  { label: 'Times New Roman', value: 'Times New Roman' },
  { label: 'Arial', value: 'Arial' },
  { label: 'Georgia', value: 'Georgia' },
  { label: 'Helvetica Neue', value: 'Helvetica Neue' },
];

const FONT_SIZES = ['9pt', '10pt', '10.5pt', '11pt', '12pt', '14pt', '16pt', '18pt', '20pt', '24pt', '28pt', '36pt', '48pt'];

const LINE_HEIGHTS = [
  { label: '1.0 單行間距', value: '1.15' },
  { label: '1.15 標準', value: '1.3' },
  { label: '1.5 倍行高', value: '1.55' },
  { label: '2.0 雙倍行高', value: '2.0' },
  { label: '2.5 寬鬆', value: '2.5' },
];

const PAGE_MM: Record<WordPageSetup['size'], { w: number; h: number }> = {
  A4: { w: 210, h: 297 },
  Letter: { w: 215.9, h: 279.4 },
  B5: { w: 176, h: 250 },
};

const MM_TO_PX = 3.7795; // 96 DPI exact physical CSS mapping

export const WordEditor: React.FC<WordEditorProps> = ({
  docId,
  value,
  onChange,
  onNotify,
}) => {
  const [ribbonTab, setRibbonTab] = useState<'home' | 'insert' | 'layout' | 'view'>('home');
  const [zoom, setZoom] = useState(100);
  const [showRuler, setShowRuler] = useState(true);
  const [showNavPane, setShowNavPane] = useState(true);
  const [tablePickerOpen, setTablePickerOpen] = useState(false);
  const [tableHover, setTableHover] = useState({ r: 3, c: 3 });
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [ooxmlPreviewMode, setOoxmlPreviewMode] = useState(false);
  const previewContainerRef = useRef<HTMLDivElement>(null);

  const extensions = useMemo(() => createWordExtensions(), []);

  const editor = useEditor(
    {
      extensions,
      content: value.html,
      onUpdate: ({ editor: ed }) => {
        onChange({
          ...value,
          html: ed.getHTML(),
          rawDocxBuffer: null,
        });
      },
    },
    [docId]
  );

  // Sync external html change (e.g., Find & Replace)
  useEffect(() => {
    if (!editor) return;
    if (editor.getHTML() !== value.html) {
      editor.commands.setContent(value.html, false);
    }
  }, [docId]);

  // Render live OOXML fidelity verification preview via docx-preview
  useEffect(() => {
    if (!ooxmlPreviewMode || !previewContainerRef.current) return;
    let cancelled = false;
    const container = previewContainerRef.current;
    container.innerHTML = '<div style="padding:24px;color:#666;">正在編譯並渲染 OOXML (.docx) 精準預覽…</div>';

    (async () => {
      try {
        const buf = value.rawDocxBuffer || (await exportWordToDocx(value));
        if (cancelled) return;
        container.innerHTML = '';
        await renderAsync(buf, container, container, {
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true,
        });
      } catch (err) {
        if (!cancelled) {
          container.innerHTML = `<div style="padding:24px;color:#c00;">OOXML 預覽載入失敗：${String(err)}</div>`;
        }
      }
    })();

    return () => {
      cancelled = true;
      container.innerHTML = '';
    };
  }, [ooxmlPreviewMode, value]);

  // Extract headings for Navigation Pane
  const headings = useMemo(() => {
    const parser = new DOMParser();
    const dom = parser.parseFromString(value.html || '', 'text/html');
    const nodes = Array.from(dom.querySelectorAll('h1, h2, h3'));
    return nodes.map((el, i) => ({
      id: i,
      level: parseInt(el.tagName.slice(1), 10),
      text: (el.textContent || '').trim() || '(未命名標題)',
    }));
  }, [value.html]);

  // Word & character counts
  const stats = useMemo(() => {
    const text = editor?.getText() || '';
    const chars = text.replace(/\s/g, '').length;
    const words = text
      .trim()
      .split(/\s+/)
      .filter(Boolean).length;
    const pages = Math.max(1, Math.ceil((chars + 1) / 850));
    return { chars, words, pages };
  }, [value.html, editor]);

  const updatePageSetup = (patch: Partial<WordPageSetup>) => {
    onChange({
      ...value,
      pageSetup: { ...value.pageSetup, ...patch },
      rawDocxBuffer: null,
    });
  };

  const handleInsertImage = async () => {
    const dataUrl = await pickImageAsDataUrl();
    if (dataUrl && editor) {
      editor.chain().focus().setImage({ src: dataUrl }).run();
      onNotify('已插入圖片，匯出 .docx 時將完整內嵌');
    }
  };

  const handleInsertLink = () => {
    if (!editor) return;
    const url = window.prompt('請輸入超連結網址 (https://...):', 'https://');
    if (url) {
      editor.chain().focus().setLink({ href: url }).run();
    }
  };

  const handleReplaceAll = () => {
    if (!findQuery || !editor) return;
    const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const nextHtml = value.html.replace(new RegExp(escaped, 'g'), replaceQuery);
    editor.commands.setContent(nextHtml, true);
    onNotify(`已將「${findQuery}」取代為「${replaceQuery}」`);
  };

  const rawDims = PAGE_MM[value.pageSetup.size];
  const pageWidthMm = value.pageSetup.orientation === 'landscape' ? rawDims.h : rawDims.w;
  const pageHeightMm = value.pageSetup.orientation === 'landscape' ? rawDims.w : rawDims.h;
  const pageWidthPx = Math.round(pageWidthMm * MM_TO_PX);
  const pageHeightPx = Math.round(pageHeightMm * MM_TO_PX);

  const currentFont = editor?.getAttributes('textStyle').fontFamily || 'PingFang TC';
  const currentSize = editor?.getAttributes('textStyle').fontSize || '11pt';
  const currentColor = editor?.getAttributes('textStyle').color || '#111827';
  const currentHighlight = editor?.getAttributes('highlight').color || '#ffff00';

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: 1, overflow: 'hidden' }}>
      {/* ==================== WORD FLUENT RIBBON ==================== */}
      <div className="office-ribbon">
        <div className="ribbon-tabs">
          {(
            [
              ['home', '常用'],
              ['insert', '插入'],
              ['layout', '版面配置'],
              ['view', '檢視'],
            ] as const
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              className={`ribbon-tab ${ribbonTab === key ? 'active' : ''}`}
              onClick={() => setRibbonTab(key)}
            >
              {label}
            </button>
          ))}

          <div style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 6, paddingBottom: 3 }}>
            <button
              type="button"
              className={`ribbon-btn ${ooxmlPreviewMode ? 'active' : ''}`}
              onClick={() => setOoxmlPreviewMode((v) => !v)}
              title="直接編譯成真實 .docx 並以 OOXML 引擎檢視最終版面，確認零跑版"
              style={{ fontSize: 11.5 }}
            >
              {ooxmlPreviewMode ? <Edit3 size={14} /> : <Eye size={14} />}
              {ooxmlPreviewMode ? '返回編輯模式' : 'OOXML 精準比對預覽'}
            </button>
            <button
              type="button"
              className={`ribbon-btn ${findOpen ? 'active' : ''}`}
              onClick={() => setFindOpen((v) => !v)}
              title="尋找與取代"
            >
              <Search size={14} />
              尋找
            </button>
          </div>
        </div>

        {/* RIBBON BODY */}
        <div className="ribbon-body">
          {ribbonTab === 'home' && editor && (
            <>
              {/* Undo / Redo */}
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => editor.chain().focus().undo().run()}
                    title="復原 ⌘Z"
                  >
                    <Undo2 size={18} />
                    復原
                  </button>
                  <button
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => editor.chain().focus().redo().run()}
                    title="重做 ⇧⌘Z"
                  >
                    <Redo2 size={18} />
                    重做
                  </button>
                </div>
                <div className="ribbon-group-label">記錄</div>
              </div>

              {/* Font Group */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <select
                      className="ribbon-select"
                      style={{ width: 148 }}
                      value={currentFont}
                      onChange={(e) => editor.chain().focus().setFontFamily(e.target.value).run()}
                      title="字型"
                    >
                      {FONT_FAMILIES.map((f) => (
                        <option key={f.value} value={f.value}>
                          {f.label}
                        </option>
                      ))}
                    </select>
                    <select
                      className="ribbon-select"
                      style={{ width: 68 }}
                      value={currentSize}
                      onChange={(e) => editor.chain().focus().setFontSize(e.target.value).run()}
                      title="字型大小"
                    >
                      {FONT_SIZES.map((s) => (
                        <option key={s} value={s}>
                          {s.replace('pt', '')}
                        </option>
                      ))}
                    </select>
                    <button
                      type="button"
                      className="ribbon-btn"
                      onClick={() => editor.chain().focus().unsetAllMarks().run()}
                      title="清除所有格式"
                    >
                      <RemoveFormatting size={14} />
                    </button>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('bold') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleBold().run()}
                      title="粗體 ⌘B"
                    >
                      <Bold size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('italic') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleItalic().run()}
                      title="斜體 ⌘I"
                    >
                      <Italic size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('underline') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleUnderline().run()}
                      title="底線 ⌘U"
                    >
                      <Underline size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('strike') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleStrike().run()}
                      title="刪除線"
                    >
                      <Strikethrough size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('subscript') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleSubscript().run()}
                      title="下標"
                    >
                      <SubIcon size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('superscript') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleSuperscript().run()}
                      title="上標"
                    >
                      <SupIcon size={14} />
                    </button>
                    <ColorPicker
                      title="字型色彩"
                      value={currentColor}
                      icon={<Palette size={13} />}
                      onChange={(c) =>
                        c
                          ? editor.chain().focus().setColor(c).run()
                          : editor.chain().focus().unsetColor().run()
                      }
                    />
                    <ColorPicker
                      title="文字醒目提示色彩"
                      value={currentHighlight}
                      icon={<Highlighter size={13} />}
                      onChange={(c) =>
                        c
                          ? editor.chain().focus().setHighlight({ color: c }).run()
                          : editor.chain().focus().unsetHighlight().run()
                      }
                    />
                  </div>
                </div>
                <div className="ribbon-group-label">字型</div>
              </div>

              {/* Paragraph Group */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('bulletList') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleBulletList().run()}
                      title="項目符號"
                    >
                      <List size={15} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('orderedList') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleOrderedList().run()}
                      title="編號清單"
                    >
                      <ListOrdered size={15} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('taskList') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleTaskList().run()}
                      title="核取方塊清單"
                    >
                      <CheckSquare size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive('blockquote') ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().toggleBlockquote().run()}
                      title="引用區塊"
                    >
                      <Quote size={14} />
                    </button>
                    <select
                      className="ribbon-select"
                      style={{ width: 96 }}
                      defaultValue="1.55"
                      onChange={(e) => editor.chain().focus().setLineHeight(e.target.value).run()}
                      title="行距"
                    >
                      {LINE_HEIGHTS.map((lh) => (
                        <option key={lh.value} value={lh.value}>
                          {lh.label}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive({ textAlign: 'left' }) ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().setTextAlign('left').run()}
                      title="靠左對齊"
                    >
                      <AlignLeft size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive({ textAlign: 'center' }) ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().setTextAlign('center').run()}
                      title="置中對齊"
                    >
                      <AlignCenter size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive({ textAlign: 'right' }) ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().setTextAlign('right').run()}
                      title="靠右對齊"
                    >
                      <AlignRight size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${editor.isActive({ textAlign: 'justify' }) ? 'active' : ''}`}
                      onClick={() => editor.chain().focus().setTextAlign('justify').run()}
                      title="左右對齊"
                    >
                      <AlignJustify size={14} />
                    </button>
                  </div>
                </div>
                <div className="ribbon-group-label">段落</div>
              </div>

              {/* Styles Gallery (Authentic Office Word Styles) */}
              <div className="ribbon-group">
                <div className="ribbon-group-controls" style={{ gap: 5 }}>
                  {[
                    { label: '內文', sub: 'AaBbCc', active: editor.isActive('paragraph'), run: () => editor.chain().focus().setParagraph().run(), color: '#201f1e', size: 12 },
                    { label: '標題 1', sub: 'AaBb', active: editor.isActive('heading', { level: 1 }), run: () => editor.chain().focus().toggleHeading({ level: 1 }).run(), color: '#185abd', size: 15 },
                    { label: '標題 2', sub: 'AaBb', active: editor.isActive('heading', { level: 2 }), run: () => editor.chain().focus().toggleHeading({ level: 2 }).run(), color: '#1e3a8a', size: 13.5 },
                    { label: '標題 3', sub: 'AaBb', active: editor.isActive('heading', { level: 3 }), run: () => editor.chain().focus().toggleHeading({ level: 3 }).run(), color: '#374151', size: 12.5 },
                  ].map((st) => (
                    <button
                      key={st.label}
                      type="button"
                      onClick={st.run}
                      className={`ribbon-btn-lg ${st.active ? 'active' : ''}`}
                      style={{
                        border: '1px solid var(--border-subtle)',
                        background: st.active ? 'var(--accent-word-soft)' : 'var(--bg-surface)',
                        minWidth: 62,
                        height: 50,
                      }}
                    >
                      <span style={{ fontWeight: 700, fontSize: st.size, color: st.color }}>{st.sub}</span>
                      <span style={{ fontSize: 10.5 }}>{st.label}</span>
                    </button>
                  ))}
                </div>
                <div className="ribbon-group-label">樣式</div>
              </div>
            </>
          )}

          {ribbonTab === 'insert' && editor && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <div className="popover-anchor">
                    <button
                      type="button"
                      className="ribbon-btn-lg"
                      onClick={() => setTablePickerOpen((v) => !v)}
                    >
                      <Table2 size={20} color="#185abd" />
                      插入表格
                    </button>
                    {tablePickerOpen && (
                      <div className="office-popover" style={{ minWidth: 196 }}>
                        <div style={{ fontSize: 11.5, fontWeight: 600, marginBottom: 6 }}>
                          表格大小：{tableHover.r} 列 × {tableHover.c} 欄
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(6, 24px)', gap: 3 }}>
                          {Array.from({ length: 36 }).map((_, i) => {
                            const r = Math.floor(i / 6) + 1;
                            const c = (i % 6) + 1;
                            const lit = r <= tableHover.r && c <= tableHover.c;
                            return (
                              <div
                                key={i}
                                onMouseEnter={() => setTableHover({ r, c })}
                                onClick={() => {
                                  editor
                                    .chain()
                                    .focus()
                                    .insertTable({ rows: r, cols: c, withHeaderRow: true })
                                    .run();
                                  setTablePickerOpen(false);
                                }}
                                style={{
                                  width: 24,
                                  height: 20,
                                  border: `1px solid ${lit ? '#185abd' : '#c8c6c4'}`,
                                  background: lit ? '#dbeafe' : '#fff',
                                  cursor: 'pointer',
                                  borderRadius: 2,
                                }}
                              />
                            );
                          })}
                        </div>
                      </div>
                    )}
                  </div>

                  {editor.isActive('table') && (
                    <div className="ribbon-stack">
                      <div className="ribbon-row">
                        <button type="button" className="ribbon-btn" onClick={() => editor.chain().focus().addRowAfter().run()}>
                          + 新增列
                        </button>
                        <button type="button" className="ribbon-btn" onClick={() => editor.chain().focus().addColumnAfter().run()}>
                          + 新增欄
                        </button>
                      </div>
                      <div className="ribbon-row">
                        <button type="button" className="ribbon-btn" onClick={() => editor.chain().focus().deleteRow().run()}>
                          - 刪除此列
                        </button>
                        <button type="button" className="ribbon-btn" onClick={() => editor.chain().focus().deleteTable().run()}>
                          刪除表格
                        </button>
                      </div>
                    </div>
                  )}
                </div>
                <div className="ribbon-group-label">表格</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={handleInsertImage}>
                    <ImageIcon size={20} color="#185abd" />
                    圖片
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={handleInsertLink}>
                    <Link2 size={20} color="#185abd" />
                    超連結
                  </button>
                  <button
                    type="button"
                    className="ribbon-btn-lg"
                    onClick={() => editor.chain().focus().setHorizontalRule().run()}
                  >
                    <Minus size={20} />
                    分隔線
                  </button>
                </div>
                <div className="ribbon-group-label">圖例與連結</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <span style={{ fontSize: 11.5, color: 'var(--text-secondary)', width: 42 }}>頁首：</span>
                    <input
                      type="text"
                      className="ribbon-select"
                      style={{ width: 170 }}
                      placeholder="輸入頁首文字…"
                      value={value.pageSetup.headerText}
                      onChange={(e) => updatePageSetup({ headerText: e.target.value })}
                    />
                  </div>
                  <div className="ribbon-row">
                    <span style={{ fontSize: 11.5, color: 'var(--text-secondary)', width: 42 }}>頁尾：</span>
                    <input
                      type="text"
                      className="ribbon-select"
                      style={{ width: 170 }}
                      placeholder="輸入頁尾文字…"
                      value={value.pageSetup.footerText}
                      onChange={(e) => updatePageSetup({ footerText: e.target.value })}
                    />
                    <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, marginLeft: 4 }}>
                      <input
                        type="checkbox"
                        checked={value.pageSetup.showPageNumbers}
                        onChange={(e) => updatePageSetup({ showPageNumbers: e.target.checked })}
                      />
                      頁碼
                    </label>
                  </div>
                </div>
                <div className="ribbon-group-label">頁首及頁尾</div>
              </div>
            </>
          )}

          {ribbonTab === 'layout' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  {(
                    [
                      ['標準 (2.54cm)', { top: 25.4, right: 25.4, bottom: 25.4, left: 25.4 }],
                      ['窄 (1.27cm)', { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 }],
                      ['中等', { top: 25.4, right: 19.1, bottom: 25.4, left: 19.1 }],
                      ['寬邊界', { top: 25.4, right: 40, bottom: 25.4, left: 40 }],
                    ] as const
                  ).map(([label, m]) => (
                    <button
                      key={label}
                      type="button"
                      className={`ribbon-btn ${value.pageSetup.margins.left === m.left ? 'active' : ''}`}
                      onClick={() => updatePageSetup({ margins: { ...m } })}
                    >
                      {label}
                    </button>
                  ))}
                </div>
                <div className="ribbon-group-label">邊界</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${value.pageSetup.orientation === 'portrait' ? 'active' : ''}`}
                    onClick={() => updatePageSetup({ orientation: 'portrait' })}
                  >
                    <FileText size={18} />
                    直向
                  </button>
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${value.pageSetup.orientation === 'landscape' ? 'active' : ''}`}
                    onClick={() => updatePageSetup({ orientation: 'landscape' })}
                  >
                    <FileText size={18} style={{ transform: 'rotate(90deg)' }} />
                    橫向
                  </button>
                </div>
                <div className="ribbon-group-label">方向</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  {(['A4', 'Letter', 'B5'] as const).map((sz) => (
                    <button
                      key={sz}
                      type="button"
                      className={`ribbon-btn ${value.pageSetup.size === sz ? 'active' : ''}`}
                      onClick={() => updatePageSetup({ size: sz })}
                    >
                      {sz}
                    </button>
                  ))}
                </div>
                <div className="ribbon-group-label">紙張大小</div>
              </div>
            </>
          )}

          {ribbonTab === 'view' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${showNavPane ? 'active' : ''}`}
                    onClick={() => setShowNavPane((v) => !v)}
                  >
                    <Sidebar size={18} />
                    導覽窗格
                  </button>
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${showRuler ? 'active' : ''}`}
                    onClick={() => setShowRuler((v) => !v)}
                  >
                    <Ruler size={18} />
                    尺規
                  </button>
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${ooxmlPreviewMode ? 'active' : ''}`}
                    onClick={() => setOoxmlPreviewMode((v) => !v)}
                  >
                    <Eye size={18} />
                    OOXML 比對
                  </button>
                </div>
                <div className="ribbon-group-label">顯示</div>
              </div>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  {[75, 100, 125, 150].map((z) => (
                    <button
                      key={z}
                      type="button"
                      className={`ribbon-btn ${zoom === z ? 'active' : ''}`}
                      onClick={() => setZoom(z)}
                    >
                      {z}%
                    </button>
                  ))}
                </div>
                <div className="ribbon-group-label">顯示比例</div>
              </div>
            </>
          )}
        </div>
      </div>

      {/* Find & Replace Strip */}
      {findOpen && (
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            gap: 8,
            padding: '6px 14px',
            background: 'var(--bg-surface)',
            borderBottom: '1px solid var(--border-subtle)',
          }}
        >
          <Search size={14} color="var(--text-muted)" />
          <input
            type="text"
            className="ribbon-select"
            style={{ width: 180 }}
            placeholder="尋找文字…"
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
          />
          <input
            type="text"
            className="ribbon-select"
            style={{ width: 180 }}
            placeholder="取代為…"
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
          />
          <button type="button" className="ribbon-btn active" onClick={handleReplaceAll}>
            全部取代
          </button>
          <button
            type="button"
            className="ribbon-btn"
            style={{ marginLeft: 'auto' }}
            onClick={() => setFindOpen(false)}
          >
            <X size={14} />
          </button>
        </div>
      )}

      {/* ==================== WORD CANVAS WORKSPACE ==================== */}
      <div className="word-workspace">
        {/* Left Navigation Pane (Document Headings Outline) */}
        {showNavPane && !ooxmlPreviewMode && (
          <aside className="word-nav-pane">
            <div style={{ fontWeight: 700, fontSize: 12, marginBottom: 10, color: 'var(--text-secondary)' }}>
              導覽 — 文件大綱
            </div>
            {headings.length === 0 ? (
              <div style={{ fontSize: 11.5, color: 'var(--text-muted)', lineHeight: 1.5 }}>
                套用「標題 1 / 標題 2 / 標題 3」樣式後，文件結構大綱將自動顯示於此。
              </div>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                {headings.map((h) => (
                  <div
                    key={h.id}
                    style={{
                      paddingLeft: (h.level - 1) * 12 + 6,
                      paddingTop: 4,
                      paddingBottom: 4,
                      fontSize: h.level === 1 ? 12.5 : 12,
                      fontWeight: h.level === 1 ? 600 : 400,
                      color: 'var(--text-primary)',
                      borderRadius: 4,
                      overflow: 'hidden',
                      textOverflow: 'ellipsis',
                      whiteSpace: 'nowrap',
                    }}
                    title={h.text}
                  >
                    {h.text}
                  </div>
                ))}
              </div>
            )}
          </aside>
        )}

        {/* Main Page Viewport */}
        <div className="word-viewport">
          {ooxmlPreviewMode ? (
            <div key="ooxml-preview-pane" style={{ width: '100%', maxWidth: 960, paddingTop: 18 }}>
              <div
                style={{
                  background: '#e8f0fe',
                  color: '#185abd',
                  padding: '8px 14px',
                  borderRadius: 8,
                  marginBottom: 12,
                  fontSize: 12.5,
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                }}
              >
                <span>
                  <strong>OOXML 精準比對模式：</strong>目前顯示的是由實際 .docx 二進位檔渲染出的最終分頁效果。
                </span>
                <button
                  type="button"
                  className="ribbon-btn active"
                  onClick={() => setOoxmlPreviewMode(false)}
                >
                  返回編輯
                </button>
              </div>
              <div ref={previewContainerRef} />
            </div>
          ) : (
            <div key="word-edit-pane" style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', width: '100%' }}>
              {/* Authentic cm Ruler */}
              {showRuler && (
                <div
                  className="word-ruler"
                  style={{ width: Math.round((pageWidthPx * zoom) / 100) }}
                >
                  <div
                    style={{
                      width: Math.round((value.pageSetup.margins.left * MM_TO_PX * zoom) / 100),
                      height: '100%',
                      background: 'rgba(24, 90, 189, 0.12)',
                      borderRight: '2px solid #185abd',
                    }}
                  />
                  <div
                    style={{
                      flex: 1,
                      display: 'flex',
                      justifyContent: 'space-between',
                      padding: '0 6px 2px',
                      fontSize: 9.5,
                      color: 'var(--text-muted)',
                    }}
                  >
                    {Array.from({ length: Math.floor(pageWidthMm / 10) - 4 }).map((_, idx) => (
                      <span key={idx}>{idx + 1}</span>
                    ))}
                  </div>
                  <div
                    style={{
                      width: Math.round((value.pageSetup.margins.right * MM_TO_PX * zoom) / 100),
                      height: '100%',
                      background: 'rgba(24, 90, 189, 0.12)',
                      borderLeft: '2px solid #185abd',
                    }}
                  />
                </div>
              )}

              {/* Exact Physical Paper Sheet */}
              <div
                className="word-page-sheet"
                style={{
                  width: pageWidthPx,
                  minHeight: pageHeightPx,
                  paddingTop: Math.round(value.pageSetup.margins.top * MM_TO_PX),
                  paddingRight: Math.round(value.pageSetup.margins.right * MM_TO_PX),
                  paddingBottom: Math.round(value.pageSetup.margins.bottom * MM_TO_PX),
                  paddingLeft: Math.round(value.pageSetup.margins.left * MM_TO_PX),
                  transform: `scale(${zoom / 100})`,
                  marginBottom: zoom > 100 ? `${(zoom - 100) * 6}px` : 24,
                }}
              >
                {value.pageSetup.headerText && (
                  <div className="word-page-header">
                    <span />
                    <span>{value.pageSetup.headerText}</span>
                  </div>
                )}

                <div className="word-editor-content">
                  <EditorContent editor={editor} />
                </div>

                {(value.pageSetup.footerText || value.pageSetup.showPageNumbers) && (
                  <div className="word-page-footer">
                    <span>{value.pageSetup.footerText}</span>
                    {value.pageSetup.showPageNumbers && <span>第 1 頁 / 共 {stats.pages} 頁</span>}
                  </div>
                )}
              </div>
            </div>
          )}
        </div>
      </div>

      {/* ==================== WORD STATUS BAR ==================== */}
      <footer className="office-statusbar">
        <div className="statusbar-left">
          <span>第 1 頁，共 {stats.pages} 頁</span>
          <span>{stats.chars} 字元 ({stats.words} 字詞)</span>
          <span>
            {value.pageSetup.size} ({value.pageSetup.orientation === 'portrait' ? '直向' : '橫向'})
          </span>
          <span>中文 (繁體，台灣)</span>
        </div>
        <div className="statusbar-right">
          <span>整頁模式</span>
          <input
            type="range"
            min={60}
            max={175}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            className="zoom-slider"
          />
          <span style={{ minWidth: 38, textAlign: 'right' }}>{zoom}%</span>
        </div>
      </footer>
    </div>
  );
};
