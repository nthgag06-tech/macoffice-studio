import React, { useEffect, useMemo, useState } from 'react';
import {
  Plus,
  Copy,
  Trash2,
  Type,
  Square,
  Circle,
  Triangle,
  ArrowRight,
  Star,
  Minus,
  Image as ImageIcon,
  Table2,
  BarChart3,
  Play,
  Bold,
  Italic,
  Underline,
  AlignLeft,
  AlignCenter,
  AlignRight,
  List,
  Layers,
  Undo2,
  Redo2,
  ChevronLeft,
  ChevronRight,
  X,
  StickyNote,
  Sparkles,
  Palette,
  PaintBucket,
} from 'lucide-react';
import {
  PptPresentationData,
  PptSlide,
  ShapeKind,
  SlideElement,
  SlideTransition,
} from '../../types/office';
import {
  PPT_THEMES,
  createSlideFromLayout,
  getSlideDimensions,
  getThemeById,
} from './pptModel';
import { SlideRenderer } from './SlideRenderer';
import { ColorPicker } from '../../components/Shell/ColorPicker';
import { pickImageAsDataUrl } from '../../utils/fileBridge';

interface PowerPointEditorProps {
  docId: string;
  value: PptPresentationData;
  onChange: (next: PptPresentationData) => void;
  onNotify: (msg: string) => void;
}

const PPT_FONTS = ['PingFang TC', 'Microsoft JhengHei', 'Noto Sans TC', 'Helvetica Neue', 'Arial', 'Georgia'];
const PPT_SIZES = [12, 14, 16, 18, 20, 24, 28, 32, 36, 42, 48, 60];

export const PowerPointEditor: React.FC<PowerPointEditorProps> = ({
  docId,
  value,
  onChange,
  onNotify,
}) => {
  const [ribbonTab, setRibbonTab] = useState<'home' | 'insert' | 'design' | 'transitions' | 'slideshow'>('home');
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [editingTextId, setEditingTextId] = useState<string | null>(null);
  const [zoom, setZoom] = useState(85);
  const [showNotes, setShowNotes] = useState(true);
  const [layoutMenuOpen, setLayoutMenuOpen] = useState(false);
  const [snapGuides, setSnapGuides] = useState({ vCenter: false, hCenter: false });
  const [history, setHistory] = useState<PptPresentationData[]>([]);
  const [future, setFuture] = useState<PptPresentationData[]>([]);

  // Slideshow Fullscreen state
  const [presentingIndex, setPresentingIndex] = useState<number | null>(null);
  const [laserOn, setLaserOn] = useState(false);
  const [laserPos, setLaserPos] = useState({ x: 0, y: 0 });
  const [viewportSize, setViewportSize] = useState({
    w: typeof window !== 'undefined' ? window.innerWidth : 1280,
    h: typeof window !== 'undefined' ? window.innerHeight : 800,
  });

  useEffect(() => {
    const onResize = () => setViewportSize({ w: window.innerWidth, h: window.innerHeight });
    window.addEventListener('resize', onResize);
    return () => window.removeEventListener('resize', onResize);
  }, []);

  useEffect(() => {
    setSelectedId(null);
    setEditingTextId(null);
    setHistory([]);
    setFuture([]);
    setPresentingIndex(null);
  }, [docId]);

  const activeSlideIndex = useMemo(
    () => Math.max(0, value.slides.findIndex((s) => s.id === value.activeSlideId)),
    [value]
  );
  const activeSlide = value.slides[activeSlideIndex] || value.slides[0];
  const selectedEl = useMemo(
    () => activeSlide?.elements.find((e) => e.id === selectedId) || null,
    [activeSlide, selectedId]
  );

  const dims = getSlideDimensions(value.aspect);
  const stageScale = zoom / 100;

  const pushChange = (next: PptPresentationData) => {
    setHistory((h) => [...h.slice(-29), value]);
    setFuture([]);
    onChange(next);
  };

  const updateActiveSlide = (updater: (slide: PptSlide) => PptSlide) => {
    pushChange({
      ...value,
      slides: value.slides.map((s) => (s.id === activeSlide.id ? updater(s) : s)),
    });
  };

  const updateElement = (id: string, patch: Partial<SlideElement>, recordHistory = true) => {
    const next: PptPresentationData = {
      ...value,
      slides: value.slides.map((s) =>
        s.id === activeSlide.id
          ? {
              ...s,
              elements: s.elements.map((el) => (el.id === id ? ({ ...el, ...patch } as SlideElement) : el)),
            }
          : s
      ),
    };
    if (recordHistory) pushChange(next);
    else onChange(next);
  };

  const handleUndo = () => {
    if (history.length === 0) return;
    const prev = history[history.length - 1];
    setHistory((h) => h.slice(0, -1));
    setFuture((f) => [value, ...f.slice(0, 29)]);
    onChange(prev);
  };

  const handleRedo = () => {
    if (future.length === 0) return;
    const next = future[0];
    setFuture((f) => f.slice(1));
    setHistory((h) => [...h, value]);
    onChange(next);
  };

  // Delete selected element with Backspace/Delete
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (presentingIndex !== null) {
        if (e.key === 'Escape') setPresentingIndex(null);
        else if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'Enter') {
          e.preventDefault();
          setPresentingIndex((idx) =>
            idx !== null && idx < value.slides.length - 1 ? idx + 1 : idx
          );
        } else if (e.key === 'ArrowLeft') {
          e.preventDefault();
          setPresentingIndex((idx) => (idx !== null && idx > 0 ? idx - 1 : idx));
        }
        return;
      }

      if (editingTextId) return;
      const tag = (e.target as HTMLElement)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;

      if ((e.key === 'Delete' || e.key === 'Backspace') && selectedId) {
        e.preventDefault();
        updateActiveSlide((s) => ({
          ...s,
          elements: s.elements.filter((el) => el.id !== selectedId),
        }));
        setSelectedId(null);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [presentingIndex, editingTextId, selectedId, value]);

  // Drag element on stage with smart center snap guides
  const handleDragStart = (e: React.MouseEvent, el: SlideElement) => {
    const startX = e.clientX;
    const startY = e.clientY;
    const origX = el.x;
    const origY = el.y;

    const onMove = (ev: MouseEvent) => {
      let nx = Math.round(origX + (ev.clientX - startX) / stageScale);
      let ny = Math.round(origY + (ev.clientY - startY) / stageScale);

      const centerX = nx + el.w / 2;
      const centerY = ny + el.h / 2;
      let vSnap = false;
      let hSnap = false;
      if (Math.abs(centerX - dims.widthPx / 2) < 8) {
        nx = Math.round(dims.widthPx / 2 - el.w / 2);
        vSnap = true;
      }
      if (Math.abs(centerY - dims.heightPx / 2) < 8) {
        ny = Math.round(dims.heightPx / 2 - el.h / 2);
        hSnap = true;
      }
      setSnapGuides({ vCenter: vSnap, hCenter: hSnap });
      updateElement(el.id, { x: nx, y: ny }, false);
    };

    const onUp = () => {
      setSnapGuides({ vCenter: false, hCenter: false });
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Resize element on stage (8 handles)
  const handleResizeStart = (e: React.MouseEvent, el: SlideElement, handle: string) => {
    const startX = e.clientX;
    const startY = e.clientY;
    const { x, y, w, h } = el;

    const onMove = (ev: MouseEvent) => {
      const dx = (ev.clientX - startX) / stageScale;
      const dy = (ev.clientY - startY) / stageScale;
      let nx = x;
      let ny = y;
      let nw = w;
      let nh = h;

      if (handle.includes('e')) nw = Math.max(30, Math.round(w + dx));
      if (handle.includes('s')) nh = Math.max(20, Math.round(h + dy));
      if (handle.includes('w')) {
        nw = Math.max(30, Math.round(w - dx));
        nx = Math.round(x + (w - nw));
      }
      if (handle.includes('n')) {
        nh = Math.max(20, Math.round(h - dy));
        ny = Math.round(y + (h - nh));
      }
      updateElement(el.id, { x: nx, y: ny, w: nw, h: nh }, false);
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const handleAddSlide = (layout: 'title' | 'titleContent' | 'twoCol' | 'blank') => {
    const theme = getThemeById(value.themeId);
    const ns = createSlideFromLayout(layout, theme);
    const insertAt = activeSlideIndex + 1;
    const nextSlides = [...value.slides];
    nextSlides.splice(insertAt, 0, ns);
    pushChange({
      ...value,
      slides: nextSlides,
      activeSlideId: ns.id,
    });
    setLayoutMenuOpen(false);
    setSelectedId(null);
  };

  const handleDuplicateSlide = () => {
    const copy: PptSlide = {
      ...JSON.parse(JSON.stringify(activeSlide)),
      id: `slide-${Date.now()}`,
    };
    const nextSlides = [...value.slides];
    nextSlides.splice(activeSlideIndex + 1, 0, copy);
    pushChange({ ...value, slides: nextSlides, activeSlideId: copy.id });
  };

  const handleDeleteSlide = () => {
    if (value.slides.length <= 1) {
      onNotify('簡報至少須保留一張投影片');
      return;
    }
    const remaining = value.slides.filter((s) => s.id !== activeSlide.id);
    const nextIdx = Math.min(activeSlideIndex, remaining.length - 1);
    pushChange({ ...value, slides: remaining, activeSlideId: remaining[nextIdx].id });
    setSelectedId(null);
  };

  const addTextBox = () => {
    const theme = getThemeById(value.themeId);
    const id = `txt-${Date.now()}`;
    updateActiveSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'text',
          x: 180,
          y: 180,
          w: 420,
          h: 90,
          text: '雙擊即可編輯文字方塊內容',
          fontFamily: theme.fontFamily,
          fontSize: 20,
          color: theme.titleColor,
          align: 'left',
        },
      ],
    }));
    setSelectedId(id);
  };

  const addShape = (shape: ShapeKind) => {
    const theme = getThemeById(value.themeId);
    const id = `shp-${Date.now()}`;
    updateActiveSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'shape',
          shape,
          x: 320,
          y: 170,
          w: shape === 'line' ? 280 : 200,
          h: shape === 'line' ? 12 : 120,
          fill: theme.accent,
          stroke: 'transparent',
          strokeWidth: 0,
          text: shape === 'line' ? undefined : '',
          textColor: '#ffffff',
          fontSize: 16,
        },
      ],
    }));
    setSelectedId(id);
  };

  const addImage = async () => {
    const src = await pickImageAsDataUrl();
    if (!src) return;
    const id = `img-${Date.now()}`;
    updateActiveSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        { id, type: 'image', x: 240, y: 110, w: 420, h: 280, src, borderRadius: 6 },
      ],
    }));
    setSelectedId(id);
    onNotify('已插入圖片，匯出 .pptx 將完整保留原位置與解析度');
  };

  const addTable = () => {
    const theme = getThemeById(value.themeId);
    const id = `tbl-${Date.now()}`;
    updateActiveSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'table',
          x: 110,
          y: 140,
          w: 740,
          h: 240,
          rows: [
            ['項目', '第一季', '第二季', '備註'],
            ['方案 A', '120', '165', '達成目標'],
            ['方案 B', '95', '138', '穩定成長'],
            ['方案 C', '80', '112', '持續優化'],
          ],
          headerBg: theme.accent,
          headerColor: '#ffffff',
          cellBg: '#ffffff',
          altCellBg: '#f1f5f9',
          borderColor: '#cbd5e1',
          fontSize: 14,
        },
      ],
    }));
    setSelectedId(id);
  };

  const addChart = (chartType: 'bar' | 'line' | 'pie') => {
    const id = `cht-${Date.now()}`;
    updateActiveSlide((s) => ({
      ...s,
      elements: [
        ...s.elements,
        {
          id,
          type: 'chart',
          chartType,
          x: 180,
          y: 120,
          w: 580,
          h: 340,
          title: '季度數據趨勢分析',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: '今年度', values: [42, 58, 74, 92], color: '#185abd' },
            { name: '去年度', values: [35, 44, 56, 68], color: '#c43e1c' },
          ],
        },
      ],
    }));
    setSelectedId(id);
  };

  const applyThemeToPresentation = (themeId: string) => {
    const theme = getThemeById(themeId);
    pushChange({
      ...value,
      themeId,
      slides: value.slides.map((s) => ({
        ...s,
        background: theme.bg,
        backgroundGradient: theme.bgGradient,
        elements: s.elements.map((el) =>
          el.type === 'text'
            ? {
                ...el,
                fontFamily: theme.fontFamily,
                color: el.fontSize >= 24 ? theme.titleColor : theme.bodyColor,
              }
            : el
        ),
      })),
    });
    onNotify(`已套用佈景主題「${theme.name}」`);
  };

  const bringLayer = (front: boolean) => {
    if (!selectedId) return;
    updateActiveSlide((s) => {
      const target = s.elements.find((e) => e.id === selectedId);
      if (!target) return s;
      const others = s.elements.filter((e) => e.id !== selectedId);
      return { ...s, elements: front ? [...others, target] : [target, ...others] };
    });
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: 1, overflow: 'hidden' }}>
      {/* ==================== POWERPOINT FLUENT RIBBON ==================== */}
      <div className="office-ribbon">
        <div className="ribbon-tabs">
          {(
            [
              ['home', '常用'],
              ['insert', '插入'],
              ['design', '設計'],
              ['transitions', '轉場'],
              ['slideshow', '投影片放映'],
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
              className="ribbon-btn active"
              onClick={() => setPresentingIndex(activeSlideIndex)}
              title="從目前投影片開始全螢幕放映"
            >
              <Play size={13} />
              開始放映
            </button>
          </div>
        </div>

        <div className="ribbon-body">
          {ribbonTab === 'home' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={handleUndo}>
                    <Undo2 size={18} />
                    復原
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={handleRedo}>
                    <Redo2 size={18} />
                    重做
                  </button>
                </div>
                <div className="ribbon-group-label">記錄</div>
              </div>

              {/* Slides group */}
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <div className="popover-anchor">
                    <button
                      type="button"
                      className="ribbon-btn-lg"
                      onClick={() => setLayoutMenuOpen((v) => !v)}
                    >
                      <Plus size={20} color="#c43e1c" />
                      新增投影片
                    </button>
                    {layoutMenuOpen && (
                      <div className="office-popover" style={{ minWidth: 170, display: 'flex', flexDirection: 'column', gap: 4 }}>
                        <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => handleAddSlide('title')}>
                          標題投影片
                        </button>
                        <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => handleAddSlide('titleContent')}>
                          標題及內容
                        </button>
                        <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => handleAddSlide('twoCol')}>
                          兩欄方案比較
                        </button>
                        <button type="button" className="ribbon-btn" style={{ justifyContent: 'flex-start' }} onClick={() => handleAddSlide('blank')}>
                          空白投影片
                        </button>
                      </div>
                    )}
                  </div>
                  <div className="ribbon-stack">
                    <button type="button" className="ribbon-btn" onClick={handleDuplicateSlide}>
                      <Copy size={13} />
                      複製投影片
                    </button>
                    <button type="button" className="ribbon-btn" onClick={handleDeleteSlide}>
                      <Trash2 size={13} />
                      刪除投影片
                    </button>
                  </div>
                </div>
                <div className="ribbon-group-label">投影片</div>
              </div>

              {/* Typography (when text selected) */}
              <div className="ribbon-group">
                <div className="ribbon-stack">
                  <div className="ribbon-row">
                    <select
                      className="ribbon-select"
                      style={{ width: 122 }}
                      disabled={selectedEl?.type !== 'text'}
                      value={selectedEl?.type === 'text' ? selectedEl.fontFamily : 'PingFang TC'}
                      onChange={(e) => selectedEl && updateElement(selectedEl.id, { fontFamily: e.target.value })}
                    >
                      {PPT_FONTS.map((f) => (
                        <option key={f} value={f}>{f}</option>
                      ))}
                    </select>
                    <select
                      className="ribbon-select"
                      style={{ width: 58 }}
                      disabled={!selectedEl || (selectedEl.type !== 'text' && selectedEl.type !== 'shape')}
                      value={
                        selectedEl?.type === 'text'
                          ? selectedEl.fontSize
                          : selectedEl?.type === 'shape'
                            ? selectedEl.fontSize || 16
                            : 18
                      }
                      onChange={(e) => selectedEl && updateElement(selectedEl.id, { fontSize: Number(e.target.value) })}
                    >
                      {PPT_SIZES.map((s) => (
                        <option key={s} value={s}>{s}</option>
                      ))}
                    </select>
                  </div>
                  <div className="ribbon-row">
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.bold ? 'active' : ''}`}
                      onClick={() =>
                        selectedEl?.type === 'text' && updateElement(selectedEl.id, { bold: !selectedEl.bold })
                      }
                    >
                      <Bold size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.italic ? 'active' : ''}`}
                      onClick={() =>
                        selectedEl?.type === 'text' && updateElement(selectedEl.id, { italic: !selectedEl.italic })
                      }
                    >
                      <Italic size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.underline ? 'active' : ''}`}
                      onClick={() =>
                        selectedEl?.type === 'text' && updateElement(selectedEl.id, { underline: !selectedEl.underline })
                      }
                    >
                      <Underline size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.align === 'left' ? 'active' : ''}`}
                      onClick={() => selectedEl?.type === 'text' && updateElement(selectedEl.id, { align: 'left' })}
                    >
                      <AlignLeft size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.align === 'center' ? 'active' : ''}`}
                      onClick={() => selectedEl?.type === 'text' && updateElement(selectedEl.id, { align: 'center' })}
                    >
                      <AlignCenter size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.align === 'right' ? 'active' : ''}`}
                      onClick={() => selectedEl?.type === 'text' && updateElement(selectedEl.id, { align: 'right' })}
                    >
                      <AlignRight size={14} />
                    </button>
                    <button
                      type="button"
                      className={`ribbon-btn ${selectedEl?.type === 'text' && selectedEl.bullet ? 'active' : ''}`}
                      onClick={() =>
                        selectedEl?.type === 'text' && updateElement(selectedEl.id, { bullet: !selectedEl.bullet })
                      }
                      title="項目符號"
                    >
                      <List size={14} />
                    </button>
                    <ColorPicker
                      title="文字色彩"
                      value={selectedEl?.type === 'text' ? selectedEl.color : '#111827'}
                      icon={<Palette size={13} />}
                      onChange={(c) => {
                        if (!selectedEl || !c) return;
                        if (selectedEl.type === 'text') updateElement(selectedEl.id, { color: c });
                        if (selectedEl.type === 'shape') updateElement(selectedEl.id, { textColor: c });
                      }}
                    />
                  </div>
                </div>
                <div className="ribbon-group-label">字型與段落</div>
              </div>

              {/* Quick Drawing */}
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={addTextBox}>
                    <Type size={18} color="#c43e1c" />
                    文字方塊
                  </button>
                  <div className="ribbon-stack">
                    <div className="ribbon-row">
                      <button type="button" className="ribbon-btn" onClick={() => addShape('rect')} title="矩形"><Square size={14} /></button>
                      <button type="button" className="ribbon-btn" onClick={() => addShape('roundRect')} title="圓角矩形"><Square size={14} style={{ borderRadius: 4 }} /></button>
                      <button type="button" className="ribbon-btn" onClick={() => addShape('ellipse')} title="橢圓形"><Circle size={14} /></button>
                      <button type="button" className="ribbon-btn" onClick={() => addShape('triangle')} title="三角形"><Triangle size={14} /></button>
                    </div>
                    <div className="ribbon-row">
                      <button type="button" className="ribbon-btn" onClick={() => addShape('arrowRight')} title="向右箭頭"><ArrowRight size={14} /></button>
                      <button type="button" className="ribbon-btn" onClick={() => addShape('star')} title="星形"><Star size={14} /></button>
                      <button type="button" className="ribbon-btn" onClick={() => addShape('line')} title="直線"><Minus size={14} /></button>
                      <ColorPicker
                        title="圖案填滿色彩"
                        value={selectedEl?.type === 'shape' ? selectedEl.fill : '#185abd'}
                        icon={<PaintBucket size={13} />}
                        onChange={(c) => {
                          if (!selectedEl) return;
                          if (selectedEl.type === 'shape') updateElement(selectedEl.id, { fill: c || 'transparent' });
                          if (selectedEl.type === 'text') updateElement(selectedEl.id, { bgColor: c || undefined });
                        }}
                      />
                    </div>
                  </div>
                  <div className="ribbon-stack">
                    <button type="button" className="ribbon-btn" onClick={() => bringLayer(true)} title="移至最上層">
                      <Layers size={13} /> 最上層
                    </button>
                    <button type="button" className="ribbon-btn" onClick={() => bringLayer(false)} title="移至最底層">
                      <Layers size={13} /> 最底層
                    </button>
                  </div>
                </div>
                <div className="ribbon-group-label">繪圖與排列</div>
              </div>
            </>
          )}

          {ribbonTab === 'insert' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={addTextBox}>
                    <Type size={20} color="#c43e1c" />
                    文字方塊
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={addImage}>
                    <ImageIcon size={20} color="#185abd" />
                    圖片
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={addTable}>
                    <Table2 size={20} color="#107c41" />
                    表格
                  </button>
                </div>
                <div className="ribbon-group-label">文字與媒體</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button type="button" className="ribbon-btn-lg" onClick={() => addChart('bar')}>
                    <BarChart3 size={20} color="#185abd" />
                    直條圖
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={() => addChart('line')}>
                    <BarChart3 size={20} color="#107c41" />
                    折線圖
                  </button>
                  <button type="button" className="ribbon-btn-lg" onClick={() => addChart('pie')}>
                    <BarChart3 size={20} color="#c43e1c" />
                    圓餅圖
                  </button>
                </div>
                <div className="ribbon-group-label">原生 PPTX 圖表</div>
              </div>
            </>
          )}

          {ribbonTab === 'design' && (
            <>
              <div className="ribbon-group">
                <div className="ribbon-group-controls" style={{ gap: 8 }}>
                  {PPT_THEMES.map((t) => (
                    <button
                      key={t.id}
                      type="button"
                      onClick={() => applyThemeToPresentation(t.id)}
                      style={{
                        width: 78,
                        height: 52,
                        borderRadius: 6,
                        border: value.themeId === t.id ? '2px solid #c43e1c' : '1px solid var(--border-strong)',
                        background: t.bgGradient || t.bg,
                        cursor: 'pointer',
                        display: 'flex',
                        flexDirection: 'column',
                        justifyContent: 'space-between',
                        padding: 6,
                      }}
                    >
                      <span style={{ height: 4, width: '60%', borderRadius: 2, background: t.accent }} />
                      <span style={{ fontSize: 10.5, fontWeight: 700, color: t.titleColor }}>{t.name}</span>
                    </button>
                  ))}
                </div>
                <div className="ribbon-group-label">佈景主題</div>
              </div>

              <div className="ribbon-group">
                <div className="ribbon-group-controls">
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${value.aspect === '16:9' ? 'active' : ''}`}
                    onClick={() => pushChange({ ...value, aspect: '16:9' })}
                  >
                    16:9 寬螢幕
                  </button>
                  <button
                    type="button"
                    className={`ribbon-btn-lg ${value.aspect === '4:3' ? 'active' : ''}`}
                    onClick={() => pushChange({ ...value, aspect: '4:3' })}
                  >
                    4:3 標準
                  </button>
                  <ColorPicker
                    title="變更此頁背景色彩"
                    value={activeSlide.background}
                    icon={<PaintBucket size={16} />}
                    onChange={(c) =>
                      c && updateActiveSlide((s) => ({ ...s, background: c, backgroundGradient: undefined }))
                    }
                  />
                </div>
                <div className="ribbon-group-label">投影片大小與背景</div>
              </div>
            </>
          )}

          {ribbonTab === 'transitions' && (
            <div className="ribbon-group">
              <div className="ribbon-group-controls" style={{ gap: 6 }}>
                {(
                  [
                    ['none', '無轉場'],
                    ['fade', '淡出 (Fade)'],
                    ['push', '推入 (Push)'],
                    ['wipe', '擦去 (Wipe)'],
                    ['zoom', '縮放 (Zoom)'],
                  ] as [SlideTransition, string][]
                ).map(([tr, label]) => (
                  <button
                    key={tr}
                    type="button"
                    className={`ribbon-btn-lg ${activeSlide.transition === tr ? 'active' : ''}`}
                    onClick={() => updateActiveSlide((s) => ({ ...s, transition: tr }))}
                  >
                    <Sparkles size={16} color="#c43e1c" />
                    {label}
                  </button>
                ))}
                <button
                  type="button"
                  className="ribbon-btn"
                  onClick={() => {
                    pushChange({
                      ...value,
                      slides: value.slides.map((s) => ({ ...s, transition: activeSlide.transition })),
                    });
                    onNotify('已套用轉場效果至所有投影片');
                  }}
                >
                  全部套用
                </button>
              </div>
              <div className="ribbon-group-label">投影片切換效果</div>
            </div>
          )}

          {ribbonTab === 'slideshow' && (
            <div className="ribbon-group">
              <div className="ribbon-group-controls">
                <button type="button" className="ribbon-btn-lg" onClick={() => setPresentingIndex(0)}>
                  <Play size={20} color="#c43e1c" />
                  從首張開始放映
                </button>
                <button
                  type="button"
                  className="ribbon-btn-lg"
                  onClick={() => setPresentingIndex(activeSlideIndex)}
                >
                  <Play size={20} color="#185abd" />
                  從目前投影片放映
                </button>
                <button
                  type="button"
                  className={`ribbon-btn-lg ${showNotes ? 'active' : ''}`}
                  onClick={() => setShowNotes((v) => !v)}
                >
                  <StickyNote size={18} />
                  備忘稿窗格
                </button>
              </div>
              <div className="ribbon-group-label">啟動投影片放映</div>
            </div>
          )}
        </div>
      </div>

      {/* ==================== POWERPOINT MAIN WORKSPACE ==================== */}
      <div className="ppt-workspace">
        {/* Left Slide Sorter Thumbnails */}
        <aside className="ppt-sorter-rail">
          {value.slides.map((s, idx) => (
            <div
              key={s.id}
              className={`ppt-thumb-item ${s.id === activeSlide.id ? 'active' : ''}`}
              onClick={() => {
                onChange({ ...value, activeSlideId: s.id });
                setSelectedId(null);
                setEditingTextId(null);
              }}
            >
              <span className="ppt-thumb-num">{idx + 1}</span>
              <div className="ppt-thumb-frame" style={{ aspectRatio: value.aspect === '4:3' ? '4 / 3' : '16 / 9' }}>
                <SlideRenderer slide={s} aspect={value.aspect} scale={164 / dims.widthPx} />
              </div>
            </div>
          ))}
          <button
            type="button"
            className="ribbon-btn"
            style={{ width: '100%', border: '1px dashed var(--border-strong)', marginTop: 4 }}
            onClick={() => handleAddSlide('titleContent')}
          >
            <Plus size={14} /> 新增投影片
          </button>
        </aside>

        {/* Center Stage + Speaker Notes */}
        <div className="ppt-center-col">
          <div
            className="ppt-stage-viewport"
            onMouseDown={(e) => {
              if (e.target === e.currentTarget) {
                setSelectedId(null);
                setEditingTextId(null);
              }
            }}
          >
            <SlideRenderer
              slide={activeSlide}
              aspect={value.aspect}
              scale={stageScale}
              interactive
              selectedId={selectedId}
              editingTextId={editingTextId}
              snapGuides={snapGuides}
              onSelectElement={(id) => {
                setSelectedId(id);
                if (id !== editingTextId) setEditingTextId(null);
              }}
              onDoubleClickElement={(el) => {
                if (el.type === 'text' || el.type === 'shape') {
                  setEditingTextId(el.id);
                }
              }}
              onDragStartElement={handleDragStart}
              onResizeStartElement={handleResizeStart}
              onTextChange={(id, text) => updateElement(id, { text }, false)}
              onTableCellChange={(id, r, c, val) => {
                const target = activeSlide.elements.find((e) => e.id === id);
                if (!target || target.type !== 'table') return;
                const nextRows = target.rows.map((row, ri) =>
                  ri === r ? row.map((cell, ci) => (ci === c ? val : cell)) : row
                );
                updateElement(id, { rows: nextRows }, false);
              }}
            />
          </div>

          {showNotes && (
            <div className="ppt-notes-pane">
              <div style={{ fontSize: 11, fontWeight: 600, color: 'var(--text-muted)' }}>
                演講者備忘稿（匯出 .pptx 時會完整寫入投影片備忘錄）
              </div>
              <textarea
                className="ppt-notes-textarea"
                placeholder="按一下以新增備忘稿…"
                value={activeSlide.notes}
                onChange={(e) =>
                  onChange({
                    ...value,
                    slides: value.slides.map((s) =>
                      s.id === activeSlide.id ? { ...s, notes: e.target.value } : s
                    ),
                  })
                }
              />
            </div>
          )}
        </div>

        {/* Right Format Inspector */}
        <aside className="ppt-inspector">
          <div style={{ fontWeight: 700, fontSize: 12.5, marginBottom: 10 }}>
            {selectedEl ? '物件格式設定' : '投影片屬性'}
          </div>
          {!selectedEl ? (
            <div style={{ fontSize: 12, color: 'var(--text-secondary)', display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div>點擊畫布上的文字、圖案、表格或圖表即可調整位置與樣式，雙擊文字即可直接輸入。</div>
              <div>
                <div style={{ fontWeight: 600, marginBottom: 4 }}>投影片比例</div>
                <div>{value.aspect} ({dims.widthIn}" × {dims.heightIn}")</div>
              </div>
              <div>
                <div style={{ fontWeight: 600, marginBottom: 4 }}>背景色</div>
                <input
                  type="color"
                  value={/^#[0-9a-fA-F]{6}$/.test(activeSlide.background) ? activeSlide.background : '#ffffff'}
                  onChange={(e) =>
                    updateActiveSlide((s) => ({
                      ...s,
                      background: e.target.value,
                      backgroundGradient: undefined,
                    }))
                  }
                />
              </div>
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10, fontSize: 12 }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                <label>
                  X (px)
                  <input
                    type="number"
                    className="ribbon-select"
                    style={{ width: '100%', marginTop: 2 }}
                    value={Math.round(selectedEl.x)}
                    onChange={(e) => updateElement(selectedEl.id, { x: Number(e.target.value) })}
                  />
                </label>
                <label>
                  Y (px)
                  <input
                    type="number"
                    className="ribbon-select"
                    style={{ width: '100%', marginTop: 2 }}
                    value={Math.round(selectedEl.y)}
                    onChange={(e) => updateElement(selectedEl.id, { y: Number(e.target.value) })}
                  />
                </label>
                <label>
                  寬度 W
                  <input
                    type="number"
                    className="ribbon-select"
                    style={{ width: '100%', marginTop: 2 }}
                    value={Math.round(selectedEl.w)}
                    onChange={(e) => updateElement(selectedEl.id, { w: Math.max(20, Number(e.target.value)) })}
                  />
                </label>
                <label>
                  高度 H
                  <input
                    type="number"
                    className="ribbon-select"
                    style={{ width: '100%', marginTop: 2 }}
                    value={Math.round(selectedEl.h)}
                    onChange={(e) => updateElement(selectedEl.id, { h: Math.max(16, Number(e.target.value)) })}
                  />
                </label>
              </div>

              <label>
                不透明度：{Math.round((selectedEl.opacity ?? 1) * 100)}%
                <input
                  type="range"
                  min={10}
                  max={100}
                  value={Math.round((selectedEl.opacity ?? 1) * 100)}
                  onChange={(e) => updateElement(selectedEl.id, { opacity: Number(e.target.value) / 100 })}
                  style={{ width: '100%' }}
                />
              </label>

              {selectedEl.type === 'shape' && (
                <>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    填滿色
                    <input
                      type="color"
                      value={/^#[0-9a-fA-F]{6}$/.test(selectedEl.fill) ? selectedEl.fill : '#185abd'}
                      onChange={(e) => updateElement(selectedEl.id, { fill: e.target.value })}
                    />
                  </label>
                  <label style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    外框色
                    <input
                      type="color"
                      value={/^#[0-9a-fA-F]{6}$/.test(selectedEl.stroke) ? selectedEl.stroke : '#000000'}
                      onChange={(e) => updateElement(selectedEl.id, { stroke: e.target.value, strokeWidth: Math.max(1, selectedEl.strokeWidth) })}
                    />
                  </label>
                </>
              )}

              {selectedEl.type === 'chart' && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <label>
                    圖表標題
                    <input
                      type="text"
                      className="ribbon-select"
                      style={{ width: '100%', marginTop: 2 }}
                      value={selectedEl.title}
                      onChange={(e) => updateElement(selectedEl.id, { title: e.target.value })}
                    />
                  </label>
                  <label>
                    圖表類型
                    <select
                      className="ribbon-select"
                      style={{ width: '100%', marginTop: 2 }}
                      value={selectedEl.chartType}
                      onChange={(e) =>
                        updateElement(selectedEl.id, {
                          chartType: e.target.value as 'bar' | 'line' | 'pie',
                        })
                      }
                    >
                      <option value="bar">直條圖</option>
                      <option value="line">折線圖</option>
                      <option value="pie">圓餅圖</option>
                    </select>
                  </label>
                </div>
              )}

              <button
                type="button"
                className="ribbon-btn"
                style={{ color: '#dc2626', borderColor: '#fecaca', marginTop: 6 }}
                onClick={() => {
                  updateActiveSlide((s) => ({
                    ...s,
                    elements: s.elements.filter((el) => el.id !== selectedEl.id),
                  }));
                  setSelectedId(null);
                }}
              >
                <Trash2 size={14} /> 刪除此物件
              </button>
            </div>
          )}
        </aside>
      </div>

      {/* ==================== POWERPOINT STATUS BAR ==================== */}
      <footer className="office-statusbar">
        <div className="statusbar-left">
          <span>投影片 {activeSlideIndex + 1} / 共 {value.slides.length} 張</span>
          <span>比例：{value.aspect}</span>
          <span>中文 (繁體，台灣)</span>
        </div>
        <div className="statusbar-right">
          <button
            type="button"
            className="ribbon-btn"
            style={{ height: 20, fontSize: 11 }}
            onClick={() => setShowNotes((v) => !v)}
          >
            備忘稿
          </button>
          <input
            type="range"
            min={50}
            max={130}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            className="zoom-slider"
          />
          <span style={{ minWidth: 38, textAlign: 'right' }}>{zoom}%</span>
        </div>
      </footer>

      {/* ==================== FULLSCREEN SLIDESHOW OVERLAY ==================== */}
      {presentingIndex !== null && value.slides[presentingIndex] && (
        <div
          className="ppt-slideshow-overlay"
          style={{ cursor: laserOn ? 'none' : 'default' }}
          onMouseMove={(e) => setLaserPos({ x: e.clientX, y: e.clientY })}
          onClick={() => {
            if (presentingIndex < value.slides.length - 1) {
              setPresentingIndex(presentingIndex + 1);
            }
          }}
        >
          {(() => {
            const slide = value.slides[presentingIndex];
            const fitScale = Math.min(
              (viewportSize.w * 0.94) / dims.widthPx,
              (viewportSize.h * 0.88) / dims.heightPx
            );
            const animClass = slide.transition !== 'none' ? `trans-${slide.transition}` : '';
            return (
              <div key={slide.id} className={animClass}>
                <SlideRenderer slide={slide} aspect={value.aspect} scale={fitScale} />
              </div>
            );
          })()}

          {laserOn && (
            <div
              style={{
                position: 'fixed',
                left: laserPos.x - 7,
                top: laserPos.y - 7,
                width: 14,
                height: 14,
                borderRadius: '50%',
                background: 'radial-gradient(circle, #ff3b30 25%, rgba(255,59,48,0.2) 80%)',
                boxShadow: '0 0 14px 4px rgba(255, 59, 48, 0.75)',
                pointerEvents: 'none',
                zIndex: 1100,
              }}
            />
          )}

          {/* Slideshow HUD */}
          <div
            onClick={(e) => e.stopPropagation()}
            style={{
              position: 'fixed',
              bottom: 22,
              left: '50%',
              transform: 'translateX(-50%)',
              background: 'rgba(20, 20, 22, 0.82)',
              backdropFilter: 'blur(12px)',
              color: '#fff',
              padding: '6px 14px',
              borderRadius: 999,
              display: 'flex',
              alignItems: 'center',
              gap: 10,
              zIndex: 1050,
            }}
          >
            <button
              type="button"
              className="qat-btn"
              onClick={() => setPresentingIndex(Math.max(0, presentingIndex - 1))}
            >
              <ChevronLeft size={16} />
            </button>
            <span style={{ fontSize: 12.5, fontWeight: 600 }}>
              {presentingIndex + 1} / {value.slides.length}
            </span>
            <button
              type="button"
              className="qat-btn"
              onClick={() =>
                setPresentingIndex(Math.min(value.slides.length - 1, presentingIndex + 1))
              }
            >
              <ChevronRight size={16} />
            </button>
            <span className="qat-divider" />
            <button
              type="button"
              className={`qat-btn ${laserOn ? 'active' : ''}`}
              onClick={() => setLaserOn((v) => !v)}
              title="切換紅色雷射筆"
            >
              雷射筆
            </button>
            <button
              type="button"
              className="qat-btn"
              onClick={() => setPresentingIndex(null)}
              title="結束放映 (ESC)"
            >
              <X size={16} /> 結束
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
