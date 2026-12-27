import React from 'react';
import {
  PptSlide,
  SlideAspect,
  SlideChartElement,
  SlideElement,
  SlideShapeElement,
} from '../../types/office';
import { getSlideDimensions } from './pptModel';

interface SlideRendererProps {
  slide: PptSlide;
  aspect: SlideAspect;
  scale?: number;
  selectedId?: string | null;
  editingTextId?: string | null;
  interactive?: boolean;
  onSelectElement?: (id: string | null) => void;
  onDoubleClickElement?: (el: SlideElement) => void;
  onDragStartElement?: (e: React.MouseEvent, el: SlideElement) => void;
  onResizeStartElement?: (e: React.MouseEvent, el: SlideElement, handle: string) => void;
  onTextChange?: (id: string, text: string) => void;
  onTableCellChange?: (id: string, r: number, c: number, val: string) => void;
  snapGuides?: { vCenter: boolean; hCenter: boolean };
}

const ShapeSvg: React.FC<{ el: SlideShapeElement }> = ({ el }) => {
  const { w, h, fill, stroke, strokeWidth, shape } = el;
  const sw = stroke === 'transparent' ? 0 : strokeWidth;

  return (
    <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} style={{ display: 'block', overflow: 'visible' }}>
      {shape === 'rect' && (
        <rect x={sw / 2} y={sw / 2} width={Math.max(1, w - sw)} height={Math.max(1, h - sw)} fill={fill} stroke={stroke} strokeWidth={sw} />
      )}
      {shape === 'roundRect' && (
        <rect
          x={sw / 2}
          y={sw / 2}
          width={Math.max(1, w - sw)}
          height={Math.max(1, h - sw)}
          rx={12}
          ry={12}
          fill={fill}
          stroke={stroke}
          strokeWidth={sw}
        />
      )}
      {shape === 'ellipse' && (
        <ellipse
          cx={w / 2}
          cy={h / 2}
          rx={Math.max(1, w / 2 - sw)}
          ry={Math.max(1, h / 2 - sw)}
          fill={fill}
          stroke={stroke}
          strokeWidth={sw}
        />
      )}
      {shape === 'triangle' && (
        <polygon
          points={`${w / 2},${sw} ${w - sw},${h - sw} ${sw},${h - sw}`}
          fill={fill}
          stroke={stroke}
          strokeWidth={sw}
        />
      )}
      {shape === 'arrowRight' && (
        <polygon
          points={`0,${h * 0.28} ${w * 0.65},${h * 0.28} ${w * 0.65},0 ${w},${h / 2} ${w * 0.65},${h} ${w * 0.65},${h * 0.72} 0,${h * 0.72}`}
          fill={fill}
          stroke={stroke}
          strokeWidth={sw}
        />
      )}
      {shape === 'line' && (
        <line x1={0} y1={h / 2} x2={w} y2={h / 2} stroke={fill === 'transparent' ? stroke : fill} strokeWidth={Math.max(2, sw || 3)} />
      )}
      {shape === 'star' && (
        <polygon
          points={`${w * 0.5},${h * 0.04} ${w * 0.63},${h * 0.36} ${w * 0.98},${h * 0.38} ${w * 0.71},${h * 0.61} ${w * 0.8},${h * 0.95} ${w * 0.5},${h * 0.76} ${w * 0.2},${h * 0.95} ${w * 0.29},${h * 0.61} ${w * 0.02},${h * 0.38} ${w * 0.37},${h * 0.36}`}
          fill={fill}
          stroke={stroke}
          strokeWidth={sw}
        />
      )}
    </svg>
  );
};

const SlideChartSvg: React.FC<{ el: SlideChartElement }> = ({ el }) => {
  const w = el.w;
  const h = el.h;
  const allVals = el.series.flatMap((s) => s.values);
  const maxVal = Math.max(1, ...allVals);

  return (
    <div
      style={{
        width: '100%',
        height: '100%',
        background: '#ffffff',
        border: '1px solid #e2e8f0',
        borderRadius: 8,
        padding: '10px 14px',
        display: 'flex',
        flexDirection: 'column',
      }}
    >
      <div style={{ fontWeight: 700, fontSize: 13.5, color: '#0f172a', textAlign: 'center', marginBottom: 4 }}>
        {el.title}
      </div>
      <svg width="100%" height="100%" viewBox={`0 0 ${w - 28} ${h - 56}`} style={{ flex: 1 }}>
        {(() => {
          const vw = w - 28;
          const vh = h - 56;
          if (el.chartType === 'pie') {
            const vals = el.series[0]?.values || [];
            const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
            const cx = vw * 0.38;
            const cy = vh * 0.5;
            const r = Math.min(cx, cy) - 10;
            const colors = ['#185abd', '#107c41', '#c43e1c', '#d97706', '#7c3aed', '#0891b2'];
            let angle = -Math.PI / 2;
            return vals.map((v, i) => {
              const slice = (Math.max(0, v) / total) * Math.PI * 2;
              const end = angle + slice;
              const x1 = cx + r * Math.cos(angle);
              const y1 = cy + r * Math.sin(angle);
              const x2 = cx + r * Math.cos(end);
              const y2 = cy + r * Math.sin(end);
              const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${slice > Math.PI ? 1 : 0} 1 ${x2} ${y2} Z`;
              angle = end;
              return (
                <g key={i}>
                  <path d={d} fill={colors[i % colors.length]} stroke="#fff" strokeWidth={1.5} />
                  <rect x={vw * 0.72} y={14 + i * 22} width={10} height={10} rx={2} fill={colors[i % colors.length]} />
                  <text x={vw * 0.72 + 16} y={23 + i * 22} fontSize={11} fill="#334155">
                    {el.categories[i] || `項目${i + 1}`} ({Math.round((v / total) * 100)}%)
                  </text>
                </g>
              );
            });
          }

          const plotL = 42;
          const plotB = vh - 26;
          const plotW = vw - plotL - 12;
          const plotH = plotB - 14;
          const catCount = Math.max(1, el.categories.length);
          const groupW = plotW / catCount;

          return (
            <>
              {[0, 0.25, 0.5, 0.75, 1].map((t) => {
                const y = plotB - t * plotH;
                return (
                  <g key={t}>
                    <line x1={plotL} y1={y} x2={vw - 8} y2={y} stroke="#e2e8f0" strokeDasharray="3 3" />
                    <text x={plotL - 6} y={y + 4} fontSize={10} fill="#64748b" textAnchor="end">
                      {Math.round(maxVal * t)}
                    </text>
                  </g>
                );
              })}

              {el.chartType === 'bar' &&
                el.categories.map((cat, cIdx) => {
                  const seriesCount = Math.max(1, el.series.length);
                  const barW = Math.min(34, (groupW * 0.72) / seriesCount);
                  const groupStart = plotL + cIdx * groupW + (groupW - barW * seriesCount) / 2;
                  return (
                    <g key={cIdx}>
                      {el.series.map((s, sIdx) => {
                        const v = s.values[cIdx] ?? 0;
                        const bh = (Math.max(0, v) / maxVal) * plotH;
                        const bx = groupStart + sIdx * barW;
                        const by = plotB - bh;
                        return (
                          <g key={sIdx}>
                            <rect x={bx + 1} y={by} width={Math.max(4, barW - 2)} height={bh} rx={3} fill={s.color} />
                            <text x={bx + barW / 2} y={by - 4} fontSize={9.5} fill="#334155" textAnchor="middle" fontWeight={600}>
                              {v}
                            </text>
                          </g>
                        );
                      })}
                      <text x={plotL + cIdx * groupW + groupW / 2} y={vh - 6} fontSize={11} fill="#334155" textAnchor="middle">
                        {cat}
                      </text>
                    </g>
                  );
                })}

              {el.chartType === 'line' &&
                el.series.map((s, sIdx) => (
                  <g key={sIdx}>
                    <polyline
                      fill="none"
                      stroke={s.color}
                      strokeWidth={2.5}
                      points={s.values
                        .map((v, cIdx) => {
                          const x = plotL + cIdx * groupW + groupW / 2;
                          const y = plotB - (Math.max(0, v) / maxVal) * plotH;
                          return `${x},${y}`;
                        })
                        .join(' ')}
                    />
                    {s.values.map((v, cIdx) => {
                      const x = plotL + cIdx * groupW + groupW / 2;
                      const y = plotB - (Math.max(0, v) / maxVal) * plotH;
                      return <circle key={cIdx} cx={x} cy={y} r={4} fill={s.color} stroke="#fff" strokeWidth={1.5} />;
                    })}
                  </g>
                ))}
            </>
          );
        })()}
      </svg>
      <div style={{ display: 'flex', justifyContent: 'center', gap: 14, fontSize: 10.5, color: '#475569' }}>
        {el.series.map((s, idx) => (
          <span key={idx} style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
            <span style={{ width: 9, height: 9, borderRadius: 2, background: s.color, display: 'inline-block' }} />
            {s.name}
          </span>
        ))}
      </div>
    </div>
  );
};

const HANDLES = [
  { id: 'nw', style: { top: -5, left: -5, cursor: 'nwse-resize' } },
  { id: 'n', style: { top: -5, left: '50%', marginLeft: -4.5, cursor: 'ns-resize' } },
  { id: 'ne', style: { top: -5, right: -5, cursor: 'nesw-resize' } },
  { id: 'e', style: { top: '50%', right: -5, marginTop: -4.5, cursor: 'ew-resize' } },
  { id: 'se', style: { bottom: -5, right: -5, cursor: 'nwse-resize' } },
  { id: 's', style: { bottom: -5, left: '50%', marginLeft: -4.5, cursor: 'ns-resize' } },
  { id: 'sw', style: { bottom: -5, left: -5, cursor: 'nesw-resize' } },
  { id: 'w', style: { top: '50%', left: -5, marginTop: -4.5, cursor: 'ew-resize' } },
];

export const SlideRenderer: React.FC<SlideRendererProps> = ({
  slide,
  aspect,
  scale = 1,
  selectedId,
  editingTextId,
  interactive = false,
  onSelectElement,
  onDoubleClickElement,
  onDragStartElement,
  onResizeStartElement,
  onTextChange,
  onTableCellChange,
  snapGuides,
}) => {
  const dims = getSlideDimensions(aspect);

  return (
    <div
      style={{
        width: dims.widthPx * scale,
        height: dims.heightPx * scale,
        position: 'relative',
        overflow: interactive ? 'visible' : 'hidden',
        flexShrink: 0,
      }}
    >
      <div
        onMouseDown={(e) => {
          if (interactive && e.target === e.currentTarget) {
            onSelectElement?.(null);
          }
        }}
        style={{
          width: dims.widthPx,
          height: dims.heightPx,
          transform: `scale(${scale})`,
          transformOrigin: 'top left',
          position: 'relative',
          background: slide.backgroundGradient || slide.background || '#ffffff',
          boxShadow: interactive ? 'var(--shadow-page)' : 'none',
          overflow: 'hidden',
          userSelect: interactive ? 'none' : 'none',
        }}
      >
        {/* Smart Alignment Guides */}
        {interactive && snapGuides?.vCenter && (
          <div
            style={{
              position: 'absolute',
              left: dims.widthPx / 2,
              top: 0,
              bottom: 0,
              width: 1,
              borderLeft: '1px dashed #c43e1c',
              zIndex: 90,
              pointerEvents: 'none',
            }}
          />
        )}
        {interactive && snapGuides?.hCenter && (
          <div
            style={{
              position: 'absolute',
              top: dims.heightPx / 2,
              left: 0,
              right: 0,
              height: 1,
              borderTop: '1px dashed #c43e1c',
              zIndex: 90,
              pointerEvents: 'none',
            }}
          />
        )}

        {slide.elements.map((el) => {
          const isSelected = interactive && selectedId === el.id;
          const isEditing = interactive && editingTextId === el.id;

          return (
            <div
              key={el.id}
              onMouseDown={(e) => {
                if (!interactive) return;
                e.stopPropagation();
                onSelectElement?.(el.id);
                if (!isEditing) {
                  onDragStartElement?.(e, el);
                }
              }}
              onDoubleClick={(e) => {
                if (!interactive) return;
                e.stopPropagation();
                onDoubleClickElement?.(el);
              }}
              style={{
                position: 'absolute',
                left: el.x,
                top: el.y,
                width: el.w,
                height: el.h,
                opacity: el.opacity ?? 1,
                transform: el.rotation ? `rotate(${el.rotation}deg)` : undefined,
                outline: isSelected ? '1.5px solid #c43e1c' : 'none',
                cursor: interactive ? (isEditing ? 'text' : 'move') : 'default',
              }}
            >
              {el.type === 'text' && (
                <div
                  style={{
                    width: '100%',
                    height: '100%',
                    padding: '4px 6px',
                    fontFamily: el.fontFamily || 'var(--font-doc)',
                    fontSize: `${el.fontSize}pt`,
                    fontWeight: el.bold ? 700 : 400,
                    fontStyle: el.italic ? 'italic' : 'normal',
                    textDecoration: el.underline ? 'underline' : 'none',
                    color: el.color,
                    background: el.bgColor || 'transparent',
                    border:
                      el.borderColor && el.borderWidth
                        ? `${el.borderWidth}px solid ${el.borderColor}`
                        : 'none',
                    textAlign: el.align,
                    lineHeight: el.lineHeight || 1.4,
                    display: 'flex',
                    flexDirection: 'column',
                    justifyContent:
                      el.valign === 'middle'
                        ? 'center'
                        : el.valign === 'bottom'
                          ? 'flex-end'
                          : 'flex-start',
                    overflow: 'hidden',
                  }}
                >
                  {isEditing ? (
                    <textarea
                      autoFocus
                      value={el.text}
                      onChange={(e) => onTextChange?.(el.id, e.target.value)}
                      onMouseDown={(e) => e.stopPropagation()}
                      style={{
                        width: '100%',
                        height: '100%',
                        border: 'none',
                        outline: 'none',
                        resize: 'none',
                        background: 'transparent',
                        color: 'inherit',
                        font: 'inherit',
                        textAlign: el.align,
                        lineHeight: el.lineHeight || 1.4,
                      }}
                    />
                  ) : el.bullet ? (
                    <ul style={{ margin: 0, paddingLeft: 24 }}>
                      {el.text.split('\n').map((line, i) => (
                        <li key={i} style={{ marginBottom: 4 }}>
                          {line}
                        </li>
                      ))}
                    </ul>
                  ) : (
                    <div style={{ whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>{el.text}</div>
                  )}
                </div>
              )}

              {el.type === 'shape' && (
                <div style={{ width: '100%', height: '100%', position: 'relative' }}>
                  <ShapeSvg el={el} />
                  {(el.text || isEditing) && (
                    <div
                      style={{
                        position: 'absolute',
                        inset: 8,
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        textAlign: 'center',
                        color: el.textColor || '#ffffff',
                        fontSize: `${el.fontSize || 16}pt`,
                        fontWeight: el.bold ? 700 : 500,
                        whiteSpace: 'pre-wrap',
                        lineHeight: 1.4,
                      }}
                    >
                      {isEditing ? (
                        <textarea
                          autoFocus
                          value={el.text || ''}
                          onChange={(e) => onTextChange?.(el.id, e.target.value)}
                          onMouseDown={(e) => e.stopPropagation()}
                          style={{
                            width: '100%',
                            height: '100%',
                            border: 'none',
                            outline: 'none',
                            resize: 'none',
                            background: 'transparent',
                            color: 'inherit',
                            font: 'inherit',
                            textAlign: 'center',
                          }}
                        />
                      ) : (
                        el.text
                      )}
                    </div>
                  )}
                </div>
              )}

              {el.type === 'image' && (
                <img
                  src={el.src}
                  alt="slide media"
                  draggable={false}
                  style={{
                    width: '100%',
                    height: '100%',
                    objectFit: el.objectFit || 'contain',
                    borderRadius: el.borderRadius || 0,
                    display: 'block',
                  }}
                />
              )}

              {el.type === 'table' && (
                <table
                  style={{
                    width: '100%',
                    height: '100%',
                    borderCollapse: 'collapse',
                    tableLayout: 'fixed',
                    fontSize: `${el.fontSize}px`,
                  }}
                >
                  <tbody>
                    {el.rows.map((row, rIdx) => (
                      <tr key={rIdx}>
                        {row.map((cell, cIdx) => (
                          <td
                            key={cIdx}
                            style={{
                              border: `1px solid ${el.borderColor}`,
                              background:
                                rIdx === 0
                                  ? el.headerBg
                                  : rIdx % 2 === 1
                                    ? el.cellBg
                                    : el.altCellBg,
                              color: rIdx === 0 ? el.headerColor : '#1f2937',
                              fontWeight: rIdx === 0 ? 700 : 400,
                              padding: '5px 8px',
                              verticalAlign: 'middle',
                            }}
                          >
                            {interactive && isSelected ? (
                              <input
                                type="text"
                                value={cell}
                                onMouseDown={(e) => e.stopPropagation()}
                                onChange={(e) => onTableCellChange?.(el.id, rIdx, cIdx, e.target.value)}
                                style={{
                                  width: '100%',
                                  border: 'none',
                                  outline: 'none',
                                  background: 'transparent',
                                  color: 'inherit',
                                  fontWeight: 'inherit',
                                  fontSize: 'inherit',
                                }}
                              />
                            ) : (
                              cell
                            )}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}

              {el.type === 'chart' && <SlideChartSvg el={el} />}

              {/* 8 Resize Handles */}
              {isSelected &&
                HANDLES.map((h) => (
                  <div
                    key={h.id}
                    className="ppt-resize-handle"
                    style={h.style}
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      onResizeStartElement?.(e, el, h.id);
                    }}
                  />
                ))}
            </div>
          );
        })}
      </div>
    </div>
  );
};
