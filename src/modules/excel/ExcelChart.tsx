import React, { useRef } from 'react';
import { X } from 'lucide-react';
import { ExcelChartSpec } from '../../types/office';
import { EvaluatedWorkbookMap } from './formulaEngine';
import { cellKey, parseA1Range } from './excelModel';

const PALETTE = ['#107c41', '#185abd', '#e05a33', '#d97706', '#7c3aed', '#0891b2', '#db2777'];

interface ExcelChartProps {
  chart: ExcelChartSpec;
  sheetId: string;
  evaluated: EvaluatedWorkbookMap;
  onMove: (id: string, x: number, y: number) => void;
  onDelete: (id: string) => void;
}

export const ExcelChart: React.FC<ExcelChartProps> = ({
  chart,
  sheetId,
  evaluated,
  onMove,
  onDelete,
}) => {
  const dragRef = useRef<{ sx: number; sy: number; ox: number; oy: number } | null>(null);

  const range = parseA1Range(chart.range);
  const points: { label: string; value: number }[] = [];

  if (range) {
    const valCol = range.ec;
    const labelCol = range.sc;
    for (let r = range.sr; r <= range.er; r++) {
      const labelCell = evaluated[sheetId]?.[cellKey(r, labelCol)];
      const valCell = evaluated[sheetId]?.[cellKey(r, valCol)];
      const num = typeof valCell?.value === 'number' ? valCell.value : Number(valCell?.value);
      if (Number.isFinite(num)) {
        points.push({
          label: labelCell?.display || `項目 ${r + 1}`,
          value: num,
        });
      }
    }
  }

  const maxVal = Math.max(1, ...points.map((p) => Math.abs(p.value)));

  const handleMouseDown = (e: React.MouseEvent) => {
    dragRef.current = { sx: e.clientX, sy: e.clientY, ox: chart.x, oy: chart.y };
    const handleMove = (ev: MouseEvent) => {
      if (!dragRef.current) return;
      const nx = Math.max(0, dragRef.current.ox + (ev.clientX - dragRef.current.sx));
      const ny = Math.max(0, dragRef.current.oy + (ev.clientY - dragRef.current.sy));
      onMove(chart.id, nx, ny);
    };
    const handleUp = () => {
      dragRef.current = null;
      window.removeEventListener('mousemove', handleMove);
      window.removeEventListener('mouseup', handleUp);
    };
    window.addEventListener('mousemove', handleMove);
    window.addEventListener('mouseup', handleUp);
  };

  const innerW = chart.width - 32;
  const innerH = chart.height - 62;

  return (
    <div
      style={{
        position: 'absolute',
        left: chart.x,
        top: chart.y,
        width: chart.width,
        height: chart.height,
        background: '#ffffff',
        border: '1px solid #cbd5e1',
        borderRadius: 8,
        boxShadow: '0 6px 20px rgba(0,0,0,0.12)',
        zIndex: 28,
        display: 'flex',
        flexDirection: 'column',
        overflow: 'hidden',
      }}
    >
      <div
        onMouseDown={handleMouseDown}
        style={{
          height: 30,
          background: '#f8fafc',
          borderBottom: '1px solid #e2e8f0',
          padding: '0 10px',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          cursor: 'grab',
          userSelect: 'none',
        }}
      >
        <span style={{ fontWeight: 700, fontSize: 12, color: '#1e293b' }}>
          {chart.title} <span style={{ fontWeight: 400, color: '#64748b' }}>({chart.range})</span>
        </span>
        <button
          type="button"
          onClick={() => onDelete(chart.id)}
          style={{
            border: 'none',
            background: 'transparent',
            cursor: 'pointer',
            color: '#64748b',
            display: 'inline-flex',
          }}
          title="移除圖表"
        >
          <X size={14} />
        </button>
      </div>

      <div style={{ flex: 1, padding: '8px 14px' }}>
        {points.length === 0 ? (
          <div style={{ color: '#94a3b8', fontSize: 12, paddingTop: 40, textAlign: 'center' }}>
            選取範圍 ({chart.range}) 尚無有效數值資料
          </div>
        ) : chart.type === 'pie' ? (
          <svg width={innerW} height={innerH} viewBox={`0 0 ${innerW} ${innerH}`}>
            {(() => {
              const total = points.reduce((acc, p) => acc + Math.max(0, p.value), 0) || 1;
              const cx = innerW * 0.35;
              const cy = innerH * 0.5;
              const r = Math.min(cx, cy) - 10;
              let startAngle = -Math.PI / 2;
              return points.map((p, idx) => {
                const slice = (Math.max(0, p.value) / total) * Math.PI * 2;
                const endAngle = startAngle + slice;
                const x1 = cx + r * Math.cos(startAngle);
                const y1 = cy + r * Math.sin(startAngle);
                const x2 = cx + r * Math.cos(endAngle);
                const y2 = cy + r * Math.sin(endAngle);
                const largeArc = slice > Math.PI ? 1 : 0;
                const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
                startAngle = endAngle;
                const color = PALETTE[idx % PALETTE.length];
                return (
                  <g key={idx}>
                    <path d={d} fill={color} stroke="#fff" strokeWidth={1.5} />
                    <rect x={innerW * 0.68} y={14 + idx * 20} width={10} height={10} rx={2} fill={color} />
                    <text x={innerW * 0.68 + 16} y={23 + idx * 20} fontSize={11} fill="#334155">
                      {p.label.slice(0, 8)} ({Math.round((p.value / total) * 100)}%)
                    </text>
                  </g>
                );
              });
            })()}
          </svg>
        ) : (
          <svg width={innerW} height={innerH} viewBox={`0 0 ${innerW} ${innerH}`}>
            {/* Horizontal grid lines */}
            {[0, 0.25, 0.5, 0.75, 1].map((t) => {
              const y = innerH - 28 - t * (innerH - 44);
              return (
                <g key={t}>
                  <line x1={48} y1={y} x2={innerW - 10} y2={y} stroke="#e2e8f0" strokeDasharray="3 3" />
                  <text x={42} y={y + 4} fontSize={9.5} fill="#64748b" textAnchor="end">
                    {Math.round(maxVal * t).toLocaleString()}
                  </text>
                </g>
              );
            })}

            {chart.type === 'bar' &&
              points.map((p, idx) => {
                const plotW = innerW - 64;
                const step = plotW / points.length;
                const barW = Math.min(44, step * 0.56);
                const barH = (Math.max(0, p.value) / maxVal) * (innerH - 44);
                const x = 54 + idx * step + (step - barW) / 2;
                const y = innerH - 28 - barH;
                return (
                  <g key={idx}>
                    <rect
                      x={x}
                      y={y}
                      width={barW}
                      height={barH}
                      rx={3}
                      fill={PALETTE[idx % PALETTE.length]}
                    />
                    <text x={x + barW / 2} y={y - 5} fontSize={9.5} fill="#1e293b" textAnchor="middle" fontWeight={600}>
                      {p.value.toLocaleString()}
                    </text>
                    <text x={x + barW / 2} y={innerH - 10} fontSize={10} fill="#475569" textAnchor="middle">
                      {p.label.slice(0, 7)}
                    </text>
                  </g>
                );
              })}

            {chart.type === 'line' && (
              <>
                <polyline
                  fill="none"
                  stroke="#107c41"
                  strokeWidth={2.5}
                  points={points
                    .map((p, idx) => {
                      const plotW = innerW - 64;
                      const step = plotW / Math.max(1, points.length - 1);
                      const x = 54 + idx * step;
                      const y = innerH - 28 - (Math.max(0, p.value) / maxVal) * (innerH - 44);
                      return `${x},${y}`;
                    })
                    .join(' ')}
                />
                {points.map((p, idx) => {
                  const plotW = innerW - 64;
                  const step = plotW / Math.max(1, points.length - 1);
                  const x = 54 + idx * step;
                  const y = innerH - 28 - (Math.max(0, p.value) / maxVal) * (innerH - 44);
                  return (
                    <g key={idx}>
                      <circle cx={x} cy={y} r={4} fill="#107c41" stroke="#fff" strokeWidth={1.5} />
                      <text x={x} y={innerH - 10} fontSize={10} fill="#475569" textAnchor="middle">
                        {p.label.slice(0, 7)}
                      </text>
                    </g>
                  );
                })}
              </>
            )}
          </svg>
        )}
      </div>
    </div>
  );
};
