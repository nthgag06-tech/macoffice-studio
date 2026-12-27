import { PptSlide, PptTheme, SlideAspect } from '../../types/office';

export const PPT_THEMES: PptTheme[] = [
  {
    id: 'corporate-blue',
    name: '商務深藍',
    bg: '#ffffff',
    accent: '#185abd',
    accent2: '#0f766e',
    titleColor: '#0f172a',
    bodyColor: '#334155',
    fontFamily: 'PingFang TC',
  },
  {
    id: 'keynote-dark',
    name: '現代暗黑',
    bg: '#0f172a',
    bgGradient: 'linear-gradient(135deg, #0f172a 0%, #1e293b 100%)',
    accent: '#38bdf8',
    accent2: '#f97316',
    titleColor: '#f8fafc',
    bodyColor: '#cbd5e1',
    fontFamily: 'PingFang TC',
  },
  {
    id: 'warm-coral',
    name: '暖橘創意',
    bg: '#fffaf7',
    accent: '#c43e1c',
    accent2: '#ea580c',
    titleColor: '#431407',
    bodyColor: '#57534e',
    fontFamily: 'PingFang TC',
  },
  {
    id: 'emerald-clean',
    name: '翡翠簡約',
    bg: '#f8faf9',
    accent: '#107c41',
    accent2: '#059669',
    titleColor: '#064e3b',
    bodyColor: '#374151',
    fontFamily: 'PingFang TC',
  },
];

export function getSlideDimensions(aspect: SlideAspect): {
  widthPx: number;
  heightPx: number;
  widthIn: number;
  heightIn: number;
} {
  if (aspect === '4:3') {
    return { widthPx: 960, heightPx: 720, widthIn: 10, heightIn: 7.5 };
  }
  return { widthPx: 960, heightPx: 540, widthIn: 13.333, heightIn: 7.5 };
}

export function pxToInX(px: number, aspect: SlideAspect): number {
  const d = getSlideDimensions(aspect);
  return Math.round((px / d.widthPx) * d.widthIn * 1000) / 1000;
}

export function pxToInY(px: number, aspect: SlideAspect): number {
  const d = getSlideDimensions(aspect);
  return Math.round((px / d.heightPx) * d.heightIn * 1000) / 1000;
}

export function getThemeById(themeId: string): PptTheme {
  return PPT_THEMES.find((t) => t.id === themeId) || PPT_THEMES[0];
}

export function createSlideFromLayout(
  layout: 'title' | 'titleContent' | 'twoCol' | 'blank',
  theme: PptTheme
): PptSlide {
  const uid = () => `el-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const slideId = `slide-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;

  if (layout === 'title') {
    return {
      id: slideId,
      background: theme.bg,
      backgroundGradient: theme.bgGradient,
      transition: 'fade',
      notes: '',
      elements: [
        {
          id: uid(),
          type: 'shape',
          shape: 'rect',
          x: 0,
          y: 0,
          w: 960,
          h: 12,
          fill: theme.accent,
          stroke: 'transparent',
          strokeWidth: 0,
        },
        {
          id: uid(),
          type: 'text',
          x: 80,
          y: 165,
          w: 800,
          h: 105,
          text: '按一下以新增簡報主標題',
          fontFamily: theme.fontFamily,
          fontSize: 40,
          bold: true,
          color: theme.titleColor,
          align: 'center',
          valign: 'middle',
        },
        {
          id: uid(),
          type: 'text',
          x: 160,
          y: 285,
          w: 640,
          h: 64,
          text: '副標題與簡報者資訊 ｜ 2026 年 12 月',
          fontFamily: theme.fontFamily,
          fontSize: 18,
          color: theme.bodyColor,
          align: 'center',
          valign: 'top',
        },
      ],
    };
  }

  if (layout === 'titleContent') {
    return {
      id: slideId,
      background: theme.bg,
      backgroundGradient: theme.bgGradient,
      transition: 'fade',
      notes: '',
      elements: [
        {
          id: uid(),
          type: 'text',
          x: 56,
          y: 36,
          w: 848,
          h: 58,
          text: '按一下以新增投影片標題',
          fontFamily: theme.fontFamily,
          fontSize: 28,
          bold: true,
          color: theme.titleColor,
          align: 'left',
        },
        {
          id: uid(),
          type: 'shape',
          shape: 'rect',
          x: 56,
          y: 100,
          w: 92,
          h: 4,
          fill: theme.accent,
          stroke: 'transparent',
          strokeWidth: 0,
        },
        {
          id: uid(),
          type: 'text',
          x: 56,
          y: 126,
          w: 848,
          h: 350,
          text: '第一項核心重點說明\n第二項關鍵數據與執行策略\n第三項預期成果與下階段行動',
          fontFamily: theme.fontFamily,
          fontSize: 18,
          color: theme.bodyColor,
          align: 'left',
          bullet: true,
          lineHeight: 1.75,
        },
      ],
    };
  }

  if (layout === 'twoCol') {
    return {
      id: slideId,
      background: theme.bg,
      backgroundGradient: theme.bgGradient,
      transition: 'fade',
      notes: '',
      elements: [
        {
          id: uid(),
          type: 'text',
          x: 56,
          y: 36,
          w: 848,
          h: 54,
          text: '兩欄方案比較',
          fontFamily: theme.fontFamily,
          fontSize: 28,
          bold: true,
          color: theme.titleColor,
          align: 'left',
        },
        {
          id: uid(),
          type: 'shape',
          shape: 'roundRect',
          x: 56,
          y: 115,
          w: 410,
          h: 370,
          fill: theme.bg === '#0f172a' ? '#1e293b' : '#f1f5f9',
          stroke: theme.accent,
          strokeWidth: 1.5,
        },
        {
          id: uid(),
          type: 'text',
          x: 78,
          y: 136,
          w: 366,
          h: 330,
          text: '方案 A：重點優勢\n\n• 完整相容現有 Office 檔案格式\n• 零學習曲線，介面高度一致\n• 支援 macOS Apple Silicon 原生執行',
          fontFamily: theme.fontFamily,
          fontSize: 16,
          color: theme.bodyColor,
          align: 'left',
          lineHeight: 1.7,
        },
        {
          id: uid(),
          type: 'shape',
          shape: 'roundRect',
          x: 494,
          y: 115,
          w: 410,
          h: 370,
          fill: theme.bg === '#0f172a' ? '#1e293b' : '#f8fafc',
          stroke: theme.accent2,
          strokeWidth: 1.5,
        },
        {
          id: uid(),
          type: 'text',
          x: 516,
          y: 136,
          w: 366,
          h: 330,
          text: '方案 B：進階效益\n\n• 100% 離線安全編輯與儲存\n• 內建 PDF 匯出與即時放映工具\n• 大幅節省團隊年度軟體訂閱開支',
          fontFamily: theme.fontFamily,
          fontSize: 16,
          color: theme.bodyColor,
          align: 'left',
          lineHeight: 1.7,
        },
      ],
    };
  }

  return {
    id: slideId,
    background: theme.bg,
    backgroundGradient: theme.bgGradient,
    transition: 'none',
    notes: '',
    elements: [],
  };
}
