import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
  convertMillimetersToTwip,
} from 'docx';
import { WordDocumentState, WordPageSetup } from '../../types/office';
import { DEFAULT_WORD_PAGE_SETUP } from './wordTemplates';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getAttr(el: Element | null, localName: string): string | null {
  if (!el) return null;
  return (
    el.getAttribute(`w:${localName}`) ||
    el.getAttributeNS(W_NS, localName) ||
    el.getAttribute(localName)
  );
}

function findChild(parent: Element | null, localName: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (ch.localName === localName) return ch;
  }
  return null;
}

function findChildren(parent: Element | null, localName: string): Element[] {
  if (!parent) return [];
  const res: Element[] = [];
  for (let i = 0; i < parent.children.length; i++) {
    const ch = parent.children[i];
    if (ch.localName === localName) res.push(ch);
  }
  return res;
}

const HIGHLIGHT_MAP: Record<string, string> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#c0c0c0',
  black: '#000000',
};

function twipsToMm(twips: number): number {
  return Math.round((twips / 1440) * 25.4 * 10) / 10;
}

/**
 * High-Fidelity OOXML .docx Importer
 * Preserves font families, pt sizes, colors, highlights, bold/italic/underline/strike,
 * alignments, line-heights, headings, lists, tables (with colspan & shading),
 * embedded images, and exact page size + margins.
 */
export async function importDocxBuffer(buffer: Uint8Array): Promise<WordDocumentState> {
  const zip = await JSZip.loadAsync(buffer);
  const docXmlStr = await zip.file('word/document.xml')?.async('string');
  if (!docXmlStr) {
    throw new Error('無效的 .docx 檔案：找不到 word/document.xml');
  }

  const parser = new DOMParser();
  const docXml = parser.parseFromString(docXmlStr, 'application/xml');

  // Parse relationships for embedded images
  const relsMap: Record<string, string> = {};
  const relsStr = await zip.file('word/_rels/document.xml.rels')?.async('string');
  if (relsStr) {
    const relsDoc = parser.parseFromString(relsStr, 'application/xml');
    const rels = relsDoc.getElementsByTagName('Relationship');
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute('Id');
      const target = rels[i].getAttribute('Target');
      if (id && target) relsMap[id] = target;
    }
  }

  // Load media images as base64 data URLs
  const mediaCache: Record<string, string> = {};
  for (const [rId, target] of Object.entries(relsMap)) {
    if (target.startsWith('media/') || target.includes('/media/')) {
      const cleanPath = target.startsWith('word/') ? target : `word/${target.replace(/^\/+/, '')}`;
      const file = zip.file(cleanPath);
      if (file) {
        const b64 = await file.async('base64');
        const ext = cleanPath.split('.').pop()?.toLowerCase() || 'png';
        const mime =
          ext === 'jpg' || ext === 'jpeg'
            ? 'image/jpeg'
            : ext === 'gif'
              ? 'image/gif'
              : ext === 'webp'
                ? 'image/webp'
                : ext === 'svg'
                  ? 'image/svg+xml'
                  : 'image/png';
        mediaCache[rId] = `data:${mime};base64,${b64}`;
      }
    }
  }

  // Parse numbering definitions to distinguish ordered vs unordered lists
  const numIdToOrdered: Record<string, boolean> = {};
  const numXmlStr = await zip.file('word/numbering.xml')?.async('string');
  if (numXmlStr) {
    const numDoc = parser.parseFromString(numXmlStr, 'application/xml');
    const abstractFmt: Record<string, string> = {};
    const absNodes = numDoc.getElementsByTagNameNS(W_NS, 'abstractNum');
    for (let i = 0; i < absNodes.length; i++) {
      const absId = getAttr(absNodes[i], 'abstractNumId');
      const lvl = findChild(absNodes[i], 'lvl');
      const numFmt = getAttr(findChild(lvl, 'numFmt'), 'val') || 'bullet';
      if (absId) abstractFmt[absId] = numFmt;
    }
    const numNodes = numDoc.getElementsByTagNameNS(W_NS, 'num');
    for (let i = 0; i < numNodes.length; i++) {
      const nId = getAttr(numNodes[i], 'numId');
      const absRef = getAttr(findChild(numNodes[i], 'abstractNumId'), 'val');
      if (nId && absRef) {
        numIdToOrdered[nId] = abstractFmt[absRef] !== 'bullet';
      }
    }
  }

  // Parse header / footer text if present
  let headerText = '';
  let footerText = '';
  const headerXml = await zip.file('word/header1.xml')?.async('string');
  if (headerXml) {
    const hDoc = parser.parseFromString(headerXml, 'application/xml');
    headerText = (hDoc.documentElement.textContent || '').trim();
  }
  const footerXml = await zip.file('word/footer1.xml')?.async('string');
  if (footerXml) {
    const fDoc = parser.parseFromString(footerXml, 'application/xml');
    footerText = (fDoc.documentElement.textContent || '').trim();
  }

  // Parse page setup from sectPr
  const pageSetup: WordPageSetup = {
    ...DEFAULT_WORD_PAGE_SETUP,
    margins: { ...DEFAULT_WORD_PAGE_SETUP.margins },
    headerText,
    footerText,
  };

  const body = docXml.getElementsByTagNameNS(W_NS, 'body')[0];
  if (!body) {
    return { html: '<p></p>', pageSetup, rawDocxBuffer: buffer };
  }

  const sectPr = findChild(body, 'sectPr');
  if (sectPr) {
    const pgSz = findChild(sectPr, 'pgSz');
    if (pgSz) {
      const w = parseInt(getAttr(pgSz, 'w') || '11906', 10);
      const h = parseInt(getAttr(pgSz, 'h') || '16838', 10);
      const orient = getAttr(pgSz, 'orient');
      pageSetup.orientation = orient === 'landscape' || w > h ? 'landscape' : 'portrait';
      const shortSideMm = twipsToMm(Math.min(w, h));
      if (Math.abs(shortSideMm - 215.9) < 4) pageSetup.size = 'Letter';
      else if (Math.abs(shortSideMm - 176) < 6) pageSetup.size = 'B5';
      else pageSetup.size = 'A4';
    }
    const pgMar = findChild(sectPr, 'pgMar');
    if (pgMar) {
      const top = parseInt(getAttr(pgMar, 'top') || '1440', 10);
      const right = parseInt(getAttr(pgMar, 'right') || '1440', 10);
      const bottom = parseInt(getAttr(pgMar, 'bottom') || '1440', 10);
      const left = parseInt(getAttr(pgMar, 'left') || '1440', 10);
      pageSetup.margins = {
        top: Math.max(8, Math.min(60, twipsToMm(top))),
        right: Math.max(8, Math.min(60, twipsToMm(right))),
        bottom: Math.max(8, Math.min(60, twipsToMm(bottom))),
        left: Math.max(8, Math.min(60, twipsToMm(left))),
      };
    }
  }

  const renderRun = (rEl: Element): string => {
    const rPr = findChild(rEl, 'rPr');
    let textParts = '';

    for (let i = 0; i < rEl.children.length; i++) {
      const ch = rEl.children[i];
      if (ch.localName === 't') {
        textParts += escapeHtml(ch.textContent || '');
      } else if (ch.localName === 'tab') {
        textParts += '&emsp;';
      } else if (ch.localName === 'br') {
        textParts += '<br />';
      } else if (ch.localName === 'drawing' || ch.localName === 'pict') {
        const blips = ch.getElementsByTagNameNS(A_NS, 'blip');
        if (blips.length > 0) {
          const embedId =
            blips[0].getAttributeNS(R_NS, 'embed') || blips[0].getAttribute('r:embed');
          if (embedId && mediaCache[embedId]) {
            textParts += `<img src="${mediaCache[embedId]}" alt="embedded image" />`;
          }
        }
      }
    }

    if (!textParts) return '';
    if (!rPr) return textParts;

    const styles: string[] = [];
    const rFonts = findChild(rPr, 'rFonts');
    const fontName =
      getAttr(rFonts, 'eastAsia') || getAttr(rFonts, 'ascii') || getAttr(rFonts, 'hAnsi');
    if (fontName) styles.push(`font-family: "${fontName}"`);

    const sz = findChild(rPr, 'sz');
    const szVal = getAttr(sz, 'val');
    if (szVal) {
      const pt = parseInt(szVal, 10) / 2;
      if (!Number.isNaN(pt) && pt > 0) styles.push(`font-size: ${pt}pt`);
    }

    const color = findChild(rPr, 'color');
    const colorVal = getAttr(color, 'val');
    if (colorVal && colorVal !== 'auto' && /^[0-9a-fA-F]{6}$/.test(colorVal)) {
      styles.push(`color: #${colorVal}`);
    }

    let html = styles.length > 0 ? `<span style="${styles.join('; ')}">${textParts}</span>` : textParts;

    const hl = findChild(rPr, 'highlight');
    const hlVal = getAttr(hl, 'val');
    if (hlVal && HIGHLIGHT_MAP[hlVal]) {
      html = `<mark data-color="${HIGHLIGHT_MAP[hlVal]}" style="background-color: ${HIGHLIGHT_MAP[hlVal]}">${html}</mark>`;
    }

    const b = findChild(rPr, 'b');
    if (b && getAttr(b, 'val') !== '0' && getAttr(b, 'val') !== 'false') {
      html = `<strong>${html}</strong>`;
    }
    const it = findChild(rPr, 'i');
    if (it && getAttr(it, 'val') !== '0' && getAttr(it, 'val') !== 'false') {
      html = `<em>${html}</em>`;
    }
    const u = findChild(rPr, 'u');
    if (u && getAttr(u, 'val') !== 'none') {
      html = `<u>${html}</u>`;
    }
    const strike = findChild(rPr, 'strike');
    if (strike && getAttr(strike, 'val') !== '0' && getAttr(strike, 'val') !== 'false') {
      html = `<s>${html}</s>`;
    }
    const vert = findChild(rPr, 'vertAlign');
    const vertVal = getAttr(vert, 'val');
    if (vertVal === 'superscript') html = `<sup>${html}</sup>`;
    if (vertVal === 'subscript') html = `<sub>${html}</sub>`;

    return html;
  };

  const renderParagraph = (pEl: Element): { html: string; listType: 'ul' | 'ol' | null } => {
    const pPr = findChild(pEl, 'pPr');
    const pStyle = getAttr(findChild(pPr, 'pStyle'), 'val') || '';
    const jc = getAttr(findChild(pPr, 'jc'), 'val');
    const spacing = findChild(pPr, 'spacing');
    const lineVal = getAttr(spacing, 'line');

    let tag = 'p';
    if (/^Heading1|^標題\s*1|^Title/i.test(pStyle)) tag = 'h1';
    else if (/^Heading2|^標題\s*2|^Subtitle/i.test(pStyle)) tag = 'h2';
    else if (/^Heading3|^標題\s*3/i.test(pStyle)) tag = 'h3';
    else if (/^Heading4|^標題\s*4/i.test(pStyle)) tag = 'h4';

    const pStyles: string[] = [];
    if (jc === 'center') pStyles.push('text-align: center');
    else if (jc === 'right' || jc === 'end') pStyles.push('text-align: right');
    else if (jc === 'both' || jc === 'distribute') pStyles.push('text-align: justify');

    if (lineVal) {
      const ratio = Math.round((parseInt(lineVal, 10) / 240) * 100) / 100;
      if (ratio >= 1 && ratio <= 3) pStyles.push(`line-height: ${ratio}`);
    }

    let inner = '';
    for (let i = 0; i < pEl.children.length; i++) {
      const ch = pEl.children[i];
      if (ch.localName === 'r') {
        inner += renderRun(ch);
      } else if (ch.localName === 'hyperlink') {
        const rId = ch.getAttributeNS(R_NS, 'id') || ch.getAttribute('r:id');
        const href = rId ? relsMap[rId] : '#';
        let linkInner = '';
        for (const r of findChildren(ch, 'r')) linkInner += renderRun(r);
        inner += `<a href="${escapeHtml(href || '#')}">${linkInner}</a>`;
      }
    }

    // Check list numbering
    const numPr = findChild(pPr, 'numPr');
    let listType: 'ul' | 'ol' | null = null;
    if (numPr) {
      const numId = getAttr(findChild(numPr, 'numId'), 'val');
      if (numId && numId !== '0') {
        listType = numIdToOrdered[numId] ? 'ol' : 'ul';
      }
    }

    const styleAttr = pStyles.length > 0 ? ` style="${pStyles.join('; ')}"` : '';
    if (listType) {
      return { html: `<li><p${styleAttr}>${inner || '<br />'}</p></li>`, listType };
    }
    return { html: `<${tag}${styleAttr}>${inner || '<br />'}</${tag}>`, listType: null };
  };

  const renderTable = (tblEl: Element): string => {
    const rows = findChildren(tblEl, 'tr');
    const rowHtmls = rows.map((tr, rIdx) => {
      const cells = findChildren(tr, 'tc');
      const cellHtmls = cells.map((tc) => {
        const tcPr = findChild(tc, 'tcPr');
        const gridSpan = parseInt(getAttr(findChild(tcPr, 'gridSpan'), 'val') || '1', 10);
        const shd = findChild(tcPr, 'shd');
        const fill = getAttr(shd, 'fill');
        const style =
          fill && fill !== 'auto' && /^[0-9a-fA-F]{6}$/.test(fill)
            ? ` style="background-color: #${fill}"`
            : '';
        const colspanAttr = gridSpan > 1 ? ` colspan="${gridSpan}"` : '';
        const cellParagraphs = findChildren(tc, 'p').map((p) => renderParagraph(p).html).join('');
        const tag = rIdx === 0 ? 'th' : 'td';
        return `<${tag}${colspanAttr}${style}>${cellParagraphs || '<p></p>'}</${tag}>`;
      });
      return `<tr>${cellHtmls.join('')}</tr>`;
    });
    return `<table><tbody>${rowHtmls.join('')}</tbody></table>`;
  };

  const outputParts: string[] = [];
  let currentList: 'ul' | 'ol' | null = null;
  let listItems: string[] = [];

  const flushList = () => {
    if (currentList && listItems.length > 0) {
      outputParts.push(`<${currentList}>${listItems.join('')}</${currentList}>`);
    }
    currentList = null;
    listItems = [];
  };

  for (let i = 0; i < body.children.length; i++) {
    const ch = body.children[i];
    if (ch.localName === 'p') {
      const res = renderParagraph(ch);
      if (res.listType) {
        if (currentList && currentList !== res.listType) flushList();
        currentList = res.listType;
        listItems.push(res.html);
      } else {
        flushList();
        outputParts.push(res.html);
      }
    } else if (ch.localName === 'tbl') {
      flushList();
      outputParts.push(renderTable(ch));
    }
  }
  flushList();

  return {
    html: outputParts.join('\n') || '<p></p>',
    pageSetup,
    rawDocxBuffer: buffer,
  };
}

/* ==================== HIGH-FIDELITY DOCX EXPORTER ==================== */

function cssColorToHex(color?: string | null): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.slice(1).toUpperCase();
  if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
    return (
      trimmed[1] + trimmed[1] + trimmed[2] + trimmed[2] + trimmed[3] + trimmed[3]
    ).toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
  if (rgbMatch) {
    const hex = [rgbMatch[1], rgbMatch[2], rgbMatch[3]]
      .map((n) => parseInt(n, 10).toString(16).padStart(2, '0'))
      .join('');
    return hex.toUpperCase();
  }
  return undefined;
}

function parsePtSize(sizeStr?: string | null): number | undefined {
  if (!sizeStr) return undefined;
  const ptMatch = sizeStr.match(/([\d.]+)\s*pt/i);
  if (ptMatch) return Math.round(parseFloat(ptMatch[1]) * 2); // OOXML half-points
  const pxMatch = sizeStr.match(/([\d.]+)\s*px/i);
  if (pxMatch) return Math.round(parseFloat(pxMatch[1]) * 0.75 * 2);
  return undefined;
}

function dataUrlToUint8Array(dataUrl: string): Uint8Array | null {
  const parts = dataUrl.split(',');
  if (parts.length < 2) return null;
  try {
    const bin = atob(parts[1]);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    return arr;
  } catch {
    return null;
  }
}

interface InheritedRunStyle {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  subScript?: boolean;
  superScript?: boolean;
  color?: string;
  size?: number;
  font?: string;
  shadingFill?: string;
}

function collectRuns(node: Node, inherited: InheritedRunStyle): (TextRun | ImageRun)[] {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.textContent || '';
    if (!text) return [];
    const fontName = inherited.font || 'PingFang TC';
    return [
      new TextRun({
        text,
        bold: inherited.bold,
        italics: inherited.italics,
        underline: inherited.underline ? { type: UnderlineType.SINGLE } : undefined,
        strike: inherited.strike,
        subScript: inherited.subScript,
        superScript: inherited.superScript,
        color: inherited.color,
        size: inherited.size || 22, // 11pt default
        font: {
          name: fontName,
          eastAsia: fontName,
          ascii: fontName,
          hAnsi: fontName,
        },
        shading: inherited.shadingFill
          ? { type: ShadingType.CLEAR, color: 'auto', fill: inherited.shadingFill }
          : undefined,
      }),
    ];
  }

  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const el = node as HTMLElement;
  const tag = el.tagName.toLowerCase();

  if (tag === 'br') {
    return [new TextRun({ break: 1 })];
  }

  if (tag === 'img') {
    const src = el.getAttribute('src');
    if (src && src.startsWith('data:image/')) {
      const bytes = dataUrlToUint8Array(src);
      if (bytes) {
        return [
          new ImageRun({
            data: bytes,
            transformation: { width: 420, height: 260 },
          }),
        ];
      }
    }
    return [];
  }

  const next: InheritedRunStyle = { ...inherited };
  if (tag === 'strong' || tag === 'b') next.bold = true;
  if (tag === 'em' || tag === 'i') next.italics = true;
  if (tag === 'u') next.underline = true;
  if (tag === 's' || tag === 'del') next.strike = true;
  if (tag === 'sub') next.subScript = true;
  if (tag === 'sup') next.superScript = true;
  if (tag === 'mark') {
    next.shadingFill = cssColorToHex(el.style.backgroundColor || el.getAttribute('data-color')) || 'FFFF00';
  }
  if (el.style.color) {
    const hex = cssColorToHex(el.style.color);
    if (hex) next.color = hex;
  }
  if (el.style.fontSize) {
    const hp = parsePtSize(el.style.fontSize);
    if (hp) next.size = hp;
  }
  if (el.style.fontFamily) {
    next.font = el.style.fontFamily.replace(/['"]/g, '').split(',')[0].trim();
  }

  const out: (TextRun | ImageRun)[] = [];
  el.childNodes.forEach((child) => {
    out.push(...collectRuns(child, next));
  });
  return out;
}

function getAlignment(el: HTMLElement): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const align = el.style.textAlign;
  if (align === 'center') return AlignmentType.CENTER;
  if (align === 'right') return AlignmentType.RIGHT;
  if (align === 'justify') return AlignmentType.JUSTIFIED;
  return AlignmentType.LEFT;
}

function convertBlockElement(el: HTMLElement): (Paragraph | Table)[] {
  const tag = el.tagName.toLowerCase();

  if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
    const headingMap = {
      h1: { level: HeadingLevel.HEADING_1, size: 44, color: '185ABD' },
      h2: { level: HeadingLevel.HEADING_2, size: 32, color: '1E3A8A' },
      h3: { level: HeadingLevel.HEADING_3, size: 26, color: '1F2937' },
      h4: { level: HeadingLevel.HEADING_4, size: 24, color: '374151' },
    }[tag];

    const runs = collectRuns(el, {
      bold: true,
      size: headingMap.size,
      color: headingMap.color,
    });
    return [
      new Paragraph({
        heading: headingMap.level,
        alignment: getAlignment(el),
        spacing: { before: 200, after: 120 },
        children: runs.length > 0 ? runs : [new TextRun('')],
      }),
    ];
  }

  if (tag === 'hr') {
    return [
      new Paragraph({
        border: {
          bottom: { color: 'D1D5DB', size: 8, style: BorderStyle.SINGLE, space: 1 },
        },
        spacing: { before: 120, after: 160 },
      }),
    ];
  }

  if (tag === 'blockquote') {
    const runs = collectRuns(el, { italics: true, color: '374151' });
    return [
      new Paragraph({
        indent: { left: 480 },
        border: {
          left: { color: '185ABD', size: 18, style: BorderStyle.SINGLE, space: 10 },
        },
        shading: { type: ShadingType.CLEAR, color: 'auto', fill: 'F8FAFC' },
        spacing: { before: 120, after: 140 },
        children: runs,
      }),
    ];
  }

  if (tag === 'ul' || tag === 'ol') {
    const paragraphs: Paragraph[] = [];
    const items = Array.from(el.children).filter((c) => c.tagName.toLowerCase() === 'li');
    for (const li of items) {
      const runs = collectRuns(li, {});
      paragraphs.push(
        new Paragraph({
          bullet: tag === 'ul' ? { level: 0 } : undefined,
          numbering: tag === 'ol' ? { reference: 'macoffice-ordered', level: 0 } : undefined,
          spacing: { after: 80, line: 340 },
          children: runs.length > 0 ? runs : [new TextRun('')],
        })
      );
    }
    return paragraphs;
  }

  if (tag === 'table') {
    const trList = Array.from(el.querySelectorAll('tr'));
    const docxRows = trList.map((tr) => {
      const cells = Array.from(tr.children).filter(
        (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th'
      ) as HTMLElement[];

      return new TableRow({
        children: cells.map((cell) => {
          const isTh = cell.tagName.toLowerCase() === 'th';
          const colSpan = parseInt(cell.getAttribute('colspan') || '1', 10);
          const bgHex =
            cssColorToHex(cell.style.backgroundColor) || (isTh ? 'E8F0FE' : undefined);
          const cellRuns = collectRuns(cell, isTh ? { bold: true, color: '1E3A8A' } : {});
          return new TableCell({
            columnSpan: colSpan > 1 ? colSpan : undefined,
            shading: bgHex
              ? { type: ShadingType.CLEAR, color: 'auto', fill: bgHex }
              : undefined,
            margins: { top: 90, bottom: 90, left: 130, right: 130 },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 4, color: '9CA3AF' },
              bottom: { style: BorderStyle.SINGLE, size: 4, color: '9CA3AF' },
              left: { style: BorderStyle.SINGLE, size: 4, color: '9CA3AF' },
              right: { style: BorderStyle.SINGLE, size: 4, color: '9CA3AF' },
            },
            children: [
              new Paragraph({
                children: cellRuns.length > 0 ? cellRuns : [new TextRun('')],
              }),
            ],
          });
        }),
      });
    });

    if (docxRows.length === 0) return [];
    return [
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: docxRows,
      }),
    ];
  }

  // Default paragraph
  const lh = el.style.lineHeight ? Math.round(parseFloat(el.style.lineHeight) * 240) : 360;
  const runs = collectRuns(el, {});
  return [
    new Paragraph({
      alignment: getAlignment(el),
      spacing: { after: 140, line: Number.isNaN(lh) ? 360 : lh },
      children: runs.length > 0 ? runs : [new TextRun('')],
    }),
  ];
}

export async function exportWordToDocx(state: WordDocumentState): Promise<Uint8Array> {
  const parser = new DOMParser();
  const docDom = parser.parseFromString(`<body>${state.html}</body>`, 'text/html');
  const children: (Paragraph | Table)[] = [];

  Array.from(docDom.body.children).forEach((el) => {
    children.push(...convertBlockElement(el as HTMLElement));
  });

  if (children.length === 0) {
    children.push(new Paragraph({ children: [new TextRun('')] }));
  }

  const sizeMm =
    state.pageSetup.size === 'Letter'
      ? { w: 215.9, h: 279.4 }
      : state.pageSetup.size === 'B5'
        ? { w: 176, h: 250 }
        : { w: 210, h: 297 };

  const isLandscape = state.pageSetup.orientation === 'landscape';

  const doc = new Document({
    numbering: {
      config: [
        {
          reference: 'macoffice-ordered',
          levels: [
            {
              level: 0,
              format: LevelFormat.DECIMAL,
              text: '%1.',
              alignment: AlignmentType.START,
              style: { paragraph: { indent: { left: 720, hanging: 360 } } },
            },
          ],
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: convertMillimetersToTwip(isLandscape ? sizeMm.h : sizeMm.w),
              height: convertMillimetersToTwip(isLandscape ? sizeMm.w : sizeMm.h),
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: {
              top: convertMillimetersToTwip(state.pageSetup.margins.top),
              right: convertMillimetersToTwip(state.pageSetup.margins.right),
              bottom: convertMillimetersToTwip(state.pageSetup.margins.bottom),
              left: convertMillimetersToTwip(state.pageSetup.margins.left),
            },
          },
        },
        headers: state.pageSetup.headerText
          ? {
              default: new Header({
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [
                      new TextRun({
                        text: state.pageSetup.headerText,
                        size: 18,
                        color: '6B7280',
                        font: 'PingFang TC',
                      }),
                    ],
                  }),
                ],
              }),
            }
          : undefined,
        footers:
          state.pageSetup.footerText || state.pageSetup.showPageNumbers
            ? {
                default: new Footer({
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        ...(state.pageSetup.footerText
                          ? [
                              new TextRun({
                                text: `${state.pageSetup.footerText}   `,
                                size: 18,
                                color: '6B7280',
                                font: 'PingFang TC',
                              }),
                            ]
                          : []),
                        ...(state.pageSetup.showPageNumbers
                          ? [
                              new TextRun({ text: '第 ', size: 18, color: '6B7280' }),
                              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '6B7280' }),
                              new TextRun({ text: ' 頁', size: 18, color: '6B7280' }),
                            ]
                          : []),
                      ],
                    }),
                  ],
                }),
              }
            : undefined,
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const ab = await blob.arrayBuffer();
  return new Uint8Array(ab);
}
