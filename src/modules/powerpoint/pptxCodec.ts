import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import {
  PptPresentationData,
  PptSlide,
  ShapeKind,
  SlideAspect,
  SlideElement,
} from '../../types/office';
import { getSlideDimensions, pxToInX, pxToInY } from './pptModel';

const P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function stripHash(hex?: string): string {
  if (!hex || hex === 'transparent') return 'FFFFFF';
  return hex.replace(/^#/, '').toUpperCase().slice(0, 6);
}

function findFirst(parent: Element | Document | null, ns: string, local: string): Element | null {
  if (!parent) return null;
  const list = parent.getElementsByTagNameNS(ns, local);
  return list.length > 0 ? list[0] : null;
}

function resolveColor(node: Element | null, themeColors: Record<string, string>): string | undefined {
  if (!node) return undefined;
  const srgb = findFirst(node, A_NS, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) return `#${val}`;
  }
  const scheme = findFirst(node, A_NS, 'schemeClr');
  if (scheme) {
    const key = scheme.getAttribute('val') || '';
    if (themeColors[key]) return themeColors[key];
    if (key === 'tx1' || key === 'dk1') return '#111827';
    if (key === 'bg1' || key === 'lt1') return '#ffffff';
  }
  return undefined;
}

function mapPrstGeom(prst: string | null): ShapeKind {
  switch (prst) {
    case 'roundRect':
    case 'snipRoundRect':
      return 'roundRect';
    case 'ellipse':
      return 'ellipse';
    case 'triangle':
    case 'rtTriangle':
      return 'triangle';
    case 'rightArrow':
    case 'arrow':
      return 'arrowRight';
    case 'line':
    case 'straightConnector1':
      return 'line';
    case 'star5':
    case 'star4':
      return 'star';
    default:
      return 'rect';
  }
}

/**
 * High-Fidelity OOXML .pptx Importer
 * Parses exact EMU slide dimensions & element coordinates, theme colors,
 * text formatting, shapes, embedded media images, tables, backgrounds, and speaker notes.
 */
export async function importPptxBuffer(buffer: Uint8Array): Promise<PptPresentationData> {
  const zip = await JSZip.loadAsync(buffer);
  const parser = new DOMParser();

  // 1. Parse presentation.xml for slide size and slide ordering
  const presXmlStr = await zip.file('ppt/presentation.xml')?.async('string');
  if (!presXmlStr) {
    throw new Error('無效的 .pptx 檔案：找不到 ppt/presentation.xml');
  }
  const presDoc = parser.parseFromString(presXmlStr, 'application/xml');

  let slideCxEmu = 12192000; // default 16:9 (13.333 in)
  let slideCyEmu = 6858000;  // 7.5 in
  const sldSz = findFirst(presDoc, P_NS, 'sldSz');
  if (sldSz) {
    slideCxEmu = parseInt(sldSz.getAttribute('cx') || '12192000', 10);
    slideCyEmu = parseInt(sldSz.getAttribute('cy') || '6858000', 10);
  }
  const aspectRatio = slideCxEmu / Math.max(1, slideCyEmu);
  const aspect: SlideAspect = aspectRatio < 1.5 ? '4:3' : '16:9';
  const dims = getSlideDimensions(aspect);

  const emuToX = (emu: number) => Math.round((emu / slideCxEmu) * dims.widthPx);
  const emuToY = (emu: number) => Math.round((emu / slideCyEmu) * dims.heightPx);

  // 2. Parse theme1.xml colors
  const themeColors: Record<string, string> = {};
  const themeXmlStr = await zip.file('ppt/theme/theme1.xml')?.async('string');
  if (themeXmlStr) {
    const themeDoc = parser.parseFromString(themeXmlStr, 'application/xml');
    const clrScheme = findFirst(themeDoc, A_NS, 'clrScheme');
    if (clrScheme) {
      for (let i = 0; i < clrScheme.children.length; i++) {
        const ch = clrScheme.children[i];
        const srgb = findFirst(ch, A_NS, 'srgbClr');
        const sys = findFirst(ch, A_NS, 'sysClr');
        const val = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
        if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
          themeColors[ch.localName] = `#${val}`;
        }
      }
    }
  }

  // 3. Resolve ordered slide paths via presentation.xml.rels
  const presRelsMap: Record<string, string> = {};
  const presRelsStr = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string');
  if (presRelsStr) {
    const relDoc = parser.parseFromString(presRelsStr, 'application/xml');
    const rels = relDoc.getElementsByTagName('Relationship');
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute('Id');
      const target = rels[i].getAttribute('Target');
      if (id && target) presRelsMap[id] = target;
    }
  }

  const slidePaths: string[] = [];
  const sldIds = presDoc.getElementsByTagNameNS(P_NS, 'sldId');
  for (let i = 0; i < sldIds.length; i++) {
    const rId = sldIds[i].getAttributeNS(R_NS, 'id') || sldIds[i].getAttribute('r:id');
    if (rId && presRelsMap[rId]) {
      const target = presRelsMap[rId];
      slidePaths.push(target.startsWith('ppt/') ? target : `ppt/${target.replace(/^\/+/, '')}`);
    }
  }

  // Fallback: scan ppt/slides/slide*.xml
  if (slidePaths.length === 0) {
    Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = parseInt(a.match(/slide(\d+)/)?.[1] || '0', 10);
        const nb = parseInt(b.match(/slide(\d+)/)?.[1] || '0', 10);
        return na - nb;
      })
      .forEach((p) => slidePaths.push(p));
  }

  const slides: PptSlide[] = [];

  for (let sIdx = 0; sIdx < slidePaths.length; sIdx++) {
    const sPath = slidePaths[sIdx];
    const sXmlStr = await zip.file(sPath)?.async('string');
    if (!sXmlStr) continue;
    const sDoc = parser.parseFromString(sXmlStr, 'application/xml');

    // Slide rels for images & notes
    const relsPath = sPath.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
    const slideRels: Record<string, string> = {};
    const sRelsStr = await zip.file(relsPath)?.async('string');
    if (sRelsStr) {
      const rDoc = parser.parseFromString(sRelsStr, 'application/xml');
      const rels = rDoc.getElementsByTagName('Relationship');
      for (let i = 0; i < rels.length; i++) {
        const id = rels[i].getAttribute('Id');
        const target = rels[i].getAttribute('Target');
        if (id && target) slideRels[id] = target;
      }
    }

    // Background color
    let bg = '#ffffff';
    const bgNode = findFirst(sDoc, P_NS, 'bg');
    if (bgNode) {
      const bgFill = findFirst(bgNode, A_NS, 'solidFill');
      const resolved = resolveColor(bgFill, themeColors);
      if (resolved) bg = resolved;
    }

    // Speaker notes
    let notes = '';
    for (const target of Object.values(slideRels)) {
      if (target.includes('notesSlides/')) {
        const notePath = `ppt/${target.replace(/^\.\.\//, '')}`;
        const noteStr = await zip.file(notePath)?.async('string');
        if (noteStr) {
          const nDoc = parser.parseFromString(noteStr, 'application/xml');
          const texts = Array.from(nDoc.getElementsByTagNameNS(A_NS, 't')).map(
            (t) => t.textContent || ''
          );
          notes = texts.join(' ').trim();
        }
      }
    }

    const elements: SlideElement[] = [];
    const spTree = findFirst(sDoc, P_NS, 'spTree');

    if (spTree) {
      for (let i = 0; i < spTree.children.length; i++) {
        const node = spTree.children[i];

        // Shapes & Text Boxes (p:sp)
        if (node.localName === 'sp') {
          const spPr = findFirst(node, P_NS, 'spPr');
          const xfrm = findFirst(spPr, A_NS, 'xfrm');
          const off = findFirst(xfrm, A_NS, 'off');
          const ext = findFirst(xfrm, A_NS, 'ext');

          const x = off ? emuToX(parseInt(off.getAttribute('x') || '0', 10)) : 60;
          const y = off ? emuToY(parseInt(off.getAttribute('y') || '0', 10)) : 60;
          const w = ext ? Math.max(24, emuToX(parseInt(ext.getAttribute('cx') || '1800000', 10))) : 300;
          const h = ext ? Math.max(20, emuToY(parseInt(ext.getAttribute('cy') || '600000', 10))) : 80;

          const prstGeom = findFirst(spPr, A_NS, 'prstGeom')?.getAttribute('prst') || null;
          const fillColor = resolveColor(findFirst(spPr, A_NS, 'solidFill'), themeColors);
          const lnNode = findFirst(spPr, A_NS, 'ln');
          const strokeColor = resolveColor(findFirst(lnNode, A_NS, 'solidFill'), themeColors);

          const txBody = findFirst(node, P_NS, 'txBody');
          const paragraphs = txBody ? Array.from(txBody.getElementsByTagNameNS(A_NS, 'p')) : [];
          const lines: string[] = [];
          let fontSize = 18;
          let fontFamily = 'PingFang TC';
          let bold = false;
          let italic = false;
          let underline = false;
          let textColor = '#111827';
          let align: 'left' | 'center' | 'right' = 'left';
          let hasBullet = false;

          paragraphs.forEach((pNode, pIdx) => {
            const pPr = findFirst(pNode, A_NS, 'pPr');
            if (pIdx === 0 && pPr) {
              const algn = pPr.getAttribute('algn');
              if (algn === 'ctr') align = 'center';
              else if (algn === 'r') align = 'right';
            }
            if (findFirst(pPr, A_NS, 'buChar') || findFirst(pPr, A_NS, 'buAutoNum')) {
              hasBullet = true;
            }
            const runs = Array.from(pNode.getElementsByTagNameNS(A_NS, 'r'));
            let line = '';
            runs.forEach((rNode, rIdx) => {
              const rPr = findFirst(rNode, A_NS, 'rPr');
              if (pIdx === 0 && rIdx === 0 && rPr) {
                const szAttr = rPr.getAttribute('sz');
                if (szAttr) fontSize = Math.max(9, Math.round(parseInt(szAttr, 10) / 100));
                if (rPr.getAttribute('b') === '1') bold = true;
                if (rPr.getAttribute('i') === '1') italic = true;
                if (rPr.getAttribute('u') && rPr.getAttribute('u') !== 'none') underline = true;
                const col = resolveColor(findFirst(rPr, A_NS, 'solidFill'), themeColors);
                if (col) textColor = col;
                const ea = findFirst(rPr, A_NS, 'ea')?.getAttribute('typeface');
                const latin = findFirst(rPr, A_NS, 'latin')?.getAttribute('typeface');
                if (ea || latin) fontFamily = ea || latin || 'PingFang TC';
              }
              const tNode = findFirst(rNode, A_NS, 't');
              if (tNode) line += tNode.textContent || '';
            });
            lines.push(line);
          });

          const text = lines.join('\n').trim();
          const isNonRectShape = prstGeom && prstGeom !== 'rect';

          if (isNonRectShape || (fillColor && !text)) {
            elements.push({
              id: `el-${sIdx}-${i}`,
              type: 'shape',
              shape: mapPrstGeom(prstGeom),
              x,
              y,
              w,
              h,
              fill: fillColor || '#185abd',
              stroke: strokeColor || 'transparent',
              strokeWidth: strokeColor ? 1.5 : 0,
              text: text || undefined,
              textColor,
              fontSize,
              bold,
            });
          } else if (text) {
            elements.push({
              id: `el-${sIdx}-${i}`,
              type: 'text',
              x,
              y,
              w,
              h,
              text,
              fontFamily,
              fontSize,
              bold,
              italic,
              underline,
              color: textColor,
              bgColor: fillColor,
              borderColor: strokeColor,
              borderWidth: strokeColor ? 1 : 0,
              align,
              bullet: hasBullet,
            });
          }
        }

        // Pictures (p:pic)
        if (node.localName === 'pic') {
          const spPr = findFirst(node, P_NS, 'spPr');
          const xfrm = findFirst(spPr, A_NS, 'xfrm');
          const off = findFirst(xfrm, A_NS, 'off');
          const ext = findFirst(xfrm, A_NS, 'ext');
          const blip = findFirst(node, A_NS, 'blip');
          const embedId = blip?.getAttributeNS(R_NS, 'embed') || blip?.getAttribute('r:embed');

          if (embedId && slideRels[embedId]) {
            const mediaRel = slideRels[embedId];
            const mediaPath = mediaRel.startsWith('ppt/')
              ? mediaRel
              : `ppt/${mediaRel.replace(/^\.\.\//, '')}`;
            const mediaFile = zip.file(mediaPath);
            if (mediaFile) {
              const b64 = await mediaFile.async('base64');
              const extName = mediaPath.split('.').pop()?.toLowerCase() || 'png';
              const mime =
                extName === 'jpg' || extName === 'jpeg'
                  ? 'image/jpeg'
                  : extName === 'gif'
                    ? 'image/gif'
                    : extName === 'webp'
                      ? 'image/webp'
                      : 'image/png';
              elements.push({
                id: `img-${sIdx}-${i}`,
                type: 'image',
                x: off ? emuToX(parseInt(off.getAttribute('x') || '0', 10)) : 80,
                y: off ? emuToY(parseInt(off.getAttribute('y') || '0', 10)) : 80,
                w: ext ? Math.max(40, emuToX(parseInt(ext.getAttribute('cx') || '2400000', 10))) : 320,
                h: ext ? Math.max(40, emuToY(parseInt(ext.getAttribute('cy') || '1800000', 10))) : 220,
                src: `data:${mime};base64,${b64}`,
              });
            }
          }
        }

        // Tables (p:graphicFrame -> a:tbl)
        if (node.localName === 'graphicFrame') {
          const tbl = findFirst(node, A_NS, 'tbl');
          if (tbl) {
            const xfrm = findFirst(node, P_NS, 'xfrm');
            const off = findFirst(xfrm, A_NS, 'off');
            const ext = findFirst(xfrm, A_NS, 'ext');
            const trNodes = Array.from(tbl.getElementsByTagNameNS(A_NS, 'tr'));
            const rows: string[][] = trNodes.map((tr) =>
              Array.from(tr.getElementsByTagNameNS(A_NS, 'tc')).map((tc) =>
                Array.from(tc.getElementsByTagNameNS(A_NS, 't'))
                  .map((t) => t.textContent || '')
                  .join('')
                  .trim()
              )
            );
            if (rows.length > 0) {
              elements.push({
                id: `tbl-${sIdx}-${i}`,
                type: 'table',
                x: off ? emuToX(parseInt(off.getAttribute('x') || '0', 10)) : 60,
                y: off ? emuToY(parseInt(off.getAttribute('y') || '0', 10)) : 120,
                w: ext ? Math.max(180, emuToX(parseInt(ext.getAttribute('cx') || '6000000', 10))) : 600,
                h: ext ? Math.max(80, emuToY(parseInt(ext.getAttribute('cy') || '2400000', 10))) : 220,
                rows,
                headerBg: '#185abd',
                headerColor: '#ffffff',
                cellBg: '#ffffff',
                altCellBg: '#f1f5f9',
                borderColor: '#cbd5e1',
                fontSize: 13,
              });
            }
          }
        }
      }
    }

    slides.push({
      id: `slide-${sIdx + 1}-${Date.now()}`,
      background: bg,
      transition: 'fade',
      notes,
      elements,
    });
  }

  if (slides.length === 0) {
    slides.push({
      id: `slide-1-${Date.now()}`,
      background: '#ffffff',
      transition: 'none',
      notes: '',
      elements: [],
    });
  }

  return {
    aspect,
    themeId: 'corporate-blue',
    slides,
    activeSlideId: slides[0].id,
  };
}

/**
 * High-Fidelity OOXML .pptx Exporter via PptxGenJS
 * Maps logical coordinates 1:1 into inches so PowerPoint for Mac / Windows renders with zero layout drift.
 */
export async function exportPptToPptx(presData: PptPresentationData): Promise<Uint8Array> {
  const pptx = new PptxGenJS();
  pptx.layout = presData.aspect === '4:3' ? 'LAYOUT_4x3' : 'LAYOUT_WIDE';
  pptx.author = 'MacOffice Studio';
  pptx.title = 'MacOffice Presentation';

  const shapeTypeMap: Record<ShapeKind, PptxGenJS.ShapeType> = {
    rect: pptx.ShapeType.rect,
    roundRect: pptx.ShapeType.roundRect,
    ellipse: pptx.ShapeType.ellipse,
    triangle: pptx.ShapeType.triangle,
    arrowRight: pptx.ShapeType.rightArrow,
    line: pptx.ShapeType.line,
    star: pptx.ShapeType.star5,
  };

  for (const slideData of presData.slides) {
    const slide = pptx.addSlide();
    slide.background = { color: stripHash(slideData.background) };

    if (slideData.notes) {
      slide.addNotes(slideData.notes);
    }

    for (const el of slideData.elements) {
      const x = pxToInX(el.x, presData.aspect);
      const y = pxToInY(el.y, presData.aspect);
      const w = Math.max(0.15, pxToInX(el.w, presData.aspect));
      const h = Math.max(0.1, pxToInY(el.h, presData.aspect));

      if (el.type === 'text') {
        const lines = el.text.split('\n');
        const textProps: PptxGenJS.TextProps[] = lines.map((line, idx) => ({
          text: line,
          options: {
            breakLine: idx < lines.length - 1,
            bullet: el.bullet ? true : undefined,
          },
        }));

        slide.addText(textProps, {
          x,
          y,
          w,
          h,
          fontFace: el.fontFamily || 'PingFang TC',
          fontSize: el.fontSize,
          bold: Boolean(el.bold),
          italic: Boolean(el.italic),
          underline: el.underline ? { style: 'sng' } : undefined,
          color: stripHash(el.color),
          align: el.align,
          valign: el.valign || 'top',
          fill: el.bgColor && el.bgColor !== 'transparent' ? { color: stripHash(el.bgColor) } : undefined,
          line:
            el.borderColor && el.borderWidth
              ? { color: stripHash(el.borderColor), width: el.borderWidth }
              : undefined,
          rotate: el.rotation || 0,
          margin: 4,
        });
      } else if (el.type === 'shape') {
        const sType = shapeTypeMap[el.shape] || pptx.ShapeType.rect;
        if (el.text) {
          slide.addText(el.text, {
            shape: sType,
            x,
            y,
            w,
            h,
            fill: el.fill && el.fill !== 'transparent' ? { color: stripHash(el.fill) } : undefined,
            line:
              el.stroke && el.stroke !== 'transparent' && el.strokeWidth > 0
                ? { color: stripHash(el.stroke), width: el.strokeWidth }
                : undefined,
            color: stripHash(el.textColor || '#ffffff'),
            fontSize: el.fontSize || 16,
            bold: Boolean(el.bold),
            align: 'center',
            valign: 'middle',
            rotate: el.rotation || 0,
          });
        } else {
          slide.addShape(sType, {
            x,
            y,
            w,
            h,
            fill: el.fill && el.fill !== 'transparent' ? { color: stripHash(el.fill) } : undefined,
            line:
              el.stroke && el.stroke !== 'transparent' && el.strokeWidth > 0
                ? { color: stripHash(el.stroke), width: el.strokeWidth }
                : undefined,
            rotate: el.rotation || 0,
          });
        }
      } else if (el.type === 'image') {
        slide.addImage({
          data: el.src,
          x,
          y,
          w,
          h,
          rotate: el.rotation || 0,
        });
      } else if (el.type === 'table') {
        const tableRows: PptxGenJS.TableRow[] = el.rows.map((row, rIdx) =>
          row.map((cellText) => ({
            text: cellText,
            options: {
              fill: {
                color: stripHash(
                  rIdx === 0 ? el.headerBg : rIdx % 2 === 1 ? el.cellBg : el.altCellBg
                ),
              },
              color: stripHash(rIdx === 0 ? el.headerColor : '#1f2937'),
              bold: rIdx === 0,
              fontSize: el.fontSize || 12,
              fontFace: 'PingFang TC',
              valign: 'middle' as const,
            },
          }))
        );
        slide.addTable(tableRows, {
          x,
          y,
          w,
          h,
          border: { type: 'solid', pt: 1, color: stripHash(el.borderColor) },
        });
      } else if (el.type === 'chart') {
        const chartType =
          el.chartType === 'line'
            ? pptx.ChartType.line
            : el.chartType === 'pie'
              ? pptx.ChartType.pie
              : pptx.ChartType.bar;
        const chartData = el.series.map((s) => ({
          name: s.name,
          labels: el.categories,
          values: s.values,
        }));
        slide.addChart(chartType, chartData, {
          x,
          y,
          w,
          h,
          showTitle: true,
          title: el.title,
          chartColors: el.series.map((s) => stripHash(s.color)),
          showLegend: true,
          legendPos: 'b',
        });
      }
    }
  }

  const out = (await pptx.write({ outputType: 'uint8array' })) as Uint8Array;
  return out;
}
