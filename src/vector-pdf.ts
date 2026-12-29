import PizZip from 'pizzip';
import fontkit from '@pdf-lib/fontkit';
import {
  PDFDocument,
  rgb,
  pushGraphicsState,
  popGraphicsState,
  setTextRenderingMode,
  setLineWidth,
  setStrokingRgbColor,
  TextRenderingMode,
  moveTo,
  lineTo,
  closePath,
  clip,
  endPath,
  type PDFFont,
  type PDFImage,
  type PDFPage,
  type RGB,
} from 'pdf-lib';

/** 模拟加粗的描边宽度（相对字号）；字符步进同步补偿同宽，避免字挤在一起 */
const BOLD_STROKE_RATIO = 0.03;

/**
 * 纯前端矢量 PDF 渲染：解析生成的 Word 模板（段落/字体/字号/颜色/下划线/行距/缩进/对齐/图片/文本框/红框），
 * 用 pdf-lib 直接绘制成矢量文本 PDF（文字可选中、可搜索）。
 */

const BLACK: RGB = rgb(0, 0, 0);
const EMU_PER_PT = 12700;
const TWIP_PER_PT = 20;

interface RunStyle {
  fontName: string;
  size: number;
  bold: boolean;
  color: RGB;
  underline: boolean;
  raise: number;
}

interface ImageSrcRect {
  l: number;
  t: number;
  r: number;
  b: number;
}

type Run =
  | { type: 'text'; text: string; style: RunStyle }
  | { type: 'image'; rId: string; width: number; height: number; src: ImageSrcRect };

interface ParaStyle {
  align: 'left' | 'center' | 'right' | 'both';
  before: number;
  after: number;
  lineRule: 'auto' | 'exact';
  lineVal: number;
  leftInd: number;
  firstLineInd: number;
}

interface Para {
  style: ParaStyle;
  runs: Run[];
}

interface DocLayout {
  pageW: number;
  pageH: number;
  area: { x: number; yTop: number; w: number; h: number };
  frame: { x: number; yTop: number; w: number; h: number; lineWidth: number; color: RGB } | null;
  paras: Para[];
  baseSize: number;
  imageBytes: Map<string, { bytes: Uint8Array; kind: 'png' | 'jpg' }>;
}

// ---------------- XML 基础工具 ----------------

function unescapeXml(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function hexToRgb(hex: string): RGB {
  const h = hex.replace('#', '').trim();
  if (h.length !== 6) return BLACK;
  const r = parseInt(h.slice(0, 2), 16) / 255;
  const g = parseInt(h.slice(2, 4), 16) / 255;
  const b = parseInt(h.slice(4, 6), 16) / 255;
  if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) return BLACK;
  return rgb(r, g, b);
}

// ---------------- 样式解析 ----------------

function parseRunProps(rPrXml: string, base: RunStyle): RunStyle {
  const s: RunStyle = { ...base };
  if (!rPrXml) return s;
  // 忽略修订记录里的属性（w:rPrChange 中可能残留旧的下划线/字体，不应生效）
  const clean = rPrXml.replace(/<w:rPrChange[\s\S]*?<\/w:rPrChange>/g, '');
  const rFonts = clean.match(/<w:rFonts[^>]*\/>/)?.[0] ?? '';
  const eastAsia = rFonts.match(/w:eastAsia="([^"]*)"/)?.[1];
  const ascii = rFonts.match(/w:ascii="([^"]*)"/)?.[1];
  const cand = (eastAsia && eastAsia !== 'zh-CN' ? eastAsia : '') || ascii || '';
  if (cand) s.fontName = cand;
  const sz = clean.match(/<w:sz w:val="(\d+)"/);
  if (sz) s.size = Number(sz[1]) / 2;
  const b = clean.match(/<w:b(\s+w:val="([^"]*)")?\s*\/>/);
  if (b) {
    const val = b[2];
    s.bold = val === undefined || val === '1' || val === 'true' || val === 'on';
  }
  const color = clean.match(/<w:color w:val="([0-9A-Fa-f]{6})"/);
  if (color) s.color = hexToRgb(color[1]);
  const u = clean.match(/<w:u w:val="([^"]*)"/);
  if (u) s.underline = u[1] !== 'none';
  else if (/<w:u\s*\/>/.test(clean)) s.underline = true;
  const pos = clean.match(/<w:position w:val="(-?\d+)"/);
  if (pos) s.raise = Number(pos[1]) / 2;
  return s;
}

function parseParagraph(pXml: string, base: RunStyle, defaultLeftInd: number): Para {
  const pPr = pXml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
  const style: ParaStyle = {
    align: 'left',
    before: 0,
    after: 0,
    lineRule: 'auto',
    lineVal: 240,
    leftInd: defaultLeftInd,
    firstLineInd: 0,
  };
  const spacing = pPr.match(/<w:spacing[^>]*\/>/)?.[0] ?? '';
  let beforeLines: number | undefined;
  let afterLines: number | undefined;
  if (spacing) {
    const before = spacing.match(/w:before="(\d+)"/);
    const after = spacing.match(/w:after="(\d+)"/);
    const line = spacing.match(/w:line="(\d+)"/);
    const rule = spacing.match(/w:lineRule="(auto|exact|atLeast)"/);
    const bl = spacing.match(/w:beforeLines="(\d+)"/);
    const al = spacing.match(/w:afterLines="(\d+)"/);
    if (before) style.before = Number(before[1]) / TWIP_PER_PT;
    if (after) style.after = Number(after[1]) / TWIP_PER_PT;
    if (bl) beforeLines = Number(bl[1]);
    if (al) afterLines = Number(al[1]);
    if (line) style.lineVal = Number(line[1]);
    if (rule) style.lineRule = rule[1] === 'exact' ? 'exact' : 'auto';
  }
  const ind = pPr.match(/<w:ind[^>]*\/>/)?.[0] ?? '';
  if (ind) {
    const left = ind.match(/w:left="(\d+)"/);
    const first = ind.match(/w:firstLine="(\d+)"/);
    if (left) style.leftInd = Number(left[1]) / TWIP_PER_PT;
    if (first) style.firstLineInd = Number(first[1]) / TWIP_PER_PT;
  }
  const jc = pPr.match(/<w:jc w:val="([^"]*)"/);
  if (jc) {
    const v = jc[1];
    if (v === 'center') style.align = 'center';
    else if (v === 'right' || v === 'end') style.align = 'right';
    else if (v === 'both' || v === 'justify') style.align = 'both';
  }

  const runs: Run[] = [];
  const runRe = /<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g;
  let m: RegExpExecArray | null;
  while ((m = runRe.exec(pXml))) {
    const rXml = m[0];
    const rPr = rXml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '';
    const st = parseRunProps(rPr, base);
    if (/<w:drawing>/.test(rXml)) {
      const inline = rXml.match(/<wp:inline[\s\S]*?<\/wp:inline>/)?.[0] ?? '';
      const ext = inline.match(/<wp:extent cx="(\d+)" cy="(\d+)"/);
      const embed = inline.match(/r:embed="([^"]+)"/);
      if (ext && embed) {
        // Word 图片裁剪参数 a:srcRect（单位 1/1000 %）；无则全图为 0
        const rect = inline.match(/<a:srcRect([^>]*)\/>/)?.[1] ?? '';
        const num = (n: string): number => Number(rect.match(new RegExp(n + '="(-?\\d+)"'))?.[1] ?? 0) / 100000;
        runs.push({
          type: 'image',
          rId: embed[1],
          width: Number(ext[1]) / EMU_PER_PT,
          height: Number(ext[2]) / EMU_PER_PT,
          src: { l: num('l'), t: num('t'), r: num('r'), b: num('b') },
        });
      }
      continue;
    }
    let text = '';
    const tRe = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
    let t: RegExpExecArray | null;
    while ((t = tRe.exec(rXml))) text += unescapeXml(t[1]);
    if (text.length > 0) runs.push({ type: 'text', text, style: st });
  }
  // 模板中 beforeLines/afterLines（标题 0.5 行）在 Word 实际渲染中未生效（实测标题行顶=文本区顶），按实测置 0
  if (beforeLines !== undefined) style.before = 0;
  if (afterLines !== undefined) style.after = 0;
  return { style, runs };
}

function readAnchorOffset(innerXml: string): { off: number; align: string | null } {
  const off = innerXml.match(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/);
  if (off) return { off: Number(off[1]), align: null };
  const align = innerXml.match(/<wp:align>([a-zA-Z]+)<\/wp:align>/)?.[1] ?? null;
  return { off: 0, align };
}

function parseLayout(data: Uint8Array): DocLayout {
  const zip = new PizZip(data);
  const docXml = zip.file('word/document.xml')?.asText() ?? '';
  if (!docXml) throw new Error('模板解析失败：不是有效的 Word 文档');
  const stylesXml = zip.file('word/styles.xml')?.asText() ?? '';

  // 默认样式：docDefaults → Normal
  let base: RunStyle = { fontName: '黑体', size: 10.5, bold: false, color: BLACK, underline: false, raise: 0 };
  const docDef = stylesXml.match(/<w:docDefaults>[\s\S]*?<\/w:docDefaults>/)?.[0] ?? '';
  const docDefRPr = docDef.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '';
  if (docDefRPr) base = parseRunProps(docDefRPr, base);
  const defaultStyle = stylesXml.match(/<w:style [^>]*w:default="1"[^>]*>[\s\S]*?<\/w:style>/)?.[0] ?? '';
  const defRPr = defaultStyle.match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] ?? '';
  if (defRPr) base = parseRunProps(defRPr, base);
  // Normal 样式默认左缩进（段落未显式覆盖时继承，如落款两行）
  const defPPr = defaultStyle.match(/<w:pPr>[\s\S]*?<\/w:pPr>/)?.[0] ?? '';
  const defInd = defPPr.match(/<w:ind[^>]*\/>/)?.[0] ?? '';
  const defaultLeftInd = Number(defInd.match(/w:left="(\d+)"/)?.[1] ?? 0) / TWIP_PER_PT;

  // 页面尺寸与页边距
  const sect = docXml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/)?.[0] ?? '';
  const pgSz = sect.match(/<w:pgSz[^>]*\/>/)?.[0] ?? '';
  const wTw = Number(pgSz.match(/w:w="(\d+)"/)?.[1] ?? 16838);
  const hTw = Number(pgSz.match(/w:h="(\d+)"/)?.[1] ?? 11906);
  const pageW = wTw / TWIP_PER_PT;
  const pageH = hTw / TWIP_PER_PT;
  const pgMar = sect.match(/<w:pgMar[^>]*\/>/)?.[0] ?? '';
  const mTop = Number(pgMar.match(/w:top="(\d+)"/)?.[1] ?? 1440) / TWIP_PER_PT;
  const mRight = Number(pgMar.match(/w:right="(\d+)"/)?.[1] ?? 1440) / TWIP_PER_PT;
  const mBottom = Number(pgMar.match(/w:bottom="(\d+)"/)?.[1] ?? 1440) / TWIP_PER_PT;
  const mLeft = Number(pgMar.match(/w:left="(\d+)"/)?.[1] ?? 1440) / TWIP_PER_PT;

  let area: DocLayout['area'] | null = null;
  let frame: DocLayout['frame'] = null;
  const bodyInner = docXml.match(/<w:body>([\s\S]*)<\/w:body>/)?.[1] ?? '';
  let parasSource = bodyInner;

  const anchors = docXml.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/g) ?? [];
  for (const a of anchors) {
    const posH = a.match(/<wp:positionH[^>]*relativeFrom="([^"]+)"[^>]*>([\s\S]*?)<\/wp:positionH>/);
    const posV = a.match(/<wp:positionV[^>]*relativeFrom="([^"]+)"[^>]*>([\s\S]*?)<\/wp:positionV>/);
    const ext = a.match(/<wp:extent cx="(\d+)" cy="(\d+)"/);
    if (!ext) continue;
    const w = Number(ext[1]) / EMU_PER_PT;
    const h = Number(ext[2]) / EMU_PER_PT;
    const hOff = posH ? readAnchorOffset(posH[2]) : { off: 0, align: null };
    const vOff = posV ? readAnchorOffset(posV[2]) : { off: 0, align: null };
    const relX = posH?.[1] ?? 'column';
    const relY = posV?.[1] ?? 'paragraph';
    const baseX = relX === 'page' ? 0 : mLeft;
    const baseY = relY === 'page' ? 0 : mTop;
    const x = hOff.align === 'center' ? (pageW - w) / 2 : hOff.align === 'right' ? pageW - w : baseX + hOff.off / EMU_PER_PT;
    const yTop = vOff.align === 'center' ? (pageH - h) / 2 : vOff.align === 'bottom' ? pageH - h : baseY + vOff.off / EMU_PER_PT;

    if (a.includes('<w:txbxContent>')) {
      const bodyPr = a.match(/<wps:bodyPr[\s\S]*?(?:\/>|<\/wps:bodyPr>)/)?.[0] ?? '';
      const lIns = Number(bodyPr.match(/lIns="(\d+)"/)?.[1] ?? 91440) / EMU_PER_PT;
      const tIns = Number(bodyPr.match(/tIns="(\d+)"/)?.[1] ?? 45720) / EMU_PER_PT;
      const rIns = Number(bodyPr.match(/rIns="(\d+)"/)?.[1] ?? 91440) / EMU_PER_PT;
      const bIns = Number(bodyPr.match(/bIns="(\d+)"/)?.[1] ?? 45720) / EMU_PER_PT;
      area = { x: x + lIns, yTop: yTop + tIns, w: Math.max(10, w - lIns - rIns), h: Math.max(10, h - tIns - bIns) };
      parasSource = a.match(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/)?.[1] ?? parasSource;
    } else {
      const ln = a.match(/<a:ln[^>]*w="(\d+)"[^>]*>([\s\S]*?)<\/a:ln>/);
      const colorHex = ln?.[2].match(/<a:srgbClr val="([0-9A-Fa-f]{6})"/)?.[1] ?? '';
      if (ln && colorHex) {
        frame = {
          x,
          yTop,
          w,
          h,
          lineWidth: Number(ln[1]) / EMU_PER_PT,
          color: hexToRgb(colorHex),
        };
      }
    }
  }

  // 普通段落模板：页面红色边框（pgBorders）
  if (!frame) {
    const pgBorders = sect.match(/<w:pgBorders[^>]*>[\s\S]*?<\/w:pgBorders>/)?.[0] ?? '';
    const top = pgBorders.match(/<w:top [^>]*\/>/)?.[0] ?? '';
    const colorHex = top.match(/w:color="([0-9A-Fa-f]{6})"/)?.[1] ?? '';
    if (pgBorders && colorHex) {
      const sz = Number(top.match(/w:sz="(\d+)"/)?.[1] ?? 36) / 8;
      const space = Number(top.match(/w:space="(\d+)"/)?.[1] ?? 6);
      frame = {
        x: mLeft - space,
        yTop: mTop - space,
        w: pageW - mLeft - mRight + space * 2,
        h: pageH - mTop - mBottom + space * 2,
        lineWidth: Math.max(1, sz),
        color: hexToRgb(colorHex),
      };
    }
  }

  if (!area) {
    area = {
      x: mLeft,
      yTop: mTop,
      w: Math.max(10, pageW - mLeft - mRight),
      h: Math.max(10, pageH - mTop - mBottom),
    };
  }

  const paraXmls = parasSource.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
  const paras = paraXmls.map((p) => parseParagraph(p, base, defaultLeftInd));

  // 图片资源
  const rels = zip.file('word/_rels/document.xml.rels')?.asText() ?? '';
  const relMap = new Map<string, string>();
  for (const rel of rels.match(/<Relationship [^>]*\/>/g) ?? []) {
    const id = rel.match(/Id="([^"]+)"/)?.[1];
    const target = rel.match(/Target="([^"]+)"/)?.[1];
    if (id && target) relMap.set(id, target);
  }
  const imageBytes: DocLayout['imageBytes'] = new Map();
  for (const para of paras) {
    for (const run of para.runs) {
      if (run.type !== 'image' || imageBytes.has(run.rId)) continue;
      const target = relMap.get(run.rId);
      if (!target) continue;
      const path = target.startsWith('/') ? target.slice(1) : `word/${target.replace(/^\.\.\//, '')}`;
      const u8 = zip.file(path)?.asUint8Array();
      if (!u8 || u8.length === 0) continue;
      imageBytes.set(run.rId, {
        bytes: u8,
        kind: path.toLowerCase().endsWith('.png') ? 'png' : 'jpg',
      });
    }
  }

  return {
    pageW,
    pageH,
    area,
    frame,
    paras,
    baseSize: base.size,
    imageBytes,
  };
}

// ---------------- 字体 ----------------

function fontFileFor(name: string): string {
  const n = name.trim().toLowerCase();
  if (n.includes('仿宋') || n.includes('fangsong') || n.includes('simfang')) return 'simfang';
  if (n.includes('楷体') || n.includes('kaiti') || n.includes('simkai')) return 'simkai';
  return 'simhei';
}

async function fetchFontBytes(file: string): Promise<ArrayBuffer> {
  const injected = (globalThis as { __PDF_FONT_BYTES__?: Record<string, ArrayBuffer> }).__PDF_FONT_BYTES__;
  if (injected && injected[file]) return injected[file];
  const env = (import.meta as unknown as { env?: { BASE_URL?: string } }).env;
  const base = env?.BASE_URL ?? './';
  const res = await fetch(`${base}fonts/${file}.ttf`);
  if (!res.ok) throw new Error(`字体文件加载失败：${file}.ttf（${res.status}）`);
  return await res.arrayBuffer();
}

// ---------------- 排版与绘制 ----------------

interface GlyphItem {
  kind: 'glyph';
  ch: string;
  w: number;
  rawW: number;
  size: number;
  st: RunStyle;
  font: PDFFont;
  trailingSpace?: boolean;
}
interface ImageItem {
  kind: 'image';
  rId: string;
  w: number;
  h: number;
  src: ImageSrcRect;
}
type LineItem = GlyphItem | ImageItem;

interface Line {
  items: LineItem[];
  width: number;
  glyphs: number;
}

function buildLines(para: Para, areaW: number, scale: number, fontFor: (name: string) => PDFFont): Line[] {
  const lines: Line[] = [];
  const avail = (lineIndex: number): number => {
    const ind = (para.style.leftInd + (lineIndex === 0 ? para.style.firstLineInd : 0)) * scale;
    return Math.max(10, areaW - ind);
  };
  let cur: Line = { items: [], width: 0, glyphs: 0 };
  const push = (): void => {
    lines.push(cur);
    cur = { items: [], width: 0, glyphs: 0 };
  };

  for (const run of para.runs) {
    if (run.type === 'image') {
      const w = run.width * scale;
      const h = run.height * scale;
      if (cur.items.length > 0 && cur.width + w > avail(lines.length) + 0.5) push();
      cur.items.push({ kind: 'image', rId: run.rId, w, h, src: run.src });
      cur.width += w;
      continue;
    }
    const st = run.style;
    const size = st.size * scale;
    const font = fontFor(st.fontName);
    for (const ch of run.text) {
      let rawW = font.widthOfTextAtSize(ch, size);
      // 空格 glyph 未随字体子集嵌入时宽度会算成 0，按半角空格（0.5 字宽）兜底
      if (/\s/.test(ch) && rawW < 0.5) rawW = size * 0.5;
      let w = rawW;
      // 加粗描边会让字形左右外扩，字符步进同步加宽同量，保持原有字距
      if (st.bold) w += size * BOLD_STROKE_RATIO;
      if (cur.items.length > 0 && cur.width + w > avail(lines.length) + 0.5) push();
      cur.items.push({ kind: 'glyph', ch, w, rawW, size, st, font });
      cur.width += w;
      cur.glyphs += 1;
    }
  }
  push();
  // 标记行尾空白（Word 不绘制行尾空格的下划线，避免出现数字后拖尾红线）
  for (const line of lines) {
    let seenContent = false;
    for (let k = line.items.length - 1; k >= 0; k -= 1) {
      const it = line.items[k];
      if (it.kind === 'image') {
        seenContent = true;
        continue;
      }
      if (it.ch.trim().length > 0) seenContent = true;
      else if (!seenContent) it.trailingSpace = true;
    }
  }
  return lines;
}

/** 版面适配参数：字号默认 1:1（还原模板）；仅当内容超高时才压缩段距，最后才缩字号 */
interface FitParams {
  fontScale: number;
  spacingScale: number;
}

function lineHeightOf(para: Para, line: Line, fit: FitParams, baseSize: number): number {
  let maxSize = 0;
  let imgH = 0;
  for (const it of line.items) {
    if (it.kind === 'glyph' && it.size > maxSize) maxSize = it.size;
    if (it.kind === 'image' && it.h > imgH) imgH = it.h;
  }
  if (maxSize === 0 && imgH === 0) maxSize = baseSize * fit.fontScale;
  const st = para.style;
  // Word 单倍行高 ≈ 字号 × 1.3（实测 Word 中黑体 36pt 行距 46.8pt）；固定行距按 exact
  const textH = st.lineRule === 'exact' ? (st.lineVal / TWIP_PER_PT) * fit.fontScale : maxSize * 1.3;
  return Math.max(textH, imgH);
}

function measureHeight(layout: DocLayout, fit: FitParams, fontFor: (name: string) => PDFFont): number {
  let total = 0;
  for (const para of layout.paras) {
    total += para.style.before * fit.spacingScale * fit.fontScale;
    const lines = buildLines(para, layout.area.w, fit.fontScale, fontFor);
    for (const line of lines) total += lineHeightOf(para, line, fit, layout.baseSize);
    total += para.style.after * fit.spacingScale * fit.fontScale;
  }
  return total;
}

function fitLayout(layout: DocLayout, fontFor: (name: string) => PDFFont): FitParams {
  const H = layout.area.h;
  const full: FitParams = { fontScale: 1, spacingScale: 1 };
  if (measureHeight(layout, full, fontFor) <= H) return full;

  // 1) 先保持字号 1:1，压缩段前/段后间距
  const tight: FitParams = { fontScale: 1, spacingScale: 0.35 };
  if (measureHeight(layout, tight, fontFor) <= H) {
    let lo = 0.35;
    let hi = 1;
    for (let i = 0; i < 14; i += 1) {
      const mid = (lo + hi) / 2;
      if (measureHeight(layout, { fontScale: 1, spacingScale: mid }, fontFor) <= H) lo = mid;
      else hi = mid;
    }
    return { fontScale: 1, spacingScale: lo };
  }

  // 2) 仍放不下：等比缩小字号
  let flo = 0.4;
  let fhi = 1.0;
  for (let i = 0; i < 16; i += 1) {
    const mid = (flo + fhi) / 2;
    if (measureHeight(layout, { fontScale: mid, spacingScale: 0.35 }, fontFor) <= H) flo = mid;
    else fhi = mid;
  }
  return { fontScale: flo, spacingScale: 0.35 };
}

function drawContent(
  page: PDFPage,
  layout: DocLayout,
  fit: FitParams,
  fontFor: (name: string) => PDFFont,
  images: Map<string, PDFImage>,
): void {
  const { pageH, area } = layout;
  const scale = fit.fontScale;

  if (layout.frame) {
    const f = layout.frame;
    page.drawRectangle({
      x: f.x,
      y: pageH - f.yTop - f.h,
      width: f.w,
      height: f.h,
      borderColor: f.color,
      borderWidth: f.lineWidth,
    });
  }

  let cursorTop = area.yTop;
  for (const para of layout.paras) {
    // 仅当段落内有带下划线的非空白文字（如红色数字）时，才绘制空格的下划线，
    // 避免模板里意外带上下划线的空白 run 在签名等位置画出一条横线
    const paraHasUnderlineText = para.runs.some(
      (r) => r.type === 'text' && r.style.underline && /[^\s]/.test(r.text),
    );
    cursorTop += para.style.before * fit.spacingScale * scale;
    const lines = buildLines(para, area.w, scale, fontFor);
    lines.forEach((line, li) => {
      const lh = lineHeightOf(para, line, fit, layout.baseSize);
      const ind = (para.style.leftInd + (li === 0 ? para.style.firstLineInd : 0)) * scale;
      const avail = Math.max(10, area.w - ind);
      let x = area.x + ind;
      if (para.style.align === 'center') x = area.x + (area.w - line.width) / 2;
      else if (para.style.align === 'right') x = area.x + area.w - line.width;

      let extra = 0;
      if (para.style.align === 'both' && li < lines.length - 1 && line.glyphs > 0 && line.width < avail) {
        extra = (avail - line.width) / line.glyphs;
      }

      let maxSize = 0;
      for (const it of line.items) {
        if (it.kind === 'glyph' && it.size > maxSize) maxSize = it.size;
      }
      const baseline = cursorTop + lh - (maxSize > 0 ? maxSize * 0.12 : 0);
      const bottom = cursorTop + lh;
      let cx = x;
      const underlineSegs: { x0: number; x1: number; y: number; thickness: number; color: RGB }[] = [];
      let lastUnderline: (typeof underlineSegs)[number] | null = null;

      for (const it of line.items) {
        if (it.kind === 'glyph') {
          const yBase = baseline + it.st.raise * scale;
          const showUnderline =
            it.st.underline && !it.trailingSpace && (it.ch.trim().length > 0 || paraHasUnderlineText);
          if (it.ch.trim().length > 0 || showUnderline) {
            if (it.ch.trim().length > 0) {
              if (it.st.bold) {
                // 字重还原：黑体无粗体字库，用 PDF 文本渲染模式“填充+描边”模拟加粗（文字仍是单份真实文本）
                page.pushOperators(
                  pushGraphicsState(),
                  setTextRenderingMode(TextRenderingMode.FillAndOutline),
                  setLineWidth(it.size * BOLD_STROKE_RATIO),
                  setStrokingRgbColor(it.st.color.red, it.st.color.green, it.st.color.blue),
                );
              }
              // 加粗补偿均分到字形两侧，字形在占位框内保持居中（与下划线对齐）
              const glyphX = cx + (it.w - it.rawW) / 2;
              page.drawText(it.ch, {
                x: glyphX,
                y: pageH - yBase,
                size: it.size,
                font: it.font,
                color: it.st.color,
              });
              if (it.st.bold) page.pushOperators(popGraphicsState());
            }
            if (showUnderline) {
              // 下划线位于基线下方（约 0.13 字高），避免与数字底部重合
              const uy = pageH - (yBase + it.size * 0.13);
              const thickness = Math.max(0.8, it.size * 0.035);
              const sameStyle =
                lastUnderline !== null &&
                Math.abs(lastUnderline.y - uy) < 0.01 &&
                Math.abs(lastUnderline.thickness - thickness) < 0.01 &&
                lastUnderline.color.red === it.st.color.red &&
                lastUnderline.color.green === it.st.color.green &&
                lastUnderline.color.blue === it.st.color.blue;
              if (lastUnderline && sameStyle) {
                // 连续字符（如空格 + 数字 + 空格）的下划线合并为一条直线，避免放大后断成多段
                lastUnderline.x1 = cx + it.w;
              } else {
                const seg = { x0: cx, x1: cx + it.w, y: uy, thickness, color: it.st.color };
                underlineSegs.push(seg);
                lastUnderline = seg;
              }
            } else {
              lastUnderline = null;
            }
          } else {
            lastUnderline = null;
          }
          cx += it.w + extra;
        } else {
          lastUnderline = null;
          const img = images.get(it.rId);
          if (img) {
            const yBottom = pageH - bottom;
            const s = it.src;
            const vw = 1 - s.l - s.r;
            const vh = 1 - s.t - s.b;
            if ((s.l || s.t || s.r || s.b) && vw > 0.001 && vh > 0.001) {
              // Word 图片裁剪（a:srcRect）：把原图放大绘制，并用 PDF 裁剪路径只显示裁剪后的区域
              const drawW = it.w / vw;
              const drawH = it.h / vh;
              const drawX = cx - drawW * s.l;
              const drawY = yBottom + it.h - drawH * (1 - s.t);
              page.pushOperators(
                pushGraphicsState(),
                moveTo(cx, yBottom),
                lineTo(cx + it.w, yBottom),
                lineTo(cx + it.w, yBottom + it.h),
                lineTo(cx, yBottom + it.h),
                closePath(),
                clip(),
                endPath(),
              );
              page.drawImage(img, { x: drawX, y: drawY, width: drawW, height: drawH });
              page.pushOperators(popGraphicsState());
            } else {
              page.drawImage(img, { x: cx, y: yBottom, width: it.w, height: it.h });
            }
          }
          cx += it.w + extra;
        }
      }
      for (const seg of underlineSegs) {
        page.drawLine({
          start: { x: seg.x0, y: seg.y },
          end: { x: seg.x1, y: seg.y },
          thickness: seg.thickness,
          color: seg.color,
        });
      }
      cursorTop += lh;
    });
    cursorTop += para.style.after * fit.spacingScale * scale;
  }
}

// ---------------- 入口 ----------------

export async function renderDocxToVectorPdf(input: Blob | ArrayBuffer | Uint8Array): Promise<Uint8Array> {
  let data: Uint8Array;
  if (input instanceof Uint8Array) data = input;
  else if (input instanceof ArrayBuffer) data = new Uint8Array(input);
  else data = new Uint8Array(await input.arrayBuffer());

  const layout = parseLayout(data);

  const pdfDoc = await PDFDocument.create();
  pdfDoc.registerFontkit(fontkit);

  // 预加载字体
  const fontFiles = new Set<string>();
  for (const para of layout.paras) {
    for (const run of para.runs) {
      if (run.type === 'text') fontFiles.add(fontFileFor(run.style.fontName));
    }
  }
  if (fontFiles.size === 0) fontFiles.add('simhei');
  const fontMap = new Map<string, PDFFont>();
  for (const file of fontFiles) {
    let bytes: ArrayBuffer;
    try {
      bytes = await fetchFontBytes(file);
    } catch {
      bytes = await fetchFontBytes('simhei');
    }
    fontMap.set(file, await pdfDoc.embedFont(bytes, { subset: true }));
  }
  const fontFor = (name: string): PDFFont => fontMap.get(fontFileFor(name)) ?? (fontMap.get('simhei') as PDFFont);

  // 预加载图片
  const images = new Map<string, PDFImage>();
  for (const [rId, info] of layout.imageBytes) {
    try {
      const img = info.kind === 'png' ? await pdfDoc.embedPng(info.bytes) : await pdfDoc.embedJpg(info.bytes);
      images.set(rId, img);
    } catch {
      // 图片解析失败则跳过该图片
    }
  }

  const page = pdfDoc.addPage([layout.pageW, layout.pageH]);
  const fit = fitLayout(layout, fontFor);
  drawContent(page, layout, fit, fontFor, images);

  return await pdfDoc.save();
}
