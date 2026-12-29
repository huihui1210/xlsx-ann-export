import Docxtemplater from 'docxtemplater';
import PizZip from 'pizzip';

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** 默认公告文件命名规则（对齐模板文件名：信息与数智化中心安全承诺公告（20261229）） */
export const DEFAULT_NAMING_TEMPLATE = '信息与数智化中心安全承诺公告（{日期数字}）';

interface AnnounceVariables {
  category: string;
  categoryNumber: string;
  recordName: string;
  date: string;
  dateCompact: string;
  cnDate: string;
  index: string;
  fileName: string;
}

/**
 * 同时注入中文占位符与英文别名，兼容单花括号写法。
 * 公告日期（如 2026年12月29日）：{{公告日期}} / {{中文日期}} / {{下一工作日}}（旧写法）均可
 */
function buildScope(vars: AnnounceVariables): Record<string, string> {
  return {
    公告日期: vars.cnDate,
    下一工作日: vars.cnDate,
    类别: vars.category,
    类别数字: vars.categoryNumber,
    记录名称: vars.recordName,
    日期数字: vars.dateCompact,
    日期: vars.date,
    中文日期: vars.cnDate,
    序号: vars.index,
    文件名: vars.fileName,
    announceDate: vars.cnDate,
    nextWorkday: vars.cnDate,
    category: vars.category,
    categoryNumber: vars.categoryNumber,
    recordName: vars.recordName,
    dateCompact: vars.dateCompact,
    date: vars.date,
    cnDate: vars.cnDate,
    index: vars.index,
    fileName: vars.fileName,
  };
}

/** 检测模板中使用的占位符分隔符：出现 {{ 则用双花括号，否则用单花括号 */
function detectDelimiters(zip: PizZip): { start: string; end: string } {
  let hasDouble = false;
  let hasSingle = false;
  for (const name of Object.keys(zip.files)) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)) continue;
    const xml = zip.file(name)?.asText() ?? '';
    if (xml.includes('{{')) hasDouble = true;
    else if (/\{[^{}]+\}/.test(xml)) hasSingle = true;
  }
  if (hasDouble && !hasSingle) return { start: '{{', end: '}}' };
  return { start: '{', end: '}' };
}

/**
 * 使用公告模板替换占位符，返回生成的 Word 文件 Blob
 * @param extraScope 额外变量（如当前记录的各字段值：字段名 → 文本），内置变量优先
 */
export function renderAnnouncement(
  templateBuffer: ArrayBuffer,
  vars: AnnounceVariables,
  extraScope?: Record<string, string>,
): Blob {
  let zip: PizZip;
  try {
    zip = new PizZip(templateBuffer);
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    throw new Error(`模板不是有效的 .docx 文件：${msg}`);
  }

  const delimiters = detectDelimiters(zip);
  let doc: Docxtemplater;
  try {
    doc = new Docxtemplater(zip, {
      delimiters,
      paragraphLoop: true,
      linebreaks: true,
      nullGetter: () => '',
    });
    doc.render({ ...(extraScope ?? {}), ...buildScope(vars) });
  } catch (error) {
    const detail =
      error && typeof error === 'object' && 'properties' in error
        ? String((error as { properties?: { explanation?: string } }).properties?.explanation ?? '')
        : '';
    const msg = error instanceof Error ? error.message : String(error);
    throw new Error(`模板占位符替换失败：${detail || msg}`);
  }

  const output = doc.getZip().generate({
    type: 'uint8array',
    mimeType: DOCX_MIME,
  });
  return new Blob([output as unknown as BlobPart], { type: DOCX_MIME });
}

function pad2(value: number): string {
  return String(value).padStart(2, '0');
}

/** 生成公告变量（date 不传时取当天） */
export function buildAnnounceVariables(params: {
  category: string;
  categoryNumber: string;
  recordName: string;
  index: number;
  fileNameBase: string;
  date?: Date;
}): AnnounceVariables {
  const now = params.date ?? new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + 1;
  const d = now.getDate();
  const date = `${y}-${pad2(m)}-${pad2(d)}`;
  const dateCompact = `${y}${pad2(m)}${pad2(d)}`;
  const cnDate = `${y}年${m}月${d}日`;
  return {
    category: params.category,
    categoryNumber: params.categoryNumber,
    recordName: params.recordName,
    date,
    dateCompact,
    cnDate,
    index: String(params.index),
    fileName: params.fileNameBase,
  };
}

/** 应用命名模板，清理文件名中的非法字符 */
export function buildFileName(namingTemplate: string, vars: AnnounceVariables, ext: string): string {
  const raw = (namingTemplate || DEFAULT_NAMING_TEMPLATE).replace(
    /\{(类别数字|类别|记录名称|日期数字|日期|中文日期|公告日期|下一工作日|序号|文件名)\}/g,
    (match, key: string) => {
      const map: Record<string, string> = {
        类别: vars.category,
        类别数字: vars.categoryNumber,
        记录名称: vars.recordName,
        日期数字: vars.dateCompact,
        日期: vars.date,
        中文日期: vars.cnDate,
        公告日期: vars.cnDate,
        下一工作日: vars.cnDate,
        序号: vars.index,
        文件名: vars.fileName,
      };
      return map[key] ?? match;
    },
  );
  const cleaned = raw.replace(/[\\/:*?"<>|\r\n]/g, '_').trim() || '公告';
  const withExt = cleaned.toLowerCase().endsWith(ext.toLowerCase()) ? cleaned : `${cleaned}${ext}`;
  return withExt.slice(0, 120);
}

/* ---------------- 日期展示解析（单日 / 区间逐日） ---------------- */

interface DateParseResult {
  /** 需要生成的日期列表（升序，区间时逐日展开） */
  dates: Date[];
  /** 字段为空或无法识别日期时，回退为当天 */
  usedFallback: boolean;
  /** 区间天数超过上限被截断 */
  truncated: boolean;
}

function normalizeDateText(input: string): string {
  return input
    .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[．。]/g, '.')
    .replace(/[／]/g, '/')
    .replace(/[－—–﹣]/g, '-')
    .replace(/[～〜]/g, '~')
    .replace(/[年]/g, '-')
    .replace(/[月]/g, '-')
    .replace(/[日号]/g, ' ')
    .replace(/至|到/g, ' ')
    .replace(/[~～]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function todayDate(): Date {
  const t = new Date();
  return new Date(t.getFullYear(), t.getMonth(), t.getDate());
}

function isValidYmd(year: number, month: number, day: number): boolean {
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const d = new Date(year, month - 1, day);
  return d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day;
}

/**
 * 解析「日期展示」文本为需要生成的日期列表：
 * 支持 2026年12月29日 / 2026-12-29 / 2026.12.29 / 20261229 单日，
 * 以及 2026-12-29~2026-12-31、2026.12.29-12.31、12月29日-31日 等区间（逐日展开）
 */
export function parseDateDisplay(raw: string, maxDays = 62): DateParseResult {
  const text = normalizeDateText(raw ?? '');
  if (!text) return { dates: [todayDate()], usedFallback: true, truncated: false };

  interface Token {
    pos: number;
    year?: number;
    month: number;
    day: number;
  }
  const tokens: Token[] = [];
  let masked = text;

  const blank = (start: number, end: number): void => {
    masked = masked.slice(0, start) + ' '.repeat(end - start) + masked.slice(end);
  };

  // 1) 完整日期 YYYY-M-D / YYYY/M/D / YYYY.M.D
  let m: RegExpExecArray | null;
  const fullRe = /(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)/g;
  while ((m = fullRe.exec(text))) {
    tokens.push({ pos: m.index, year: Number(m[1]), month: Number(m[2]), day: Number(m[3]) });
    blank(m.index, m.index + m[0].length);
  }

  // 2) 8 位连续日期 YYYYMMDD
  const compactRe = /(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)/g;
  while ((m = compactRe.exec(masked))) {
    tokens.push({
      pos: m.index,
      year: Number(m[1]),
      month: Number(m[2]),
      day: Number(m[3]),
    });
    blank(m.index, m.index + m[0].length);
  }

  // 3) 同月区间 M-D-D（如 12月29日-31日 -> 12-29 -31 / 12-29-31）
  const sameMonthRe = /(?<!\d)(\d{1,2})[-/.](\d{1,2})\s*-\s*(\d{1,2})(?!\d)/g;
  while ((m = sameMonthRe.exec(masked))) {
    const mon = Number(m[1]);
    const d1 = Number(m[2]);
    const d2 = Number(m[3]);
    if (isValidYmd(2000, mon, d1) && isValidYmd(2000, mon, d2)) {
      tokens.push({ pos: m.index, month: mon, day: d1 });
      tokens.push({ pos: m.index + 0.5, month: mon, day: d2 });
      blank(m.index, m.index + m[0].length);
    }
  }

  // 4) 无年份日期 M-D（如 12-31 / 12.31）
  const shortRe = /(?<!\d)(\d{1,2})[-/.](\d{1,2})(?!\d)/g;
  while ((m = shortRe.exec(masked))) {
    const mon = Number(m[1]);
    const day = Number(m[2]);
    if (isValidYmd(2000, mon, day)) {
      tokens.push({ pos: m.index, month: mon, day });
    }
  }

  if (tokens.length === 0) return { dates: [todayDate()], usedFallback: true, truncated: false };

  tokens.sort((a, b) => a.pos - b.pos);
  const refYear = tokens.find((t) => t.year !== undefined)?.year ?? new Date().getFullYear();

  let prevYear = refYear;
  let prevMonthDay: [number, number] | null = null;
  const dates: Date[] = [];
  for (const token of tokens) {
    let year = token.year ?? prevYear;
    if (token.year === undefined && prevMonthDay) {
      // 无年份 token 且比上一个日期小 → 视为跨年
      if (token.month < prevMonthDay[0] || (token.month === prevMonthDay[0] && token.day < prevMonthDay[1])) {
        year = prevYear + 1;
      }
    }
    prevYear = year;
    if (!isValidYmd(year, token.month, token.day)) continue;
    prevMonthDay = [token.month, token.day];
    dates.push(new Date(year, token.month - 1, token.day));
  }

  if (dates.length === 0) return { dates: [todayDate()], usedFallback: true, truncated: false };
  if (dates.length === 1) return { dates, usedFallback: false, truncated: false };

  const start = dates[0];
  const end = dates[dates.length - 1];
  if (end.getTime() < start.getTime()) {
    return { dates: [end, start], usedFallback: false, truncated: false };
  }

  const expanded: Date[] = [];
  const cursor = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  let truncated = false;
  while (cursor.getTime() <= end.getTime()) {
    if (expanded.length >= maxDays) {
      truncated = true;
      break;
    }
    expanded.push(new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate()));
    cursor.setDate(cursor.getDate() + 1);
  }
  return { dates: expanded, usedFallback: false, truncated };
}
