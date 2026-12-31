import type { ParsedCell, ParsedRow, ParsedWorkbook } from './excel-core';

/**
 * 作业类别按两个维度组合判定：
 * - 填充底色：有填充 → 项目作业，无填充 → 维修作业
 * - 字体颜色：行内红字 → 特殊，正常颜色 → 一般
 */
export type CategoryCondition =
  | 'project_special'
  | 'project_general'
  | 'repair_special'
  | 'repair_general';

export interface CategoryRule {
  id: string;
  /** 类别名称，同时用于匹配同名数字字段，如：项目特殊作业 */
  name: string;
  /** 公告模板中替换的类别数字 */
  number: string;
  condition: CategoryCondition;
}

export const CONDITION_LABELS: Record<CategoryCondition, string> = {
  project_special: '有填充 + 红字（项目·特殊）',
  project_general: '有填充 + 正常字色（项目·一般）',
  repair_special: '无填充 + 红字（维修·特殊）',
  repair_general: '无填充 + 正常字色（维修·一般）',
};

export const CONDITION_OPTIONS: CategoryCondition[] = [
  'project_special',
  'project_general',
  'repair_special',
  'repair_general',
];

export function defaultRules(): CategoryRule[] {
  return [
    { id: 'r-ps', name: '项目特殊作业', number: '1', condition: 'project_special' },
    { id: 'r-pg', name: '项目一般作业', number: '2', condition: 'project_general' },
    { id: 'r-rs', name: '维修特殊作业', number: '3', condition: 'repair_special' },
    { id: 'r-rg', name: '维修一般作业', number: '4', condition: 'repair_general' },
  ];
}

/** 校验并规范化从本地存储读入的规则；旧版口径的规则会重置为默认规则 */
export function normalizeRules(input: unknown): CategoryRule[] {
  if (!Array.isArray(input)) return defaultRules();
  const rules: CategoryRule[] = [];
  for (const item of input) {
    if (!item || typeof item !== 'object') continue;
    const raw = item as Record<string, unknown>;
    const condition = raw.condition as CategoryCondition;
    if (!CONDITION_OPTIONS.includes(condition)) return defaultRules();
    rules.push({
      id: typeof raw.id === 'string' && raw.id ? raw.id : `r-${Date.now()}-${rules.length}`,
      name: typeof raw.name === 'string' ? raw.name : '',
      number: typeof raw.number === 'string' ? raw.number : String(raw.number ?? ''),
      condition,
    });
  }
  return rules.length > 0 ? rules : defaultRules();
}

/* ---------------- 颜色工具 ---------------- */

interface Rgb {
  r: number;
  g: number;
  b: number;
  a: number;
}

function parseArgb(argb: string | null | undefined): Rgb | null {
  if (!argb) return null;
  const hex = argb.replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{8}$/.test(hex)) return null;
  return {
    a: parseInt(hex.slice(0, 2), 16),
    r: parseInt(hex.slice(2, 4), 16),
    g: parseInt(hex.slice(4, 6), 16),
    b: parseInt(hex.slice(6, 8), 16),
  };
}

function rgbToHsl(rgb: Rgb): { h: number; s: number; l: number } {
  const r = rgb.r / 255;
  const g = rgb.g / 255;
  const b = rgb.b / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return { h: 0, s: 0, l };
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) * 60;
  else if (max === g) h = ((b - r) / d + 2) * 60;
  else h = ((r - g) / d + 4) * 60;
  return { h, s, l };
}

/** 是否为红色系字体（含暗红、粉红等） */
function isRedArgb(argb: string | null | undefined): boolean {
  const rgb = parseArgb(argb);
  if (!rgb || rgb.a < 20) return false;
  const { h, s, l } = rgbToHsl(rgb);
  if (s < 0.35 || l < 0.18 || l > 0.9) return false;
  return h <= 20 || h >= 335;
}

/** 是否为明显的填充底色（排除白色、透明、接近白的浅灰） */
function isFilledArgb(argb: string | null | undefined): boolean {
  const rgb = parseArgb(argb);
  if (!rgb || rgb.a < 20) return false;
  const { s, l } = rgbToHsl(rgb);
  if (l >= 0.97) return false;
  return s > 0.12 || l < 0.9;
}

/* ---------------- 判定 ---------------- */

interface RowJudgement {
  /** 该行所在工作表名（如“1月4日”），用于按天统计 */
  sheetName: string;
  rowNumber: number;
  text: string;
  /** 行内存在红色字体（判定为“特殊”） */
  rowRed: boolean;
  /** 行内存在填充底色（判定为“项目”） */
  hasFill: boolean;
  /** 探测到的填充色 ARGB（用于展示核对） */
  fillArgb: string | null;
  category: string;
  number: string;
  ruleId: string;
  matched: boolean;
}

export interface AttachmentJudgement {
  fileName: string;
  sheetName: string;
  headerRow: number;
  columnName: string;
  rows: RowJudgement[];
  category: string;
  number: string;
  matched: boolean;
  conflict: boolean;
  /** Excel 内全部工作表名（公告按工作表日期筛选生成日期） */
  sheetNames: string[];
  message?: string;
}

export interface RecordJudgement {
  recordId: string;
  recordLabel: string;
  attachments: AttachmentJudgement[];
  category: string;
  number: string;
  matched: boolean;
  conflict: boolean;
  /** 各作业类别的行数统计（类别名 → 行数），用于回填同名数字字段 */
  counts: Record<string, number>;
  /** 按工作表（日期）统计的各类别行数，用于按天生成公告 */
  sheetCounts: Record<string, Record<string, number>>;
  /** 源附件 Excel 的全部工作表名（按工作表日期筛选公告生成日期） */
  sheetNames: string[];
  message?: string;
}

function cellIsEmpty(cell: ParsedCell | undefined): boolean {
  if (!cell) return true;
  return cell.text.trim() === '' && !isRedArgb(cell.fontArgb) && !isFilledArgb(cell.fillArgb);
}

interface LocatedSheet {
  sheetName: string;
  headerRow: number;
  colIdx: number;
  rows: ParsedRow[];
}

/** 找出所有包含“作业类别”列的工作表（一个工作簿按日期分多个 sheet） */
function findCategorySheets(workbook: ParsedWorkbook, columnName: string): LocatedSheet[] {
  const target = columnName.trim();
  if (!target) return [];
  const located: LocatedSheet[] = [];
  for (const sheet of workbook.sheets) {
    let exact: { headerRow: number; colIdx: number } | null = null;
    let fuzzy: { headerRow: number; colIdx: number } | null = null;
    for (const row of sheet.rows) {
      if (row.index > 30) break;
      for (let colIdx = 0; colIdx < row.cells.length; colIdx += 1) {
        const text = row.cells[colIdx].text.trim();
        if (!text) continue;
        if (text === target && !exact) exact = { headerRow: row.index, colIdx };
        else if (text.includes(target) && !fuzzy) fuzzy = { headerRow: row.index, colIdx };
      }
      if (exact) break;
    }
    const found = exact ?? fuzzy;
    if (found) {
      const dataRows = sheet.rows.filter((row) => row.index > found.headerRow);
      located.push({
        sheetName: sheet.name,
        headerRow: found.headerRow,
        colIdx: found.colIdx,
        rows: dataRows,
      });
    }
  }
  return located;
}

interface RowFeatures {
  text: string;
  /** 行内字体为红色 */
  fontRed: boolean;
  /** 行内有填充底色 */
  hasFill: boolean;
  fillArgb: string | null;
}

function extractFeatures(row: ParsedRow, colIdx: number, hasStyle: boolean): RowFeatures {
  const cell = row.cells[colIdx];
  const text = (cell?.text ?? '').trim();
  if (!hasStyle) {
    return { text, fontRed: false, hasFill: false, fillArgb: null };
  }
  let fontRed = isRedArgb(cell?.fontArgb);
  let cellFill: string | null = null;
  let rowFill: string | null = null;
  for (const c of row.cells) {
    if (isRedArgb(c.fontArgb)) fontRed = true;
    if (isFilledArgb(c.fillArgb)) {
      if (!cellFill && c === cell) cellFill = c.fillArgb;
      if (!rowFill) rowFill = c.fillArgb;
    }
  }
  const fillArgb = cellFill ?? rowFill;
  return { text, fontRed, hasFill: fillArgb !== null, fillArgb };
}

function matchRule(rule: CategoryRule, features: RowFeatures): boolean {
  switch (rule.condition) {
    case 'project_special':
      return features.hasFill && features.fontRed;
    case 'project_general':
      return features.hasFill && !features.fontRed;
    case 'repair_special':
      return !features.hasFill && features.fontRed;
    case 'repair_general':
      return !features.hasFill && !features.fontRed;
    default:
      return false;
  }
}

function pickMajority(
  items: { ruleId: string; category: string; number: string; matched: boolean }[],
): { ruleId: string; category: string; number: string; matched: boolean; conflict: boolean } {
  const counts = new Map<string, { count: number; item: (typeof items)[number] }>();
  items.forEach((item) => {
    const key = item.matched ? item.ruleId : '__none__';
    const entry = counts.get(key);
    if (entry) entry.count += 1;
    else counts.set(key, { count: 1, item });
  });
  let bestKey = '__none__';
  let bestCount = 0;
  let distinct = 0;
  counts.forEach((entry, key) => {
    distinct += 1;
    if (entry.count > bestCount) {
      bestCount = entry.count;
      bestKey = key;
    }
  });
  const majorityItem = counts.get(bestKey)?.item;
  if (!majorityItem || !majorityItem.matched) {
    return { ruleId: '', category: '', number: '', matched: false, conflict: distinct > 1 };
  }
  return {
    ruleId: majorityItem.ruleId,
    category: majorityItem.category,
    number: majorityItem.number,
    matched: true,
    conflict: distinct > 1,
  };
}

/** 判定单个 Excel 附件（填充色区分项目/维修，字体色区分特殊/一般） */
export function judgeAttachment(
  fileName: string,
  workbook: ParsedWorkbook,
  rules: CategoryRule[],
  columnName: string,
): AttachmentJudgement {
  const base: AttachmentJudgement = {
    fileName,
    sheetName: '',
    headerRow: 0,
    columnName,
    rows: [],
    category: '',
    number: '',
    matched: false,
    conflict: false,
    sheetNames: workbook.sheets.map((s) => s.name),
  };
  const locatedList = findCategorySheets(workbook, columnName);
  if (locatedList.length === 0) {
    return { ...base, message: `未找到“${columnName}”列` };
  }
  const hasStyle = workbook.hasStyle;
  const rows: RowJudgement[] = [];
  for (const located of locatedList) {
    for (const row of located.rows) {
      const cell = row.cells[located.colIdx];
      if (cellIsEmpty(cell)) continue;
      const features = extractFeatures(row, located.colIdx, hasStyle);
      let hit: CategoryRule | null = null;
      for (const rule of rules) {
        if (matchRule(rule, features)) {
          hit = rule;
          break;
        }
      }
      rows.push({
        sheetName: located.sheetName,
        rowNumber: row.index,
        text: features.text,
        rowRed: features.fontRed,
        hasFill: features.hasFill,
        fillArgb: features.fillArgb,
        category: hit ? hit.name : '',
        number: hit ? hit.number : '',
        ruleId: hit ? hit.id : '',
        matched: hit !== null,
      });
    }
  }

  const first = locatedList[0];
  if (rows.length === 0) {
    return {
      ...base,
      sheetName: first.sheetName,
      headerRow: first.headerRow,
      message: `“${columnName}”列下没有有效数据行`,
    };
  }

  const majority = pickMajority(rows);
  const unmatchedCount = rows.filter((r) => !r.matched).length;
  const notes: string[] = [];
  if (unmatchedCount > 0) notes.push(`${unmatchedCount} 行未命中任何规则`);
  if (!hasStyle) notes.push('该文件无法读取颜色样式（如 .xls），默认按“维修·一般”判定');

  return {
    ...base,
    sheetName: first.sheetName,
    headerRow: first.headerRow,
    rows,
    category: majority.category,
    number: majority.number,
    matched: majority.matched,
    conflict: majority.conflict,
    message: notes.length > 0 ? notes.join('；') : undefined,
  };
}

/** 汇总单条多维表格记录（可能含多个附件）的判定结果与各类别行数 */
export function summarizeRecord(
  recordId: string,
  recordLabel: string,
  attachments: AttachmentJudgement[],
): RecordJudgement {
  const counts: Record<string, number> = {};
  const sheetCounts: Record<string, Record<string, number>> = {};
  const sheetNames = Array.from(new Set(attachments.flatMap((a) => a.sheetNames ?? [])));
  attachments.forEach((a) => {
    a.rows.forEach((r) => {
      if (r.matched && r.category) {
        counts[r.category] = (counts[r.category] ?? 0) + 1;
        const day = r.sheetName || '';
        if (day) {
          const dayMap = sheetCounts[day] ?? (sheetCounts[day] = {});
          dayMap[r.category] = (dayMap[r.category] ?? 0) + 1;
        }
      }
    });
  });

  if (attachments.length === 0) {
    return {
      recordId,
      recordLabel,
      attachments,
      category: '',
      number: '',
      matched: false,
      conflict: false,
      counts,
      sheetCounts,
      sheetNames,
      message: '源附件字段中没有 Excel 文件',
    };
  }
  const allRows = attachments.flatMap((a) =>
    a.rows.map((r) => ({
      ruleId: r.ruleId || `${a.fileName}`,
      category: r.category,
      number: r.number,
      matched: r.matched,
    })),
  );
  if (allRows.length === 0) {
    const message = attachments.find((a) => a.message)?.message ?? '没有可判定的数据行';
    return {
      recordId,
      recordLabel,
      attachments,
      category: '',
      number: '',
      matched: false,
      conflict: false,
      counts,
      sheetCounts,
      sheetNames,
      message,
    };
  }
  const majority = pickMajority(allRows);
  const messages = attachments.map((a) => a.message).filter((m): m is string => !!m);
  if (!majority.matched) messages.unshift('未命中任何类别规则');
  if (majority.conflict) messages.unshift('附件内存在多个作业类别，已按多数类别取值');
  return {
    recordId,
    recordLabel,
    attachments,
    category: majority.category,
    number: majority.number,
    matched: majority.matched,
    conflict: majority.conflict,
    counts,
    sheetCounts,
    sheetNames,
    message: messages.length > 0 ? Array.from(new Set(messages)).join('；') : undefined,
  };
}
