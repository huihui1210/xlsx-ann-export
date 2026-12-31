import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

type ExcelKind = 'xlsx' | 'xls' | 'csv';

export interface ParsedCell {
  text: string;
  /** 字体颜色 ARGB（8 位，如 FFFF0000），无法读取时为 null */
  fontArgb: string | null;
  /** 单元格填充色 ARGB（8 位），无填充或无法读取时为 null */
  fillArgb: string | null;
}

export interface ParsedRow {
  /** Excel 中的原始行号（从 1 开始） */
  index: number;
  cells: ParsedCell[];
}

interface ParsedSheet {
  name: string;
  /** 仅包含非空行 */
  rows: ParsedRow[];
  maxCols: number;
  hasStyle: boolean;
}

export interface ParsedWorkbook {
  fileName: string;
  kind: ExcelKind;
  /** 是否能读取字体色与填充色（.xls/.csv 可能无法读取） */
  hasStyle: boolean;
  sheets: ParsedSheet[];
}

function excelKindOf(fileName: string): ExcelKind | null {
  const ext = fileName.toLowerCase().split('.').pop() ?? '';
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx';
  if (ext === 'xls') return 'xls';
  if (ext === 'csv') return 'csv';
  return null;
}

export function isExcelFileName(fileName: string): boolean {
  return excelKindOf(fileName) !== null;
}

function pad2(value: number): string {
  return String(value).padStart(2, '0');
}

function formatDateValue(date: Date): string {
  const d = `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
  if (date.getHours() || date.getMinutes() || date.getSeconds()) {
    return `${d} ${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
  }
  return d;
}

function colorToArgb(color: unknown): string | null {
  if (!color || typeof color !== 'object') return null;
  const argb = (color as { argb?: unknown }).argb;
  if (typeof argb !== 'string') return null;
  const hex = argb.replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{8}$/.test(hex)) return hex;
  if (/^[0-9A-F]{6}$/.test(hex)) return `FF${hex}`;
  return null;
}

/** 读取 exceljs 单元格值并转为文本 */
function excelCellText(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  if (value instanceof Date) return formatDateValue(value);
  if (typeof value === 'object') {
    const v = value as unknown as Record<string, unknown>;
    if (Array.isArray(v.richText)) {
      return (v.richText as { text?: string }[]).map((run) => run.text ?? '').join('');
    }
    if ('formula' in v || 'sharedFormula' in v) {
      return excelCellText((v.result ?? null) as ExcelJS.CellValue);
    }
    if ('text' in v) return String(v.text ?? '');
    if ('error' in v) return String(v.error ?? '');
  }
  return '';
}

function fillArgbOf(cell: ExcelJS.Cell): string | null {
  const fill = cell.fill as unknown as
    | { type?: string; pattern?: string; fgColor?: unknown }
    | undefined;
  if (!fill || fill.type !== 'pattern') return null;
  if (!fill.pattern || fill.pattern === 'none') return null;
  return colorToArgb(fill.fgColor);
}

function fontArgbOf(cell: ExcelJS.Cell): string | null {
  const font = cell.font as unknown as { color?: unknown } | undefined;
  return colorToArgb(font?.color);
}

async function parseWithExcelJs(file: File): Promise<ParsedWorkbook> {
  const buffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ExcelJS.Buffer);

  const sheets: ParsedSheet[] = [];
  workbook.eachSheet((ws) => {
    const rowCount = ws.rowCount;
    const colCount = ws.columnCount;
    const rows: ParsedRow[] = [];
    for (let r = 1; r <= rowCount; r += 1) {
      const row = ws.getRow(r);
      const cells: ParsedCell[] = [];
      let hasValue = false;
      for (let c = 1; c <= colCount; c += 1) {
        const cell = row.getCell(c);
        const text = excelCellText(cell.value);
        if (text.trim() !== '') hasValue = true;
        cells.push({ text, fontArgb: fontArgbOf(cell), fillArgb: fillArgbOf(cell) });
      }
      if (hasValue) rows.push({ index: r, cells });
    }
    sheets.push({ name: ws.name, rows, maxCols: colCount, hasStyle: true });
  });

  return { fileName: file.name, kind: 'xlsx', hasStyle: true, sheets };
}

function sheetJsCellText(cell: XLSX.CellObject): string {
  if (cell.w) return cell.w;
  const v = cell.v;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return formatDateValue(v);
  return String(v);
}

function sheetJsStyleArgb(cell: XLSX.CellObject): {
  fontArgb: string | null;
  fillArgb: string | null;
} {
  const s = (cell as unknown as { s?: Record<string, unknown> }).s;
  if (!s) return { fontArgb: null, fillArgb: null };
  const fontColor = (s.font as { color?: unknown } | undefined)?.color;
  const fill = s.fill as { fgColor?: unknown; patternType?: string } | undefined;
  const norm = (rgb: unknown): string | null => {
    if (typeof rgb !== 'string') return null;
    const hex = rgb.replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{8}$/.test(hex)) return hex;
    if (/^[0-9A-F]{6}$/.test(hex)) return `FF${hex}`;
    return null;
  };
  return {
    fontArgb: norm(fontColor),
    fillArgb: fill && fill.patternType && fill.patternType !== 'none' ? norm(fill.fgColor) : null,
  };
}

function parseWithSheetJs(file: File, kind: 'xls' | 'csv'): Promise<ParsedWorkbook> {
  return file.arrayBuffer().then((buffer) => {
    const workbook = XLSX.read(new Uint8Array(buffer), {
      type: 'array',
      cellDates: true,
      cellStyles: true,
    });
    const sheets: ParsedSheet[] = workbook.SheetNames.map((name) => {
      const ws = workbook.Sheets[name];
      const ref = ws?.['!ref'];
      if (!ws || !ref) return { name, rows: [], maxCols: 0, hasStyle: false };
      const range = XLSX.utils.decode_range(ref);
      const rows: ParsedRow[] = [];
      let maxCols = 0;
      let styleFound = false;
      for (let r = range.s.r; r <= range.e.r; r += 1) {
        const cells: ParsedCell[] = [];
        let hasValue = false;
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const cell = ws[addr] as XLSX.CellObject | undefined;
          const text = cell ? sheetJsCellText(cell) : '';
          if (text.trim() !== '') hasValue = true;
          const style = cell ? sheetJsStyleArgb(cell) : { fontArgb: null, fillArgb: null };
          if (style.fontArgb || style.fillArgb) styleFound = true;
          cells.push({ text, ...style });
        }
        while (cells.length > 0 && cells[cells.length - 1].text === '' && !cells[cells.length - 1].fillArgb) {
          cells.pop();
        }
        maxCols = Math.max(maxCols, cells.length);
        if (hasValue) rows.push({ index: r + 1, cells });
      }
      return { name, rows, maxCols, hasStyle: styleFound };
    });
    return { fileName: file.name, kind, hasStyle: sheets.some((s) => s.hasStyle), sheets };
  });
}

/** 解析 Excel 文件（.xlsx 走 exceljs 读取完整样式，.xls/.csv 走 SheetJS） */
export async function parseExcelFile(file: File): Promise<ParsedWorkbook> {
  const kind = excelKindOf(file.name);
  if (!kind) throw new Error(`不支持的文件类型：${file.name}`);
  if (kind === 'xlsx') {
    try {
      return await parseWithExcelJs(file);
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      throw new Error(`解析 ${file.name} 失败：${msg}`);
    }
  }
  try {
    return await parseWithSheetJs(file, kind);
  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    throw new Error(`解析 ${file.name} 失败：${msg}`);
  }
}

/* ---------------- 行合并 ---------------- */

export interface MergeInputFile {
  recordId: string;
  recordLabel: string;
  fileName: string;
  workbook: ParsedWorkbook;
}

interface MergeOptions {
  /** 表头所在行号（从 1 开始） */
  headerRow: number;
  /** 仅取每个文件的第一个工作表，或取全部工作表（都合并到同一个表） */
  sheetMode: 'first' | 'all';
  /** 首份文件的原始内容（.xlsx），用于沿用原表格的标题、表头与样式 */
  templateBuffer?: ArrayBuffer;
}

interface MergeSheetSummary {
  sheetName: string;
  dataRowCount: number;
  /** 是否将“序号”列按 1、2、3… 连续重排 */
  sequenceReindexed: boolean;
}

export interface MergeOutput {
  blob: Blob;
  totalDataRows: number;
  sourceFileCount: number;
  sheetSummaries: MergeSheetSummary[];
  warnings: string[];
}

interface GroupState {
  sheetName: string;
  header: string[];
  outRows: string[][];
  /** 与 outRows 对应的源单元格样式提示（字体色 / 填充色 ARGB），用于还原逐行分类颜色 */
  rowStyles: { fontArgbs: (string | null)[]; fillArgbs: (string | null)[] }[];
  dataRowCount: number;
  warnings: string[];
  warnedMissing: Set<string>;
  warnedExtra: Set<string>;
}

/** 在基准表头中定位“序号”列：优先精确匹配，其次包含匹配 */
function findSequenceColumn(header: string[]): number {
  const exact = header.findIndex((name) => name.trim() === '序号');
  if (exact >= 0) return exact;
  return header.findIndex((name) => name.includes('序号'));
}

function uniqueHeaderCells(row: ParsedRow | undefined, colCount: number): string[] {
  const result: string[] = [];
  const seen = new Map<string, number>();
  for (let i = 0; i < colCount; i += 1) {
    let name = (row?.cells[i]?.text ?? '').trim();
    if (!name) name = `列${i + 1}`;
    const count = seen.get(name) ?? 0;
    seen.set(name, count + 1);
    if (count > 0) name = `${name}_${count + 1}`;
    result.push(name);
  }
  return result;
}

function isHeaderLikeRow(row: ParsedRow): boolean {
  return row.cells.some((c) => /序号|作业类别|工作内容|专业|作业区域/.test(c.text.trim()));
}

function isDataRowLike(row: ParsedRow): boolean {
  return /^\d+$/.test((row.cells[0]?.text ?? '').trim());
}

/** 整行合并单元格的标题行（各列文本完全相同） */
function isTitleRowLike(row: ParsedRow): boolean {
  const texts = row.cells.map((c) => c.text.trim()).filter(Boolean);
  return texts.length > 1 && texts.every((t) => t === texts[0]);
}

/**
 * 确定工作表的实际表头行：优先使用设置的行；
 * 若该行是标题行（整行合并单元格）或数据行（首列为序号数字），
 * 则在附近自动寻找包含表头特征的行，避免标题/数据行被当成表头导致少一行。
 */
function resolveHeaderRow(
  sheet: ParsedSheet,
  configuredRow: number,
): { row: ParsedRow | undefined; index: number; corrected: boolean } {
  const configured = sheet.rows.find((row) => row.index === configuredRow);
  if (!configured) {
    const auto = sheet.rows.find((row) => row.index <= 10 && isHeaderLikeRow(row));
    return { row: auto, index: auto?.index ?? configuredRow, corrected: !!auto };
  }
  if (isTitleRowLike(configured)) {
    const below = sheet.rows.find(
      (row) => row.index > configuredRow && row.index <= configuredRow + 5 && isHeaderLikeRow(row),
    );
    if (below) return { row: below, index: below.index, corrected: true };
  }
  if (isDataRowLike(configured)) {
    const above = [...sheet.rows]
      .reverse()
      .find(
        (row) => row.index < configuredRow && row.index >= configuredRow - 5 && isHeaderLikeRow(row),
      );
    if (above) return { row: above, index: above.index, corrected: true };
  }
  return { row: configured, index: configuredRow, corrected: false };
}

function displayWidth(text: string): number {
  let width = 0;
  for (const ch of text) {
    width += /[\u0000-\u00ff]/.test(ch) ? 1 : 2;
  }
  return width;
}

/** 将多个 Excel 文件按工作表分组并按表头列名合并为一个工作簿 */
export async function mergeWorkbooks(
  inputs: MergeInputFile[],
  options: MergeOptions,
): Promise<MergeOutput> {
  const groups = new Map<string, GroupState>();
  const allWarnings: string[] = [];
  const headerRow = Math.max(1, Math.floor(options.headerRow) || 1);
  const headerFixes = new Map<string, { from: number; to: number; sheets: string[] }>();
  let baseSheet: { sheetName: string; headerRow: number } | null = null;
  const mergedSheetNames = new Set<string>();
  let usedFileCount = 0;

  for (const input of inputs) {
    const sheets =
      options.sheetMode === 'first'
        ? input.workbook.sheets.slice(0, 1)
        : input.workbook.sheets;
    if (sheets.length === 0) {
      allWarnings.push(`文件 ${input.fileName} 没有工作表，已跳过`);
      continue;
    }
    let fileUsed = false;

    for (const sheet of sheets) {
      // 所有工作表统一合并到同一个结果表
      const groupKey = '合并结果';
      let group = groups.get(groupKey);
      const resolved = resolveHeaderRow(sheet, headerRow);
      const headerRowData = resolved.row;
      if (headerRowData && resolved.corrected) {
        const key = `${headerRow}->${resolved.index}`;
        const fix = headerFixes.get(key) ?? { from: headerRow, to: resolved.index, sheets: [] };
        fix.sheets.push(sheet.name);
        headerFixes.set(key, fix);
      }
      const dataRows = sheet.rows.filter((row) => row.index > resolved.index);
      if (headerRowData) mergedSheetNames.add(sheet.name);

      if (!group) {
        if (!headerRowData) {
          allWarnings.push(
            `文件 ${input.fileName} 的工作表「${sheet.name}」未找到第 ${headerRow} 行表头，已跳过`,
          );
          continue;
        }
        const header = uniqueHeaderCells(headerRowData, sheet.maxCols);
        group = {
          sheetName: groupKey,
          header,
          outRows: [],
          rowStyles: [],
          dataRowCount: 0,
          warnings: [],
          warnedMissing: new Set(),
          warnedExtra: new Set(),
        };
        groups.set(groupKey, group);
        if (!baseSheet) baseSheet = { sheetName: sheet.name, headerRow: resolved.index };
        // 基准文件的表头直接对齐
        const headerMap = new Map<string, number>();
        header.forEach((name, idx) => {
          const baseName = name.replace(/_\d+$/, '');
          if (!headerMap.has(name)) headerMap.set(name, idx);
          if (!headerMap.has(baseName)) headerMap.set(baseName, idx);
        });
        collectDataRows(group, header, headerMap, dataRows);
        fileUsed = true;
        continue;
      }

      // 建立该文件表头列名 → 原始列索引
      const actualHeader = headerRowData ? uniqueHeaderCells(headerRowData, sheet.maxCols) : [];
      const actualHeaderNames = new Map<string, number>();
      actualHeader.forEach((name, idx) => {
        if (!actualHeaderNames.has(name)) actualHeaderNames.set(name, idx);
        const baseName = name.replace(/_\d+$/, '');
        if (!actualHeaderNames.has(baseName)) actualHeaderNames.set(baseName, idx);
      });

      // 基准表头 → 该文件原始列索引
      const columnMap = new Map<string, number>();
      for (const name of group.header) {
        const srcIdx = actualHeaderNames.get(name);
        if (srcIdx === undefined) {
          const key = `${input.fileName}|${name}`;
          if (!group.warnedMissing.has(key)) {
            group.warnedMissing.add(key);
            group.warnings.push(`文件 ${input.fileName} 缺少列「${name}」，对应单元格留空`);
          }
        } else {
          columnMap.set(name, srcIdx);
        }
      }
      for (const name of actualHeader) {
        const baseName = name.replace(/_\d+$/, '');
        if (!group.header.includes(name) && !group.header.includes(baseName)) {
          const key = `${input.fileName}|${name}`;
          if (!group.warnedExtra.has(key)) {
            group.warnedExtra.add(key);
            group.warnings.push(`文件 ${input.fileName} 的列「${name}」不在基准表头中，已忽略`);
          }
        }
      }

      collectDataRows(group, group.header, columnMap, dataRows);
      fileUsed = true;
    }

    if (fileUsed) usedFileCount += 1;
  }

  headerFixes.forEach((fix) => {
    allWarnings.push(
      `工作表「${fix.sheets.join('、')}」表头实际位于第 ${fix.to} 行（设置为第 ${fix.from} 行），已按实际表头合并`,
    );
  });

  // 写出工作簿：所有工作表合并为一个表，优先沿用首份文件的标题、表头与样式
  const group = groups.get('合并结果');
  // 只有一个源工作表时保留原工作表名，多个工作表合并后统一命名为“合并结果”
  const outputSheetName =
    mergedSheetNames.size === 1 ? Array.from(mergedSheetNames)[0] : '合并结果';
  const sheetSummaries: MergeSheetSummary[] = [];
  let totalDataRows = 0;
  let workbook: ExcelJS.Workbook | null = null;

  if (group) {
    // 表头保持第一份文件原样；若存在“序号”列，合并后按 1、2、3… 连续重排
    const headers = [...group.header];
    const seqIdx = findSequenceColumn(headers);
    if (seqIdx >= 0) {
      group.outRows.forEach((values, idx) => {
        values[seqIdx] = String(idx + 1);
      });
    }
    totalDataRows = group.dataRowCount;
    sheetSummaries.push({
      sheetName: outputSheetName,
      dataRowCount: group.dataRowCount,
      sequenceReindexed: seqIdx >= 0,
    });
    group.warnings.forEach((w) => allWarnings.push(w));

    if (options.templateBuffer && baseSheet) {
      try {
        const tpl = new ExcelJS.Workbook();
        await tpl.xlsx.load(options.templateBuffer as unknown as ExcelJS.Buffer);
        const ws = tpl.getWorksheet(baseSheet.sheetName);
        if (ws && baseSheet.headerRow <= ws.rowCount) {
          [...tpl.worksheets].forEach((other) => {
            if (other.id !== ws.id) tpl.removeWorksheet(other.id);
          });
          if (ws.name !== outputSheetName) ws.name = outputSheetName;
          const dataStart = baseSheet.headerRow + 1;
          // 取原表首条数据行的样式，应用到所有合并数据行
          const sampleStyles: (ExcelJS.Style | undefined)[] = [];
          let sampleHeight: number | undefined;
          if (dataStart <= ws.rowCount) {
            const sampleRow = ws.getRow(dataStart);
            sampleHeight = sampleRow.height;
            for (let c = 1; c <= headers.length; c += 1) {
              const style = sampleRow.getCell(c).style;
              sampleStyles[c] = style
                ? (JSON.parse(JSON.stringify(style)) as ExcelJS.Style)
                : undefined;
            }
          }
          if (ws.rowCount >= dataStart) {
            ws.spliceRows(dataStart, ws.rowCount - dataStart + 1);
          }
          group.outRows.forEach((values, rowIdx) => {
            const row = ws.getRow(dataStart + rowIdx);
            if (sampleHeight) row.height = sampleHeight;
            const rowStyle = group.rowStyles[rowIdx];
            values.forEach((value, colIdx) => {
              const cell = row.getCell(colIdx + 1);
              cell.value = value === '' ? null : normalizeCellValue(value);
              const style = sampleStyles[colIdx + 1];
              if (style) cell.style = JSON.parse(JSON.stringify(style)) as ExcelJS.Style;
              // 还原源行的字体颜色与填充色（保留红字/填充标记）
              const fontArgb = rowStyle?.fontArgbs[colIdx] ?? null;
              const fillArgb = rowStyle?.fillArgbs[colIdx] ?? null;
              const baseFont = { ...(cell.font ?? {}) };
              if (fontArgb) {
                cell.font = { ...baseFont, color: { argb: fontArgb } };
              } else if (baseFont.color?.argb && baseFont.color.argb !== 'FF000000') {
                cell.font = { ...baseFont, color: { argb: 'FF000000' } };
              }
              if (fillArgb) {
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
              } else if (
                style?.fill &&
                style.fill.type === 'pattern' &&
                style.fill.pattern &&
                style.fill.pattern !== 'none'
              ) {
                cell.fill = { type: 'pattern', pattern: 'none' };
              }
            });
          });
          workbook = tpl;
        }
      } catch {
        workbook = null;
      }
    }
  }

  if (!workbook) {
    workbook = buildSimpleWorkbook(outputSheetName, group?.header ?? [], group?.outRows ?? []);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer as unknown as BlobPart], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  return {
    blob,
    totalDataRows,
    sourceFileCount: usedFileCount,
    sheetSummaries,
    warnings: Array.from(new Set(allWarnings)),
  };
}

/** 纯数字文本还原为数值（避免出现“数字以文本存储”提示；保留前导零与长编号） */
function normalizeCellValue(text: string): string | number {
  if (text.length <= 15 && /^(0|[1-9]\d*)(\.\d+)?$/.test(text)) return Number(text);
  return text;
}

/** 无原表样式可用（非 .xlsx 或匹配失败）时，按简洁样式新建结果工作簿 */
function buildSimpleWorkbook(
  sheetName: string,
  headers: string[],
  outRows: string[][],
): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  const ws = workbook.addWorksheet(sheetName, { views: [{ state: 'frozen', ySplit: 1 }] });
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFDEE0E3' } },
    left: { style: 'thin', color: { argb: 'FFDEE0E3' } },
    bottom: { style: 'thin', color: { argb: 'FFDEE0E3' } },
    right: { style: 'thin', color: { argb: 'FFDEE0E3' } },
  };
  const widthTrack: number[] = headers.map((h) => displayWidth(h));

  const headExcelRow = ws.getRow(1);
  headExcelRow.height = 24;
  headers.forEach((text, idx) => {
    const cell = headExcelRow.getCell(idx + 1);
    cell.value = text;
    cell.font = { name: 'Microsoft YaHei', size: 11, bold: true, color: { argb: 'FF1F2329' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF3FD' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = thinBorder;
  });

  outRows.forEach((values, rowIdx) => {
    const excelRow = ws.getRow(rowIdx + 2);
    excelRow.height = 20;
    values.forEach((value, colIdx) => {
      const cell = excelRow.getCell(colIdx + 1);
      cell.value = value === '' ? null : normalizeCellValue(value);
      cell.font = { name: 'Microsoft YaHei', size: 11, color: { argb: 'FF1F2329' } };
      if (rowIdx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F8FA' } };
      }
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      cell.border = thinBorder;
      widthTrack[colIdx] = Math.max(widthTrack[colIdx], displayWidth(String(value)));
    });
  });

  ws.columns.forEach((column, idx) => {
    const width = Math.min(40, Math.max(8, (widthTrack[idx] ?? 8) + 2));
    column.width = width;
  });
  return workbook;
}

function collectDataRows(
  group: GroupState,
  targetHeader: string[],
  columnMap: Map<string, number>,
  dataRows: ParsedRow[],
): void {
  for (const row of dataRows) {
    const values: string[] = [];
    const fontArgbs: (string | null)[] = [];
    const fillArgbs: (string | null)[] = [];
    targetHeader.forEach((name) => {
      const srcIdx = columnMap.get(name);
      const cell = srcIdx === undefined ? undefined : row.cells[srcIdx];
      values.push(cell?.text ?? '');
      fontArgbs.push(cell?.fontArgb ?? null);
      fillArgbs.push(cell?.fillArgb ?? null);
    });
    if (values.every((v) => v.trim() === '')) continue;
    group.outRows.push(values);
    group.rowStyles.push({ fontArgbs, fillArgbs });
    group.dataRowCount += 1;
  }
}
