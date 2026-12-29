import { bitable, FieldType } from '@lark-base-open/js-sdk';
import type { IGridView, IOpenAttachment, IOpenCellValue, ITable } from '@lark-base-open/js-sdk';

/** 批量读取记录的批次大小（接口单次上限约 1000） */
const CHUNK_SIZE = 500;

export interface FieldInfo {
  id: string;
  name: string;
  type: FieldType;
  isPrimary: boolean;
}

export interface BaseRecord {
  recordId: string;
  fields: Record<string, unknown>;
}

export interface ContextInfo {
  tableId: string;
  viewId: string;
  tableName: string;
  viewName: string;
  fields: FieldInfo[];
  recordIds: string[];
  multiSelectSupported: boolean;
}

export interface TemplateCandidate {
  recordId: string;
  recordLabel: string;
  fieldId: string;
  attachment: IOpenAttachment;
}

/** 读取当前选区签名（轻量，用于轮询判断是否需要刷新） */
export async function readSelectionSignature(): Promise<string> {
  const selection = await bitable.base.getSelection();
  if (!selection.tableId || !selection.viewId) return '';
  const table = await bitable.base.getTableById(selection.tableId);
  const view = await table.getViewById(selection.viewId);
  const gridView = view as unknown as IGridView;
  let recordIds: string[] = [];
  if (typeof gridView.getSelectedRecordIdList === 'function') {
    recordIds = await gridView.getSelectedRecordIdList();
  } else if (selection.recordId) {
    recordIds = [selection.recordId];
  }
  return `${selection.tableId}|${selection.viewId}|${recordIds.join(',')}`;
}

/** 读取当前数据表、字段与选中记录 */
export async function getContext(): Promise<ContextInfo> {
  const selection = await bitable.base.getSelection();
  if (!selection.tableId || !selection.viewId) {
    throw new Error('未检测到数据表上下文');
  }
  const table = await bitable.base.getTableById(selection.tableId);
  const view = await table.getViewById(selection.viewId);
  const gridView = view as unknown as IGridView;

  let recordIds: string[] = [];
  let multiSelectSupported = false;
  if (typeof gridView.getSelectedRecordIdList === 'function') {
    multiSelectSupported = true;
    recordIds = await gridView.getSelectedRecordIdList();
  } else if (selection.recordId) {
    recordIds = [selection.recordId];
  }

  const [tableName, viewName, fieldMetas] = await Promise.all([
    table.getName(),
    view.getName(),
    table.getFieldMetaList(),
  ]);
  const fields: FieldInfo[] = fieldMetas
    .filter((f) => f.name.trim() !== '')
    .map((f) => ({ id: f.id, name: f.name, type: f.type, isPrimary: f.isPrimary }));

  return {
    tableId: selection.tableId,
    viewId: selection.viewId,
    tableName,
    viewName,
    fields,
    recordIds,
    multiSelectSupported,
  };
}

/** 分批读取记录 */
export async function getRecordsByIds(table: ITable, recordIds: string[]): Promise<BaseRecord[]> {
  const rows: BaseRecord[] = [];
  for (let i = 0; i < recordIds.length; i += CHUNK_SIZE) {
    const chunkIds = recordIds.slice(i, i + CHUNK_SIZE);
    const values = await table.getRecordsByIds(chunkIds);
    values.forEach((value, index) => {
      rows.push({ recordId: chunkIds[index], fields: value.fields as Record<string, unknown> });
    });
  }
  return rows;
}

/** 分页读取整张数据表的记录 */
async function getAllRecords(table: ITable): Promise<BaseRecord[]> {
  const rows: BaseRecord[] = [];
  let pageToken: number | undefined;
  // 兜底：最多翻 100 页（每页 200 条）
  for (let page = 0; page < 100; page += 1) {
    const res = await table.getRecordsByPage({ pageSize: 200, pageToken });
    res.records.forEach((record) => {
      rows.push({ recordId: record.recordId, fields: record.fields as Record<string, unknown> });
    });
    if (!res.hasMore || !res.pageToken) break;
    pageToken = res.pageToken;
  }
  return rows;
}

const SEGMENT_TYPES = new Set(['text', 'url', 'mention']);
const DATE_FIELD_TYPES = new Set<FieldType>([
  FieldType.DateTime,
  FieldType.CreatedTime,
  FieldType.ModifiedTime,
]);

/** 将单元格值转换为可读文本 */
export function cellToText(value: unknown, type: FieldType): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? '是' : '否';
  if (typeof value === 'number') {
    if (DATE_FIELD_TYPES.has(type)) return formatDate(value);
    return String(value);
  }
  if (typeof value === 'string') return value;
  if (Array.isArray(value)) return stringifyArray(value, type);
  return stringifyObject(value);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

function stringifyArray(arr: unknown[], type: FieldType): string {
  if (arr.length === 0) return '';
  const records = arr.every(isRecord) ? (arr as Record<string, unknown>[]) : null;
  if (records) {
    if (records.every((item) => SEGMENT_TYPES.has(String(item.type)))) {
      return records
        .map((item) => {
          if (item.type === 'url') {
            const text = String(item.text ?? '');
            const link = String(item.link ?? '');
            return text && link && text !== link ? `${text} ${link}` : text || link;
          }
          return String(item.text ?? '');
        })
        .join('');
    }
    if (records.every((item) => 'token' in item && 'size' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }
    if (records.every((item) => 'text' in item && 'id' in item && !('recordIds' in item))) {
      return records.map((item) => String(item.text ?? '')).filter(Boolean).join(', ');
    }
    if (records.every((item) => 'email' in item || 'enName' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }
    if (records.every((item) => 'avatarUrl' in item)) {
      return records.map((item) => String(item.name ?? '')).filter(Boolean).join(', ');
    }
  }
  return arr.map((item) => cellToText(item, type)).filter(Boolean).join(', ');
}

function stringifyObject(obj: unknown): string {
  if (!isRecord(obj)) return String(obj ?? '');
  if ('value' in obj && 'status' in obj) return String(obj.value ?? '');
  if ('recordIds' in obj && 'tableId' in obj) return String(obj.text ?? '');
  if ('text' in obj && 'id' in obj) return String(obj.text ?? '');
  if ('fullAddress' in obj || 'location' in obj) {
    return String(obj.fullAddress || obj.name || obj.location || '');
  }
  if (SEGMENT_TYPES.has(String(obj.type))) return String(obj.text ?? obj.link ?? '');
  if ('text' in obj) return String(obj.text);
  if ('name' in obj) return String(obj.name);
  return '';
}

function pad2(value: number): string {
  return String(value).padStart(2, '0');
}

function formatDate(ms: number): string {
  const date = new Date(ms);
  const datePart = `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
  if (date.getHours() || date.getMinutes() || date.getSeconds()) {
    return `${datePart} ${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
  }
  return datePart;
}

/** 记录展示名：优先主字段，其次第一个非空文本字段，最后回退记录 ID */
export function recordLabel(record: BaseRecord, fields: FieldInfo[]): string {
  const primary = fields.find((f) => f.isPrimary);
  if (primary) {
    const text = cellToText(record.fields[primary.id], primary.type).trim();
    if (text) return text;
  }
  for (const field of fields) {
    if (field.type !== FieldType.Text) continue;
    const text = cellToText(record.fields[field.id], field.type).trim();
    if (text) return text;
  }
  return `记录${record.recordId.slice(-6)}`;
}

/** 读取记录某个附件字段的附件列表 */
export function attachmentsOf(record: BaseRecord, fieldId: string): IOpenAttachment[] {
  const value = record.fields[fieldId];
  if (!Array.isArray(value)) return [];
  return value.filter(
    (item): item is IOpenAttachment =>
      isRecord(item) && typeof item.token === 'string' && typeof item.name === 'string',
  );
}

/** 下载附件为 File */
export async function downloadAttachment(
  table: ITable,
  attachment: IOpenAttachment,
  fieldId: string,
  recordId: string,
): Promise<File> {
  const urls = await table.getCellAttachmentUrls([attachment.token], fieldId, recordId);
  const url = urls && urls[0];
  if (!url) throw new Error(`无法获取附件链接：${attachment.name}`);
  const response = await fetch(url);
  if (!response.ok) throw new Error(`下载失败（${response.status}）：${attachment.name}`);
  const blob = await response.blob();
  return new File([blob], attachment.name, {
    type: attachment.type || blob.type || 'application/octet-stream',
  });
}

/** 上传文件并返回可直接写入附件字段的附件对象 */
export async function uploadFiles(files: File[]): Promise<IOpenAttachment[]> {
  if (files.length === 0) return [];
  const tokens = await bitable.base.batchUploadFile(files);
  const now = Date.now();
  return files.map((file, index) => ({
    name: file.name,
    size: file.size,
    type: file.type || 'application/octet-stream',
    token: tokens[index],
    timeStamp: now,
  }));
}

/** 将附件写入记录的附件字段 */
export async function setAttachmentCell(
  table: ITable,
  recordId: string,
  fieldId: string,
  attachments: IOpenAttachment[],
): Promise<void> {
  await table.setCellValue(fieldId, recordId, attachments);
}

/** 构造文本字段的单元格值（Base 文本字段的标准 segment 结构） */
function textCell(text: string): IOpenCellValue {
  return [{ type: 'text', text }] as unknown as IOpenCellValue;
}

/** 将文本写入记录的文本字段 */
export async function setTextCell(
  table: ITable,
  recordId: string,
  fieldId: string,
  text: string,
): Promise<void> {
  await table.setCellValue(fieldId, recordId, textCell(text));
}

/** 将数字写入记录的数字字段（隐藏字段同样可写入） */
export async function setNumberCell(
  table: ITable,
  recordId: string,
  fieldId: string,
  value: number,
): Promise<void> {
  await table.setCellValue(fieldId, recordId, value);
}

const ATTACHMENT_SUFFIX = '_附件';

/** 找到指定名称的附件字段，不存在则自动创建（同名但非附件字段时加后缀） */
export async function ensureAttachmentField(table: ITable, name: string): Promise<string> {
  const metas = await table.getFieldMetaList();
  const sameName = metas.find((f) => f.name === name);
  if (sameName) {
    if (sameName.type === FieldType.Attachment) return sameName.id;
    const altName = `${name}${ATTACHMENT_SUFFIX}`;
    const alt = metas.find((f) => f.name === altName && f.type === FieldType.Attachment);
    if (alt) return alt.id;
    return (await table.addField({ name: altName, type: FieldType.Attachment })) as string;
  }
  return (await table.addField({ name, type: FieldType.Attachment })) as string;
}

/** 找到指定名称的文本字段，不存在则自动创建（同名但非文本字段时加后缀） */
export async function ensureTextField(table: ITable, name: string): Promise<string> {
  const metas = await table.getFieldMetaList();
  const sameName = metas.find((f) => f.name === name);
  if (sameName) {
    if (sameName.type === FieldType.Text) return sameName.id;
    const altName = `${name}_文本`;
    const alt = metas.find((f) => f.name === altName && f.type === FieldType.Text);
    if (alt) return alt.id;
    return (await table.addField({ name: altName, type: FieldType.Text })) as string;
  }
  return (await table.addField({ name, type: FieldType.Text })) as string;
}

/** 合并结果表字段定义 */
const RESULT_TABLE_FIELDS = {
  file: '合并文件',
  batch: '合并批次',
  sourceCount: '源记录数',
  rowCount: '合并行数',
  fileList: '源文件清单',
  createdAt: '生成时间',
} as const;

/** 找到或创建合并结果表 */
export async function ensureResultTable(tableName: string): Promise<string> {
  const metas = await bitable.base.getTableMetaList();
  const existing = metas.find((m) => m.name === tableName);
  if (existing) return existing.id;
  try {
    const res = await bitable.base.addTable({
      name: tableName,
      fields: [
        { name: RESULT_TABLE_FIELDS.batch, type: FieldType.Text },
        { name: RESULT_TABLE_FIELDS.file, type: FieldType.Attachment },
        { name: RESULT_TABLE_FIELDS.sourceCount, type: FieldType.Number },
        { name: RESULT_TABLE_FIELDS.rowCount, type: FieldType.Number },
        { name: RESULT_TABLE_FIELDS.fileList, type: FieldType.Text },
        { name: RESULT_TABLE_FIELDS.createdAt, type: FieldType.Text },
      ],
    });
    return res.tableId;
  } catch {
    // 部分宿主不支持带字段建表，回退为只建表再逐个添加字段
    const res = await bitable.base.addTable({ name: tableName, fields: [] });
    const table = await bitable.base.getTableById(res.tableId);
    await table.addField({ name: RESULT_TABLE_FIELDS.batch, type: FieldType.Text });
    await table.addField({ name: RESULT_TABLE_FIELDS.file, type: FieldType.Attachment });
    await table.addField({ name: RESULT_TABLE_FIELDS.sourceCount, type: FieldType.Number });
    await table.addField({ name: RESULT_TABLE_FIELDS.rowCount, type: FieldType.Number });
    await table.addField({ name: RESULT_TABLE_FIELDS.fileList, type: FieldType.Text });
    await table.addField({ name: RESULT_TABLE_FIELDS.createdAt, type: FieldType.Text });
    return res.tableId;
  }
}

/** 按字段名向结果表新增一条记录 */
export async function addResultRecord(
  tableId: string,
  values: {
    attachments: IOpenAttachment[];
    batch: string;
    sourceCount: number;
    rowCount: number;
    fileList: string;
    createdAt: string;
  },
): Promise<void> {
  const table = await bitable.base.getTableById(tableId);
  const metas = await table.getFieldMetaList();
  const idOf = (name: string): string | null => metas.find((f) => f.name === name)?.id ?? null;
  const fields: Record<string, IOpenCellValue> = {};
  const fileId = idOf(RESULT_TABLE_FIELDS.file);
  const batchId = idOf(RESULT_TABLE_FIELDS.batch);
  const sourceId = idOf(RESULT_TABLE_FIELDS.sourceCount);
  const rowId = idOf(RESULT_TABLE_FIELDS.rowCount);
  const listId = idOf(RESULT_TABLE_FIELDS.fileList);
  const timeId = idOf(RESULT_TABLE_FIELDS.createdAt);
  if (fileId) fields[fileId] = values.attachments;
  if (batchId) fields[batchId] = textCell(values.batch);
  if (sourceId) fields[sourceId] = values.sourceCount;
  if (rowId) fields[rowId] = values.rowCount;
  if (listId) fields[listId] = textCell(values.fileList);
  if (timeId) fields[timeId] = textCell(values.createdAt);
  await table.addRecord({ fields });
}

/** 从整张表指定附件字段中收集 .docx 模板候选 */
export async function listTemplateCandidates(
  table: ITable,
  fieldId: string,
  fields: FieldInfo[],
): Promise<TemplateCandidate[]> {
  const records = await getAllRecords(table);
  const candidates: TemplateCandidate[] = [];
  records.forEach((record) => {
    const attachments = attachmentsOf(record, fieldId);
    attachments.forEach((attachment) => {
      if (/\.docx$/i.test(attachment.name)) {
        candidates.push({
          recordId: record.recordId,
          recordLabel: recordLabel(record, fields),
          fieldId,
          attachment,
        });
      }
    });
  });
  return candidates;
}

/** 触发浏览器下载 */
export function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 2000);
}
