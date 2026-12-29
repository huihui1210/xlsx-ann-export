import type { CategoryRule } from './category-rules';
import { defaultRules, normalizeRules } from './category-rules';
import { DEFAULT_NAMING_TEMPLATE } from './ann-template';

export const AUTO_FIELD = '__auto__';
export const MERGE_RESULT_FIELD_NAME = '合并结果';
export const ANN_FIELD_NAME = '公告文件';
/** 旧版默认命名规则（读取旧配置时迁移为新默认值） */
const LEGACY_NAMING_TEMPLATE = '{记录名称}_{类别}_公告';

export interface PluginSettings {
  /** 源附件字段（含作业类别 Excel） */
  sourceFieldId: string;

  /** 合并：表头所在行号 */
  mergeHeaderRow: number;
  /** 合并：工作表范围 */
  mergeSheetMode: 'first' | 'all';
  /** 合并：回写到当前记录附件字段 */
  mergeWriteBack: boolean;
  /** 合并：回写目标字段 ID 或 AUTO_FIELD */
  mergeResultFieldId: string;
  /** 合并：写入独立数据表 */
  mergeWriteTable: boolean;
  /** 合并：独立数据表名称 */
  mergeTableName: string;
  /** 合并：下载到本地 */
  mergeDownload: boolean;

  /** 判定：Excel 中作业类别列的列名 */
  categoryColumnName: string;
  /** 判定：类别规则（顺序即优先级） */
  categoryRules: CategoryRule[];
  /** 判定：回写类别/类别数字到文本字段 */
  categoryWriteBack: boolean;
  categoryNameFieldName: string;
  categoryNumberFieldName: string;
  /** 判定：回填各类别数量到同名数字字段（隐藏字段同样可写） */
  categoryCountWriteBack: boolean;

  /** 公告：模板所在数据表 ID（空 = 当前数据表） */
  templateTableId: string;
  /** 公告：模板附件字段（模板所在表的字段 ID） */
  templateFieldId: string;
  /** 公告：选中的模板候选 `${recordId}|${token}` */
  templateKey: string;
  /** 公告：日期来源字段名（如“日期展示”，支持单日与区间；区间逐日生成多份） */
  dateFieldName: string;
  /** 公告：文件命名模板 */
  annNamingTemplate: string;
  /** 公告：生成 Word */
  annWriteDocx: boolean;
  /** 公告：生成 PDF */
  annWritePdf: boolean;
  /** 公告：回写附件字段 ID 或 AUTO_FIELD */
  annFieldId: string;
}

export function defaultSettings(): PluginSettings {
  return {
    sourceFieldId: '',
    mergeHeaderRow: 1,
    mergeSheetMode: 'first',
    mergeWriteBack: true,
    mergeResultFieldId: AUTO_FIELD,
    mergeWriteTable: false,
    mergeTableName: '合并结果表',
    mergeDownload: false,
    categoryColumnName: '作业类别',
    categoryRules: defaultRules(),
    categoryWriteBack: false,
    categoryNameFieldName: '作业类别',
    categoryNumberFieldName: '类别数字',
    categoryCountWriteBack: true,
    templateTableId: '',
    templateFieldId: '',
    templateKey: '',
    dateFieldName: '日期展示',
    annNamingTemplate: DEFAULT_NAMING_TEMPLATE,
    annWriteDocx: true,
    annWritePdf: true,
    annFieldId: AUTO_FIELD,
  };
}

const STORAGE_PREFIX = 'xlsx-ann-export:settings:';

export function loadSettings(tableId: string): PluginSettings {
  const defaults = defaultSettings();
  try {
    const raw = window.localStorage.getItem(`${STORAGE_PREFIX}${tableId}`);
    if (!raw) return defaults;
    const data = JSON.parse(raw) as Partial<PluginSettings>;
    return {
      ...defaults,
      ...data,
      mergeSheetMode: data.mergeSheetMode === 'all' ? 'all' : 'first',
      mergeHeaderRow:
        typeof data.mergeHeaderRow === 'number' && data.mergeHeaderRow >= 1
          ? Math.floor(data.mergeHeaderRow)
          : defaults.mergeHeaderRow,
      mergeTableName: data.mergeTableName || defaults.mergeTableName,
      categoryColumnName: data.categoryColumnName || defaults.categoryColumnName,
      categoryRules: data.categoryRules ? normalizeRules(data.categoryRules) : defaults.categoryRules,
      categoryNameFieldName: data.categoryNameFieldName || defaults.categoryNameFieldName,
      categoryNumberFieldName: data.categoryNumberFieldName || defaults.categoryNumberFieldName,
      annNamingTemplate:
        !data.annNamingTemplate || data.annNamingTemplate === LEGACY_NAMING_TEMPLATE
          ? defaults.annNamingTemplate
          : data.annNamingTemplate,
      dateFieldName: data.dateFieldName || defaults.dateFieldName,
      templateTableId: data.templateTableId || '',
      annFieldId: data.annFieldId || AUTO_FIELD,
      mergeResultFieldId: data.mergeResultFieldId || AUTO_FIELD,
    };
  } catch {
    return defaults;
  }
}

export function saveSettings(tableId: string, settings: PluginSettings): void {
  try {
    window.localStorage.setItem(`${STORAGE_PREFIX}${tableId}`, JSON.stringify(settings));
  } catch {
    // 本地存储不可用时忽略
  }
}
