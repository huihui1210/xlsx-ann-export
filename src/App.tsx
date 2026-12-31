import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { bitable, FieldType } from '@lark-base-open/js-sdk';
import type { IOpenAttachment, ITable } from '@lark-base-open/js-sdk';
import {
  AUTO_FIELD,
  ANN_FIELD_NAME,
  MERGE_RESULT_FIELD_NAME,
  defaultSettings,
  loadSettings,
  saveSettings,
  type PluginSettings,
} from './store';
import {
  addResultRecord,
  attachmentsOf,
  cellToText,
  downloadAttachment,
  downloadBlob,
  ensureAttachmentField,
  ensureResultTable,
  getContext,
  getRecordsByIds,
  listTemplateCandidates,
  readSelectionSignature,
  recordLabel,
  setAttachmentCell,
  setNumberCell,
  uploadFiles,
  type BaseRecord,
  type ContextInfo,
  type FieldInfo,
  type TemplateCandidate,
} from './bitable-helper';
import {
  isExcelFileName,
  mergeWorkbooks,
  parseExcelFile,
  type MergeInputFile,
  type MergeOutput,
} from './excel-core';
import {
  CONDITION_LABELS,
  CONDITION_OPTIONS,
  defaultRules,
  judgeAttachment,
  summarizeRecord,
  type AttachmentJudgement,
  type CategoryCondition,
  type CategoryRule,
  type RecordJudgement,
} from './category-rules';
import {
  DOCX_MIME,
  buildAnnounceVariables,
  buildFileName,
  filterDatesBySheets,
  findSheetNameForDate,
  parseDateDisplay,
  renderAnnouncement,
} from './ann-template';
import { docxBlobToPdf } from './ann-pdf';
import './styles.css';

type BusyAction = 'merge' | 'judge' | 'announce' | null;
type TabKey = 'merge' | 'judge' | 'announce';
type LogLevel = 'success' | 'error' | 'warn' | 'info';

interface LogItem {
  id: number;
  level: LogLevel;
  text: string;
}

interface MergeSummary {
  fileName: string;
  firstFileName: string;
  sourceFileCount: number;
  totalDataRows: number;
  skipped: number;
  sheets: MergeOutput['sheetSummaries'];
}

interface Tally {
  recordCount: number;
  matchedRecords: number;
  rowCount: number;
  items: { name: string; number: string; count: number }[];
}

const TABS: { key: TabKey; label: string }[] = [
  { key: 'announce', label: '公告生成' },
  { key: 'merge', label: 'Excel 合并' },
  { key: 'judge', label: '判定与汇算' },
];

function errMsg(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function pad2(value: number): string {
  return String(value).padStart(2, '0');
}

function formatNow(date: Date): string {
  return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())} ${pad2(date.getHours())}:${pad2(date.getMinutes())}:${pad2(date.getSeconds())}`;
}

function formatYmd(date: Date): string {
  return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
}

function isSameContext(a: ContextInfo | null, b: ContextInfo): boolean {
  if (!a) return false;
  if (a.tableId !== b.tableId || a.viewId !== b.viewId) return false;
  if (a.recordIds.join(',') !== b.recordIds.join(',')) return false;
  if (a.multiSelectSupported !== b.multiSelectSupported) return false;
  if (a.fields.length !== b.fields.length) return false;
  return a.fields.every(
    (f, idx) =>
      f.id === b.fields[idx].id &&
      f.name === b.fields[idx].name &&
      f.type === b.fields[idx].type &&
      f.isPrimary === b.fields[idx].isPrimary,
  );
}

/** 将一条记录的所有字段值转为“字段名 → 文本”，供公告模板按 {{字段名}} 引用 */
function buildRecordScope(fields: FieldInfo[], record: BaseRecord): Record<string, string> {
  const scope: Record<string, string> = {};
  fields.forEach((field) => {
    const name = field.name.trim();
    if (!name) return;
    scope[name] = cellToText(record.fields[field.id], field.type).trim();
  });
  return scope;
}

/**
 * 按当天工作表统计覆盖公告作用域的数量字段：
 * 类别同名字段取当天行数，汇总字段（维修/项目/作业计划）按当天类别合计重算。
 */
function buildDayScope(
  baseScope: Record<string, string>,
  dayCounts: Record<string, number> | null,
  rules: CategoryRule[],
): Record<string, string> {
  if (!dayCounts) return baseScope;
  const scope = { ...baseScope };
  let repair = 0;
  let project = 0;
  rules.forEach((rule) => {
    const name = rule.name.trim();
    if (!name) return;
    const count = dayCounts[name] ?? 0;
    if (name in scope) scope[name] = String(count);
    if (rule.condition.startsWith('project')) project += count;
    else repair += count;
  });
  for (const key of ['维修作业', '维修']) {
    if (key in scope) scope[key] = String(repair);
  }
  for (const key of ['项目作业', '项目']) {
    if (key in scope) scope[key] = String(project);
  }
  for (const key of ['作业计划', '总计划']) {
    if (key in scope) scope[key] = String(repair + project);
  }
  return scope;
}

export default function App() {
  const [ctx, setCtx] = useState<ContextInfo | null>(null);
  const [checking, setChecking] = useState(true);
  const [notInHost, setNotInHost] = useState(false);
  const [settings, setSettings] = useState<PluginSettings>(defaultSettings);
  const [settingsTableId, setSettingsTableId] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<TabKey>('announce');
  const [busy, setBusy] = useState<BusyAction>(null);
  const [progress, setProgress] = useState<{ label: string; done: number; total: number } | null>(null);
  const [logs, setLogs] = useState<LogItem[]>([]);
  const [logsCollapsed, setLogsCollapsed] = useState(false);
  const [mergeSummary, setMergeSummary] = useState<MergeSummary | null>(null);
  const [judgements, setJudgements] = useState<RecordJudgement[] | null>(null);
  const [templateCandidates, setTemplateCandidates] = useState<TemplateCandidate[]>([]);
  const [templateLoading, setTemplateLoading] = useState(false);
  const [baseTables, setBaseTables] = useState<{ id: string; name: string }[]>([]);
  const [templateTableFields, setTemplateTableFields] = useState<FieldInfo[]>([]);

  const refreshingRef = useRef(false);
  const signatureRef = useRef('');
  const logSeqRef = useRef(0);
  const logTimerRef = useRef<number | null>(null);

  const pushLog = useCallback((level: LogLevel, text: string) => {
    logSeqRef.current += 1;
    const item: LogItem = { id: logSeqRef.current, level, text };
    setLogs((prev) => [...prev.slice(-199), item]);
  }, []);

  const clearLogTimer = useCallback(() => {
    if (logTimerRef.current !== null) {
      window.clearTimeout(logTimerRef.current);
      logTimerRef.current = null;
    }
  }, []);

  const collapseLogs = useCallback(() => {
    clearLogTimer();
    setLogsCollapsed(true);
  }, [clearLogTimer]);

  const expandLogs = useCallback(() => {
    clearLogTimer();
    setLogsCollapsed(false);
  }, [clearLogTimer]);

  const clearPanel = useCallback(() => {
    clearLogTimer();
    setLogs([]);
    setMergeSummary(null);
    setJudgements(null);
  }, [clearLogTimer]);

  // 有新日志时展开执行记录，3 秒后自动收起
  useEffect(() => {
    clearLogTimer();
    if (logs.length === 0) return;
    setLogsCollapsed(false);
    logTimerRef.current = window.setTimeout(() => {
      logTimerRef.current = null;
      setLogsCollapsed(true);
    }, 3000);
  }, [logs, clearLogTimer]);

  useEffect(() => clearLogTimer, [clearLogTimer]);

  const refreshContext = useCallback(async (silent = false) => {
    if (refreshingRef.current) return;
    refreshingRef.current = true;
    try {
      const info = await getContext();
      signatureRef.current = `${info.tableId}|${info.viewId}|${info.recordIds.join(',')}`;
      setCtx((prev) => (isSameContext(prev, info) ? prev : info));
      if (!silent) setNotInHost(false);
    } catch {
      if (!silent) setNotInHost(window.top === window);
    } finally {
      refreshingRef.current = false;
      if (!silent) setChecking(false);
    }
  }, []);

  useEffect(() => {
    void refreshContext();
    let unsubscribe: () => void = () => undefined;
    try {
      unsubscribe = bitable.base.onSelectionChange(() => void refreshContext(true));
    } catch {
      // 非多维表格环境时忽略
    }
    const timer = window.setInterval(async () => {
      try {
        if (refreshingRef.current) return;
        const sig = await readSelectionSignature();
        if (sig && sig !== signatureRef.current) {
          void refreshContext(true);
        }
      } catch {
        // 忽略轮询异常
      }
    }, 800);
    return () => {
      unsubscribe();
      window.clearInterval(timer);
    };
  }, [refreshContext]);

  // 切换数据表时载入配置并清空中间结果
  useEffect(() => {
    if (!ctx) return;
    if (settingsTableId === ctx.tableId) return;
    setSettings(loadSettings(ctx.tableId));
    setSettingsTableId(ctx.tableId);
    setJudgements(null);
    setMergeSummary(null);
    setLogs([]);
    setTemplateCandidates([]);
  }, [ctx, settingsTableId]);

  // 配置变更后持久化
  useEffect(() => {
    if (settingsTableId && ctx?.tableId === settingsTableId) {
      saveSettings(settingsTableId, settings);
    }
  }, [settings, settingsTableId, ctx?.tableId]);

  // 选中记录变化时清空旧的判定预览
  const selectedKey = ctx ? `${ctx.tableId}|${ctx.recordIds.join(',')}` : '';
  const lastSelectedKeyRef = useRef('');
  useEffect(() => {
    if (lastSelectedKeyRef.current && lastSelectedKeyRef.current !== selectedKey) {
      setJudgements(null);
    }
    lastSelectedKeyRef.current = selectedKey;
  }, [selectedKey]);

  // 类别规则、列名或源字段变化后，旧判定结果失效
  useEffect(() => {
    setJudgements(null);
  }, [settings.categoryRules, settings.categoryColumnName, settings.sourceFieldId]);

  const attachmentFields = useMemo(
    () => (ctx ? ctx.fields.filter((f) => f.type === FieldType.Attachment) : []),
    [ctx],
  );
  const validSourceFieldId = attachmentFields.some((f) => f.id === settings.sourceFieldId)
    ? settings.sourceFieldId
    : '';
  // 模板所在表：空表示当前数据表
  const validTemplateTableId =
    settings.templateTableId &&
    baseTables.some((t) => t.id === settings.templateTableId && t.id !== ctx?.tableId)
      ? settings.templateTableId
      : '';
  const templateAttachmentFields = useMemo(
    () => templateTableFields.filter((f) => f.type === FieldType.Attachment),
    [templateTableFields],
  );
  const validTemplateFieldId = templateAttachmentFields.some(
    (f) => f.id === settings.templateFieldId,
  )
    ? settings.templateFieldId
    : '';

  // 读取 base 下所有数据表（供选择模板所在表）
  useEffect(() => {
    if (!ctx) return;
    let cancelled = false;
    (async () => {
      try {
        const metas = await bitable.base.getTableMetaList();
        if (!cancelled) setBaseTables(metas.map((m) => ({ id: m.id, name: m.name })));
      } catch {
        if (!cancelled) setBaseTables([]);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [ctx?.tableId]);

  // 读取模板所在表的字段列表（空 = 当前数据表）
  useEffect(() => {
    if (!ctx) {
      setTemplateTableFields([]);
      return;
    }
    const targetTableId = validTemplateTableId || ctx.tableId;
    let cancelled = false;
    (async () => {
      try {
        const table = await bitable.base.getTableById(targetTableId);
        const metas = await table.getFieldMetaList();
        if (cancelled) return;
        setTemplateTableFields(
          metas
            .filter((f) => f.name.trim() !== '')
            .map((f) => ({ id: f.id, name: f.name, type: f.type, isPrimary: f.isPrimary })),
        );
      } catch {
        if (!cancelled) setTemplateTableFields([]);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [ctx?.tableId, validTemplateTableId]);

  // 读取模板候选（按模板所在表与模板附件字段）
  useEffect(() => {
    if (!ctx || !validTemplateFieldId) {
      setTemplateCandidates([]);
      return;
    }
    const targetTableId = validTemplateTableId || ctx.tableId;
    let cancelled = false;
    setTemplateLoading(true);
    (async () => {
      try {
        const table = await bitable.base.getTableById(targetTableId);
        const list = await listTemplateCandidates(table, validTemplateFieldId, templateTableFields);
        if (cancelled) return;
        setTemplateCandidates(list);
        setSettings((prev) => {
          if (list.length === 0) return prev.templateKey ? { ...prev, templateKey: '' } : prev;
          const exists = list.some((c) => `${c.recordId}|${c.attachment.token}` === prev.templateKey);
          if (exists) return prev;
          return { ...prev, templateKey: `${list[0].recordId}|${list[0].attachment.token}` };
        });
      } catch (error) {
        if (!cancelled) pushLog('warn', `读取模板失败：${errMsg(error)}`);
      } finally {
        if (!cancelled) setTemplateLoading(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [ctx?.tableId, validTemplateTableId, validTemplateFieldId, templateTableFields, pushLog]);

  // 汇算统计：基于判定结果汇总各类别数量
  const tally = useMemo<Tally | null>(() => {
    if (!judgements || judgements.length === 0) return null;
    const counts = new Map<string, { number: string; count: number }>();
    let rowCount = 0;
    let matchedRecords = 0;
    judgements.forEach((j) => {
      if (j.matched) matchedRecords += 1;
      j.attachments.forEach((a) => {
        a.rows.forEach((r) => {
          rowCount += 1;
          const key = r.matched ? r.category : '未匹配';
          const prev = counts.get(key);
          counts.set(key, {
            number: r.matched ? r.number : '',
            count: (prev?.count ?? 0) + 1,
          });
        });
      });
    });
    const items: { name: string; number: string; count: number }[] = [];
    settings.categoryRules.forEach((rule) => {
      const entry = counts.get(rule.name);
      if (entry && entry.count > 0) {
        items.push({ name: rule.name, number: entry.number || rule.number, count: entry.count });
        counts.delete(rule.name);
      }
    });
    counts.forEach((value, key) => items.push({ name: key, number: value.number, count: value.count }));
    return { recordCount: judgements.length, matchedRecords, rowCount, items };
  }, [judgements, settings.categoryRules]);

  /* ---------------- 合并 ---------------- */

  const runMerge = async () => {
    if (busy || !ctx) return;
    if (ctx.recordIds.length === 0) {
      pushLog('warn', '请先在表格视图中勾选记录');
      return;
    }
    if (!validSourceFieldId) {
      pushLog('warn', '请先选择源附件字段');
      return;
    }
    if (!settings.mergeWriteBack && !settings.mergeWriteTable && !settings.mergeDownload) {
      pushLog('warn', '请至少勾选一种合并结果存放方式');
      return;
    }
    setBusy('merge');
    setLogs([]);
    setMergeSummary(null);
    try {
      const table = await bitable.base.getTableById(ctx.tableId);
      setProgress({ label: '读取选中记录', done: 0, total: 1 });
      const records = await getRecordsByIds(table, ctx.recordIds);

      const rawTasks: { record: BaseRecord; label: string; attachment: IOpenAttachment; order: number }[] = [];
      records.forEach((record, recordIdx) => {
        const label = recordLabel(record, ctx.fields);
        attachmentsOf(record, validSourceFieldId).forEach((attachment) => {
          if (isExcelFileName(attachment.name)) {
            rawTasks.push({ record, label, attachment, order: recordIdx });
          }
        });
      });
      if (rawTasks.length === 0) {
        pushLog('warn', '选中记录在源附件字段中没有可合并的 Excel 文件');
        return;
      }

      // 按文件创建（上传）时间升序排列：最早的文件作为首份（沿用其表头），其余依次追加在其后
      const createdFieldId = ctx.fields.find((f) => f.type === FieldType.CreatedTime)?.id;
      const recordCreatedTime = (record: BaseRecord): number => {
        if (!createdFieldId) return 0;
        const value = record.fields[createdFieldId];
        return typeof value === 'number' && Number.isFinite(value) ? value : 0;
      };
      const tasks = rawTasks
        .map((task, idx) => ({
          task,
          idx,
          time: task.attachment.timeStamp || recordCreatedTime(task.record) || 0,
        }))
        .sort((a, b) => a.time - b.time || a.idx - b.idx)
        .map((item) => item.task);
      const firstFileName = tasks[0].attachment.name;

      const inputs: MergeInputFile[] = [];
      let templateBuffer: ArrayBuffer | undefined;
      for (let i = 0; i < tasks.length; i += 1) {
        const task = tasks[i];
        setProgress({
          label: `读取附件 ${i + 1}/${tasks.length}：${task.attachment.name}`,
          done: i,
          total: tasks.length,
        });
        try {
          const file = await downloadAttachment(
            table,
            task.attachment,
            validSourceFieldId,
            task.record.recordId,
          );
          const workbook = await parseExcelFile(file);
          if (!templateBuffer && inputs.length === 0) {
            templateBuffer = await file.arrayBuffer();
          }
          inputs.push({
            recordId: task.record.recordId,
            recordLabel: task.label,
            fileName: task.attachment.name,
            workbook,
          });
        } catch (error) {
          pushLog('warn', `跳过 ${task.label} / ${task.attachment.name}：${errMsg(error)}`);
        }
      }
      if (inputs.length === 0) {
        pushLog('error', '没有可合并的 Excel 文件');
        return;
      }

      setProgress({ label: '合并数据行', done: 0, total: 1 });
      const merged = await mergeWorkbooks(inputs, {
        headerRow: settings.mergeHeaderRow,
        sheetMode: settings.mergeSheetMode,
        templateBuffer,
      });

      const now = new Date();
      const stamp = `${now.getFullYear()}${pad2(now.getMonth() + 1)}${pad2(now.getDate())}_${pad2(now.getHours())}${pad2(now.getMinutes())}${pad2(now.getSeconds())}`;
      const fileName = `合并结果_${stamp}.xlsx`;
      const mergedFile = new File([merged.blob], fileName, { type: merged.blob.type });

      setProgress({ label: '上传合并文件', done: 0, total: 1 });
      const attachments = await uploadFiles([mergedFile]);

      if (settings.mergeWriteBack) {
        const targetExists = attachmentFields.some((f) => f.id === settings.mergeResultFieldId);
        const targetFieldId = targetExists
          ? settings.mergeResultFieldId
          : await ensureAttachmentField(table, MERGE_RESULT_FIELD_NAME);
        let written = 0;
        for (const record of records) {
          try {
            await setAttachmentCell(table, record.recordId, targetFieldId, attachments);
            written += 1;
          } catch (error) {
            pushLog('warn', `回写 ${recordLabel(record, ctx.fields)} 失败：${errMsg(error)}`);
          }
        }
        const fieldName =
          ctx.fields.find((f) => f.id === targetFieldId)?.name ??
          (targetExists ? '所选字段' : MERGE_RESULT_FIELD_NAME);
        pushLog('success', `已回写合并文件到 ${written} 条记录的「${fieldName}」字段`);
      }

      if (settings.mergeWriteTable) {
        const tableName = settings.mergeTableName.trim() || '合并结果表';
        const resultTableId = await ensureResultTable(tableName);
        await addResultRecord(resultTableId, {
          attachments,
          batch: `合并批次 ${stamp}`,
          sourceCount: merged.sourceFileCount,
          rowCount: merged.totalDataRows,
          fileList: inputs.map((item) => `${item.recordLabel}/${item.fileName}`).join('\n'),
          createdAt: formatNow(now),
        });
        pushLog('success', `已写入独立数据表「${tableName}」`);
      }

      if (settings.mergeDownload) {
        downloadBlob(merged.blob, fileName);
        pushLog('success', `已下载到本地：${fileName}`);
      }

      const reindexed =
        merged.sheetSummaries.length > 0 && merged.sheetSummaries.every((s) => s.sequenceReindexed);
      setMergeSummary({
        fileName,
        firstFileName,
        sourceFileCount: merged.sourceFileCount,
        totalDataRows: merged.totalDataRows,
        skipped: tasks.length - inputs.length,
        sheets: merged.sheetSummaries,
      });
      pushLog(
        'info',
        `表头与样式沿用首份文件「${firstFileName}」${inputs.length > 1 ? `，其余 ${inputs.length - 1} 份按上传时间先后追加` : ''}${reindexed ? `，序号已重排为 1~${merged.totalDataRows}` : ''}`,
      );
      pushLog(
        'success',
        `合并完成：${merged.sourceFileCount} 个文件，共 ${merged.totalDataRows} 行数据${merged.sheetSummaries.length > 1 ? `，${merged.sheetSummaries.length} 个工作表` : ''}`,
      );
      merged.warnings.forEach((w) => pushLog('warn', w));
      void refreshContext(true);
    } catch (error) {
      pushLog('error', `合并失败：${errMsg(error)}`);
    } finally {
      setBusy(null);
      setProgress(null);
    }
  };

  /* ---------------- 判定 ---------------- */

  const computeJudgements = async (
    table: ITable,
    currentCtx: ContextInfo,
    records: BaseRecord[],
    sourceFieldId: string,
  ): Promise<RecordJudgement[]> => {
    const results: RecordJudgement[] = [];
    for (let i = 0; i < records.length; i += 1) {
      const record = records[i];
      const label = recordLabel(record, currentCtx.fields);
      setProgress({ label: `判定类别 ${i + 1}/${records.length}：${label}`, done: i, total: records.length });
      const attachments = attachmentsOf(record, sourceFieldId).filter((a) => isExcelFileName(a.name));
      const fileJudges: AttachmentJudgement[] = [];
      for (const attachment of attachments) {
        try {
          const file = await downloadAttachment(table, attachment, sourceFieldId, record.recordId);
          const workbook = await parseExcelFile(file);
          fileJudges.push(
            judgeAttachment(attachment.name, workbook, settings.categoryRules, settings.categoryColumnName),
          );
        } catch (error) {
          fileJudges.push({
            fileName: attachment.name,
            sheetName: '',
            headerRow: 0,
            columnName: settings.categoryColumnName,
            rows: [],
            category: '',
            number: '',
            matched: false,
            conflict: false,
            sheetNames: [],
            message: `读取失败：${errMsg(error)}`,
          });
        }
      }
      results.push(summarizeRecord(record.recordId, label, fileJudges));
    }
    return results;
  };

  /** 将各类别数量回填到同名数字字段（隐藏字段同样可写），返回回填成功的记录数 */
  const fillCategoryCounts = async (
    table: ITable,
    results: RecordJudgement[],
  ): Promise<number> => {
    const metas = await table.getFieldMetaList();
    const numberFieldByName = new Map<string, string>();
    const ruleNames = Array.from(
      new Set(settings.categoryRules.map((rule) => rule.name.trim()).filter(Boolean)),
    );
    ruleNames.forEach((name) => {
      const field = metas.find((f) => f.type === FieldType.Number && f.name.trim() === name);
      if (field) numberFieldByName.set(name, field.id);
      else pushLog('warn', `未找到与类别“${name}”同名的数字字段，已跳过该类数量回填`);
    });
    if (numberFieldByName.size === 0) return 0;
    let filledRecords = 0;
    let skippedNoRows = 0;
    for (const r of results) {
      const hasRows = r.attachments.some((a) => a.rows.length > 0);
      if (!hasRows) {
        skippedNoRows += 1;
        pushLog('warn', `${r.recordLabel}：没有可判定的作业行，跳过数量回填`);
        continue;
      }
      try {
        for (const [name, fieldId] of numberFieldByName) {
          await setNumberCell(table, r.recordId, fieldId, r.counts[name] ?? 0);
        }
        filledRecords += 1;
      } catch (error) {
        pushLog('warn', `${r.recordLabel}：数量回填失败：${errMsg(error)}`);
      }
    }
    pushLog(
      'success',
      `已回填类别数量到数字字段（${Array.from(numberFieldByName.keys()).join('、')}）：${filledRecords} 条记录${skippedNoRows > 0 ? `，跳过 ${skippedNoRows} 条` : ''}`,
    );
    return filledRecords;
  };

  const runJudge = async () => {
    if (busy || !ctx) return;
    if (ctx.recordIds.length === 0) {
      pushLog('warn', '请先在表格视图中勾选记录');
      return;
    }
    if (!validSourceFieldId) {
      pushLog('warn', '请先选择源附件字段');
      return;
    }
    if (settings.categoryRules.length === 0) {
      pushLog('warn', '请至少保留一条类别规则');
      return;
    }
    setBusy('judge');
    setLogs([]);
    try {
      const table = await bitable.base.getTableById(ctx.tableId);
      setProgress({ label: '读取选中记录', done: 0, total: 1 });
      const records = await getRecordsByIds(table, ctx.recordIds);
      const results = await computeJudgements(table, ctx, records, validSourceFieldId);
      setJudgements(results);
      const matchedCount = results.filter((r) => r.matched).length;
      pushLog('success', `判定完成：${results.length} 条记录，已匹配 ${matchedCount} 条`);
      results
        .filter((r) => !r.matched)
        .forEach((r) => pushLog('warn', `${r.recordLabel}：${r.message ?? '未匹配'}`));
      results
        .filter((r) => r.conflict)
        .forEach((r) => pushLog('warn', `${r.recordLabel}：${r.message ?? '类别存在分歧'}`));

      if (settings.categoryCountWriteBack) {
        await fillCategoryCounts(table, results);
      }
      void refreshContext(true);
    } catch (error) {
      pushLog('error', `判定失败：${errMsg(error)}`);
    } finally {
      setBusy(null);
      setProgress(null);
    }
  };

  /* ---------------- 公告 ---------------- */

  const runAnnounce = async () => {
    if (busy || !ctx) return;
    if (ctx.recordIds.length === 0) {
      pushLog('warn', '请先在表格视图中勾选记录');
      return;
    }
    if (!validSourceFieldId) {
      pushLog('warn', '请先选择源附件字段');
      return;
    }
    if (!validTemplateFieldId) {
      pushLog('warn', '请先选择模板所在表与模板附件字段');
      return;
    }
    const template = templateCandidates.find(
      (c) => `${c.recordId}|${c.attachment.token}` === settings.templateKey,
    );
    if (!template) {
      pushLog('warn', '请先读取并选择公告模板文件');
      return;
    }
    if (!settings.annWriteDocx && !settings.annWritePdf) {
      pushLog('warn', '请至少勾选生成 Word 或 PDF');
      return;
    }
    setBusy('announce');
    setLogs([]);
    try {
      const table = await bitable.base.getTableById(ctx.tableId);
      setProgress({ label: '读取选中记录', done: 0, total: 1 });
      let records = await getRecordsByIds(table, ctx.recordIds);

      let currentJudgements = judgements;
      const haveAll =
        !!currentJudgements &&
        records.every((r) => currentJudgements!.some((j) => j.recordId === r.recordId));
      if (!haveAll) {
        currentJudgements = await computeJudgements(table, ctx, records, validSourceFieldId);
        setJudgements(currentJudgements);
        // 自动判定时同步回填数量字段，并重新读取记录，确保公式字段得到最新计算结果
        if (
          settings.categoryCountWriteBack &&
          currentJudgements.some((j) => j.attachments.some((a) => a.rows.length > 0))
        ) {
          await fillCategoryCounts(table, currentJudgements);
          await new Promise((resolve) => window.setTimeout(resolve, 300));
          records = await getRecordsByIds(table, ctx.recordIds);
        }
      }
      const judgeList = currentJudgements ?? [];

      setProgress({ label: '读取公告模板', done: 0, total: 1 });
      const templateTableId = validTemplateTableId || ctx.tableId;
      const templateTable =
        templateTableId === ctx.tableId ? table : await bitable.base.getTableById(templateTableId);
      const templateFile = await downloadAttachment(
        templateTable,
        template.attachment,
        template.fieldId,
        template.recordId,
      );
      const templateBuffer = await templateFile.arrayBuffer();

      const targetExists = attachmentFields.some((f) => f.id === settings.annFieldId);
      const annFieldId = targetExists
        ? settings.annFieldId
        : await ensureAttachmentField(table, ANN_FIELD_NAME);

      const dateFieldName = (settings.dateFieldName || '日期展示').trim();
      const dateField = ctx.fields.find((f) => f.name.trim() === dateFieldName);
      if (dateFieldName && !dateField) {
        pushLog('warn', `未找到日期字段“${dateFieldName}”，公告日期将使用当天日期`);
      }

      let okCount = 0;
      let skipCount = 0;
      let failCount = 0;

      for (let i = 0; i < records.length; i += 1) {
        const record = records[i];
        const label = recordLabel(record, ctx.fields);
        const judge = judgeList.find((j) => j.recordId === record.recordId);
        setProgress({
          label: `生成公告 ${i + 1}/${records.length}：${label}`,
          done: i,
          total: records.length,
        });
        if (!judge || !judge.matched) {
          skipCount += 1;
          pushLog('warn', `${label}：未判定出作业类别，已跳过`);
          continue;
        }
        try {
          // 日期来源：日期字段（单日 1 份；区间逐日展开，每天生成一份公告）
          const dateRaw = dateField ? cellToText(record.fields[dateField.id], dateField.type) : '';
          const parsedDates = parseDateDisplay(dateRaw);
          if (dateField && parsedDates.usedFallback) {
            pushLog(
              'warn',
              `${label}：日期字段“${dateFieldName}”为空或无法识别（${dateRaw || '空'}），已使用当天日期`,
            );
          }
          if (parsedDates.truncated) {
            pushLog('warn', `${label}：日期区间超过 ${parsedDates.dates.length} 天，已截断生成`);
          }
          // 按作业计划表的工作表名筛选：表内没有的日期当天无承诺公告，不生成
          const dates = filterDatesBySheets(parsedDates.dates, judge.sheetNames ?? []);
          if (dates.length === 0) {
            skipCount += 1;
            pushLog('warn', `${label}：日期范围内没有作业计划表对应的日期，已跳过`);
            continue;
          }

          const recordScope = buildRecordScope(ctx.fields, record);
          const files: File[] = [];
          for (let dIdx = 0; dIdx < dates.length; dIdx += 1) {
            const dayDate = dates[dIdx];
            // 公告数字取当天工作表统计（没有对应工作表时沿用记录字段值）
            const daySheet = findSheetNameForDate(judge.sheetNames ?? [], dayDate);
            const dayScope = buildDayScope(
              recordScope,
              daySheet ? judge.sheetCounts[daySheet] ?? {} : null,
              settings.categoryRules,
            );
            const dayText = formatYmd(dayDate);
            const vars = buildAnnounceVariables({
              category: judge.category,
              categoryNumber: judge.number,
              recordName: label,
              index: i + 1,
              date: dayDate,
            });
            const baseName = buildFileName(settings.annNamingTemplate, vars, '').replace(
              /\.(docx|pdf)$/i,
              '',
            );
            vars.fileName = baseName;
            setProgress({
              label: `生成公告 ${i + 1}/${records.length}（${dayText}）：${label}`,
              done: i,
              total: records.length,
            });

            const docxBlob = renderAnnouncement(templateBuffer, vars, dayScope);
            if (settings.annWriteDocx) {
              files.push(new File([docxBlob], `${baseName}.docx`, { type: DOCX_MIME }));
            }
            if (settings.annWritePdf) {
              setProgress({
                label: `生成矢量 PDF ${i + 1}/${records.length}（${dayText}）：${label}`,
                done: i,
                total: records.length,
              });
              const pdfBlob = await docxBlobToPdf(docxBlob);
              files.push(new File([pdfBlob], `${baseName}.pdf`, { type: 'application/pdf' }));
            }
          }

          const attachments = await uploadFiles(files);
          await setAttachmentCell(table, record.recordId, annFieldId, attachments);
          okCount += 1;
          pushLog(
            'success',
            `${label}：${judge.category}，${dates.length} 天共 ${files.length} 个文件`,
          );
        } catch (error) {
          failCount += 1;
          pushLog('error', `${label}：生成失败：${errMsg(error)}`);
        }
      }

      pushLog(
        okCount > 0 ? 'success' : 'warn',
        `公告生成完成：成功 ${okCount} 条，跳过 ${skipCount} 条，失败 ${failCount} 条`,
      );
      void refreshContext(true);
    } catch (error) {
      pushLog('error', `公告生成失败：${errMsg(error)}`);
    } finally {
      setBusy(null);
      setProgress(null);
    }
  };

  /* ---------------- 规则编辑 ---------------- */

  const updateRule = (id: string, patch: Partial<CategoryRule>) => {
    setSettings((prev) => ({
      ...prev,
      categoryRules: prev.categoryRules.map((rule) => (rule.id === id ? { ...rule, ...patch } : rule)),
    }));
  };

  const moveRule = (index: number, delta: number) => {
    setSettings((prev) => {
      const target = index + delta;
      if (target < 0 || target >= prev.categoryRules.length) return prev;
      const next = [...prev.categoryRules];
      const [moved] = next.splice(index, 1);
      next.splice(target, 0, moved);
      return { ...prev, categoryRules: next };
    });
  };

  const removeRule = (id: string) => {
    setSettings((prev) => ({
      ...prev,
      categoryRules: prev.categoryRules.filter((rule) => rule.id !== id),
    }));
  };

  const addRule = () => {
    setSettings((prev) => ({
      ...prev,
      categoryRules: [
        ...prev.categoryRules,
        {
          id: `r-${Date.now()}`,
          name: '新类别',
          number: '',
          condition: 'project_special',
        },
      ],
    }));
  };

  const resetRules = () => {
    setSettings((prev) => ({ ...prev, categoryRules: defaultRules() }));
  };

  /* ---------------- 渲染 ---------------- */

  const disabled = busy !== null;
  const selectedTemplate = templateCandidates.find(
    (c) => `${c.recordId}|${c.attachment.token}` === settings.templateKey,
  );
  const hasPanelContent = logs.length > 0 || mergeSummary !== null || tally !== null;

  return (
    <div className="app">
      <header className="header">
        <div className="header-icon">合</div>
        <div className="header-title">
          <h1>Excel 合并与公告生成</h1>
          <span className="version">v0.7.10</span>
        </div>
        {hasPanelContent && logsCollapsed && (
          <button type="button" className="log-pull" title="展开执行记录" onClick={expandLogs}>
            <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
              <path
                d="M2.5 4.5L6 8l3.5-3.5"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>
        )}
      </header>

      {hasPanelContent && !logsCollapsed && (
        <section className="card">
          <div className="card-top">
            <span className="card-label">执行记录</span>
            <div className="log-actions">
              <button type="button" className="text-btn" onClick={clearPanel}>
                清空
              </button>
              <button type="button" className="log-toggle" title="收起执行记录" onClick={collapseLogs}>
                <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
                  <path
                    d="M2.5 7.5L6 4l3.5 3.5"
                    fill="none"
                    stroke="currentColor"
                    strokeWidth="1.5"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              </button>
            </div>
          </div>
          {logs.length > 0 && (
            <div className="log-list">
              {logs.map((item) => (
                <div className={`log-item log-${item.level}`} key={item.id}>
                  {item.text}
                </div>
              ))}
            </div>
          )}
          {mergeSummary && (
            <div className="result-box">
              <div className="result-line">
                <span className="result-key">合并文件</span>
                <span className="result-val">{mergeSummary.fileName}</span>
              </div>
              <div className="result-line">
                <span className="result-key">首份文件</span>
                <span className="result-val">{mergeSummary.firstFileName}</span>
              </div>
              <div className="result-line">
                <span className="result-key">合并概况</span>
                <span className="result-val">
                  {mergeSummary.sourceFileCount} 个文件 / 共 {mergeSummary.totalDataRows} 行
                  {mergeSummary.skipped > 0 ? ` / 跳过 ${mergeSummary.skipped} 个` : ''}
                </span>
              </div>
              {mergeSummary.sheets.map((s) => (
                <div className="result-line" key={s.sheetName}>
                  <span className="result-key">{s.sheetName}</span>
                  <span className="result-val">
                    {s.dataRowCount} 行{s.sequenceReindexed ? ' · 序号已重排' : ''}
                  </span>
                </div>
              ))}
            </div>
          )}
          {tally && (
            <div className="tally-box">
              <div className="tally-head">
                <span>汇算统计</span>
                <span className="tally-sub">
                  {tally.recordCount} 条记录（已匹配 {tally.matchedRecords}）· {tally.rowCount} 行
                </span>
              </div>
              <div className="tally-list">
                {tally.items.map((item) => (
                  <div className="tally-item" key={item.name}>
                    <span className="tally-name">
                      {item.name}
                      {item.number ? <em>数字 {item.number}</em> : null}
                    </span>
                    <span className="tally-count">{item.count}</span>
                  </div>
                ))}
              </div>
            </div>
          )}
          {judgements && judgements.length > 0 && (
            <div className="judge-list">
              {judgements.map((j) => (
                <div className={`judge-item ${j.matched ? 'ok' : 'warn'}`} key={j.recordId}>
                  <div className="judge-head">
                    <span className="judge-name">{j.recordLabel}</span>
                    <span className={`tag ${j.matched ? 'tag-blue' : 'tag-warn'}`}>
                      {j.matched ? `${j.category} · 数字 ${j.number}` : '未匹配'}
                    </span>
                  </div>
                  {j.attachments.map((a, aIdx) =>
                    a.rows.map((r) => (
                      <div className="judge-row" key={`${aIdx}-${r.sheetName}-${r.rowNumber}`}>
                        <span className="judge-text">{r.text || '（空）'}</span>
                        <span className="judge-meta">
                          {r.rowRed && <span className="mark-red">红字</span>}
                          {r.hasFill && r.fillArgb && (
                            <span className="mark-fill">
                              <i className="swatch" style={{ background: `#${r.fillArgb.slice(2)}` }} />
                              填充
                            </span>
                          )}
                        </span>
                        <span className={`judge-cat ${r.matched ? '' : 'miss'}`}>
                          {r.matched ? r.category : '未命中'}
                        </span>
                      </div>
                    )),
                  )}
                  {j.message && <div className="judge-msg">{j.message}</div>}
                </div>
              ))}
            </div>
          )}
        </section>
      )}

      {notInHost && (
        <div className="banner banner-warning">
          当前不在多维表格中运行，请在多维表格「插件 → 自定义插件」添加本服务地址。
        </div>
      )}

      <section className="card compact-card">
        <div className="selection-row">
          <span className="selection-count">
            已选 <b>{checking ? '…' : ctx?.recordIds.length ?? 0}</b> 条
          </span>
          <span className="location" title={ctx ? `${ctx.tableName} / ${ctx.viewName}` : undefined}>
            {ctx ? `${ctx.tableName} / ${ctx.viewName}` : '未检测到数据表'}
          </span>
          <button type="button" className="text-btn" onClick={() => void refreshContext()}>
            刷新
          </button>
        </div>
        {ctx && !ctx.multiSelectSupported && (
          <p className="inline-warn">当前不是表格视图，仅能读取单条选中记录。</p>
        )}
        <div className="field-line">
          <label htmlFor="sourceField">源附件字段</label>
          <select
            id="sourceField"
            className="field-select"
            value={validSourceFieldId}
            disabled={disabled || !ctx}
            onChange={(e) => setSettings((prev) => ({ ...prev, sourceFieldId: e.target.value }))}
          >
            <option value="">请选择附件字段</option>
            {attachmentFields.map((f) => (
              <option value={f.id} key={f.id}>
                {f.name}
              </option>
            ))}
          </select>
        </div>
      </section>

      <div className="tabs" role="tablist" aria-label="功能切换">
        {TABS.map((tab) => (
          <button
            type="button"
            role="tab"
            key={tab.key}
            aria-selected={activeTab === tab.key}
            className={`tab ${activeTab === tab.key ? 'active' : ''}`}
            onClick={() => setActiveTab(tab.key)}
          >
            {tab.label}
          </button>
        ))}
      </div>

      {progress && (
        <div className="card progress-card">
          <div className="progress-label">{progress.label}</div>
          {progress.total > 1 && (
            <div className="progress-track">
              <div
                className="progress-bar"
                style={{ width: `${Math.min(100, Math.round((progress.done / progress.total) * 100))}%` }}
              />
            </div>
          )}
        </div>
      )}

      {activeTab === 'merge' && (
        <section className="card panel" role="tabpanel">
          <div className="form-row">
            <label htmlFor="mergeHeaderRow">表头所在行</label>
            <input
              id="mergeHeaderRow"
              type="number"
              min={1}
              className="num-input"
              value={settings.mergeHeaderRow}
              disabled={disabled}
              onChange={(e) =>
                setSettings((prev) => ({
                  ...prev,
                  mergeHeaderRow: Math.max(1, Math.floor(Number(e.target.value) || 1)),
                }))
              }
            />
          </div>
          <div className="form-row">
            <label htmlFor="mergeSheetMode">工作表范围</label>
            <select
              id="mergeSheetMode"
              value={settings.mergeSheetMode}
              disabled={disabled}
              onChange={(e) =>
                setSettings((prev) => ({
                  ...prev,
                  mergeSheetMode: e.target.value === 'all' ? 'all' : 'first',
                }))
              }
            >
              <option value="first">仅第一个工作表</option>
              <option value="all">全部工作表（合并为一个表）</option>
            </select>
          </div>
          <div className="group-label">合并结果存放方式（可多选）</div>
          <label className="check">
            <input
              type="checkbox"
              checked={settings.mergeWriteBack}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, mergeWriteBack: e.target.checked }))}
            />
            回写到当前选中记录的附件字段
          </label>
          {settings.mergeWriteBack && (
            <div className="form-row indent">
              <label htmlFor="mergeResultField">目标字段</label>
              <select
                id="mergeResultField"
                value={
                  attachmentFields.some((f) => f.id === settings.mergeResultFieldId)
                    ? settings.mergeResultFieldId
                    : AUTO_FIELD
                }
                disabled={disabled}
                onChange={(e) =>
                  setSettings((prev) => ({ ...prev, mergeResultFieldId: e.target.value }))
                }
              >
                <option value={AUTO_FIELD}>自动创建「{MERGE_RESULT_FIELD_NAME}」字段</option>
                {attachmentFields.map((f) => (
                  <option value={f.id} key={f.id}>
                    {f.name}
                  </option>
                ))}
              </select>
            </div>
          )}
          <label className="check">
            <input
              type="checkbox"
              checked={settings.mergeWriteTable}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, mergeWriteTable: e.target.checked }))}
            />
            写入独立数据表
          </label>
          {settings.mergeWriteTable && (
            <div className="form-row indent">
              <label htmlFor="mergeTableName">数据表名称</label>
              <input
                id="mergeTableName"
                type="text"
                value={settings.mergeTableName}
                disabled={disabled}
                onChange={(e) => setSettings((prev) => ({ ...prev, mergeTableName: e.target.value }))}
              />
            </div>
          )}
          <label className="check">
            <input
              type="checkbox"
              checked={settings.mergeDownload}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, mergeDownload: e.target.checked }))}
            />
            下载合并文件到本地
          </label>

          <button type="button" className="primary-btn" disabled={disabled} onClick={() => void runMerge()}>
            {busy === 'merge' ? '正在合并…' : '开始合并'}
          </button>
        </section>
      )}

      {activeTab === 'judge' && (
        <section className="card panel" role="tabpanel">
          <div className="form-row">
            <label htmlFor="categoryColumnName">作业类别列名</label>
            <input
              id="categoryColumnName"
              type="text"
              value={settings.categoryColumnName}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, categoryColumnName: e.target.value }))}
            />
          </div>
          <div className="group-label">判定规则</div>
          <div className="rule-list">
            {settings.categoryRules.map((rule, idx) => (
              <div className="rule-row" key={rule.id}>
                <div className="rule-line">
                  <input
                    type="text"
                    className="rule-name"
                    placeholder="类别名称"
                    value={rule.name}
                    disabled={disabled}
                    onChange={(e) => updateRule(rule.id, { name: e.target.value })}
                  />
                  <input
                    type="text"
                    className="rule-number"
                    placeholder="类别数字"
                    value={rule.number}
                    disabled={disabled}
                    onChange={(e) => updateRule(rule.id, { number: e.target.value })}
                  />
                </div>
                <div className="rule-line">
                  <select
                    className="rule-condition"
                    value={rule.condition}
                    disabled={disabled}
                    onChange={(e) =>
                      updateRule(rule.id, { condition: e.target.value as CategoryCondition })
                    }
                  >
                    {CONDITION_OPTIONS.map((c) => (
                      <option value={c} key={c}>
                        {CONDITION_LABELS[c]}
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    className="icon-btn"
                    title="上移"
                    disabled={disabled || idx === 0}
                    onClick={() => moveRule(idx, -1)}
                  >
                    ↑
                  </button>
                  <button
                    type="button"
                    className="icon-btn"
                    title="下移"
                    disabled={disabled || idx === settings.categoryRules.length - 1}
                    onClick={() => moveRule(idx, 1)}
                  >
                    ↓
                  </button>
                  <button
                    type="button"
                    className="icon-btn danger"
                    title="删除"
                    disabled={disabled}
                    onClick={() => removeRule(rule.id)}
                  >
                    ×
                  </button>
                </div>
              </div>
            ))}
          </div>
          <div className="rule-actions">
            <button type="button" className="text-btn" disabled={disabled} onClick={addRule}>
              + 添加规则
            </button>
            <button type="button" className="text-btn" disabled={disabled} onClick={resetRules}>
              恢复默认
            </button>
          </div>

          <label className="check">
            <input
              type="checkbox"
              checked={settings.categoryCountWriteBack}
              disabled={disabled}
              onChange={(e) =>
                setSettings((prev) => ({ ...prev, categoryCountWriteBack: e.target.checked }))
              }
            />
            回填各类别数量到同名数字字段
          </label>
          <button type="button" className="primary-btn" disabled={disabled} onClick={() => void runJudge()}>
            {busy === 'judge' ? '正在判定并回填…' : '判定并汇算'}
          </button>
        </section>
      )}

      {activeTab === 'announce' && (
        <section className="card panel" role="tabpanel">
          <div className="form-row">
            <label htmlFor="templateTable">模板所在表</label>
            <select
              id="templateTable"
              value={validTemplateTableId}
              disabled={disabled || !ctx}
              onChange={(e) =>
                setSettings((prev) => ({
                  ...prev,
                  templateTableId: e.target.value,
                  templateFieldId: '',
                  templateKey: '',
                }))
              }
            >
              <option value="">当前数据表（{ctx?.tableName ?? ''}）</option>
              {baseTables
                .filter((t) => t.id !== ctx?.tableId)
                .map((t) => (
                  <option value={t.id} key={t.id}>
                    {t.name}
                  </option>
                ))}
            </select>
          </div>
          <div className="form-row">
            <label htmlFor="templateField">模板附件字段</label>
            <select
              id="templateField"
              value={validTemplateFieldId}
              disabled={disabled || !ctx}
              onChange={(e) =>
                setSettings((prev) => ({ ...prev, templateFieldId: e.target.value, templateKey: '' }))
              }
            >
              <option value="">请选择附件字段</option>
              {templateAttachmentFields.map((f) => (
                <option value={f.id} key={f.id}>
                  {f.name}
                </option>
              ))}
            </select>
          </div>

          {validTemplateFieldId && (
            <>
              {templateLoading && <p className="hint">正在读取模板文件…</p>}
              {!templateLoading && templateCandidates.length === 0 && (
                <p className="hint warn-text">该字段中未找到 .docx 模板文件</p>
              )}
              {!templateLoading && templateCandidates.length > 0 && (
                <div className="form-row">
                  <label htmlFor="templateKey">模板文件</label>
                  <select
                    id="templateKey"
                    value={selectedTemplate ? settings.templateKey : ''}
                    disabled={disabled}
                    onChange={(e) => setSettings((prev) => ({ ...prev, templateKey: e.target.value }))}
                  >
                    {templateCandidates.map((c) => {
                      const key = `${c.recordId}|${c.attachment.token}`;
                      return (
                        <option value={key} key={key}>
                          {c.recordLabel} / {c.attachment.name}
                        </option>
                      );
                    })}
                  </select>
                </div>
              )}
            </>
          )}

          <div className="form-row">
            <label htmlFor="dateFieldName">日期字段名</label>
            <input
              id="dateFieldName"
              type="text"
              value={settings.dateFieldName}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, dateFieldName: e.target.value }))}
            />
          </div>
          <div className="form-row">
            <label htmlFor="annNaming">文件命名规则</label>
            <input
              id="annNaming"
              type="text"
              value={settings.annNamingTemplate}
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, annNamingTemplate: e.target.value }))}
            />
          </div>
          <div className="check-group">
            <label className="check">
              <input
                type="checkbox"
                checked={settings.annWriteDocx}
                disabled={disabled}
                onChange={(e) => setSettings((prev) => ({ ...prev, annWriteDocx: e.target.checked }))}
              />
              生成 Word
            </label>
            <label className="check">
              <input
                type="checkbox"
                checked={settings.annWritePdf}
                disabled={disabled}
                onChange={(e) => setSettings((prev) => ({ ...prev, annWritePdf: e.target.checked }))}
              />
              生成 PDF
            </label>
          </div>
          <div className="form-row">
            <label htmlFor="annField">回写附件字段</label>
            <select
              id="annField"
              value={
                attachmentFields.some((f) => f.id === settings.annFieldId)
                  ? settings.annFieldId
                  : AUTO_FIELD
              }
              disabled={disabled}
              onChange={(e) => setSettings((prev) => ({ ...prev, annFieldId: e.target.value }))}
            >
              <option value={AUTO_FIELD}>自动创建「{ANN_FIELD_NAME}」字段</option>
              {attachmentFields.map((f) => (
                <option value={f.id} key={f.id}>
                  {f.name}
                </option>
              ))}
            </select>
          </div>
          <button
            type="button"
            className="primary-btn"
            disabled={disabled}
            onClick={() => void runAnnounce()}
          >
            {busy === 'announce' ? '正在生成公告…' : '生成公告'}
          </button>
        </section>
      )}
    </div>
  );
}
