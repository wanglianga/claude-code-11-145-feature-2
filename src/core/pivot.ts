/**
 * 交互透视汇总内核（纯 TypeScript，无 DOM / React 依赖）。
 *
 * 设计要点：
 * 1. 数据源是用户在网格中选定的矩形：第一行为字段名，按「字段名」引用列，
 *    不按列位置猜测；重复列名 / 引用字段缺失时定义失效，但保留原字段引用供修复。
 * 2. 每条数据行在抽取时取得独立稳定身份（RowIdentityRegistry：自然单号列 →
 *    内容指纹 → 序号对账），不依赖 A1 行号或矩形内下标。
 * 3. 分组键是带类型元组：blank / 显式空文本 / 文本 "1" / 数字 1 互不合并。
 * 4. SUM / COUNT / AVERAGE 全部在同一版 SourceSnapshot 上真实计算：
 *    空白数值不进 SUM 与均值分母但仍计记录数；文本 / 公式错误使受影响聚合
 *    携带具体来源错误，绝不跳过。
 * 5. 每个结果单元（叶组 / 行小计 / 列小计 / 总计）都由其来源行集合直接聚合，
 *    钻取集合与聚合成员是同一个数组；均值合计用全部有效数值求，不平均组均值。
 * 6. 源快照、定义、结果/钻取分别版本化：源或定义变化 → 旧结果标旧稿；
 *    聚合与钻取始终同版（同一个 PivotResult）。
 * 7. ContributionLedger 保存每行旧贡献与组成员，支持少量行更新的「撤旧加新」
 *    增量路径；换维度时整账重建（namespace 切换），绝不沿用旧组键。
 */

import type { CellAddr, Rect } from './address';
import { addrKey, formatAddr } from './address';
import type { CellContent } from './content';
import type { CellRuntime, WorkbookEngine } from './engine';
import { makeRational, parseDecimal, toDisplayString, type Rational } from './rational';

// —— 类型化值 ——

export type TypedKind = 'blank' | 'text' | 'number' | 'error';

export interface PivotCellError {
  code: string;
  label: string;
  message: string;
  rowId: string;
  addr: string;
  field: string;
  raw: string;
}

/** 源单元格的类型化取值。bigint 有理数只在内存中使用，导出时转字符串。 */
export interface TypedValue {
  kind: TypedKind;
  /** kind='text' 时的原文（显式空文本为 ''）。 */
  text?: string;
  /** kind='number' 时的精确值。 */
  value?: Rational;
  /** kind='error' 时的具体错误。 */
  error?: PivotCellError;
}

export function rationalCompare(a: Rational, b: Rational): -1 | 0 | 1 {
  const left = a.num * b.den;
  const right = b.num * a.den;
  if (left < right) return -1;
  if (left > right) return 1;
  return 0;
}

export function rationalEquals(a: Rational, b: Rational): boolean {
  return a.num === b.num && a.den === b.den;
}

/**
 * 带类型的分组键编码。前缀保证 blank / text / number / error 不可能碰撞；
 * 因此 `b`（空白）、`t\x00`（显式空文本）、`t\x001`（文本 "1"）、
 * `n\x001/1`（数字 1）是四个不同的键。
 */
export function typedKey(v: TypedValue): string {
  switch (v.kind) {
    case 'blank':
      return 'b';
    case 'text':
      return `t\x00${v.text ?? ''}`;
    case 'number':
      return `n\x00${v.value!.num.toString()}/${v.value!.den.toString()}`;
    case 'error':
      return `e\x00${v.error?.code ?? 'ERR'}\x00${v.error?.message ?? ''}`;
  }
}

/** 元组键：多维度组合，使用不会出现在键内的分隔符。 */
export function tupleKey(values: TypedValue[]): string {
  return values.map(typedKey).join('\x1f');
}

export function typedLabel(v: TypedValue): string {
  switch (v.kind) {
    case 'blank':
      return '（空白）';
    case 'text': {
      const text = v.text ?? '';
      return text === '' ? '（显式空文本）' : text;
    }
    case 'number':
      return toDisplayString(v.value!);
    case 'error':
      return v.error?.label ?? '#错误!';
  }
}

export function typedToJson(v: TypedValue): Record<string, unknown> {
  return {
    kind: v.kind,
    text: v.text,
    rational: v.value ? { num: v.value.num.toString(), den: v.value.den.toString() } : null,
    error: v.error ? { ...v.error } : null,
  };
}

/** 解析筛选输入：数字字面量 → 数字类型，其余 → 文本（含空串 = 显式空文本）。 */
export function parseFilterLiteral(raw: string): TypedValue {
  const trimmed = raw.trim();
  const num = parseDecimal(trimmed);
  if (num !== null) return { kind: 'number', value: num };
  // 注意：这里保留原始 raw 还是 trimmed？筛选比较按用户输入的文本语义，
  // 与单元格文本比较时用单元格原文；为可预期，文本筛选值按 trim 后比较。
  return { kind: 'text', text: trimmed };
}

export function typedEquals(a: TypedValue, b: TypedValue): boolean {
  if (a.kind !== b.kind) return false; // 类型不同绝不合并/相等
  switch (a.kind) {
    case 'blank':
      return true;
    case 'text':
      return (a.text ?? '') === (b.text ?? '');
    case 'number':
      return rationalEquals(a.value!, b.value!);
    case 'error':
      return (a.error?.code ?? '') === (b.error?.code ?? '') &&
        (a.error?.message ?? '') === (b.error?.message ?? '');
  }
}

// —— 透视定义与筛选 ——

export type AggKind = 'SUM' | 'COUNT' | 'AVG';
export const AGG_KINDS: AggKind[] = ['SUM', 'COUNT', 'AVG'];

export const MAX_ROW_DIMS = 2;
export const MAX_COL_DIMS = 2;
export const MAX_VALUE_FIELDS = 1;

export type FilterOp =
  | 'eq'
  | 'ne'
  | 'gt'
  | 'ge'
  | 'lt'
  | 'le'
  | 'isBlank'
  | 'notBlank';

export const FILTER_OPS: { op: FilterOp; label: string; needsValue: boolean }[] = [
  { op: 'eq', label: '等于', needsValue: true },
  { op: 'ne', label: '不等于', needsValue: true },
  { op: 'gt', label: '大于（有理数）', needsValue: true },
  { op: 'ge', label: '大于等于', needsValue: true },
  { op: 'lt', label: '小于', needsValue: true },
  { op: 'le', label: '小于等于', needsValue: true },
  { op: 'isBlank', label: '为空白', needsValue: false },
  { op: 'notBlank', label: '非空白', needsValue: false },
];

export interface PivotFilter {
  field: string;
  op: FilterOp;
  value: string;
}

export interface PivotDefinition {
  format: 'pivot-definition-v1';
  rect: Rect;
  /** 行维度字段名，0..2 个，按层级顺序。 */
  rowFields: string[];
  /** 列维度字段名，0..2 个。 */
  colFields: string[];
  /** 数值字段名（至多 1 个）；agg=COUNT 时可为 null。 */
  valueField: string | null;
  agg: AggKind;
  filters: PivotFilter[];
}

export function createDefinition(rect: Rect, partial: Partial<PivotDefinition> = {}): PivotDefinition {
  return {
    format: 'pivot-definition-v1',
    rect,
    rowFields: [],
    colFields: [],
    valueField: null,
    agg: 'SUM',
    filters: [],
    ...partial,
  };
}

/** 规范化：截断超限维度、去空白字段名、过滤空筛选字段。 */
export function normalizeDefinition(d: PivotDefinition): PivotDefinition {
  const cleanNames = (names: string[], max: number): string[] => {
    const out: string[] = [];
    for (const n of names) {
      const t = (n ?? '').trim();
      if (!t) continue;
      if (!out.includes(t)) out.push(t);
      if (out.length >= max) break;
    }
    return out;
  };
  return {
    format: 'pivot-definition-v1',
    rect: d.rect,
    rowFields: cleanNames(d.rowFields, MAX_ROW_DIMS),
    colFields: cleanNames(d.colFields, MAX_COL_DIMS),
    valueField: d.valueField ? d.valueField.trim() || null : null,
    agg: AGG_KINDS.includes(d.agg) ? d.agg : 'SUM',
    filters: d.filters
      .filter((f) => f && f.field)
      .map((f) => ({ field: f.field.trim(), op: f.op, value: f.value ?? '' })),
  };
}

export function definitionSignature(d: PivotDefinition): string {
  return JSON.stringify({
    r: d.rect,
    rf: d.rowFields,
    cf: d.colFields,
    vf: d.valueField,
    agg: d.agg,
    f: d.filters.map((f) => [f.field, f.op, f.value]),
  });
}

export function evalFilter(cell: TypedValue | undefined, f: PivotFilter): boolean {
  const t: TypedValue = cell ?? { kind: 'blank' };
  switch (f.op) {
    case 'isBlank':
      return t.kind === 'blank';
    case 'notBlank':
      return t.kind !== 'blank';
    case 'eq':
      return typedEquals(t, parseFilterLiteral(f.value));
    case 'ne':
      return !typedEquals(t, parseFilterLiteral(f.value));
    default: {
      // 有理数比较：两侧都必须是数字类型；文本 "1" 与数字 1 不参与大小比较匹配。
      const target = parseFilterLiteral(f.value);
      if (t.kind !== 'number' || target.kind !== 'number') return false;
      const cmp = rationalCompare(t.value!, target.value!);
      if (f.op === 'gt') return cmp > 0;
      if (f.op === 'ge') return cmp >= 0;
      if (f.op === 'lt') return cmp < 0;
      if (f.op === 'le') return cmp <= 0;
      return false;
    }
  }
}

// —— 源快照抽取与稳定身份 ——

export interface SourceFieldInfo {
  name: string;
  col: number;
  headerAddr: string;
  rawHeader: string;
}

export interface HeaderIssue {
  kind: 'empty' | 'duplicate';
  addr: string;
  col: number;
  name?: string;
  addrs?: string[];
}

export interface SourceCell {
  field: string;
  addr: string;
  raw: string;
  /** 该地址在控制器内的内容版本（每次原文变化 +1），即「采用的值版本」。 */
  cellRev: number;
  typed: TypedValue;
}

export interface SourceRow {
  /** 独立稳定来源身份（跨编辑 / 重扫保持；与 A1 行号无关）。 */
  id: string;
  /** 抽取序号（仅本次快照内）。 */
  ordinal: number;
  /** 源表 0 基行号（用于定位跳转）。 */
  sheetRow: number;
  /** 自然身份列的值（若存在唯一单号列）。 */
  naturalId?: string;
  /** 全行原文指纹，用于身份对账。 */
  fingerprint: string;
  addrByField: Record<string, string>;
  cells: Record<string, SourceCell>;
}

export interface SourceSnapshot {
  rect: Rect;
  sourceSeq: number;
  fields: SourceFieldInfo[];
  headerIssues: HeaderIssue[];
  duplicateNames: string[];
  rows: SourceRow[];
}

export type SourceReader = Pick<WorkbookEngine, 'getRaw' | 'getContent' | 'getRuntime'>;

const NATURAL_ID_HEADER = /^(单号|单据号|订单号|单号编号|编号|编码|ID|Id|id|SKU|sku|工号|客户编号|流水号)$/;

/**
 * 行身份对账器：同一源矩形跨多次抽取复用身份。
 * 优先级：唯一自然单号列 > 内容指纹配对 > 矩形内序号。
 */
export class RowIdentityRegistry {
  private naturalToId = new Map<string, string>();
  private ordinalToId = new Map<number, string>();
  private fingerprintHistory = new Map<string, string[]>();
  private nextSeq = 1;

  private mint(): string {
    return `row-${String(this.nextSeq++).padStart(6, '0')}`;
  }

  reconcile(
    inputs: { naturalKey?: string; fingerprint: string; ordinal: number }[],
  ): string[] {
    const usedIds = new Set<string>();
    return inputs.map((inp) => {
      let id: string | undefined;
      if (inp.naturalKey) {
        id = this.naturalToId.get(inp.naturalKey);
        if (!id) {
          id = this.mint();
          this.naturalToId.set(inp.naturalKey, id);
        }
      } else {
        const history = this.fingerprintHistory.get(inp.fingerprint);
        if (history) {
          id = history.find((candidate) => !usedIds.has(candidate));
        }
        if (!id) {
          id = this.ordinalToId.get(inp.ordinal);
          if (id && usedIds.has(id)) id = undefined;
        }
        if (!id) {
          id = this.mint();
          this.ordinalToId.set(inp.ordinal, id);
        }
        const list = this.fingerprintHistory.get(inp.fingerprint) ?? [];
        list.push(id);
        this.fingerprintHistory.set(inp.fingerprint, list);
      }
      usedIds.add(id);
      return id;
    });
  }
}

function cellToTyped(
  field: string,
  addr: CellAddr,
  rowId: string,
  engine: SourceReader,
): TypedValue {
  const content: CellContent | undefined = engine.getContent(addr);
  if (!content || content.kind === 'blank') return { kind: 'blank' };
  if (content.kind === 'text') return { kind: 'text', text: content.raw };
  if (content.kind === 'number') return { kind: 'number', value: content.value };
  const rt: CellRuntime = engine.getRuntime(addr);
  if (rt.status === 'error' && rt.failure) {
    return {
      kind: 'error',
      error: {
        code: rt.failure.code,
        label: rt.failure.label,
        message: rt.failure.detail,
        rowId,
        addr: formatAddr(addr),
        field,
        raw: content.raw,
      },
    };
  }
  if (rt.status === 'ok' && rt.value) return { kind: 'number', value: rt.value };
  // 公式结果尚未在本版确认：不沿旧值，报「未采用」具体错误。
  return {
    kind: 'error',
    error: {
      code: 'NOT_READY',
      label: '结果未确认',
      message: `字段「${field}」的公式格 ${formatAddr(addr)} 尚在重算，透视未采用旧值`,
      rowId,
      addr: formatAddr(addr),
      field,
      raw: content.raw,
    },
  };
}

/** 扫描矩形表头并校验列名；返回字段信息与表头问题（重复 / 空名）。 */
export function readHeader(engine: SourceReader, rect: Rect): {
  fields: SourceFieldInfo[];
  headerIssues: HeaderIssue[];
  duplicateNames: string[];
} {
  const fields: SourceFieldInfo[] = [];
  const headerIssues: HeaderIssue[] = [];
  const byName = new Map<string, SourceFieldInfo[]>();
  for (let col = rect.left; col <= rect.right; col++) {
    const addr: CellAddr = { row: rect.top, col };
    const rawHeader = engine.getRaw(addr);
    const name = rawHeader.trim();
    const info: SourceFieldInfo = { name, col, headerAddr: formatAddr(addr), rawHeader };
    fields.push(info);
    if (name === '') {
      headerIssues.push({ kind: 'empty', addr: info.headerAddr, col, name: '' });
    } else {
      const list = byName.get(name) ?? [];
      list.push(info);
      byName.set(name, list);
    }
  }
  const duplicateNames: string[] = [];
  for (const [name, list] of byName) {
    if (list.length > 1) {
      duplicateNames.push(name);
      headerIssues.push({
        kind: 'duplicate',
        addr: list.map((f) => f.headerAddr).join(','),
        col: list[0].col,
        name,
        addrs: list.map((f) => f.headerAddr),
      });
    }
  }
  return { fields, headerIssues, duplicateNames };
}

/** 找唯一非空自然身份列（单号 / 编号 / ID 类），用于跨编辑稳定行身份。 */
export function findNaturalIdField(
  fields: SourceFieldInfo[],
  rawRows: { cells: Record<string, SourceCell> }[],
): string | null {
  for (const f of fields) {
    if (!NATURAL_ID_HEADER.test(f.name)) continue;
    const seen = new Set<string>();
    let unique = true;
    let nonEmpty = 0;
    for (const row of rawRows) {
      const cell = row.cells[f.name];
      if (!cell || cell.typed.kind === 'blank') continue;
      nonEmpty++;
      const key = typedKey(cell.typed);
      if (seen.has(key)) {
        unique = false;
        break;
      }
      seen.add(key);
    }
    if (unique && nonEmpty === rawRows.length && rawRows.length > 0) return f.name;
  }
  return null;
}

export interface ExtractOptions {
  sourceSeq?: number;
  registry?: RowIdentityRegistry;
  cellRevisions?: Map<string, number>;
  /** 是否保留完全空白的数据行（默认跳过整行全空的选区延伸行）。 */
  keepBlankRows?: boolean;
}

/**
 * 从引擎当前内容抽取一版源快照。抽取是只读的；调用方保证公式已重算到当前代。
 */
export function extractSource(
  engine: SourceReader,
  rect: Rect,
  opts: ExtractOptions = {},
): SourceSnapshot {
  const { fields, headerIssues, duplicateNames } = readHeader(engine, rect);
  const revMap = opts.cellRevisions ?? new Map<string, number>();
  const registry = opts.registry ?? new RowIdentityRegistry();

  // 先构造原始行（含单元格），用于自然身份列检测与指纹。
  const rawRows: { sheetRow: number; cells: Record<string, SourceCell>; fingerprint: string }[] = [];
  for (let row = rect.top + 1; row <= rect.bottom; row++) {
    const cells: Record<string, SourceCell> = {};
    const addrByField: Record<string, string> = {};
    const fpParts: string[] = [];
    for (const f of fields) {
      const addr: CellAddr = { row, col: f.col };
      const key = addrKey(addr);
      // rowId 先用占位，cellToTyped 的错误来源需要 rowId，稍后回填。
      const cell = readCellWithId(f.name, addr, '', engine, revMap.get(key) ?? 0);
      cells[f.name] = cell;
      addrByField[f.name] = cell.addr;
      fpParts.push(`${f.name}=${cell.raw}`);
    }
    const allBlank = fields.every((f) => cells[f.name].typed.kind === 'blank');
    if (allBlank && !opts.keepBlankRows) continue;
    rawRows.push({ sheetRow: row, cells, fingerprint: fpParts.join('|') });
  }

  const naturalField = findNaturalIdField(fields, rawRows);
  const idInputs = rawRows.map((r, ordinal) => {
    const naturalCell = naturalField ? r.cells[naturalField] : undefined;
    const naturalKey =
      naturalCell && naturalCell.typed.kind !== 'blank' ? typedKey(naturalCell.typed) : undefined;
    return { naturalKey, fingerprint: r.fingerprint, ordinal };
  });
  const ids = registry.reconcile(idInputs);

  const rows: SourceRow[] = rawRows.map((r, i) => {
    const id = ids[i];
    const cells: Record<string, SourceCell> = {};
    const addrByField: Record<string, string> = {};
    for (const f of fields) {
      const original = r.cells[f.name];
      const typed =
        original.typed.kind === 'error' && original.typed.error
          ? { ...original.typed, error: { ...original.typed.error, rowId: id } }
          : original.typed;
      cells[f.name] = { ...original, typed };
      addrByField[f.name] = original.addr;
    }
    const naturalCell = naturalField ? r.cells[naturalField] : undefined;
    return {
      id,
      ordinal: i,
      sheetRow: r.sheetRow,
      naturalId:
        naturalCell && naturalCell.typed.kind !== 'blank' ? typedLabel(naturalCell.typed) : undefined,
      fingerprint: r.fingerprint,
      addrByField,
      cells,
    };
  });

  return { rect, sourceSeq: opts.sourceSeq ?? 0, fields, headerIssues, duplicateNames, rows };
}

function readCellWithId(
  field: string,
  addr: CellAddr,
  rowId: string,
  engine: SourceReader,
  cellRev: number,
): SourceCell {
  const typed = cellToTyped(field, addr, rowId, engine);
  return { field, addr: formatAddr(addr), raw: engine.getRaw(addr), cellRev, typed };
}

/** 扫描引擎全部非空格的包围矩形（「自动识别已用区域」）。 */
export function detectUsedRect(engine: SourceReader & { allContents(): IterableIterator<CellContent> }): Rect | null {
  let top = Infinity;
  let left = Infinity;
  let bottom = -Infinity;
  let right = -Infinity;
  let found = false;
  for (const c of engine.allContents()) {
    found = true;
    top = Math.min(top, c.addr.row);
    bottom = Math.max(bottom, c.addr.row);
    left = Math.min(left, c.addr.col);
    right = Math.max(right, c.addr.col);
  }
  if (!found) return null;
  return { top, left, bottom, right };
}

/** 找出矩形内含数值格的字段名（配置 UI 自动建议数值字段用）。 */
export function guessNumericFields(engine: SourceReader, rect: Rect): string[] {
  const { fields } = readHeader(engine, rect);
  const counts = new Map<string, number>();
  for (let row = rect.top + 1; row <= rect.bottom; row++) {
    for (const f of fields) {
      const c = engine.getContent({ row, col: f.col });
      if (c?.kind === 'number') counts.set(f.name, (counts.get(f.name) ?? 0) + 1);
    }
  }
  return fields.map((f) => f.name).filter((n) => (counts.get(n) ?? 0) > 0);
}

// —— 聚合统计 ——

export interface GroupStats {
  /** 通过筛选的记录行数（空白数值、错误值行都计）。 */
  recordCount: number;
  /** 数值字段中可参与求和 / 均值的有效数值个数。 */
  validCount: number;
  /** 数值字段为空白的行数。 */
  blankCount: number;
  /** 精确和；存在阻断错误时为 null（不给出「好看」的部分和）。 */
  sum: Rational | null;
  /** 精确均值；阻断错误或分母 0 时为 null。 */
  avg: Rational | null;
  /** 具体错误（含来源行身份 / 地址 / 字段 / 原文）。 */
  errors: PivotCellError[];
}

export function aggregateRows(rows: SourceRow[], valueField: string | null): GroupStats {
  let recordCount = 0;
  let validCount = 0;
  let blankCount = 0;
  let sumAcc: Rational = makeRational(0n, 1n);
  const errors: PivotCellError[] = [];

  for (const row of rows) {
    recordCount++;
    if (!valueField) continue;
    const cell = row.cells[valueField];
    if (!cell || cell.typed.kind === 'blank') {
      blankCount++;
      continue;
    }
    if (cell.typed.kind === 'number' && cell.typed.value) {
      validCount++;
      sumAcc = addRational(sumAcc, cell.typed.value);
      continue;
    }
    if (cell.typed.kind === 'text') {
      errors.push({
        code: 'TYPE',
        label: '#类型错误!',
        message: `字段「${valueField}」在来源行 ${row.id}（${cell.addr}）是文本「${cell.raw}」，不能作为数值参与聚合`,
        rowId: row.id,
        addr: cell.addr,
        field: valueField,
        raw: cell.raw,
      });
      continue;
    }
    if (cell.typed.kind === 'error' && cell.typed.error) {
      errors.push({ ...cell.typed.error });
      continue;
    }
  }

  const blocked = errors.length > 0;
  const sum = blocked ? null : sumAcc;
  const avg = blocked || validCount === 0 ? null : divideRational(sumAcc, validCount);
  return { recordCount, validCount, blankCount, sum, avg, errors };
}

function addRational(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.den + b.num * a.den, a.den * b.den);
}
function divideRational(sum: Rational, count: number): Rational {
  return makeRational(sum.num, sum.den * BigInt(count));
}

export type MetricOutcome =
  | {
      ok: true;
      agg: AggKind;
      rational: Rational;
      display: string;
      recordCount: number;
      validCount: number;
    }
  | {
      ok: false;
      agg: AggKind;
      reason: 'value-error' | 'avg-zero-denominator';
      label: string;
      message: string;
      errors: PivotCellError[];
      recordCount: number;
      validCount: number;
    };

/** 按选定聚合方式把组统计变成单元格指标；错误 / 零分母都显式失败。 */
export function buildMetric(stats: GroupStats, agg: AggKind, valueField: string | null): MetricOutcome {
  if (agg === 'COUNT') {
    const r = makeRational(BigInt(stats.recordCount), 1n);
    return {
      ok: true,
      agg,
      rational: r,
      display: toDisplayString(r),
      recordCount: stats.recordCount,
      validCount: stats.validCount,
    };
  }
  if (agg === 'SUM') {
    if (stats.errors.length > 0 || stats.sum === null) {
      return {
        ok: false,
        agg,
        reason: 'value-error',
        label: '#聚合错误!',
        message: stats.errors.map((e) => e.message).join('；'),
        errors: stats.errors,
        recordCount: stats.recordCount,
        validCount: stats.validCount,
      };
    }
    return {
      ok: true,
      agg,
      rational: stats.sum,
      display: toDisplayString(stats.sum),
      recordCount: stats.recordCount,
      validCount: stats.validCount,
    };
  }
  // AVG
  if (stats.errors.length > 0 || stats.avg === null) {
    if (stats.errors.length > 0) {
      return {
        ok: false,
        agg,
        reason: 'value-error',
        label: '#聚合错误!',
        message: stats.errors.map((e) => e.message).join('；'),
        errors: stats.errors,
        recordCount: stats.recordCount,
        validCount: stats.validCount,
      };
    }
    return {
      ok: false,
      agg,
      reason: 'avg-zero-denominator',
      label: '#均值分母0!',
      message: `AVERAGE 分母为 0：${stats.recordCount} 条记录的数值字段「${valueField ?? ''}」没有任何有效数值；空白不计入均值分母，但记录数仍为 ${stats.recordCount}`,
      errors: [],
      recordCount: stats.recordCount,
      validCount: 0,
    };
  }
  return {
    ok: true,
    agg,
    rational: stats.avg,
    display: toDisplayString(stats.avg),
    recordCount: stats.recordCount,
    validCount: stats.validCount,
  };
}

// —— 轴与矩阵 ——

export interface AxisNode {
  id: string;
  /** 层级深度：单维度叶=0；两维度外层=0、内层=1；总计节点单独 kind。 */
  depth: number;
  kind: 'outer' | 'leaf' | 'grand' | 'all';
  /** 该节点对应的维度值元组：叶=完整元组，外层=前缀，grand/all=[]。 */
  keys: TypedValue[];
  label: string;
  /** 该轴节点单独命中的来源行 id（跨另一轴）。 */
  memberIds: string[];
  childIds?: string[];
  parentId?: string;
}

export interface PivotCell {
  id: string;
  rowNodeId: string;
  colNodeId: string;
  rowKeys: TypedValue[];
  colKeys: TypedValue[];
  metric: MetricOutcome;
  stats: GroupStats;
  isRowGrand: boolean;
  isColGrand: boolean;
  isRowOuter: boolean;
  isColOuter: boolean;
}

export interface DrillSet {
  key: string;
  label: string;
  kind: 'leaf' | 'row-subtotal' | 'col-subtotal' | 'grand' | 'all';
  rowIds: string[];
  /** 与聚合完全同源的成员行（同一 Result 版本）。 */
  members: SourceRow[];
  stats: GroupStats;
  metric: MetricOutcome;
  predicate: string;
}

export interface PivotValidResult {
  ok: true;
  resultId: string;
  sourceSeq: number;
  defSig: string;
  computedAt: string;
  definition: PivotDefinition;
  rect: Rect;
  fieldNames: string[];
  duplicateNames: string[];
  sourceRowCount: number;
  filteredRowCount: number;
  rowNodes: AxisNode[];
  colNodes: AxisNode[];
  cells: PivotCell[];
  cellMap: Record<string, PivotCell>;
  drillSets: Record<string, DrillSet>;
}

export interface PivotInvalidResult {
  ok: false;
  resultId: string;
  sourceSeq: number;
  defSig: string;
  computedAt: string;
  definition: PivotDefinition;
  rect: Rect | null;
  validationErrors: string[];
  headerIssues: HeaderIssue[];
}

export type PivotResult = PivotValidResult | PivotInvalidResult;

export interface ComputeOptions {
  resultId?: string;
  nowIso?: string;
}

function nodeMatches(node: AxisNode, fields: string[], row: SourceRow): boolean {
  if (node.kind === 'grand' || node.kind === 'all') return true;
  for (let i = 0; i < node.keys.length; i++) {
    const field = fields[i];
    const cell = row.cells[field];
    const actual: TypedValue = cell?.typed ?? { kind: 'blank' };
    if (typedKey(actual) !== typedKey(node.keys[i])) return false;
  }
  return true;
}

function axisLabel(node: AxisNode): string {
  if (node.kind === 'grand') return '总计';
  if (node.kind === 'all') return '全部';
  return node.keys.map(typedLabel).join(' / ');
}

/**
 * 构建一条轴（行或列）的显示节点序列：
 * 0 维度 → 单个 all 节点；1 维度 → 叶节点 + 末尾 grand；
 * 2 维度 → 每个外层节点（小计）后接其内层叶节点，末尾 grand。
 * 顺序按源稿中首次出现。
 */
function buildAxis(dimFields: string[], rows: SourceRow[], side: 'row' | 'col'): AxisNode[] {
  const prefix = side === 'row' ? 'r' : 'c';
  if (dimFields.length === 0) {
    return [
      {
        id: `${prefix}-all`,
        depth: 0,
        kind: 'all',
        keys: [],
        label: '全部',
        memberIds: rows.map((r) => r.id),
      },
    ];
  }

  const nodes: AxisNode[] = [];
  const grand: AxisNode = {
    id: `${prefix}-grand`,
    depth: 0,
    kind: 'grand',
    keys: [],
    label: '总计',
    memberIds: rows.map((r) => r.id),
  };

  if (dimFields.length === 1) {
    const order: TypedValue[] = [];
    const seen = new Set<string>();
    for (const row of rows) {
      const v = row.cells[dimFields[0]]?.typed ?? { kind: 'blank' as TypedKind };
      const k = typedKey(v);
      if (!seen.has(k)) {
        seen.add(k);
        order.push(v);
      }
    }
    for (const v of order) {
      const key = [v];
      const id = `${prefix}-leaf-${tupleKey(key)}`;
      const memberIds = rows
        .filter((r) => typedKey(r.cells[dimFields[0]]?.typed ?? { kind: 'blank' }) === typedKey(v))
        .map((r) => r.id);
      nodes.push({ id, depth: 0, kind: 'leaf', keys: key, label: typedLabel(v), memberIds });
    }
    nodes.push(grand);
    return nodes;
  }

  // 两个维度：外层（第一字段）+ 内层（第二字段）
  const outerOrder: TypedValue[] = [];
  const outerSeen = new Set<string>();
  const innerByOuter = new Map<string, { key: TypedValue[]; value: TypedValue }[]>();
  for (const row of rows) {
    const v0 = row.cells[dimFields[0]]?.typed ?? { kind: 'blank' };
    const v1 = row.cells[dimFields[1]]?.typed ?? { kind: 'blank' };
    const k0 = typedKey(v0);
    if (!outerSeen.has(k0)) {
      outerSeen.add(k0);
      outerOrder.push(v0);
      innerByOuter.set(k0, []);
    }
    const list = innerByOuter.get(k0)!;
    const k1 = typedKey(v1);
    if (!list.some((x) => typedKey(x.key[1]) === k1)) {
      list.push({ key: [v0, v1], value: v1 });
    }
  }

  for (const v0 of outerOrder) {
    const k0 = typedKey(v0);
    const outerId = `${prefix}-out-${k0}`;
    const outerMembers = rows
      .filter((r) => typedKey(r.cells[dimFields[0]]?.typed ?? { kind: 'blank' }) === k0)
      .map((r) => r.id);
    const childIds: string[] = [];
    nodes.push({
      id: outerId,
      depth: 0,
      kind: 'outer',
      keys: [v0],
      label: `${typedLabel(v0)}（小计）`,
      memberIds: outerMembers,
      childIds,
    });
    for (const inner of innerByOuter.get(k0)!) {
      const leafId = `${prefix}-leaf-${tupleKey(inner.key)}`;
      childIds.push(leafId);
      const memberIds = rows
        .filter(
          (r) =>
            typedKey(r.cells[dimFields[0]]?.typed ?? { kind: 'blank' }) === k0 &&
            typedKey(r.cells[dimFields[1]]?.typed ?? { kind: 'blank' }) === typedKey(inner.value),
        )
        .map((r) => r.id);
      nodes.push({
        id: leafId,
        depth: 1,
        kind: 'leaf',
        keys: inner.key,
        label: typedLabel(inner.value),
        memberIds,
        parentId: outerId,
      });
    }
  }
  nodes.push(grand);
  return nodes;
}

/** 定义 vs 当前源表头校验：重复列名 / 缺列 / 维度超限 / 筛选值非法。 */
export function validatePivot(
  snapshot: SourceSnapshot,
  def: PivotDefinition,
): { errors: string[]; missingFields: string[] } {
  const errors: string[] = [];
  const missingFields: string[] = [];
  const nameSet = new Set(snapshot.fields.map((f) => f.name));

  for (const issue of snapshot.headerIssues) {
    if (issue.kind === 'duplicate') {
      errors.push(
        `源表存在重复列名「${issue.name}」（${issue.addrs?.join('、')}）：列名不唯一，透视定义失效；请重新选择列名唯一的矩形或先重命名重复列。`,
      );
    } else if (issue.kind === 'empty') {
      errors.push(`表头 ${issue.addr} 为空：第一行必须是唯一非空文本字段名。`);
    }
  }

  const referenced = [
    ...def.rowFields,
    ...def.colFields,
    ...(def.valueField ? [def.valueField] : []),
    ...def.filters.map((f) => f.field),
  ];
  for (const name of referenced) {
    if (!nameSet.has(name)) {
      missingFields.push(name);
      errors.push(
        `选区缺少字段「${name}」：当前表头为 [${snapshot.fields.map((f) => f.name || '（空）').join(', ')}]；定义保留原字段引用，请在配置中重新指向或扩大选区，不会按列位置猜接。`,
      );
    }
  }

  if (def.rowFields.length > MAX_ROW_DIMS) errors.push('行维度最多 2 个');
  if (def.colFields.length > MAX_COL_DIMS) errors.push('列维度最多 2 个');
  for (const f of def.filters) {
    if (['gt', 'ge', 'lt', 'le'].includes(f.op)) {
      const lit = parseFilterLiteral(f.value);
      if (lit.kind !== 'number') {
        errors.push(`筛选「${f.field} ${f.op} ${f.value}」是有理数比较，比较值必须是数字。`);
      }
    }
  }
  return { errors, missingFields };
}

/**
 * 全量按稿重扫：在同一版 SourceSnapshot 上完成筛选、分组、聚合、
 * 行列合计与钻取索引。结果与钻取同版，调用方不得混用新旧结果。
 */
export function computePivot(
  snapshot: SourceSnapshot,
  rawDef: PivotDefinition,
  opts: ComputeOptions = {},
): PivotResult {
  const def = normalizeDefinition(rawDef);
  const resultId = opts.resultId ?? `res-${Math.random().toString(36).slice(2, 10)}`;
  const computedAt = opts.nowIso ?? new Date().toISOString();
  const defSig = definitionSignature(def);

  const { errors } = validatePivot(snapshot, def);
  if (errors.length > 0) {
    return {
      ok: false,
      resultId,
      sourceSeq: snapshot.sourceSeq,
      defSig,
      computedAt,
      definition: def,
      rect: snapshot.rect,
      validationErrors: errors,
      headerIssues: snapshot.headerIssues,
    };
  }

  const filtered = snapshot.rows.filter((row) =>
    def.filters.every((f) => evalFilter(row.cells[f.field]?.typed, f)),
  );

  const rowNodes = buildAxis(def.rowFields, filtered, 'row');
  const colNodes = buildAxis(def.colFields, filtered, 'col');

  const cells: PivotCell[] = [];
  const cellMap: Record<string, PivotCell> = {};
  const drillSets: Record<string, DrillSet> = {};

  for (const rn of rowNodes) {
    for (const cn of colNodes) {
      const members = filtered.filter(
        (row) => nodeMatches(rn, def.rowFields, row) && nodeMatches(cn, def.colFields, row),
      );
      const stats = aggregateRows(members, def.valueField);
      const metric = buildMetric(stats, def.agg, def.valueField);
      const id = `${rn.id}__${cn.id}`;
      const cell: PivotCell = {
        id,
        rowNodeId: rn.id,
        colNodeId: cn.id,
        rowKeys: rn.keys,
        colKeys: cn.keys,
        metric,
        stats,
        isRowGrand: rn.kind === 'grand',
        isColGrand: cn.kind === 'grand',
        isRowOuter: rn.kind === 'outer',
        isColOuter: cn.kind === 'outer',
      };
      cells.push(cell);
      cellMap[id] = cell;

      const kind: DrillSet['kind'] =
        rn.kind === 'grand' && cn.kind === 'grand'
          ? 'grand'
          : rn.kind === 'grand'
            ? 'col-subtotal'
            : cn.kind === 'grand'
              ? 'row-subtotal'
              : rn.kind === 'outer' || cn.kind === 'outer'
                ? 'row-subtotal'
                : rn.kind === 'all' || cn.kind === 'all'
                  ? 'all'
                  : 'leaf';
      drillSets[id] = {
        key: id,
        label: `${axisLabel(rn)} × ${axisLabel(cn)}`,
        kind,
        rowIds: members.map((m) => m.id),
        members,
        stats,
        metric,
        predicate: [
          ...def.rowFields.map((f, i) => `${f}=${rn.keys[i] ? typedLabel(rn.keys[i]) : '*'}`),
          ...def.colFields.map((f, i) => `${f}=${cn.keys[i] ? typedLabel(cn.keys[i]) : '*'}`),
          ...def.filters.map((f) => `${f.field} ${f.op} ${f.value}`),
        ].join(' 且 '),
      };
    }
  }

  return {
    ok: true,
    resultId,
    sourceSeq: snapshot.sourceSeq,
    defSig,
    computedAt,
    definition: def,
    rect: snapshot.rect,
    fieldNames: snapshot.fields.map((f) => f.name),
    duplicateNames: snapshot.duplicateNames,
    sourceRowCount: snapshot.rows.length,
    filteredRowCount: filtered.length,
    rowNodes,
    colNodes,
    cells,
    cellMap,
    drillSets,
  };
}

// —— 增量贡献台账：撤旧加新 ——

export interface AuditEntry {
  seq: number;
  at: string;
  kind: 'source-access' | 'group-change' | 'contribution-saved' | 'definition-change' | 'recompute' | 'ledger-check';
  detail: Record<string, unknown>;
}

export interface SavedContribution {
  rowId: string;
  ordinal: number;
  sheetRow: number;
  /** 各维度字段 → 类型化键（保存时的旧组键依据）。 */
  dimKeys: Record<string, string>;
  /** 组合组键（行维度 + 列维度，按定义顺序）。 */
  groupKey: string;
  filterPassed: boolean;
  valueTypedKey?: string;
  numeric?: { num: string; den: string };
  cellRevs: Record<string, number>;
}

interface LedgerGroup {
  groupKey: string;
  rowIds: Set<string>;
  recordCount: number;
  validCount: number;
  sum: Rational;
  errors: PivotCellError[];
}

export interface LedgerGroupView {
  groupKey: string;
  rowIds: string[];
  recordCount: number;
  validCount: number;
  sum: Rational | null;
  errors: PivotCellError[];
}

export interface LedgerReport {
  namespace: string;
  dimFields: string[];
  groups: LedgerGroupView[];
  contributions: SavedContribution[];
  changedRows: string[];
}

export function groupNamespace(def: PivotDefinition): string {
  return JSON.stringify([def.rowFields, def.colFields, def.filters.map((f) => [f.field, f.op, f.value])]);
}

function rowDimTuple(row: SourceRow, dimFields: string[]): TypedValue[] {
  return dimFields.map((f) => row.cells[f]?.typed ?? { kind: 'blank' as TypedKind });
}

/**
 * 每行旧贡献 / 组成员台账。
 * - reseed：换维度或首次时整账重建，组键命名空间随定义变化，绝不沿用旧键；
 * - applyChanges：对变化行先用「保存的旧 groupKey」撤旧组，再按新快照加新组，
 *   因此部门 A→B 必然从 A 组扣、向 B 组加，不会只加不扣。
 */
export class ContributionLedger {
  private groups = new Map<string, LedgerGroup>();
  private saved = new Map<string, SavedContribution>();
  private namespace = '';
  private currentDimFields: string[] = [];
  private seq = 0;
  readonly log: AuditEntry[] = [];

  constructor(private now: () => string = () => new Date().toISOString()) {}

  private audit(kind: AuditEntry['kind'], detail: Record<string, unknown>): void {
    this.seq += 1;
    this.log.push({ seq: this.seq, at: this.now(), kind, detail });
  }

  get currentNamespace(): string {
    return this.namespace;
  }

  private contributionOf(
    row: SourceRow,
    def: PivotDefinition,
    dimKeys: Record<string, string>,
    groupKey: string,
    passed: boolean,
  ): SavedContribution {
    const valueCell = def.valueField ? row.cells[def.valueField] : undefined;
    const numeric =
      valueCell?.typed.kind === 'number' && valueCell.typed.value
        ? { num: valueCell.typed.value.num.toString(), den: valueCell.typed.value.den.toString() }
        : undefined;
    const cellRevs: Record<string, number> = {};
    for (const c of Object.values(row.cells)) cellRevs[c.field] = c.cellRev;
    return {
      rowId: row.id,
      ordinal: row.ordinal,
      sheetRow: row.sheetRow,
      dimKeys,
      groupKey,
      filterPassed: passed,
      valueTypedKey: valueCell ? typedKey(valueCell.typed) : undefined,
      numeric,
      cellRevs,
    };
  }

  private addToGroup(groupKey: string, row: SourceRow, def: PivotDefinition): void {
    let g = this.groups.get(groupKey);
    if (!g) {
      g = { groupKey, rowIds: new Set(), recordCount: 0, validCount: 0, sum: makeRational(0n, 1n), errors: [] };
      this.groups.set(groupKey, g);
    }
    g.rowIds.add(row.id);
    g.recordCount++;
    const valueCell = def.valueField ? row.cells[def.valueField] : undefined;
    if (!valueCell || valueCell.typed.kind === 'blank') return;
    if (valueCell.typed.kind === 'number' && valueCell.typed.value) {
      g.validCount++;
      g.sum = addRational(g.sum, valueCell.typed.value);
    } else if (valueCell.typed.kind === 'text') {
      g.errors.push({
        code: 'TYPE',
        label: '#类型错误!',
        message: `字段「${def.valueField}」在来源行 ${row.id}（${valueCell.addr}）是文本「${valueCell.raw}」`,
        rowId: row.id,
        addr: valueCell.addr,
        field: def.valueField ?? '',
        raw: valueCell.raw,
      });
    } else if (valueCell.typed.kind === 'error' && valueCell.typed.error) {
      g.errors.push({ ...valueCell.typed.error });
    }
  }

  private removeFromGroup(groupKey: string, rowId: string, old: SavedContribution): void {
    const g = this.groups.get(groupKey);
    if (!g) return; // 旧组若已因换维度重建而不存在，不应在新 namespace 下被触碰
    g.rowIds.delete(rowId);
    g.recordCount = Math.max(0, g.recordCount - 1);
    if (old.numeric) {
      const v = { num: BigInt(old.numeric.num), den: BigInt(old.numeric.den) };
      g.validCount = Math.max(0, g.validCount - 1);
      g.sum = makeRational(
        g.sum.num * v.den - v.num * g.sum.den,
        g.sum.den * v.den,
      );
    }
    g.errors = g.errors.filter((e) => e.rowId !== rowId);
    if (g.rowIds.size === 0) this.groups.delete(groupKey); // 缺失组静默消失，不留旧数字
  }

  /** 全量重建台账（首次绑定或更换维度 / 定义命名空间时）。 */
  reseed(snapshot: SourceSnapshot, def: PivotDefinition): LedgerReport {
    const ns = groupNamespace(def);
    const dimensionChanged = ns !== this.namespace;
    this.namespace = ns;
    this.currentDimFields = [...def.rowFields, ...def.colFields];
    this.groups.clear();
    this.saved.clear();
    const dimFields = this.currentDimFields;

    for (const row of snapshot.rows) {
      const tuple = rowDimTuple(row, dimFields);
      const dimKeys: Record<string, string> = {};
      dimFields.forEach((f, i) => {
        dimKeys[f] = typedKey(tuple[i]);
      });
      const groupKey = tupleKey(tuple);
      const passed = def.filters.every((f) => evalFilter(row.cells[f.field]?.typed, f));
      this.saved.set(row.id, this.contributionOf(row, def, dimKeys, groupKey, passed));
      if (passed) this.addToGroup(groupKey, row, def);
    }

    this.audit('definition-change', {
      namespace: ns,
      dimensionChanged,
      dimFields,
      rowCount: snapshot.rows.length,
      note: dimensionChanged ? '维度/筛选命名空间变化，台账整账重建，旧组键全部作废' : '台账全量重建',
    });
    this.audit('contribution-saved', {
      scope: 'reseed',
      rowCount: this.saved.size,
      groupCount: this.groups.size,
      contributionIndex: [...this.saved.values()].map((c) => ({
        rowId: c.rowId,
        groupKey: c.groupKey,
        dimKeys: c.dimKeys,
        numeric: c.numeric ?? null,
      })),
    });
    return this.report([]);
  }

  /**
   * 增量应用少量变化行。changedIds 必须是稳定行身份；
   * 撤旧使用 saved 中记录的旧 groupKey（改部门场景的关键）。
   */
  applyChanges(
    next: SourceSnapshot,
    def: PivotDefinition,
    changedIds: Set<string>,
  ): LedgerReport {
    const dimFields = [...def.rowFields, ...def.colFields];
    const nextById = new Map(next.rows.map((r) => [r.id, r]));
    const changed: string[] = [];

    for (const id of changedIds) {
      const old = this.saved.get(id);
      const newRow = nextById.get(id);
      if (old) {
        this.removeFromGroup(old.groupKey, id, old);
        this.audit('group-change', {
          rowId: id,
          change: 'remove',
          groupKey: old.groupKey,
          dimKeys: old.dimKeys,
          reason: '行内容更新：先从旧组撤掉旧贡献',
        });
      }
      if (!newRow) {
        this.saved.delete(id);
        changed.push(id);
        continue;
      }
      const tuple = rowDimTuple(newRow, dimFields);
      const dimKeys: Record<string, string> = {};
      dimFields.forEach((f, i) => {
        dimKeys[f] = typedKey(tuple[i]);
      });
      const groupKey = tupleKey(tuple);
      const passed = def.filters.every((f) => evalFilter(newRow.cells[f.field]?.typed, f));
      this.saved.set(id, this.contributionOf(newRow, def, dimKeys, groupKey, passed));
      if (passed) {
        this.addToGroup(groupKey, newRow, def);
        if (!old || old.groupKey !== groupKey) {
          this.audit('group-change', {
            rowId: id,
            change: 'add',
            groupKey,
            dimKeys,
            oldGroupKey: old?.groupKey ?? null,
            reason: old && old.groupKey !== groupKey ? '维度值变化：向新组加入新贡献' : '行内容更新：向当前组加入新贡献',
          });
        }
      } else if (old?.filterPassed) {
        this.audit('group-change', {
          rowId: id,
          change: 'filter-out',
          groupKey: old.groupKey,
          reason: '更新后不再满足筛选，从旧组移除且不加入任何组',
        });
      }
      changed.push(id);
    }

    this.audit('contribution-saved', {
      scope: 'incremental',
      changedRows: changed,
      savedRowCount: this.saved.size,
      groupCount: this.groups.size,
    });
    return this.report(changed);
  }

  recordSourceAccess(drillKey: string, rowIds: string[], resultId: string): void {
    this.audit('source-access', { drillKey, resultId, rowIds, accessedAtRows: rowIds.length });
  }

  recordCheck(detail: Record<string, unknown>): void {
    this.audit('ledger-check', detail);
  }

  report(changedRows: string[]): LedgerReport {
    const groups: LedgerGroupView[] = [...this.groups.values()].map((g) => ({
      groupKey: g.groupKey,
      rowIds: [...g.rowIds],
      recordCount: g.recordCount,
      validCount: g.validCount,
      sum: g.errors.length > 0 ? null : g.sum,
      errors: [...g.errors],
    }));
    groups.sort((a, b) => a.groupKey.localeCompare(b.groupKey));
    return {
      namespace: this.namespace,
      dimFields: [...this.currentDimFields],
      groups,
      contributions: [...this.saved.values()],
      changedRows,
    };
  }

  /** 台账叶组与全量结果的叶单元逐组核对（钻取集合 + 统计完全一致）。 */
  checkAgainstResult(result: PivotValidResult): { ok: boolean; mismatches: string[] } {
    const mismatches: string[] = [];
    // 最深叶节点：单维度的 leaf、零维度的 all；外层 outer 与 grand 是合计节点不参与台账叶组。
    const leafCells = result.cells.filter((c) => {
      const rn = result.rowNodes.find((n) => n.id === c.rowNodeId)!;
      const cn = result.colNodes.find((n) => n.id === c.colNodeId)!;
      return (rn.kind === 'leaf' || rn.kind === 'all') && (cn.kind === 'leaf' || cn.kind === 'all');
    });
    const resultByKey = new Map<string, PivotCell>();
    for (const c of leafCells) {
      const rn = result.rowNodes.find((n) => n.id === c.rowNodeId)!;
      const cn = result.colNodes.find((n) => n.id === c.colNodeId)!;
      resultByKey.set(tupleKey([...rn.keys, ...cn.keys]), c);
    }
    const ledgerGroups = new Map(this.report([]).groups.map((g) => [g.groupKey, g]));

    for (const [key, lg] of ledgerGroups) {
      const c = resultByKey.get(key);
      if (!c) {
        mismatches.push(`台账组 ${key} 在全量结果中无对应叶单元`);
        continue;
      }
      if (c.stats.recordCount !== lg.recordCount)
        mismatches.push(`组 ${key} 记录数不一致：台账 ${lg.recordCount} vs 结果 ${c.stats.recordCount}`);
      if (c.stats.validCount !== lg.validCount)
        mismatches.push(`组 ${key} 有效数不一致：台账 ${lg.validCount} vs 结果 ${c.stats.validCount}`);
      const drill = result.drillSets[c.id];
      if (drill) {
        const sameSet =
          drill.rowIds.length === lg.rowIds.length &&
          drill.rowIds.every((id) => lg.rowIds.includes(id));
        if (!sameSet) mismatches.push(`组 ${key} 钻取行集合与台账成员不一致`);
      }
      if (c.stats.errors.length !== lg.errors.length)
        mismatches.push(`组 ${key} 错误数不一致：台账 ${lg.errors.length} vs 结果 ${c.stats.errors.length}`);
      if (c.stats.sum && lg.sum) {
        if (!rationalEquals(c.stats.sum, lg.sum))
          mismatches.push(`组 ${key} 和不一致：${c.stats.sum.num}/${c.stats.sum.den} vs ${lg.sum.num}/${lg.sum.den}`);
      }
    }
    for (const key of resultByKey.keys()) {
      if (!ledgerGroups.has(key)) mismatches.push(`全量结果叶组 ${key} 在台账中缺失（可能漏撤旧组）`);
    }
    return { ok: mismatches.length === 0, mismatches };
  }
}

// —— JSON 导出（bigint → 字符串，含定义 / 身份 / 错误 / 审计） ——

export function rationalToJson(r: Rational | null | undefined): { num: string; den: string } | null {
  return r ? { num: r.num.toString(), den: r.den.toString() } : null;
}

export function resultToJson(result: PivotResult): Record<string, unknown> {
  if (!result.ok) {
    return { ok: false, resultId: result.resultId, validationErrors: result.validationErrors, headerIssues: result.headerIssues };
  }
  return {
    ok: true,
    resultId: result.resultId,
    sourceSeq: result.sourceSeq,
    defSig: result.defSig,
    computedAt: result.computedAt,
    rect: result.rect,
    fieldNames: result.fieldNames,
    duplicateNames: result.duplicateNames,
    sourceRowCount: result.sourceRowCount,
    filteredRowCount: result.filteredRowCount,
    rowNodes: result.rowNodes.map((n) => ({
      id: n.id, kind: n.kind, depth: n.depth, label: n.label,
      keys: n.keys.map(typedToJson), memberIds: n.memberIds, parentId: n.parentId ?? null,
    })),
    colNodes: result.colNodes.map((n) => ({
      id: n.id, kind: n.kind, depth: n.depth, label: n.label,
      keys: n.keys.map(typedToJson), memberIds: n.memberIds, parentId: n.parentId ?? null,
    })),
    cells: result.cells.map((c) => ({
      id: c.id, rowNodeId: c.rowNodeId, colNodeId: c.colNodeId,
      metric:
        c.metric.ok
          ? { ok: true, agg: c.metric.agg, display: c.metric.display, rational: rationalToJson(c.metric.rational), recordCount: c.metric.recordCount, validCount: c.metric.validCount }
          : { ok: false, agg: c.metric.agg, reason: c.metric.reason, label: c.metric.label, message: c.metric.message, errors: c.metric.errors },
      stats: {
        recordCount: c.stats.recordCount,
        validCount: c.stats.validCount,
        blankCount: c.stats.blankCount,
        sum: rationalToJson(c.stats.sum),
        avg: rationalToJson(c.stats.avg),
        errors: c.stats.errors,
      },
    })),
    drillSets: Object.fromEntries(
      Object.entries(result.drillSets).map(([k, d]) => [
        k,
        {
          key: d.key, label: d.label, kind: d.kind, predicate: d.predicate,
          rowIds: d.rowIds,
          rows: d.members.map((r) => ({
            id: r.id, ordinal: r.ordinal, sheetRow: r.sheetRow, naturalId: r.naturalId ?? null,
            addrByField: r.addrByField,
            cells: Object.fromEntries(
              Object.entries(r.cells).map(([fn, cell]) => [
                fn, { addr: cell.addr, raw: cell.raw, cellRev: cell.cellRev, typed: typedToJson(cell.typed) },
              ]),
            ),
          })),
          stats: {
            recordCount: d.stats.recordCount, validCount: d.stats.validCount, blankCount: d.stats.blankCount,
            sum: rationalToJson(d.stats.sum), avg: rationalToJson(d.stats.avg), errors: d.stats.errors,
          },
        },
      ]),
    ),
  };
}

export interface PivotExportFile {
  format: 'local-formula-spreadsheet/pivot-export';
  version: 1;
  exportedAt: string;
  definition: PivotDefinition;
  source: {
    rect: Rect;
    fields: SourceFieldInfo[];
    rows: Array<{
      id: string;
      ordinal: number;
      sheetRow: number;
      naturalId?: string;
      addrByField: Record<string, string>;
      cells: Record<string, { addr: string; raw: string; cellRev: number; typed: Record<string, unknown> }>;
    }>;
  };
  result: Record<string, unknown>;
  auditLog: AuditEntry[];
  ledger: Record<string, unknown> | null;
}

export function buildPivotExport(
  definition: PivotDefinition,
  snapshot: SourceSnapshot | null,
  result: PivotResult | null,
  auditLog: AuditEntry[],
  ledger: LedgerReport | null,
  nowIso: string,
): PivotExportFile {
  return {
    format: 'local-formula-spreadsheet/pivot-export',
    version: 1,
    exportedAt: nowIso,
    definition,
    source: snapshot
      ? {
          rect: snapshot.rect,
          fields: snapshot.fields,
          rows: snapshot.rows.map((r) => ({
            id: r.id,
            ordinal: r.ordinal,
            sheetRow: r.sheetRow,
            naturalId: r.naturalId,
            addrByField: r.addrByField,
            cells: Object.fromEntries(
              Object.entries(r.cells).map(([fn, cell]) => [
                fn,
                { addr: cell.addr, raw: cell.raw, cellRev: cell.cellRev, typed: typedToJson(cell.typed) },
              ]),
            ),
          })),
        }
      : { rect: definition.rect, fields: [], rows: [] },
    result: result ? resultToJson(result) : { ok: null, note: '尚无结果' },
    auditLog,
    ledger: ledger
      ? {
          namespace: ledger.namespace,
          dimFields: ledger.dimFields,
          changedRows: ledger.changedRows,
          groups: ledger.groups.map((g) => ({
            groupKey: g.groupKey,
            rowIds: g.rowIds,
            recordCount: g.recordCount,
            validCount: g.validCount,
            blankCount: undefined,
            sum: rationalToJson(g.sum),
            errors: g.errors,
          })),
          contributions: ledger.contributions,
        }
      : null,
  };
}

// —— React 无关的控制器：版本化 / 可取消重算 / 钻取同版 ——

export type PivotStatus = 'idle' | 'computing' | 'fresh' | 'stale' | 'invalid';

export interface PivotControllerState {
  sourceRect: Rect | null;
  definition: PivotDefinition | null;
  status: PivotStatus;
  result: PivotResult | null;
  staleReasons: string[];
  activeDrillKey: string | null;
  sourceSeq: number;
  computing: boolean;
  lastComputeMs: number;
  auditLog: AuditEntry[];
  ledgerReport: LedgerReport | null;
  ledgerMatch: boolean | null;
  ledgerMismatches: string[];
  fields: SourceFieldInfo[];
  headerIssues: HeaderIssue[];
}

export class PivotController {
  private state: PivotControllerState = {
    sourceRect: null,
    definition: null,
    status: 'idle',
    result: null,
    staleReasons: [],
    activeDrillKey: null,
    sourceSeq: 0,
    computing: false,
    lastComputeMs: 0,
    auditLog: [],
    ledgerReport: null,
    ledgerMatch: null,
    ledgerMismatches: [],
    fields: [],
    headerIssues: [],
  };

  private listeners = new Set<() => void>();
  private gen = 0;
  private resultSeq = 0;
  private sourceSeq = 0;
  private cellRevisions = new Map<string, number>();
  private lastRaws = new Map<string, string>();
  private registry = new RowIdentityRegistry();
  private lastSnapshot: SourceSnapshot | null = null;
  private ledgerBaseSnapshot: SourceSnapshot | null = null;
  readonly ledger = new ContributionLedger();
  private unsubEngine: () => void;
  private auditSeq = 0;

  constructor(private engine: WorkbookEngine) {
    this.unsubEngine = engine.subscribe(() => this.handleEngineEmit());
    this.syncRaws(true);
  }

  dispose(): void {
    this.unsubEngine();
    this.listeners.clear();
  }

  subscribe = (cb: () => void): (() => void) => {
    this.listeners.add(cb);
    return () => this.listeners.delete(cb);
  };

  getSnapshot = (): PivotControllerState => this.state;

  private commit(patch: Partial<PivotControllerState>): void {
    this.state = { ...this.state, ...patch };
    for (const cb of this.listeners) cb();
  }

  private controllerAudit(kind: AuditEntry['kind'], detail: Record<string, unknown>): void {
    this.auditSeq += 1;
    const entry: AuditEntry = { seq: this.auditSeq, at: new Date().toISOString(), kind, detail };
    this.commit({ auditLog: [...this.state.auditLog, entry] });
  }

  /** 引擎每次通知后比对原文指纹；只有原文变化才推进源版本并标旧稿。 */
  private handleEngineEmit(): void {
    const changed = this.syncRaws(false);
    if (changed.size === 0) return;
    this.sourceSeq += 1;
    const reasons = [`源表 ${changed.size} 个单元格内容变化（源版本 #${this.sourceSeq}），当前透视结果为旧稿`];
    if (this.state.definition && this.state.sourceRect) {
      // 源变化后自动按新一代重算（代次闸保证连续编辑只采用最后一稿）
      void this.recompute();
    } else {
      this.commit({ sourceSeq: this.sourceSeq, status: this.state.result ? 'stale' : 'idle', staleReasons: reasons });
    }
  }

  private syncRaws(initial: boolean): Map<string, string> {
    const current = new Map<string, string>();
    for (const c of this.engine.allContents()) current.set(addrKey(c.addr), c.raw);
    const changed = new Map<string, string>();
    for (const [k, raw] of current) {
      const prev = this.lastRaws.get(k);
      if (prev !== raw) {
        if (!initial) changed.set(k, raw); // 新出现 / 变化的键都算源变更
        this.cellRevisions.set(k, (this.cellRevisions.get(k) ?? 0) + 1);
      }
    }
    for (const k of this.lastRaws.keys()) {
      if (!current.has(k)) {
        if (!initial) changed.set(k, '');
        this.cellRevisions.set(k, (this.cellRevisions.get(k) ?? 0) + 1);
      }
    }
    this.lastRaws = current;
    return changed;
  }

  /** 读取某矩形的表头字段（配置 UI 用，同步）。 */
  peekFields(rect: Rect): { fields: SourceFieldInfo[]; headerIssues: HeaderIssue[] } {
    const { fields, headerIssues } = readHeader(this.engine, rect);
    return { fields, headerIssues };
  }

  /** 绑定数据源矩形（来自网格选区 / 自动识别 / 手输）。 */
  setSourceRect(rect: Rect, opts: { keepDefinition?: boolean } = {}): void {
    this.registry = new RowIdentityRegistry();
    this.lastSnapshot = null;
    this.ledgerBaseSnapshot = null;
    const { fields, headerIssues } = this.peekFields(rect);
    const definition =
      opts.keepDefinition && this.state.definition
        ? { ...this.state.definition, rect }
        : createDefinition(rect);
    this.gen += 1; // 取消任何在途重算
    this.commit({
      sourceRect: rect,
      definition,
      fields,
      headerIssues,
      status: 'idle',
      result: null,
      activeDrillKey: null,
      staleReasons: [],
      computing: false,
      ledgerReport: null,
      ledgerMatch: null,
      ledgerMismatches: [],
    });
    this.controllerAudit('definition-change', { action: 'set-source-rect', rect });
  }

  /** 直接替换定义（拖字段 / 改筛选 / 换维度），并调度可取消重算。 */
  updateDefinition(patch: Partial<PivotDefinition>): void {
    if (!this.state.definition || !this.state.sourceRect) return;
    const next = normalizeDefinition({ ...this.state.definition, ...patch, rect: this.state.sourceRect });
    this.commit({ definition: next });
    void this.recompute();
  }

  /** 用完整定义一次性应用（演示按钮 / 重开恢复）：同步出稿 + 台账重建。 */
  applyDefinition(def: PivotDefinition, opts: { reseedLedger?: boolean } = {}): PivotResult {
    const normalized = normalizeDefinition(def);
    this.gen += 1;
    const { fields, headerIssues } = this.peekFields(normalized.rect);
    this.commit({
      sourceRect: normalized.rect,
      definition: normalized,
      fields,
      headerIssues,
      activeDrillKey: null,
      staleReasons: [],
      computing: false,
    });
    const result = this.computeNow();
    if (opts.reseedLedger !== false && this.lastSnapshot) {
      this.ledgerBaseSnapshot = this.lastSnapshot;
      const report = this.ledger.reseed(this.lastSnapshot, normalized);
      const match = result.ok ? this.ledger.checkAgainstResult(result) : { ok: false, mismatches: ['结果无效，未核对'] };
      this.commit({
        ledgerReport: report,
        ledgerMatch: result.ok ? match.ok : null,
        ledgerMismatches: match.mismatches,
        auditLog: this.mergeAudit(),
      });
    }
    return result;
  }

  /** 同步全量重扫（测试 / 导入恢复需要确定性）；要求引擎公式已落定。 */
  computeNow(): PivotResult {
    const def = this.state.definition;
    const rect = this.state.sourceRect;
    if (!def || !rect) {
      const result: PivotResult = {
        ok: false,
        resultId: `res-${++this.resultSeq}`,
        sourceSeq: this.sourceSeq,
        defSig: '',
        computedAt: new Date().toISOString(),
        definition: createDefinition({ top: 0, left: 0, bottom: 0, right: 0 }),
        rect: null,
        validationErrors: ['尚未选择透视数据源矩形'],
        headerIssues: [],
      };
      this.commit({ status: 'invalid', result, staleReasons: [] });
      return result;
    }
    const started = typeof performance !== 'undefined' ? performance.now() : Date.now();
    const snapshot = extractSource(this.engine, rect, {
      sourceSeq: this.sourceSeq,
      registry: this.registry,
      cellRevisions: this.cellRevisions,
    });
    this.lastSnapshot = snapshot;
    const result = computePivot(snapshot, def, { resultId: `res-${++this.resultSeq}` });
    const ms = (typeof performance !== 'undefined' ? performance.now() : Date.now()) - started;
    this.commit({
      result,
      status: result.ok ? 'fresh' : 'invalid',
      staleReasons: [],
      lastComputeMs: ms,
      computing: false,
      fields: snapshot.fields,
      headerIssues: snapshot.headerIssues,
    });
    this.controllerAudit('recompute', {
      mode: 'rescan-sync',
      resultId: result.resultId,
      sourceSeq: this.sourceSeq,
      rows: snapshot.rows.length,
      ok: result.ok,
      durationMs: Math.round(ms * 100) / 100,
    });
    return result;
  }

  /**
   * 异步可取消重算：先等引擎当前代公式落定（钻取采用值版本必须是已确认值），
   * 再按代次闸出稿；取消后旧结果保留并标旧稿。
   */
  async recompute(): Promise<PivotResult | null> {
    if (!this.state.definition || !this.state.sourceRect) return null;
    const gen = ++this.gen;
    this.commit({ computing: true });
    await Promise.resolve();
    if (gen !== this.gen) return null; // 已被取消 / 更新取代
    await this.engine.whenIdle();
    if (gen !== this.gen) return null;
    const result = this.computeNow();
    if (gen !== this.gen) return null;
    return result;
  }

  /** 取消在途重算：不应用任何新稿，旧结果继续展示并标旧稿。 */
  cancelRecompute(): void {
    if (!this.state.computing) return;
    this.gen += 1;
    const hasResult = !!this.state.result;
    this.commit({
      computing: false,
      status: hasResult ? 'stale' : 'idle',
      staleReasons: ['已取消重算：当前显示的是上一稿结果；可点「重新计算」按当前源与定义重扫。'],
    });
    this.controllerAudit('recompute', { mode: 'cancel', resultId: this.state.result?.resultId ?? null });
  }

  /** 用户点击任一结果单元：打开同版钻取并记录源行访问。 */
  openDrill(drillKey: string): DrillSet | null {
    const result = this.state.result;
    if (!result || !result.ok) return null;
    const drill = result.drillSets[drillKey];
    if (!drill) return null;
    this.ledger.recordSourceAccess(drillKey, drill.rowIds, result.resultId);
    this.commit({ activeDrillKey: drillKey, auditLog: this.mergeAudit() });
    return drill;
  }

  private mergeAudit(): AuditEntry[] {
    const seen = new Set<string>();
    const merged: AuditEntry[] = [];
    for (const e of [...this.state.auditLog, ...this.ledger.log]) {
      const k = `${e.kind}|${e.seq}|${e.at}|${JSON.stringify(e.detail)}`;
      if (seen.has(k)) continue;
      seen.add(k);
      merged.push(e);
    }
    merged.sort((a, b) => a.at.localeCompare(b.at) || a.seq - b.seq);
    return merged;
  }

  closeDrill(): void {
    this.commit({ activeDrillKey: null });
  }

  get activeDrill(): DrillSet | null {
    const r = this.state.result;
    if (!r || !r.ok || !this.state.activeDrillKey) return null;
    return r.drillSets[this.state.activeDrillKey] ?? null;
  }

  /** 重建贡献索引（全量 reseed）并核对。 */
  reseedLedger(): LedgerReport | null {
    const def = this.state.definition;
    if (!def) return null;
    const snapshot = this.lastSnapshot ?? extractSource(this.engine, def.rect, {
      sourceSeq: this.sourceSeq,
      registry: this.registry,
      cellRevisions: this.cellRevisions,
    });
    this.lastSnapshot = snapshot;
    this.ledgerBaseSnapshot = snapshot;
    const report = this.ledger.reseed(snapshot, def);
    const match = this.state.result?.ok ? this.ledger.checkAgainstResult(this.state.result) : { ok: false, mismatches: ['结果无效或尚未计算'] };
    this.ledger.recordCheck({ ok: match.ok, mismatches: match.mismatches, mode: 'reseed' });
    this.commit({ ledgerReport: report, ledgerMatch: match.ok, ledgerMismatches: match.mismatches, auditLog: this.mergeAudit() });
    return report;
  }

  /** 少量源行更新后的增量「撤旧加新」步骤，并与当前全量结果核对。 */
  incrementalLedgerStep(): { report: LedgerReport; match: { ok: boolean; mismatches: string[] } } | null {
    const def = this.state.definition;
    if (!def) return null;
    const base = this.ledgerBaseSnapshot ?? this.lastSnapshot;
    const next = extractSource(this.engine, def.rect, {
      sourceSeq: this.sourceSeq,
      registry: this.registry,
      cellRevisions: this.cellRevisions,
    });
    this.lastSnapshot = next;
    const changed = diffRowIds(base, next);
    const report = this.ledger.applyChanges(next, def, changed);
    this.ledgerBaseSnapshot = next;
    // 同时把展示结果刷新到同一源版本（全量参考稿），保证结果与钻取同版。
    const result = computePivot(next, def, { resultId: `res-${++this.resultSeq}` });
    this.commit({ result, status: result.ok ? 'fresh' : 'invalid', activeDrillKey: null });
    const match = result.ok ? this.ledger.checkAgainstResult(result) : { ok: false, mismatches: ['结果无效'] };
    this.ledger.recordCheck({ ok: match.ok, mismatches: match.mismatches, changedRows: [...changed], mode: 'incremental' });
    this.commit({ ledgerReport: report, ledgerMatch: match.ok, ledgerMismatches: match.mismatches, auditLog: this.mergeAudit() });
    return { report, match };
  }

  /** 仅核对当前台账与结果。 */
  checkLedger(): { ok: boolean; mismatches: string[] } | null {
    const r = this.state.result;
    if (!r || !r.ok) return null;
    const match = this.ledger.checkAgainstResult(r);
    this.ledger.recordCheck({ ok: match.ok, mismatches: match.mismatches, mode: 'check' });
    this.commit({ ledgerMatch: match.ok, ledgerMismatches: match.mismatches, auditLog: this.mergeAudit() });
    return match;
  }

  /** 当前钻取成员行对应的网格地址键集合（供 Grid 高亮）。 */
  drillHighlightKeys(): Set<string> {
    const drill = this.activeDrill;
    const def = this.state.definition;
    const keys = new Set<string>();
    if (!drill || !def) return keys;
    for (const row of drill.members) {
      const field = def.valueField ?? def.rowFields[0] ?? def.colFields[0];
      const addrText = (field && row.addrByField[field]) || Object.values(row.addrByField)[0];
      const m = /^([A-Z]+)([0-9]+)$/.exec(addrText ?? '');
      if (m) {
        const col = parseColName(m[1]);
        const rowIdx = parseInt(m[2], 10) - 1;
        keys.add(`${rowIdx}:${col}`);
      }
    }
    return keys;
  }

  exportJson(nowIso: string): PivotExportFile {
    const def = this.state.definition ?? createDefinition(this.state.sourceRect ?? { top: 0, left: 0, bottom: 0, right: 0 });
    return buildPivotExport(def, this.lastSnapshot, this.state.result, this.mergeAudit(), this.state.ledgerReport, nowIso);
  }

  reset(): void {
    this.gen += 1;
    this.registry = new RowIdentityRegistry();
    this.cellRevisions.clear();
    this.lastSnapshot = null;
    this.ledgerBaseSnapshot = null;
    this.commit({
      sourceRect: null,
      definition: null,
      status: 'idle',
      result: null,
      staleReasons: [],
      activeDrillKey: null,
      computing: false,
      auditLog: [],
      ledgerReport: null,
      ledgerMatch: null,
      ledgerMismatches: [],
      fields: [],
      headerIssues: [],
    });
  }
}

function parseColName(name: string): number {
  let col = 0;
  for (const ch of name) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col - 1;
}

/** 比较两版快照，按稳定行身份 + 指纹找出变化行 id。 */
export function diffRowIds(prev: SourceSnapshot | null, next: SourceSnapshot): Set<string> {
  const changed = new Set<string>();
  if (!prev) {
    for (const r of next.rows) changed.add(r.id);
    return changed;
  }
  const prevById = new Map(prev.rows.map((r) => [r.id, r]));
  for (const r of next.rows) {
    const old = prevById.get(r.id);
    if (!old || old.fingerprint !== r.fingerprint) changed.add(r.id);
  }
  return changed;
}
