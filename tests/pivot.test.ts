import { describe, expect, it } from 'vitest';
import { parseAddr } from '../src/core/address';
import { WorkbookEngine } from '../src/core/engine';
import {
  aggregateRows,
  buildPivotExport,
  computePivot,
  ContributionLedger,
  createDefinition,
  extractSource,
  PivotController,
  resultToJson,
  tupleKey,
  typedKey,
  type PivotDefinition,
  type SourceRow,
  type SourceSnapshot,
  type TypedValue,
} from '../src/core/pivot';
import { parseDecimal, rationalEquals, toDisplayString } from '../src/core/rational';
import { exportProject, parseProject } from '../src/core/serialize';

const A = (label: string) => parseAddr(label)!;
const num = (s: string): TypedValue => ({ kind: 'number', value: parseDecimal(s)! });
const txt = (s: string): TypedValue => ({ kind: 'text', text: s });
const blank = (): TypedValue => ({ kind: 'blank' });
const colLetter = (c: number): string => String.fromCharCode(65 + c);

/** 直接用类型化值构造源快照（可精确构造空白 / 空文本 / 类型混用）。 */
function makeSnapshot(
  headers: string[],
  data: Array<Record<string, TypedValue>>,
  sourceSeq = 1,
): SourceSnapshot {
  const fields = headers.map((name, col) => ({
    name,
    col,
    headerAddr: `${colLetter(col)}1`,
    rawHeader: name,
  }));
  const rows: SourceRow[] = data.map((rec, i) => {
    const cells: SourceRow['cells'] = {};
    const addrByField: Record<string, string> = {};
    headers.forEach((h, c) => {
      const tv = rec[h] ?? blank();
      const addr = `${colLetter(c)}${i + 2}`;
      cells[h] = {
        field: h,
        addr,
        raw: tv.kind === 'text' ? tv.text ?? '' : tv.kind === 'number' ? toDisplayString(tv.value!) : '',
        cellRev: 1,
        typed: tv,
      };
      addrByField[h] = addr;
    });
    return {
      id: `row-${String(i + 1).padStart(4, '0')}`,
      ordinal: i,
      sheetRow: i + 1,
      fingerprint: headers.map((h) => `${h}=${typedKey(rec[h] ?? blank())}`).join('|'),
      addrByField,
      cells,
    };
  });
  return {
    rect: { top: 0, left: 0, bottom: data.length, right: headers.length - 1 },
    sourceSeq,
    fields,
    headerIssues: [],
    duplicateNames: [],
    rows,
  };
}

function def(partial: Partial<PivotDefinition>): PivotDefinition {
  return createDefinition({ top: 0, left: 0, bottom: 10, right: 5 }, partial);
}

function leafCell(result: Extract<ReturnType<typeof computePivot>, { ok: true }>, rowLabel: string, colLabel = '全部') {
  const rn = result.rowNodes.find((n) => n.label === rowLabel && n.kind === 'leaf');
  const cn = result.colNodes.find((n) => n.label === colLabel && (n.kind === 'all' || n.kind === 'leaf'));
  expect(rn, `行轴节点 ${rowLabel}`).toBeTruthy();
  expect(cn, `列轴节点 ${colLabel}`).toBeTruthy();
  return result.cellMap[`${rn!.id}__${cn!.id}`];
}

describe('类型化分组键', () => {
  it('空白、显式空文本、文本 1、数字 1 是四个互不合并的键', () => {
    const keys = [blank(), txt(''), txt('1'), num('1')].map(typedKey);
    expect(new Set(keys).size).toBe(4);
    // 数字 1 与数字 1.00（精确分数相同）合并
    expect(typedKey(num('1'))).toBe(typedKey(num('1.00')));
    // 文本 "1" 与数字 1 键不同
    expect(typedKey(txt('1'))).not.toBe(typedKey(num('1')));
  });

  it('透视分组真正把四种值拆成四个组', () => {
    const snap = makeSnapshot(
      ['部门', '金额'],
      [
        { 部门: blank(), 金额: num('10') },
        { 部门: txt(''), 金额: num('20') },
        { 部门: txt('1'), 金额: num('30') },
        { 部门: num('1'), 金额: num('40') },
        { 部门: txt('A'), 金额: blank() },
        { 部门: txt('A'), 金额: num('5') },
      ],
    );
    const r = computePivot(snap, def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM' }));
    expect(r.ok).toBe(true);
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const leafLabels = r.rowNodes.filter((n) => n.kind === 'leaf').map((n) => n.label);
    expect(leafLabels).toEqual(['（空白）', '（显式空文本）', '1', '1', 'A']);
    // 两个标签都是 "1"，但一个是文本组一个是数字组：节点 id 不同
    const oneNodes = r.rowNodes.filter((n) => n.label === '1');
    expect(oneNodes).toHaveLength(2);
    expect(oneNodes[0].id).not.toBe(oneNodes[1].id);

    const aCell = leafCell(r, 'A');
    expect(aCell.stats.recordCount).toBe(2); // 空白金额行仍计记录数
    expect(aCell.stats.validCount).toBe(1);
    expect(aCell.stats.sum).toBeDefined();
    expect(rationalEquals(aCell.stats.sum!, parseDecimal('5')!)).toBe(true); // 空白不进 SUM
    expect(aCell.metric.ok).toBe(true);
    if (aCell.metric.ok) expect(aCell.metric.display).toBe('5');
  });
});

describe('SUM / COUNT / AVERAGE 真实计算与错误', () => {
  it('COUNT 记录数含空白金额；SUM 空白视 0；AVG 分母只数有效数值', () => {
    const snap = makeSnapshot(['G', '金额'], [
      { G: txt('X'), 金额: blank() },
      { G: txt('X'), 金额: blank() },
      { G: txt('Y'), 金额: num('10') },
      { G: txt('Y'), 金额: num('30') },
    ]);
    const sumR = computePivot(snap, def({ rowFields: ['G'], valueField: '金额', agg: 'SUM' }));
    const avgR = computePivot(snap, def({ rowFields: ['G'], valueField: '金额', agg: 'AVG' }));
    const cntR = computePivot(snap, def({ rowFields: ['G'], valueField: '金额', agg: 'COUNT' }));
    for (const r of [sumR, avgR, cntR]) expect(r.ok).toBe(true);
    if (!sumR.ok || !avgR.ok || !cntR.ok) throw new Error('invalid');

    const xSum = leafCell(sumR, 'X');
    expect(xSum.metric.ok).toBe(true);
    if (xSum.metric.ok) expect(xSum.metric.display).toBe('0');
    expect(xSum.stats.recordCount).toBe(2);

    const xAvg = leafCell(avgR, 'X');
    expect(xAvg.metric.ok).toBe(false);
    if (!xAvg.metric.ok) {
      expect(xAvg.metric.reason).toBe('avg-zero-denominator');
      expect(xAvg.metric.message).toContain('分母为 0');
      expect(xAvg.metric.recordCount).toBe(2);
    }

    const yAvg = leafCell(avgR, 'Y');
    expect(yAvg.metric.ok).toBe(true);
    if (yAvg.metric.ok) expect(yAvg.metric.display).toBe('20'); // (10+30)/2，不是组均值再平均

    const xCount = leafCell(cntR, 'X');
    expect(xCount.metric.ok).toBe(true);
    if (xCount.metric.ok) expect(xCount.metric.display).toBe('2');
  });

  it('文本值使 SUM/AVG 单元报具体来源错误，且总计同样报错不跳过', () => {
    const snap = makeSnapshot(['部门', '金额'], [
      { 部门: txt('A'), 金额: num('100') },
      { 部门: txt('A'), 金额: txt('待核价') },
      { 部门: txt('B'), 金额: num('7') },
    ]);
    const r = computePivot(snap, def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM' }));
    expect(r.ok).toBe(true);
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const a = leafCell(r, 'A');
    expect(a.metric.ok).toBe(false);
    if (!a.metric.ok) {
      expect(a.metric.reason).toBe('value-error');
      expect(a.metric.errors).toHaveLength(1);
      const e = a.metric.errors[0];
      expect(e.rowId).toBe('row-0002');
      expect(e.addr).toBe('B3');
      expect(e.field).toBe('金额');
      expect(e.raw).toBe('待核价');
      expect(e.message).toContain('待核价');
    }
    // 总计（row-grand × all 列）由全部来源行直接聚合，也带同一错误
    const grand = r.cellMap[`r-grand__c-all`];
    expect(grand.metric.ok).toBe(false);
    if (!grand.metric.ok) expect(grand.metric.errors.map((e) => e.rowId)).toContain('row-0002');
    // 错误单元的钻取集合仍包含全部成员（含错误行），与聚合一致
    const drill = r.drillSets[a.id];
    expect(drill.rowIds).toEqual(['row-0001', 'row-0002']);
    expect(drill.members.map((m) => m.id)).toEqual(drill.rowIds);
    // 导出 JSON 含错误说明与来源身份
    const json = resultToJson(r) as Record<string, unknown>;
    expect(JSON.stringify(json)).toContain('待核价');
    expect(JSON.stringify(json)).toContain('row-0002');
  });

  it('公式错误值（=1/0）经引擎抽取后使聚合报可定位错误', () => {
    const wb = new WorkbookEngine();
    wb.replaceAll([
      { addr: A('A1'), raw: '部门' },
      { addr: A('B1'), raw: '金额' },
      { addr: A('A2'), raw: 'A' },
      { addr: A('B2'), raw: '100' },
      { addr: A('A3'), raw: 'A' },
      { addr: A('B3'), raw: '=1/0' },
    ]);
    const rect = { top: 0, left: 0, bottom: 2, right: 1 };
    const snap = extractSource(wb, rect);
    expect(snap.rows).toHaveLength(2);
    const r = computePivot(snap, def({ rect, rowFields: ['部门'], valueField: '金额', agg: 'SUM' }));
    expect(r.ok).toBe(true);
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const a = leafCell(r, 'A');
    expect(a.metric.ok).toBe(false);
    if (!a.metric.ok) {
      expect(a.metric.errors[0].code).toBe('DIV0');
      expect(a.metric.errors[0].addr).toBe('B3');
    }
    const exportFile = buildPivotExport(
      r.definition,
      snap,
      r,
      [],
      null,
      '2026-12-04T00:00:00.000Z',
    );
    const text = JSON.stringify(exportFile);
    expect(text).toContain('local-formula-spreadsheet/pivot-export');
    expect(text).toContain('B3');
    expect(text).toContain('row-');
    expect(exportFile.source.rows[0].id).toMatch(/^row-\d{6}$/);
  });
});

describe('筛选', () => {
  const snap = makeSnapshot(['部门', '金额'], [
    { 部门: txt('A'), 金额: num('10') },
    { 部门: txt('A'), 金额: num('20') },
    { 部门: txt('B'), 金额: num('30') },
    { 部门: txt('1'), 金额: num('40') },
    { 部门: num('1'), 金额: num('50') },
  ]);

  it('等于筛选保持类型严格：筛选值 1 解析为数字，只匹配数字 1 组，不匹配文本 "1"', () => {
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM', filters: [{ field: '部门', op: 'eq', value: '1' }] }),
    );
    expect(r.ok).toBe(true);
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const leaves = r.rowNodes.filter((n) => n.kind === 'leaf');
    expect(leaves).toHaveLength(1);
    expect(leaves[0].keys[0].kind).toBe('number'); // 命中的是数字 1 组
    const cell = r.cellMap[`${leaves[0].id}__c-all`];
    expect(cell.stats.recordCount).toBe(1);
    expect(cell.stats.sum && rationalEquals(cell.stats.sum, parseDecimal('50')!)).toBe(true);
  });

  it('非数字筛选值按文本相等匹配文本组（同值多行全部命中）', () => {
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM', filters: [{ field: '部门', op: 'eq', value: 'A' }] }),
    );
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const leaves = r.rowNodes.filter((n) => n.kind === 'leaf');
    expect(leaves).toHaveLength(1);
    expect(leaves[0].keys[0].kind).toBe('text');
    const cell = r.cellMap[`${leaves[0].id}__c-all`];
    expect(cell.stats.recordCount).toBe(2);
    expect(rationalEquals(cell.stats.sum!, parseDecimal('30')!)).toBe(true); // 10 + 20
  });

  it('有理数比较筛选金额 > 15', () => {
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], valueField: '金额', agg: 'COUNT', filters: [{ field: '金额', op: 'gt', value: '15' }] }),
    );
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    expect(r.filteredRowCount).toBe(4); // 20,30,40,50
  });

  it('筛选移除某组最后一行后该组彻底消失，不留旧数字', () => {
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM', filters: [{ field: '部门', op: 'eq', value: 'B' }] }),
    );
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    const labels = r.rowNodes.filter((n) => n.kind === 'leaf').map((n) => n.label);
    expect(labels).toEqual(['B']);
    expect(r.cellMap[`r-leaf-${tupleKey([txt('B')])}__c-all`]).toBeDefined();
    // 旧的 A 组键在新结果中不存在
    expect(r.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`]).toBeUndefined();
  });

  it('非法有理数比较值使定义失效并给出原因', () => {
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], filters: [{ field: '金额', op: 'gt', value: 'abc' }] }),
    );
    expect(r.ok).toBe(false);
    if (r.ok) throw new Error('应失效');
    expect(r.validationErrors.some((e) => e.includes('有理数比较'))).toBe(true);
  });
});

describe('定义校验与字段引用保留', () => {
  it('重复列名使定义失效，但原字段引用仍保留在定义中', () => {
    const snap = makeSnapshot(['部门', '部门', '金额'], [
      { 部门: txt('A'), 金额: num('1') } as Record<string, TypedValue>,
    ]);
    // makeSnapshot 用同名 key 会覆盖，手动构造重复表头
    snap.fields[1] = { name: '部门', col: 1, headerAddr: 'B1', rawHeader: '部门' };
    snap.headerIssues.push({ kind: 'duplicate', addr: 'A1,B1', col: 0, name: '部门', addrs: ['A1', 'B1'] });
    snap.duplicateNames.push('部门');
    const d = def({ rowFields: ['部门'], valueField: '金额' });
    const r = computePivot(snap, d);
    expect(r.ok).toBe(false);
    if (r.ok) throw new Error('应失效');
    expect(r.validationErrors.some((e) => e.includes('重复列名'))).toBe(true);
    expect(r.definition.rowFields).toEqual(['部门']); // 引用保留供修
  });

  it('选区缺列时定义失效且不按位置猜列；修复后恢复', () => {
    const snap = makeSnapshot(['部门', '金额'], [
      { 部门: txt('A'), 金额: num('1') },
    ]);
    const d = def({ rowFields: ['区域'], valueField: '金额' });
    const bad = computePivot(snap, d);
    expect(bad.ok).toBe(false);
    if (bad.ok) throw new Error('应失效');
    expect(bad.validationErrors.some((e) => e.includes('缺少字段「区域」'))).toBe(true);
    expect(bad.definition.rowFields).toEqual(['区域']); // 原引用保留

    const fixed = computePivot(snap, def({ rowFields: ['部门'], valueField: '金额' }));
    expect(fixed.ok).toBe(true);
  });

  it('维度上限：控制器规范化截断到 2 行 / 2 列', () => {
    const c = new PivotController(new WorkbookEngine());
    c.setSourceRect({ top: 0, left: 0, bottom: 5, right: 3 });
    c.updateDefinition({ rowFields: ['a', 'b', 'c'], colFields: ['x', 'y', 'z'] });
    const d = c.getSnapshot().definition!;
    expect(d.rowFields).toHaveLength(2);
    expect(d.colFields).toHaveLength(2);
    c.dispose();
  });
});

describe('多维矩阵、行列合计与钻取一致性', () => {
  function multiSnapshot(): SourceSnapshot {
    return makeSnapshot(
      ['部门', '类别', '区域', '金额'],
      [
        { 部门: txt('A'), 类别: txt('安装'), 区域: txt('华东'), 金额: num('100') },
        { 部门: txt('A'), 类别: txt('安装'), 区域: txt('华北'), 金额: num('300') },
        { 部门: txt('A'), 类别: txt('材料'), 区域: txt('华东'), 金额: num('50') },
        { 部门: txt('B'), 类别: txt('安装'), 区域: txt('华东'), 金额: num('200') },
        { 部门: txt('B'), 类别: txt('运输'), 区域: txt('华南'), 金额: num('70') },
        { 部门: txt('B'), 类别: txt('运输'), 区域: txt('华南'), 金额: blank() },
      ],
    );
  }

  it('2 行维度 × 1 列维度：小计/总计从来源关系聚合，均值总计用全部有效值', () => {
    const snap = multiSnapshot();
    const r = computePivot(
      snap,
      def({ rowFields: ['部门', '类别'], colFields: ['区域'], valueField: '金额', agg: 'AVG' }),
    );
    expect(r.ok).toBe(true);
    if (!r.ok) throw new Error(r.validationErrors.join(';'));

    // 每个单元的钻取成员与统计必须和直接聚合成员行完全一致
    for (const cell of r.cells) {
      const drill = r.drillSets[cell.id];
      expect(drill.rowIds).toEqual(cell.stats ? drill.members.map((m) => m.id) : []);
      const direct = aggregateRows(drill.members, r.definition.valueField);
      expect(direct.recordCount).toBe(cell.stats.recordCount);
      expect(direct.validCount).toBe(cell.stats.validCount);
      if (cell.stats.sum && direct.sum) expect(rationalEquals(cell.stats.sum, direct.sum)).toBe(true);
    }

    // 行外层小计 A（部门=A，跨类别、跨区域）：4 行，有效 3 个数值 100+300+50=450
    const aOuter = r.rowNodes.find((n) => n.kind === 'outer' && n.label.startsWith('A'))!;
    const aTotalCell = r.cellMap[`${aOuter.id}__c-grand`];
    expect(aTotalCell.stats.recordCount).toBe(3);
    expect(aTotalCell.stats.validCount).toBe(3);
    expect(rationalEquals(aTotalCell.stats.sum!, parseDecimal('450')!)).toBe(true);
    expect(aTotalCell.metric.ok).toBe(true);
    if (aTotalCell.metric.ok) expect(aTotalCell.metric.display).toBe('150'); // 450/3

    // 总计均值 = 全部有效数值之和 / 全部有效个数：(100+300+50+200+70)/5 = 720/5 = 144
    const grand = r.cellMap[`r-grand__c-grand`];
    expect(grand.stats.recordCount).toBe(6); // 空白行仍计数
    expect(grand.stats.validCount).toBe(5);
    expect(rationalEquals(grand.stats.sum!, parseDecimal('720')!)).toBe(true);
    expect(grand.metric.ok).toBe(true);
    if (grand.metric.ok) expect(grand.metric.display).toBe('144'); // 不是各组均值的平均
  });

  it('点击任一结果单元的钻取集合与聚合完全同版', () => {
    const snap = multiSnapshot();
    const r = computePivot(
      snap,
      def({ rowFields: ['部门'], colFields: ['类别'], valueField: '金额', agg: 'SUM' }),
    );
    if (!r.ok) throw new Error(r.validationErrors.join(';'));
    for (const key of Object.keys(r.drillSets)) {
      const d = r.drillSets[key];
      const cell = r.cellMap[key];
      expect(cell).toBeTruthy();
      expect(d.members).toHaveLength(d.rowIds.length);
      // 钻取行的 id 集合与该单元成员一致
      expect(d.members.map((m) => m.id).sort()).toEqual([...d.rowIds].sort());
      // 统计口径一致
      expect(d.stats.recordCount).toBe(cell.stats.recordCount);
    }
  });
});

describe('贡献台账：撤旧加新与换维度重建', () => {
  it('部门 A→B：台账从 A 撤旧贡献、向 B 加新贡献，且与全量结果核对一致', () => {
    const headers = ['部门', '区域', '金额'];
    const s0 = makeSnapshot(headers, [
      { 部门: txt('A'), 区域: txt('华东'), 金额: num('100') },
      { 部门: txt('A'), 区域: txt('华北'), 金额: num('50') },
      { 部门: txt('B'), 区域: txt('华东'), 金额: num('7') },
    ]);
    const d = def({ rowFields: ['部门'], valueField: '金额', agg: 'SUM' });
    const ledger = new ContributionLedger(() => '2026-12-04T00:00:00.000Z');
    ledger.reseed(s0, d);
    const r0 = computePivot(s0, d);
    if (!r0.ok) throw new Error('r0 invalid');
    expect(ledger.checkAgainstResult(r0).ok).toBe(true);

    // 把 row-0001 的部门从 A 改成 B（同时金额不变）
    const s1 = makeSnapshot(headers, [
      { 部门: txt('B'), 区域: txt('华东'), 金额: num('100') },
      { 部门: txt('A'), 区域: txt('华北'), 金额: num('50') },
      { 部门: txt('B'), 区域: txt('华东'), 金额: num('7') },
    ], 2);
    const report = ledger.applyChanges(s1, d, new Set(['row-0001']));
    const byKey = new Map(report.groups.map((g) => [g.groupKey, g]));
    const keyA = tupleKey([txt('A')]);
    const keyB = tupleKey([txt('B')]);
    const gA = byKey.get(keyA)!;
    const gB = byKey.get(keyB)!;
    expect(gA.recordCount).toBe(1);
    expect(rationalEquals(gA.sum!, parseDecimal('50')!)).toBe(true); // 旧组被扣掉 100
    expect(gB.recordCount).toBe(2);
    expect(rationalEquals(gB.sum!, parseDecimal('107')!)).toBe(true); // 新组加入 100 + 原有 7
    expect(gA.rowIds).not.toContain('row-0001');
    expect(gB.rowIds).toContain('row-0001');

    // 审计日志记录了 remove 旧键与 add 新键
    const changes = ledger.log.filter((e) => e.kind === 'group-change');
    const remove = changes.find((e) => (e.detail as { change: string }).change === 'remove')!;
    const add = changes.find((e) => (e.detail as { change: string }).change === 'add')!;
    expect((remove.detail as { groupKey: string }).groupKey).toBe(keyA);
    expect((add.detail as { groupKey: string }).groupKey).toBe(keyB);

    const r1 = computePivot(s1, d);
    if (!r1.ok) throw new Error('r1 invalid');
    const check = ledger.checkAgainstResult(r1);
    expect(check.mismatches).toEqual([]);
  });

  it('换维度后台账命名空间重建，不沿用旧组键', () => {
    const headers = ['部门', '区域', '金额'];
    const s0 = makeSnapshot(headers, [
      { 部门: txt('A'), 区域: txt('华东'), 金额: num('100') },
      { 部门: txt('B'), 区域: txt('华北'), 金额: num('50') },
    ]);
    const deptDef = def({ rowFields: ['部门'], valueField: '金额' });
    const ledger = new ContributionLedger();
    ledger.reseed(s0, deptDef);
    const oldKeys = new Set(ledger.report([]).groups.map((g) => g.groupKey));
    expect(oldKeys.size).toBe(2);

    const regionDef = def({ rowFields: ['区域'], valueField: '金额' });
    const report = ledger.reseed(s0, regionDef);
    expect(report.namespace).not.toBe('');
    const newKeys = report.groups.map((g) => g.groupKey);
    for (const k of newKeys) expect(oldKeys.has(k)).toBe(false);
    const r = computePivot(s0, regionDef);
    if (!r.ok) throw new Error('invalid');
    expect(ledger.checkAgainstResult(r).ok).toBe(true);
    const defChanges = ledger.log.filter((e) => e.kind === 'definition-change');
    expect(defChanges[defChanges.length - 1].detail).toMatchObject({ dimensionChanged: true });
  });
});

describe('控制器版本化、取消重算与撤销', () => {
  async function settle(wb: WorkbookEngine): Promise<void> {
    await wb.whenIdle();
  }

  it('取消重算后旧稿保留并标旧稿；重算后采用新稿', async () => {
    const wb = new WorkbookEngine();
    wb.replaceAll([
      { addr: A('A1'), raw: '部门' },
      { addr: A('B1'), raw: '金额' },
      { addr: A('A2'), raw: 'A' },
      { addr: A('B2'), raw: '10' },
    ]);
    const c = new PivotController(wb);
    const rect = { top: 0, left: 0, bottom: 1, right: 1 };
    const d0 = createDefinition(rect, { rowFields: ['部门'], valueField: '金额', agg: 'SUM' });
    const r0 = c.applyDefinition(d0);
    expect(r0.ok).toBe(true);
    const oldResultId = c.getSnapshot().result!.resultId;

    // 触发一次异步重算并立即取消
    c.updateDefinition({ agg: 'AVG' });
    c.cancelRecompute();
    await new Promise((resolve) => setTimeout(resolve, 20));
    const st = c.getSnapshot();
    expect(st.computing).toBe(false);
    expect(st.status).toBe('stale');
    expect(st.result!.resultId).toBe(oldResultId); // 旧稿未被替换
    expect(st.staleReasons.join('')).toContain('取消');
    expect(st.definition!.agg).toBe('AVG'); // 新定义已保留

    const r1 = await c.recompute();
    expect(r1).not.toBeNull();
    expect(r1!.ok).toBe(true);
    expect(c.getSnapshot().status).toBe('fresh');
    if (r1 && r1.ok) {
      const cell = r1.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`];
      expect(cell.metric.ok).toBe(true);
      if (cell.metric.ok) expect(cell.metric.display).toBe('10'); // 单值均值=10
    }
    c.dispose();
  });

  it('撤销改部门后透视重算回到旧组归属', async () => {
    const wb = new WorkbookEngine();
    wb.replaceAll([
      { addr: A('A1'), raw: '部门' },
      { addr: A('B1'), raw: '金额' },
      { addr: A('A2'), raw: 'A' },
      { addr: A('B2'), raw: '100' },
      { addr: A('A3'), raw: 'B' },
      { addr: A('B3'), raw: '7' },
    ]);
    const c = new PivotController(wb);
    const rect = { top: 0, left: 0, bottom: 2, right: 1 };
    c.applyDefinition(createDefinition(rect, { rowFields: ['部门'], valueField: '金额', agg: 'SUM' }));

    wb.applyEdits([{ addr: A('A2'), raw: 'B' }]); // A 行改派 B
    await settle(wb);
    await c.recompute();
    let r = c.getSnapshot().result;
    expect(r?.ok).toBe(true);
    if (r?.ok) {
      const a = r.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`];
      const b = r.cellMap[`r-leaf-${tupleKey([txt('B')])}__c-all`];
      expect(a).toBeUndefined(); // A 组已无行 → 不残留旧数字
      expect(b.stats.recordCount).toBe(2);
      expect(rationalEquals(b.stats.sum!, parseDecimal('107')!)).toBe(true);
    }

    expect(wb.undo()).toBe(true); // 撤销改部门
    await settle(wb);
    await c.recompute();
    r = c.getSnapshot().result;
    if (!r?.ok) throw new Error('撤销后结果应有效');
    const a = r.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`];
    const b = r.cellMap[`r-leaf-${tupleKey([txt('B')])}__c-all`];
    expect(a.stats.recordCount).toBe(1);
    expect(rationalEquals(a.stats.sum!, parseDecimal('100')!)).toBe(true);
    expect(b.stats.recordCount).toBe(1);
    expect(rationalEquals(b.stats.sum!, parseDecimal('7')!)).toBe(true);
    c.dispose();
  });

  it('保存工程含透视定义；全新引擎重开后从源与定义重算一致结果', async () => {
    const wb = new WorkbookEngine();
    wb.replaceAll([
      { addr: A('A1'), raw: '部门' },
      { addr: A('B1'), raw: '金额' },
      { addr: A('A2'), raw: 'A' },
      { addr: A('B2'), raw: '10' },
      { addr: A('A3'), raw: 'A' },
      { addr: A('B3'), raw: '20' },
    ]);
    const c = new PivotController(wb);
    const d = createDefinition({ top: 0, left: 0, bottom: 2, right: 1 }, {
      rowFields: ['部门'], valueField: '金额', agg: 'AVG',
    });
    const r0 = c.applyDefinition(d);
    expect(r0.ok).toBe(true);

    const project = exportProject(wb, '2026-12-04T00:00:00.000Z', c.getSnapshot().definition);
    expect(project.pivot?.definition.rowFields).toEqual(['部门']);
    const json = JSON.stringify(project);
    expect(json).toContain('pivot-definition-v1');
    expect(json).not.toContain('"resultId"'); // 不保存结果稿

    const parsed = parseProject(project);
    expect(parsed.pivot).toBeDefined();
    const wb2 = new WorkbookEngine();
    wb2.replaceAll(parsed.entries);
    const c2 = new PivotController(wb2);
    const r2 = c2.applyDefinition(parsed.pivot!);
    expect(r2.ok).toBe(true);
    if (r0.ok && r2.ok) {
      const cell0 = r0.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`];
      const cell2 = r2.cellMap[`r-leaf-${tupleKey([txt('A')])}__c-all`];
      expect(cell2.metric.ok).toBe(true);
      if (cell2.metric.ok) expect(cell2.metric.display).toBe('15'); // (10+20)/2 重算
      expect(rationalEquals(cell0.stats.avg!, cell2.stats.avg!)).toBe(true);
    }
    c.dispose();
    c2.dispose();
  });
});
