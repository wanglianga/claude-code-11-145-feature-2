/**
 * 1500 行明细三步演进的全量参考核对：
 *   步骤 0：生成 1500 行，定义「部门」行维度 + 金额 SUM，全量重扫 + 台账 reseed；
 *   步骤 1：改 D3 金额（133.79 → 9999.99，属部门 B），增量台账撤旧加新并与全量参考核对；
 *   步骤 2：把 B2 一行部门 A 改 B，验证 A 组扣减 / B 组增加、计数与钻取集合；
 *   步骤 3：换成「区域」维度，台账整账重建（不沿用部门组键），再核对。
 * 每一步都用独立参考实现（直接读引擎单元格）重算组键 / 计数 / 和 / 均值 / 钻取行。
 * 运行：npx vitest run tests/pivot-ledger.test.ts --reporter=verbose
 */
import { describe, expect, it } from 'vitest';
import { parseAddr } from '../src/core/address';
import { WorkbookEngine } from '../src/core/engine';
import {
  createDefinition,
  PivotController,
  tupleKey,
  typedKey,
  type PivotDefinition,
  type PivotValidResult,
  type TypedValue,
} from '../src/core/pivot';
import { buildDetailLedgerSample, DETAIL_LEDGER_ROWS } from '../src/core/samples';
import { add, makeRational, parseDecimal, rationalEquals, toDisplayString, type Rational } from '../src/core/rational';

const RECT = { top: 0, left: 0, bottom: DETAIL_LEDGER_ROWS, right: 5 }; // A1:F1501

interface RefGroup {
  key: string;
  label: string;
  rows: number[]; // 0 基工作表行号
  count: number;
  valid: number;
  sum: Rational;
}

/** 独立全量参考：直接从引擎内容读原始类型，不经过 pivot 分组代码。 */
function referenceGroups(
  wb: WorkbookEngine,
  dimCol: number,
  valueCol: number,
): Map<string, RefGroup> {
  const groups = new Map<string, RefGroup>();
  for (let i = 0; i < DETAIL_LEDGER_ROWS; i++) {
    const row0 = i + 1; // 生成器第 i 条数据在工作表第 i+2 行（1 基）→ 0 基 i+1
    const dimContent = wb.getContent({ row: row0, col: dimCol });
    const dimRaw = !dimContent || dimContent.kind === 'blank' ? '' : dimContent.raw;
    const key = `t\x00${dimRaw}`; // 本底表维度列全部为文本
    const label = dimRaw === '' ? '（空白）' : dimRaw;
    let g = groups.get(key);
    if (!g) {
      g = { key, label, rows: [], count: 0, valid: 0, sum: makeRational(0n, 1n) };
      groups.set(key, g);
    }
    g.rows.push(row0);
    g.count++;
    const valContent = wb.getContent({ row: row0, col: valueCol });
    if (valContent?.kind === 'number' && valContent.value) {
      g.valid++;
      g.sum = add(g.sum, valContent.value);
    }
  }
  return groups;
}

function pad(s: string, n: number): string {
  // 控制台对齐：中文按 2 宽近似
  let width = 0;
  for (const ch of s) width += /[一-鿿]/.test(ch) ? 2 : 1;
  return s + ' '.repeat(Math.max(0, n - width));
}

function printStage(title: string, result: PivotValidResult, agg: 'SUM' | 'AVG'): void {
  console.log(`\n${'='.repeat(100)}\n${title}\n${'='.repeat(100)}`);
  console.log(`${pad('组', 12)}${pad('标签', 10)}${pad('计数', 8)}${pad('有效数', 8)}${pad('和', 18)}${agg === 'AVG' ? pad('均值', 16) : ''}钻取行`);
  for (const n of result.rowNodes.filter((x) => x.kind === 'leaf')) {
    const cell = result.cellMap[`${n.id}__c-all`];
    const sumText = cell.stats.sum ? toDisplayString(cell.stats.sum) : 'ERROR';
    const avgText = cell.stats.avg ? toDisplayString(cell.stats.avg) : cell.metric.ok ? '-' : cell.metric.label;
    console.log(
      `${pad(n.keys.map((k) => typedKey(k)).join(',').slice(0, 11), 12)}` +
        `${pad(n.label, 10)}${pad(String(cell.stats.recordCount), 8)}${pad(String(cell.stats.validCount), 8)}` +
        `${pad(sumText, 18)}${agg === 'AVG' ? pad(avgText, 16) : ''}${cell.stats.recordCount} 行`,
    );
  }
  const grand = result.cellMap['r-grand__c-all'];
  console.log(
    `${pad('总计', 12)}${pad('', 10)}${pad(String(grand.stats.recordCount), 8)}${pad(String(grand.stats.validCount), 8)}` +
      `${pad(grand.stats.sum ? toDisplayString(grand.stats.sum) : 'ERROR', 18)}` +
      `${agg === 'AVG' ? pad(grand.stats.avg ? toDisplayString(grand.stats.avg) : '-', 16) : ''}` +
      `全部来源行`,
  );
  console.log(`源数据行=${result.sourceRowCount}  通过筛选=${result.filteredRowCount}  结果稿=${result.resultId}`);
}

/** 把透视叶单元与独立参考逐组断言：键、计数、和、均值、钻取行集合。 */
function assertMatchesReference(
  result: PivotValidResult,
  ref: Map<string, RefGroup>,
): void {
  const leafNodes = result.rowNodes.filter((n) => n.kind === 'leaf');
  expect(leafNodes.length).toBe(ref.size);
  for (const n of leafNodes) {
    const key = tupleKey(n.keys);
    const refG = ref.get(key);
    expect(refG, `透视组键 ${JSON.stringify(key)} 应在参考中存在`).toBeTruthy();
    const cell = result.cellMap[`${n.id}__c-all`];
    expect(cell.stats.recordCount).toBe(refG!.count);
    expect(cell.stats.validCount).toBe(refG!.valid);
    if (refG!.valid > 0) {
      expect(cell.stats.sum && rationalEquals(cell.stats.sum, refG!.sum)).toBe(true);
      const avg = makeRational(refG!.sum.num, refG!.sum.den * BigInt(refG!.valid));
      expect(cell.stats.avg && rationalEquals(cell.stats.avg, avg)).toBe(true);
    } else {
      expect(cell.stats.sum && rationalEquals(cell.stats.sum, makeRational(0n, 1n))).toBe(true);
      expect(cell.stats.avg).toBeNull();
    }
    // 钻取行集合必须与该组来源行完全一致（同一版 result.drillSets）
    const drill = result.drillSets[cell.id];
    const drillRows = drill.members.map((m) => m.sheetRow).sort((a, b) => a - b);
    expect(drillRows).toEqual([...refG!.rows].sort((a, b) => a - b));
    expect(new Set(drill.rowIds).size).toBe(drill.rowIds.length); // 稳定身份唯一
  }
  // 总计由来源关系直接计算
  const grand = result.cellMap['r-grand__c-all'];
  const allRows = [...ref.values()].flatMap((g) => g.rows);
  const allSum = [...ref.values()].reduce((acc, g) => add(acc, g.sum), makeRational(0n, 1n));
  const allValid = [...ref.values()].reduce((acc, g) => acc + g.valid, 0);
  expect(grand.stats.recordCount).toBe(allRows.length);
  expect(grand.stats.validCount).toBe(allValid);
  expect(grand.stats.sum && rationalEquals(grand.stats.sum, allSum)).toBe(true);
  if (allValid > 0) {
    const grandAvg = makeRational(allSum.num, allSum.den * BigInt(allValid));
    expect(grand.stats.avg && rationalEquals(grand.stats.avg, grandAvg)).toBe(true);
  }
}

const textKey = (s: string): string => typedKey({ kind: 'text', text: s } satisfies TypedValue);

describe('1500 行明细三步演进（全量参考 + 台账增量）', () => {
  it('改金额 → 部门 A 改 B → 换区域维度，逐步核对组键/计数/和/均值/钻取', async () => {
    const sample = buildDetailLedgerSample();
    const wb = new WorkbookEngine();
    wb.replaceAll(sample.entries);
    const pivot = new PivotController(wb);

    const deptDef: PivotDefinition = createDefinition(RECT, {
      rowFields: ['部门'], colFields: [], valueField: '金额', agg: 'SUM', filters: [],
    });
    const regionDef: PivotDefinition = createDefinition(RECT, {
      rowFields: ['区域'], colFields: [], valueField: '金额', agg: 'AVG', filters: [],
    });

    // —— 步骤 0：初始部门透视 ——
    let result = pivot.applyDefinition(deptDef) as PivotValidResult;
    expect(result.ok).toBe(true);
    let ref = referenceGroups(wb, 1, 3);
    printStage('步骤 0｜1500 行初始：行维度=部门，数值=金额 SUM', result, 'SUM');
    assertMatchesReference(result, ref);
    expect(pivot.getSnapshot().ledgerMatch).toBe(true);
    const countByLabel = new Map(
      result.rowNodes.filter((n) => n.kind === 'leaf').map((n) => [n.label, result.cellMap[`${n.id}__c-all`].stats.recordCount]),
    );
    // 1500 = 7×214 + 2：余数 0(A)、1(B) 各 215，其余 214
    expect(countByLabel.get('A')).toBe(215);
    expect(countByLabel.get('B')).toBe(215);
    expect(countByLabel.get('G')).toBe(214);
    const aCell0 = result.cellMap[`${result.rowNodes.find((n) => n.label === 'A')!.id}__c-all`];
    const bCell0 = result.cellMap[`${result.rowNodes.find((n) => n.label === 'B')!.id}__c-all`];
    const firstRowId = result.drillSets[aCell0.id].members.find((m) => m.naturalId === 'MX-000001')!.id;
    expect(firstRowId).toMatch(/^row-\d{6}$/);
    const aSumStage0 = aCell0.stats.sum!;
    const bSumStage0 = bCell0.stats.sum!;

    // —— 步骤 1：改 D3 金额 133.79 → 9999.99（D3 = 工作表第 3 行 → 数据序号 i=1，部门 B） ——
    const d3 = parseAddr('D3')!;
    expect(wb.getRaw(d3)).toBe('133.79');
    wb.applyEdits([{ addr: d3, raw: '9999.99' }]);
    await wb.whenIdle();
    const step1 = pivot.incrementalLedgerStep()!;
    expect(step1.match.mismatches).toEqual([]);
    result = pivot.getSnapshot().result as PivotValidResult;
    ref = referenceGroups(wb, 1, 3);
    printStage('步骤 1｜修改 D3 金额 133.79 → 9999.99（增量台账撤旧加新）', result, 'SUM');
    assertMatchesReference(result, ref);
    const bNode1 = result.rowNodes.find((n) => n.label === 'B')!;
    const bCell1 = result.cellMap[`${bNode1.id}__c-all`];
    const refB1 = ref.get(textKey('B'))!;
    expect(rationalEquals(bCell1.stats.sum!, refB1.sum)).toBe(true);
    // B 组的和恰好增加 9999.99 - 133.79 = 9866.20（旧贡献从台账撤下、新贡献加入）
    expect(rationalEquals(sub(bCell1.stats.sum!, bSumStage0), parseDecimal('9866.20')!)).toBe(true);
    const amountRow = result.drillSets[bCell1.id].members.find((m) => m.addrByField['金额'] === 'D3')!;
    expect(amountRow.cells['金额'].raw).toBe('9999.99');
    expect(amountRow.cells['金额'].cellRev).toBeGreaterThanOrEqual(2); // 采用的值版本已推进
    expect(pivot.getSnapshot().auditLog.some((e) => e.kind === 'contribution-saved')).toBe(true);

    // 打开 B 组钻取（记录源行访问），集合与聚合一致
    const drill = pivot.openDrill(bCell1.id)!;
    expect(drill.rowIds).toHaveLength(bCell1.stats.recordCount);
    expect(pivot.getSnapshot().auditLog.some((e) => e.kind === 'source-access')).toBe(true);
    pivot.closeDrill();

    // —— 步骤 2：B2 一行部门 A → B（B2 0 基 {row:1,col:1}，首数据行，金额 120.00） ——
    const b2 = parseAddr('B2')!;
    expect(wb.getRaw(b2)).toBe('A');
    wb.applyEdits([{ addr: b2, raw: 'B' }]);
    await wb.whenIdle();
    const step2 = pivot.incrementalLedgerStep()!;
    expect(step2.match.mismatches).toEqual([]);
    result = pivot.getSnapshot().result as PivotValidResult;
    ref = referenceGroups(wb, 1, 3);
    printStage('步骤 2｜B2 部门 A → B：旧组 A 扣 120.00，新组 B 加 120.00', result, 'SUM');
    assertMatchesReference(result, ref);

    const aCell2 = result.cellMap[`${result.rowNodes.find((n) => n.label === 'A')!.id}__c-all`];
    const bCell2 = result.cellMap[`${result.rowNodes.find((n) => n.label === 'B')!.id}__c-all`];
    expect(aCell2.stats.recordCount).toBe(214); // 215 - 1
    expect(bCell2.stats.recordCount).toBe(216); // 215 + 1
    const refA2 = ref.get(textKey('A'))!;
    const refB2 = ref.get(textKey('B'))!;
    expect(rationalEquals(aCell2.stats.sum!, refA2.sum)).toBe(true);
    expect(rationalEquals(bCell2.stats.sum!, refB2.sum)).toBe(true);
    // 迁移差值精确：A 相对初始恰好少首行金额 120.00；
    // B 相对初始增加 = D3 改金额 delta 9866.20 + 改派行带入 120.00 = 9986.20
    expect(rationalEquals(sub(aSumStage0, aCell2.stats.sum!), parseDecimal('120.00')!)).toBe(true);
    expect(rationalEquals(sub(bCell2.stats.sum!, bSumStage0), parseDecimal('9986.20')!)).toBe(true);
    // A 组相对初始恰好少 120.00（初始 A 和由参考步骤0 同口径；这里用迁移事实核对差值）
    const moved = result.drillSets[bCell2.id].members.find((m) => m.naturalId === 'MX-000001')!;
    expect(moved).toBeTruthy();
    expect((moved.cells['部门'].typed as { text?: string }).text).toBe('B');
    expect(result.drillSets[aCell2.id].rowIds).not.toContain(firstRowId);
    expect(result.drillSets[bCell2.id].rowIds).toContain(firstRowId);
    // 台账同时记录了旧 A 键的 remove 与新 B 键的 add
    const moveLogs = pivot.ledger.log.filter(
      (e) => e.kind === 'group-change' && (e.detail as { rowId?: string }).rowId === firstRowId,
    );
    const removeLog = moveLogs.find((e) => (e.detail as { change: string }).change === 'remove')!;
    const addLog = moveLogs.filter((e) => (e.detail as { change: string }).change === 'add').at(-1)!;
    expect((removeLog.detail as { groupKey: string }).groupKey).toBe(textKey('A'));
    expect((addLog.detail as { groupKey: string }).groupKey).toBe(textKey('B'));
    // 撤旧加新后台账与全量结果仍逐组一致
    expect(pivot.getSnapshot().ledgerMatch).toBe(true);

    // —— 步骤 3：更换维度为区域（AVG 金额），台账整账重建 ——
    result = pivot.applyDefinition(regionDef) as PivotValidResult;
    expect(result.ok).toBe(true);
    ref = referenceGroups(wb, 2, 3);
    printStage('步骤 3｜更换行维度为「区域」+ AVG 金额：全量重扫 + 台账整账重建', result, 'AVG');
    assertMatchesReference(result, ref);
    expect(pivot.getSnapshot().ledgerMatch).toBe(true);
    const regionCounts = new Map(
      result.rowNodes.filter((n) => n.kind === 'leaf').map((n) => [n.label, result.cellMap[`${n.id}__c-all`].stats.recordCount]),
    );
    expect([...regionCounts.values()]).toEqual([375, 375, 375, 375]); // 1500/4
    // 轴顺序按源稿首次出现：区域循环顺序即 华东(i=0)、华北(i=1)、华南(i=2)、西南(i=3)
    expect(result.rowNodes.filter((n) => n.kind === 'leaf').map((n) => n.label)).toEqual([
      '华东', '华北', '华南', '西南',
    ]);
    // 四个区域齐全（顺序为首次出现顺序，已在上一条断言锁定）
    expect(result.rowNodes.filter((n) => n.kind === 'leaf').map((n) => n.label)).toEqual(
      expect.arrayContaining(['华东', '华北', '华南', '西南']),
    );
    // 换维度后台账组键全部是区域键，绝不沿用部门键
    const ledgerKeys = pivot.getSnapshot().ledgerReport!.groups.map((g) => g.groupKey);
    expect(ledgerKeys).toHaveLength(4);
    for (const k of ledgerKeys) {
      expect(k).not.toContain(textKey('A'));
      expect(k).not.toContain(textKey('B'));
    }
    const nsEntry = pivot.ledger.log.filter((e) => e.kind === 'definition-change').at(-1)!;
    expect(nsEntry.detail).toMatchObject({ dimensionChanged: true });

    // 导出透视 JSON：含定义、1500 行来源身份、结果与审计
    const exported = pivot.exportJson('2026-12-04T12:00:00.000Z');
    expect(exported.format).toBe('local-formula-spreadsheet/pivot-export');
    expect(exported.definition.rowFields).toEqual(['区域']);
    expect(exported.source.rows).toHaveLength(DETAIL_LEDGER_ROWS);
    expect(exported.source.rows.every((r) => /^row-\d{6}$/.test(r.id))).toBe(true);
    expect(JSON.stringify(exported)).toContain('MX-000001');
    expect(exported.auditLog.length).toBeGreaterThan(5);

    // 性能：1500 行全量重扫应在宽松预算内
    const t0 = Date.now();
    pivot.computeNow();
    const ms = Date.now() - t0;
    expect(ms).toBeLessThan(2000);
    console.log(`\n✅ 三步演进全部与独立全量参考一致；合并审计日志 ${pivot.getSnapshot().auditLog.length} 条；1500 行重算 ${ms} ms`);
  }, 60000);
});

function sub(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.den - b.num * a.den, a.den * b.den);
}
