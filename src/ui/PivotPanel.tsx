import { useMemo, useState } from 'react';
import type { CellAddr, Rect } from '../core/address';
import { formatRect, parseAddr, parseRect, rectInBounds } from '../core/address';
import {
  AGG_KINDS,
  FILTER_OPS,
  createDefinition,
  detectUsedRect,
  guessNumericFields,
  type AggKind,
  type AxisNode,
  type DrillSet,
  type FilterOp,
  type PivotCell,
  type PivotController,
  type PivotFilter,
  type TypedValue,
} from '../core/pivot';
import { DETAIL_LEDGER_RECT } from '../core/samples';
import { toDisplayString } from '../core/rational';
import { downloadJson } from '../state/actions';
import { usePivotState } from '../state/pivotStore';
import { engine } from '../state/workbook';

interface PivotPanelProps {
  controller: PivotController;
  selectionRect: Rect;
  onJumpAddr: (addr: CellAddr) => void;
  onNotify: (text: string, error?: boolean) => void;
  onClose: () => void;
}

type Zone = 'row0' | 'row1' | 'col0' | 'col1' | 'value';

const ZONE_LABEL: Record<Zone, string> = {
  row0: '行维度 1',
  row1: '行维度 2',
  col0: '列维度 1',
  col1: '列维度 2',
  value: '数值字段',
};

function keyText(v: TypedValue): string {
  switch (v.kind) {
    case 'blank':
      return '（空白）';
    case 'text':
      return v.text === '' ? '（显式空文本）' : v.text ?? '';
    case 'number':
      return toDisplayString(v.value!);
    case 'error':
      return v.error?.label ?? '#错误!';
  }
}

function cellTitle(cell: PivotCell): string {
  if (cell.metric.ok) {
    return `${cell.metric.agg} = ${cell.metric.display}（记录 ${cell.metric.recordCount}，有效数值 ${cell.metric.validCount}）\n点击钻取真正参与的源行`;
  }
  return `${cell.metric.label}：${cell.metric.message}\n点击查看错误来源行`;
}

export function PivotPanel({ controller, selectionRect, onJumpAddr, onNotify, onClose }: PivotPanelProps) {
  const state = usePivotState();
  const [rangeText, setRangeText] = useState('');
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());

  const def = state.definition;
  const result = state.result;
  const numericFields = useMemo(
    () => (state.sourceRect ? new Set(guessNumericFields(engine, state.sourceRect)) : new Set<string>()),
    // 源版本变化后重新猜测数值列
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [state.sourceRect, state.sourceSeq],
  );

  const syncRangeFrom = (r: Rect) => setRangeText(formatRect(r));

  const applyRangeText = () => {
    const r = parseRect(rangeText);
    if (!r || !rectInBounds(r)) {
      onNotify('数据源矩形非法，请输入如 A1:F1501 的范围', true);
      return;
    }
    controller.setSourceRect(r);
    syncRangeFrom(r);
    onNotify(`透视数据源已设为 ${formatRect(r)}，请分配维度与数值字段`);
  };

  const useSelection = () => {
    controller.setSourceRect(selectionRect);
    syncRangeFrom(selectionRect);
    onNotify(`已采用网格当前选区 ${formatRect(selectionRect)} 作为透视数据源`);
  };

  const useUsedRect = () => {
    const r = detectUsedRect(engine);
    if (!r) {
      onNotify('当前工作表为空，无法自动识别已用区域', true);
      return;
    }
    controller.setSourceRect(r);
    syncRangeFrom(r);
    onNotify(`已自动识别已用区域 ${formatRect(r)}`);
  };

  const loadDemo = (kind: 'dept' | 'region') => {
    const d = createDefinition(
      DETAIL_LEDGER_RECT,
      kind === 'dept'
        ? { rowFields: ['部门'], colFields: [], valueField: '金额', agg: 'SUM' as AggKind }
        : { rowFields: ['区域'], colFields: [], valueField: '金额', agg: 'AVG' as AggKind },
    );
    controller.applyDefinition(d);
    syncRangeFrom(DETAIL_LEDGER_RECT);
    setCollapsed(new Set());
    onNotify(
      kind === 'dept'
        ? '已载入 1500 行演练：部门 × 金额 SUM'
        : '已切换为区域 × 金额 AVG（台账已重建组键）',
    );
  };

  const assignToZone = (zone: Zone, name: string) => {
    if (!def || !state.sourceRect) return;
    if (zone === 'value') {
      controller.updateDefinition({ valueField: name });
      return;
    }
    const isRow = zone.startsWith('row');
    const slot: 0 | 1 = zone === 'row0' || zone === 'col0' ? 0 : 1;
    const key = isRow ? 'rowFields' : 'colFields';
    const cur = def[key].filter((n) => n !== name);
    let next: string[];
    if (slot === 0) {
      next = [name, ...cur].slice(0, 2);
    } else {
      const first = def[key][0] && def[key][0] !== name ? def[key][0] : cur[0] ?? name;
      next = [first, name].filter((v, i, arr) => arr.indexOf(v) === i).slice(0, 2);
    }
    controller.updateDefinition({ [key]: next });
    if (!def.valueField) {
      const guess = guessNumericFields(engine, state.sourceRect);
      if (guess.length > 0 && guess[0] !== name) controller.updateDefinition({ valueField: guess[0] });
    }
  };

  const removeZoneField = (zone: Zone, name: string) => {
    if (!def) return;
    if (zone === 'value') controller.updateDefinition({ valueField: null });
    else if (zone.startsWith('row'))
      controller.updateDefinition({ rowFields: def.rowFields.filter((n) => n !== name) });
    else controller.updateDefinition({ colFields: def.colFields.filter((n) => n !== name) });
  };

  const fieldAssignment = (name: string): string => {
    if (!def) return 'none';
    if (def.valueField === name) return 'value';
    const ri = def.rowFields.indexOf(name);
    if (ri >= 0) return `row${ri}`;
    const ci = def.colFields.indexOf(name);
    if (ci >= 0) return `col${ci}`;
    return 'none';
  };

  const addFilter = () => {
    if (!def || state.fields.length === 0) return;
    const f: PivotFilter = { field: state.fields[0].name, op: 'eq', value: '' };
    controller.updateDefinition({ filters: [...def.filters, f] });
  };

  const updateFilter = (index: number, patch: Partial<PivotFilter>) => {
    if (!def) return;
    const filters = def.filters.map((f, i) => (i === index ? { ...f, ...patch } : f));
    controller.updateDefinition({ filters });
  };

  const removeFilter = (index: number) => {
    if (!def) return;
    controller.updateDefinition({ filters: def.filters.filter((_, i) => i !== index) });
  };

  const exportPivot = () => {
    try {
      const file = controller.exportJson(new Date().toISOString());
      downloadJson(`pivot-export-${Date.now()}.json`, file);
      onNotify('透视 JSON 已导出（含定义、1500 行来源身份、结果与错误说明、审计日志）');
    } catch (e) {
      onNotify(`导出失败：${(e as Error).message}`, true);
    }
  };

  const drill = controller.activeDrill;
  const highlightAddr = (addrText: string) => {
    const a = parseAddr(addrText);
    if (a) onJumpAddr(a);
  };

  const toggleCollapse = (id: string) => {
    setCollapsed((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const visibleRowNodes = useMemo(() => {
    if (!result || !result.ok) return [] as AxisNode[];
    const out: AxisNode[] = [];
    for (const n of result.rowNodes) {
      if (n.kind === 'leaf' && n.parentId && collapsed.has(n.parentId)) continue;
      out.push(n);
    }
    return out;
  }, [result, collapsed]);

  const zoneNames = (zone: Zone): string[] => {
    if (!def) return [];
    if (zone === 'row0') return def.rowFields[0] ? [def.rowFields[0]] : [];
    if (zone === 'row1') return def.rowFields[1] ? [def.rowFields[1]] : [];
    if (zone === 'col0') return def.colFields[0] ? [def.colFields[0]] : [];
    if (zone === 'col1') return def.colFields[1] ? [def.colFields[1]] : [];
    return def.valueField ? [def.valueField] : [];
  };

  return (
    <div className="pivot-dock" data-testid="pivot-panel">
      <div className="pivot-head">
        <strong className="pivot-title">📊 交互透视汇总</strong>
        <span className="pivot-readonly-hint">独立只读预览区 · 不覆盖源格</span>
        <div className="pivot-source">
          <input
            className="pivot-range-input"
            value={rangeText || (state.sourceRect ? formatRect(state.sourceRect) : '')}
            placeholder="数据源矩形，如 A1:F1501"
            onChange={(e) => setRangeText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') applyRangeText();
            }}
          />
          <button onClick={applyRangeText}>应用范围</button>
          <button onClick={useSelection}>采用网格选区</button>
          <button onClick={useUsedRect}>自动识别已用区域</button>
        </div>
        <div className="pivot-head-actions">
          {state.computing ? (
            <button className="pivot-cancel" onClick={() => controller.cancelRecompute()}>
              取消重算
            </button>
          ) : (
            <button onClick={() => void controller.recompute()} disabled={!def}>
              重新计算
            </button>
          )}
          <button onClick={() => controller.reseedLedger()} disabled={!def} title="按当前源全量保存每行旧贡献与组成员">
            重建贡献索引
          </button>
          <button
            onClick={() => controller.incrementalLedgerStep()}
            disabled={!def}
            title="对自上次基线以来变化的行执行撤旧加新"
          >
            增量撤旧加新
          </button>
          <button onClick={exportPivot}>导出透视 JSON</button>
          <button className="pivot-close" onClick={onClose} title="关闭透视面板">
            ✕
          </button>
        </div>
      </div>

      <div className="pivot-config">
        <div className="pivot-fields">
          <div className="pivot-zone-row">
            <span className="pivot-zone-label">字段（可拖拽到区域，或用下拉分配；按字段名引用，不按列位置）</span>
          </div>
          <div className="pivot-field-list">
            {state.fields.length === 0 && <span className="pivot-muted">尚未选择数据源矩形</span>}
            {state.fields.map((f) => {
              const assigned = fieldAssignment(f.name);
              const numeric = numericFields.has(f.name);
              return (
                <div
                  key={`${f.headerAddr}-${f.name}`}
                  className={`pivot-field-chip${assigned !== 'none' ? ' assigned' : ''}`}
                  draggable
                  onDragStart={(e) => {
                    e.dataTransfer?.setData('text/plain', f.name);
                    if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
                  }}
                  title={`${f.headerAddr} 列${numeric ? ' · 含数值' : ''} · 可拖入区域`}
                >
                  <span className="pivot-field-name">{f.name || '（空表头）'}</span>
                  {numeric && (
                    <span className="pivot-num-dot" title="含数值格">
                      #
                    </span>
                  )}
                  <select
                    className="pivot-assign-select"
                    value={assigned}
                    onChange={(e) => {
                      const v = e.target.value;
                      if (v === 'none') {
                        if (assigned !== 'none') removeZoneField(assigned as Zone, f.name);
                      } else {
                        assignToZone(v as Zone, f.name);
                      }
                    }}
                  >
                    <option value="none">未分配</option>
                    <option value="row0">行维度 1</option>
                    <option value="row1">行维度 2</option>
                    <option value="col0">列维度 1</option>
                    <option value="col1">列维度 2</option>
                    <option value="value">数值字段</option>
                  </select>
                </div>
              );
            })}
          </div>
        </div>

        <div className="pivot-zones">
          {(['row0', 'row1', 'col0', 'col1', 'value'] as Zone[]).map((zone) => {
            const names = zoneNames(zone);
            const limit = zone === 'value' ? 1 : 2;
            return (
              <div
                key={zone}
                className={`pivot-zone pivot-zone-${zone}`}
                onDragOver={(e) => {
                  e.preventDefault();
                  if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  const name = e.dataTransfer?.getData('text/plain');
                  if (name) assignToZone(zone, name);
                }}
              >
                <span className="pivot-zone-title">
                  {ZONE_LABEL[zone]}
                  <em>{names.length}/{limit}</em>
                </span>
                <div className="pivot-zone-body">
                  {names.length === 0 && <span className="pivot-drop-hint">拖字段到这里</span>}
                  {names.map((n) => (
                    <span key={n} className="pivot-zone-chip">
                      {n}
                      <button onClick={() => removeZoneField(zone, n)} title="移除">
                        ×
                      </button>
                    </span>
                  ))}
                </div>
              </div>
            );
          })}
          <label className="pivot-agg">
            聚合
            <select
              value={def?.agg ?? 'SUM'}
              onChange={(e) => controller.updateDefinition({ agg: e.target.value as AggKind })}
            >
              {AGG_KINDS.map((a) => (
                <option key={a} value={a}>
                  {a === 'SUM' ? 'SUM 求和' : a === 'COUNT' ? 'COUNT 记录数' : 'AVERAGE 均值'}
                </option>
              ))}
            </select>
          </label>
          <div className="pivot-demo-btns">
            <button onClick={() => loadDemo('dept')}>演示：部门 × 金额 SUM</button>
            <button onClick={() => loadDemo('region')}>演示：区域 × 金额 AVG</button>
          </div>
        </div>

        <div className="pivot-filters">
          <div className="pivot-filter-head">
            <strong>筛选（基于原始字段，等值 / 有理数比较）</strong>
            <button onClick={addFilter} disabled={state.fields.length === 0}>
              + 添加筛选
            </button>
          </div>
          {def?.filters.length === 0 && (
            <span className="pivot-muted">无筛选；分组键区分空白 / 显式空文本 / 文本 1 / 数字 1。</span>
          )}
          {def?.filters.map((f, i) => {
            const opDef = FILTER_OPS.find((o) => o.op === f.op)!;
            return (
              <div key={i} className="pivot-filter-row">
                <select value={f.field} onChange={(e) => updateFilter(i, { field: e.target.value })}>
                  {state.fields.map((fl) => (
                    <option key={fl.headerAddr} value={fl.name}>
                      {fl.name || '（空表头）'}
                    </option>
                  ))}
                </select>
                <select value={f.op} onChange={(e) => updateFilter(i, { op: e.target.value as FilterOp })}>
                  {FILTER_OPS.map((o) => (
                    <option key={o.op} value={o.op}>
                      {o.label}
                    </option>
                  ))}
                </select>
                {opDef.needsValue ? (
                  <input
                    className="pivot-filter-value"
                    value={f.value}
                    placeholder="比较值（数字按有理数）"
                    onChange={(e) => updateFilter(i, { value: e.target.value })}
                  />
                ) : (
                  <span className="pivot-filter-no-value">（无需值）</span>
                )}
                <button onClick={() => removeFilter(i)} title="删除筛选">
                  删除
                </button>
              </div>
            );
          })}
          <div
            className={`pivot-ledger-status${
              state.ledgerMatch === false ? ' bad' : state.ledgerMatch === true ? ' ok' : ''
            }`}
          >
            增量台账核对：
            {state.ledgerMatch === null && <span>尚未建立（点「重建贡献索引」或使用演示）</span>}
            {state.ledgerMatch === true && <span>✓ 台账撤旧加新与全量结果逐组一致</span>}
            {state.ledgerMatch === false && (
              <span>
                ✗ {state.ledgerMismatches.length} 处不一致
                <button onClick={() => controller.checkLedger()}>重新核对</button>
              </span>
            )}
            {state.ledgerReport && (
              <span className="pivot-ledger-meta">
                已保存贡献 {state.ledgerReport.contributions.length} 行 / 组 {state.ledgerReport.groups.length} 个
              </span>
            )}
          </div>
        </div>
      </div>

      {state.status === 'stale' && (
        <div className="pivot-banner stale">
          ⚠ 旧稿：{state.staleReasons.join('；') || '源或定义已变化，当前结果与钻取仍为上一版'}
          <button className="primary" onClick={() => void controller.recompute()}>
            按当前稿重新计算
          </button>
        </div>
      )}
      {state.computing && (
        <div className="pivot-banner computing">
          计算中…（1500 行全量分组通常 &lt; 50ms）
          <button onClick={() => controller.cancelRecompute()}>取消</button>
        </div>
      )}
      {result && !result.ok && (
        <div className="pivot-banner invalid">
          <strong>
            透视定义失效（旧字段引用已保留，可在上方重新分配修复，不会按列位置猜接）：
          </strong>
          <ul>
            {result.validationErrors.map((e, i) => (
              <li key={i}>{e}</li>
            ))}
          </ul>
        </div>
      )}

      <div className="pivot-content">
        <div className="pivot-result-wrap">
          {result?.ok ? (
            <table className="pivot-table">
              <thead>
                <tr>
                  <th className="pivot-corner">
                    {[...def!.rowFields].join(' / ') || '（无行维度）'}
                    <div className="pivot-corner-sub">
                      {def!.agg}
                      {def!.valueField ? ` · ${def!.valueField}` : ' · 记录数'}
                    </div>
                  </th>
                  {result.colNodes.map((cn) => (
                    <th key={cn.id} className={`pivot-col-head kind-${cn.kind}`} title={cn.label}>
                      {cn.kind === 'grand' ? '总计' : cn.label}
                      {def!.colFields.length === 2 && cn.kind === 'leaf' && cn.keys[0] && (
                        <div className="pivot-head-path">{keyText(cn.keys[0])}</div>
                      )}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {visibleRowNodes.map((rn) => (
                  <tr key={rn.id} className={`pivot-row kind-${rn.kind}`}>
                    <th
                      className={`pivot-row-head depth-${rn.depth}`}
                      style={{ paddingLeft: 8 + rn.depth * 16 }}
                    >
                      {rn.kind === 'outer' && rn.childIds && rn.childIds.length > 0 && (
                        <button
                          className="pivot-collapse-btn"
                          onClick={() => toggleCollapse(rn.id)}
                          title={collapsed.has(rn.id) ? '展开内层行（只显示参与的明细组）' : '收起内层行'}
                        >
                          {collapsed.has(rn.id) ? '▸' : '▾'}
                        </button>
                      )}
                      {rn.kind === 'grand' ? '总计' : rn.label}
                    </th>
                    {result.colNodes.map((cn) => {
                      const cell = result.cellMap[`${rn.id}__${cn.id}`];
                      const active = state.activeDrillKey === cell.id;
                      return (
                        <td
                          key={cn.id}
                          className={[
                            'pivot-cell',
                            cell.metric.ok ? 'metric-ok' : 'metric-error',
                            rn.kind === 'grand' || cn.kind === 'grand' ? 'total-cell' : '',
                            rn.kind === 'outer' || cn.kind === 'outer' ? 'subtotal-cell' : '',
                            active ? 'drill-active' : '',
                          ]
                            .filter(Boolean)
                            .join(' ')}
                          title={cellTitle(cell)}
                          onClick={() => controller.openDrill(cell.id)}
                        >
                          {cell.metric.ok ? cell.metric.display : cell.metric.label}
                          {!cell.metric.ok && cell.metric.errors.length > 0 && (
                            <span className="pivot-err-count">{cell.metric.errors.length}</span>
                          )}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          ) : (
            <div className="pivot-empty">
              选择数据源矩形并分配至少一个维度 / 数值字段后，这里显示只读透视结果。
              <br />
              可直接点「演示：部门 × 金额 SUM」体验 1500 行演练。
            </div>
          )}
          {result?.ok && (
            <div className="pivot-version-line">
              结果稿 {result.resultId} · 源版本 #{result.sourceSeq} · {result.filteredRowCount}/
              {result.sourceRowCount} 行通过筛选 · 计算 {Math.round(state.lastComputeMs * 100) / 100} ms ·
              聚合与钻取同版
            </div>
          )}
        </div>

        <aside className="pivot-drill">
          {drill ? (
            <DrillView
              controller={controller}
              drillKey={state.activeDrillKey!}
              drill={drill}
              valueField={def?.valueField ?? null}
              onJump={highlightAddr}
            />
          ) : (
            <div className="pivot-drill-placeholder">
              <h3>钻取</h3>
              <p>
                点击透视表任一单元（含小计 / 总计 / 错误单元），此处列出与聚合<b>完全同版</b>的来源行、采用的值版本与错误说明；
                网格中会高亮这些行，可点地址跳转。
              </p>
              <AuditLog controller={controller} />
            </div>
          )}
        </aside>
      </div>
    </div>
  );
}

function DrillView({
  controller,
  drillKey,
  drill,
  valueField,
  onJump,
}: {
  controller: PivotController;
  drillKey: string;
  drill: DrillSet;
  valueField: string | null;
  onJump: (addrText: string) => void;
}) {
  const errorField = drill.stats.errors[0]?.field ?? null;
  return (
    <div className="pivot-drill-view">
      <div className="pivot-drill-head">
        <h3>钻取 · {drill.label}</h3>
        <span className={`pill ${drill.metric.ok ? 'ok' : 'err'}`}>
          {drill.kind === 'grand' ? '总计' : drill.kind === 'leaf' ? '叶组' : '小计'}
        </span>
      </div>
      <div className="pivot-drill-predicate">来源关系：{drill.predicate || '全部行'}</div>
      <div className="pivot-drill-stats">
        <span>
          <b>记录数</b> {drill.stats.recordCount}
        </span>
        <span>
          <b>有效数值</b> {drill.stats.validCount}
        </span>
        <span>
          <b>空白</b> {drill.stats.blankCount}
        </span>
        {drill.stats.sum && (
          <span>
            <b>SUM</b> {toDisplayString(drill.stats.sum)}（精确 {drill.stats.sum.num.toString()}/
            {drill.stats.sum.den.toString()}）
          </span>
        )}
        {drill.stats.avg && (
          <span>
            <b>AVG</b> {toDisplayString(drill.stats.avg)}（精确 {drill.stats.avg.num.toString()}/
            {drill.stats.avg.den.toString()}）
          </span>
        )}
      </div>
      {!drill.metric.ok && (
        <div className="pivot-drill-errors">
          <strong>{drill.metric.label}</strong>
          {drill.metric.reason === 'avg-zero-denominator' && <div>{drill.metric.message}</div>}
          {drill.stats.errors.map((e, i) => (
            <div key={i} className="pivot-drill-error-item">
              <code>{e.code}</code> 行身份 {e.rowId} · 格
              <button onClick={() => onJump(e.addr)}>{e.addr}</button> · 字段「{e.field}」原文「{e.raw}」：
              {e.message}
            </div>
          ))}
        </div>
      )}
      <div className="pivot-drill-rows">
        <table>
          <thead>
            <tr>
              <th>稳定身份</th>
              <th>工作表行</th>
              <th>维度 / 数值原值（值版本）</th>
              <th></th>
            </tr>
          </thead>
          <tbody>
            {drill.members.map((r) => {
              const summary = Object.entries(r.cells)
                .map(([fn, c]) => {
                  const v =
                    c.typed.kind === 'number' && c.typed.value
                      ? toDisplayString(c.typed.value)
                      : c.typed.kind === 'blank'
                        ? '（空白）'
                        : c.typed.kind === 'text'
                          ? c.raw === ''
                            ? '（显式空文本）'
                            : c.raw
                          : c.typed.error?.label ?? '#错误';
                  return `${fn}=${v}#rev${c.cellRev}`;
                })
                .join('；');
              const preferredField = errorField ?? valueField;
              const jumpAddr =
                (preferredField && r.addrByField[preferredField]) || Object.values(r.addrByField)[0];
              return (
                <tr key={r.id}>
                  <td className="pivot-drill-id" title={r.id}>
                    {r.naturalId ?? r.id}
                  </td>
                  <td>{r.sheetRow + 1}</td>
                  <td className="pivot-drill-values" title={summary}>
                    {summary}
                  </td>
                  <td>
                    <button onClick={() => onJump(jumpAddr)}>定位</button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <AuditLog controller={controller} drillKey={drillKey} />
    </div>
  );
}

function AuditLog({ controller, drillKey }: { controller: PivotController; drillKey?: string }) {
  const log = controller.getSnapshot().auditLog;
  return (
    <details className="pivot-audit">
      <summary>
        审计日志（源行访问 / 组变更 / 贡献索引保存 / 重算，{log.length} 条
        {drillKey ? ` · 当前钻取 ${drillKey}` : ''}）
      </summary>
      <ol className="pivot-audit-list">
        {[...log].reverse()
          .slice(0, 80)
          .map((e) => (
            <li key={`${e.seq}-${e.at}-${e.kind}`}>
              <span className={`audit-kind audit-${e.kind}`}>{e.kind}</span>
              <span className="audit-time">{e.at.slice(11, 19)}</span>
              <code>{JSON.stringify(e.detail)}</code>
            </li>
          ))}
      </ol>
    </details>
  );
}
