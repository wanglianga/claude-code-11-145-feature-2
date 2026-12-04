// @vitest-environment jsdom
import 'fake-indexeddb/auto';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import { App } from '../src/ui/App';
import { pivotController } from '../src/state/pivotStore';
import { engine } from '../src/state/workbook';

function setNativeValue(el: HTMLInputElement | HTMLSelectElement, value: string): void {
  const proto =
    el instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')!.set!;
  setter.call(el, value);
  el.dispatchEvent(new Event('input', { bubbles: true }));
  el.dispatchEvent(new Event('change', { bubbles: true }));
}

beforeEach(() => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  class RO {
    observe(): void {}
    unobserve(): void {}
    disconnect(): void {}
  }
  (globalThis as unknown as { ResizeObserver: typeof RO }).ResizeObserver = RO;
  Object.defineProperty(HTMLElement.prototype, 'clientWidth', { configurable: true, value: 1400 });
  Object.defineProperty(HTMLElement.prototype, 'clientHeight', { configurable: true, value: 700 });
  window.confirm = () => true;
  pivotController.reset();
  engine.clearAll();
});

let container: HTMLDivElement;
let root: ReturnType<typeof createRoot>;

beforeEach(() => {
  container = document.createElement('div');
  document.body.appendChild(container);
  root = createRoot(container);
});

afterEach(() => {
  act(() => root.unmount());
  container.remove();
  pivotController.reset();
});

const tick = (ms = 20) => new Promise((r) => setTimeout(r, ms));

describe('交互透视面板 React 集成', () => {
  it('加载 1500 行明细自动出部门 SUM 稿；点单元钻取同版源行并高亮网格；筛选与换维度联动', async () => {
    await act(async () => {
      root.render(<App />);
    });

    // 工具栏第一个 select 是样表选择器
    const sampleSelect = container.querySelector('select') as HTMLSelectElement;
    await act(async () => {
      setNativeValue(sampleSelect, 'sample-detail-ledger');
      await tick();
    });

    // 透视面板自动打开并渲染部门 SUM 结果（步骤 0 的 A 组和 119512.65）
    const panel = container.querySelector('[data-testid="pivot-panel"]')!;
    expect(panel).toBeTruthy();
    const table = panel.querySelector('.pivot-table')!;
    expect(table.textContent).toContain('119512.65'); // A 组 SUM
    expect(table.textContent).toContain('119837.5'); // B 组 SUM
    expect(table.textContent).toContain('832527.5'); // 总计
    expect(panel.textContent).toContain('结果稿');

    // 点击 A 组结果单元 → 钻取面板列出 215 行来源（含稳定单号身份）
    const cells = [...panel.querySelectorAll('td.pivot-cell')] as HTMLTableCellElement[];
    const aCell = cells.find((td) => td.textContent?.includes('119512.65'))!;
    expect(aCell).toBeTruthy();
    await act(async () => {
      aCell.click();
      await tick();
    });
    const drill = panel.querySelector('.pivot-drill-view')!;
    expect(drill).toBeTruthy();
    expect(drill.textContent).toContain('钻取 · A');
    expect(drill.textContent).toContain('MX-000001'); // 稳定来源身份
    expect(drill.textContent).toContain('记录数');
    // 网格中对应来源格被高亮
    expect(container.querySelectorAll('.cell.pivot-drill').length).toBeGreaterThan(0);
    // 源行访问写入审计日志
    expect(panel.textContent).toContain('source-access');

    // 添加筛选：部门 = A（文本相等），结果只剩 A 组与总计
    const addBtn = [...panel.querySelectorAll('button')].find((b) => b.textContent?.includes('添加筛选'))!;
    await act(async () => {
      addBtn.click();
      await tick();
    });
    const filterRow = panel.querySelector('.pivot-filter-row') as HTMLDivElement;
    const [fieldSel, opSel] = filterRow.querySelectorAll('select') as NodeListOf<HTMLSelectElement>;
    const valueInput = filterRow.querySelector('input.pivot-filter-value') as HTMLInputElement;
    await act(async () => {
      setNativeValue(fieldSel, '部门');
      await tick();
      setNativeValue(opSel, 'eq');
      await tick();
      setNativeValue(valueInput, 'A');
      await tick(30);
    });
    const tableAfterFilter = panel.querySelector('.pivot-table')!;
    expect(tableAfterFilter.textContent).toContain('119512.65');
    expect(tableAfterFilter.textContent).not.toContain('119837.5'); // B 组随筛选消失，不留旧数字

    // 切换到区域 × 金额 AVG 演示：维度更换后整表重算，钻取关闭（旧钻取不跨稿残留）
    const regionBtn = [...panel.querySelectorAll('button')].find((b) =>
      b.textContent?.includes('区域 × 金额 AVG'),
    )!;
    await act(async () => {
      regionBtn.click();
      await tick(30);
    });
    const regionTable = panel.querySelector('.pivot-table')!;
    expect(regionTable.textContent).toContain('华东');
    // UI 流程未改源格：区域均值基于原始 1500 行，总均值 = 初始总额 832527.5 / 1500
    expect(regionTable.textContent).toContain('555.0183333333');
    expect(regionTable.textContent).toContain('555.1633333333'); // 华北（D3 未在 UI 中改）
    expect(panel.querySelector('.pivot-drill-view')).toBeNull();
    // 台账状态为一致
    expect(panel.textContent).toContain('台账撤旧加新与全量结果逐组一致');
  }, 30000);

  it('工具栏按钮可开关透视面板；空源时点演示会显示失效原因且保留定义引用', async () => {
    await act(async () => {
      root.render(<App />);
    });
    const toggle = [...container.querySelectorAll('button')].find((b) =>
      b.textContent?.includes('交互透视汇总'),
    )!;
    await act(async () => {
      toggle.click();
      await tick();
    });
    expect(container.querySelector('[data-testid="pivot-panel"]')).toBeTruthy();

    // 未加载明细样表时，演示定义引用的「部门/金额」在空表中缺失 → 失效横幅
    const deptDemo = [
      ...container.querySelectorAll<HTMLButtonElement>('[data-testid="pivot-panel"] button'),
    ].find((b) => b.textContent?.includes('部门 × 金额 SUM'))!;
    await act(async () => {
      deptDemo.click();
      await tick(30);
    });
    const panel = container.querySelector('[data-testid="pivot-panel"]')!;
    expect(panel.textContent).toContain('透视定义失效');
    expect(panel.textContent).toContain('缺少字段「部门」');
    // 定义中的原字段引用仍保留在控制器状态里供修复
    expect(pivotController.getSnapshot().definition?.rowFields).toEqual(['部门']);

    // 关闭面板
    const closeBtn = panel.querySelector('.pivot-close') as HTMLButtonElement;
    await act(async () => {
      closeBtn.click();
      await tick();
    });
    expect(container.querySelector('[data-testid="pivot-panel"]')).toBeNull();
  }, 30000);
});
