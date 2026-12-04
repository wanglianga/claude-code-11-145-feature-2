import { useSyncExternalStore } from 'react';
import { PivotController } from '../core/pivot';
import { engine } from './workbook';

/** 全局唯一透视控制器：订阅同一个工作簿引擎，纯前端、无网络调用。 */
export const pivotController = new PivotController(engine);

/** 订阅透视控制器状态（源 / 定义 / 结果稿 / 钻取 / 审计日志）。 */
export function usePivotState() {
  return useSyncExternalStore(pivotController.subscribe, pivotController.getSnapshot);
}
