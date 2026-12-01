import { browserChartPlanner, readChartNumber } from "./chart-plan.mjs";

export function chartDataRole(id, chartId) {
  const role = id.slice(chartId.length + 1);
  return /^(?:s1-p\d+|grid-\d+|value-label-\d+|x-axis|data-\d+)$/.test(role) ? role : null;
}

export function changeChartRow(spec, row, input) {
  const category = String(spec.categories[row]);
  const suffix = spec.data_label_suffix ?? "";
  let display = String(input).trim();
  for (const delimiter of [":", "："]) {
    const prefix = category + delimiter;
    if (display.startsWith(prefix)) {
      display = display.slice(prefix.length).trimStart();
      break;
    }
  }
  if (suffix && display.endsWith(suffix)) display = display.slice(0, -suffix.length).trimEnd();
  const value = readChartNumber(display);
  if (!Number.isFinite(value)) throw new Error("Enter a finite number with the existing category and unit.");
  const numbers = [...spec.series[0].values];
  const text = spec.data_label_values ? [...spec.data_label_values] : numbers.map(String);
  numbers[row] = value;
  text[row] = display;
  return { ...spec, data_label_values: text, series: [{ ...spec.series[0], values: numbers }] };
}

function installChartBinding(graph, ui) {
  const metadataKey = "scientificIllustratorChartData";
  const roleKey = "scientificIllustratorChartRole";
  const originalCellLabelChanged = graph.cellLabelChanged;
  const originalLabelChanged = graph.labelChanged;
  graph.cellLabelChanged = function (cell, label, ...rest) {
    const role = cell?.value?.getAttribute?.(roleKey);
    const match = /^data-(\d+)$/.exec(role || "");
    const group = cell?.parent;
    const encoded = group?.value?.getAttribute?.(metadataKey);
    if (!match || !encoded) return originalCellLabelChanged.call(this, cell, label, ...rest);
    const model = this.getModel();
    const invalid = (message) => Object.assign(new Error(message), { chartDataEdit: true });
    let next, plan;
    try {
      if (typeof label !== "string") throw new Error("The chart value must be text.");
      const spec = JSON.parse(encoded);
      const row = Number(match[1]) - 1;
      if (spec.data_labels !== "side_list" || row < 0 || row >= spec.categories.length) {
        throw new Error("The chart row no longer matches its saved data.");
      }
      next = changeChartRow(spec, row, label);
      plan = buildChartPlan(next);
    } catch (error) {
      throw invalid(error.message);
    }
    const children = new Map();
    for (let i = 0; i < group.getChildCount(); i++) {
      const child = group.getChildAt(i);
      const key = child.value?.getAttribute?.(roleKey);
      if (!key) continue;
      if (children.has(key)) throw invalid("Chart data cells must have distinct roles.");
      children.set(key, child);
    }
    const updates = [];
    for (const item of plan.vertices) {
      const key = chartDataRole(item.id, next.id);
      if (!key) continue;
      const target = children.get(key);
      if (!target?.geometry) throw invalid("A chart data cell is missing. Restore it before editing values.");
      updates.push({ item, target, key });
    }
    const meta = group.value.cloneNode(true);
    meta.setAttribute(metadataKey, JSON.stringify(next));
    model.beginUpdate();
    try {
      model.setValue(group, meta);
      for (const { item, target, key } of updates) {
        if (key === role || key.startsWith("value-label-")) {
          originalCellLabelChanged.call(this, target, item.label, false);
        }
        const geo = target.geometry;
        if (!key.startsWith("data-") && geo.y !== item.y) {
          const changed = geo.clone();
          changed.y = item.y;
          model.setGeometry(target, changed);
        }
      }
    } finally {
      model.endUpdate();
    }
    return cell;
  };
  graph.labelChanged = function (cell, label, ...rest) {
    try {
      return originalLabelChanged.call(this, cell, label, ...rest);
    } catch (error) {
      if (!error.chartDataEdit) throw error;
      if (ui?.handleError) ui.handleError(error);
      else mxUtils.alert(error.message);
      return cell;
    }
  };
  graph.__scientificIllustratorChartBinding = true;
}

export const browserChartBinding = `
if (!graph.__scientificIllustratorChartBinding) {
  ${browserChartPlanner}
  ${chartDataRole.toString()}
  ${changeChartRow.toString()}
  ${installChartBinding.toString()}
  installChartBinding(graph, ui);
}
`;
