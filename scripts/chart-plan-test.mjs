import assert from "node:assert/strict";
import { buildChartPlan } from "../plugins/scientific-illustrator/scripts/chart-plan.mjs";
import { browserChartBinding, changeChartRow, chartDataRole } from "../plugins/scientific-illustrator/scripts/chart-binding.mjs";

const base = {
  id: "trial", chart_type: "line", categories: ["一月", "二月", "三月"],
  series: [{ name: "增速", values: [1.5, -2, 0] }],
  x: 0, y: 0, width: 650, height: 300, show_legend: false,
};
const plain = buildChartPlan(base);
assert.equal(plain.vertices.filter((v) => v.id.startsWith("trial-data-")).length, 0);
const labelled = buildChartPlan({ ...base, data_labels: "side_list", data_label_suffix: "%" });
const rows = labelled.vertices.filter((v) => /^trial-data-\d+$/.test(v.id));
assert.deepEqual(rows.map((row) => row.label), ["一月: 1.5%", "二月: -2%", "三月: 0%"]);
assert.equal(labelled.edges.length, 2);
assert(labelled.plot.width < plain.plot.width);
assert(rows.every((row) => row.x >= labelled.plot.x + labelled.plot.width));
assert(rows.every((row) => row.y + row.height <= base.height));
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", width: 300 }), /width/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", height: 100 }), /category/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", show_legend: true }), /single-series/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", chart_type: "scatter" }), /single-series/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", series: [base.series[0], base.series[0]] }), /single-series/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", categories: ["超长分类名称".repeat(20), "二月", "三月"] }), /too long/);
assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", series: [{ name: "x", values: [1] }] }), /values/);
for (const value of [null, "", "0", NaN, Infinity]) {
  assert.throws(() => buildChartPlan({ ...base, series: [{ name: "x", values: [1, value, 0] }] }), /finite numbers/);
}
assert.throws(() => buildChartPlan({ ...base, chart_type: "unknown" }), /Unsupported chart_type/);

const sourcePlan = buildChartPlan({
  ...base, data_labels: "side_list", data_label_suffix: "%",
  data_label_values: ["1.50", "−2.00", "0.0"],
});
assert.deepEqual(
  sourcePlan.vertices.filter((row) => /^trial-data-\d+$/.test(row.id)).map((row) => row.label),
  ["一月: 1.50%", "二月: −2.00%", "三月: 0.0%"],
);
assert.deepEqual(
  sourcePlan.vertices.filter((row) => /^trial-s1-p\d+$/.test(row.id)),
  labelled.vertices.filter((row) => /^trial-s1-p\d+$/.test(row.id)),
);
for (const values of [["1.50"], ["1.6", "-2", "0"], ["1.5%", "-2", "0"], [1.5, "-2", "0"]]) {
  assert.throws(() => buildChartPlan({ ...base, data_labels: "side_list", data_label_values: values }), /data_label_values/);
}
assert.throws(() => buildChartPlan({ ...base, data_label_values: ["1.5", "-2", "0"] }), /data_label_values/);
assert.throws(() => buildChartPlan({ ...base, width: 120, height: 95 }), /insufficient room/);
assert.throws(() => buildChartPlan({ ...base, height: 130, title: "Too little vertical space" }), /insufficient room/);
assert.doesNotThrow(() => buildChartPlan({ ...base, width: 152, height: 138 }));

const bars = buildChartPlan({ ...base, chart_type: "bar_clustered" });
const vertex = (plan, name) => plan.vertices.find((item) => item.id === `trial-${name}`);
const zero = vertex(bars, "y-axis").x;
const positive = vertex(bars, "s1-p1");
const negative = vertex(bars, "s1-p2");
assert.equal(positive.x, zero);
assert.equal(negative.x + negative.width, zero);
assert(Math.abs(negative.width / positive.width - 2 / 1.5) < 1e-12);
assert.equal(vertex(bars, "s1-p3"), undefined);
assert.equal(vertex(bars, "x-axis").y, bars.plot.y + bars.plot.height);
const ticks = bars.vertices.filter((row) => row.id.includes("value-label-"));
assert.deepEqual(ticks.map((row) => Number(row.label)), [-2, -1.125, -0.25, 0.625, 1.5]);
assert(ticks.every((row, i) => row.y === ticks[0].y && (!i || row.x > ticks[i - 1].x)));
for (const [i, row] of ticks.entries()) {
  assert(Math.abs(row.x + row.width / 2 - vertex(bars, `grid-${i}`).x) < 1e-12);
  assert(row.x >= 0 && row.x + row.width <= base.width);
}
const axesWithTitles = buildChartPlan({
  ...base, chart_type: "bar_clustered", category_axis_title: "月份", value_axis_title: "增速",
});
const categoryTitle = vertex(axesWithTitles, "category-axis-title");
assert.equal(categoryTitle.x + categoryTitle.width / 2, 12);
assert.equal(categoryTitle.y, axesWithTitles.plot.y);
assert.equal(categoryTitle.height, axesWithTitles.plot.height);
assert(categoryTitle.style.includes("horizontal=0"));
assert(vertex(axesWithTitles, "category-1").x >= 24);
assert.equal(vertex(axesWithTitles, "value-axis-title").y, base.height - 24);
assert(!vertex(axesWithTitles, "value-axis-title").style.includes("rotation="));
const columns = buildChartPlan({
  ...base, chart_type: "column_clustered", series: [{ name: "增速", values: [1000, 0.001, 0] }],
});
assert.equal(vertex(columns, "s1-p3"), undefined);
assert(vertex(columns, "s1-p2").height > 0 && vertex(columns, "s1-p2").height < 1);
const allZero = buildChartPlan({
  ...base, chart_type: "bar_clustered", series: [{ name: "增速", values: [0, 0, 0] }],
});
assert(!vertex(allZero, "s1-p1") && !vertex(allZero, "s1-p2") && !vertex(allZero, "s1-p3"));
const tightInput = {
  ...base, width: 480, height: 342,
  categories: Array.from({ length: 12 }, (_, i) => `2026年${String(i + 1).padStart(2, "0")}月`),
  series: [{ name: "增速", values: Array.from({ length: 12 }, (_, i) => i + 1) }],
};
const tight = buildChartPlan({ ...tightInput, data_labels: "side_list" });
const axisMonths = tight.vertices.filter((row) => /^trial-category-\d+$/.test(row.id));
assert(axisMonths.length >= 2 && axisMonths.length < 12);
assert.equal(axisMonths[0].label, tightInput.categories[0]);
assert.equal(axisMonths.at(-1).label, tightInput.categories.at(-1));
assert(axisMonths.slice(1).every((row, i) => axisMonths[i].x + axisMonths[i].width + 3 <= row.x));
assert(axisMonths.at(-1).x + axisMonths.at(-1).width + 6 <= vertex(tight, "data-12").x);
assert.equal(tight.vertices.filter((row) => /^trial-data-\d+$/.test(row.id)).length, 12);
assert.equal(tight.vertices.filter((row) => /^trial-s1-p\d+$/.test(row.id)).length, 12);
assert.equal(tight.edges.length, 11);
assert.throws(() => buildChartPlan(tightInput), /insufficient room for all line-axis/);
assert.equal(buildChartPlan({ ...tightInput, width: 1000 }).vertices.filter(
  (row) => /^trial-category-\d+$/.test(row.id)).length, 12);
const retailMonths = buildChartPlan({
  ...tightInput, width: 700, data_labels: "side_list",
  categories: ["24年4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "1-2月", "3月", "4月"],
});
assert.equal(retailMonths.vertices.filter((row) => /^trial-category-\d+$/.test(row.id)).length, 12);
const bound = { ...base, data_labels: "side_list", data_label_suffix: "%", data_label_values: ["1.50", "−2.00", "0.0"] };
const revised = changeChartRow(bound, 1, "二月：20.00%");
assert.deepEqual(revised.series[0].values, [1.5, 20, 0]);
assert.deepEqual(revised.data_label_values, ["1.50", "20.00", "0.0"]);
assert.deepEqual(bound.series[0].values, [1.5, -2, 0]);
assert.deepEqual(changeChartRow(revised, 1, "−0.05").data_label_values, ["1.50", "−0.05", "0.0"]);
assert.throws(() => changeChartRow(bound, 1, "一月: 20.00%"), /existing category/);
assert.throws(() => changeChartRow(bound, 1, "20°C"), /existing category/);
assert.equal(chartDataRole("trial-data-2", "trial"), "data-2");
assert.equal(chartDataRole("trial-category-2", "trial"), null);
assert.doesNotThrow(() => new Function("graph", "ui", browserChartBinding));
console.log("chart precision, signed axes, actual zero and layout tests passed");
