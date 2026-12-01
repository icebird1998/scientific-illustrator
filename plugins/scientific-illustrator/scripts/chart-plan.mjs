function approximateTextWidth(text) {
  return [...text].reduce((sum, char) => sum + (char.codePointAt(0) > 255 ? 12 : 7), 0);
}

export function readChartNumber(text) {
  if (typeof text !== "string" || !/^[+\-−]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+\-]?\d+)?$/.test(text)) {
    return NaN;
  }
  const number = Number(text.replace("−", "-"));
  return Number.isFinite(number) ? number : NaN;
}

function lineAxisLabels(categories, positions, chartWidth, labelRight, hasSideList) {
  const labels = categories.map((category, index) => {
    const width = approximateTextWidth(category) + 6;
    const x = Math.max(0, Math.min(labelRight - width, positions[index] - width / 2));
    return { index, x, width };
  });
  const fitsAfter = (left, right) => left.x + left.width + 2 <= right.x;
  const fits = (items) => items.slice(1).every((label, index) => fitsAfter(items[index], label));
  const inside = labels.every((label) => label.width <= labelRight);
  if (inside && fits(labels)) {
    // Keep established positions and text frames when their visible text fits.
    if (labels.every((label) => label.width <= 60) && positions[0] >= 30 &&
        positions.at(-1) <= chartWidth - 30) {
      return labels.map((label) => ({ index: label.index, x: positions[label.index] - 30, width: 60 }));
    }
    return labels;
  }
  if (!hasSideList || !inside) {
    throw new Error("Chart width leaves insufficient room for all line-axis category labels. Use a wider chart or an editable side list.");
  }
  // The data list still displays each category and value in order.
  const intervals = labels.length - 1;
  for (let step = 2; step <= intervals; step++) {
    if (intervals % step !== 0) continue;
    const chosen = labels.filter((_, index) => index % step === 0);
    if (fits(chosen)) return chosen;
  }
  return labels.slice(0, 1);
}

export function buildChartPlan(args) {
  if (!["column_clustered", "bar_clustered", "line", "scatter"].includes(args.chart_type)) {
    throw new Error("Unsupported chart_type.");
  }
  if (!Number.isFinite(args.width) || !Number.isFinite(args.height)) {
    throw new Error("Chart width and height must be finite numbers.");
  }
  if (!Array.isArray(args.categories) || !args.categories.length ||
      !Array.isArray(args.series) || !args.series.length) {
    throw new Error("Chart needs at least one category and one data series.");
  }
  const categories = args.categories.map((value) => String(value));
  const series = args.series;
  for (const item of series) {
    if (!Array.isArray(item.values) || item.values.length !== categories.length) {
      throw new Error(`Chart series '${item.name}' must supply ${categories.length} values.`);
    }
    if (item.values.some((value) => !Number.isFinite(value))) {
      throw new Error(`Chart series '${item.name}' must use finite numbers, with no missing values.`);
    }
  }
  const dataLabels = args.data_labels ?? "none";
  if (!["none", "side_list"].includes(dataLabels)) throw new Error("data_labels must be 'none' or 'side_list'.");
  const suffix = args.data_label_suffix ?? "";
  if (typeof suffix !== "string" || [...suffix].length > 8) throw new Error("data_label_suffix must be a string of at most 8 characters.");
  const sourceLabels = args.data_label_values;
  if (sourceLabels !== undefined) {
    if (dataLabels !== "side_list" || !Array.isArray(sourceLabels) || sourceLabels.length !== categories.length) {
      throw new Error("data_label_values requires side_list with one decimal string per category.");
    }
    for (const [index, label] of sourceLabels.entries()) {
      if (readChartNumber(label) !== series[0]?.values[index]) {
        throw new Error(`data_label_values[${index}] must be a decimal string equal to the plotted value, without a unit suffix.`);
      }
    }
  }
  if (dataLabels === "side_list") {
    if (args.chart_type !== "line" || series.length !== 1 || args.show_legend !== false) {
      throw new Error("side_list requires a single-series line chart and show_legend=false.");
    }
    if (args.width < 480 || args.height < 100 || categories.length * 22 > args.height - 56) {
      throw new Error("side_list needs width >= 480 and at least 22 units per category below the header; enlarge the chart or use fewer categories.");
    }
  }
  const palette = args.palette?.length ? args.palette : ["#4E79A7", "#E15759", "#59A14F", "#F28E2B", "#B07AA1", "#76B7B2", "#EDC948"];
  const horizontal = args.chart_type === "bar_clustered";
  const axisTitleLeft = horizontal ? args.category_axis_title : args.value_axis_title;
  const leftLabelX = axisTitleLeft ? 26 : 0;
  const titleHeight = args.title ? 32 : 8;
  const legendWidth = args.show_legend === false ? 10 : Math.min(140, Math.max(90, args.width * 0.2));
  const sideListX = args.width - 170;
  const labelRight = dataLabels === "side_list" ? sideListX - 6 : args.width;
  const rightMargin = Math.max(legendWidth, horizontal ? 27 : 0) + (dataLabels === "side_list" ? 180 : 0);
  const margins = { left: 62 + leftLabelX, right: rightMargin, top: titleHeight + 12, bottom: 58 };
  if (args.chart_type === "line") {
    const spareWidth = Math.max(0, args.width - margins.left - margins.right - 80);
    const extraLeft = Math.min(spareWidth, Math.max(0, (approximateTextWidth(categories[0]) + 6) / 2 - margins.left));
    const labelOverhang = (approximateTextWidth(categories.at(-1)) + 6) / 2;
    const extraRight = Math.min(spareWidth - extraLeft, Math.max(0, args.width - labelRight + labelOverhang - margins.right));
    margins.left += extraLeft;
    margins.right += extraRight;
  }
  const plot = { x: margins.left, y: margins.top, width: args.width - margins.left - margins.right, height: args.height - margins.top - margins.bottom };
  if (plot.width < 80 || plot.height < 60) {
    throw new Error("Chart width or height leaves insufficient room for the plot and its labels.");
  }
  const values = series.flatMap((item) => item.values);
  let minimum = Math.min(0, ...values);
  let maximum = Math.max(0, ...values);
  if (minimum === maximum) maximum = minimum + 1;
  const range = maximum - minimum;
  if (!Number.isFinite(range)) throw new Error("Chart value range is too large to plot.");
  const yFor = (value) => plot.y + ((maximum - value) / range) * plot.height;
  const xValue = (value) => plot.x + ((value - minimum) / range) * plot.width;
  const xFor = (value, minX, maxX) => plot.x + ((value - minX) / (maxX - minX || 1)) * plot.width;
  const vertices = [];
  const edges = [];
  const textStyle = "text;strokeColor=none;fillColor=none;whiteSpace=wrap;html=1;align=center;verticalAlign=middle;fontColor=#1F2937;fontSize=11;";
  const addVertex = (id, label, x, y, width, height, style) => vertices.push({ id, label, x, y, width, height, style });
  const addLineRect = (id, x, y, width, height, color = "#D1D5DB") => addVertex(id, "", x, y, Math.max(0.8, width), Math.max(0.8, height), `rounded=0;fillColor=${color};strokeColor=none;`);

  if (dataLabels === "side_list") {
    addVertex(`${args.id}-data-heading`, "数据", sideListX, titleHeight, 160, 22, `${textStyle}html=0;align=left;fontStyle=1;`);
    categories.forEach((category, index) => {
      const valueText = sourceLabels?.[index] ?? series[0].values[index];
      const label = `${category}: ${valueText}${suffix}`;
      // Conservative estimate prevents silently clipping long strings in this fixed-width list.
      const approximateWidth = approximateTextWidth(label);
      if (approximateWidth > 150) throw new Error(`side_list label ${index + 1} is too long for its fixed-width cell; abbreviate the category or use no data labels.`);
      addVertex(`${args.id}-data-${index + 1}`, label, sideListX, titleHeight + 22 + index * 22, 160, 22, `${textStyle}html=0;align=left;`);
    });
  }

  if (args.title) addVertex(`${args.id}-title`, args.title, 0, 0, args.width, titleHeight, `${textStyle}fontSize=16;fontStyle=1;`);
  const tickCount = horizontal ? Math.min(4, Math.max(1, Math.floor(plot.width / 60))) : 4;
  for (let tick = 0; tick <= tickCount; tick += 1) {
    const value = minimum + range * (tick / tickCount);
    const label = Number(value.toPrecision(4)).toString();
    const gridId = `${args.id}-grid-${tick}`;
    const labelId = `${args.id}-value-label-${tick}`;
    if (horizontal) {
      const x = xValue(value);
      const labelWidth = Math.min(52, plot.width / (tickCount + 1));
      addLineRect(gridId, x, plot.y, 1, plot.height);
      addVertex(labelId, label, x - labelWidth / 2, plot.y + plot.height + 7, labelWidth, 24, textStyle);
    } else {
      const y = yFor(value);
      addLineRect(gridId, plot.x, y, plot.width, 1, tick === 0 && minimum === 0 ? "#4B5563" : "#D1D5DB");
      addVertex(labelId, label, leftLabelX, y - 9, plot.x - leftLabelX - 8, 18, `${textStyle}align=right;`);
    }
  }
  addLineRect(`${args.id}-y-axis`, horizontal ? xValue(0) : plot.x, plot.y, 1.2, plot.height, "#374151");
  addLineRect(`${args.id}-x-axis`, plot.x, horizontal ? plot.y + plot.height : yFor(0), plot.width, 1.2, "#374151");

  if (args.chart_type === "column_clustered") {
    const clusterWidth = plot.width / categories.length;
    const barWidth = (clusterWidth * 0.72) / series.length;
    categories.forEach((category, categoryIndex) => {
      addVertex(`${args.id}-category-${categoryIndex + 1}`, category, plot.x + categoryIndex * clusterWidth, plot.y + plot.height + 7, clusterWidth, 28, textStyle);
      series.forEach((item, seriesIndex) => {
        const value = item.values[categoryIndex];
        if (value === 0) return;
        const base = yFor(0);
        const valueY = yFor(value);
        const x = plot.x + categoryIndex * clusterWidth + clusterWidth * 0.14 + seriesIndex * barWidth;
        addVertex(`${args.id}-s${seriesIndex + 1}-p${categoryIndex + 1}`, "", x, Math.min(base, valueY), barWidth * 0.9, Math.abs(base - valueY), `rounded=0;fillColor=${palette[seriesIndex % palette.length]};strokeColor=none;`);
      });
    });
  } else if (args.chart_type === "bar_clustered") {
    const clusterHeight = plot.height / categories.length;
    const barHeight = (clusterHeight * 0.72) / series.length;
    categories.forEach((category, categoryIndex) => {
      addVertex(`${args.id}-category-${categoryIndex + 1}`, category, leftLabelX, plot.y + categoryIndex * clusterHeight, plot.x - leftLabelX - 8, clusterHeight, `${textStyle}align=right;`);
      series.forEach((item, seriesIndex) => {
        const value = item.values[categoryIndex];
        if (value === 0) return;
        const base = xValue(0);
        const valueX = xValue(value);
        const y = plot.y + categoryIndex * clusterHeight + clusterHeight * 0.14 + seriesIndex * barHeight;
        addVertex(`${args.id}-s${seriesIndex + 1}-p${categoryIndex + 1}`, "", Math.min(base, valueX), y, Math.abs(base - valueX), barHeight * 0.9, `rounded=0;fillColor=${palette[seriesIndex % palette.length]};strokeColor=none;`);
      });
    });
  } else {
    const numericCategories = categories.map(Number);
    const scatter = args.chart_type === "scatter" && numericCategories.every(Number.isFinite);
    const minX = scatter ? Math.min(...numericCategories) : 0;
    const maxX = scatter ? Math.max(...numericCategories) : Math.max(1, categories.length - 1);
    const positions = categories.map((_, index) => scatter
      ? xFor(numericCategories[index], minX, maxX)
      : plot.x + (categories.length === 1 ? plot.width / 2 : (index / (categories.length - 1)) * plot.width));
    const categoryLabels = args.chart_type === "line"
      ? lineAxisLabels(categories, positions, args.width, labelRight, dataLabels === "side_list")
      : positions.map((position, index) => ({ index, x: position - 30, width: 60 }));
    categoryLabels.forEach(({ index, x, width }) => {
      addVertex(`${args.id}-category-${index + 1}`, categories[index], x, plot.y + plot.height + 7, width, 24, textStyle);
    });
    series.forEach((item, seriesIndex) => {
      item.values.forEach((value, categoryIndex) => {
        const pointX = positions[categoryIndex];
        const pointY = yFor(value);
        const pointId = `${args.id}-s${seriesIndex + 1}-p${categoryIndex + 1}`;
        addVertex(pointId, "", pointX - 4, pointY - 4, 8, 8, `ellipse;fillColor=${palette[seriesIndex % palette.length]};strokeColor=${palette[seriesIndex % palette.length]};`);
        if (args.chart_type === "line" && categoryIndex > 0) {
          edges.push({ id: `${args.id}-s${seriesIndex + 1}-line-${categoryIndex}`, source: `${args.id}-s${seriesIndex + 1}-p${categoryIndex}`, target: pointId, style: `edgeStyle=none;rounded=0;html=1;endArrow=none;startArrow=none;strokeWidth=2;strokeColor=${palette[seriesIndex % palette.length]};` });
        }
      });
    });
  }

  if (args.show_legend !== false) {
    series.forEach((item, seriesIndex) => {
      const y = plot.y + seriesIndex * 24;
      addVertex(`${args.id}-legend-swatch-${seriesIndex + 1}`, "", plot.x + plot.width + 18, y + 6, 12, 12, `rounded=0;fillColor=${palette[seriesIndex % palette.length]};strokeColor=${palette[seriesIndex % palette.length]};`);
      addVertex(`${args.id}-legend-label-${seriesIndex + 1}`, item.name, plot.x + plot.width + 34, y, legendWidth - 40, 24, `${textStyle}align=left;`);
    });
  }
  const axisTitleBottom = horizontal ? args.value_axis_title : args.category_axis_title;
  if (axisTitleBottom) {
    addVertex(`${args.id}-${horizontal ? "value" : "category"}-axis-title`, axisTitleBottom,
      plot.x, args.height - 24, plot.width, 20, `${textStyle}fontStyle=1;`);
  }
  if (axisTitleLeft) {
    addVertex(`${args.id}-${horizontal ? "category" : "value"}-axis-title`, axisTitleLeft,
      0, plot.y, 24, plot.height, `${textStyle}fontStyle=1;horizontal=0;`);
  }
  return { vertices, edges, plot, minimum, maximum };
}

export const browserChartPlanner = [approximateTextWidth, readChartNumber, lineAxisLabels, buildChartPlan]
  .map((fn) => fn.toString()).join("\n");
