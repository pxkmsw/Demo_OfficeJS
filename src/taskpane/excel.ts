/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global console, document, Excel, Office, OfficeExtension */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = runTransform;
  }
});

const DATA_START_ROW = 8;
const DATA_END_ROW = 39;
const ROW_COUNT = DATA_END_ROW - DATA_START_ROW + 1;
const HEALTH_THRESHOLDS = {
  strong: 0.35,
  moderate: 0.2,
};

function buildRowFormulas(startRow, count, formulaTemplate) {
  const formulas = [];
  for (let i = 0; i < count; i++) formulas.push([formulaTemplate(startRow + i, i)]);
  return formulas;
}

async function runTransform() {
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      const rawDataTable = sheets.getItem("Raw Data");
      const dashboardTable = sheets.getItem("Dashboard");

      rawDataTable.load("name");
      dashboardTable.load("name");
      await ctx.sync();

      // 1. Revenue calculations
      const revenueFormulas = buildRowFormulas(
        DATA_START_ROW,
        ROW_COUNT,
        (row) =>
          `=SUMIFS('Raw Data'!$E$2:$E$187,'Raw Data'!$D$2:$D$187,$A${row},'Raw Data'!$B$2:$B$187,VALUE(LEFT($B${row},4)),'Raw Data'!$C$2:$C$187,RIGHT($B${row},2))`
      );

      const revenueRange = dashboardTable.getRange(`C${DATA_START_ROW}:C${DATA_END_ROW}`);
      revenueRange.formulas = revenueFormulas;
      revenueRange.numberFormat = [["$#,##0"]];

      await ctx.sync();

      // 2. Weighted margin calculations
      const marginFormulas = buildRowFormulas(
        DATA_START_ROW,
        ROW_COUNT,
        (row) =>
          `=SUMPRODUCT(('Raw Data'!$D$2:$D$187=$A${row})*('Raw Data'!$B$2:$B$187=VALUE(LEFT($B${row},4)))*('Raw Data'!$C$2:$C$187=RIGHT($B${row},2))*'Raw Data'!$G$2:$G$187)/C${row}`
      );

      const marginRange = dashboardTable.getRange(`D${DATA_START_ROW}:D${DATA_END_ROW}`);
      marginRange.formulas = marginFormulas;
      marginRange.numberFormat = [["0.0%"]];

      await ctx.sync();

      // 3. Rolling 3-Mo Trend calculations
      const trendFormulas = buildRowFormulas(DATA_START_ROW, ROW_COUNT, (row) => {
        const prevRow = row - 1;
        return `=IF(AND(LEFT($B${row},4)="2023",RIGHT($B${row},2)="Q1"),"N/A",D${row}-D${prevRow})`;
      });

      const trendRange = dashboardTable.getRange(`E${DATA_START_ROW}:E${DATA_END_ROW}`);
      trendRange.formulas = trendFormulas;
      trendRange.numberFormat = [["0.0%"]];

      await ctx.sync();

      // 4. YoY Margin Delta calculations
      const yoyFormulas = buildRowFormulas(
        DATA_START_ROW,
        ROW_COUNT,
        (row) =>
          `=IF(LEFT($B${row},4)="2023","N/A",D${row}-INDEX($D$8:$D$39,MATCH($A${row}&LEFT($B${row},4)-1&RIGHT($B${row},2),$A$8:$A$39&LEFT($B$8:$B$39,4)&RIGHT($B$8:$B$39,2),0)))`
      );

      const yoyRange = dashboardTable.getRange(`F${DATA_START_ROW}:F${DATA_END_ROW}`);
      yoyRange.formulas = yoyFormulas;
      yoyRange.numberFormat = [["0.0%"]];

      await ctx.sync();

      // 5. Margin Health calculations
      const healthFormulas = buildRowFormulas(
        DATA_START_ROW,
        ROW_COUNT,
        (row) =>
          `=IF(D${row}>${HEALTH_THRESHOLDS.strong},"Strong",IF(D${row}>=${HEALTH_THRESHOLDS.moderate},"Moderate","At Risk"))`
      );

      const healthRange = dashboardTable.getRange(`G${DATA_START_ROW}:G${DATA_END_ROW}`);
      healthRange.formulas = healthFormulas;

      await ctx.sync();

      // 6. Apply conditional formatting
      healthRange.conditionalFormats.clearAll();

      const formats = [
        { value: "Strong", colors: { bg: "#C6EFCE", text: "#006100" } },
        { value: "Moderate", colors: { bg: "#FFEB9C", text: "#9C6500" } },
        { value: "At Risk", colors: { bg: "#FFC7CE", text: "#9C0006" } },
      ];

      formats.forEach(({ value, colors }) => {
        const fmt = healthRange.conditionalFormats.add(Excel.ConditionalFormatType.cellValue);
        fmt.cellValue.format.fill.color = colors.bg;
        fmt.cellValue.format.font.color = colors.text;
        fmt.cellValue.rule = { formula1: `"${value}"`, operator: "EqualTo" };
      });

      await ctx.sync();

      // 7. Generating a chart
      // 7.1 Chart data setup
      dashboardTable.getRange("A42").values = [["Chart Data"]];
      dashboardTable.getRange("A43:F43").values = [
        ["Quarter", "Widget Pro", "Widget Standard", "Service Package", "Accessory Kit", "Total Revenue"],
      ];

      const quarters = ["Q1", "Q2", "Q3", "Q4"];
      const years = [2023, 2024];
      const quarterLabels = years.flatMap((year) => quarters.map((q) => [`${year} ${q}`]));
      dashboardTable.getRange("A44:A51").values = quarterLabels;

      await ctx.sync();

      // 7.2 Product margin formulas for chart
      const products = [
        { name: "Widget Pro", col: "B" },
        { name: "Widget Standard", col: "C" },
        { name: "Service Package", col: "D" },
        { name: "Accessory Kit", col: "E" },
      ];

      products.forEach(({ name, col }) => {
        const formulas = buildRowFormulas(
          44,
          8,
          (row) => `=SUMPRODUCT(($A$8:$A$39="${name}")*($B$8:$B$39=$A${row})*($D$8:$D$39))`
        );
        dashboardTable.getRange(`${col}44:${col}51`).formulas = formulas;
      });

      await ctx.sync();

      // 7.3 Total revenue for line chart
      const totalRevFormulas = buildRowFormulas(44, 8, (row) => `=SUMIF($B$8:$B$39,$A${row},$C$8:$C$39)`);
      dashboardTable.getRange("F44:F51").formulas = totalRevFormulas;

      // 7.4 Format chart data cells
      dashboardTable.getRange("B44:E51").numberFormat = [["0.0%"]];
      dashboardTable.getRange("F44:F51").numberFormat = [["$#,##0"]];

      await ctx.sync();

      // 7.5 Build the combo chart
      const chartData = dashboardTable.getRange("A43:F51");
      const chart = dashboardTable.charts.add(Excel.ChartType.columnClustered, chartData, Excel.ChartSeriesBy.columns);

      chart.title.text = "Quarterly Margin Trends by Product";
      chart.legend.position = Excel.ChartLegendPosition.bottom;
      chart.setPosition("A53", "F75");

      await ctx.sync();

      // 7.6 Configure the Total Revenue series as a line on secondary axis
      chart.series.load("items");
      await ctx.sync();

      const allSeries = chart.series.items;
      for (let s of allSeries) {
        s.load("name");
      }
      await ctx.sync();

      const revenueSeries = allSeries.find((s) => s.name === "Total Revenue");
      if (revenueSeries) {
        revenueSeries.axisGroup = Excel.ChartAxisGroup.secondary;
        revenueSeries.chartType = Excel.ChartType.line;
        await ctx.sync();
      }

      // 7.7 Set axis labels
      chart.axes.categoryAxis.title.text = "Quarter";
      chart.axes.valueAxis.title.text = "Profit Margin";

      await ctx.sync();

      const statusEl = document.getElementById("status-message");
      if (statusEl) statusEl.style.color = "#006100";
    });
  } catch (err) {
    const statusEl = document.getElementById("status-message");
    if (statusEl) {
      statusEl.textContent = `Error: ${err.message}`;
      statusEl.style.color = "#9C0006";
    }

    if (err instanceof OfficeExtension.Error) {
      console.error("Debug info:", err.debugInfo);
    }
    throw err;
  }
}

export { runTransform as transformExcelDashboard };
