import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { cleanColumnName, parseSpreadsheetBuffer } from './analyzer';
import { buildNativeExcelDashboard, buildRawSampleXlsx, colIndexToLetter } from './excelBuilder';
import { runAnalysisPipeline } from './inference';
import { generateSalesSampleDataset, generateSaasMetricsSampleDataset } from './sampleData';

test('cleanColumnName normalizes snake_case, camelCase, and acronyms cleanly', () => {
  assert.equal(cleanColumnName('revenue_usd', 0), 'Revenue USD');
  assert.equal(cleanColumnName('discount_pct', 1), 'Discount (%)');
  assert.equal(cleanColumnName('orderDate', 2), 'Order Date');
  assert.equal(cleanColumnName('   ', 3), 'Column 4');
});

test('colIndexToLetter maps Excel column coordinates accurately', () => {
  assert.equal(colIndexToLetter(1), 'A');
  assert.equal(colIndexToLetter(19), 'S');
  assert.equal(colIndexToLetter(26), 'Z');
  assert.equal(colIndexToLetter(27), 'AA');
});

test('analyzer classifies Numeric, Categorical, Datetime, and Identifier roles accurately', () => {
  const raw = generateSalesSampleDataset();
  const analyzed = runAnalysisPipeline(raw);

  const byName = new Map(analyzed.columns.map((c) => [c.cleanName, c]));
  assert.equal(byName.get('Order ID')?.role, 'identifier');
  assert.equal(byName.get('Order Date')?.role, 'datetime');
  assert.equal(byName.get('Region')?.role, 'categorical');
  assert.equal(byName.get('Product Name')?.role, 'categorical');
  assert.equal(byName.get('Revenue USD')?.role, 'numeric');
  assert.equal(byName.get('Revenue USD')?.numberFormat, 'currency');
  assert.equal(byName.get('Discount (%)')?.numberFormat, 'percent');
});

test('analyzer generates 4 to 6 KPIs and inference selects Line, Column, Doughnut, and Top 10 + Others Bar charts', () => {
  const raw = generateSalesSampleDataset();
  const analyzed = runAnalysisPipeline(raw);

  assert.ok(analyzed.kpis.length >= 4 && analyzed.kpis.length <= 6, `Expected 4-6 KPIs, got ${analyzed.kpis.length}`);
  assert.equal(analyzed.charts.length, 4, 'Expected 4 charts in 2x2 grid');

  const kinds = analyzed.charts.map((c) => c.kind);
  assert.ok(kinds.includes('line'), 'Expected a native Line chart for time-series');
  assert.ok(kinds.includes('column'), 'Expected a native Column chart for low-cardinality category');
  assert.ok(kinds.includes('doughnut'), 'Expected a native Doughnut chart for distribution share');
  assert.ok(kinds.includes('bar'), 'Expected a native Bar chart for high-cardinality Top 10 + Others');

  const topNChart = analyzed.charts.find((c) => c.isTopNAggregated);
  assert.ok(topNChart, 'Expected high-cardinality Product Name to be Top-10 + Others aggregated');
  assert.equal(topNChart.data.length, 11, 'Top 10 + Others should have exactly 11 entries');
  assert.equal(topNChart.data[10].label, 'Others');
});

test('role overrides immediately recompute KPIs and chart inference', () => {
  const raw = generateSaasMetricsSampleDataset();
  const base = runAnalysisPipeline(raw);
  const overridden = runAnalysisPipeline(raw, { 'Plan Tier': 'identifier' });

  assert.equal(overridden.columns.find((c) => c.cleanName === 'Plan Tier')?.role, 'identifier');
  assert.ok(
    !overridden.charts.some((c) => c.dimensionColumn === 'Plan Tier'),
    'Overridden identifier column must be excluded from inferred charts'
  );
  assert.ok(base.charts.some((c) => c.dimensionColumn === 'Plan Tier'));
});

test('buildRawSampleXlsx round-trips cleanly through parseSpreadsheetBuffer', () => {
  const raw = generateSalesSampleDataset();
  const rawBuf = buildRawSampleXlsx(raw);
  const parsed = parseSpreadsheetBuffer(rawBuf, 'roundtrip_sales.xlsx');

  assert.equal(parsed.rows.length, raw.rows.length);
  assert.equal(parsed.headers.length, raw.headers.length);
});

test('buildNativeExcelDashboard produces valid OOXML .xlsx with 3 sheets, native charts, formulas, table, and conditional formatting', async () => {
  const raw = generateSalesSampleDataset();
  const analyzed = runAnalysisPipeline(raw);
  const xlsxBytes = await buildNativeExcelDashboard(analyzed, 'executive-navy');

  assert.ok(xlsxBytes.byteLength > 5000, 'Generated .xlsx should be a non-trivial archive');

  // 1. Inspect OOXML ZIP internals
  const zip = await JSZip.loadAsync(xlsxBytes);
  assert.ok(zip.file('[Content_Types].xml'));
  assert.ok(zip.file('xl/workbook.xml'));
  assert.ok(zip.file('xl/worksheets/sheet1.xml'));
  assert.ok(zip.file('xl/worksheets/sheet2.xml'));
  assert.ok(zip.file('xl/worksheets/sheet3.xml'));
  assert.ok(zip.file('xl/tables/table1.xml'));
  assert.ok(zip.file('xl/drawings/drawing1.xml'));
  assert.ok(zip.file('xl/charts/chart1.xml'));
  assert.ok(zip.file('xl/charts/chart2.xml'));
  assert.ok(zip.file('xl/charts/chart3.xml'));
  assert.ok(zip.file('xl/charts/chart4.xml'));

  const sheet1Xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  assert.ok(sheet1Xml.includes('showGridLines="0"'), 'Executive_Dashboard must hide gridlines');
  assert.ok(sheet1Xml.includes('SUM(Cleaned_Data!'), 'Executive_Dashboard KPIs must contain live SUM formulas');
  assert.ok(sheet1Xml.includes('<drawing r:id="rId1"/>'), 'Executive_Dashboard must link drawing1.xml');

  const sheet3Xml = await zip.file('xl/worksheets/sheet3.xml')!.async('string');
  assert.ok(sheet3Xml.includes('state="frozen"'), 'Cleaned_Data must freeze header row');
  assert.ok(sheet3Xml.includes('type="colorScale"'), 'Cleaned_Data must include color-scale conditional formatting');

  const chart1Xml = await zip.file('xl/charts/chart1.xml')!.async('string');
  assert.ok(chart1Xml.includes('Aggregated_Summary!'), 'Native chart XML must reference Aggregated_Summary sheet');
  assert.ok(chart1Xml.includes('<c:lineChart>'), 'Chart 1 should be a native OOXML lineChart');

  const chart3Xml = await zip.file('xl/charts/chart3.xml')!.async('string');
  assert.ok(chart3Xml.includes('<c:doughnutChart>'), 'Chart 3 should be a native OOXML doughnutChart');

  // 2. Verify SheetJS reads the generated workbook cleanly
  const wb = XLSX.read(xlsxBytes, { type: 'array' });
  assert.deepEqual(wb.SheetNames, ['Executive_Dashboard', 'Aggregated_Summary', 'Cleaned_Data']);
  const cleanedRowsBack = XLSX.utils.sheet_to_json(wb.Sheets['Cleaned_Data']);
  assert.equal(cleanedRowsBack.length, raw.rows.length);
});

test('buildNativeExcelDashboard applies AMOLED Black dark styling when amoled-black theme is selected', async () => {
  const raw = generateSalesSampleDataset();
  const analyzed = runAnalysisPipeline(raw);
  const xlsxBytes = await buildNativeExcelDashboard(analyzed, 'amoled-black');

  const zip = await JSZip.loadAsync(xlsxBytes);
  const stylesXml = await zip.file('xl/styles.xml')!.async('string');
  const chart1Xml = await zip.file('xl/charts/chart1.xml')!.async('string');

  assert.ok(stylesXml.includes('rgb="FF000000"'), 'AMOLED styles must use pure black #000000');
  assert.ok(stylesXml.includes('rgb="FF0A0A0A"'), 'AMOLED styles must use #0A0A0A card fills');
  assert.ok(chart1Xml.includes('val="0A0A0A"'), 'AMOLED native chart area must use dark #0A0A0A background');
});
