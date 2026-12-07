import {
  formatMetricValue,
  generateKpiCards,
  profileAndCleanTable,
  selectPrimaryMetricColumns,
} from './analyzer';
import type {
  AggregatedRow,
  AnalyzedDataset,
  ChartSpec,
  CleanedRow,
  ColumnProfile,
  ColumnRole,
  KeyInsight,
  RawTableInput,
} from './types';

function aggregateTimeSeries(
  rows: CleanedRow[],
  dateCol: string,
  metricCol: string
): AggregatedRow[] {
  const uniqueDates = new Set<string>();
  for (const row of rows) {
    const d = row[dateCol];
    if (typeof d === 'string' && d.length >= 7) uniqueDates.add(d);
  }
  // If >24 distinct dates, roll up cleanly to YYYY-MM monthly buckets so trend lines stay readable
  const groupByMonth = uniqueDates.size > 24;
  const buckets = new Map<string, number>();

  for (const row of rows) {
    const rawDate = row[dateCol];
    const val = row[metricCol];
    if (typeof rawDate !== 'string' || typeof val !== 'number') continue;
    const key = groupByMonth && rawDate.length >= 7 ? rawDate.slice(0, 7) : rawDate;
    buckets.set(key, (buckets.get(key) ?? 0) + val);
  }

  return Array.from(buckets.entries())
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([label, value]) => ({
      label,
      value: Number(value.toFixed(2)),
    }));
}

function aggregateByCategory(
  rows: CleanedRow[],
  catCol: string,
  metricCol: string | null,
  topN = 10
): { rows: AggregatedRow[]; isTopNAggregated: boolean } {
  const buckets = new Map<string, number>();
  for (const row of rows) {
    const rawCat = row[catCol];
    const label = rawCat === null || rawCat === undefined || String(rawCat).trim() === '' ? 'Unknown' : String(rawCat).trim();
    if (metricCol) {
      const val = row[metricCol];
      if (typeof val !== 'number') continue;
      buckets.set(label, (buckets.get(label) ?? 0) + val);
    } else {
      buckets.set(label, (buckets.get(label) ?? 0) + 1);
    }
  }

  const sorted = Array.from(buckets.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([label, value]) => ({ label, value: Number(value.toFixed(2)) }));

  const total = sorted.reduce((acc, item) => acc + Math.max(0, item.value), 0);

  if (sorted.length > topN) {
    const topSlice = sorted.slice(0, topN);
    const othersSum = sorted.slice(topN).reduce((acc, item) => acc + item.value, 0);
    const combined = [
      ...topSlice,
      { label: 'Others', value: Number(othersSum.toFixed(2)) },
    ];
    return {
      isTopNAggregated: true,
      rows: combined.map((item) => ({
        ...item,
        sharePct: total > 0 ? Number((item.value / total).toFixed(4)) : 0,
      })),
    };
  }

  return {
    isTopNAggregated: false,
    rows: sorted.map((item) => ({
      ...item,
      sharePct: total > 0 ? Number((item.value / total).toFixed(4)) : 0,
    })),
  };
}

/**
 * Automated Dashboard Chart Inference Engine:
 * - Time-Series + Numeric -> Native Excel Line Chart (Trend Analysis)
 * - Low-Cardinality Categorical (2-10 unique values) + Numeric -> Column Chart & Doughnut Chart
 * - High-Cardinality Categorical (>10 unique values) -> Top 10 + Others Horizontal Bar Chart
 */
export function inferDashboardCharts(
  columns: ColumnProfile[],
  cleanedRows: CleanedRow[]
): ChartSpec[] {
  const charts: ChartSpec[] = [];
  const rankedMetrics = selectPrimaryMetricColumns(columns);
  const primaryMetric = rankedMetrics[0] ?? null;
  const secondaryMetric = rankedMetrics[1] ?? null;
  const dateCol = columns.find((c) => c.role === 'datetime') ?? null;

  const categoricalCols = columns
    .filter((c) => c.role === 'categorical' && c.uniqueCount >= 2)
    .sort((a, b) => a.uniqueCount - b.uniqueCount);

  const lowCardCats = categoricalCols.filter((c) => c.uniqueCount >= 2 && c.uniqueCount <= 10);
  const highCardCats = categoricalCols.filter((c) => c.uniqueCount > 10);

  const usedCatNames = new Set<string>();
  const metricName = primaryMetric?.cleanName ?? 'Record Count';
  const metricFormat = primaryMetric?.numberFormat ?? 'integer';

  // 1. Time-Series + Numeric -> Line Chart
  if (dateCol && primaryMetric) {
    const series = aggregateTimeSeries(cleanedRows, dateCol.cleanName, primaryMetric.cleanName);
    if (series.length >= 2) {
      charts.push({
        id: 'chart-trend-line',
        title: `${primaryMetric.cleanName} Trend Over Time`,
        subtitle: `Grouped by ${dateCol.cleanName} (${series.length} periods)`,
        kind: 'line',
        dimensionColumn: dateCol.cleanName,
        metricColumn: primaryMetric.cleanName,
        metricFormat,
        aggregation: 'sum',
        isTopNAggregated: false,
        data: series,
        summaryTableTitle: `${primaryMetric.cleanName} by ${dateCol.cleanName}`,
      });
    }
  }

  // 2. Low-Cardinality Categorical + Numeric -> Column Chart
  const primaryLowCat = lowCardCats[0];
  if (primaryLowCat) {
    usedCatNames.add(primaryLowCat.cleanName);
    const agg = aggregateByCategory(
      cleanedRows,
      primaryLowCat.cleanName,
      primaryMetric?.cleanName ?? null,
      10
    );
    charts.push({
      id: 'chart-category-column',
      title: `${metricName} by ${primaryLowCat.cleanName}`,
      subtitle: `${agg.rows.length} segments ranked by total ${metricName.toLowerCase()}`,
      kind: 'column',
      dimensionColumn: primaryLowCat.cleanName,
      metricColumn: metricName,
      metricFormat,
      aggregation: primaryMetric ? 'sum' : 'count',
      isTopNAggregated: agg.isTopNAggregated,
      data: agg.rows,
      summaryTableTitle: `${metricName} by ${primaryLowCat.cleanName}`,
    });
  }

  // 3. Second Low-Cardinality Categorical (or first if only 1) -> Doughnut Chart (Distribution/Share)
  const doughnutCat = lowCardCats.find((c) => !usedCatNames.has(c.cleanName)) ?? primaryLowCat;
  if (doughnutCat && charts.length < 4) {
    usedCatNames.add(doughnutCat.cleanName);
    const chosenMetric =
      doughnutCat === primaryLowCat && secondaryMetric && secondaryMetric.numberFormat !== 'percent'
        ? secondaryMetric
        : primaryMetric;
    const chosenMetricName = chosenMetric?.cleanName ?? 'Record Count';
    const chosenMetricFmt = chosenMetric?.numberFormat ?? 'integer';
    const agg = aggregateByCategory(
      cleanedRows,
      doughnutCat.cleanName,
      chosenMetric?.cleanName ?? null,
      8
    );
    charts.push({
      id: 'chart-share-doughnut',
      title: `${chosenMetricName} Share by ${doughnutCat.cleanName}`,
      subtitle: `Proportional distribution across ${agg.rows.length} segments`,
      kind: 'doughnut',
      dimensionColumn: doughnutCat.cleanName,
      metricColumn: chosenMetricName,
      metricFormat: chosenMetricFmt,
      aggregation: chosenMetric ? 'sum' : 'count',
      isTopNAggregated: agg.isTopNAggregated,
      data: agg.rows,
      summaryTableTitle: `${chosenMetricName} Share (${doughnutCat.cleanName})`,
    });
  }

  // 4. High-Cardinality Categorical (>10 unique) -> Top 10 + Others Horizontal Bar Chart
  const highCat = highCardCats[0];
  if (highCat && charts.length < 4) {
    usedCatNames.add(highCat.cleanName);
    const agg = aggregateByCategory(
      cleanedRows,
      highCat.cleanName,
      primaryMetric?.cleanName ?? null,
      10
    );
    charts.push({
      id: 'chart-top10-bar',
      title: `Top 10 ${highCat.cleanName} by ${metricName}`,
      subtitle: agg.isTopNAggregated
        ? `Auto-grouped ${highCat.uniqueCount} items into Top 10 + Others`
        : `Ranked breakdown across ${highCat.uniqueCount} items`,
      kind: 'bar',
      dimensionColumn: highCat.cleanName,
      metricColumn: metricName,
      metricFormat,
      aggregation: primaryMetric ? 'sum' : 'count',
      isTopNAggregated: agg.isTopNAggregated,
      topNLimit: 10,
      data: agg.rows,
      summaryTableTitle: `Top 10 ${highCat.cleanName} + Others`,
    });
  }

  // Fill remaining slots up to 4 charts if additional low-card categoricals or secondary metrics exist
  if (charts.length < 4) {
    const remainingCat = lowCardCats.find((c) => !usedCatNames.has(c.cleanName));
    if (remainingCat) {
      const agg = aggregateByCategory(
        cleanedRows,
        remainingCat.cleanName,
        (secondaryMetric && secondaryMetric.numberFormat !== 'percent' ? secondaryMetric : primaryMetric)?.cleanName ?? null,
        10
      );
      const mCol = secondaryMetric && secondaryMetric.numberFormat !== 'percent' ? secondaryMetric : primaryMetric;
      charts.push({
        id: 'chart-secondary-bar',
        title: `${mCol?.cleanName ?? 'Records'} by ${remainingCat.cleanName}`,
        subtitle: `Comparative performance across ${remainingCat.cleanName.toLowerCase()}`,
        kind: 'bar',
        dimensionColumn: remainingCat.cleanName,
        metricColumn: mCol?.cleanName ?? 'Record Count',
        metricFormat: mCol?.numberFormat ?? 'integer',
        aggregation: mCol ? 'sum' : 'count',
        isTopNAggregated: agg.isTopNAggregated,
        data: agg.rows,
        summaryTableTitle: `${mCol?.cleanName ?? 'Records'} by ${remainingCat.cleanName}`,
      });
    } else if (dateCol && secondaryMetric && secondaryMetric.numberFormat !== 'percent') {
      const series = aggregateTimeSeries(cleanedRows, dateCol.cleanName, secondaryMetric.cleanName);
      if (series.length >= 2) {
        charts.push({
          id: 'chart-secondary-trend',
          title: `${secondaryMetric.cleanName} Trend Over Time`,
          subtitle: `Secondary metric trajectory across ${series.length} periods`,
          kind: 'line',
          dimensionColumn: dateCol.cleanName,
          metricColumn: secondaryMetric.cleanName,
          metricFormat: secondaryMetric.numberFormat ?? 'decimal',
          aggregation: 'sum',
          isTopNAggregated: false,
          data: series,
          summaryTableTitle: `${secondaryMetric.cleanName} by ${dateCol.cleanName}`,
        });
      }
    }
  }

  return charts.slice(0, 4);
}

/**
 * Generate concise, data-grounded Executive Key Insights for both the Web UI and Excel Sheet 1.
 */
export function generateKeyInsights(
  columns: ColumnProfile[],
  charts: ChartSpec[],
  completenessPct: number,
  totalMissingCells: number
): KeyInsight[] {
  const insights: KeyInsight[] = [];

  const lineChart = charts.find((c) => c.kind === 'line');
  if (lineChart && lineChart.data.length >= 2) {
    const first = lineChart.data[0];
    const last = lineChart.data[lineChart.data.length - 1];
    const peak = lineChart.data.reduce((best, cur) => (cur.value > best.value ? cur : best), lineChart.data[0]);
    const pctChange = first.value !== 0 ? ((last.value - first.value) / Math.abs(first.value)) * 100 : 0;
    const dir = pctChange >= 0 ? 'increased' : 'decreased';
    insights.push({
      id: 'insight-trend',
      category: 'Trend',
      headline: `${lineChart.metricColumn} ${dir} ${Math.abs(pctChange).toFixed(1)}% from ${first.label} to ${last.label}`,
      detail: `Peak period occurred in ${peak.label} at ${formatMetricValue(peak.value, lineChart.metricFormat, true)}.`,
    });
  }

  const columnChart = charts.find((c) => c.kind === 'column' || c.kind === 'doughnut');
  if (columnChart && columnChart.data.length >= 2) {
    const leader = columnChart.data[0];
    const shareStr = leader.sharePct !== undefined ? `${(leader.sharePct * 100).toFixed(1)}%` : '';
    insights.push({
      id: 'insight-concentration',
      category: 'Concentration',
      headline: `${leader.label} leads ${columnChart.dimensionColumn} with ${shareStr} share`,
      detail: `Generated ${formatMetricValue(leader.value, columnChart.metricFormat, true)} in total ${columnChart.metricColumn.toLowerCase()}.`,
    });
  }

  const topNChart = charts.find((c) => c.isTopNAggregated);
  if (topNChart && topNChart.data.length >= 2) {
    const othersItem = topNChart.data.find((d) => d.label === 'Others');
    const top10Share = othersItem && othersItem.sharePct !== undefined ? (1 - othersItem.sharePct) * 100 : 100;
    insights.push({
      id: 'insight-topn',
      category: 'Outlier',
      headline: `Top 10 ${topNChart.dimensionColumn} account for ${top10Share.toFixed(1)}% of ${topNChart.metricColumn}`,
      detail: `Leading item "${topNChart.data[0].label}" contributes ${formatMetricValue(topNChart.data[0].value, topNChart.metricFormat, true)}.`,
    });
  }

  const idCount = columns.filter((c) => c.role === 'identifier').length;
  insights.push({
    id: 'insight-quality',
    category: 'Quality',
    headline: `Dataset completeness is ${completenessPct}% (${totalMissingCells} missing values handled)`,
    detail: `Classified ${columns.filter((c) => c.role === 'numeric').length} metrics, ${columns.filter((c) => c.role === 'categorical').length} dimensions, and excluded ${idCount} identifier column${idCount === 1 ? '' : 's'} from charts.`,
  });

  return insights.slice(0, 4);
}

/**
 * Full end-to-end deterministic analysis pipeline.
 */
export function runAnalysisPipeline(
  input: RawTableInput,
  roleOverrides: Record<string, ColumnRole> = {}
): AnalyzedDataset {
  const { columns, cleanedRows, totalMissingCells, completenessPct } = profileAndCleanTable(
    input,
    roleOverrides
  );
  const { kpis, primaryMetric, primaryDate } = generateKpiCards(columns, cleanedRows);
  const charts = inferDashboardCharts(columns, cleanedRows);
  const insights = generateKeyInsights(columns, charts, completenessPct, totalMissingCells);

  return {
    fileName: input.fileName,
    sheetName: input.sheetName ?? 'Data',
    rowCount: cleanedRows.length,
    columnCount: columns.length,
    totalMissingCells,
    completenessPct,
    columns,
    cleanedRows,
    kpis,
    charts,
    insights,
    primaryMetricColumn: primaryMetric?.cleanName ?? null,
    primaryDateColumn: primaryDate?.cleanName ?? null,
  };
}
