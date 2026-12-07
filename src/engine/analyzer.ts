import * as XLSX from 'xlsx';
import type {
  CleanedCell,
  CleanedRow,
  ColumnProfile,
  ColumnRole,
  KpiCardSpec,
  NumberFormatKind,
  RawTableInput,
} from './types';

const ID_NAME_REGEX = /(^id$|_id$|\bid\b|uuid|guid|sku|code$|order.?no|invoice.?no|ref.?no|account.?no|tracking|transaction.?id|shipment.?id|subscription.?id)/i;
const DATE_NAME_REGEX = /(date|time|timestamp|month|year|day|created|updated|period|quarter|dispatch|billing)/i;
const CURRENCY_NAME_REGEX = /(revenue|sales|profit|cost|price|amount|mrr|arr|spend|budget|margin|income|usd|eur|gbp|total.?val|freight)/i;
const PERCENT_NAME_REGEX = /(pct|percent|rate|ratio|margin.?%|discount|retention|on.?time|conversion|share|growth|yield)/i;
const METRIC_PRIORITY_REGEX = /(revenue|sales|mrr|arr|profit|amount|freight.?cost|cost|total|value|units|seats|weight|volume)/i;

/**
 * Normalize raw spreadsheet header names into clean, human-readable Title Case labels
 * while guaranteeing uniqueness across all columns.
 */
export function cleanColumnName(raw: string, fallbackIndex: number): string {
  const trimmed = String(raw ?? '').trim();
  if (!trimmed) {
    return `Column ${fallbackIndex + 1}`;
  }
  // Replace underscores, hyphens, dots, and camelCase boundaries with spaces
  const spaced = trimmed
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/[_\-.]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const acronyms = new Set(['id', 'usd', 'eur', 'gbp', 'mrr', 'arr', 'nrr', 'kpi', 'sku', 'sla', 'roi', 'pct', 'kg', 'ytd', 'qoq', 'mom']);

  return spaced
    .split(' ')
    .map((word) => {
      const lower = word.toLowerCase();
      if (lower === 'pct') return '%';
      if (acronyms.has(lower)) return lower.toUpperCase();
      return lower.charAt(0).toUpperCase() + lower.slice(1);
    })
    .join(' ')
    .replace(/\s+%/g, ' (%)');
}

export function deduplicateColumnNames(rawHeaders: string[]): Array<{ original: string; clean: string }> {
  const seen = new Map<string, number>();
  return rawHeaders.map((original, idx) => {
    const base = cleanColumnName(original, idx);
    const count = seen.get(base) ?? 0;
    seen.set(base, count + 1);
    return {
      original,
      clean: count === 0 ? base : `${base} (${count + 1})`,
    };
  });
}

function isMissingValue(value: unknown): boolean {
  if (value === null || value === undefined) return true;
  if (typeof value === 'number') return Number.isNaN(value) || !Number.isFinite(value);
  if (typeof value === 'string') {
    const trimmed = value.trim().toLowerCase();
    return trimmed === '' || trimmed === 'null' || trimmed === 'nan' || trimmed === 'n/a' || trimmed === 'na' || trimmed === '-';
  }
  return false;
}

/**
 * Parse numeric values including currency symbols ("$1,234.50"), accounting negatives, and percentages ("12.5%").
 */
export function parseNumericValue(value: unknown): { value: number; wasPercentString: boolean; wasCurrencyString: boolean } | null {
  if (typeof value === 'number') {
    if (Number.isNaN(value) || !Number.isFinite(value)) return null;
    return { value, wasPercentString: false, wasCurrencyString: false };
  }
  if (typeof value !== 'string') return null;
  const trimmed = value.trim();
  if (!trimmed) return null;

  const wasCurrencyString = /^[$€£¥]/.test(trimmed) || /[$€£¥]$/.test(trimmed);
  const wasPercentString = trimmed.endsWith('%');
  const isParenNegative = /^\(.*\)$/.test(trimmed);

  const cleaned = trimmed
    .replace(/[(),$€£¥%\s]/g, '')
    .replace(/,/g, '');

  if (!/^[+-]?(\d+(\.\d+)?|\.\d+)([eE][+-]?\d+)?$/.test(cleaned)) {
    return null;
  }

  let parsed = Number(cleaned);
  if (Number.isNaN(parsed) || !Number.isFinite(parsed)) return null;
  if (isParenNegative && parsed > 0) parsed = -parsed;
  if (wasPercentString) parsed = parsed / 100;

  return { value: parsed, wasPercentString, wasCurrencyString };
}

/**
 * Convert Excel serial numbers, Date objects, or ISO/common date strings into YYYY-MM-DD strings.
 */
export function parseDateToIso(value: unknown, hintIsDateColumn = false): string | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === 'number') {
    // Only interpret raw Excel serial date numbers (approx 1970..2099: 25569..73050) when column hints date
    if (hintIsDateColumn && value >= 25569 && value <= 73050) {
      const utcMs = Math.round((value - 25569) * 86400 * 1000);
      const d = new Date(utcMs);
      if (!Number.isNaN(d.getTime())) {
        return d.toISOString().slice(0, 10);
      }
    }
    return null;
  }
  if (typeof value !== 'string') return null;
  const trimmed = value.trim();
  if (trimmed.length < 6 || trimmed.length > 32) return null;

  // ISO YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = trimmed.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // MM/DD/YYYY or M/D/YYYY
  const usMatch = trimmed.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (usMatch) {
    const m = Number(usMatch[1]);
    const d = Number(usMatch[2]);
    const y = Number(usMatch[3]);
    if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // Month name strings like "Jan 15, 2025" or "2025-Jan-15"
  if (/[a-zA-Z]{3}/.test(trimmed)) {
    const parsed = Date.parse(trimmed);
    if (!Number.isNaN(parsed)) {
      const dt = new Date(parsed);
      const y = dt.getUTCFullYear();
      if (y >= 1900 && y <= 2100) {
        return dt.toISOString().slice(0, 10);
      }
    }
  }

  return null;
}

export function formatMetricValue(value: number, formatKind: NumberFormatKind, compact = false): string {
  if (!Number.isFinite(value)) return '0';
  if (formatKind === 'percent') {
    return `${(value * 100).toFixed(1)}%`;
  }
  if (formatKind === 'currency') {
    if (compact && Math.abs(value) >= 1_000_000) {
      return `$${(value / 1_000_000).toFixed(2)}M`;
    }
    if (compact && Math.abs(value) >= 10_000) {
      return `$${(value / 1_000).toFixed(1)}K`;
    }
    return new Intl.NumberFormat('en-US', {
      style: 'currency',
      currency: 'USD',
      maximumFractionDigits: Math.abs(value) >= 1000 ? 0 : 2,
    }).format(value);
  }
  if (formatKind === 'integer') {
    if (compact && Math.abs(value) >= 1_000_000) {
      return `${(value / 1_000_000).toFixed(2)}M`;
    }
    return new Intl.NumberFormat('en-US', { maximumFractionDigits: 0 }).format(Math.round(value));
  }
  if (compact && Math.abs(value) >= 1_000_000) {
    return `${(value / 1_000_000).toFixed(2)}M`;
  }
  return new Intl.NumberFormat('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 2,
  }).format(value);
}

/**
 * Parse an uploaded File / ArrayBuffer (`.xlsx`, `.xls`, or `.csv`) into a RawTableInput.
 */
export function parseSpreadsheetBuffer(buffer: ArrayBuffer | Uint8Array, fileName: string): RawTableInput {
  const workbook = XLSX.read(buffer, {
    type: 'array',
    cellDates: true,
    raw: true,
  });

  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('The uploaded file contains no readable worksheets.');
  }

  // Pick the first non-empty worksheet
  let chosenSheetName = workbook.SheetNames[0];
  let rows: Record<string, unknown>[] = [];
  let headers: string[] = [];

  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null });
    const nonEmptyMatrix = matrix.filter(
      (row) => Array.isArray(row) && row.some((cell) => !isMissingValue(cell))
    );
    if (nonEmptyMatrix.length >= 2) {
      chosenSheetName = name;
      const rawHeaderRow = nonEmptyMatrix[0] as unknown[];
      headers = rawHeaderRow.map((cell, idx) =>
        isMissingValue(cell) ? `Column_${idx + 1}` : String(cell).trim()
      );
      rows = nonEmptyMatrix.slice(1).map((dataRow) => {
        const obj: Record<string, unknown> = {};
        headers.forEach((h, idx) => {
          obj[h] = dataRow[idx] ?? null;
        });
        return obj;
      });
      break;
    }
  }

  if (rows.length === 0 || headers.length === 0) {
    throw new Error('No structured data rows were found. Ensure the first row contains column headers and at least one data row follows.');
  }

  return {
    fileName,
    sheetName: chosenSheetName,
    headers,
    rows,
  };
}

/**
 * Classify columns, clean values, and compute summary statistics.
 */
export function profileAndCleanTable(
  input: RawTableInput,
  roleOverrides: Record<string, ColumnRole> = {}
): {
  columns: ColumnProfile[];
  cleanedRows: CleanedRow[];
  totalMissingCells: number;
  completenessPct: number;
} {
  const mappedHeaders = deduplicateColumnNames(input.headers);
  const rowCount = input.rows.length;
  const totalCells = Math.max(1, rowCount * mappedHeaders.length);
  let totalMissingCells = 0;

  const detectedRoles: ColumnRole[] = [];
  const numberFormats: Array<NumberFormatKind | undefined> = [];
  const parsedValuesByCol: CleanedCell[][] = [];
  const colProfiles: ColumnProfile[] = [];

  for (let colIdx = 0; colIdx < mappedHeaders.length; colIdx++) {
    const { original, clean } = mappedHeaders[colIdx];
    const rawValues = input.rows.map((r) => r[original]);

    let missingCount = 0;
    let dateValidCount = 0;
    let numericValidCount = 0;
    let currencyStringHits = 0;
    let percentStringHits = 0;
    let integerHits = 0;

    const hintDateName = DATE_NAME_REGEX.test(original) || DATE_NAME_REGEX.test(clean);
    const hintIdName = ID_NAME_REGEX.test(original) || ID_NAME_REGEX.test(clean);

    const nonMissingValues: unknown[] = [];
    for (const val of rawValues) {
      if (isMissingValue(val)) {
        missingCount++;
        continue;
      }
      nonMissingValues.push(val);
      if (parseDateToIso(val, hintDateName) !== null) {
        dateValidCount++;
      }
      const numResult = parseNumericValue(val);
      if (numResult !== null) {
        numericValidCount++;
        if (numResult.wasCurrencyString) currencyStringHits++;
        if (numResult.wasPercentString) percentStringHits++;
        if (Number.isInteger(numResult.value)) integerHits++;
      }
    }

    totalMissingCells += missingCount;
    const nonMissingCount = nonMissingValues.length;
    const uniqueRawStrings = new Set(nonMissingValues.map((v) => String(v).trim()));
    const uniqueRatio = nonMissingCount > 0 ? uniqueRawStrings.size / nonMissingCount : 0;

    // Classification hierarchy: Identifier -> Datetime -> Numeric -> Categorical
    let detectedRole: ColumnRole = 'categorical';
    if (nonMissingCount > 0) {
      if (hintIdName && (uniqueRatio >= 0.7 || nonMissingCount <= 5)) {
        detectedRole = 'identifier';
      } else if (dateValidCount / nonMissingCount >= 0.8) {
        detectedRole = 'datetime';
      } else if (numericValidCount / nonMissingCount >= 0.8) {
        // Pure sequential integer IDs with near-100% uniqueness & ID-like naming
        if (hintIdName && uniqueRatio >= 0.9) {
          detectedRole = 'identifier';
        } else {
          detectedRole = 'numeric';
        }
      } else if (uniqueRatio >= 0.96 && nonMissingCount >= 25 && !clean.toLowerCase().includes('name')) {
        detectedRole = 'identifier';
      } else {
        detectedRole = 'categorical';
      }
    }

    const activeRole = roleOverrides[clean] ?? detectedRole;
    detectedRoles.push(detectedRole);

    // Determine number format if numeric
    let fmt: NumberFormatKind | undefined;
    if (activeRole === 'numeric') {
      const numericVals = nonMissingValues
        .map((v) => parseNumericValue(v)?.value)
        .filter((v): v is number => v !== undefined);
      const maxAbs = numericVals.length > 0 ? Math.max(...numericVals.map((n) => Math.abs(n))) : 0;

      if (percentStringHits > 0 || (PERCENT_NAME_REGEX.test(original) && maxAbs <= 2.5)) {
        fmt = 'percent';
      } else if (currencyStringHits > 0 || CURRENCY_NAME_REGEX.test(original)) {
        fmt = 'currency';
      } else if (numericVals.length > 0 && integerHits === numericVals.length) {
        fmt = 'integer';
      } else {
        fmt = 'decimal';
      }
    }
    numberFormats.push(fmt);

    // Clean column values according to activeRole
    const cleanedCol: CleanedCell[] = [];
    const freqMap = new Map<string, number>();
    let sum = 0;
    let min = Number.POSITIVE_INFINITY;
    let max = Number.NEGATIVE_INFINITY;
    let numericCount = 0;
    let minDate: string | undefined;
    let maxDate: string | undefined;

    for (const val of rawValues) {
      if (isMissingValue(val)) {
        if (activeRole === 'categorical') {
          cleanedCol.push('Unknown');
          freqMap.set('Unknown', (freqMap.get('Unknown') ?? 0) + 1);
        } else {
          cleanedCol.push(null);
        }
        continue;
      }

      if (activeRole === 'numeric') {
        const parsed = parseNumericValue(val);
        if (parsed !== null) {
          const rounded = Number(parsed.value.toFixed(4));
          cleanedCol.push(rounded);
          sum += rounded;
          if (rounded < min) min = rounded;
          if (rounded > max) max = rounded;
          numericCount++;
        } else {
          cleanedCol.push(null);
        }
      } else if (activeRole === 'datetime') {
        const iso = parseDateToIso(val, true) ?? String(val).trim();
        cleanedCol.push(iso);
        if (!minDate || iso < minDate) minDate = iso;
        if (!maxDate || iso > maxDate) maxDate = iso;
        freqMap.set(iso, (freqMap.get(iso) ?? 0) + 1);
      } else {
        const text = String(val).trim();
        cleanedCol.push(text);
        freqMap.set(text, (freqMap.get(text) ?? 0) + 1);
      }
    }

    parsedValuesByCol.push(cleanedCol);

    const topValues = Array.from(freqMap.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 5)
      .map(([label, count]) => ({ label, count }));

    const sampleValues = cleanedCol
      .filter((c): c is string | number => c !== null)
      .slice(0, 4)
      .map((c) => (typeof c === 'number' && fmt ? formatMetricValue(c, fmt) : String(c)));

    colProfiles.push({
      originalName: original,
      cleanName: clean,
      role: activeRole,
      detectedRole,
      numberFormat: fmt,
      totalCount: rowCount,
      missingCount,
      missingPct: rowCount > 0 ? Number(((missingCount / rowCount) * 100).toFixed(1)) : 0,
      uniqueCount: uniqueRawStrings.size,
      sum: activeRole === 'numeric' && numericCount > 0 ? Number(sum.toFixed(2)) : undefined,
      mean: activeRole === 'numeric' && numericCount > 0 ? Number((sum / numericCount).toFixed(4)) : undefined,
      min: activeRole === 'numeric' && numericCount > 0 ? Number(min.toFixed(4)) : undefined,
      max: activeRole === 'numeric' && numericCount > 0 ? Number(max.toFixed(4)) : undefined,
      minDate,
      maxDate,
      topValues,
      sampleValues,
    });
  }

  // Assemble row-oriented cleaned dataset
  const cleanedRows: CleanedRow[] = [];
  for (let r = 0; r < rowCount; r++) {
    const rowObj: CleanedRow = {};
    for (let c = 0; c < mappedHeaders.length; c++) {
      rowObj[mappedHeaders[c].clean] = parsedValuesByCol[c][r];
    }
    cleanedRows.push(rowObj);
  }

  const completenessPct = Number((((totalCells - totalMissingCells) / totalCells) * 100).toFixed(1));

  return {
    columns: colProfiles,
    cleanedRows,
    totalMissingCells,
    completenessPct,
  };
}

/**
 * Select the primary business metric column (e.g., Revenue, Sales, MRR, Amount, Cost)
 * and secondary metric columns for KPI generation.
 */
export function selectPrimaryMetricColumns(columns: ColumnProfile[]): ColumnProfile[] {
  const numericCols = columns.filter((c) => c.role === 'numeric' && c.sum !== undefined);
  return [...numericCols].sort((a, b) => {
    const score = (col: ColumnProfile): number => {
      let s = 0;
      if (col.numberFormat === 'currency') s += 40;
      if (METRIC_PRIORITY_REGEX.test(col.originalName) || METRIC_PRIORITY_REGEX.test(col.cleanName)) s += 30;
      if (col.numberFormat === 'percent') s -= 15;
      if (/revenue|sales|mrr|arr/i.test(col.originalName)) s += 25;
      if (/profit|margin/i.test(col.originalName)) s += 15;
      return s;
    };
    return score(b) - score(a);
  });
}

/**
 * Compute period-over-period growth between the first half and second half of a sorted time series.
 */
export function computeTimeGrowth(
  rows: CleanedRow[],
  dateColumn: string,
  metricColumn: string
): { growthRate: number; firstLabel: string; lastLabel: string } | null {
  const buckets = new Map<string, number>();
  for (const row of rows) {
    const rawDate = row[dateColumn];
    const val = row[metricColumn];
    if (typeof rawDate !== 'string' || typeof val !== 'number') continue;
    const monthKey = rawDate.length >= 7 ? rawDate.slice(0, 7) : rawDate;
    buckets.set(monthKey, (buckets.get(monthKey) ?? 0) + val);
  }

  const sorted = Array.from(buckets.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  if (sorted.length < 2) return null;

  const firstVal = sorted[0][1];
  const lastVal = sorted[sorted.length - 1][1];
  if (firstVal === 0) return null;

  const growthRate = (lastVal - firstVal) / Math.abs(firstVal);
  return {
    growthRate,
    firstLabel: sorted[0][0],
    lastLabel: sorted[sorted.length - 1][0],
  };
}

/**
 * Generate 4 to 6 dynamic KPI cards covering Sum, Average, Count, Max/Secondary Metric, and Growth %.
 */
export function generateKpiCards(
  columns: ColumnProfile[],
  cleanedRows: CleanedRow[]
): {
  kpis: KpiCardSpec[];
  primaryMetric: ColumnProfile | null;
  primaryDate: ColumnProfile | null;
} {
  const rankedMetrics = selectPrimaryMetricColumns(columns);
  const primaryMetric = rankedMetrics[0] ?? null;
  const secondaryMetric = rankedMetrics[1] ?? null;
  const percentMetric = rankedMetrics.find((c) => c.numberFormat === 'percent' && c !== primaryMetric) ?? null;
  const primaryDate = columns.find((c) => c.role === 'datetime') ?? null;

  const kpis: KpiCardSpec[] = [];

  if (primaryMetric && primaryMetric.sum !== undefined && primaryMetric.mean !== undefined) {
    const fmt = primaryMetric.numberFormat ?? 'decimal';

    // KPI 1: Primary Total (Sum)
    kpis.push({
      id: 'kpi-primary-sum',
      title: `Total ${primaryMetric.cleanName}`,
      subtitle: `Cumulative across ${cleanedRows.length.toLocaleString()} records`,
      value: primaryMetric.sum,
      formattedValue: formatMetricValue(primaryMetric.sum, fmt, true),
      formatKind: fmt,
      aggregation: 'sum',
      sourceColumn: primaryMetric.cleanName,
      formulaType: 'SUM',
    });

    // KPI 2: Primary Average
    kpis.push({
      id: 'kpi-primary-avg',
      title: `Avg ${primaryMetric.cleanName}`,
      subtitle: `Range ${formatMetricValue(primaryMetric.min ?? 0, fmt, true)} – ${formatMetricValue(primaryMetric.max ?? 0, fmt, true)}`,
      value: primaryMetric.mean,
      formattedValue: formatMetricValue(primaryMetric.mean, fmt, false),
      formatKind: fmt,
      aggregation: 'average',
      sourceColumn: primaryMetric.cleanName,
      formulaType: 'AVERAGE',
    });
  }

  // KPI 3: Secondary Metric Sum or Primary Peak Max
  if (secondaryMetric && secondaryMetric.sum !== undefined) {
    const fmt2 = secondaryMetric.numberFormat ?? 'decimal';
    const useAvg = fmt2 === 'percent';
    const statVal = useAvg ? (secondaryMetric.mean ?? 0) : secondaryMetric.sum;
    kpis.push({
      id: 'kpi-secondary-metric',
      title: `${useAvg ? 'Avg' : 'Total'} ${secondaryMetric.cleanName}`,
      subtitle: useAvg ? 'Mean rate across records' : `Max single record ${formatMetricValue(secondaryMetric.max ?? 0, fmt2, true)}`,
      value: statVal,
      formattedValue: formatMetricValue(statVal, fmt2, !useAvg),
      formatKind: fmt2,
      aggregation: useAvg ? 'average' : 'sum',
      sourceColumn: secondaryMetric.cleanName,
      formulaType: useAvg ? 'AVERAGE' : 'SUM',
    });
  } else if (primaryMetric && primaryMetric.max !== undefined) {
    const fmt = primaryMetric.numberFormat ?? 'decimal';
    kpis.push({
      id: 'kpi-primary-max',
      title: `Peak ${primaryMetric.cleanName}`,
      subtitle: `Single highest record value`,
      value: primaryMetric.max,
      formattedValue: formatMetricValue(primaryMetric.max, fmt, true),
      formatKind: fmt,
      aggregation: 'max',
      sourceColumn: primaryMetric.cleanName,
      formulaType: 'MAX',
    });
  }

  // KPI 4: Period Growth % (if Datetime + Primary Metric exist)
  if (primaryDate && primaryMetric) {
    const growth = computeTimeGrowth(cleanedRows, primaryDate.cleanName, primaryMetric.cleanName);
    if (growth) {
      const sign = growth.growthRate >= 0 ? '+' : '';
      kpis.push({
        id: 'kpi-period-growth',
        title: `${primaryMetric.cleanName} Growth`,
        subtitle: `${growth.firstLabel} to ${growth.lastLabel}`,
        value: growth.growthRate,
        formattedValue: `${sign}${(growth.growthRate * 100).toFixed(1)}%`,
        formatKind: 'percent',
        aggregation: 'growth',
        sourceColumn: primaryMetric.cleanName,
        deltaLabel: growth.growthRate >= 0 ? 'Positive trajectory' : 'Period contraction',
        deltaPositive: growth.growthRate >= 0,
        formulaType: 'GROWTH',
      });
    }
  }

  // KPI 5: Optional third rate/metric (e.g. Discount %, On-Time %, Margin)
  if (percentMetric && percentMetric !== secondaryMetric && percentMetric.mean !== undefined) {
    kpis.push({
      id: 'kpi-rate-metric',
      title: `Avg ${percentMetric.cleanName}`,
      subtitle: `Peak ${formatMetricValue(percentMetric.max ?? 0, 'percent')}`,
      value: percentMetric.mean,
      formattedValue: formatMetricValue(percentMetric.mean, 'percent'),
      formatKind: 'percent',
      aggregation: 'average',
      sourceColumn: percentMetric.cleanName,
      formulaType: 'AVERAGE',
    });
  } else if (rankedMetrics[2] !== undefined && rankedMetrics[2].sum !== undefined) {
    const third = rankedMetrics[2];
    const thirdSum = rankedMetrics[2].sum;
    const fmt3 = third.numberFormat ?? 'integer';
    kpis.push({
      id: 'kpi-third-metric',
      title: `Total ${third.cleanName}`,
      subtitle: `Avg ${formatMetricValue(third.mean ?? 0, fmt3)} per record`,
      value: thirdSum,
      formattedValue: formatMetricValue(thirdSum, fmt3, true),
      formatKind: fmt3,
      aggregation: 'sum',
      sourceColumn: third.cleanName,
      formulaType: 'SUM',
    });
  }

  // KPI 6: Total Records Analyzed (always guarantees at least 4 cards even on sparse tables)
  const countCol = primaryMetric?.cleanName ?? columns[0]?.cleanName ?? 'Records';
  kpis.push({
    id: 'kpi-record-count',
    title: 'Records Analyzed',
    subtitle: `${columns.length} profiled columns`,
    value: cleanedRows.length,
    formattedValue: cleanedRows.length.toLocaleString('en-US'),
    formatKind: 'integer',
    aggregation: 'count',
    sourceColumn: countCol,
    formulaType: 'COUNTA',
  });

  // Ensure between 4 and 6 KPI cards (if sparse dataset has <4, add column-count or distinct dimension KPIs)
  if (kpis.length < 4) {
    const catCol = columns.find((c) => c.role === 'categorical');
    if (catCol) {
      kpis.push({
        id: 'kpi-cat-distinct',
        title: `Unique ${catCol.cleanName}`,
        subtitle: `Top segment: ${catCol.topValues[0]?.label ?? 'N/A'}`,
        value: catCol.uniqueCount,
        formattedValue: catCol.uniqueCount.toLocaleString('en-US'),
        formatKind: 'integer',
        aggregation: 'count',
        sourceColumn: catCol.cleanName,
        formulaType: 'COUNTA',
      });
    }
  }

  return {
    kpis: kpis.slice(0, 6),
    primaryMetric,
    primaryDate,
  };
}
