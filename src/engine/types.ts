export type ColumnRole = 'numeric' | 'categorical' | 'datetime' | 'identifier';

export type NumberFormatKind = 'currency' | 'percent' | 'integer' | 'decimal';

export type ChartKind = 'line' | 'column' | 'bar' | 'doughnut';

export type ExcelThemeId =
  | 'executive-navy'
  | 'slate-emerald'
  | 'corporate-graphite'
  | 'amoled-black';

export interface ExcelThemePalette {
  id: ExcelThemeId;
  label: string;
  description: string;
  isDark: boolean;
  headerBg: string; // Hex without '#'
  headerText: string;
  accentPrimary: string;
  accentSecondary: string;
  cardBg: string;
  cardBorder: string;
  tableHeaderBg: string;
  zebraBg: string;
  seriesColors: string[]; // 6 hex codes without '#'
}

export const EXCEL_THEMES: Record<ExcelThemeId, ExcelThemePalette> = {
  'executive-navy': {
    id: 'executive-navy',
    label: 'Executive Navy',
    description: 'Deep navy headers with cobalt and slate series tones',
    isDark: false,
    headerBg: '0F172A',
    headerText: 'FFFFFF',
    accentPrimary: '1D4ED8',
    accentSecondary: '0EA5E9',
    cardBg: 'F8FAFC',
    cardBorder: 'CBD5E1',
    tableHeaderBg: '1E293B',
    zebraBg: 'F1F5F9',
    seriesColors: ['1D4ED8', '0EA5E9', '0D9488', '475569', 'D97706', '6366F1'],
  },
  'slate-emerald': {
    id: 'slate-emerald',
    label: 'Slate Emerald',
    description: 'Charcoal slate structure accented with financial emerald',
    isDark: false,
    headerBg: '1E293B',
    headerText: 'FFFFFF',
    accentPrimary: '059669',
    accentSecondary: '0284C7',
    cardBg: 'F8FAFC',
    cardBorder: 'CBD5E1',
    tableHeaderBg: '0F172A',
    zebraBg: 'ECFDF5',
    seriesColors: ['059669', '0284C7', '0F766E', '475569', 'CA8A04', '2563EB'],
  },
  'corporate-graphite': {
    id: 'corporate-graphite',
    label: 'Corporate Graphite',
    description: 'Monochrome graphite grid with measured amber highlights',
    isDark: false,
    headerBg: '18181B',
    headerText: 'FFFFFF',
    accentPrimary: '3F3F46',
    accentSecondary: 'B45309',
    cardBg: 'FAFAFA',
    cardBorder: 'D4D4D8',
    tableHeaderBg: '27272A',
    zebraBg: 'F4F4F5',
    seriesColors: ['27272A', 'B45309', '0F766E', '52525B', '1D4ED8', '71717A'],
  },
  'amoled-black': {
    id: 'amoled-black',
    label: 'AMOLED Black',
    description: 'True pure-black OLED canvas with crisp high-contrast surfaces',
    isDark: true,
    headerBg: '000000',
    headerText: 'FFFFFF',
    accentPrimary: '10B981',
    accentSecondary: '38BDF8',
    cardBg: '0A0A0A',
    cardBorder: '262626',
    tableHeaderBg: '141414',
    zebraBg: '111111',
    seriesColors: ['10B981', '38BDF8', 'F59E0B', 'A78BFA', 'FB7185', '34D399'],
  },
};

export interface ColumnProfile {
  originalName: string;
  cleanName: string;
  role: ColumnRole;
  detectedRole: ColumnRole;
  numberFormat?: NumberFormatKind;
  totalCount: number;
  missingCount: number;
  missingPct: number;
  uniqueCount: number;
  sum?: number;
  mean?: number;
  min?: number;
  max?: number;
  minDate?: string;
  maxDate?: string;
  topValues: Array<{ label: string; count: number }>;
  sampleValues: string[];
}

export type CleanedCell = string | number | null;
export type CleanedRow = Record<string, CleanedCell>;

export type KpiAggregation = 'sum' | 'average' | 'count' | 'min' | 'max' | 'growth';

export interface KpiCardSpec {
  id: string;
  title: string;
  subtitle: string;
  value: number;
  formattedValue: string;
  formatKind: NumberFormatKind;
  aggregation: KpiAggregation;
  sourceColumn: string;
  deltaLabel?: string;
  deltaPositive?: boolean;
  /** Used by Excel builder to generate real live Excel formulas referencing Cleaned_Data or Aggregated_Summary */
  formulaType: 'SUM' | 'AVERAGE' | 'COUNTA' | 'MAX' | 'MIN' | 'GROWTH';
}

export interface AggregatedRow {
  label: string;
  value: number;
  secondaryValue?: number;
  sharePct?: number;
}

export interface ChartSpec {
  id: string;
  title: string;
  subtitle: string;
  kind: ChartKind;
  dimensionColumn: string;
  metricColumn: string;
  metricFormat: NumberFormatKind;
  aggregation: 'sum' | 'average' | 'count';
  isTopNAggregated: boolean;
  topNLimit?: number;
  data: AggregatedRow[];
  summaryTableTitle: string;
}

export interface KeyInsight {
  id: string;
  category: 'Trend' | 'Concentration' | 'Outlier' | 'Quality';
  headline: string;
  detail: string;
}

export interface AnalyzedDataset {
  fileName: string;
  sheetName: string;
  rowCount: number;
  columnCount: number;
  totalMissingCells: number;
  completenessPct: number;
  columns: ColumnProfile[];
  cleanedRows: CleanedRow[];
  kpis: KpiCardSpec[];
  charts: ChartSpec[];
  insights: KeyInsight[];
  primaryMetricColumn: string | null;
  primaryDateColumn: string | null;
}

export interface RawTableInput {
  fileName: string;
  sheetName?: string;
  headers: string[];
  rows: Record<string, unknown>[];
}
