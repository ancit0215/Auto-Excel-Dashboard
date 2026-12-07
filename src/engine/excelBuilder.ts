import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import {
  EXCEL_THEMES,
  type AnalyzedDataset,
  type ChartSpec,
  type ColumnProfile,
  type ExcelThemeId,
  type ExcelThemePalette,
  type NumberFormatKind,
  type RawTableInput,
} from './types';

function escapeXml(value: string | number | null | undefined): string {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** Convert 1-based column index (1 -> A, 26 -> Z, 27 -> AA) to Excel column letter */
export function colIndexToLetter(colIndex: number): string {
  let n = colIndex;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function inlineStrCell(ref: string, text: string, styleIdx: number): string {
  return `<c r="${ref}" t="inlineStr" s="${styleIdx}"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
}

function numCell(ref: string, value: number, styleIdx: number): string {
  const safeVal = Number.isFinite(value) ? value : 0;
  return `<c r="${ref}" s="${styleIdx}"><v>${safeVal}</v></c>`;
}

function formulaCell(ref: string, formula: string, cachedValue: number, styleIdx: number): string {
  const safeVal = Number.isFinite(cachedValue) ? cachedValue : 0;
  return `<c r="${ref}" s="${styleIdx}"><f>${escapeXml(formula)}</f><v>${safeVal}</v></c>`;
}

function emptyStyledCell(ref: string, styleIdx: number): string {
  return `<c r="${ref}" s="${styleIdx}"/>`;
}

function excelFormatCode(kind: NumberFormatKind | undefined): string {
  switch (kind) {
    case 'currency':
      return '$#,##0.00';
    case 'percent':
      return '0.0%';
    case 'integer':
      return '#,##0';
    default:
      return '#,##0.00';
  }
}

function kpiValueStyleIndex(kind: NumberFormatKind, isGrowth: boolean): number {
  if (isGrowth) return 8;
  switch (kind) {
    case 'currency':
      return 4;
    case 'integer':
      return 5;
    case 'percent':
      return 7;
    default:
      return 6;
  }
}

function dataCellStyleIndex(kind: NumberFormatKind | undefined, isZebra: boolean): number {
  const base = isZebra ? 16 : 11;
  switch (kind) {
    case 'currency':
      return base + 1;
    case 'integer':
      return base + 2;
    case 'decimal':
      return base + 3;
    case 'percent':
      return base + 4;
    default:
      return base;
  }
}

/**
 * Build xl/styles.xml with valid OOXML font, fill, border, and cellXfs indices.
 * Style Index Map:
 *  0: Default
 *  1: Banner Title (16pt bold white on headerBg)
 *  2: Banner Subtitle (10pt light slate on headerBg)
 *  3: KPI Label (9pt bold muted on cardBg, top+side border)
 *  4: KPI Value Currency ($#,##0, 15pt bold on cardBg, side border)
 *  5: KPI Value Integer (#,##0, 15pt bold on cardBg, side border)
 *  6: KPI Value Decimal (#,##0.00, 15pt bold on cardBg, side border)
 *  7: KPI Value Percent (0.0%, 15pt bold on cardBg, side border)
 *  8: KPI Value Growth (+0.0%;-0.0%;0.0%, 15pt bold accentPrimary on cardBg, side border)
 *  9: KPI Subtitle (8.5pt muted on cardBg, bottom+side border)
 * 10: Table Header (10pt bold white on tableHeaderBg)
 * 11: Data Text (normal)
 * 12: Data Currency ($#,##0.00)
 * 13: Data Integer (#,##0)
 * 14: Data Decimal (#,##0.00)
 * 15: Data Percent (0.0%)
 * 16: Zebra Text
 * 17: Zebra Currency
 * 18: Zebra Integer
 * 19: Zebra Decimal
 * 20: Zebra Percent
 * 21: Section Title (11pt bold dark navy, bottom accent border)
 * 22: Insights Header (10pt bold white on accentPrimary)
 * 23: Insights Row (10pt wrapped on cardBg)
 * 24: Summary Total Label (10pt bold dark navy on zebraBg, top+bottom border)
 * 25: Summary Total Currency
 * 26: Summary Total Integer
 * 27: Summary Total Decimal
 * 28: Summary Total Percent
 */
function buildStylesXml(theme: ExcelThemePalette): string {
  const isDark = theme.isDark;
  const bodyFontColor = isDark ? 'F5F5F5' : '0F172A';
  const mutedLabelColor = isDark ? 'A3A3A3' : '475569';
  const subTextColor = isDark ? '737373' : '64748B';
  const sectionTitleColor = isDark ? 'F5F5F5' : theme.headerBg;
  const gridBorderColor = isDark ? '262626' : 'E2E8F0';
  const totalBorderColor = isDark ? '525252' : theme.headerBg;
  const dataFillId = isDark ? '2' : '0';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="6">
    <numFmt numFmtId="164" formatCode="$#,##0.00"/>
    <numFmt numFmtId="165" formatCode="$#,##0"/>
    <numFmt numFmtId="166" formatCode="#,##0.00"/>
    <numFmt numFmtId="167" formatCode="#,##0"/>
    <numFmt numFmtId="168" formatCode="0.0%"/>
    <numFmt numFmtId="169" formatCode="+0.0%;-0.0%;0.0%"/>
  </numFmts>
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF${bodyFontColor}"/><name val="Calibri"/></font>
    <font><b/><sz val="16"/><color rgb="FF${theme.headerText}"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FFCBD5E1"/><name val="Calibri"/></font>
    <font><b/><sz val="9"/><color rgb="FF${mutedLabelColor}"/><name val="Calibri"/></font>
    <font><b/><sz val="15"/><color rgb="FF${bodyFontColor}"/><name val="Calibri"/></font>
    <font><b/><sz val="15"/><color rgb="FF${theme.accentPrimary}"/><name val="Calibri"/></font>
    <font><sz val="8.5"/><color rgb="FF${subTextColor}"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF${sectionTitleColor}"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF${bodyFontColor}"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${theme.headerBg}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${theme.cardBg}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${theme.tableHeaderBg}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${theme.zebraBg}"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${theme.accentPrimary}"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="8">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF${theme.cardBorder}"/></left>
      <right style="thin"><color rgb="FF${theme.cardBorder}"/></right>
      <top style="medium"><color rgb="FF${theme.accentPrimary}"/></top>
      <bottom/>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF${theme.cardBorder}"/></left>
      <right style="thin"><color rgb="FF${theme.cardBorder}"/></right>
      <top/>
      <bottom/>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF${theme.cardBorder}"/></left>
      <right style="thin"><color rgb="FF${theme.cardBorder}"/></right>
      <top/>
      <bottom style="thin"><color rgb="FF${theme.cardBorder}"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF${gridBorderColor}"/></left>
      <right style="thin"><color rgb="FF${gridBorderColor}"/></right>
      <top style="thin"><color rgb="FF${gridBorderColor}"/></top>
      <bottom style="thin"><color rgb="FF${gridBorderColor}"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/><top/>
      <bottom style="medium"><color rgb="FF${theme.accentPrimary}"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF${theme.cardBorder}"/></left>
      <right style="thin"><color rgb="FF${theme.cardBorder}"/></right>
      <top style="thin"><color rgb="FF${theme.cardBorder}"/></top>
      <bottom style="thin"><color rgb="FF${theme.cardBorder}"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/>
      <top style="thin"><color rgb="FF${totalBorderColor}"/></top>
      <bottom style="double"><color rgb="FF${totalBorderColor}"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="29">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="165" fontId="4" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="167" fontId="4" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="166" fontId="4" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="168" fontId="4" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="169" fontId="5" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="3" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="7" fillId="4" borderId="4" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="${dataFillId}" borderId="4" xfId="0" applyFill="${isDark ? 1 : 0}" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="${dataFillId}" borderId="4" xfId="0" applyNumberFormat="1" applyFill="${isDark ? 1 : 0}" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="${dataFillId}" borderId="4" xfId="0" applyNumberFormat="1" applyFill="${isDark ? 1 : 0}" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="${dataFillId}" borderId="4" xfId="0" applyNumberFormat="1" applyFill="${isDark ? 1 : 0}" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="0" fillId="${dataFillId}" borderId="4" xfId="0" applyNumberFormat="1" applyFill="${isDark ? 1 : 0}" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="4" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="4" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="5" borderId="4" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="5" borderId="4" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="0" fillId="5" borderId="4" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="0" borderId="5" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="6" borderId="6" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="6" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1" indent="1"/></xf>
    <xf numFmtId="0" fontId="9" fillId="5" borderId="7" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="9" fillId="5" borderId="7" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="9" fillId="5" borderId="7" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="9" fillId="5" borderId="7" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="9" fillId="5" borderId="7" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
}

interface SummaryTableRange {
  chart: ChartSpec;
  headerRow: number;
  dataStartRow: number;
  dataEndRow: number;
  totalRow: number;
  labelColLetter: string;
  valueColLetter: string;
  shareColLetter: string;
}

/**
 * Build Sheet 2: Aggregated_Summary (pivot-like summary tables feeding native Excel charts).
 */
function buildAggregatedSummarySheet(
  dataset: AnalyzedDataset
): { xml: string; tableRanges: SummaryTableRange[] } {
  const rowXmlParts: string[] = [];
  const tableRanges: SummaryTableRange[] = [];

  // Title banner on row 1
  rowXmlParts.push(
    `<row r="1" ht="28" customHeight="1">${inlineStrCell('A1', 'Aggregated Summary Tables (Chart Data Source)', 1)}${emptyStyledCell('B1', 1)}${emptyStyledCell('C1', 1)}</row>`
  );

  let currentRow = 3;

  for (const chart of dataset.charts) {
    // Section heading row
    rowXmlParts.push(
      `<row r="${currentRow}" ht="22" customHeight="1">${inlineStrCell(`A${currentRow}`, chart.summaryTableTitle, 21)}${emptyStyledCell(`B${currentRow}`, 21)}${emptyStyledCell(`C${currentRow}`, 21)}</row>`
    );
    currentRow++;

    const headerRow = currentRow;
    const hasShare = chart.kind !== 'line';
    const headerCells = [
      inlineStrCell(`A${headerRow}`, chart.dimensionColumn, 10),
      inlineStrCell(`B${headerRow}`, chart.metricColumn, 10),
    ];
    if (hasShare) {
      headerCells.push(inlineStrCell(`C${headerRow}`, 'Share of Total', 10));
    }
    rowXmlParts.push(`<row r="${headerRow}" ht="22" customHeight="1">${headerCells.join('')}</row>`);
    currentRow++;

    const dataStartRow = currentRow;
    const dataEndRow = dataStartRow + chart.data.length - 1;
    const totalRow = dataEndRow + 1;

    const totalSum = chart.data.reduce((acc, item) => acc + item.value, 0);

    chart.data.forEach((item, idx) => {
      const r = dataStartRow + idx;
      const isZebra = idx % 2 === 1;
      const valStyle = dataCellStyleIndex(chart.metricFormat, isZebra);
      const labelStyle = isZebra ? 16 : 11;
      const pctStyle = isZebra ? 20 : 15;
      const cells = [
        inlineStrCell(`A${r}`, item.label, labelStyle),
        numCell(`B${r}`, item.value, valStyle),
      ];
      if (hasShare) {
        const shareVal = totalSum !== 0 ? item.value / totalSum : 0;
        cells.push(formulaCell(`C${r}`, `IF($B$${totalRow}=0,0,B${r}/$B$${totalRow})`, shareVal, pctStyle));
      }
      rowXmlParts.push(`<row r="${r}" ht="20" customHeight="1">${cells.join('')}</row>`);
    });

    // Total Row using native SUM formula
    const totalValStyle =
      chart.metricFormat === 'currency'
        ? 25
        : chart.metricFormat === 'integer'
          ? 26
          : chart.metricFormat === 'percent'
            ? 28
            : 27;
    const totalCells = [
      inlineStrCell(`A${totalRow}`, 'Total', 24),
      formulaCell(`B${totalRow}`, `SUM(B${dataStartRow}:B${dataEndRow})`, Number(totalSum.toFixed(2)), totalValStyle),
    ];
    if (hasShare) {
      totalCells.push(formulaCell(`C${totalRow}`, `SUM(C${dataStartRow}:C${dataEndRow})`, 1, 28));
    }
    rowXmlParts.push(`<row r="${totalRow}" ht="22" customHeight="1">${totalCells.join('')}</row>`);

    tableRanges.push({
      chart,
      headerRow,
      dataStartRow,
      dataEndRow,
      totalRow,
      labelColLetter: 'A',
      valueColLetter: 'B',
      shareColLetter: 'C',
    });

    currentRow = totalRow + 3;
  }

  const maxRow = Math.max(10, currentRow);
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C${maxRow}"/>
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="32" customWidth="1"/>
    <col min="2" max="2" width="20" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    ${rowXmlParts.join('\n    ')}
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A1:C1"/>
  </mergeCells>
</worksheet>`;

  return { xml, tableRanges };
}

/**
 * Build Sheet 3: Cleaned_Data with frozen header row, auto-fitted column widths,
 * formatted Excel Table (xl/tables/table1.xml), and color-scale conditional formatting.
 */
function buildCleanedDataSheet(
  dataset: AnalyzedDataset
): { sheetXml: string; tableXml: string; colLetterMap: Map<string, string> } {
  const columns = dataset.columns;
  const rows = dataset.cleanedRows;
  const colCount = columns.length;
  const lastColLetter = colIndexToLetter(colCount);
  const lastRowNum = rows.length + 1;
  const colLetterMap = new Map<string, string>();

  // Calculate auto-fitted widths per column
  const colWidths: number[] = columns.map((col, idx) => {
    const letter = colIndexToLetter(idx + 1);
    colLetterMap.set(col.cleanName, letter);
    let maxLen = col.cleanName.length + 3;
    const sampleLimit = Math.min(rows.length, 200);
    for (let i = 0; i < sampleLimit; i++) {
      const val = rows[i][col.cleanName];
      if (val !== null && val !== undefined) {
        const len = String(val).length + (col.numberFormat === 'currency' ? 5 : 2);
        if (len > maxLen) maxLen = len;
      }
    }
    return Math.min(36, Math.max(12, maxLen + 2));
  });

  const colsXml = colWidths
    .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
    .join('\n    ');

  const rowXmlParts: string[] = [];

  // Header row (Row 1)
  const headerCells = columns.map((col, idx) =>
    inlineStrCell(`${colIndexToLetter(idx + 1)}1`, col.cleanName, 10)
  );
  rowXmlParts.push(`<row r="1" ht="24" customHeight="1">${headerCells.join('')}</row>`);

  // Data rows (Row 2..N+1)
  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const excelRow = rIdx + 2;
    const isZebra = rIdx % 2 === 1;
    const rowObj = rows[rIdx];
    const cellsXml: string[] = [];

    for (let cIdx = 0; cIdx < columns.length; cIdx++) {
      const col = columns[cIdx];
      const ref = `${colIndexToLetter(cIdx + 1)}${excelRow}`;
      const val = rowObj[col.cleanName];
      const styleIdx = dataCellStyleIndex(col.role === 'numeric' ? col.numberFormat : undefined, isZebra);

      if (val === null || val === undefined) {
        cellsXml.push(emptyStyledCell(ref, styleIdx));
      } else if (typeof val === 'number') {
        cellsXml.push(numCell(ref, val, styleIdx));
      } else {
        cellsXml.push(inlineStrCell(ref, String(val), styleIdx));
      }
    }
    rowXmlParts.push(`<row r="${excelRow}" ht="19" customHeight="1">${cellsXml.join('')}</row>`);
  }

  // Color-scale conditional formatting on up to 3 key numeric columns
  const numericCols = columns.filter((c) => c.role === 'numeric').slice(0, 3);
  const cfXmlParts = numericCols.map((col, idx) => {
    const letter = colLetterMap.get(col.cleanName) ?? 'A';
    return `<conditionalFormatting sqref="${letter}2:${letter}${lastRowNum}">
    <cfRule type="colorScale" priority="${idx + 1}">
      <colorScale>
        <cfvo type="min"/>
        <cfvo type="percentile" val="50"/>
        <cfvo type="max"/>
        <color rgb="FFFEE2E2"/>
        <color rgb="FFFEF9C3"/>
        <color rgb="FFBBF7D0"/>
      </colorScale>
    </cfRule>
  </conditionalFormatting>`;
  });

  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:${lastColLetter}${lastRowNum}"/>
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="19"/>
  <cols>
    ${colsXml}
  </cols>
  <sheetData>
    ${rowXmlParts.join('\n    ')}
  </sheetData>
  ${cfXmlParts.join('\n  ')}
  <tableParts count="1">
    <tablePart r:id="rId1"/>
  </tableParts>
</worksheet>`;

  const tableColsXml = columns
    .map((col, idx) => `<tableColumn id="${idx + 1}" name="${escapeXml(col.cleanName)}"/>`)
    .join('\n    ');

  const tableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="CleanedDataTable" displayName="CleanedDataTable" ref="A1:${lastColLetter}${lastRowNum}" totalsRowShown="0">
  <autoFilter ref="A1:${lastColLetter}${lastRowNum}"/>
  <tableColumns count="${columns.length}">
    ${tableColsXml}
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>`;

  return { sheetXml, tableXml, colLetterMap };
}

/**
 * Build Sheet 1: Executive_Dashboard
 * - Gridlines hidden (showGridLines="0")
 * - Navy/Slate header banner (Rows 1-2)
 * - 4-6 dynamic KPI cards across Rows 3-5 with live Excel formulas
 * - Clean 2x2 Chart Grid space in Rows 7-37 (populated via xl/drawings/drawing1.xml)
 * - Automated Key Insights summary panel in Rows 39-44
 */
function buildExecutiveDashboardSheet(
  dataset: AnalyzedDataset,
  tableRanges: SummaryTableRange[],
  cleanedColMap: Map<string, string>
): string {
  const rowMap = new Map<number, string[]>();
  const mergeCells: string[] = [];

  const addCell = (row: number, cellXml: string) => {
    const arr = rowMap.get(row) ?? [];
    arr.push(cellXml);
    rowMap.set(row, arr);
  };

  // Columns B..S (18 content columns, Col A is a crisp 3-char left margin)
  // Row 1 & Row 2: Executive Header Banner (B1:S1, B2:S2)
  addCell(1, inlineStrCell('B1', `Executive Dashboard — ${dataset.fileName}`, 1));
  for (let c = 3; c <= 19; c++) {
    addCell(1, emptyStyledCell(`${colIndexToLetter(c)}1`, 1));
  }
  mergeCells.push('B1:S1');

  const subtitle = `${dataset.rowCount.toLocaleString()} Records · ${dataset.columnCount} Columns · ${dataset.completenessPct}% Data Completeness · Auto-Generated Native Excel Workbook`;
  addCell(2, inlineStrCell('B2', subtitle, 2));
  for (let c = 3; c <= 19; c++) {
    addCell(2, emptyStyledCell(`${colIndexToLetter(c)}2`, 2));
  }
  mergeCells.push('B2:S2');

  // KPI Cards in Rows 4-6 (leaving Row 3 as breathing spacer)
  const kpis = dataset.kpis.slice(0, 6);
  const kpiCount = kpis.length;
  // Distribute cards evenly across 18 columns (B..S, col indices 2..19)
  const colsPerCard = Math.max(2, Math.floor(18 / Math.max(1, kpiCount)));
  const lastDataRow = dataset.rowCount + 1;
  const trendRange = tableRanges.find((t) => t.chart.kind === 'line');

  kpis.forEach((kpi, idx) => {
    const startCol = 2 + idx * colsPerCard;
    const endCol = idx === kpiCount - 1 ? 19 : Math.min(19, startCol + colsPerCard - 1);
    const startLetter = colIndexToLetter(startCol);
    const endLetter = colIndexToLetter(endCol);

    // Row 4: KPI Title
    addCell(4, inlineStrCell(`${startLetter}4`, kpi.title, 3));
    for (let c = startCol + 1; c <= endCol; c++) {
      addCell(4, emptyStyledCell(`${colIndexToLetter(c)}4`, 3));
    }
    mergeCells.push(`${startLetter}4:${endLetter}4`);

    // Row 5: KPI Live Formula Value
    const valStyle = kpiValueStyleIndex(kpi.formatKind, kpi.formulaType === 'GROWTH');
    const colLetter = cleanedColMap.get(kpi.sourceColumn) ?? 'A';
    let formula = '';

    if (kpi.formulaType === 'GROWTH' && trendRange) {
      const firstCell = `Aggregated_Summary!B${trendRange.dataStartRow}`;
      const lastCell = `Aggregated_Summary!B${trendRange.dataEndRow}`;
      formula = `IF(${firstCell}=0,0,(${lastCell}-${firstCell})/ABS(${firstCell}))`;
    } else if (kpi.formulaType === 'SUM') {
      formula = `SUM(Cleaned_Data!${colLetter}2:${colLetter}${lastDataRow})`;
    } else if (kpi.formulaType === 'AVERAGE') {
      formula = `AVERAGE(Cleaned_Data!${colLetter}2:${colLetter}${lastDataRow})`;
    } else if (kpi.formulaType === 'MAX') {
      formula = `MAX(Cleaned_Data!${colLetter}2:${colLetter}${lastDataRow})`;
    } else if (kpi.formulaType === 'MIN') {
      formula = `MIN(Cleaned_Data!${colLetter}2:${colLetter}${lastDataRow})`;
    } else {
      formula = `COUNTA(Cleaned_Data!${colLetter}2:${colLetter}${lastDataRow})`;
    }

    addCell(5, formulaCell(`${startLetter}5`, formula, kpi.value, valStyle));
    for (let c = startCol + 1; c <= endCol; c++) {
      addCell(5, emptyStyledCell(`${colIndexToLetter(c)}5`, valStyle));
    }
    mergeCells.push(`${startLetter}5:${endLetter}5`);

    // Row 6: KPI Subtitle
    addCell(6, inlineStrCell(`${startLetter}6`, kpi.subtitle, 9));
    for (let c = startCol + 1; c <= endCol; c++) {
      addCell(6, emptyStyledCell(`${colIndexToLetter(c)}6`, 9));
    }
    mergeCells.push(`${startLetter}6:${endLetter}6`);
  });

  // Automated Key Insights Box (Rows 40..44, cleanly below the 2x2 Chart Grid in Rows 8..38)
  const insightsHeaderRow = 40;
  addCell(insightsHeaderRow, inlineStrCell(`B${insightsHeaderRow}`, 'Key Automated Insights & Executive Summary', 22));
  for (let c = 3; c <= 19; c++) {
    addCell(insightsHeaderRow, emptyStyledCell(`${colIndexToLetter(c)}${insightsHeaderRow}`, 22));
  }
  mergeCells.push(`B${insightsHeaderRow}:S${insightsHeaderRow}`);

  dataset.insights.forEach((insight, idx) => {
    const r = insightsHeaderRow + 1 + idx;
    const text = `[${insight.category}] ${insight.headline} — ${insight.detail}`;
    addCell(r, inlineStrCell(`B${r}`, text, 23));
    for (let c = 3; c <= 19; c++) {
      addCell(r, emptyStyledCell(`${colIndexToLetter(c)}${r}`, 23));
    }
    mergeCells.push(`B${r}:S${r}`);
  });

  // Render sorted rows with explicit heights
  const rowHeights: Record<number, number> = {
    1: 30,
    2: 20,
    3: 10,
    4: 20,
    5: 30,
    6: 18,
    [insightsHeaderRow]: 24,
  };
  dataset.insights.forEach((_, idx) => {
    rowHeights[insightsHeaderRow + 1 + idx] = 24;
  });

  const sortedRows = Array.from(rowMap.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([rowNum, cells]) => {
      const ht = rowHeights[rowNum] ?? 20;
      return `<row r="${rowNum}" ht="${ht}" customHeight="1">${cells.join('')}</row>`;
    });

  // Column widths: Col A margin (3), Cols B..S uniform 10.5 width so charts and cards align crisply
  const colDefs = ['<col min="1" max="1" width="3" customWidth="1"/>'];
  colDefs.push('<col min="2" max="19" width="11" customWidth="1"/>');

  const drawingTag = dataset.charts.length > 0 ? '<drawing r:id="rId1"/>' : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:S${insightsHeaderRow + dataset.insights.length}"/>
  <sheetViews>
    <sheetView tabSelected="1" showGridLines="0" workbookViewId="0"/>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="19"/>
  <cols>
    ${colDefs.join('\n    ')}
  </cols>
  <sheetData>
    ${sortedRows.join('\n    ')}
  </sheetData>
  <mergeCells count="${mergeCells.length}">
    ${mergeCells.map((ref) => `<mergeCell ref="${ref}"/>`).join('\n    ')}
  </mergeCells>
  ${drawingTag}
</worksheet>`;
}

/**
 * Generate a standards-compliant native OOXML Chart XML (xl/charts/chartN.xml)
 * referencing live cells on Aggregated_Summary with embedded string & numeric caches.
 */
function buildNativeChartXml(
  range: SummaryTableRange,
  theme: ExcelThemePalette,
  chartIndex: number
): string {
  const { chart, dataStartRow, dataEndRow, headerRow } = range;
  const catFormula = `Aggregated_Summary!$A$${dataStartRow}:$A$${dataEndRow}`;
  const valFormula = `Aggregated_Summary!$B$${dataStartRow}:$B$${dataEndRow}`;
  const serTitleFormula = `Aggregated_Summary!$B$${headerRow}`;
  const fmtCode = excelFormatCode(chart.metricFormat);
  const seriesColor = theme.seriesColors[chartIndex % theme.seriesColors.length];
  const chartBgColor = theme.isDark ? '0A0A0A' : 'FFFFFF';
  const titleTextColor = theme.isDark ? 'F5F5F5' : '0F172A';
  const axisTextColor = theme.isDark ? 'A3A3A3' : '475569';
  const legendTextColor = theme.isDark ? 'D4D4D4' : '334155';
  const axisLineColor = theme.isDark ? '262626' : 'CBD5E1';
  const gridLineColor = theme.isDark ? '1F1F1F' : 'E2E8F0';
  const markerOutlineColor = theme.isDark ? '0A0A0A' : 'FFFFFF';

  const catCachePts = chart.data
    .map((d, i) => `<c:pt idx="${i}"><c:v>${escapeXml(d.label)}</c:v></c:pt>`)
    .join('');

  const valCachePts = chart.data
    .map((d, i) => `<c:pt idx="${i}"><c:v>${Number.isFinite(d.value) ? d.value : 0}</c:v></c:pt>`)
    .join('');

  const txBlock = `<c:tx>
        <c:strRef>
          <c:f>${serTitleFormula}</c:f>
          <c:strCache>
            <c:ptCount val="1"/>
            <c:pt idx="0"><c:v>${escapeXml(chart.metricColumn)}</c:v></c:pt>
          </c:strCache>
        </c:strRef>
      </c:tx>`;

  const catBlock = `<c:cat>
        <c:strRef>
          <c:f>${catFormula}</c:f>
          <c:strCache>
            <c:ptCount val="${chart.data.length}"/>
            ${catCachePts}
          </c:strCache>
        </c:strRef>
      </c:cat>`;

  const valBlock = `<c:val>
        <c:numRef>
          <c:f>${valFormula}</c:f>
          <c:numCache>
            <c:formatCode>${escapeXml(fmtCode)}</c:formatCode>
            <c:ptCount val="${chart.data.length}"/>
            ${valCachePts}
          </c:numCache>
        </c:numRef>
      </c:val>`;

  const titleXml = `<c:title>
      <c:tx>
        <c:rich>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr><a:defRPr sz="1150" b="1"><a:solidFill><a:srgbClr val="${titleTextColor}"/></a:solidFill></a:defRPr></a:pPr>
            <a:r>
              <a:rPr lang="en-US" sz="1150" b="1"><a:solidFill><a:srgbClr val="${titleTextColor}"/></a:solidFill></a:rPr>
              <a:t>${escapeXml(chart.title)}</a:t>
            </a:r>
          </a:p>
        </c:rich>
      </c:tx>
      <c:overlay val="0"/>
    </c:title>`;

  const catAxisId = 100100 + chartIndex * 10;
  const valAxisId = 200200 + chartIndex * 10;

  let plotAreaBody = '';
  let legendXml = '';

  if (chart.kind === 'line') {
    plotAreaBody = `
      <c:lineChart>
        <c:grouping val="standard"/>
        <c:varyColors val="0"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          ${txBlock}
          <c:spPr>
            <a:ln w="28575" cap="rnd">
              <a:solidFill><a:srgbClr val="${seriesColor}"/></a:solidFill>
            </a:ln>
          </c:spPr>
          <c:marker>
            <c:symbol val="circle"/>
            <c:size val="6"/>
            <c:spPr>
              <a:solidFill><a:srgbClr val="${seriesColor}"/></a:solidFill>
              <a:ln w="12700"><a:solidFill><a:srgbClr val="${markerOutlineColor}"/></a:solidFill></a:ln>
            </c:spPr>
          </c:marker>
          ${catBlock}
          ${valBlock}
          <c:smooth val="0"/>
        </c:ser>
        <c:axId val="${catAxisId}"/>
        <c:axId val="${valAxisId}"/>
      </c:lineChart>
      <c:catAx>
        <c:axId val="${catAxisId}"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="b"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${axisLineColor}"/></a:solidFill></a:ln></c:spPr>
        <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="${axisTextColor}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
        <c:crossAx val="${valAxisId}"/>
        <c:crosses val="autoZero"/>
        <c:auto val="1"/>
        <c:lblAlgn val="ctr"/>
        <c:lblOffset val="100"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="${valAxisId}"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="l"/>
        <c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${gridLineColor}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>
        <c:numFmt formatCode="${escapeXml(fmtCode)}" sourceLinked="0"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr><a:ln><a:noFill/></a:ln></c:spPr>
        <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="${axisTextColor}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
        <c:crossAx val="${catAxisId}"/>
        <c:crosses val="autoZero"/>
        <c:crossBetween val="between"/>
      </c:valAx>`;
  } else if (chart.kind === 'doughnut') {
    const dPtsXml = chart.data
      .map(
        (_, i) =>
          `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${theme.seriesColors[i % theme.seriesColors.length]}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="${markerOutlineColor}"/></a:solidFill></a:ln></c:spPr></c:dPt>`
      )
      .join('');

    plotAreaBody = `
      <c:doughnutChart>
        <c:varyColors val="1"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          ${txBlock}
          ${dPtsXml}
          <c:dLbls>
            <c:showLegendKey val="0"/>
            <c:showVal val="0"/>
            <c:showCatName val="0"/>
            <c:showSerName val="0"/>
            <c:showPercent val="1"/>
            <c:showBubbleSize val="0"/>
          </c:dLbls>
          ${catBlock}
          ${valBlock}
        </c:ser>
        <c:firstSliceAng val="0"/>
        <c:holeSize val="55"/>
      </c:doughnutChart>`;

    legendXml = `<c:legend>
      <c:legendPos val="r"/>
      <c:overlay val="0"/>
      <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="${legendTextColor}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
    </c:legend>`;
  } else {
    // Column (vertical) or Bar (horizontal)
    const barDir = chart.kind === 'bar' ? 'bar' : 'col';
    const catAxPos = chart.kind === 'bar' ? 'l' : 'b';
    const valAxPos = chart.kind === 'bar' ? 'b' : 'l';
    const catOrientation = chart.kind === 'bar' ? 'maxMin' : 'minMax';

    plotAreaBody = `
      <c:barChart>
        <c:barDir val="${barDir}"/>
        <c:grouping val="clustered"/>
        <c:varyColors val="0"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          ${txBlock}
          <c:spPr>
            <a:solidFill><a:srgbClr val="${seriesColor}"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </c:spPr>
          ${catBlock}
          ${valBlock}
        </c:ser>
        <c:gapWidth val="85"/>
        <c:axId val="${catAxisId}"/>
        <c:axId val="${valAxisId}"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="${catAxisId}"/>
        <c:scaling><c:orientation val="${catOrientation}"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="${catAxPos}"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${axisLineColor}"/></a:solidFill></a:ln></c:spPr>
        <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="${axisTextColor}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
        <c:crossAx val="${valAxisId}"/>
        <c:crosses val="autoZero"/>
        <c:auto val="1"/>
        <c:lblAlgn val="ctr"/>
        <c:lblOffset val="100"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="${valAxisId}"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="${valAxPos}"/>
        <c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="${gridLineColor}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>
        <c:numFmt formatCode="${escapeXml(fmtCode)}" sourceLinked="0"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:spPr><a:ln><a:noFill/></a:ln></c:spPr>
        <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="850"><a:solidFill><a:srgbClr val="${axisTextColor}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
        <c:crossAx val="${catAxisId}"/>
        <c:crosses val="autoZero"/>
        <c:crossBetween val="between"/>
      </c:valAx>`;
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:roundedCorners val="0"/>
  <c:chart>
    ${titleXml}
    <c:autoTitleDeleted val="0"/>
    <c:plotArea>
      <c:layout/>
      ${plotAreaBody}
    </c:plotArea>
    ${legendXml}
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
  </c:chart>
  <c:spPr>
    <a:solidFill><a:srgbClr val="${chartBgColor}"/></a:solidFill>
    <a:ln w="9525"><a:solidFill><a:srgbClr val="${theme.cardBorder}"/></a:solidFill></a:ln>
  </c:spPr>
</c:chartSpace>`;
}

/**
 * Build xl/drawings/drawing1.xml anchoring up to 4 charts in a non-overlapping 2x2 Executive Grid
 * (Rows 7..22 and Rows 23..38, Columns B..J and K..S).
 */
function buildDrawingXml(chartCount: number): { drawingXml: string; drawingRelsXml: string } {
  // 0-based column/row anchors for clean non-overlapping 2x2 grid
  // Col B = 1, Col J = 9, Col K = 10, Col S = 18
  const slots = [
    { fromCol: 1, fromRow: 7, toCol: 9, toRow: 22 },
    { fromCol: 10, fromRow: 7, toCol: 19, toRow: 22 },
    { fromCol: 1, fromRow: 23, toCol: 9, toRow: 38 },
    { fromCol: 10, fromRow: 23, toCol: 19, toRow: 38 },
  ];

  const anchors: string[] = [];
  const rels: string[] = [];

  for (let i = 0; i < Math.min(chartCount, 4); i++) {
    const slot = slots[i];
    const rId = `rId${i + 1}`;
    anchors.push(`<xdr:twoCellAnchor>
    <xdr:from>
      <xdr:col>${slot.fromCol}</xdr:col>
      <xdr:colOff>0</xdr:colOff>
      <xdr:row>${slot.fromRow}</xdr:row>
      <xdr:rowOff>0</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>${slot.toCol}</xdr:col>
      <xdr:colOff>0</xdr:colOff>
      <xdr:row>${slot.toRow}</xdr:row>
      <xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm>
        <a:off x="0" y="0"/>
        <a:ext cx="0" cy="0"/>
      </xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rId}"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>`);

    rels.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${i + 1}.xml"/>`
    );
  }

  const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  ${anchors.join('\n  ')}
</xdr:wsDr>`;

  const drawingRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${rels.join('\n  ')}
</Relationships>`;

  return { drawingXml, drawingRelsXml };
}

/**
 * Assemble a complete, standards-compliant native OOXML `.xlsx` Excel Dashboard workbook.
 */
export async function buildNativeExcelDashboard(
  dataset: AnalyzedDataset,
  themeId: ExcelThemeId = 'executive-navy'
): Promise<Uint8Array> {
  const theme = EXCEL_THEMES[themeId] ?? EXCEL_THEMES['executive-navy'];
  const zip = new JSZip();

  const { xml: summarySheetXml, tableRanges } = buildAggregatedSummarySheet(dataset);
  const { sheetXml: cleanedSheetXml, tableXml, colLetterMap } = buildCleanedDataSheet(dataset);
  const dashboardSheetXml = buildExecutiveDashboardSheet(dataset, tableRanges, colLetterMap);

  const chartCount = Math.min(tableRanges.length, 4);

  // [Content_Types].xml
  const chartOverrides = Array.from({ length: chartCount }, (_, i) =>
    `<Override PartName="/xl/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
  ).join('\n  ');

  const drawingOverride =
    chartCount > 0
      ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
      : '';

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
  ${drawingOverride}
  ${chartOverrides}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Executive_Dashboard" sheetId="1" r:id="rId1"/>
    <sheet name="Aggregated_Summary" sheetId="2" r:id="rId2"/>
    <sheet name="Cleaned_Data" sheetId="3" r:id="rId3"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`;

  const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const sheet3RelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('xl/workbook.xml', workbookXml);
  zip.file('xl/_rels/workbook.xml.rels', workbookRelsXml);
  zip.file('xl/styles.xml', buildStylesXml(theme));
  zip.file('xl/worksheets/sheet1.xml', dashboardSheetXml);
  zip.file('xl/worksheets/sheet2.xml', summarySheetXml);
  zip.file('xl/worksheets/sheet3.xml', cleanedSheetXml);
  zip.file('xl/worksheets/_rels/sheet3.xml.rels', sheet3RelsXml);
  zip.file('xl/tables/table1.xml', tableXml);

  if (chartCount > 0) {
    const sheet1RelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`;
    const { drawingXml, drawingRelsXml } = buildDrawingXml(chartCount);

    zip.file('xl/worksheets/_rels/sheet1.xml.rels', sheet1RelsXml);
    zip.file('xl/drawings/drawing1.xml', drawingXml);
    zip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRelsXml);

    for (let i = 0; i < chartCount; i++) {
      zip.file(`xl/charts/chart${i + 1}.xml`, buildNativeChartXml(tableRanges[i], theme, i));
    }
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/**
 * Generate a clean raw sample `.xlsx` buffer from any RawTableInput (useful for downloading raw sample files
 * and bundling assets/sample_sales_data.xlsx inside the GitHub repository export).
 */
export function buildRawSampleXlsx(input: RawTableInput): Uint8Array {
  const worksheet = XLSX.utils.json_to_sheet(input.rows, { header: input.headers });
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, input.sheetName ?? 'Raw_Data');
  const out = XLSX.write(workbook, { type: 'array', bookType: 'xlsx' });
  return new Uint8Array(out);
}

/** Utility to inspect ColumnProfile list cleanly for conditional color scale previews in the web UI */
export function getNumericColumnBounds(
  columns: ColumnProfile[]
): Map<string, { min: number; max: number }> {
  const map = new Map<string, { min: number; max: number }>();
  for (const col of columns) {
    if (col.role === 'numeric' && col.min !== undefined && col.max !== undefined) {
      map.set(col.cleanName, { min: col.min, max: col.max });
    }
  }
  return map;
}
