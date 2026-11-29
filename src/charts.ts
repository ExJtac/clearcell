import type { IRange } from '@univerjs/core';

export const chartTypes = {
  bar: 'Column',
  horizontalBar: 'Bar',
  line: 'Line',
  area: 'Area',
  pie: 'Pie',
  doughnut: 'Doughnut',
  scatter: 'Scatter',
} as const;
export type ChartType = keyof typeof chartTypes;
export const chartSheetKey = 'clearcellChartSheet';
export const legendPositions = ['bottom', 'top', 'left', 'right', 'none'] as const;
export type ChartLegend = typeof legendPositions[number];
export type ChartPoint = string | number | null;
export type ChartReference = { sheetId: string; range: IRange };
export type ChartVector = ChartReference | { points: ChartPoint[] };
export type ChartSeries = {
  title?: string;
  titleRef?: ChartReference;
  values: ChartVector;
  categories?: ChartVector;
};
export type ChartMarker = { row: number; column: number; rowOffset: number; columnOffset: number };
export type ChartAnchor = { from: ChartMarker; to: ChartMarker };

type ChartProperties = {
  id: string;
  title: string;
  titleRef?: ChartReference;
  showTitle?: boolean;
  sheetId: string;
  type: ChartType;
  legend?: ChartLegend;
  grouping?: 'standard' | 'stacked';
  anchor?: ChartAnchor;
  scatterStyle?: 'marker' | 'line' | 'lineMarker' | 'smooth' | 'smoothMarker';
};
export type ChartSpec = ChartProperties & (
  { range: IRange; series?: never } | { range?: never; series: ChartSeries[] }
);

export function chartSheets(chart: ChartSpec): Set<string> {
  const sheets = new Set([chart.sheetId]);
  if (chart.titleRef) sheets.add(chart.titleRef.sheetId);
  for (const { titleRef, values, categories } of chart.series ?? []) {
    for (const vector of [titleRef, values, categories]) {
      if (vector && 'sheetId' in vector) sheets.add(vector.sheetId);
    }
  }
  return sheets;
}

export function chartSeries(chart: ChartSpec): ChartSeries[] {
  if (chart.series) return chart.type === 'pie' ? chart.series.slice(0, 1) : chart.series;
  const { startRow, endRow, startColumn, endColumn } = chart.range;
  const vector = (column: number, from: number, to: number) => ({
    sheetId: chart.sheetId,
    range: { startRow: from, endRow: to, startColumn: column, endColumn: column },
  });
  if (startRow >= endRow || startColumn >= endColumn) return [];
  const count = chart.type === 'pie' ? 1 : endColumn - startColumn;
  return Array.from({ length: count }, (_, index) => {
    const column = startColumn + index + 1;
    return {
      titleRef: vector(column, startRow, startRow),
      values: vector(column, startRow + 1, endRow),
      categories: vector(startColumn, startRow + 1, endRow),
    };
  });
}
