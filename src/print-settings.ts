import type { IRange, IWorksheetData } from '@univerjs/core';

export const printSettingsKey = 'clearcellPrintSettings';

export const paperSizes: Readonly<Record<number, { label: string; width: number; height: number }>> = {
  1: { label: 'Letter', width: 8.5, height: 11 },
  3: { label: 'Tabloid', width: 11, height: 17 },
  5: { label: 'Legal', width: 8.5, height: 14 },
  7: { label: 'Executive', width: 7.25, height: 10.5 },
  8: { label: 'A3', width: 297 / 25.4, height: 420 / 25.4 },
  9: { label: 'A4', width: 210 / 25.4, height: 297 / 25.4 },
  11: { label: 'A5', width: 148 / 25.4, height: 210 / 25.4 },
  13: { label: 'B5 (JIS)', width: 182 / 25.4, height: 257 / 25.4 },
};

export type PrintSpan = { start: number; end: number };
export type PrintSettings = {
  paperSize: number;
  orientation: 'portrait' | 'landscape';
  margins: { left: number; right: number; top: number; bottom: number; header: number; footer: number };
  scaling: { mode: 'percent'; percent: number } | { mode: 'fit'; width: number; height: number };
  areas: IRange[];
  repeatRows?: PrintSpan;
  repeatColumns?: PrintSpan;
  gridlines: boolean;
  headings: boolean;
  horizontalCentered: boolean;
  verticalCentered: boolean;
  monochrome: boolean;
  pageOrder: 'downThenOver' | 'overThenDown';
  firstPageNumber?: number;
  header?: string;
  footer?: string;
};

export const defaultPrintSettings: PrintSettings = {
  paperSize: 1,
  orientation: 'portrait',
  margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
  scaling: { mode: 'percent', percent: 100 },
  areas: [],
  gridlines: false,
  headings: false,
  horizontalCentered: false,
  verticalCentered: false,
  monochrome: false,
  pageOrder: 'downThenOver',
};

export function printSettings(sheet: Partial<IWorksheetData>) {
  return (sheet.custom?.[printSettingsKey] as PrintSettings | undefined) ?? defaultPrintSettings;
}
