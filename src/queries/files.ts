import Papa from 'papaparse';
import { maxQueryCells } from '../analytics';

export const maxQueryFileBytes = 32 * 1024 * 1024;
export const queryTextEncodings = {
  'TextEncoding.Utf8': 65001, 'TextEncoding.Utf16': 1200, 'TextEncoding.Unicode': 1200,
  'TextEncoding.BigEndianUnicode': 1201, 'TextEncoding.Windows': 1252, 'TextEncoding.Ascii': 20127,
};

const encodings = new Map([
  [65001, 'utf-8'], [1200, 'utf-16le'], [1201, 'utf-16be'], [20127, 'windows-1252'],
  ...Array.from({ length: 9 }, (_, index) => [1250 + index, `windows-${1250 + index}`] as const),
] as const);

export function decodeQueryBinary(bytes: Uint8Array, requested?: number): string {
  const encoding = requested ?? (bytes[0] === 0xff && bytes[1] === 0xfe ? 1200
    : bytes[0] === 0xfe && bytes[1] === 0xff ? 1201 : 65001);
  const label = encodings.get(encoding);
  if (!label) throw new Error(`Text encoding ${encoding} is unavailable for this file.`);
  const source = encoding === 20127 ? bytes.map(byte => byte > 127 ? 63 : byte) : bytes;
  return new TextDecoder(label).decode(source);
}

type CsvOptions = { columns?: number | string[]; delimiter: string; extra: number; quotedLineBreaks: boolean };

function whitespaceDelimited(text: string) {
  const result: string[] = [];
  let inQuote = false, atFieldStart = true, previous = 0;
  for (let index = 0; index < text.length; index++) {
    const char = text[index];
    if (char === '"' && (inQuote || atFieldStart)) {
      if (inQuote && text[index + 1] === '"') index++;
      else inQuote = !inQuote;
      atFieldStart = false;
    } else if (!inQuote && (char === ' ' || char === '\t')) {
      const start = index;
      while (text[index + 1] === ' ' || text[index + 1] === '\t') index++;
      result.push(text.slice(previous, start), '\t');
      previous = index + 1;
      atFieldStart = true;
    } else if (!inQuote) atFieldStart = char === '\r' || char === '\n';
  }
  result.push(text.slice(previous));
  return result.join('');
}

export function readQueryCsv(input: string, { columns, delimiter, extra, quotedLineBreaks }: CsvOptions) {
  if (typeof columns === 'number' && (!Number.isSafeInteger(columns) || columns < 1 || columns > maxQueryCells)) {
    throw new Error('Csv.Document requires a supported positive column count.');
  }
  if (delimiter.includes('\r') || delimiter.includes('\n') || delimiter.includes('"') || delimiter.includes('\ufeff')) {
    throw new Error('Csv.Document requires a delimiter other than a quote or line break.');
  }
  const rows: string[][] = [];
  const declaredWidth = Array.isArray(columns) ? columns.length : columns;
  let scannedWidth = 0;
  const source = input.replace(/^\ufeff/, '');
  const append = (row: string[]) => {
    if (declaredWidth !== undefined && row.length > declaredWidth && extra === 1) {
      throw new Error(`Csv.Document row ${rows.length + 1} contains more than ${declaredWidth} columns.`);
    }
    const values = extra === 2 && declaredWidth !== undefined ? row.slice(0, declaredWidth) : row;
    scannedWidth = Math.max(scannedWidth, values.length);
    if (Math.max(scannedWidth, declaredWidth ?? 0, 1) * (rows.length + 1) > maxQueryCells) {
      throw new Error('This CSV exceeds the 250,000-cell query limit.');
    }
    rows.push(values);
  };
  const parse = (text: string, singleLine: boolean) => {
    const prepared = delimiter ? text : whitespaceDelimited(text);
    Papa.parse<string[]>(prepared, {
      delimiter: delimiter || '\t', skipEmptyLines: false,
      step(result) {
        const row = result.data;
        if (result.errors.some(error => !singleLine || error.code !== 'MissingQuotes')) {
          throw new Error(`Csv.Document could not parse row ${rows.length + 1}.`);
        }
        if (!singleLine && result.meta.cursor >= prepared.length && /[\r\n]$/.test(prepared) && row.length === 1 && row[0] === '') return;
        append(row);
      },
    });
  };
  if (source && quotedLineBreaks) parse(source, false);
  else if (source) {
    const breaks = /\r\n|\r|\n/g;
    let start = 0;
    for (const line of source.matchAll(breaks)) {
      const stop = line.index;
      if (start === stop) append(['']);
      else parse(source.slice(start, stop), true);
      start = stop + line[0].length;
    }
    if (start < source.length) parse(source.slice(start), true);
  }
  const width = declaredWidth ?? Math.max(scannedWidth, rows.length ? 1 : 0);
  const names = Array.isArray(columns) ? columns : Array.from({ length: width }, (_, index) => `Column${index + 1}`);
  const data = rows.map(row => names.map((_, index) => extra === 0 && index === width - 1 && row.length > width
    ? row.slice(index) : row[index] ?? null));
  return { names, data };
}
