export type MDateKind = 'date' | 'datetime' | 'time';
export type MDate = { kind: MDateKind; milliseconds: number };
export type MDuration = { kind: 'duration'; milliseconds: number };
export type MTemporal = MDate | MDuration;

export const millisecondsPerDay = 86_400_000;
const oleEpoch = Date.UTC(1899, 11, 30);
const excel1904Epoch = Date.UTC(1904, 0, 1);
const excelLeapDayBoundary = Date.UTC(1900, 2, 1);
const firstNumericDate = Date.UTC(100, 0, 1);

export function isTemporal(value: unknown): value is MTemporal {
  return Boolean(value && typeof value === 'object' && 'kind' in value
    && (value.kind === 'date' || value.kind === 'datetime' || value.kind === 'time' || value.kind === 'duration'));
}

export function queryDate(kind: MDateKind, milliseconds: number): MDate {
  if (kind === 'time') {
    if (!Number.isFinite(milliseconds) || milliseconds < 0 || milliseconds > millisecondsPerDay) {
      throw new Error('A time must be within a single day.');
    }
  } else {
    const year = new Date(milliseconds).getUTCFullYear();
    if (!(year >= 1 && year <= 9999)) throw new Error('A date must be between years 1 and 9999.');
  }
  return { kind, milliseconds };
}

export function queryDuration(milliseconds: number): MDuration {
  if (!Number.isFinite(milliseconds) || Math.abs(milliseconds) > 922_337_203_685_477.6) {
    throw new Error('The duration is outside the supported range.');
  }
  return { kind: 'duration', milliseconds };
}

export function calendarDate(year: number, month: number, day: number): MDate {
  if (![year, month, day].every(Number.isInteger) || year < 1 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) {
    throw new Error('Expected a valid calendar date.');
  }
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  if (date.getUTCMonth() !== month - 1) throw new Error('Expected a valid calendar date.');
  return queryDate('date', date.getTime());
}

export function clockTime(hours: number, minutes: number, seconds: number): MDate {
  if (!Number.isInteger(hours) || !Number.isInteger(minutes) || hours < 0 || hours > 24 || minutes < 0 || minutes > 59 || hours === 24 && (minutes !== 0 || seconds !== 0)
    || !Number.isFinite(seconds) || seconds < 0 || seconds >= 60) {
    throw new Error('Expected a valid time.');
  }
  return queryDate('time', ((hours * 60 + minutes) * 60 + seconds) * 1000);
}

export function clockMilliseconds(value: MDate): number {
  return value.milliseconds - Math.floor(value.milliseconds / millisecondsPerDay) * millisecondsPerDay;
}

function parseClock(value: string): MDate {
  const match = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?(?:\s*([AP]M))?$/i.exec(value);
  if (!match) throw new Error('Expected a time such as 14:30:00.');
  let hours = Number(match[1]);
  if (match[4]) {
    if (hours < 1 || hours > 12) throw new Error('Expected an hour from 1 to 12 with AM or PM.');
    hours = (hours % 12) + (match[4].toUpperCase() === 'PM' ? 12 : 0);
  }
  return clockTime(hours, Number(match[2]), Number(match[3] ?? 0));
}

let recentDateFieldOrder: { culture: string; parts: string[] } | undefined;

function parseCalendar(value: string, culture: string): MDate {
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(value);
  if (iso) return calendarDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const separated = /^(\d{1,4})([/.-])(\d{1,2})\2(\d{1,4})$/.exec(value);
  if (!separated) throw new Error('Expected an ISO or regional numeric date.');
  if (recentDateFieldOrder?.culture !== culture) {
    const locale = new Intl.DateTimeFormat(culture, { calendar: 'gregory', timeZone: 'UTC', year: 'numeric', month: 'numeric', day: 'numeric' });
    const fields = locale.formatToParts(new Date(Date.UTC(2006, 9, 24))).map(({ type }) => type).filter(type => type !== 'literal');
    recentDateFieldOrder = { culture, parts: fields };
  }
  const order = recentDateFieldOrder.parts;
  const parts = [separated[1], separated[3], separated[4]];
  const year = parts[order.indexOf('year')];
  if (year?.length !== 4) throw new Error('Enter a four-digit year.');
  return calendarDate(Number(year), Number(parts[order.indexOf('month')]), Number(parts[order.indexOf('day')]));
}

export function convertQueryDate(value: string | number | MDate, target: MDateKind, culture: string): MDate {
  if (typeof value === 'string') {
    const input = value.trim();
    if (target === 'time') return parseClock(input);
    const clock = /[T ](?=\d{1,2}:)/.exec(input);
    const date = parseCalendar(clock ? input.slice(0, clock.index) : input, culture);
    if (!clock) return queryDate(target, date.milliseconds);
    const time = parseClock(input.slice(clock.index + 1));
    return queryDate(target, date.milliseconds + (target === 'datetime' ? time.milliseconds : 0));
  }
  if (typeof value === 'number') {
    if (target === 'time') {
      if (value < 0 || value >= 1) throw new Error('A numeric time must be at least zero and less than one.');
      return queryDate('time', value * millisecondsPerDay);
    }
    const days = Math.trunc(value);
    const day = oleEpoch + days * millisecondsPerDay;
    if (day < firstNumericDate) throw new Error('Numeric dates begin on January 1, 0100.');
    return queryDate(target, day + (target === 'datetime' ? Math.abs(value - days) * millisecondsPerDay : 0));
  }
  if (value.kind === target) return value;
  if (value.kind === 'datetime') {
    if (target === 'time') return queryDate('time', clockMilliseconds(value));
    return queryDate('date', value.milliseconds - clockMilliseconds(value));
  }
  if (value.kind === 'date' && target === 'datetime') return queryDate('datetime', value.milliseconds);
  if (value.kind === 'time' && target === 'datetime') return queryDate('datetime', oleEpoch + value.milliseconds);
  throw new Error(`Value cannot be converted to ${target}.`);
}

export function queryTemporalNumber(value: MTemporal): number {
  if (value.kind === 'time' || value.kind === 'duration') return value.milliseconds / millisecondsPerDay;
  // OLE Automation stores the time portion of dates before its epoch as a negative fraction.
  const days = (value.milliseconds - oleEpoch) / millisecondsPerDay;
  return days < 0 ? 2 * Math.floor(days) - days : days;
}

export function worksheetTemporalCell(value: MTemporal, date1904: boolean): { value: number; format: string } {
  const formats: Record<MTemporal['kind'], string> = {
    date: 'yyyy-mm-dd', datetime: 'yyyy-mm-dd hh:mm:ss', time: 'hh:mm:ss', duration: '[h]:mm:ss',
  };
  if (value.kind === 'time' || value.kind === 'duration') {
    const format = value.kind === 'time' && value.milliseconds === millisecondsPerDay ? formats.duration : formats[value.kind];
    return { value: queryTemporalNumber(value), format };
  }
  const days = date1904 ? (value.milliseconds - excel1904Epoch) / millisecondsPerDay
    : (value.milliseconds - oleEpoch) / millisecondsPerDay - Number(value.milliseconds < excelLeapDayBoundary);
  return { value: days, format: formats[value.kind] };
}

export function queryTemporalText(value: MTemporal): string {
  if (value.kind === 'duration') {
    const total = Math.abs(value.milliseconds);
    const days = Math.floor(total / millisecondsPerDay);
    const clock = new Date(Math.floor(total % millisecondsPerDay)).toISOString().slice(11, 23).replace(/\.0+$/, '');
    return `${value.milliseconds < 0 ? '-' : ''}${days ? days + '.' : ''}${clock}`;
  }
  if (value.kind === 'time' && value.milliseconds === millisecondsPerDay) return '24:00:00';
  const iso = new Date(Math.floor(value.milliseconds)).toISOString();
  if (value.kind === 'date') return iso.slice(0, 10);
  const timestamp = iso.slice(0, -1).replace(/\.0+$/, '');
  return value.kind === 'datetime' ? timestamp : timestamp.slice(11);
}

export function addQueryMonths(value: MDate, count: number): MDate {
  if (!Number.isSafeInteger(count) || value.kind === 'time') throw new Error('Expected a date and a whole number of months.');
  const date = new Date(value.milliseconds);
  const day = date.getUTCDate();
  date.setUTCDate(1);
  date.setUTCMonth(date.getUTCMonth() + count);
  const end = new Date(date.getTime());
  end.setUTCMonth(date.getUTCMonth() + 1, 0);
  date.setUTCDate(Math.min(day, end.getUTCDate()));
  return queryDate(value.kind, date.getTime());
}
