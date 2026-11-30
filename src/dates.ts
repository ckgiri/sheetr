// Conversions between JavaScript dates and Excel serial numbers.

const MS_PER_DAY = 86_400_000;
const EPOCH_1900 = 25569; // serial number of 1970-01-01 in the 1900 date system
const EPOCH_1904 = 24107; // serial number of 1970-01-01 in the 1904 date system

/** The parts of a date that Excel stores, read as local time or UTC. */
function wallClockMs(d: Date, utc: boolean): number {
  if (utc) return d.getTime();
  return Date.UTC(
    d.getFullYear(),
    d.getMonth(),
    d.getDate(),
    d.getHours(),
    d.getMinutes(),
    d.getSeconds(),
    d.getMilliseconds(),
  );
}

/**
 * Converts a date to an Excel serial number (1900 date system).
 * Returns null for dates Excel can't show: before 1900-01-01 or after 9999-12-31.
 */
export function dateToSerial(d: Date, utc: boolean): number | null {
  const year = utc ? d.getUTCFullYear() : d.getFullYear();
  if (year < 1900 || year > 9999) return null;
  const serial = wallClockMs(d, utc) / MS_PER_DAY + EPOCH_1900;
  // Excel treats 1900 as a leap year, so dates before 1900-03-01 are one lower.
  return serial < 61 ? serial - 1 : serial;
}

/** True when the date has no time part (in local time or UTC). */
export function isDateOnly(d: Date, utc: boolean): boolean {
  return wallClockMs(d, utc) % MS_PER_DAY === 0;
}

/** Converts an Excel serial number to a Date. */
export function serialToDate(serial: number, utc: boolean, date1904: boolean): Date {
  let ms: number;
  if (date1904) {
    ms = Math.round((serial - EPOCH_1904) * MS_PER_DAY);
  } else {
    const s = serial >= 1 && serial < 61 ? serial + 1 : serial;
    ms = Math.round((s - EPOCH_1900) * MS_PER_DAY);
  }
  if (utc) return new Date(ms);
  const u = new Date(ms);
  const local = new Date(
    u.getUTCFullYear(),
    u.getUTCMonth(),
    u.getUTCDate(),
    u.getUTCHours(),
    u.getUTCMinutes(),
    u.getUTCSeconds(),
    u.getUTCMilliseconds(),
  );
  return local;
}

const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);

/** True when a number format shows a date or time. */
export function isDateFormat(id: number, code: string | undefined): boolean {
  if (BUILTIN_DATE_FORMATS.has(id)) return true;
  if (!code) return false;
  // Elapsed-time formats such as [h]:mm show durations, so keep them as numbers.
  if (/\[[hms]+\]/i.test(code)) return false;
  const stripped = code
    .replace(/"[^"]*"/g, "") // quoted text
    .replace(/\\./g, "") // escaped characters
    .replace(/[_*]./g, "") // spacing and fill characters
    .replace(/\[[^\]]*\]/g, ""); // colors, conditions, locales
  // Only the first section matters for positive numbers.
  const first = stripped.split(";")[0] ?? "";
  return /[dmyhs]/i.test(first) && !/^\s*general\s*$/i.test(first);
}
