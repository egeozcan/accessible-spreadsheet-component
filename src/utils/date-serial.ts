/**
 * Date serial numbers: days since 1899-12-30, the fraction being the time of
 * day. Everything is UTC arithmetic, so daylight saving and historical
 * timezone offsets never shift a result.
 */

/** Milliseconds timestamp of the date-serial epoch (serial 0 = 1899-12-30), in UTC. */
export const DATE_SERIAL_EPOCH_MS = Date.UTC(1899, 11, 30);
export const MS_PER_DAY = 86_400_000;

/**
 * Convert a date serial number (days since 1899-12-30; the fraction is the
 * time of day) to a `Date` whose UTC fields hold the wall-clock date and time.
 * Read it with `getUTCFullYear()`, `getUTCHours()`, etc.
 *
 * @param serial - Date serial number
 * @returns The corresponding date, truncated to the second
 */
export function dateSerialToDate(serial: number): Date {
  // Round to the millisecond to absorb float drift (0.75 → exactly 18:00),
  // then truncate to the second so 23:59:59.9 never displays as the next day.
  const ms = Math.round(serial * MS_PER_DAY);
  return new Date(DATE_SERIAL_EPOCH_MS + Math.floor(ms / 1000) * 1000);
}

/**
 * Convert wall-clock date/time fields to a date serial number. Uses UTC
 * arithmetic so daylight-saving and historical timezone offsets never shift
 * the result.
 *
 * @param year - Full year (e.g. 2024; 0-99 are not remapped)
 * @param month - 0-indexed month
 * @param day - Day of month (overflow rolls into the next month)
 * @param hours - Hours (default 0)
 * @param minutes - Minutes (default 0)
 * @param seconds - Seconds (default 0)
 * @returns The date serial number
 */
export function dateToSerial(
  year: number,
  month: number,
  day: number,
  hours = 0,
  minutes = 0,
  seconds = 0
): number {
  const d = new Date(0);
  d.setUTCFullYear(year, month, day);
  d.setUTCHours(hours, minutes, seconds, 0);
  return (d.getTime() - DATE_SERIAL_EPOCH_MS) / MS_PER_DAY;
}

let read = { minute: NaN, serial: 0 };

/** Today as a date serial number. Asked for each cell with a conditional format, so it is worked out once a minute. */
export function todaySerial(): number {
  const minute = Math.floor(Date.now() / 60_000);
  if (minute !== read.minute) {
    const d = new Date();
    read = { minute, serial: dateToSerial(d.getFullYear(), d.getMonth(), d.getDate()) };
  }
  return read.serial;
}
