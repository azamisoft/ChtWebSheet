// Reject days outside the workbook calendar before using JS Date. Fractions
// on the last day are valid times, not serials for the next year.
export function validCalendarSerial(serial, mac = false) {
  return Number.isFinite(serial) && serial >= 0 && serial < (mac ? 2957004 : 2958466);
}

// Use civil dates, never Date.parse (time zones and silent rollover differ
// between browsers). Use the locale only for genuinely ambiguous numbers.
const eras = [
  ["明治", "M", 18680908],
  ["大正", "T", 19120730],
  ["昭和", "S", 19261225],
  ["平成", "H", 19890108],
  ["令和", "R", 20190501],
];
const monthNames = "jan feb mar apr may jun jul aug sep oct nov dec".split(" ");
const fullNames =
  "january february march april may june july august september october november december".split(" ");
const shortYear = (y) => (y < 30 ? y + 2000 : y < 100 ? y + 1900 : y);
export function parseCalendar(text, locale) {
  const s = String(text)
    .normalize("NFKC")
    .trim()
    .replace(/[T ]\d{1,2}:[0-5]\d(?::[0-5]\d(?:\.\d+)?)?(?:Z|[+-]\d\d:?\d\d)?$/i, (s) =>
      Number(s.slice(1).split(":")[0]) < 24 ? "" : s,
    );
  let y, m, d;
  const jp = s.match(
    /^(明治|大正|昭和|平成|令和|[MTSHR])\s*(元|\d{1,2})[年./-]\s*(\d{1,2})[月./-]\s*(\d{1,2})日?$/i,
  );
  const iso =
    s.match(/^(\d{4})[年./-]\s*(\d{1,2})[月./-]\s*(\d{1,2})日?$/) || s.match(/^(\d{4})(\d\d)(\d\d)$/);
  const numeric = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/);
  if (jp) {
    const i = eras.findIndex(([name, initial]) => jp[1] === name || jp[1].toUpperCase() === initial);
    const start = eras[i][2];
    y = Math.trunc(start / 10000) + (jp[2] === "元" ? 1 : +jp[2]) - 1;
    m = +jp[3];
    d = +jp[4];
    const date = y * 10000 + m * 100 + d;
    if (date < start || date >= (eras[i + 1]?.[2] ?? Infinity)) return null;
  } else if (iso) {
    [, y, m, d] = iso.map(Number);
  } else if (numeric) {
    const first = new Intl.DateTimeFormat(locale)
      .formatToParts(new Date(2001, 1, 3))
      .find((p) => p.type !== "literal").type;
    const [a, b, c] = numeric.slice(1).map(Number);
    if (first === "year" && numeric[3].length === 2) {
      y = shortYear(a);
      m = b;
      d = c;
    } else {
      y = shortYear(c);
      [d, m] = a > 12 || (first === "day" && b <= 12) ? [a, b] : [b, a];
    }
  } else {
    const en =
      s.match(/^(\d{1,2})[\s-]+([A-Za-z]+)[,\s-]+(\d{2}|\d{4})$/) ||
      s.replace(/^([A-Za-z]+)\s+(\d{1,2}),?\s+/, "$2 $1 ").match(/^(\d{1,2}) ([A-Za-z]+) (\d{2}|\d{4})$/);
    if (!en) return null;
    m = monthNames.findIndex((a, i) => [a, fullNames[i]].includes(en[2].toLowerCase())) + 1;
    d = +en[1];
    y = shortYear(+en[3]);
  }
  if (
    y < 1900 ||
    y > 9999 ||
    m < 1 ||
    m > 12 ||
    d < 1 ||
    d > (y === 1900 && m === 2 ? 29 : new Date(Date.UTC(y, m, 0)).getUTCDate())
  )
    return null;
  return { year: y, month: m, day: d };
}
export function serialForCalendar({ year, month, day }, mac) {
  if (year === 1900 && month === 2 && day === 29) return mac ? NaN : 60;
  const serial = Date.UTC(year, month - 1, day) / 86400000 + 25569;
  return serial - (mac ? 1462 : serial <= 60 ? 1 : 0);
}

// Parse wall-clock fields separately. DATEVALUE drops the time, while
// comparisons and worksheet edits must preserve the fractional day.
export function parseClock(text) {
  const m = String(text)
    .trim()
    .match(/^(午前|午後)?\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*(AM?|PM?)?$/iu);
  if (!m || (m[1] && m[5])) return null;
  let hour = Number(m[2]);
  const minute = Number(m[3]),
    second = Number(m[4] ?? 0);
  if (minute >= 60 || second >= 60) return null;
  if (m[1] || m[5]) {
    if (hour < 1 || hour > 12) return null;
    hour = (hour % 12) + (m[1] === "午後" || /^P/i.test(m[5]) ? 12 : 0);
  } else if (hour >= 24) return null;
  return (hour * 3600 + minute * 60 + second) / 86400;
}

export function calendarLiteral(text, mac, locale) {
  const parsed = dateAndTime(text, locale);
  if (!parsed) return null;
  const { parts, fraction, clock } = parsed;
  const serial = (parts ? serialForCalendar(parts, mac) : 0) + fraction;
  return validCalendarSerial(serial, mac) ? { serial, clock, date: !!parts } : null;
}

// Keep the time component separate to avoid cancellation against a large
// day serial. TIMEVALUE ignores a valid date, not an arbitrary prefix.
export function dateAndTime(text, locale) {
  if (typeof text !== "string") return null;
  const time = parseClock(text);
  if (time != null) return { fraction: time, clock: true };
  const pair = text.match(
    /^(.+?)[T\s]+((?:午前|午後)?\s*\d{1,2}:\d{1,2}(?::\d{1,2}(?:\.\d+)?)?(?:\s*[AP]M?)?)(?:Z|[+-]\d\d:?\d\d)?$/iu,
  );
  const date = pair ? pair[1] : text;
  if (!/[./年\s-]/u.test(date)) return null;
  const parts = date.includes(":") ? null : parseCalendar(date, locale);
  const fraction = pair ? parseClock(pair[2]) : 0;
  if (!parts || fraction == null) return null;
  return { parts, fraction, clock: !!pair };
}

// Elapsed hours have no civil date and can cross midnight. An invalid
// minute or second must never roll over into a different hour.
export function parseDuration(input) {
  const m = /^([+-]?)(\d+):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?$/.exec(input);
  if (!m) return null;
  const hours=Number(m[2]), minutes=Number(m[3]), seconds=Number(m[4] ?? 0);
  if (minutes >= 60 || seconds >= 60 || !Number.isFinite(hours)) return null;
  const days=(hours*3600+minutes*60+seconds)/86400;
  return Number.isFinite(days) ? (m[1]==="-" ? -days : days) : null;
}

// Round once in the requested unit before splitting days, clock fields and
// fractions. Compensate only for the precision of the source serial at ties.
function exactSecond(serial, next) {
  const day = Math.floor(serial);
  const clock = next - day * 86400;
  if (next / 86400 === serial || day + clock / 86400 === serial) return true;
  // Some writers add the hour and minute fractions separately. Recreate
  // that representation exactly, without snapping nearby subsecond values.
  if (clock % 60 !== 0) return false;
  const h = Math.floor(clock / 3600) / 24, m = ((clock / 60) % 60) / 1440;
  return day + (h + m) === serial || day + h + m === serial;
}

export function roundedClock(serial, format) {
  const tokens = format.replace(/"[^"]*"|\\./g, " ");
  const seconds = tokens.match(/(?:\[s+\]|ss?)(?:\.(0{1,3}))?/i);
  const scale = 10 ** (seconds?.[1]?.length ?? 0);
  const ticks = serial * 86400 * scale;
  // An exact minute can land one float below a whole second (49/1440
  // is 2939.9999999999995 seconds). Only repair a truncation when the
  // candidate second maps back to the supplied serial. Preserve actual
  // subsecond inputs, including the instant immediately before midnight.
  const next = Math.ceil(ticks);
  const rounded = seconds
    ? Math.round(ticks + Math.abs(ticks) * Number.EPSILON)
    : exactSecond(serial, next)
      ? next
      : Math.floor(ticks);
  const whole = Math.floor(rounded / scale);
  return { seconds: whole, ms: (rounded - whole * scale) * (1000 / scale) };
}
