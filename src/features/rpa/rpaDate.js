export function rpaDate(value, date1904 = false) {
  if (value instanceof Date) {
    return Number.isFinite(value.getTime())
      ? value.getTime()
      : null;
  }

  const s = String(value ?? '').trim()
    .replace(/^(\d{1,2}),(\d{1,2}),(\d{4})(?=\s|T|$)/, '$1.$2.$3'); // QDT: comma dates

  if (!s) return null;

  if (/^\d+(?:\.\d+)?$/.test(s)) {
    const n = Math.round(
      (Number(s) - (date1904 ? 24107 : 25569))
      * 86400000
    );

    return Number.isFinite(new Date(n).getTime())
      ? n
      : null;
  }

  const d = s.match(
    /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
  );

  const iso = s.match(
    /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?Z?)?$/
  );

  if (!d && !iso) return null;

  const [y,m,day,h,min,sec] = d
    ? [
        +d[3], +d[2], +d[1],
        +(d[4] || 0),
        +(d[5] || 0),
        +(d[6] || 0)
      ]
    : [
        +iso[1], +iso[2], +iso[3],
        +(iso[4] || 0),
        +(iso[5] || 0),
        +(iso[6] || 0)
      ];

  const n = Date.UTC(y,m-1,day,h,min,sec);
  const check = new Date(n);

  return (
    check.getUTCFullYear() === y &&
    check.getUTCMonth() === m-1 &&
    check.getUTCDate() === day &&
    h < 24 &&
    min < 60 &&
    sec < 60
  ) ? n : null;
}

export function rpaDay(value, date1904 = false) {
  const ms = rpaDate(value,date1904);

  return ms == null
    ? ''
    : new Date(ms).toISOString().slice(0,10);
}
