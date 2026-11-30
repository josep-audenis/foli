/**
 * Numbers as a chart shows them (Phase 40, ADR-0022): Excel's number format codes that charts
 * use, for `@folijs/docx` (categories read from a chart part) and the view (axis and data labels).
 */

/** A code's pieces: its own (placeholders, date tokens) and the text it shows as it is. */
type Piece = { code: string } | { text: string };

function pieces(section: string): Piece[] {
  const out: Piece[] = [];
  const re = /"([^"]*)"|\\(.)|\[[^\]]*\]|([^"\\[]+)/g;
  for (let m = re.exec(section); m; m = re.exec(section)) {
    if (m[1] !== undefined) out.push({ text: m[1] });
    else if (m[2] !== undefined) out.push({ text: m[2] });
    else if (m[3] !== undefined) out.push({ code: m[3] });
    // Elapsed time (`[h]`, `[mm]`): its token; colors, conditions and locales (`[Red]`, `[>100]`,
    // `[$-409]`) are not shown.
    else if (/^\[(h+|m+|s+)\]$/i.test(m[0])) out.push({ code: m[0] });
  }
  return out;
}

/** A language tag `Intl` takes; undefined for one it would throw on. */
function locale(lang: string | undefined): string {
  if (!lang) return "en-US";
  try {
    return Intl.getCanonicalLocales(lang)[0] ?? "en-US";
  } catch {
    return "en-US";
  }
}

/**
 * `value` as a number format code (Excel's) shows it, for the codes charts use: General, fixed
 * decimals (`0.0`), thousands (`#,##0`, a trailing comma dividing by a thousand), percent
 * (`0%`), dates and times (`m/d/yyyy`, `mmm-yy`, `h:mm`), quoted text, and the sections for
 * negative numbers and zero. Others (scientific `0.00E+00`, fractions) as General. `lang` gives
 * the decimal and group separators. Never throws: what a code cannot show is shown as General.
 */
export function formatChartNumber(value: number, code: string, lang?: string): string {
  try {
    return formatted(value, code, lang);
  } catch {
    return Number.isFinite(value) ? general(value, "en-US") : String(value);
  }
}

function formatted(value: number, code: string, lang?: string): string {
  if (!Number.isFinite(value)) return String(value);
  const sections = code.split(";");
  const negative = value < 0 && sections.length > 1;
  const zero = value === 0 && sections.length > 2;
  const parts = pieces(sections[zero ? 2 : negative ? 1 : 0] ?? "General");
  const bare = parts.map((p) => ("code" in p ? p.code : "")).join("");
  const abs = negative ? -value : value;
  const tag = locale(lang);
  // Scientific notation and fractions: shown as General.
  if (/E[+-]|\?\/|#\//i.test(bare)) return general(value, tag);
  if (/General/i.test(bare) || !bare.trim()) {
    const shown = /General/i.test(bare) ? general(value, tag) : "";
    return parts.map((p) => ("code" in p ? p.code.replace(/General/i, shown) : p.text)).join("");
  }
  if (/[dmyhs]/i.test(bare)) return formatDate(abs, parts, tag);
  const fixed = /0(?:\.(0+))?/.exec(bare) ?? /#(?:\.(#+))?/.exec(bare);
  if (!fixed) return general(value, tag);
  // Intl takes 100 at most; a chart shows no more than 20.
  const decimals = Math.min(fixed[1]?.length ?? 0, 20);
  const percent = bare.includes("%");
  const grouped = /[#0],[#0]/.test(bare);
  // Commas after the last placeholder: thousands, millions…
  const scaled = /[#0.]+(,+)(?![#0])/.exec(bare)?.[1]?.length ?? 0;
  const text = new Intl.NumberFormat(tag, {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
    useGrouping: grouped,
  }).format((percent ? abs * 100 : abs) / 1000 ** scaled);
  let done = false;
  return parts
    .map((p) => {
      if (!("code" in p)) return p.text;
      if (done) return p.code.replace(/[#0,.?]+/g, "");
      if (!/[#0]/.test(p.code)) return p.code;
      done = true;
      const run = /[#0,.?]+/.exec(p.code) as RegExpExecArray;
      const after = p.code.slice(run.index + run[0].length).replace(/[#0,.?]+/g, "");
      return p.code.slice(0, run.index) + text + after;
    })
    .join("");
}

/** General: up to eleven significant digits, no grouping, as Excel shows a number. */
function general(value: number, tag: string): string {
  if (value !== 0 && (Math.abs(value) >= 1e11 || Math.abs(value) < 1e-4)) {
    const [mantissa, exponent = "0"] = value.toExponential(5).split("e");
    const sign = exponent.startsWith("-") ? "-" : "+";
    const digits = new Intl.NumberFormat(tag, { maximumFractionDigits: 5 }).format(
      Number(mantissa),
    );
    return `${digits}E${sign}${exponent.replace(/^[+-]/, "").padStart(2, "0")}`;
  }
  return new Intl.NumberFormat(tag, { maximumSignificantDigits: 11, useGrouping: false }).format(
    value,
  );
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const FULL = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/** An Excel date serial (1900 system) in a date code's tokens; quoted text as it is. */
function formatDate(serial: number, parts: Piece[], tag: string): string {
  const date = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400_000));
  if (!Number.isFinite(date.getTime())) return general(serial, tag);
  // A 12-hour clock when the code says AM/PM or A/P.
  const twelve = parts.some((p) => "code" in p && /AM\/PM|A\/P/i.test(p.code));
  const y = date.getUTCFullYear();
  const m = date.getUTCMonth();
  const d = date.getUTCDate();
  const two = (n: number) => String(n).padStart(2, "0");
  let afterHour = false;
  const hours = date.getUTCHours();
  const token = (t: string, at: number, code: string): string => {
    const lower = t.toLowerCase();
    if (lower === "am/pm") return hours < 12 ? "AM" : "PM";
    // Elapsed time (`[h]`): the whole of it, not the time of day.
    if (lower.startsWith("[")) {
      const per = lower[1] === "h" ? 24 : lower[1] === "m" ? 1440 : 86_400;
      if (lower[1] === "h") afterHour = true;
      return String(Math.floor(serial * per + 1e-9)).padStart(lower.length - 2, "0");
    }
    if (lower === "a/p") return hours < 12 ? "A" : "P";
    // `m` after an hour, or before seconds, is minutes.
    const beforeSeconds = /^[^a-z]*s/i.test(code.slice(at + t.length));
    if ((lower === "m" || lower === "mm") && (afterHour || beforeSeconds)) {
      afterHour = false;
      return lower === "mm" ? two(date.getUTCMinutes()) : String(date.getUTCMinutes());
    }
    switch (lower) {
      case "yyyy":
        return String(y);
      case "yy":
        return two(y % 100);
      case "mmmm":
        return FULL[m] as string;
      case "mmm":
        return MONTHS[m] as string;
      case "mm":
        return two(m + 1);
      case "m":
        return String(m + 1);
      case "dddd":
        return DAYS[date.getUTCDay()] as string;
      case "ddd":
        return (DAYS[date.getUTCDay()] as string).slice(0, 3);
      case "dd":
        return two(d);
      case "d":
        return String(d);
      case "hh":
      case "h":
        afterHour = true;
        {
          const shown = twelve ? ((hours + 11) % 12) + 1 : hours;
          return lower === "hh" ? two(shown) : String(shown);
        }
      case "ss":
        return two(date.getUTCSeconds());
      default:
        return String(date.getUTCSeconds());
    }
  };
  return parts
    .map((p) =>
      "code" in p
        ? p.code.replace(
            /\[(?:h+|m+|s+)\]|AM\/PM|A\/P|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s/gi,
            token,
          )
        : p.text,
    )
    .join("");
}
