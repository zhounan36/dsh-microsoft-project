/**
 * 单位与日期：文档里的工期 / 日期写法 → Project 的分钟 / ISO；以及给人看的格式化。
 *
 * Project 的 Duration / Lag 单位是分钟（480 = 1 个 8h 工作日，实测）。文档允许写 5d / 10h / 2w / 3天 / 5个工作日，
 * 纯数字默认按「天」（defaultUnit 可改）。elapsed 单位（ed / 天 / eh / em）按日历时间换算：1 天 = 1440 分钟。
 */

const UNIT_TABLE = [
  { re: /^(个)?工作日|工作天|wd|d(ay)?s?$/iu, kind: "d" },
  { re: /^个?工时|h(ou)?r?s?$/iu, kind: "h" },
  { re: /^(个)?工作周|w(ee)?k?s?$/iu, kind: "w" },
  { re: /^(个)?工作月|mo(nth)?s?$/iu, kind: "mo" },
  { re: /^(个)?工作年|y(ea)?r?s?$/iu, kind: "y" },
  { re: /^分钟|m(in)?(ute)?s?$/iu, kind: "m" },
  { re: /^(个)?(日历)?(天|日)|ed(ay)?s?$/iu, kind: "ed" },
  { re: /^(日历)?小时|eh(ou)?r?s?$/iu, kind: "eh" },
  { re: /^(日历)?周|ew(ee)?k?s?$/iu, kind: "ew" },
  { re: /^(日历)?分钟|em(in)?(ute)?s?$/iu, kind: "em" },
];

export function defaultCalendar(minutesPerDay = 480, minutesPerWeek = 2400, daysPerMonth = 20) {
  return {
    minutesPerDay,
    minutesPerWeek,
    minutesPerMonth: minutesPerDay * daysPerMonth,
    daysPerMonth,
  };
}

/**
 * 把工期写法解析成分钟。解析不了返回 null。
 * @param {string|number} input
 * @param {{ minutesPerDay?: number, minutesPerWeek?: number, daysPerMonth?: number, defaultUnit?: 'd'|'h'|'w'|'m'|'mo' }} [calendar]
 */
export function parseDurationToMinutes(input, calendar = {}) {
  const cal = defaultCalendar(calendar.minutesPerDay ?? 480, calendar.minutesPerWeek ?? 2400, calendar.daysPerMonth ?? 20);
  if (input === null || input === undefined) return null;
  if (typeof input === "number") {
    if (!Number.isFinite(input)) return null;
    return scale(input, calendar.defaultUnit ?? "d", cal);
  }
  let text = String(input).trim();
  if (text === "") return null;
  text = text.replace(/[?？]$/u, "").trim(); // 「5 个工作日?」的问号是 Project 的「估计」标记
  if (/^(na|n\/a|-|—)$/iu.test(text)) return null;
  const match = text.match(/^([+-]?(?:\d+(?:\.\d+)?|\.\d+))\s*(.*)$/u);
  if (!match) return null;
  const amount = Number(match[1]);
  let unit = match[2].trim().toLowerCase().replace(/\s+/gu, "");
  if (unit === "") unit = calendar.defaultUnit ?? "d";
  const kind = classifyUnit(unit);
  if (!kind) return null;
  return scale(amount, kind, cal);
}

function classifyUnit(unit) {
  for (const entry of UNIT_TABLE) {
    if (entry.re.test(unit)) return entry.kind;
  }
  return null;
}

function scale(amount, kind, cal) {
  const day = cal.minutesPerDay;
  const week = cal.minutesPerWeek > 0 ? cal.minutesPerWeek : day * 5;
  const month = cal.minutesPerMonth > 0 ? cal.minutesPerMonth : day * cal.daysPerMonth;
  const year = month * 12;
  switch (kind) {
    case "m":
    case "em":
      return amount;
    case "h":
    case "eh":
      return amount * 60;
    case "d":
      return amount * day;
    case "ed":
      return amount * 1440;
    case "w":
      return amount * week;
    case "ew":
      return amount * 10080;
    case "mo":
      return amount * month;
    case "y":
      return amount * year;
    default:
      return null;
  }
}

/** 分钟 → 紧凑写法：能整除天用 d，其次 h，否则 m（0 → "0d"）。 */
export function formatMinutes(minutes, calendar = {}) {
  if (minutes === null || minutes === undefined || Number.isNaN(Number(minutes))) return "";
  const value = Number(minutes);
  if (value === 0) return "0d";
  const day = calendar.minutesPerDay ?? 480;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  if (abs % day === 0) return sign + trim(abs / day) + "d";
  if (abs % 60 === 0) return sign + trim(abs / 60) + "h";
  return sign + trim(abs) + "m";
}

function trim(number) {
  return Number.isInteger(number) ? String(number) : String(Number(number.toFixed(2)));
}

/** 日期写法 → ISO（YYYY-MM-DD 或 YYYY-MM-DDTHH:mm[:ss]）；解析不了返回 null。支持 Date 对象。 */
export function normalizeDateInput(input) {
  if (input === null || input === undefined) return null;
  if (input instanceof Date) {
    if (Number.isNaN(input.getTime())) return null;
    const pad = (n) => String(n).padStart(2, "0");
    const base = input.getFullYear() + "-" + pad(input.getMonth() + 1) + "-" + pad(input.getDate());
    return input.getHours() + input.getMinutes() + input.getSeconds() === 0 ? base : base + "T" + pad(input.getHours()) + ":" + pad(input.getMinutes()) + ":00";
  }
  let text = String(input).trim();
  if (text === "" || /^(na|n\/a|-|—)$/iu.test(text)) return null;
  text = text.replace(/[./]/gu, "-").replace(/年|月/gu, "-").replace(/日/u, "").replace(/\s+/gu, " ");
  let match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?(?:\s*(上午|下午|AM|PM))?$/iu);
  if (!match) {
    // Excel 序列号风格：20261208
    const compact = text.match(/^(\d{4})(\d{2})(\d{2})$/u);
    if (compact) return compact[1] + "-" + compact[2] + "-" + compact[3];
    return null;
  }
  const pad = (n) => String(n).padStart(2, "0");
  const base = match[1] + "-" + pad(match[2]) + "-" + pad(match[3]);
  if (!match[4]) return base;
  let hour = Number(match[4]);
  const meridiem = (match[6] ?? "").toLowerCase();
  if (meridiem === "下午" || meridiem === "pm") hour = hour < 12 ? hour + 12 : hour;
  if ((meridiem === "上午" || meridiem === "am") && hour === 12) hour = 0;
  return base + "T" + pad(hour) + ":" + match[5] + ":00";
}

/** ISO → 表格里看的「2026-12-08 08:00」；空值 → "—"。 */
export function formatDateTime(iso, { keepSeconds = false } = {}) {
  if (!iso) return "";
  const match = String(iso).match(/^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2})(?::\d{2})?)?/u);
  if (!match) return String(iso);
  if (!match[2]) return match[1];
  return match[1] + " " + match[2] + (keepSeconds && iso.length > 16 ? ":00" : "");
}

export function isBlank(value) {
  return value === null || value === undefined || (typeof value === "string" && value.trim() === "");
}

/** 各种「是 / 否」写法 → boolean；认不出返回 null。 */
export function parseBoolean(input) {
  if (typeof input === "boolean") return input;
  if (typeof input === "number") return input !== 0;
  if (isBlank(input)) return null;
  const text = String(input).trim().toLowerCase();
  if (/^(y|yes|true|1|是|√|✓|✔|milestone|里程碑)$/u.test(text)) return true;
  if (/^(n|no|false|0|否|×|✗|✘|-)$/u.test(text)) return false;
  return null;
}

/** ISO8601 工期（PT#H#M#S）→ 分钟；认不出返回 null。 */
export function isoDurationToMinutes(text) {
  if (typeof text !== "string") return null;
  const match = text.match(/^P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?$/u);
  if (!match) return null;
  const days = Number(match[1] ?? 0);
  const hours = Number(match[2] ?? 0);
  const minutes = Number(match[3] ?? 0);
  const seconds = Number(match[4] ?? 0);
  return Math.round(days * 1440 + hours * 60 + minutes + seconds / 60);
}
