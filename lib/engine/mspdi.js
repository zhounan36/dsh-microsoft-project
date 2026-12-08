/**
 * MSPDI（Microsoft Project XML，http://schemas.microsoft.com/project）→ 统一模型。
 *
 * MPXJ 写出来的 MSPDI 实测要点（见 scratch/probe 记录）：
 *   - UID=0 / ID=0 那一行是工程摘要行，要跳过；Assignments 里 ResourceUID=-65535 的是「无资源占位」，也要跳过。
 *   - Duration / Work / Slack 是 ISO8601（PT8H0M0S）；LinkLag 是「十分之一分钟」，LagFormat 19/20 表示百分比。
 *   - 成本类字段（Cost / StandardRate 以外的 CostPerUse / FixedCost / BaselineCost ...）是「分」——要 ÷100；
 *     StandardRate / OvertimeRate 本身是原值（按 StandardRateFormat 的单位）。
 *   - 资源 Type：0=材料，1=工时，2=成本。链接 Type：0=FF，1=FS，2=SF，3=SS。
 *   - 自定义字段用 FieldID 对，工程级 <ExtendedAttributes> 给出 FieldID→FieldName（Text1 之类），没有 Alias 时按常见区间兜底。
 */
import { XMLParser } from "fast-xml-parser";
import { isoDurationToMinutes } from "./units.js";

const LINK_TYPES = ["FF", "FS", "SF", "SS"];
const RESOURCE_TYPES = ["material", "work", "cost"];
const TASK_TYPES = ["fixedUnits", "fixedDuration", "fixedWork"];
export const CONSTRAINT_NAMES = ["越早越好", "越晚越好", "必须开始于", "必须完成于", "不得早于…开始", "不得晚于…开始", "不得早于…完成", "不得晚于…完成"];
export const CONSTRAINT_CODES_EN = ["ASAP", "ALAP", "MSO", "MFO", "SNET", "SNLT", "FNET", "FNLT"];

// 常见自定义字段的 FieldID 区间（工程级映射缺项时兜底）
const FIELD_RANGES = [
  [188743731, 30, "Text"],
  [188743767, 20, "Number"],
  [188743752, 20, "Flag"],
  [188743945, 10, "Date"],
  [188743783, 10, "Duration"],
  [188743786, 10, "Cost"],
  [188743798, 10, "Start"],
  [188743771, 10, "Finish"],
];

const ARRAY_TAGS = new Set(["Task", "Resource", "Assignment", "PredecessorLink", "ExtendedAttribute", "Baseline", "Calendar", "WeekDay", "TimePeriod", "WorkingTime", "Rate"]);

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@",
  isArray: (name) => ARRAY_TAGS.has(name),
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: true,
  processEntities: true,
});

const asArray = (value) => (value === undefined || value === null ? [] : Array.isArray(value) ? value : [value]);
const text = (value) => (value === undefined || value === null ? "" : typeof value === "object" ? (value["#text"] ?? "") : String(value));
const num = (value) => {
  const t = text(value).trim();
  if (t === "" || /^na$/iu.test(t)) return null;
  const n = Number(t);
  return Number.isFinite(n) ? n : null;
};
const int = (value) => {
  const n = num(value);
  return n === null ? null : Math.round(n);
};
const bool = (value) => {
  const t = text(value).trim().toLowerCase();
  return t === "1" || t === "true";
};
const money = (value) => {
  const n = num(value);
  return n === null ? null : n / 100;
};
const minutes = (value) => isoDurationToMinutes(text(value));
const iso = (value) => {
  const t = text(value).trim();
  return t === "" || /^na$/iu.test(t) ? null : t;
};

function fieldNameFor(fieldId, explicit) {
  const t = text(explicit).trim();
  if (t !== "") {
    const match = t.match(/^(Text|Number|Flag|Date|Duration|Cost|Start|Finish|Outline Code)\s*(\d{1,2})$/iu);
    if (match) return match[1].replace(/outline code/iu, "OutlineCode").replace(/^./u, (c) => c.toUpperCase()) + match[2];
    return t;
  }
  const id = Number(fieldId);
  for (const [base, count, prefix] of FIELD_RANGES) {
    if (id >= base && id < base + count) return prefix + (id - base + 1);
  }
  return null;
}

function convertCustomValue(name, raw, extras) {
  const t = text(raw).trim();
  if (t === "") return undefined;
  if (/^Duration/u.test(name)) return extras.DurationFormat === "19" || extras.DurationFormat === "20" ? t : minutes(t);
  if (/^Cost/u.test(name)) return money(t);
  if (/^(Date|Start|Finish)/u.test(name)) return iso(t);
  if (/^Flag/u.test(name)) return bool(t);
  if (/^Number/u.test(name)) return num(t);
  return t;
}

export function parseMspdi(xml) {
  let doc;
  try {
    doc = parser.parse(xml);
  } catch (error) {
    throw new Error("MSPDI XML 解析失败：" + (error?.message ?? String(error)));
  }
  const root = asArray(doc?.Project)[0];
  if (!root) throw new Error("不是 MSPDI：根元素不是 <Project>");
  return buildModel(root);
}

export function buildModel(root) {
  // 工程级自定义字段映射
  const fieldMap = {};
  for (const ext of asArray(root.ExtendedAttributes?.ExtendedAttribute)) {
    const name = fieldNameFor(ext.FieldID, ext.FieldName);
    if (!name) continue;
    fieldMap[name] = { id: text(ext.FieldID), alias: text(ext.Alias).trim(), name };
  }

  const calendarNames = asArray(root.Calendars?.Calendar).map((cal) => ({
    uid: int(cal.UID),
    name: text(cal.Name),
    isBase: bool(cal.IsBaseCalendar),
  }));

  const tasks = [];
  const byUid = new Map();
  for (const raw of asArray(root.Tasks?.Task)) {
    const uid = int(raw.UID);
    if (uid === null || uid === 0 || int(raw.ID) === 0) continue;
    const custom = {};
    for (const ext of asArray(raw.ExtendedAttribute)) {
      const meta = Object.values(fieldMap).find((entry) => entry.id === text(ext.FieldID));
      const fieldName = meta ? meta.name : fieldNameFor(ext.FieldID, "");
      if (!fieldName) continue;
      const value = convertCustomValue(fieldName, ext.Value, { DurationFormat: text(ext.DurationFormat) });
      if (value !== undefined) custom[fieldName] = value;
    }
    const predecessors = asArray(raw.PredecessorLink).map((link) => {
      const lagFormat = int(link.LagFormat);
      const linkLag = num(link.LinkLag) ?? 0;
      const isPercent = lagFormat === 19 || lagFormat === 20;
      return {
        uid: int(link.PredecessorUID),
        type: LINK_TYPES[int(link.Type) ?? 1] ?? "FS",
        lagMinutes: isPercent ? 0 : Math.round(linkLag / 10),
        lagPercent: isPercent ? linkLag : null,
      };
    });
    const durationMinutes = minutes(raw.Duration) ?? 0;
    const task = {
      uid,
      id: int(raw.ID),
      guid: text(raw.GUID).trim() || null,
      wbs: text(raw.OutlineNumber).trim() || text(raw.WBS).trim(),
      outlineLevel: int(raw.OutlineLevel) ?? 1,
      name: text(raw.Name),
      active: raw.Active === undefined ? true : bool(raw.Active),
      manuallyScheduled: bool(raw.Manual),
      taskType: TASK_TYPES[int(raw.Type) ?? 0] ?? "fixedUnits",
      summary: bool(raw.Summary),
      milestone: bool(raw.Milestone),
      estimated: bool(raw.Estimated),
      recurring: bool(raw.Recurring),
      critical: bool(raw.Critical),
      overAllocated: bool(raw.OverAllocated),
      priority: int(raw.Priority) ?? 500,
      durationMinutes,
      durationFormat: int(raw.DurationFormat),
      remainingDurationMinutes: minutes(raw.RemainingDuration),
      start: iso(raw.Start),
      finish: iso(raw.Finish),
      scheduledStart: iso(raw.ScheduledStart) ?? iso(raw.Start),
      scheduledFinish: iso(raw.ScheduledFinish) ?? iso(raw.Finish),
      earlyStart: iso(raw.EarlyStart),
      earlyFinish: iso(raw.EarlyFinish),
      lateStart: iso(raw.LateStart),
      lateFinish: iso(raw.LateFinish),
      freeSlackMinutes: raw.FreeSlack === undefined ? null : Math.round((num(raw.FreeSlack) ?? 0) / 10),
      totalSlackMinutes: raw.TotalSlack === undefined ? null : Math.round((num(raw.TotalSlack) ?? 0) / 10),
      percentComplete: int(raw.PercentComplete) ?? 0,
      percentWorkComplete: int(raw.PercentWorkComplete) ?? 0,
      actualStart: iso(raw.ActualStart),
      actualFinish: iso(raw.ActualFinish),
      stop: iso(raw.Stop),
      resume: iso(raw.Resume),
      deadline: iso(raw.Deadline),
      constraintType: int(raw.ConstraintType) ?? 0,
      constraintDate: iso(raw.ConstraintDate),
      calendarUid: int(raw.CalendarUID),
      cost: money(raw.Cost),
      actualCost: money(raw.ActualCost),
      remainingCost: money(raw.RemainingCost),
      fixedCost: money(raw.FixedCost),
      workMinutes: minutes(raw.Work),
      actualWorkMinutes: minutes(raw.ActualWork),
      remainingWorkMinutes: minutes(raw.RemainingWork),
      notes: text(raw.Notes),
      contact: text(raw.Contact),
      hyperlink: text(raw.Hyperlink),
      hyperlinkAddress: text(raw.HyperlinkAddress),
      createDate: iso(raw.CreateDate),
      predecessors,
      resourceNames: "",
      resources: [],
      custom,
    };
    tasks.push(task);
    byUid.set(uid, task);
  }

  const resources = [];
  const resourceByUid = new Map();
  for (const raw of asArray(root.Resources?.Resource)) {
    const uid = int(raw.UID);
    if (uid === null || uid === 0 || int(raw.ID) === 0) continue;
    const custom = {};
    for (const ext of asArray(raw.ExtendedAttribute)) {
      const meta = Object.values(fieldMap).find((entry) => entry.id === text(ext.FieldID));
      const fieldName = meta ? meta.name : fieldNameFor(ext.FieldID, "");
      if (!fieldName) continue;
      const value = convertCustomValue(fieldName, ext.Value, {});
      if (value !== undefined) custom[fieldName] = value;
    }
    const resource = {
      uid,
      id: int(raw.ID),
      guid: text(raw.GUID).trim() || null,
      name: text(raw.Name),
      type: RESOURCE_TYPES[int(raw.Type) ?? 1] ?? "work",
      active: raw.Active === undefined ? true : bool(raw.Active),
      initials: text(raw.Initials),
      group: text(raw.Group),
      maxUnits: num(raw.MaxUnits),
      peakUnits: num(raw.PeakUnits),
      standardRate: num(raw.StandardRate),
      standardRateFormat: int(raw.StandardRateFormat),
      overtimeRate: num(raw.OvertimeRate),
      costPerUse: money(raw.CostPerUse),
      cost: money(raw.Cost),
      workMinutes: minutes(raw.Work),
      actualWorkMinutes: minutes(raw.ActualWork),
      percentWorkComplete: int(raw.PercentWorkComplete) ?? 0,
      accrueAt: int(raw.AccrueAt),
      email: text(raw.EmailAddress),
      notes: text(raw.Notes),
      availableFrom: iso(raw.AvailableFrom),
      availableTo: iso(raw.AvailableTo),
      custom,
    };
    resources.push(resource);
    resourceByUid.set(uid, resource);
  }

  const assignments = [];
  for (const raw of asArray(root.Assignments?.Assignment)) {
    const taskUid = int(raw.TaskUID);
    const resourceUid = int(raw.ResourceUID);
    if (taskUid === null || resourceUid === null || resourceUid < 0) continue;
    const task = byUid.get(taskUid);
    const resource = resourceByUid.get(resourceUid);
    const assignment = {
      uid: int(raw.UID),
      taskUid,
      taskName: task?.name ?? "",
      resourceUid,
      resourceName: resource?.name ?? "",
      units: num(raw.Units),
      workMinutes: minutes(raw.Work),
      actualWorkMinutes: minutes(raw.ActualWork),
      remainingWorkMinutes: minutes(raw.RemainingWork),
      cost: money(raw.Cost),
      actualCost: money(raw.ActualCost),
      start: iso(raw.Start),
      finish: iso(raw.Finish),
      percentWorkComplete: int(raw.PercentWorkComplete) ?? 0,
    };
    assignments.push(assignment);
    if (task && resource) {
      task.resources.push({ uid: resourceUid, name: resource.name, units: assignment.units });
    }
  }
  for (const task of tasks) {
    task.resourceNames = task.resources.map((entry) => (entry.units !== null && entry.units !== 1 ? entry.name + "[" + Math.round(entry.units * 100) + "%]" : entry.name)).join(",");
    for (const link of task.predecessors) {
      const pred = byUid.get(link.uid);
      link.id = pred?.id ?? null;
      link.name = pred?.name ?? "";
      link.wbs = pred?.wbs ?? "";
    }
    task.predecessorText = task.predecessors
      .map((link) => (link.id === null ? "?" : link.id) + link.type + formatLag(link))
      .join(",");
  }

  // 父任务（按大纲层级回溯）
  const stack = [];
  for (const task of tasks) {
    while (stack.length > 0 && stack[stack.length - 1].outlineLevel >= task.outlineLevel) stack.pop();
    task.parentUid = stack.length > 0 ? stack[stack.length - 1].uid : null;
    stack.push(task);
  }

  const summaryRow = asArray(root.Tasks?.Task).find((raw) => int(raw.UID) === 0);
  const project = {
    name: text(root.Name),
    title: text(root.Title),
    subject: text(root.Subject),
    category: text(root.Category),
    company: text(root.Company),
    manager: text(root.Manager),
    author: text(root.Author),
    keywords: text(root.Keywords),
    comments: text(root.Notes),
    creationDate: iso(root.CreationDate),
    lastSaved: iso(root.LastSaved),
    revision: int(root.Revision),
    scheduleFromStart: bool(root.ScheduleFromStart),
    startDate: iso(root.StartDate),
    finishDate: iso(root.FinishDate),
    statusDate: iso(root.StatusDate),
    currentDate: iso(root.CurrentDate),
    minutesPerDay: int(root.MinutesPerDay) ?? 480,
    minutesPerWeek: int(root.MinutesPerWeek) ?? 2400,
    daysPerMonth: int(root.DaysPerMonth) ?? 20,
    defaultStartTime: text(root.DefaultStartTime),
    defaultFinishTime: text(root.DefaultFinishTime),
    currencyCode: text(root.CurrencyCode),
    currencySymbol: text(root.CurrencySymbol),
    currencyDigits: int(root.CurrencyDigits) ?? 2,
    defaultDurationUnits: text(root.DurationFormat),
    calendarUid: int(root.CalendarUID),
    calendars: calendarNames,
    summaryPercentComplete: summaryRow ? int(summaryRow.PercentComplete) ?? null : null,
    summaryDurationMinutes: summaryRow ? minutes(summaryRow.Duration) : null,
    summaryCost: summaryRow ? money(summaryRow.Cost) : null,
  };

  return {
    schema: "dsh-msproject/model@1",
    source: { format: text(root.SaveVersion) ? "MSPDI" : "MSPDI" },
    project,
    tasks,
    resources,
    assignments,
    customFields: Object.values(fieldMap),
  };
}

function formatLag(link) {
  if (link.lagPercent !== null && link.lagPercent !== undefined) return (link.lagPercent >= 0 ? "+" : "") + link.lagPercent + "%";
  if (!link.lagMinutes) return "";
  const abs = Math.abs(link.lagMinutes);
  const sign = link.lagMinutes > 0 ? "+" : "-";
  const value = abs % 480 === 0 ? abs / 480 + "d" : abs % 60 === 0 ? abs / 60 + "h" : abs + "m";
  return sign + value;
}
