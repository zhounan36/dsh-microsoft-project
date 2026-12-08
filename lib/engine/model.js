/**
 * 统一模型 + 读取编排 + 渲染。
 *
 * 两条读取通道产出同一个模型形状（schema dsh-msproject/model@1）：
 *   mpxj —— MPXJ 原生转换器 → MSPDI → mspdi.js（不需要装 Project，快）；
 *   com  —— Project COM 直接读（能读到 Project 里已打开但未保存的工程，也是 mpxj 认不出的格式时的兜底）。
 */
import { existsSync, readFileSync, writeFileSync, mkdirSync } from "node:fs";
import { dirname, extname, resolve as resolvePath } from "node:path";
import { convertToMspdi, resolveMpxjBinary } from "./mpxj.js";
import { parseMspdi } from "./mspdi.js";
import { runBridge } from "./ps-runner.js";
import { formatDateTime, formatMinutes, isBlank } from "./units.js";

const CONSTRAINT_CODES_EN = ["ASAP", "ALAP", "MSO", "MFO", "SNET", "SNLT", "FNET", "FNLT"];

/** COM 读出来的快照（scripts/msproject.ps1 的 read 结果）→ 统一模型。 */
export function normalizeComRead(snapshot, { file, attached }) {
  const p = snapshot.project ?? {};
  const resourceByUid = new Map();
  const resources = (snapshot.resources ?? []).map((r) => {
    const entry = {
      uid: r.uid,
      id: r.id,
      guid: null,
      name: r.name,
      type: r.type ?? "work",
      active: true,
      initials: r.initials ?? "",
      group: r.group ?? "",
      maxUnits: r.maxUnits ?? null,
      peakUnits: null,
      standardRate: parseRateAmount(r.standardRate),
      standardRateFormat: null,
      standardRateText: r.standardRate ?? "",
      overtimeRate: null,
      costPerUse: null,
      cost: r.cost ?? null,
      workMinutes: r.work ?? null,
      actualWorkMinutes: null,
      percentWorkComplete: null,
      accrueAt: null,
      email: r.email ?? "",
      notes: r.notes ?? "",
      availableFrom: null,
      availableTo: null,
      custom: {},
    };
    resourceByUid.set(entry.uid, entry);
    return entry;
  });
  const byId = new Map(resources.map((r) => [r.id, r]));
  const tasks = (snapshot.tasks ?? []).map((t) => {
    const resourcesOnTask = [];
    const uidOfResource = new Map();
    for (const r of resources) uidOfResource.set(r.name.toLowerCase(), r.uid);
    for (const piece of String(t.resourceNames ?? "").split(/[,;]/u)) {
      const match = piece.trim().match(/^(.*?)(?:\[\s*(\d+(?:\.\d+)?)\s*%\s*\])?$/u);
      if (!match || match[1].trim() === "") continue;
      const units = match[2] !== undefined ? Number(match[2]) / 100 : 1;
      resourcesOnTask.push({ uid: uidOfResource.get(match[1].trim().toLowerCase()) ?? null, name: match[1].trim(), units });
    }
    const predecessorUids = Array.isArray(t.predecessorUids) ? t.predecessorUids : [];
    return {
      uid: t.uid,
      id: t.id,
      guid: null,
      wbs: t.wbs,
      outlineLevel: t.level ?? 1,
      name: t.name,
      active: true,
      manuallyScheduled: false,
      taskType: "fixedUnits",
      summary: !!t.summary,
      milestone: !!t.milestone,
      estimated: !!t.estimated,
      recurring: false,
      critical: !!t.critical,
      overAllocated: false,
      priority: t.priority ?? 500,
      durationMinutes: t.duration ?? 0,
      durationFormat: null,
      durationText: t.durationText ?? "",
      remainingDurationMinutes: null,
      start: t.start ?? null,
      finish: t.finish ?? null,
      scheduledStart: t.start ?? null,
      scheduledFinish: t.finish ?? null,
      earlyStart: null,
      earlyFinish: null,
      lateStart: null,
      lateFinish: null,
      freeSlackMinutes: null,
      totalSlackMinutes: null,
      percentComplete: t.percentComplete ?? 0,
      percentWorkComplete: null,
      actualStart: t.actualStart ?? null,
      actualFinish: t.actualFinish ?? null,
      stop: null,
      resume: null,
      deadline: t.deadline ?? null,
      constraintType: t.constraintType ?? 0,
      constraintDate: t.constraintDate ?? null,
      calendarUid: null,
      cost: t.cost ?? null,
      actualCost: null,
      remainingCost: null,
      fixedCost: t.fixedCost ?? null,
      workMinutes: t.work ?? null,
      actualWorkMinutes: null,
      remainingWorkMinutes: null,
      notes: t.notes ?? "",
      contact: t.contact ?? "",
      hyperlink: "",
      hyperlinkAddress: "",
      createDate: null,
      predecessors: predecessorUids.map((uid) => ({ uid, id: null, type: "FS", lagMinutes: 0, lagPercent: null })),
      resourceNames: t.resourceNames ?? "",
      resources: resourcesOnTask,
      custom: t.custom ?? {},
      predecessorText: t.predecessors ?? "",
    };
  });
  const byUid = new Map(tasks.map((t) => [t.uid, t]));
  for (const task of tasks) {
    for (const link of task.predecessors) {
      const pred = byUid.get(link.uid);
      link.id = pred?.id ?? null;
      link.name = pred?.name ?? "";
    }
  }
  const stack = [];
  for (const task of tasks) {
    while (stack.length > 0 && stack[stack.length - 1].outlineLevel >= task.outlineLevel) stack.pop();
    task.parentUid = stack.length > 0 ? stack[stack.length - 1].uid : null;
    stack.push(task);
  }
  const assignments = (snapshot.assignments ?? []).map((a) => ({
    uid: null,
    taskUid: a.taskUid,
    taskName: byUid.get(a.taskUid)?.name ?? "",
    resourceUid: a.resourceId,
    resourceName: a.resourceName ?? byId.get(a.resourceId)?.name ?? "",
    units: a.units ?? null,
    workMinutes: a.work ?? null,
    actualWorkMinutes: a.actualWork ?? null,
    remainingWorkMinutes: null,
    cost: a.cost ?? null,
    actualCost: null,
    start: a.start ?? null,
    finish: a.finish ?? null,
    percentWorkComplete: null,
  }));
  const project = {
    name: p.name ?? "",
    title: p.title ?? "",
    subject: p.subject ?? "",
    category: "",
    company: p.company ?? "",
    manager: p.manager ?? "",
    author: p.author ?? "",
    keywords: "",
    comments: p.comments ?? "",
    creationDate: null,
    lastSaved: null,
    revision: null,
    scheduleFromStart: true,
    startDate: p.start ?? null,
    finishDate: p.finish ?? null,
    statusDate: p.statusDate ?? null,
    currentDate: null,
    minutesPerDay: Math.round((p.hoursPerDay ?? 8) * 60),
    minutesPerWeek: Math.round((p.hoursPerWeek ?? 40) * 60),
    daysPerMonth: p.daysPerMonth ?? 20,
    defaultStartTime: p.defaultStartTime ?? "08:00",
    defaultFinishTime: p.defaultFinishTime ?? "17:00",
    currencyCode: "",
    currencySymbol: "",
    currencyDigits: 2,
    defaultDurationUnits: "",
    calendarUid: null,
    calendars: [],
    summaryPercentComplete: p.summaryPercentComplete ?? null,
    summaryDurationMinutes: null,
    summaryCost: null,
    fullName: p.fullName ?? "",
    readOnly: !!p.readOnly,
    saved: p.saved !== false,
    attached: !!attached,
  };
  return { schema: "dsh-msproject/model@1", source: { reader: "com", file: file ?? p.fullName ?? "", attached: !!attached }, project, tasks, resources, assignments, customFields: [] };
}

function parseRateAmount(text) {
  const match = String(text ?? "").match(/[\d,.]+/u);
  if (!match) return null;
  const n = Number(match[0].replace(/,/gu, ""));
  return Number.isFinite(n) ? n : null;
}

/**
 * 读一个计划文件。reader: auto | mpxj | com。
 * @returns {Promise<{ model: object, notes: string[] }>}
 */
export async function readPlan(file, { reader = "auto", config = {}, signal, timeoutMs, customFields, exec }) {
  const notes = [];
  const ext = extname(file).toLowerCase();
  const wantCom = reader === "com";
  if (wantCom) return readViaCom(file, { signal, timeoutMs, customFields, notes });
  if (ext === ".xml" || ext === ".mspdi") {
    const model = parseMspdi(readFileSync(file, "utf8"));
    model.source = { reader: "mspdi", file };
    return { model, notes };
  }
  try {
    const { xml, reader: used, binary } = await convertToMspdi(file, config.reader ?? config, { signal, timeoutMs });
    const model = parseMspdi(xml);
    model.source = { reader: used, file, binary: binary ?? undefined };
    return { model, notes };
  } catch (error) {
    if (reader === "mpxj") throw error;
    notes.push("MPXJ 读取失败（" + (error?.message ?? String(error)) + "），改用 Project COM 读取");
    return readViaCom(file, { signal, timeoutMs, customFields, notes });
  }
}

async function readViaCom(file, { signal, timeoutMs, customFields, notes }) {
  const request = { action: "read", file, customFields: customFields ?? [] };
  const response = await runBridge(request, { signal, timeoutMs });
  if (!response.ok) throw new Error(response.error ?? "COM 读取失败");
  const model = normalizeComRead(response.result, { file: response.result.file, attached: response.result.attached });
  if (response.result.attached) notes.push("文件正在 Project 中打开，读取的是 Project 里的当前状态（可能含未保存修改）");
  if (response.result.project?.readOnly) notes.push("工程以只读方式打开");
  model.source.launched = response.launched;
  return { model, notes };
}

export function mpxjAvailable(config = {}) {
  return resolveMpxjBinary(config.reader ?? config) !== null;
}

/** 按条件筛任务（返回新数组，顺序保持）。 */
export function filterTasks(model, filter = {}) {
  let tasks = model.tasks ?? [];
  if (typeof filter.wbsPrefix === "string" && filter.wbsPrefix.trim() !== "") {
    const prefix = filter.wbsPrefix.trim();
    tasks = tasks.filter((t) => t.wbs === prefix || t.wbs.startsWith(prefix + "."));
  }
  if (Array.isArray(filter.uids) && filter.uids.length > 0) {
    const set = new Set(filter.uids.map(Number));
    tasks = tasks.filter((t) => set.has(t.uid));
  }
  if (Array.isArray(filter.ids) && filter.ids.length > 0) {
    const set = new Set(filter.ids.map(Number));
    tasks = tasks.filter((t) => set.has(t.id));
  }
  if (typeof filter.nameContains === "string" && filter.nameContains.trim() !== "") {
    const needle = filter.nameContains.trim().toLowerCase();
    tasks = tasks.filter((t) => t.name.toLowerCase().includes(needle));
  }
  if (filter.incompleteOnly === true) tasks = tasks.filter((t) => !t.summary && (t.percentComplete ?? 0) < 100);
  if (filter.milestonesOnly === true) tasks = tasks.filter((t) => t.milestone);
  if (filter.leavesOnly === true) tasks = tasks.filter((t) => !t.summary);
  if (Number.isFinite(filter.maxLevel)) tasks = tasks.filter((t) => t.outlineLevel <= filter.maxLevel);
  if (typeof filter.dueBefore === "string" && filter.dueBefore.trim() !== "") {
    const limit = filter.dueBefore.trim();
    tasks = tasks.filter((t) => (t.finish ?? "") !== "" && t.finish <= limit);
  }
  return tasks;
}

export function modelSummary(model, notes = []) {
  const p = model.project ?? {};
  const tasks = model.tasks ?? [];
  const leaves = tasks.filter((t) => !t.summary);
  const done = leaves.filter((t) => (t.percentComplete ?? 0) >= 100).length;
  const overall = Number.isFinite(p.summaryPercentComplete) ? p.summaryPercentComplete : leaves.length > 0 ? Math.round((done / leaves.length) * 100) : 0;
  return {
    file: model.source?.file ?? "",
    reader: model.source?.reader ?? "",
    title: p.title || p.name || "",
    startDate: p.startDate,
    finishDate: p.finishDate,
    statusDate: p.statusDate,
    taskCount: tasks.length,
    leafCount: leaves.length,
    milestoneCount: tasks.filter((t) => t.milestone).length,
    resourceCount: (model.resources ?? []).length,
    assignmentCount: (model.assignments ?? []).length,
    completedLeaves: done,
    overallPercent: overall,
    minutesPerDay: p.minutesPerDay ?? 480,
    notes,
  };
}

/** 表格渲染：缩进表达层级，◆ 里程碑，摘要行带「▸」。 */
export function renderTaskTable(model, tasks, { maxRows = 200, calendar, withResources = true } = {}) {
  const cal = calendar ?? { minutesPerDay: model.project?.minutesPerDay ?? 480 };
  const shown = tasks.slice(0, maxRows);
  const header = ["ID", "WBS", "任务", "工期", "开始", "完成", "进度", "前置", withResources ? "资源" : ""].filter((h) => h !== "");
  const lines = [];
  for (const t of shown) {
    const indent = "  ".repeat(Math.max(0, (t.outlineLevel ?? 1) - 1));
    const mark = t.milestone ? "◆ " : t.summary ? "▸ " : "";
    const pct = t.summary ? "" : (t.percentComplete ?? 0) + "%";
    const row = [
      String(t.id ?? ""),
      t.wbs ?? "",
      indent + mark + (t.name ?? ""),
      t.summary ? "" : formatMinutes(t.durationMinutes ?? 0, cal),
      t.summary ? "" : formatDateTime(t.start),
      t.summary ? "" : formatDateTime(t.finish),
      pct,
      t.predecessorText ?? "",
      withResources ? (t.resourceNames ?? "") : "",
    ].filter((v, i) => header[i] !== undefined || v !== "");
    lines.push(row.join(" | "));
  }
  const text = [header.join(" | "), ...lines];
  if (tasks.length > shown.length) text.push("… 还有 " + (tasks.length - shown.length) + " 行未显示（maxRows=" + maxRows + "），用 filter 缩小范围或 writeTo 导出完整 JSON");
  return text.join("\n");
}

export function tasksToCsv(model, tasks, { includeResources = true } = {}) {
  const cols = ["ID", "UID", "WBS", "OutlineLevel", "Name", "Duration", "Start", "Finish", "PercentComplete", "ActualStart", "ActualFinish", "Predecessors", includeResources ? "ResourceNames" : "", "Milestone", "Deadline", "Priority", "Notes"].filter((c) => c !== "");
  const cal = { minutesPerDay: model.project?.minutesPerDay ?? 480 };
  const esc = (v) => {
    const s = v === null || v === undefined ? "" : String(v);
    return /[",\r\n]/u.test(s) ? '"' + s.replaceAll('"', '""') + '"' : s;
  };
  const rows = [cols.join(",")];
  for (const t of tasks) {
    const map = {
      ID: t.id,
      UID: t.uid,
      WBS: t.wbs,
      OutlineLevel: t.outlineLevel,
      Name: t.name,
      Duration: t.summary ? "" : formatMinutes(t.durationMinutes ?? 0, cal),
      Start: formatDateTime(t.start),
      Finish: formatDateTime(t.finish),
      PercentComplete: t.summary ? "" : t.percentComplete,
      ActualStart: formatDateTime(t.actualStart),
      ActualFinish: formatDateTime(t.actualFinish),
      Predecessors: t.predecessorText ?? "",
      ResourceNames: t.resourceNames ?? "",
      Milestone: t.milestone ? "是" : "",
      Deadline: formatDateTime(t.deadline),
      Priority: t.priority,
      Notes: t.notes ?? "",
    };
    rows.push(cols.map((c) => esc(map[c])).join(","));
  }
  return rows.join("\r\n");
}

export function writeJsonFile(path, data) {
  const target = resolvePath(path);
  mkdirSync(dirname(target), { recursive: true });
  writeFileSync(target, JSON.stringify(data, null, 2), "utf8");
  return target;
}

export function renderSummaryLine(summary) {
  const parts = [];
  parts.push(summary.title || "(无标题)");
  if (summary.startDate || summary.finishDate) parts.push(formatDateTime(summary.startDate) + " → " + formatDateTime(summary.finishDate));
  parts.push(summary.taskCount + " 任务");
  if (summary.milestoneCount > 0) parts.push(summary.milestoneCount + " 里程碑");
  parts.push(summary.resourceCount + " 资源");
  parts.push("总进度 " + summary.overallPercent + "%");
  return parts.join(" · ");
}

export function describeConstraint(code) {
  if (!Number.isFinite(code)) return "";
  return CONSTRAINT_CODES_EN[code] ?? String(code);
}

export function fileExists(path) {
  return typeof path === "string" && path.trim() !== "" && existsSync(path);
}

export { isBlank };
