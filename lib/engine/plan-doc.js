/**
 * 计划文档（Plan Document）解析：把用户从别处整理好的计划统一成 rows。
 *
 * 三种等价写法，列名 / 字段名支持中英文别名：
 *   1. 表格：CSV / Markdown 表格 / Excel(.xlsx 第一张表)——列名即字段；
 *   2. 结构化：YAML / JSON——project / resources / tasks，任务可用 children 嵌套表达层级；
 *   3. 操作：直接给 ops（msproject_write 的高级用法）。
 *
 * 行（row）的字段一律是「用户给了才动」：没给的列不写回 Project。
 */
import { readFileSync } from "node:fs";
import { extname } from "node:path";
import { parse as parseYaml } from "yaml";
import { normalizeDateInput, parseBoolean, parseDurationToMinutes } from "./units.js";
import { readXlsxRows } from "./xlsx.js";

export const FORMAT_VERSION = "dsh-msproject/plan@1";

// 规范字段名 ← 各种写法（normalizeKey 之后再比对）
const FIELD_ALIASES = new Map();
function alias(field, ...names) {
  for (const name of names) FIELD_ALIASES.set(normalizeKey(name), field);
}
alias("uid", "uid", "uniqueid", "uniqueID", "唯一标识", "唯一id", "唯一编号", "任务uid");
alias("id", "id", "taskid", "标识号", "任务id", "行号", "任务编号");
alias("wbs", "wbs", "outlinenumber", "大纲编号", "大纲号码", "wbs编号", "wbs号");
alias("outlineLevel", "outlinelevel", "level", "大纲级别", "层级", "级别", "层次", "缩进级别");
alias("name", "name", "taskname", "任务名称", "名称", "任务", "活动名称", "工作项");
alias("duration", "duration", "工期", "持续时间", "作业工期");
alias("start", "start", "startdate", "开始", "开始时间", "开始日期", "计划开始");
alias("finish", "finish", "finishdate", "完成", "完成时间", "完成日期", "结束", "结束日期", "计划完成");
alias("predecessors", "predecessors", "predecessor", "前置任务", "前置", "紧前任务", "紧前", "依赖");
alias("resourceNames", "resourcenames", "resources", "resource", "资源名称", "资源", "资源名", "负责人", "责任人");
alias("percentComplete", "percentcomplete", "pct", "percent", "complete", "进度", "完成百分比", "百分比", "%完成", "% 完成", "完成比例", "%");
alias("actualStart", "actualstart", "实际开始", "实际开始时间", "实际开始日期");
alias("actualFinish", "actualfinish", "实际完成", "实际完成时间", "实际完成日期");
alias("milestone", "milestone", "里程碑", "是否里程碑");
alias("summary", "summary", "摘要", "汇总", "汇总任务", "摘要任务", "是否摘要");
alias("deadline", "deadline", "截止日期", "截止时间", "期限", "截止");
alias("priority", "priority", "优先级");
alias("constraintType", "constrainttype", "约束类型");
alias("constraintDate", "constraintdate", "约束日期");
alias("fixedCost", "fixedcost", "固定成本");
alias("cost", "cost", "成本", "费用");
alias("notes", "notes", "备注", "说明", "注释", "评论");
alias("contact", "contact", "联系人");
alias("hyperlink", "hyperlink", "超链接");
alias("action", "action", "操作", "动作");
alias("taskType", "tasktype", "任务类型");
alias("estimated", "estimated", "估计", "是否估计");
alias("remainingDuration", "remainingduration", "剩余工期");

const CUSTOM_RE = /^(text|number|flag|date|duration|start|finish|cost|outlinecode)(\d{1,2})$/iu;
const CUSTOM_ZH = /^(文本|数字|标志|日期|工期|开始|完成|成本|大纲代码)(\d{1,2})$/u;

export function normalizeKey(key) {
  return String(key)
    .trim()
    .toLowerCase()
    .replace(/[（(].*?[)）]/gu, "")
    .replace(/[\s_\-:：/\\]/gu, "");
}

/** 把任意字段名（中英文、大小写、空格）归一成规范名；自定义字段归成 Text1 这类 Project 名。 */
export function canonicalField(key) {
  const norm = normalizeKey(key);
  if (FIELD_ALIASES.has(norm)) return FIELD_ALIASES.get(norm);
  const m = norm.match(CUSTOM_RE);
  if (m) return m[1].replace(/outlinecode/iu, "OutlineCode").replace(/^./u, (c) => c.toUpperCase()) + m[2];
  const z = norm.match(CUSTOM_ZH);
  if (z) {
    const prefix = { 文本: "Text", 数字: "Number", 标志: "Flag", 日期: "Date", 工期: "Duration", 开始: "Start", 完成: "Finish", 成本: "Cost", 大纲代码: "OutlineCode" }[z[1]];
    return prefix + z[2];
  }
  return null;
}

/** 列出所有可用的列名（给模板 / 帮助用）。 */
export function columnCatalog() {
  const byField = new Map();
  for (const [key, field] of FIELD_ALIASES) {
    if (!byField.has(field)) byField.set(field, []);
    byField.get(field).push(key);
  }
  return [...byField.entries()].map(([field, keys]) => ({ field, aliases: keys }));
}

export const ACTION_VALUES = ["upsert", "update", "insert", "add", "delete", "remove", "skip", "ignore"];
export const MODE_VALUES = ["auto", "create", "replace", "merge", "update", "append"];

/**
 * 解析计划文档。
 * @param {string} source 文档内容（CSV / Markdown / YAML / JSON）
 * @param {{ file?: string, defaults?: object, matchBy?: string, mode?: string }} [options]
 */
export function parsePlanDocument(source, options = {}) {
  const file = options.file ?? "";
  const warnings = [];
  const ext = extname(file).toLowerCase();
  let rows = [];
  let project = {};
  let resources = [];
  let mode = options.mode ?? "auto";
  let matchBy = options.matchBy ?? "auto";
  let defaults = { ...(options.defaults ?? {}) };
  let format = "";

  if (ext === ".xlsx" || ext === ".xlsm") {
    const sheet = readXlsxRows(readFileSync(file), { sheet: options.sheet });
    format = "xlsx";
    rows = tableToRows({ headers: sheet.rows[0] ?? [], records: sheet.rows.slice(1) }, defaults, warnings);
  } else if (ext === ".csv" || ext === ".txt" || ext === ".tsv") {
    format = "csv";
    rows = tableToRows(parseDelimited(source, ext === ".tsv" ? "\t" : undefined), defaults, warnings);
  } else if (ext === ".md" || ext === ".markdown") {
    format = "markdown";
    rows = tableToRows(parseMarkdownTable(source, warnings), defaults, warnings);
  } else {
    const trimmed = source.trim();
    const tableLineCount = source.split(/\r?\n/u).filter((l) => l.trim().startsWith("|")).length;
    if (tableLineCount >= 2 && !trimmed.startsWith("{") && !trimmed.startsWith("[")) {
      // Markdown（可以带标题 / 说明文字，取第一张表）
      format = "markdown";
      rows = tableToRows(parseMarkdownTable(source, warnings), defaults, warnings);
    } else if (trimmed.startsWith("{") || trimmed.startsWith("[")) {
      format = "json";
      const structured = normalizeStructured(JSON.parse(trimmed), defaults, warnings);
      ({ rows, project, resources, mode, matchBy, defaults } = structured);
    } else if (ext === ".yaml" || ext === ".yml" || looksLikeYaml(trimmed)) {
      format = "yaml";
      const structured = normalizeStructured(parseYaml(trimmed), defaults, warnings);
      ({ rows, project, resources, mode, matchBy, defaults } = structured);
    } else {
      format = "csv";
      rows = tableToRows(parseDelimited(source), defaults, warnings);
    }
  }

  // 结构性汇总行：下一行层级更深 → 这一行是父任务
  for (let i = 0; i < rows.length; i++) {
    const next = rows[i + 1];
    if (next && next.outlineLevel > rows[i].outlineLevel) rows[i].structural = true;
  }
  for (const row of rows) {
    if (row.outlineLevel < 1) row.outlineLevel = 1;
    row.summary = row.summary || row.structural;
  }
  return { format, project, resources, rows, mode, matchBy, defaults, warnings };
}

function looksLikeYaml(text) {
  const lines = text.split(/\r?\n/u).filter((l) => l.trim() !== "" && !l.trim().startsWith("#"));
  if (lines.length === 0) return false;
  const withKey = lines.filter((l) => /^\s*[-\w"'（）()\u4e00-\u9fa5]+:(\s|$)/u.test(l)).length;
  return withKey / lines.length >= 0.5;
}

// ---------- 表格 → rows ----------
export function parseDelimited(text, forcedDelimiter) {
  const lines = text.replace(/^\uFEFF/u, "").split(/\r?\n/u);
  while (lines.length > 0 && lines[lines.length - 1].trim() === "") lines.pop();
  if (lines.length === 0) return { headers: [], records: [] };
  const delimiter = forcedDelimiter ?? detectDelimiter(lines[0]);
  const records = parseCsvRecords(lines.join("\n"), delimiter);
  if (records.length === 0) return { headers: [], records: [] };
  const headers = records[0].map((h) => h.trim());
  const body = records.slice(1).filter((r) => r.some((c) => c.trim() !== ""));
  return { headers, records: body };
}

function detectDelimiter(line) {
  const candidates = [",", ";", "\t", "|"];
  let best = ",";
  let bestCount = -1;
  for (const d of candidates) {
    const count = countOutsideQuotes(line, d);
    if (count > bestCount) {
      best = d;
      bestCount = count;
    }
  }
  return best;
}

function countOutsideQuotes(line, delimiter) {
  let inQuotes = false;
  let count = 0;
  for (const ch of line) {
    if (ch === '"') inQuotes = !inQuotes;
    else if (ch === delimiter && !inQuotes) count++;
  }
  return count;
}

function parseCsvRecords(text, delimiter) {
  const records = [];
  let record = [];
  let field = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else inQuotes = false;
      } else field += ch;
    } else if (ch === '"') inQuotes = true;
    else if (ch === delimiter) {
      record.push(field);
      field = "";
    } else if (ch === "\n") {
      record.push(field);
      records.push(record);
      record = [];
      field = "";
    } else if (ch !== "\r") field += ch;
  }
  if (field !== "" || record.length > 0) {
    record.push(field);
    records.push(record);
  }
  return records;
}

export function parseMarkdownTable(text, warnings = []) {
  const lines = text.replace(/^\uFEFF/u, "").split(/\r?\n/u);
  const tableLines = [];
  let inTable = false;
  for (const line of lines) {
    const trimmed = line.trim();
    if (trimmed.startsWith("|") && trimmed.endsWith("|") && trimmed.length >= 2) {
      tableLines.push(trimmed);
      inTable = true;
    } else if (inTable && trimmed !== "") break;
  }
  if (tableLines.length === 0) return { headers: [], records: [] };
  const split = (line) => {
    const inner = line.slice(1, -1);
    const cells = [];
    let current = "";
    for (let i = 0; i < inner.length; i++) {
      const ch = inner[i];
      if (ch === "\\" && inner[i + 1] === "|") {
        current += "|";
        i++;
      } else if (ch === "|") {
        cells.push(current);
        current = "";
      } else current += ch;
    }
    cells.push(current);
    return cells.map((c) => c.replace(/<br\s*\/?>/giu, "\n").trim());
  };
  let start = 0;
  if (tableLines.length > 1 && /^[\s|:\-]+$/u.test(tableLines[1])) start = 1;
  if (tableLines.length === 1) warnings.push("Markdown 表格只有表头，没有数据行");
  const headers = split(tableLines[0]);
  const records = tableLines.slice(start + 1).map(split);
  return { headers, records };
}

function tableToRows(table, defaults, warnings) {
  const { headers, records } = table;
  if (headers.length === 0) {
    warnings.push("表格没有表头");
    return [];
  }
  const canonical = headers.map((h) => canonicalField(h));
  const unknown = headers.filter((h, i) => canonical[i] === null && h.trim() !== "");
  if (unknown.length > 0) warnings.push("忽略了无法识别的列：" + unknown.join("、"));
  const nameIndex = canonical.indexOf("name");
  if (nameIndex < 0) {
    warnings.push("表格缺少「任务名称」列（Name / 名称 / 任务名称）");
    return [];
  }
  const rows = [];
  for (const record of records) {
    const raw = {};
    headers.forEach((h, i) => {
      const field = canonical[i];
      if (field && record[i] !== undefined && record[i].trim() !== "") raw[field] = record[i];
    });
    const row = normalizeRow(raw, defaults, warnings, { indent: leadingSpaces(record[nameIndex] ?? "") });
    if (row) rows.push(row);
  }
  // 行号引用：@n 指向第 n 行（1 起）
  assignRowKeys(rows);
  return rows;
}

function leadingSpaces(text) {
  const match = text.match(/^[\s\u3000]+/u);
  return match ? match[0].replace(/\u3000/gu, "  ").length : 0;
}

// ---------- YAML / JSON → rows ----------
function normalizeStructured(doc, defaults, warnings) {
  const root = Array.isArray(doc) ? { tasks: doc } : doc ?? {};
  const lookup = {};
  for (const key of Object.keys(root)) lookup[normalizeKey(key)] = root[key];
  const pick = (...names) => {
    for (const n of names) if (lookup[normalizeKey(n)] !== undefined) return lookup[normalizeKey(n)];
    return undefined;
  };
  const projectRaw = pick("project", "工程", "项目", "项目信息") ?? {};
  const resourcesRaw = pick("resources", "资源") ?? [];
  const tasksRaw = pick("tasks", "任务", "计划") ?? [];
  const mode = pick("mode", "模式") ?? "auto";
  const matchBy = pick("matchBy", "匹配方式", "匹配字段", "match") ?? "auto";
  const defaultsRaw = pick("defaults", "默认", "默认值") ?? {};
  const mergedDefaults = { ...defaults, ...flattenKeys(defaultsRaw) };
  const project = flattenKeys(projectRaw, (key) => canonicalField(key) ?? key);
  const resources = (Array.isArray(resourcesRaw) ? resourcesRaw : []).map((r) => normalizeResource(r, warnings)).filter(Boolean);
  const rows = [];
  const walk = (list, level, inherited) => {
    for (const item of Array.isArray(list) ? list : [list]) {
      if (item === null || item === undefined) continue;
      if (typeof item === "string") {
        rows.push(normalizeRow({ name: item, outlineLevel: level }, mergedDefaults, warnings, {}));
        continue;
      }
      const children = item.children ?? item.subtasks ?? item.tasks ?? item["子任务"] ?? item["下级"] ?? null;
      const raw = {};
      for (const key of Object.keys(item)) {
        if (["children", "subtasks", "tasks", "子任务", "下级"].includes(key)) continue;
        const field = canonicalField(key);
        if (field) raw[field] = item[key];
        else if (!/^(note|comment)$/iu.test(key)) warnings.push("忽略了无法识别的字段「" + key + "」");
      }
      const row = normalizeRow({ ...inherited, ...raw }, mergedDefaults, warnings, {}, level);
      if (row) rows.push(row);
      if (children) walk(Array.isArray(children) ? children : [children], level + 1, inherited);
    }
  };
  walk(tasksRaw, 1, {});
  assignRowKeys(rows);
  return { rows, project, resources, mode, matchBy, defaults: mergedDefaults };
}

function flattenKeys(obj, mapKey) {
  if (obj === null || typeof obj !== "object" || Array.isArray(obj)) return obj;
  const out = {};
  for (const key of Object.keys(obj)) {
    const mapped = mapKey ? mapKey(key) : key;
    if (mapped) out[mapped] = flattenKeys(obj[key], null);
  }
  return out;
}

function normalizeResource(raw, warnings) {
  if (typeof raw === "string") return { name: raw };
  if (raw === null || typeof raw !== "object") return null;
  const out = {};
  for (const key of Object.keys(raw)) {
    const field = canonicalField(key) ?? normalizeKey(key);
    out[field] = raw[key];
  }
  if (typeof out.name !== "string" || out.name.trim() === "") {
    warnings.push("资源缺少名称，已忽略：" + JSON.stringify(raw));
    return null;
  }
  return out;
}

function assignRowKeys(rows) {
  rows.forEach((row, i) => {
    row.key = "r" + (i + 1);
  });
}

// ---------- 单行归一 ----------
const PROJECT_FIELD_MAP = (() => {
  const map = new Map();
  for (const [key, field] of FIELD_ALIASES) map.set(field, key);
  return map;
})();

export function normalizeRow(raw, defaults, warnings, context = {}, forcedLevel) {
  const provided = new Set(Object.keys(raw));
  const name = textOf(raw.name);
  if (name === "") {
    if (Object.keys(raw).length > 0) warnings.push("有一行缺少任务名称，已忽略");
    return null;
  }
  const row = {
    key: "",
    name,
    outlineLevel: 1,
    structural: false,
    provided,
    raw,
    action: null,
    match: {},
    custom: {},
    resources: [],
    predecessors: [],
  };
  // 层级：显式 > 嵌套层级 > 名称缩进 > WBS 深度
  row.outlineLevelExplicit = false;
  if (raw.outlineLevel !== undefined) {
    const level = Number(raw.outlineLevel);
    row.outlineLevel = Number.isFinite(level) ? Math.max(1, Math.round(level)) : 1;
    row.outlineLevelExplicit = true;
  } else if (forcedLevel) {
    row.outlineLevel = forcedLevel;
    row.outlineLevelExplicit = true;
  } else if (context.indent > 0) {
    row.outlineLevel = 1 + Math.floor(context.indent / 2);
    row.outlineLevelExplicit = true;
  } else if (raw.wbs !== undefined) {
    row.outlineLevel = String(raw.wbs).split(".").length;
    row.outlineLevelExplicit = true;
  }

  for (const field of ["uid", "id"]) {
    if (raw[field] !== undefined) {
      const n = Number(raw[field]);
      if (Number.isFinite(n)) row[field] = n;
      else row[field] = String(raw[field]).trim();
    }
  }
  if (raw.wbs !== undefined) row.wbs = String(raw.wbs).trim();

  if (raw.duration !== undefined) row.durationMinutes = durationOrWarn(raw.duration, defaults, warnings, name);
  else if (defaults.duration !== undefined) row.durationMinutes = durationOrWarn(defaults.duration, defaults, warnings, name);
  for (const field of ["start", "finish", "actualStart", "actualFinish", "deadline", "constraintDate"]) {
    if (raw[field] !== undefined) {
      const iso = normalizeDateInput(raw[field]);
      if (iso) row[field] = iso;
      else warnings.push("任务「" + name + "」的 " + field + "「" + raw[field] + "」不是可识别的日期，已忽略");
    }
  }
  if (raw.percentComplete !== undefined) {
    const n = Number(String(raw.percentComplete).replace(/[%%\s]/gu, ""));
    if (Number.isFinite(n)) row.percentComplete = Math.max(0, Math.min(100, n));
    else warnings.push("任务「" + name + "」的进度「" + raw.percentComplete + "」不是数字，已忽略");
  }
  if (raw.milestone !== undefined) {
    const b = parseBoolean(raw.milestone);
    if (b !== null) row.milestone = b;
  }
  if (raw.summary !== undefined) row.summary = parseBoolean(raw.summary) === true;
  if (raw.priority !== undefined) row.priority = Number(raw.priority);
  if (raw.constraintType !== undefined) row.constraintType = raw.constraintType;
  if (raw.fixedCost !== undefined) row.fixedCost = Number(raw.fixedCost);
  if (raw.cost !== undefined && raw.fixedCost === undefined) row.fixedCost = Number(raw.cost);
  if (raw.notes !== undefined) row.notes = textOf(raw.notes, true);
  if (raw.contact !== undefined) row.contact = textOf(raw.contact);
  if (raw.hyperlink !== undefined) row.hyperlink = textOf(raw.hyperlink);
  if (raw.predecessors !== undefined) row.predecessors = parsePredecessors(raw.predecessors, warnings, name);
  if (raw.resourceNames !== undefined) row.resources = parseResourceNames(raw.resourceNames, warnings, name);
  if (raw.action !== undefined) {
    const zh = { 插入: "insert", 新增: "insert", 添加: "insert", 增加: "insert", 更新: "update", 修改: "update", 删除: "delete", 移除: "delete", 跳过: "skip", 忽略: "skip" };
    let a = String(raw.action).trim().toLowerCase();
    if (zh[a]) a = zh[a];
    if (ACTION_VALUES.includes(a)) row.action = a === "add" ? "insert" : a === "remove" ? "delete" : a === "ignore" ? "skip" : a;
    else warnings.push("任务「" + name + "」的操作「" + raw.action + "」无法识别（upsert/update/insert/delete/skip），按 upsert 处理");
  }
  // 自定义字段：Text1 / Number3 / Flag1 / Date2 / Duration1 / Cost1 / Start1 / Finish1 / OutlineCode1
  for (const key of provided) {
    if (/^(Text|Number|Flag|Date|Duration|Start|Finish|Cost|OutlineCode)\d{1,2}$/u.test(key)) row.custom[key] = raw[key];
  }
  return row;
}

function textOf(value, keepNewlines = false) {
  if (value === null || value === undefined) return "";
  const s = typeof value === "object" ? JSON.stringify(value) : String(value);
  return keepNewlines ? s : s.replace(/\r?\n/gu, " ").trim();
}

function durationOrWarn(value, defaults, warnings, name) {
  const minutes = parseDurationToMinutes(value, { ...defaults, defaultUnit: defaults.defaultUnit ?? defaults.defaultDurationUnit ?? "d" });
  if (minutes === null) warnings.push("任务「" + name + "」的工期「" + value + "」无法识别（可写 5d / 10h / 2w / 3天 / 纯数字按天），已忽略");
  return minutes;
}

/** 前置任务列 → [{ ref: {id|uid|wbs|name|row}, type, lag }]。写法："2FS+1d,5SS" / "#2FS" / "u12" / "w2.1SS" / "@3" / "\"名称\"FS" */
export function parsePredecessors(input, warnings = [], taskName = "") {
  const tokens = Array.isArray(input) ? input : String(input ?? "").split(/[,;，；]/u);
  const out = [];
  for (const token0 of tokens) {
    if (token0 === null || token0 === undefined) continue;
    if (typeof token0 === "object") {
      const ref = token0.ref ?? token0.task ?? token0.predecessor ?? token0.uid ?? token0.id ?? token0.wbs ?? token0.name ?? token0.row;
      out.push({ ref: parseRef(ref), type: linkTypeOf(token0.type ?? token0.linkType), lag: lagOf(token0.lag) });
      continue;
    }
    const token = String(token0).trim();
    if (token === "" || token === "-" || token === "—") continue;
    const match = token.match(/^(.*?)(FS|SS|FF|SF)(\s*[+-]?\s*[\d.]+\s*(?:%|ed|eh|em|d|h|w|mo|m|y|个工作日|工作日|工时|小时|分钟|天|日|周|个月|月|年|days?|hours?|mins?|minutes?|weeks?|months?|years?)?)?$/iu);
    let refText;
    let type = "FS";
    let lag = "";
    if (match && match[1].trim() !== "") {
      refText = match[1].trim();
      type = linkTypeOf(match[2]);
      lag = lagOf(match[3] ?? "");
    } else if (match && match[1].trim() === "" && /^[0-9]+$/u.test(token)) {
      refText = token;
    } else {
      const noType = token.match(/^(.*?)([+-]\s*[\d.]+\s*(?:%|[a-z%]+|个工作日|天|小时|分钟))$/iu);
      if (noType) {
        refText = noType[1].trim();
        lag = lagOf(noType[2]);
      } else refText = token;
    }
    const ref = parseRef(refText);
    if (ref === null) {
      warnings.push("任务「" + taskName + "」的前置「" + token + "」无法解析，已忽略");
      continue;
    }
    out.push({ ref, type, lag });
  }
  return out;
}

function linkTypeOf(value) {
  const t = String(value ?? "FS").trim().toUpperCase();
  if (["FS", "SS", "FF", "SF"].includes(t)) return t;
  const codes = { 0: "FF", 1: "FS", 2: "SF", 3: "SS" };
  return codes[t] ?? "FS";
}

function lagOf(value) {
  if (value === null || value === undefined) return "";
  const s = String(value).replace(/\s+/gu, "");
  if (s === "" || s === "0" || s === "+0") return "";
  if (/^[\d.]+%$/u.test(s)) return "+" + s;
  return s;
}

/** 引用写法 → { id } | { uid } | { wbs } | { row } | { name }；空 → null */
export function parseRef(refText) {
  if (refText === null || refText === undefined) return null;
  if (typeof refText === "object") {
    if (refText.uid !== undefined) return { uid: Number(refText.uid) };
    if (refText.id !== undefined) return { id: Number(refText.id) };
    if (refText.wbs !== undefined) return { wbs: String(refText.wbs) };
    if (refText.row !== undefined) return { row: String(refText.row) };
    if (refText.name !== undefined) return { name: String(refText.name) };
    return null;
  }
  let text = String(refText).trim();
  if (text === "") return null;
  const quoted = text.match(/^"(.*)"$/u) ?? text.match(/^“(.*)”$/u);
  if (quoted) return { name: quoted[1].trim() };
  let m = text.match(/^@r?(\d+)$/u);
  if (m) return { row: "r" + m[1] };
  m = text.match(/^(?:u|uid:)(\d+)$/iu);
  if (m) return { uid: Number(m[1]) };
  m = text.match(/^(?:w|wbs:)(\d+(?:\.\d+)*)$/iu);
  if (m) return { wbs: m[1] };
  m = text.match(/^#?(\d+)$/u);
  if (m) return { id: Number(m[1]) };
  return { name: text };
}

/** 资源列 → [{ name, units }]。写法："张三,李四[50%]" */
export function parseResourceNames(input, warnings = [], taskName = "") {
  const tokens = Array.isArray(input) ? input : String(input ?? "").split(/[,;，；]/u);
  const out = [];
  for (const token0 of tokens) {
    if (token0 === null || token0 === undefined) continue;
    if (typeof token0 === "object") {
      const name = String(token0.name ?? "").trim();
      if (name === "") continue;
      const units = token0.units !== undefined ? Number(token0.units) : null;
      out.push({ name, units: units !== null && Number.isFinite(units) ? (units > 10 ? units / 100 : units) : null });
      continue;
    }
    const token = String(token0).trim();
    if (token === "" || token === "-" || token === "—") continue;
    const match = token.match(/^(.*?)(?:\[\s*(\d+(?:\.\d+)?)\s*%\s*\]|\(\s*(\d+(?:\.\d+)?)\s*%\s*\))?$/u);
    if (!match || match[1].trim() === "") {
      warnings.push("任务「" + taskName + "」的资源「" + token + "」无法解析，已忽略");
      continue;
    }
    const pct = match[2] ?? match[3];
    out.push({ name: match[1].trim(), units: pct !== undefined ? Number(pct) / 100 : null });
  }
  return out;
}

/** 工程级字段归一（Title / StatusDate / StartDate ...）。 */
export function normalizeProjectFields(raw) {
  if (!raw || typeof raw !== "object") return {};
  const out = {};
  const map = { title: "Title", subject: "Subject", author: "Author", company: "Company", manager: "Manager", comments: "Comments", notes: "Comments", statusdate: "StatusDate", startdate: "StartDate", keywords: "Keywords", category: "Category", name: "Name" };
  for (const key of Object.keys(raw)) {
    const field = map[normalizeKey(key)];
    if (!field) continue;
    const value = raw[key];
    if (field === "StatusDate" || field === "StartDate") {
      const iso = normalizeDateInput(value);
      if (iso) out[field] = iso;
    } else out[field] = String(value);
  }
  return out;
}

export function projectFieldCatalog() {
  return [...PROJECT_FIELD_MAP.keys()];
}
