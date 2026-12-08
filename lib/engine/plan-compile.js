/**
 * 把计划文档的 rows 编译成 COM 操作（ops），并给出每行的匹配结论。
 *
 * 模式：
 *   create  —— 新建工程（忽略已有内容），全部插入，保存到 saveAs（或 file）；
 *   replace —— 打开已有文件，删掉全部任务后像 create 一样插入（资源保留，缺的补建）；
 *   merge   —— 默认。按 uid > id > wbs > 名称 匹配已有任务：匹配到 → 只改给出的字段；没匹配到 → 插在上一行对应任务之后；
 *   update  —— 只更新：没匹配到的行报「未匹配」并跳过，不插入；
 *   append  —— 全部追加到末尾。
 *
 * 行里的 Action 列可以单独指定 insert / update / delete / skip。前置任务可以用 @n 引用本文档第 n 行。
 */
import { normalizeProjectFields } from "./plan-doc.js";

export function resolveMode(requested, { model, fileExists, hasSaveAs }) {
  if (requested && requested !== "auto") return requested;
  if (!fileExists || !model || (model.tasks ?? []).length === 0) return "create";
  return hasSaveAs ? "create" : "merge";
}

const RESOURCE_FIELD_MAP = { type: "type", maxunits: "maxUnits", standardrate: "standardRate", rate: "standardRate", group: "group", email: "email", emailaddress: "email", initials: "initials", notes: "notes" };

export function compilePlan({ doc, model, mode, matchBy, fileExists = false, hasSaveAs = false }) {
  const warnings = [...(doc.warnings ?? [])];
  const resolvedMode = resolveMode(mode ?? doc.mode, { model, fileExists, hasSaveAs });
  const ops = [];
  const matches = [];
  const rows = doc.rows ?? [];
  const tasks = model?.tasks ?? [];
  const byUid = new Map(tasks.map((t) => [t.uid, t]));
  const byId = new Map(tasks.map((t) => [t.id, t]));
  const byWbs = new Map();
  const byName = new Map();
  const dupNames = new Set();
  for (const t of tasks) {
    if (!byWbs.has(t.wbs)) byWbs.set(t.wbs, t);
    const key = t.name.trim().toLowerCase();
    if (byName.has(key)) dupNames.add(key);
    else byName.set(key, t);
  }
  const order = ["uid", "id", "wbs", "name"].includes(matchBy) ? [matchBy] : ["uid", "id", "wbs", "name"];
  const usedUids = new Set();

  function matchRow(row) {
    for (const key of order) {
      let task = null;
      let value = null;
      if (key === "uid" && row.uid !== undefined) {
        value = Number(row.uid);
        task = byUid.get(value) ?? null;
      } else if (key === "id" && row.id !== undefined) {
        value = Number(row.id);
        task = byId.get(value) ?? null;
      } else if (key === "wbs" && row.wbs !== undefined) {
        value = String(row.wbs);
        task = byWbs.get(value) ?? null;
      } else if (key === "name" && row.name) {
        value = row.name.trim().toLowerCase();
        if (dupNames.has(value)) {
          warnings.push("任务「" + row.name + "」在工程里出现多次，不能按名称匹配，请给 UID / ID / WBS");
          continue;
        }
        task = byName.get(value) ?? null;
      }
      if (task) {
        if (usedUids.has(task.uid)) return { task: null, how: "duplicate" };
        usedUids.add(task.uid);
        return { task, how: key.toUpperCase() + " → " + task.name };
      }
      if (value !== null && key !== "name") warnings.push("任务「" + row.name + "」按 " + key.toUpperCase() + "=" + value + " 没有找到");
    }
    return { task: null, how: "" };
  }

  // ---------- 第一遍：逐行决定动作与匹配 ----------
  const decisions = rows.map((row) => {
    let action = row.action ?? (["create", "append", "replace"].includes(resolvedMode) ? "insert" : "upsert");
    if (["create", "replace", "append"].includes(resolvedMode)) {
      if (action === "delete" || action === "skip") return { row, action: "skip", matched: null, how: "", reason: resolvedMode + " 模式不处理 Action=" + action };
      action = "insert";
    }
    if (action === "skip") return { row, action: "skip", matched: null, how: "", reason: "Action=skip" };
    const matched = action === "insert" ? { task: null, how: "" } : matchRow(row);
    let final = action;
    let reason = "";
    if (matched.task) {
      if (action === "delete") final = "delete";
      else if (action === "upsert" || action === "update") final = "update";
      else if (action === "insert") final = "insert";
    } else if (matched.how === "duplicate") {
      final = "skip";
      reason = "同一任务被多行匹配，只保留第一行";
    } else if (action === "delete" || action === "update" || (action === "upsert" && resolvedMode === "update")) {
      final = "unmatched";
      reason = "工程里没有匹配的任务" + (resolvedMode === "update" ? "（update 模式不插入）" : "");
    } else final = "insert";
    return { row, action: final, matched: matched.task ?? null, how: matched.how, reason };
  });
  const rowRef = new Map(); // 行 key → 任务引用（已匹配 {uid}，新插入 {key}）
  for (const d of decisions) {
    if (d.matched) rowRef.set(d.row.key, { uid: d.matched.uid });
    else if (d.action === "insert") rowRef.set(d.row.key, { key: d.row.key });
  }

  // ---------- 第二遍：产出 ops ----------
  const projectFields = normalizeProjectFields(doc.project ?? {});
  if (Object.keys(projectFields).length > 0) ops.push({ op: "setProject", fields: projectFields });
  if (resolvedMode === "replace") ops.push({ op: "deleteAllTasks" });
  const knownResources = new Set((model?.resources ?? []).map((r) => r.name.trim().toLowerCase()));
  for (const r of doc.resources ?? []) {
    const name = String(r.name ?? "").trim();
    if (name === "") continue;
    const op = { op: "addResource", name };
    for (const [k, v] of Object.entries(r)) {
      if (k === "name") continue;
      const mapped = RESOURCE_FIELD_MAP[String(k).toLowerCase()];
      if (mapped) op[mapped] = v;
    }
    if (knownResources.has(name.toLowerCase()) && Object.keys(op).length === 2) op.skipIfExists = true;
    knownResources.add(name.toLowerCase());
    ops.push(op);
  }

  const counts = { rows: rows.length, inserts: 0, updates: 0, deletes: 0, skips: 0, unmatched: 0 };
  let lastRef = null;
  let lastLevel = null; // 上一行对应任务的大纲级别：文档没写层级时，新任务继承它（增量补任务时不会突然变成顶层）
  for (const d of decisions) {
    const row = d.row;
    const effectiveLevel = row.outlineLevelExplicit ? row.outlineLevel : (lastLevel ?? row.outlineLevel);
    const entry = { key: row.key, name: row.name, outlineLevel: effectiveLevel, action: d.action, matched: d.matched ? { uid: d.matched.uid, id: d.matched.id, wbs: d.matched.wbs, name: d.matched.name } : null, how: d.how, fields: [], reason: d.reason || "" };
    if (d.action === "skip") {
      counts.skips++;
      matches.push(entry);
      continue;
    }
    if (d.action === "unmatched") {
      counts.unmatched++;
      matches.push(entry);
      continue;
    }
    if (d.action === "delete") {
      ops.push({ op: "deleteTask", task: { uid: d.matched.uid }, key: row.key });
      counts.deletes++;
      matches.push(entry);
      continue;
    }
    if (d.action === "update") {
      const fields = rowFieldMap(row, d.matched, warnings, false);
      entry.fields = Object.keys(fields);
      if (entry.fields.length > 0) ops.push({ op: "setFields", task: { uid: d.matched.uid }, fields, key: row.key });
      ops.push(...linkOpsForRow(row, { uid: d.matched.uid }, rowRef, byUid, byId, byWbs, byName, dupNames, warnings));
      ops.push(...assignmentOpsForRow(row, { uid: d.matched.uid }));
      counts.updates++;
      lastRef = { uid: d.matched.uid };
      lastLevel = d.matched.outlineLevel ?? lastLevel;
      matches.push(entry);
      continue;
    }
    // insert
    const fields = rowFieldMap(row, null, warnings, true);
    if (row.milestone === true && fields.Duration === undefined && !row.summary) fields.Duration = 0;
    entry.fields = Object.keys(fields);
    const insert = { op: "insertTask", name: row.name, outlineLevel: effectiveLevel, key: row.key, fields };
    if (lastRef) insert.afterTask = lastRef;
    else if (!["create", "replace"].includes(resolvedMode) && tasks.length > 0) insert.atTop = true;
    ops.push(insert);
    lastRef = { key: row.key };
    lastLevel = effectiveLevel;
    ops.push(...linkOpsForRow(row, { key: row.key }, rowRef, byUid, byId, byWbs, byName, dupNames, warnings));
    ops.push(...assignmentOpsForRow(row, { key: row.key }));
    counts.inserts++;
    matches.push(entry);
  }

  if (resolvedMode === "create" && !hasSaveAs) warnings.push("create 模式建议指定 saveAs 明确新文件路径");
  return { mode: resolvedMode, ops, matches, warnings, summary: { ...counts, ops: ops.length } };
}

/** 行字段 → COM setFields 字段（只含用户给的；汇总/结构性行不带排期字段）。 */
function rowFieldMap(row, task, warnings, forInsert) {
  const fields = {};
  const structural = row.summary || row.structural;
  const put = (name, value) => {
    if (value === undefined || value === null || value === "") return;
    fields[name] = value;
  };
  if (!forInsert && task && row.name && row.name !== task.name) put("Name", row.name);
  if (structural) {
    const flagged = ["durationMinutes", "start", "finish", "percentComplete", "actualStart", "actualFinish", "deadline"].filter((k) => row[k] !== undefined && row[k] !== null && row[k] !== "");
    if (flagged.length > 0) warnings.push("任务「" + row.name + "」是汇总行（有下级任务），工期/日期/进度不会写入 Project");
  } else {
    put("Duration", row.durationMinutes);
    put("Start", row.start);
    put("Finish", row.finish);
    put("ActualStart", row.actualStart);
    put("ActualFinish", row.actualFinish);
    if (row.percentComplete !== undefined) put("PercentComplete", row.percentComplete);
    if (row.milestone === true) put("Milestone", true);
    put("Deadline", row.deadline);
  }
  put("Priority", row.priority);
  put("ConstraintType", row.constraintType);
  put("ConstraintDate", row.constraintDate);
  put("FixedCost", row.fixedCost);
  put("Notes", row.notes);
  put("Contact", row.contact);
  put("Hyperlink", row.hyperlink);
  for (const [k, v] of Object.entries(row.custom ?? {})) put(k, v);
  return fields;
}

function resolveRef(ref, rowRef, byUid, byId, byWbs, byName, dupNames, warnings) {
  if (!ref) return null;
  if (ref.uid !== undefined) return { uid: Number(ref.uid) };
  if (ref.row !== undefined) {
    const target = rowRef.get(ref.row);
    if (!target) {
      warnings.push("前置引用 " + ref.row + " 没有对应任务行");
      return null;
    }
    return target;
  }
  if (ref.id !== undefined) {
    const t = byId.get(Number(ref.id));
    return t ? { uid: t.uid } : { id: Number(ref.id) };
  }
  if (ref.wbs !== undefined) {
    const t = byWbs.get(String(ref.wbs));
    return t ? { uid: t.uid } : { wbs: String(ref.wbs) };
  }
  if (ref.name !== undefined) {
    const key = String(ref.name).trim().toLowerCase();
    const t = dupNames.has(key) ? null : byName.get(key);
    return t ? { uid: t.uid } : { name: String(ref.name) };
  }
  return null;
}

function linkOpsForRow(row, taskRef, rowRef, byUid, byId, byWbs, byName, dupNames, warnings) {
  if (!row.provided?.has("predecessors") || !Array.isArray(row.predecessors)) return [];
  if ((row.summary || row.structural) && row.predecessors.length > 0) {
    warnings.push("任务「" + row.name + "」是汇总行（有下级任务），前置任务不会写入 Project");
    return [];
  }
  const links = [];
  for (const p of row.predecessors) {
    const resolved = resolveRef(p.ref, rowRef, byUid, byId, byWbs, byName, dupNames, warnings);
    if (resolved) links.push({ predecessor: resolved, type: p.type, lag: p.lag || "" });
  }
  return [{ op: "setLinks", task: taskRef, links }];
}

function assignmentOpsForRow(row, taskRef) {
  if (!row.provided?.has("resourceNames") || !Array.isArray(row.resources)) return [];
  if (row.summary || row.structural) return [];
  return [{ op: "setAssignments", task: taskRef, resources: row.resources.map((r) => ({ name: r.name, units: r.units ?? null })), autoCreateResources: true }];
}

export function renderMatchReport(plan, maxRows = 200) {
  const lines = [];
  const s = plan.summary;
  lines.push("模式 " + plan.mode + " · " + s.rows + " 行：更新 " + s.updates + " · 插入 " + s.inserts + " · 删除 " + s.deletes + " · 跳过 " + s.skips + " · 未匹配 " + s.unmatched + "（共 " + s.ops + " 条操作）");
  const shown = plan.matches.slice(0, maxRows);
  for (const m of shown) {
    let line = "[" + m.action + "] " + m.name;
    if (m.action === "update" && m.matched) line += " → #" + m.matched.id + " " + (m.matched.wbs ? "[" + m.matched.wbs + "] " : "") + m.matched.name;
    if (m.action === "insert") line += "（L" + m.outlineLevel + "）";
    if (m.fields && m.fields.length > 0) line += "：" + m.fields.join(", ");
    if (m.reason) line += " — " + m.reason;
    lines.push(line);
  }
  if (plan.matches.length > shown.length) lines.push("… 还有 " + (plan.matches.length - shown.length) + " 行未显示");
  for (const w of plan.warnings.slice(0, 30)) lines.push("⚠ " + w);
  if (plan.warnings.length > 30) lines.push("⚠ … 还有 " + (plan.warnings.length - 30) + " 条提示");
  return lines.join("\n");
}
