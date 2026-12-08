/**
 * msproject_write：把计划文档 / 操作列表回写进 Microsoft Project（COM / Interop）。
 *
 * 先预演（apply=false，默认）：解析文档 → 匹配已有任务 → 生成 ops → 通过 COM 只读打开工程解析目标、
 * 给出 before/after，不动任何东西。确认后 apply=true：备份原文件 → 打开 → 执行 ops → 全部成功才保存
 * （allowPartial=true 允许部分成功）→ 关闭工程。任何一步失败都不落盘。
 */
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, statSync, unlinkSync } from "node:fs";
import { basename, dirname, extname, join, resolve as resolvePath } from "node:path";
import { readPlan, modelSummary, renderSummaryLine } from "../engine/model.js";
import { parsePlanDocument } from "../engine/plan-doc.js";
import { compilePlan, renderMatchReport } from "../engine/plan-compile.js";
import { runBridge } from "../engine/ps-runner.js";
import { formatDateTime, formatMinutes } from "../engine/units.js";
import { resolveInputPath, todayStamp } from "./paths.js";

export const WRITE_TOOL = "msproject_write";

const opResultSchema = {
  type: "object",
  additionalProperties: true,
  properties: {
    index: { type: "number" },
    op: { type: "string" },
    status: { type: "string", enum: ["ok", "error"] },
    target: { type: "object", additionalProperties: true },
    before: { type: "object", additionalProperties: true },
    after: { type: "object", additionalProperties: true },
    message: { type: "string" },
    key: { type: "string" },
  },
};

const matchSchema = {
  type: "object",
  additionalProperties: true,
  properties: {
    key: { type: "string" },
    name: { type: "string" },
    outlineLevel: { type: "number" },
    action: { type: "string", enum: ["update", "insert", "delete", "skip", "unmatched"] },
    matched: { type: "object", additionalProperties: true },
    fields: { type: "array", items: { type: "string" } },
    reason: { type: "string" },
  },
};

export function registerWrite(ctx, config = {}) {
  ctx.tools.register({
    name: WRITE_TOOL,
    description:
      "把计划回写进 Microsoft Project（COM/Interop，需要本机装有 Project）。输入用 document（YAML/JSON/CSV/Markdown 表格内容）或 documentFile（.yaml/.json/.csv/.md/.xlsx），也可直接给 ops（高级）。模式 mode：merge（默认，按 UID>ID>WBS>名称 匹配已有任务，匹配到只改给出的字段，没匹配到插在上一行之后）/ update（只更新，不插入）/ create（新建工程存到 saveAs）/ replace（清空任务后重建）/ append（追加到末尾）。apply=false（默认）只预演：给出每行匹配结果与 before/after，不改文件；apply=true 才通过 Project 写入：先备份原文件，所有操作成功才保存（allowPartial=true 允许部分成功）。save=false 可只改 Project 里打开的工程不落盘。",
    parameters: {
      type: "object",
      additionalProperties: false,
      properties: {
        file: { type: "string", description: "目标 .mpp（相对会话目录）。create 模式可省略，但必须给 saveAs。" },
        saveAs: { type: "string", description: "另存为这个路径（原文件不动，不需要备份）。" },
        document: { type: "string", description: "计划文档内容：YAML / JSON / CSV / Markdown 表格。列名/字段名支持中英文（ID、UID、WBS、大纲级别、名称、工期 5d/10h、开始、完成、前置任务 2FS+1d、资源名称 张三,李四[50%]、进度、实际开始/完成、里程碑、备注、Text1…）。" },
        documentFile: { type: "string", description: "计划文档文件：.yaml/.yml/.json/.csv/.md/.xlsx（取第一张表）。" },
        ops: { type: "array", items: { type: "object", additionalProperties: true }, description: "高级：直接给 COM 操作列表（setFields / insertTask / deleteTask / setLinks / link / unlink / setAssignments / addResource / setProject / deleteAllTasks / calculate），任务用 {uid}|{id}|{wbs}|{name}|{key} 引用。" },
        mode: { type: "string", enum: ["auto", "create", "replace", "merge", "update", "append"], description: "auto：文件不存在→create，否则 merge。" },
        matchBy: { type: "string", enum: ["auto", "uid", "id", "wbs", "name"], description: "匹配已有任务用的键；auto = uid > id > wbs > 名称（唯一）。" },
        defaults: { type: "object", additionalProperties: true, description: "默认值：{ \"duration\": \"1d\"（没写工期的行用它）, \"defaultUnit\": \"d\"（纯数字工期的单位）, \"minutesPerDay\": 480 }。" },
        apply: { type: "boolean", description: "false（默认）预演不改文件；true 真正写入。" },
        save: { type: "boolean", description: "apply 后是否保存到文件，默认 true；false 只改 Project 里打开的工程（配合 keepOpen 人工检查）。" },
        allowPartial: { type: "boolean", description: "有操作失败时是否仍保存已成功的部分，默认 false（任何失败都不落盘）。" },
        backup: { type: "boolean", description: "写回前备份原文件，默认 true（saveAs 时不需要）。" },
        backupDir: { type: "string", description: "备份目录，默认 <文件所在目录>/.dsh-msproject/backups/。" },
        visible: { type: "boolean", description: "Project 由本插件拉起时是否显示窗口，默认 false（后台）。" },
        keepOpen: { type: "boolean", description: "apply 后不关闭工程（留在 Project 里便于检查），默认 false。" },
        maxRows: { type: "number", description: "匹配报告最多列多少行，默认 200。" },
      },
      required: [],
    },
    timeoutMs: 600_000,
    isConcurrencySafe: () => false,
    output: {
      schema: {
        type: "object",
        properties: {
          ok: { type: "boolean" },
          applied: { type: "boolean" },
          savedTo: { type: "string" },
          backupPath: { type: "string" },
          mode: { type: "string" },
          file: { type: "string" },
          summary: { type: "object", additionalProperties: true },
          matches: { type: "array", items: matchSchema },
          ops: { type: "array", items: opResultSchema },
          warnings: { type: "array", items: { type: "string" } },
          notes: { type: "array", items: { type: "string" } },
          after: { type: "object", additionalProperties: true },
          error: { type: "string" },
          text: { type: "string" },
        },
        required: ["ok", "applied", "savedTo", "backupPath", "mode", "file", "summary", "matches", "ops", "warnings", "notes", "after", "error", "text"],
      },
      render: (_args, value) => [{ type: "text", text: value.text }],
    },
    async execute(args, exec) {
      const empty = { ok: false, applied: false, savedTo: "", backupPath: "", mode: "", file: "", summary: {}, matches: [], ops: [], warnings: [], notes: [], after: {}, error: "", text: "" };
      const fail = (error, extra = {}) => ({ ...empty, error, text: "写入失败：" + error, ...extra });
      const notes = [];
      const apply = args.apply === true;
      const save = args.save !== false;
      const hasDocument = typeof args.document === "string" && args.document.trim() !== "";
      const hasDocumentFile = typeof args.documentFile === "string" && args.documentFile.trim() !== "";
      const hasOps = Array.isArray(args.ops) && args.ops.length > 0;
      if (!hasDocument && !hasDocumentFile && !hasOps) return fail("需要 document / documentFile / ops 之一");

      const fileResolved = args.file ? await resolveInputPath(ctx, exec, args.file) : { path: "", note: null };
      const saveAsResolved = args.saveAs ? await resolveInputPath(ctx, exec, args.saveAs) : { path: "", note: null };
      if (fileResolved.note) notes.push(fileResolved.note);
      const file = fileResolved.path;
      const saveAs = saveAsResolved.path;
      const fileExists = file !== "" && existsSync(file);
      if (file !== "" && !fileExists && !hasOps && args.mode !== "create" && saveAs === "") return fail("文件不存在：" + file + "（要新建请用 mode=create 并给 saveAs）");
      if (!fileExists && saveAs === "") return fail("没有可写的目标：file 不存在且未给 saveAs");

      let plan;
      let directOps = null;
      if (hasOps) {
        directOps = args.ops;
      } else {
        let doc;
        try {
          if (hasDocumentFile) {
            const docPath = await resolveInputPath(ctx, exec, args.documentFile);
            if (!existsSync(docPath.path)) return fail("documentFile 不存在：" + docPath.path);
            const bytes = readFileSync(docPath.path);
            const ext = extname(docPath.path).toLowerCase();
            doc = parsePlanDocument(ext === ".xlsx" || ext === ".xlsm" ? "" : bytes.toString("utf8"), { file: docPath.path, mode: args.mode, matchBy: args.matchBy ?? "auto", defaults: args.defaults ?? {} });
          } else {
            doc = parsePlanDocument(args.document, { mode: args.mode, matchBy: args.matchBy ?? "auto", defaults: args.defaults ?? {} });
          }
        } catch (error) {
          return fail("计划文档解析失败：" + (error?.message ?? String(error)));
        }
        if ((doc.rows ?? []).length === 0 && (doc.resources ?? []).length === 0 && Object.keys(doc.project ?? {}).length === 0) {
          return fail("计划文档里没有任务行（需要「任务名称 / Name」列，或 YAML/JSON 的 tasks）", { warnings: doc.warnings });
        }
        let model = null;
        const mode = args.mode ?? doc.mode ?? "auto";
        const needModel = mode !== "create" && (fileExists || mode === "auto");
        if (needModel && fileExists) {
          try {
            const result = await readPlan(file, { reader: "auto", config, signal: exec?.signal, timeoutMs: 150_000 });
            model = result.model;
            notes.push("匹配依据：磁盘上的文件（" + (model.source?.reader === "com" ? "Project COM" : "MPXJ") + " 读取）；若 Project 里有未保存的修改，预演时会以 Project 当前状态为准校验目标");
          } catch (error) {
            notes.push("读取现有文件失败（" + (error?.message ?? String(error)) + "），无法匹配，将按全新插入处理");
          }
        }
        plan = compilePlan({ doc, model, mode, matchBy: args.matchBy ?? doc.matchBy, fileExists, hasSaveAs: saveAs !== "" });
      }

      // 备份
      let backupPath = "";
      if (apply && save && saveAs === "" && fileExists && args.backup !== false) {
        const dir = args.backupDir ? (await resolveInputPath(ctx, exec, args.backupDir)).path : join(dirname(file), ".dsh-msproject", "backups");
        try {
          mkdirSync(dir, { recursive: true });
          const stamp = todayStamp();
          const candidate = join(dir, basename(file).replace(/\.mpp$/iu, "") + "." + stamp + ".bak.mpp");
          copyFileSync(file, candidate);
          backupPath = candidate;
          pruneBackups(dir, config.keepBackups ?? 20);
        } catch (error) {
          return fail("备份失败，未写入：" + (error?.message ?? String(error)), { warnings: plan?.warnings ?? [] });
        }
      }

      const ops = directOps ?? plan.ops;
      const mode = directOps ? "ops" : plan.mode;
      const request = {
        action: "apply",
        file: mode === "create" ? "" : file,
        newProject: mode === "create",
        dryRun: !apply,
        ops,
        save: apply && save,
        saveAs: saveAs !== "" ? saveAs : mode === "create" ? file : "",
        allowPartial: args.allowPartial === true,
        visible: args.visible === true,
        keepOpen: args.keepOpen === true,
      };
      let response;
      try {
        response = await runBridge(request, { signal: exec?.signal, timeoutMs: 480_000 });
      } catch (error) {
        return fail(error?.message ?? String(error), { warnings: plan?.warnings ?? [], mode });
      }
      if (!response.ok && !response.result) return fail(response.error ?? "COM 桥失败", { warnings: plan?.warnings ?? [], mode });

      const result = response.result ?? {};
      const opResults = Array.isArray(result.ops) ? result.ops : [];
      const failed = opResults.filter((o) => o.status === "error");
      const warnings = [...(plan?.warnings ?? [])];
      for (const line of response.log ?? []) {
        if (/失败|ERROR/iu.test(line) && !/op #\d+/u.test(line)) warnings.push("桥日志：" + line);
      }
      const saveError = result.saveError ? String(result.saveError) : response.ok ? "" : response.error ?? "";
      const ok = response.ok && failed.length === 0 && !saveError;
      let after = {};
      const savedTo = result.savedTo ?? "";
      if (savedTo && existsSync(savedTo)) {
        try {
          const r = await readPlan(savedTo, { reader: "auto", config, signal: exec?.signal, timeoutMs: 150_000 });
          const s = modelSummary(r.model);
          after = { taskCount: s.taskCount, resourceCount: s.resourceCount, startDate: s.startDate, finishDate: s.finishDate, overallPercent: s.overallPercent, title: s.title };
        } catch (error) {
          notes.push("写后复核读取失败：" + (error?.message ?? String(error)));
        }
      }

      const lines = [];
      if (!apply) {
        lines.push("📋 预演（未写入）：模式 " + mode + (file ? " · " + file : "") + (saveAs ? " → " + saveAs : ""));
        if (plan) lines.push(renderMatchReport(plan, args.maxRows ?? 200));
        lines.push("COM 解析：" + opResults.length + " 条操作，" + (opResults.length - failed.length) + " 条可执行" + (failed.length ? "，" + failed.length + " 条会失败" : ""));
        lines.push(...opResults.filter((o) => o.status === "error").map((o) => "✗ #" + o.index + " " + o.op + "：" + o.message));
        lines.push(...warnings.map((w) => "⚠ " + w));
        lines.push("确认无误后用同样的参数加 apply:true 执行" + (mode === "create" && !saveAs && !file ? "（create 需要 saveAs）" : ""));
      } else {
        lines.push((ok ? "✅ 已写入" : "⚠ 已执行但有问题，结果见下") + "：" + (savedTo ?? (save ? "（未保存）" : "（save=false，未落盘）")) + (backupPath ? "（备份 " + backupPath + "）" : ""));
        lines.push("操作 " + opResults.length + " 条：成功 " + (opResults.length - failed.length) + "，失败 " + failed.length + (result.saveError ? "，保存失败：" + result.saveError : ""));
        for (const o of opResults) lines.push(formatOpResult(o, mode));
        if (after) lines.push("写后复核：" + renderSummaryLine({ ...after, milestoneCount: 0 }));
        lines.push(...warnings.map((w) => "⚠ " + w));
        if (!ok && failed.length > 0) lines.push("有失败的操作，按 allowPartial=false 的约定" + (result.saveError ? "" : "未保存") + "；修正后再执行");
      }
      lines.push(...notes.map((n) => "· " + n));
      const cleanOps = opResults.map((o) => ({
        index: o.index ?? 0,
        op: o.op ?? "",
        status: o.status === "error" ? "error" : "ok",
        target: o.target ?? {},
        before: o.before ?? {},
        after: o.after ?? {},
        message: o.message ?? "",
        key: o.key ?? "",
      }));
      const cleanMatches = (plan?.matches ?? []).map((m) => ({
        key: m.key ?? "",
        name: m.name ?? "",
        outlineLevel: m.outlineLevel ?? 1,
        action: m.action,
        matched: m.matched ?? {},
        fields: m.fields ?? [],
        reason: m.reason ?? "",
      }));
      return {
        ok,
        applied: apply,
        savedTo,
        backupPath,
        mode,
        file: savedTo || file,
        summary: plan ? plan.summary : { ops: ops.length },
        matches: cleanMatches,
        ops: cleanOps,
        warnings,
        notes,
        after: after ?? {},
        error: ok ? "" : saveError || (failed.length > 0 ? failed.length + " 条操作失败" : response.error ?? "未知错误"),
        text: lines.join("\n"),
      };
    },
  });
}

function formatOpResult(o, mode) {
  const target = o.target && !o.target.pending ? "#" + (o.target.id ?? "?") + " " + (o.target.name ?? "") : o.target?.pending ? "（新任务）" : "";
  let detail = "";
  if (o.before && o.after && o.op === "setFields") {
    const diffs = Object.keys(o.after)
      .filter((k) => JSON.stringify(o.before[k]) !== JSON.stringify(o.after[k]))
      .map((k) => k + " " + fmtVal(k, o.before[k]) + "→" + fmtVal(k, o.after[k]));
    detail = diffs.length > 0 ? diffs.join("，") : "无变化";
  } else if (o.after && o.op === "insertTask") {
    detail = "UID " + o.after.uid + " WBS " + o.after.wbs + "，工期 " + formatMinutes(o.after.duration) + "，" + formatDateTime(o.after.start) + "→" + formatDateTime(o.after.finish);
  } else if (o.message) detail = o.message;
  return (o.status === "ok" ? "  ✓ " : "  ✗ ") + "[" + o.op + "] " + target + (detail ? "：" + detail : "") + (o.status === "error" ? " — " + o.message : "");
}

function fmtVal(key, value) {
  if (value === null || value === undefined || value === "") return "—";
  if (/date|start|finish|deadline/iu.test(key) && typeof value === "string") return formatDateTime(value);
  if (key === "Duration") return formatMinutes(value);
  return typeof value === "object" ? JSON.stringify(value) : String(value);
}

function pruneBackups(dir, keep) {
  try {
    const files = readdirSync(dir)
      .filter((f) => f.endsWith(".bak.mpp"))
      .map((f) => ({ f, m: statSync(join(dir, f)).mtimeMs }))
      .sort((a, b) => b.m - a.m);
    for (const old of files.slice(Math.max(1, keep))) unlinkSync(join(dir, old.f));
  } catch {
    /* 清理失败无所谓 */
  }
}

export { resolvePath };
