/**
 * msproject_read：读一个计划文件（.mpp 为主，也认 .xml/.mpx）→ 有界的摘要 + 任务表；
 * 完整 JSON 可用 writeTo 落盘。读取默认走 MPXJ（不需要装 Project），reader=com 走 Project COM
 * （能读到 Project 里已打开但未保存的状态，也是 MPXJ 认不出的格式时的兜底）。
 */
import { readFileSync, writeFileSync } from "node:fs";
import { extname } from "node:path";
import { readPlan, filterTasks, modelSummary, renderTaskTable, tasksToCsv, writeJsonFile, renderSummaryLine } from "../engine/model.js";
import { resolveInputPath } from "./paths.js";

export const READ_TOOL = "msproject_read";

const taskSchema = {
  type: "object",
  additionalProperties: true,
  properties: {
    uid: { type: "number" },
    id: { type: "number" },
    wbs: { type: "string" },
    outlineLevel: { type: "number" },
    name: { type: "string" },
    summary: { type: "boolean" },
    milestone: { type: "boolean" },
    durationMinutes: { type: "number" },
    durationText: { type: "string" },
    start: { type: "string" },
    finish: { type: "string" },
    percentComplete: { type: "number" },
    actualStart: { type: "string" },
    actualFinish: { type: "string" },
    predecessors: { type: "string" },
    resourceNames: { type: "string" },
    notes: { type: "string" },
    deadline: { type: "string" },
    critical: { type: "boolean" },
    custom: { type: "object", additionalProperties: true },
  },
};

export function registerRead(ctx, config = {}) {
  ctx.tools.register({
    name: READ_TOOL,
    description:
      "读取 Microsoft Project 计划（.mpp，也认 MSPDI .xml / .mpx）为结构化数据：任务树（ID / UID / WBS / 层级 / 工期 / 起止 / 进度 / 前置 / 资源 / 备注 / 自定义字段）、资源、分配。默认用 MPXJ 解析器直接读文件（不需要装 Project）；reader=com 时通过 Project COM 读（能读 Project 里已打开但未保存的状态）。返回有界的任务表（maxRows 行）和摘要；writeTo 可把完整 JSON 落盘供后续读取或当作编辑模板。",
    parameters: {
      type: "object",
      additionalProperties: false,
      properties: {
        file: { type: "string", description: "计划文件路径（相对路径按会话工作目录解析）。" },
        reader: { type: "string", enum: ["auto", "mpxj", "com"], description: "auto（默认）：先 MPXJ，失败退回 COM；mpxj：只用解析器；com：只用 Project COM。" },
        maxRows: { type: "number", description: "任务表最多返回多少行，默认 200；超出部分提示用 filter / writeTo。" },
        filter: {
          type: "object",
          additionalProperties: false,
          description: "任务筛选（都可选，叠加生效）。",
          properties: {
            wbsPrefix: { type: "string", description: "只要这个 WBS 及其下级，如 \"2\" 或 \"2.1\"。" },
            uids: { type: "array", items: { type: "number" }, description: "按 UniqueID 筛。" },
            ids: { type: "array", items: { type: "number" }, description: "按 ID（行号）筛。" },
            nameContains: { type: "string", description: "名称包含（不区分大小写）。" },
            incompleteOnly: { type: "boolean", description: "只看未完成的叶子任务（进度 <100%）。" },
            milestonesOnly: { type: "boolean", description: "只看里程碑。" },
            leavesOnly: { type: "boolean", description: "不含汇总行。" },
            maxLevel: { type: "number", description: "大纲层级不超过 N。" },
            dueBefore: { type: "string", description: "完成时间早于该日期（YYYY-MM-DD）。" },
          },
        },
        customFields: { type: "array", items: { type: "string" }, description: "要带出的自定义字段名，如 [\"Text1\",\"Number1\"]；默认 Text1-Text5 里非空的（MPXJ）/不读（COM）。" },
        include: {
          type: "array",
          items: { type: "string", enum: ["tasks", "resources", "assignments"] },
          description: "返回里包含哪些区块，默认 [\"tasks\",\"resources\"]；assignments 单独要。",
        },
        format: { type: "string", enum: ["table", "csv"], description: "给模型看的文本形态：table（默认，带缩进的表）/ csv（便于复制到 Excel）。" },
        writeTo: { type: "string", description: "把完整模型 JSON 写到这个路径（相对会话目录）；计划很大时用它拿全量数据。" },
      },
      required: ["file"],
    },
    timeoutMs: 180_000,
    isConcurrencySafe: () => true,
    output: {
      schema: {
        type: "object",
        properties: {
          ok: { type: "boolean" },
          error: { type: "string" },
          summary: { type: "object", additionalProperties: true },
          tasks: { type: "array", items: taskSchema },
          resources: { type: "array", items: { type: "object", additionalProperties: true } },
          assignments: { type: "array", items: { type: "object", additionalProperties: true } },
          writtenTo: { type: "string" },
          truncated: { type: "number" },
          notes: { type: "array", items: { type: "string" } },
          text: { type: "string" },
        },
        required: ["ok", "error", "summary", "tasks", "resources", "assignments", "writtenTo", "truncated", "notes", "text"],
      },
      render: (_args, value) => [{ type: "text", text: value.text }],
    },
    async execute(args, exec) {
      const fail = (error) => ({
        ok: false,
        error,
        summary: {},
        tasks: [],
        resources: [],
        assignments: [],
        writtenTo: "",
        truncated: 0,
        notes: [],
        text: "读取失败：" + error,
      });
      const resolved = await resolveInputPath(ctx, exec, args.file);
      if (resolved.path === "") return fail("file 不能为空");
      const include = Array.isArray(args.include) && args.include.length > 0 ? args.include : ["tasks", "resources"];
      let model;
      let notes = resolved.note ? [resolved.note] : [];
      try {
        const result = await readPlan(resolved.path, {
          reader: args.reader ?? "auto",
          config,
          signal: exec?.signal,
          timeoutMs: 150_000,
          customFields: Array.isArray(args.customFields) ? args.customFields : undefined,
        });
        model = result.model;
        notes = notes.concat(result.notes);
      } catch (error) {
        return fail(error?.message ?? String(error));
      }
      const tasksFiltered = filterTasks(model, args.filter ?? {});
      const maxRows = Number.isFinite(args.maxRows) && args.maxRows > 0 ? Math.floor(args.maxRows) : 200;
      const shown = tasksFiltered.slice(0, maxRows);
      const summary = modelSummary(model, notes);
      const ext = extname(resolved.path).toLowerCase();
      const text = [
        "📄 " + summary.title + "  [" + resolved.path + " · " + (summary.reader === "com" ? "Project COM" : summary.reader === "mspdi" ? "MSPDI" : "MPXJ") + (ext ? " " + ext : "") + "]",
        "   " + renderSummaryLine(summary),
        args.filter && Object.keys(args.filter).length > 0 ? "   筛选：" + JSON.stringify(args.filter) + " → " + tasksFiltered.length + " 行" : null,
        renderTaskTable(model, shown, { maxRows: shown.length + 1 }),
      ]
        .filter((l) => l !== null)
        .join("\n");
      let writtenTo = "";
      if (typeof args.writeTo === "string" && args.writeTo.trim() !== "") {
        const target = await resolveInputPath(ctx, exec, args.writeTo);
        const payload = args.format === "csv" ? { csv: tasksToCsv(model, tasksFiltered) } : { ...model, generatedBy: "dsh-microsoft-project", generatedAt: new Date().toISOString() };
        if (args.format === "csv") {
          writeFileSync(target.path, payload.csv, "utf8");
        } else writeJsonFile(target.path, payload);
        writtenTo = target.path;
      }
      const tasksOut = include.includes("tasks")
        ? shown.map((t) => ({
            uid: t.uid,
            id: t.id,
            wbs: t.wbs,
            outlineLevel: t.outlineLevel,
            name: t.name,
            summary: t.summary,
            milestone: t.milestone,
            estimated: t.estimated,
            durationMinutes: t.durationMinutes,
            durationText: t.durationText ?? "",
            start: t.start ?? "",
            finish: t.finish ?? "",
            percentComplete: t.percentComplete,
            actualStart: t.actualStart ?? "",
            actualFinish: t.actualFinish ?? "",
            predecessors: t.predecessorText ?? "",
            resourceNames: t.resourceNames,
            notes: t.notes ?? "",
            deadline: t.deadline ?? "",
            constraintType: t.constraintType,
            critical: t.critical,
            cost: t.cost,
            custom: t.custom ?? {},
          }))
        : [];
      return {
        ok: true,
        error: "",
        summary,
        tasks: tasksOut,
        resources: include.includes("resources") ? (model.resources ?? []).map((r) => ({ uid: r.uid, id: r.id, name: r.name, type: r.type, group: r.group ?? "", maxUnits: r.maxUnits, standardRate: r.standardRate ?? null, standardRateText: r.standardRateText ?? "", cost: r.cost ?? null, email: r.email ?? "" })) : [],
        assignments: include.includes("assignments") ? (model.assignments ?? []) : [],
        writtenTo,
        truncated: Math.max(0, tasksFiltered.length - shown.length),
        notes,
        text,
      };
    },
  });
}
