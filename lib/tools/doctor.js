/**
 * msproject_doctor：环境体检（只读）。查 Project COM 注册 / 是否在运行、PowerShell、MPXJ 转换器；
 * deep=true 时真正拉起（或附着）Project 读版本号与已打开的工程。
 */
import { spawnSync } from "node:child_process";
import { hasCustomReaderCommand, resolveMpxjBinary } from "../engine/mpxj.js";
import { mpxjAvailable } from "../engine/model.js";
import { listProjectPids, runBridge } from "../engine/ps-runner.js";

export const DOCTOR_TOOL = "msproject_doctor";

function where(name) {
  const r = spawnSync("where", [name], { encoding: "utf8", windowsHide: true, timeout: 10000 });
  const out = (r.stdout ?? "").trim();
  return r.status === 0 && out !== "" ? out.split(/\r?\n/u)[0] : "";
}

function regQuery(key) {
  const r = spawnSync("reg", ["query", key], { encoding: "utf8", windowsHide: true, timeout: 10000 });
  return r.status === 0 ? (r.stdout ?? "") : "";
}

export function collectDoctorFacts(config = {}) {
  const facts = {
    os: process.platform,
    node: process.version,
    powershell: where("powershell.exe"),
    projectRunning: listProjectPids().length > 0,
    projectPids: listProjectPids(),
    comRegistered: false,
    comCurVer: "",
    winprojPath: "",
    mpxj: mpxjAvailable(config),
    mpxjBinary: resolveMpxjBinary(config) ?? "",
    customReaderCommand: hasCustomReaderCommand(config.reader ?? config) ? config.reader.command : "",
    deep: null,
  };
  if (process.platform === "win32") {
    const progId = regQuery("HKCR\\MSProject.Application");
    facts.comRegistered = progId !== "";
    if (facts.comRegistered) {
      const cur = regQuery("HKCR\\MSProject.Application\\CurVer");
      const m = cur.match(/REG_SZ\s+(\S+)/u);
      facts.comCurVer = m ? m[1] : "";
    }
    const appPath = regQuery("HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\winproj.exe");
    const m2 = appPath.match(/REG_SZ\s+(\S.*)$/mu);
    facts.winprojPath = m2 ? m2[1].trim() : "";
  }
  return facts;
}

export function registerDoctor(ctx, config = {}) {
  ctx.tools.register({
    name: DOCTOR_TOOL,
    description:
      "Microsoft Project 环境体检（只读）：是否装了 Project（COM ProgID / winproj 路径）、Project 是否正在运行、PowerShell 是否可用、MPXJ 解析器（.mpp → XML）是否就位或配置了自定义 reader.command。deep=true 时真正连接 Project 读版本号和已打开的工程（Project 未运行会被拉起，约 3 秒）。读写计划前先跑一遍，可定位「为什么读不了 / 写不回」。",
    parameters: {
      type: "object",
      additionalProperties: false,
      properties: {
        deep: { type: "boolean", description: "true 时连接 Project COM 读取版本与已打开工程（会拉起 Project）；默认 false 只做静态检查。" },
      },
      required: [],
    },
    timeoutMs: 120_000,
    isConcurrencySafe: () => true,
    output: {
      schema: {
        type: "object",
        properties: {
          ok: { type: "boolean" },
          canRead: { type: "boolean" },
          canWrite: { type: "boolean" },
          facts: { type: "object", additionalProperties: true },
          notes: { type: "array", items: { type: "string" } },
          summary: { type: "string" },
        },
        required: ["ok", "canRead", "canWrite", "facts", "notes", "summary"],
      },
      render: (_args, value) => [{ type: "text", text: value.summary }],
    },
    async execute(args, exec) {
      const facts = collectDoctorFacts(config);
      const notes = [];
      if (args.deep === true) {
        try {
          const response = await runBridge({ action: "doctor" }, { signal: exec?.signal, timeoutMs: 90_000 });
          facts.deep = response.ok ? response.result : { error: response.error };
          if (!response.ok) notes.push("连接 Project 失败：" + response.error);
        } catch (error) {
          facts.deep = { error: error?.message ?? String(error) };
          notes.push("连接 Project 失败：" + (error?.message ?? String(error)));
        }
      }
      if (process.platform !== "win32") notes.push("COM / Interop 回写只支持 Windows；读取（MPXJ）不受影响");
      if (!facts.comRegistered) notes.push("没有检测到 Microsoft Project（HKCR\\MSProject.Application 未注册）：msproject_write 不可用，msproject_read 仍可用 MPXJ");
      if (!facts.powershell) notes.push("找不到 powershell.exe：COM 桥无法运行");
      if (!facts.mpxj && !facts.customReaderCommand) notes.push("找不到 MPXJ 转换器：请在插件目录 npm install，或设置 MPPJS_BINARY / reader.binaryPath / reader.command；msproject_read 会退回 COM 读取");
      if (facts.projectRunning) notes.push("Project 正在运行：写回时会附着到这个实例（不会 Quit 它），只关闭我们自己打开的工程");
      const canRead = facts.mpxj || !!facts.customReaderCommand || (facts.comRegistered && !!facts.powershell);
      const canWrite = facts.comRegistered && !!facts.powershell;
      const lines = [
        "Project COM：" + (facts.comRegistered ? "已注册" + (facts.comCurVer ? "（" + facts.comCurVer + "）" : "") : "未注册") + (facts.winprojPath ? " · " + facts.winprojPath : ""),
        "Project 进程：" + (facts.projectRunning ? "运行中（PID " + facts.projectPids.join(",") + "）" : "未运行"),
        "PowerShell：" + (facts.powershell || "未找到"),
        "MPXJ 解析器：" + (facts.mpxj ? "就位（" + facts.mpxjBinary + "）" : facts.customReaderCommand ? "自定义命令 " + facts.customReaderCommand : "缺失"),
      ];
      if (facts.deep) {
        if (facts.deep.error) lines.push("连接 Project：" + facts.deep.error);
        else lines.push("Project 版本：" + (facts.deep.version ?? "?") + " · 打开的工程：" + ((facts.deep.openProjects ?? []).map((p) => p.fullName || p.name).join("；") || "无"));
      }
      for (const note of notes) lines.push("· " + note);
      return { ok: canRead || canWrite, canRead, canWrite, facts, notes, summary: lines.join("\n") };
    },
  });
}
