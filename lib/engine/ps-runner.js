/**
 * 跑 scripts/msproject.ps1（COM 桥）：请求 / 响应走 JSON 文件，stdout 只做诊断。
 *
 * 为什么要盯着响应文件而不是等进程退出：桥的收尾（Quit 之后释放 COM 引用）有概率卡死——
 * 实测 Project 正在退出时对 RCW 做 Release 会一直阻塞。业务结果在收尾之前就已经写进响应文件，
 * 所以这里拿到响应就返回，给进程几秒体面退出，超时就把它连同我们自己拉起的 winproj 一起干掉。
 * 只杀「运行前不存在」的 winproj：用户自己开着的 Project 永远不碰。
 */
import { spawn, spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
export const BRIDGE_SCRIPT = join(here, "..", "..", "scripts", "msproject.ps1");

export class BridgeError extends Error {
  constructor(message, details = {}) {
    super(message);
    this.name = "BridgeError";
    this.details = details;
  }
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

/** 列出当前所有 winproj.exe 的 PID（tasklist 是 Windows 自带的，比再起一个 PowerShell 快）。 */
export function listProjectPids() {
  const result = spawnSync("tasklist", ["/FI", "IMAGENAME eq winproj.exe", "/FO", "CSV", "/NH"], {
    encoding: "utf8",
    windowsHide: true,
    timeout: 15000,
  });
  if (result.status !== 0 || typeof result.stdout !== "string") return [];
  const pids = [];
  for (const line of result.stdout.split(/\r?\n/u)) {
    const match = line.match(/^"winproj\.exe","(\d+)"/iu);
    if (match) pids.push(Number(match[1]));
  }
  return pids;
}

function killTree(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return;
  try {
    spawnSync("taskkill", ["/PID", String(pid), "/T", "/F"], { windowsHide: true, timeout: 15000, stdio: "ignore" });
  } catch {
    /* 已经退出就算了 */
  }
}

function tailOf(text, limit) {
  const value = typeof text === "string" ? text : "";
  return value.length > limit ? value.slice(value.length - limit) : value;
}

/**
 * 执行桥脚本并返回响应 JSON。
 *
 * @param {object} request  请求体（action / file / ops ...）
 * @param {object} options  { timeoutMs, signal, powershellPath, graceMs, keepWorkDir }
 * @returns {Promise<object>} 响应 JSON（含 ok / error / result / log）
 */
export async function runBridge(request, options = {}) {
  const timeoutMs = options.timeoutMs ?? 180_000;
  const graceMs = options.graceMs ?? 5000;
  const powershell = options.powershellPath ?? "powershell.exe";
  const workDir = mkdtempSync(join(tmpdir(), "dsh-msproject-"));
  const requestFile = join(workDir, "request.json");
  const responseFile = join(workDir, "response.json");
  const logFile = join(workDir, "bridge.log");
  writeFileSync(requestFile, JSON.stringify(request), "utf8");

  const pidsBefore = listProjectPids();
  const startedAt = Date.now();
  let stdout = "";
  let stderr = "";
  let spawnError = null;
  let child;
  try {
    child = spawn(
      powershell,
      [
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        BRIDGE_SCRIPT,
        "-RequestFile",
        requestFile,
        "-ResponseFile",
        responseFile,
        "-LogFile",
        logFile,
      ],
      { windowsHide: true, stdio: ["ignore", "pipe", "pipe"] },
    );
  } catch (error) {
    throw new BridgeError("无法启动 PowerShell：" + (error?.message ?? String(error)), { workDir });
  }
  child.stdout.setEncoding("utf8");
  child.stderr.setEncoding("utf8");
  child.stdout.on("data", (chunk) => {
    stdout += chunk;
  });
  child.stderr.on("data", (chunk) => {
    stderr += chunk;
  });
  const exited = new Promise((resolve) => {
    child.on("error", (error) => {
      spawnError = error;
      resolve({ code: null, signal: null });
    });
    child.on("exit", (code, signal) => resolve({ code, signal }));
  });
  let exitState = null;
  exited.then((state) => {
    exitState = state;
  });

  const readLog = () => {
    try {
      return existsSync(logFile) ? readFileSync(logFile, "utf8") : "";
    } catch {
      return "";
    }
  };
  const killLaunched = (reason) => {
    killTree(child?.pid);
    const before = new Set(pidsBefore);
    for (const pid of listProjectPids()) {
      if (!before.has(pid)) killTree(pid);
    }
    void reason;
  };
  const cleanup = () => {
    if (options.keepWorkDir) return;
    try {
      rmSync(workDir, { recursive: true, force: true });
    } catch {
      /* 临时目录清不掉不影响结果 */
    }
  };

  let response = null;
  for (;;) {
    if (spawnError) {
      cleanup();
      throw new BridgeError("无法启动 PowerShell：" + spawnError.message, { workDir });
    }
    if (existsSync(responseFile)) {
      try {
        response = JSON.parse(readFileSync(responseFile, "utf8"));
        break;
      } catch {
        /* 可能正写了一半，下一轮再读 */
      }
    }
    if (exitState !== null) {
      cleanup();
      throw new BridgeError(
        "COM 桥异常退出（code " + exitState.code + "），没有产出响应。" + (stderr.trim() ? " stderr：" + tailOf(stderr, 1500) : ""),
        { stdout: tailOf(stdout, 2000), stderr: tailOf(stderr, 2000), log: tailOf(readLog(), 2000) },
      );
    }
    if (options.signal?.aborted) {
      killLaunched("aborted");
      cleanup();
      throw new BridgeError("操作已取消", { aborted: true, log: tailOf(readLog(), 2000) });
    }
    if (Date.now() - startedAt > timeoutMs) {
      killLaunched("timeout");
      cleanup();
      throw new BridgeError(
        "COM 桥在 " + Math.round(timeoutMs / 1000) + " 秒内没有返回：Project 可能弹了看不见的对话框（激活/登录/文件被占用），已结束本次拉起的 Project 进程。" +
          (logFile && existsSync(logFile) ? " 最后日志：" + tailOf(readLog(), 800) : ""),
        { timeout: true, stderr: tailOf(stderr, 1500) },
      );
    }
    await sleep(80);
  }

  // 响应已到手：给桥几秒体面退出，退不出就连 Project 一起结束（只结束我们自己拉起的）。
  const exitedInGrace = await Promise.race([exited.then(() => true), sleep(graceMs).then(() => false)]);
  if (!exitedInGrace) killLaunched("grace");
  if (options.keepWorkDir) response.workDir = workDir;
  cleanup();
  return response;
}

/** 只为诊断保留的同步版本：返回 { ok, pids } —— 列出当前 Project 进程。 */
export function projectRunning() {
  return listProjectPids().length > 0;
}
