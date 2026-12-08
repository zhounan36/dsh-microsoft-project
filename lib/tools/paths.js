/**
 * 工具层共用：相对路径按「会话工作目录」解析，而不是插件进程的 cwd（后者是 profile 目录）。
 * 顺序：绝对路径 → 会话工作目录（宿主 workingDirectory 服务）→ process.cwd()（并提示）。
 */
import { isAbsolute, resolve as resolvePath } from "node:path";

export async function sessionDirectory(ctx, exec) {
  const service = typeof ctx.get === "function" ? ctx.get("workingDirectory") : undefined;
  if (service !== undefined && typeof service.ensure === "function") {
    try {
      const dir = await service.ensure(exec?.agent, exec?.signal);
      if (typeof dir === "string" && dir.trim() !== "") return { dir: dir.trim(), note: null };
    } catch {
      /* 退回 cwd */
    }
  }
  return { dir: process.cwd(), note: "拿不到会话工作目录，相对路径按插件进程目录解析：" + process.cwd() };
}

export async function resolveInputPath(ctx, exec, input) {
  const text = typeof input === "string" ? input.trim() : "";
  if (text === "") return { path: "", note: "路径为空" };
  if (isAbsolute(text)) return { path: resolvePath(text), note: null };
  const base = await sessionDirectory(ctx, exec);
  return { path: resolvePath(base.dir, text), note: base.note };
}

export function todayStamp() {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  return now.getFullYear() + pad(now.getMonth() + 1) + pad(now.getDate()) + "-" + pad(now.getHours()) + pad(now.getMinutes()) + pad(now.getSeconds());
}
