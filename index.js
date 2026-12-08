/**
 * dsh-microsoft-project —— 插件入口（宿主侧，无 UI）。
 *
 * 读取：MPXJ 解析器（@byteink/mppjs 的 GraalVM 原生二进制，不需要 JVM）→ MSPDI → 统一模型；
 * 回写：scripts/msproject.ps1 通过 Project COM / Interop 执行操作，预演 / 应用分离，应用前备份。
 *
 * 依赖注入：tools 注册工具；skills 可选（没有就跳过 skill）。
 * 没有跨 turn 的常驻状态，不需要清理。
 */
import { registerDoctor } from "./lib/tools/doctor.js";
import { registerRead } from "./lib/tools/read.js";
import { registerWrite } from "./lib/tools/write.js";
import { registerMsprojectSkill } from "./lib/skill/msproject-workflow.js";

export const name = "dsh-microsoft-project";
export const inject = ["tools"];

/**
 * 可选配置（在 profile 的 cordis.patch.yml 里给本行 config）：
 *   reader: { binaryPath?: string, command?: string, timeoutMs?: number }  —— MPXJ 转换器位置 / 自定义命令模板
 *   keepBackups: number                                                     —— 备份保留份数（默认 20）
 */
export function apply(ctx, config = {}) {
  const safeConfig = config !== null && typeof config === "object" ? config : {};
  registerDoctor(ctx, safeConfig);
  registerRead(ctx, safeConfig);
  registerWrite(ctx, safeConfig);
  registerMsprojectSkill(ctx);
}
