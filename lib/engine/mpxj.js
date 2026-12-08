/**
 * MPXJ 读取通道：.mpp → MSPDI XML（MPXJ 原生二进制，@byteink/mppjs 的 GraalVM native-image 构建），再由 mspdi.js 解析成模型。
 *
 * 不走 JVM：本机没有 Java。二进制通过 npm 可选依赖 @byteink/mppjs-win32-x64 落在插件自己的 node_modules 里；
 * 也可以用 MPPJS_BINARY 环境变量或插件配置 reader.binaryPath 指到别处。配置 reader.command 时改走自定义命令
 * （例如 java -jar mpxj 的转换器），模板里 {input} {output} 会被替换。
 */
import { spawn } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const require = createRequire(import.meta.url);

const SIDE_CAR = {
  "win32-x64": "@byteink/mppjs-win32-x64",
  "linux-x64": "@byteink/mppjs-linux-x64",
  "linux-arm64": "@byteink/mppjs-linux-arm64",
  "darwin-arm64": "@byteink/mppjs-darwin-arm64",
};

/** 找到 MPXJ 转换器可执行文件；找不到返回 null（调用方决定降级还是报错）。 */
export function resolveMpxjBinary(config = {}) {
  const candidates = [];
  if (typeof config.binaryPath === "string" && config.binaryPath.trim() !== "") candidates.push(config.binaryPath.trim());
  if (typeof process.env.MPPJS_BINARY === "string" && process.env.MPPJS_BINARY.trim() !== "") candidates.push(process.env.MPPJS_BINARY.trim());
  const key = process.platform + "-" + process.arch;
  const pkg = SIDE_CAR[key];
  if (pkg) {
    try {
      const pkgJson = require.resolve(pkg + "/package.json");
      candidates.push(join(dirname(pkgJson), "bin", process.platform === "win32" ? "mpxj-convert.exe" : "mpxj-convert"));
    } catch {
      /* 没装 sidecar */
    }
  }
  for (const candidate of candidates) {
    try {
      if (existsSync(candidate)) return candidate;
    } catch {
      /* 忽略不可访问路径 */
    }
  }
  return null;
}

/** 自定义转换命令是否配置了。 */
export function hasCustomReaderCommand(config = {}) {
  return typeof config.command === "string" && config.command.trim() !== "";
}

function runProcess(command, args, { timeoutMs, signal, cwd }) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, { windowsHide: true, stdio: ["ignore", "pipe", "pipe"], cwd });
    let stderr = "";
    let stdout = "";
    let settled = false;
    const finish = (fn, value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (signal) signal.removeEventListener("abort", onAbort);
      fn(value);
    };
    const onAbort = () => {
      child.kill("SIGKILL");
      finish(reject, new Error("转换已取消"));
    };
    const timer = setTimeout(() => {
      child.kill("SIGKILL");
      finish(reject, new Error("MPXJ 转换超时（" + Math.round(timeoutMs / 1000) + " 秒）"));
    }, timeoutMs);
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => {
      stdout += chunk;
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", (error) => finish(reject, new Error("无法执行 " + command + "：" + error.message)));
    child.on("close", (code) => {
      // Log4j 的 "could not find a logging provider" 是 MPXJ 的固定噪音，不算错误
      const noise = stderr
        .split(/\r?\n/u)
        .map((line) => line.trim())
        .filter((line) => line !== "" && !/log4j|logging provider/iu.test(line));
      if (code === 0) finish(resolve, { stdout, stderr: noise.join("\n") });
      else finish(reject, new Error("MPXJ 转换失败（退出码 " + code + "）：" + (noise.join("\n").slice(-1200) || stdout.slice(-600) || "无输出")));
    });
    if (signal) {
      if (signal.aborted) onAbort();
      else signal.addEventListener("abort", onAbort, { once: true });
    }
  });
}

/**
 * 把任意 MPXJ 认识的文件（.mpp / .mpx / .xml ...）转成 MSPDI XML 字符串。
 * @returns {Promise<{ xml: string, reader: string }>}
 */
export async function convertToMspdi(inputFile, config = {}, options = {}) {
  const timeoutMs = options.timeoutMs ?? 120_000;
  const workDir = mkdtempSync(join(tmpdir(), "dsh-msproject-mpxj-"));
  const outputFile = join(workDir, "plan.xml");
  try {
    if (hasCustomReaderCommand(config)) {
      const template = config.command.trim();
      const parts = template.match(/(?:[^\s"]+|"[^"]*")+/gu)?.map((token) => token.replace(/^"|"$/gu, "")) ?? [];
      const args = parts.slice(1).map((arg) => arg.replaceAll("{input}", inputFile).replaceAll("{output}", outputFile));
      await runProcess(parts[0].replaceAll("{input}", inputFile).replaceAll("{output}", outputFile), args, { timeoutMs, signal: options.signal });
      if (!existsSync(outputFile)) throw new Error("自定义 reader.command 没有产出 {output} 文件");
      return { xml: readFileSync(outputFile, "utf8"), reader: "command" };
    }
    const binary = resolveMpxjBinary(config);
    if (!binary) {
      throw new Error(
        "找不到 MPXJ 转换器：请在插件目录执行 npm install（需要 @byteink/mppjs 的 " +
          (process.platform + "-" + process.arch) +
          " sidecar），或设置 MPPJS_BINARY / reader.binaryPath，或配置 reader.command",
      );
    }
    await runProcess(binary, [inputFile, outputFile], { timeoutMs, signal: options.signal });
    if (!existsSync(outputFile)) throw new Error("MPXJ 转换器没有产出 XML");
    return { xml: readFileSync(outputFile, "utf8"), reader: "mpxj", binary };
  } finally {
    try {
      rmSync(workDir, { recursive: true, force: true });
    } catch {
      /* 临时目录清不掉就留给系统 */
    }
  }
}
