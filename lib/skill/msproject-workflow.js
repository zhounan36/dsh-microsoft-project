/**
 * 随插件注册的 skill：告诉模型「读 → 预演 → 确认 → 写回」的标准流程和计划文档写法。
 * 运行时注册（ctx.skills.register），宿主没有 skills 服务时静默跳过。
 */
export const SKILL_NAME = "msproject-workflow";
export const DESCRIPTION =
  "Microsoft Project 计划读写（dsh-microsoft-project）：用 MPXJ 解析器读 .mpp 任务树，用 Project COM 把进度/任务/依赖/资源回写；含计划文档（Markdown 表格 / CSV / Excel / YAML）的列定义、匹配规则与「预演→确认→写入」流程。读写 .mpp、Project 计划、甘特图、周报进度回写时使用。";

export const SKILL_CONTENT = `# Microsoft Project 计划读写（dsh-microsoft-project）

三个工具：\`msproject_doctor\`（环境体检）、\`msproject_read\`（读 .mpp）、\`msproject_write\`（回写 Project）。
读取走 MPXJ 解析器（不需要装 Project）；回写走 Project COM / Interop（必须本机装有 Project，Windows）。

## 一、标准流程

1. **读**：\`msproject_read file=…\`（可加 filter / maxRows）。要改已有计划时，把表里的 **UID** 带上——它永不变，是匹配的可靠键。
2. **写回前先预演**：\`msproject_write apply=false\`（默认）。返回每行的匹配结论：\`[update] → #ID 名称\`、\`[insert]\`、\`[unmatched]\`、\`[delete]\`，以及每条操作的 before/after。把这份预演结果给用户看。
3. **用户确认后**再 \`apply=true\`。默认会先备份原文件到 \`<文件目录>/.dsh-msproject/backups/\`，所有操作成功才保存；任何一条失败都不落盘（\`allowPartial=true\` 才允许部分成功）。
4. 写完把结果（保存路径、备份路径、成功/失败条数、写后复核的项目起止/进度）汇报给用户。

不要在没给用户看预演结果的情况下直接 \`apply=true\`。

## 二、计划文档（给 msproject_write 的输入）

\`document\`（内容）或 \`documentFile\`（文件：.md / .csv / .xlsx / .yaml / .json）。表格列名 / 字段名中英文都认：

| 列 | 写法 |
| --- | --- |
| 任务名称 / Name（必填） | 汇总行也写这里 |
| ID / UID / WBS | 匹配已有任务的键：UID > ID > WBS > 名称（唯一）。留空 = 新任务 |
| 大纲级别 / OutlineLevel | 1 顶层，子任务 +1；也可用名称前缩进（每 2 格一级） |
| 工期 | \`5d\` \`10h\` \`2w\` \`3天\` \`45m\`；纯数字按天；\`0\` = 里程碑；汇总行不填 |
| 开始 / 完成 | \`2026-12-08\` 或带 \`08:00\`；只给日期时开始取 08:00、完成取 17:00 |
| 前置任务 | \`2FS+1d,5SS\`：引用 + 类型(FS/SS/FF/SF) + 延迟(+1d/-2d/+4h/+50%)。引用：\`2\`/\`#2\`=ID，\`u12\`=UID，\`w2.1\`=WBS，\`@3\`=本文档第 3 行，\`"名称"\`=名称 |
| 资源名称 | \`张三,李四[50%]\`；资源不存在自动新建 |
| 进度 | 0–100；只填进度时自动补实际开始（=当前开始）/实际完成（100% 时 =当前完成） |
| 实际开始 / 实际完成 / 里程碑 / 截止日期 / 优先级 / 约束类型 / 约束日期 / 固定成本 / 备注 / 联系人 / 超链接 | 同 Project 字段 |
| 文本1…文本30 / 数字N / 标志N / 日期N / 工期N / 成本N | 自定义字段（Text1 / Number1 / Flag1 …） |
| 操作 | 插入 / 更新 / 删除 / 跳过（不填按模式） |

模式 \`mode\`：**merge**（默认：匹配到只改给出的列，没匹配到插在上一行对应任务之后）· update（只更新，未匹配的行报出来）· append · replace（清空重建）· create（新建存到 saveAs）。
**只填要改的列**：空列不写回。

## 三、写回时的注意事项

- Project 是单实例：用户开着 Project 时插件会附着到它（不 Quit、不隐藏），只关闭自己打开的工程；\`keepOpen=true\` 可把工程留着供人工检查，\`save=false\` 只改不落盘。
- ID（行号）在插入后会变：引用任务优先用 UID；文档内部互引用 \`@n\`。
- 汇总任务不能直接写工期/日期/进度/资源（Project 限制），会被跳过并提示。
- 回写失败先 \`msproject_doctor deep=true\`：常见原因是 Project 没装 / 弹了看不见的对话框（激活、登录、文件被占用）/ 文件只读。
- 用户要「从 Excel 导入」：让他把第一张表按上面的列名整理，\`documentFile\` 指向 .xlsx 即可；要模板就给 \`templates/项目计划模板.md\` 那张表。
`;

export function registerMsprojectSkill(ctx) {
  const skills = typeof ctx.get === "function" ? ctx.get("skills") : undefined;
  if (skills === undefined || typeof skills.register !== "function") return;
  skills.register({
    name: SKILL_NAME,
    description: DESCRIPTION,
    whenToUse: "读取或修改 Microsoft Project 计划（.mpp）、把进度/任务/依赖/资源回写进 Project、把 Excel/CSV/Markdown 计划导入 Project 时",
    content: SKILL_CONTENT,
    source: "dsh-microsoft-project:lib/skill/msproject-workflow.js",
    resourceBase: { kind: "opaque", description: "参考资料：插件 README.md 与 docs/plan-template.md（列说明）" },
    invocation: { modelInvocable: true, userInvocable: true },
  });
}
