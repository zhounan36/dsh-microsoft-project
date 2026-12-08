# dsh-microsoft-project

DSH 插件：用 **MPXJ 解析库**读取 Microsoft Project 计划（`.mpp` → 任务树 / 资源 / 依赖），再通过 **Project COM / Interop** 把进度、任务、依赖、资源回写进 Project。

- 读取不需要装 Project（MPXJ 编译成原生二进制随包安装，不需要 JVM）；只有回写需要本机装有 Project（Windows）。
- 导入格式：**Markdown 表格 / CSV / Excel(.xlsx 第一张表) / YAML / JSON**，列名中英文都认。模板见 [`templates/项目计划模板.md`](templates/项目计划模板.md)。
- 回写默认“先预演、后确认”：`apply=false` 只给每行的匹配结论与 before/after；`apply=true` 才写，写入前自动备份，全部操作成功才保存。

## 工具

| 工具 | 作用 |
| --- | --- |
| `msproject_doctor` | 环境体检：Project 是否安装/运行、PowerShell、MPXJ 转换器；`deep=true` 连接 Project 读版本与已打开工程 |
| `msproject_read` | 读 `.mpp`（也认 MSPDI `.xml` / `.mpx`）→ 有界任务表 + 摘要；`writeTo` 导出完整 JSON；`reader=com` 走 Project COM（能读未保存的状态） |
| `msproject_write` | 计划文档 / ops → Project：`merge`（默认）/ `update` / `append` / `replace` / `create`；预演、备份、部分成功开关 |

配套 skill：`msproject-workflow`（读写流程与文档列定义）。

## 安装

```powershell
# 在插件目录装依赖（含 MPXJ 原生二进制 sidecar，约 65 MB）
npm install
# 然后让 DSH 安装本目录：插件管理里 Plugins > Add plugin 选本目录，
# 或用 plugin_manager 的 install_bundle（target 为本目录绝对路径）
```

安装后新会话里可见 `msproject_*` 工具。插件是纯宿主侧工具，没有 UI。

## 计划文档（导入/编辑格式）

最小写法：

```markdown
| 大纲级别 | 任务名称 | 工期 | 前置任务 | 资源名称 | 进度 | 备注 |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | 一、阶段名 | | | | | |
| 2 | 任务 A | 3d | | 张三 | | |
| 2 | 任务 B | 5d | @2FS+1d | 李四 | | |
| 2 | 里程碑 | 0d | @3FS | | | |
```

要点：

- **匹配**：`UID` > `ID` > `WBS` > 名称（唯一）。UID 是唯一稳定键（插入任务后 ID 会变）。
- **工期**：`5d` / `10h` / `2w` / `3天` / `45m` / 纯数字按天；`0` = 里程碑。
- **前置任务**：`引用 + 类型(FS/SS/FF/SF) + 延迟(+1d/-2d/+4h/+50%)`，多条逗号分隔；引用可写 `2`/`#2`（ID）、`u12`（UID）、`w2.1`（WBS）、`@3`（本文档第 3 行）、`"名称"`。
- **只填要改的列**：空列不写回。
- **汇总行**：有下级任务的行是汇总行，工期/日期/进度/资源由 Project 汇总，写了也会被跳过并提示。

完整列定义见 [`docs/plan-template.md`](docs/plan-template.md)，可直接用的模板见 [`templates/项目计划模板.md`](templates/项目计划模板.md)。

## 安全约定

- 默认先备份到 `<文件目录>/.dsh-msproject/backups/`（保留 20 份），可用 `backup=false` 关掉、`backupDir` 换目录。
- 任何一条操作失败都不保存（`allowPartial=false`）；修正后重跑即可。
- Project 是单实例：用户开着 Project 时插件附着到它（不退出、不改可见性），只关闭自己打开的工程；`keepOpen=true` 留工程给人工检查，`save=false` 只改不落盘。
- 回写要求文件可写；`.mpp` 被本机 Excel/Project 独占打开时可能失败，先关掉。

## 已知限制

- 只支持 Windows 回写（COM）；读取（MPXJ）跨平台。
- 加密/受密码保护的 `.mpp`、或 MPXJ 尚不支持的极新格式，读取会失败；此时可用 Project 打开后另存为 MSPDI `.xml` 再读（`msproject_read` 认 `.xml`）。
- 回写不处理基线（Baseline）与任务分派视图的日历级细节。
- 在中间插入任务依赖 Project 的插入行为（EditGoTo + InsertTask），需要 Project 窗口未处于模态对话框状态。

## 目录

```
index.js                    插件入口（注册 3 个工具 + skill）
lib/tools/                  doctor / read / write
lib/engine/                 单位与日期、MPXJ 调用、MSPDI 解析、统一模型、计划文档解析、计划编译、xlsx、COM 桥调用
scripts/msproject.ps1       Project COM / Interop 桥（Windows PowerShell 5.1）
scripts/make-sample.ps1     生成演示用 Sample.mpp（开发期工具）
templates/项目计划模板.md    可直接填写的导入模板
docs/plan-template.md       列定义说明
docs/DETAIL.md              插件详情页
samples/Sample.mpp          演示/测试用计划
locale/                     插件标题与描述（中/英）
icon.svg                    插件图标
```

## 许可

MIT。MPXJ 原生二进制由 [`@byteink/mppjs`](https://www.npmjs.com/package/@byteink/mppjs) 提供（MPXJ 为 LGPL-2.1-or-later，转换器二进制以子进程方式调用）。详见 `NOTICE`。
