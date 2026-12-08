Microsoft Project 计划读写：读取用 MPXJ，回写用 COM / Interop。

## 能做什么

- 读 `.mpp`（也认 MSPDI `.xml` / `.mpx`）：任务树（ID、UID、WBS、大纲级别、工期、起止、进度、前置与延迟、资源与投入比例、备注、自定义字段）、资源、资源分配。读取由 MPXJ 原生二进制完成，不装 Microsoft Project、也不需要 Java；典型计划读取在 0.2 秒内。
- 写回 Project：更新进度与实际日期、改任务名/工期/日期/备注，新增任务（可指定插在哪个任务之后、大纲级别）、删除任务、设置前置关系（FS/SS/FF/SF + 延迟或负延迟）、分配与取消资源、批量重建、新建工程另存。
- 导入格式：Markdown 表格、CSV、Excel（第一张表）、YAML、JSON。列名中英文都认，空列不动。前置任务支持 `@n` 引用文档内行号，新建计划时不必先知道 Project 的 ID。

## 怎么用

1. 先问环境：`msproject_doctor`（可选 `deep=true` 真正连 Project）。
2. 读计划：`msproject_read file=计划.mpp`。要改已有计划时把返回里的 UID 带上，它是唯一稳定匹配键。
3. 准备改动：用 Markdown 表格写「要改哪些行、改成什么」，或直接编辑 `msproject_read` 导出的 CSV。
4. 预演：`msproject_write apply=false`，确认每行是「更新 / 插入 / 未匹配」以及字段前后值。
5. 写入：同一份文档 `apply=true`。插件先备份原文件，全部操作成功才保存；失败不落盘。

## 边界与限制

- 回写仅 Windows，且需要本机安装 Microsoft Project；读取不受这两个限制。
- 汇总行（有下级任务）的工期、日期、进度、资源由 Project 汇总，写入会被跳过并提示。
- 插入位置依赖 Project 自身的行插入；若 Project 正被用户操作（模态对话框）时可能失败，报错会说明。
- 不处理基线比较、多项目主计划、Project Server 发布等高级功能。
- 加密或极新格式的 `.mpp` 可能读不了：用 Project 打开另存为 `.xml` 后再读。

## 安全

- 写回默认备份到 `.dsh-msproject/backups/`，保留最近 20 份。
- 默认「全部成功才保存」，可用 `allowPartial=true` 改为部分成功也保存。
- `save=false` 只改 Project 里打开的工程、不落盘；`keepOpen=true` 写完不关闭工程，便于人工检查。
- 用户已开着 Project 时，插件附着到该实例，不会退出它，也不会改动它的可见性。
