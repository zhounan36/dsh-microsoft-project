# 生成演示/测试用计划 samples\Sample.mpp（开发期工具，不随插件发布）
# 用到的都是探针验证过的调用：FileOpenEx / Tasks.Add / Predecessors / ResourceNames / FileSaveAs / FileCloseEx。
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$ErrorActionPreference = 'Stop'
$wasRunning = (Get-Process winproj -ErrorAction SilentlyContinue) -ne $null
$out = Split-Path -Parent $PSScriptRoot
$out = Join-Path $out 'samples'
$mpp = Join-Path $out 'Sample.mpp'
if (Test-Path $mpp) { Remove-Item $mpp -Force }
$app = New-Object -ComObject MSProject.Application
if (-not $wasRunning) { $app.Visible = $false }
$app.DisplayAlerts = $false
$proj = $app.Projects.Add()
$proj.Title = 'ERP 系统实施项目（示例）'
$proj.Author = 'dsh-microsoft-project'
$proj.Company = '示例公司'
$proj.Manager = '项目经理'
$proj.Subject = '项目计划示例'
$proj.StatusDate = [datetime]'2026-12-05 17:00'
$proj.Comments = "由 scripts/make-sample.ps1 生成，用于测试 msproject_read / msproject_write。"

# 资源
$res = @{}
foreach ($r in @(@{n='张三';g='研发部';u=1.0;rate=150}, @{n='李四';g='研发部';u=1.0;rate=120}, @{n='王五';g='测试部';u=0.5;rate=100}, @{n='服务器';t=1})) {
  $x = $proj.Resources.Add($r.n)
  if ($r.t -eq 1) { $x.Type = 1 } else { $x.Type = 0 }
  $x.Group = $r.g
  if ($r.u) { $x.MaxUnits = $r.u }
  if ($r.rate) { $x.StandardRate = $r.rate }
  $res[$r.n] = $x
}

# 任务：名称、大纲级别、工期（天）、前置（ID+类型+lag）、资源、进度
$plan = @(
  @{ n='一、项目启动'; l=1 },
  @{ n='项目立项会'; l=2; d=1; res='张三'; notes='启动会，明确范围与干系人。' },
  @{ n='项目章程签署'; l=2; d=0; pred='2FS'; mil=$true; text1='里程碑' },
  @{ n='二、需求分析'; l=1 },
  @{ n='业务调研'; l=2; d=5; pred='3FS'; res='张三,李四' },
  @{ n='需求规格编写'; l=2; d=5; pred='5FS+1d'; res='张三' },
  @{ n='需求评审'; l=2; d=1; pred='6FS'; res='张三,李四,王五' },
  @{ n='三、系统设计'; l=1 },
  @{ n='概要设计'; l=2; d=4; pred='7FS'; res='李四' },
  @{ n='详细设计'; l=2; d=6; pred='9SS+2d'; res='李四' },
  @{ n='设计评审'; l=2; d=1; pred='10FS'; res='李四,张三' },
  @{ n='四、开发与测试'; l=1 },
  @{ n='模块开发'; l=2; d=15; pred='11FS'; res='张三,李四'; pct=40 },
  @{ n='单元测试'; l=2; d=5; pred='13FS-2d'; res='王五' },
  @{ n='集成测试'; l=2; d=8; pred='14FS'; res='王五'; pct=100 },
  @{ n='五、上线准备'; l=1 },
  @{ n='用户培训'; l=2; d=3; pred='15FS'; res='服务器' },
  @{ n='试运行'; l=2; d=10; pred='17FS'; text1='试运行阶段'; deadline=(Get-Date '2027-03-31 17:00') },
  @{ n='正式上线'; l=2; d=0; pred='18FS'; mil=$true }
)
$tasks = @()
foreach ($t in $plan) {
  $x = $proj.Tasks.Add($t.n)
  $x.OutlineLevel = $t.l
  if ($t.d -ne $null) { $x.Duration = 480 * [int]$t.d }
  if ($t.mil) { $x.Milestone = $true; $x.Duration = 0 }
  if ($t.pred) { $x.Predecessors = $t.pred }
  if ($t.res) { $x.ResourceNames = $t.res }
  if ($t.pct -ne $null) { $x.PercentComplete = [int]$t.pct; $x.ActualStart = [datetime]'2026-12-08 08:00' }
  if ($t.notes) { $x.Notes = $t.notes }
  if ($t.text1) { $x.Text1 = $t.text1 }
  if ($t.deadline) { $x.Deadline = $t.deadline }
  $tasks += $x
}
# 修改一点实际状态，便于演示进度回写
$tasks[4].PercentComplete = 60
$tasks[4].ActualStart = [datetime]'2026-12-08 08:00'
$tasks[12].PercentComplete = 35
$tasks[12].ActualStart = [datetime]'2026-12-08 08:00'
try { $app.CalculateAll() } catch {}
$app.FileSaveAs($mpp)
$app.FileCloseEx(0)
if (-not $wasRunning) { $app.Quit() }
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
Write-Output ("sample written: " + $mpp + " (" + (Get-Item $mpp).Length + " bytes)")
