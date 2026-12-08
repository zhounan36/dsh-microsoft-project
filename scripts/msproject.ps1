# dsh-microsoft-project —— Microsoft Project COM/Interop 桥（Windows PowerShell 5.1）
#
# 用法：powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File msproject.ps1 -RequestFile req.json -ResponseFile resp.json [-LogFile log.txt]
# 请求 / 响应都是 UTF-8 JSON 文件；stdout 只写诊断，不写业务数据。
#
# action：
#   doctor  —— 检查 Project COM 是否可用、版本、是否在运行、打开了哪些工程
#   read    —— 读取一个 .mpp（或当前已打开的工程）为 JSON 快照
#   apply   —— 执行 ops（dryRun=true 时只解析目标、给出 before/after，不改任何东西）
#
# 本机实测得到的事实（2026-12，Project 16.0 / Office C2R）：
#   * Project 是单实例 COM 服务器：New-Object 在 Project 已运行时直接返回用户正在用的实例，
#     所以「不是我们拉起的实例」绝不能 Quit / 改 Visible；工程只关我们自己打开的那个。
#   * Project.SaveAs 会无限挂起（隐藏弹窗），必须用 Application.FileSave / FileSaveAs / FileCloseEx。
#   * Duration / Lag 的单位是「分钟」（480 = 1 个 8h 工作日），DurationText 是本地化字符串。
#   * 日期字段的 NA 读出来是字符串 "NA"。
#   * 在中间插入任务：Application.EditGoTo(行号) 后 InsertTask() 会在该行之上插入一行。
#   * 前置关系用 Predecessors 字符串（"2FS+1d;5SS"），单位 d/h/w/% 可用，本地化后显示为「个工作日」。
#   * 退出前必须把打开的工程全部关掉，否则 Quit 会弹保存提示并挂起。

param(
  [Parameter(Mandatory = $true)][string]$RequestFile,
  [Parameter(Mandatory = $true)][string]$ResponseFile,
  [string]$LogFile
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$script:Utf8 = [System.Text.UTF8Encoding]::new($false)
$script:LogLines = New-Object System.Collections.ArrayList
$script:WasRunning = $false
# Project 的前置/资源列表分隔符跟随 Windows 区域设置（本机为逗号；分号会报「前置任务信息有问题」）
$script:Sep = [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ListSeparator
if ([string]::IsNullOrEmpty($script:Sep)) { $script:Sep = ',' }
$script:App = $null
$script:Proj = $null
$script:OpenedByUs = $false
$script:PrevAlerts = $null
$script:NewKeys = @{}          # insertTask 的 key -> UniqueID
$script:ByUid = @{}
$script:ById = @{}
$script:ByWbs = @{}
$script:ByName = @{}           # 小写名称 -> Task 列表
$script:IndexBuilt = $false

function Write-Log([string]$message) {
  $line = (Get-Date -Format 'HH:mm:ss.fff') + ' ' + $message
  [void]$script:LogLines.Add($line)
  if ($LogFile -ne '') { [IO.File]::AppendAllText($LogFile, $line + "`r`n", $script:Utf8) }
}

function Write-Response($payload) {
  $payload['log'] = @($script:LogLines.ToArray())
  $json = $payload | ConvertTo-Json -Depth 14 -Compress
  [IO.File]::WriteAllText($ResponseFile, $json, $script:Utf8)
}

# ---------- 值转换 ----------
function To-DateStr($value) {
  if ($null -eq $value) { return $null }
  if ($value -is [datetime]) { return $value.ToString('yyyy-MM-ddTHH:mm:ss') }
  if ($value -is [double]) { return $null }
  $s = [string]$value
  if ($s -eq '' -or $s -eq 'NA') { return $null }
  return $s
}
function From-DateValue($value, [bool]$isFinish) {
  if ($null -eq $value) { return $null }
  if ($value -is [datetime]) { return $value }
  $s = ([string]$value).Trim()
  if ($s -eq '' -or $s -eq 'NA') { return $null }
  $s = $s -replace '/', '-'
  $s = $s -replace '\.', '-'
  if ($s -match '^(\d{4})-(\d{1,2})-(\d{1,2})$') {
    $time = if ($isFinish) { '17:00:00' } else { '08:00:00' }
    $s = $s + 'T' + $time
  }
  elseif ($s -match '^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})$') { $s = $s + ':00' }
  return [datetime]::Parse($s, [System.Globalization.CultureInfo]::InvariantCulture)
}
function To-Minutes($value) {
  if ($null -eq $value) { return $null }
  if ($value -is [int] -or $value -is [long] -or $value -is [double] -or $value -is [decimal]) { return [int][math]::Round([double]$value) }
  $s = ([string]$value).Trim()
  if ($s -eq '' -or $s -eq 'NA') { return $null }
  $v = 0.0
  if ([double]::TryParse($s, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return [int][math]::Round($v) }
  return $null
}
function To-NumberOrNull($value) {
  if ($null -eq $value) { return $null }
  if ($value -is [int] -or $value -is [long] -or $value -is [double] -or $value -is [decimal]) { return [double]$value }
  $s = ([string]$value).Trim()
  if ($s -eq '' -or $s -eq 'NA') { return $null }
  return $s
}

# ---------- 任务索引 ----------
function Build-Index {
  $script:ByUid = @{}; $script:ById = @{}; $script:ByWbs = @{}; $script:ByName = @{}
  foreach ($t in $script:Proj.Tasks) {
    if ($null -eq $t) { continue }
    $script:ByUid[[int]$t.UniqueID] = $t
    $script:ById[[int]$t.ID] = $t
    $wbs = [string]$t.OutlineNumber
    if ($wbs -ne '' -and -not $script:ByWbs.ContainsKey($wbs)) { $script:ByWbs[$wbs] = $t }
    $key = ([string]$t.Name).ToLowerInvariant()
    if ($key -ne '') {
      if (-not $script:ByName.ContainsKey($key)) { $script:ByName[$key] = New-Object System.Collections.ArrayList }
      [void]$script:ByName[$key].Add($t)
    }
  }
  $script:IndexBuilt = $true
}
function Ensure-Index { if (-not $script:IndexBuilt) { Build-Index } }

# $ref：PSCustomObject { uid | id | wbs | name | key } 或字符串 "#12" / "u12" / "uid:12" / "w2.1" / "wbs:2.1" / "@3" / "key:r3" / 名称
function Resolve-TaskRef($ref) {
  Ensure-Index
  $uid = $null; $id = $null; $wbs = $null; $name = $null; $key = $null
  if ($ref -is [string]) {
    $s = ([string]$ref).Trim()
    if ($s -eq '') { return @{ task = $null; error = '空的 task 引用' } }
    if ($s -match '^#(\d+)$') { $id = [int]$Matches[1] }
    elseif ($s -match '^(?:u|uid:)(\d+)$') { $uid = [int]$Matches[1] }
    elseif ($s -match '^(?:w|wbs:)(\d+(?:\.\d+)*)$') { $wbs = $Matches[1] }
    elseif ($s -match '^@(.+)$') { $key = $Matches[1] }
    else { $name = $s }
  }
  elseif ($null -ne $ref) {
    foreach ($p in $ref.PSObject.Properties) {
      switch -Regex ($p.Name) {
        '^uid$|^uniqueId$' { $uid = [int]$p.Value }
        '^id$|^taskId$|^row$' { $id = [int]$p.Value }
        '^wbs$|^outlineNumber$' { $wbs = [string]$p.Value }
        '^name$|^taskName$' { $name = [string]$p.Value }
        '^key$|^rowKey$' { $key = [string]$p.Value }
      }
    }
  }
  else { return @{ task = $null; error = '缺少 task 引用' } }

  $task = $null; $how = ''
  if ($null -ne $uid) {
    if ($script:NewKeys.ContainsKey([string]$uid)) { $uid = [int]$script:NewKeys[[string]$uid] }
    if ($script:ByUid.ContainsKey($uid)) { $task = $script:ByUid[$uid]; $how = "uid $uid" }
    else { return @{ task = $null; error = "找不到 UniqueID=$uid 的任务" } }
  }
  elseif ($null -ne $key -or $null -ne $ref.key) {
    $k = if ($null -ne $key) { $key } else { [string]$ref.key }
    if ($script:NewKeys.ContainsKey($k)) {
      $u = $script:NewKeys[$k]
      if ($u -is [int] -or $u -is [long]) { $task = $script:ByUid[[int]$u]; $how = "key $k -> uid $u" }
      else { return @{ task = $null; pending = $true; key = $k; how = "key $k（本次新插入）" } }
    }
    else { return @{ task = $null; error = "找不到本次新插入的任务 key=$k" } }
  }
  elseif ($null -ne $id) {
    if ($script:ById.ContainsKey($id)) { $task = $script:ById[$id]; $how = "id $id" }
    else { return @{ task = $null; error = "找不到 ID=$id 的任务" } }
  }
  elseif ($null -ne $wbs) {
    if ($script:ByWbs.ContainsKey($wbs)) { $task = $script:ByWbs[$wbs]; $how = "wbs $wbs" }
    else { return @{ task = $null; error = "找不到 WBS=$wbs 的任务" } }
  }
  elseif ($null -ne $name) {
    $k = $name.ToLowerInvariant()
    if (-not $script:ByName.ContainsKey($k)) { return @{ task = $null; error = "找不到名称为「$name」的任务" } }
    $list = $script:ByName[$k]
    if ($list.Count -gt 1) { return @{ task = $null; error = "名称「$name」匹配到 $($list.Count) 个任务，请改用 #ID / uUID / wWBS 指定" } }
    $task = $list[0]; $how = "name $name"
  }
  if ($null -eq $task) { return @{ task = $null; error = '无法解析 task 引用' } }
  return @{ task = $task; how = $how }
}

function Get-PredecessorUids($task) {
  $list = @()
  try { foreach ($p in $task.PredecessorTasks) { if ($null -ne $p) { $list += [int]$p.UniqueID } } } catch { Write-Log ("PredecessorTasks 读取失败: " + $_.Exception.Message) }
  return ,$list
}

function Get-TaskInfo($t) {
  $predUids = Get-PredecessorUids $t
  return [ordered]@{
    id = [int]$t.ID
    uid = [int]$t.UniqueID
    wbs = [string]$t.OutlineNumber
    level = [int]$t.OutlineLevel
    name = [string]$t.Name
    duration = To-Minutes $t.Duration
    durationText = [string]$t.DurationText
    start = To-DateStr $t.Start
    finish = To-DateStr $t.Finish
    actualStart = To-DateStr $t.ActualStart
    actualFinish = To-DateStr $t.ActualFinish
    percentComplete = [int]$t.PercentComplete
    milestone = [bool]$t.Milestone
    summary = [bool]$t.Summary
    critical = [bool]$t.Critical
    estimated = ([string]$t.DurationText).EndsWith('?')
    predecessors = [string]$t.Predecessors
    predecessorUids = $predUids
    resourceNames = [string]$t.ResourceNames
    notes = [string]$t.Notes
    constraintType = [int]$t.ConstraintType
    constraintDate = To-DateStr $t.ConstraintDate
    deadline = To-DateStr $t.Deadline
    priority = [int]$t.Priority
    cost = To-NumberOrNull $t.Cost
    fixedCost = To-NumberOrNull $t.FixedCost
    work = To-Minutes $t.Work
    contact = [string]$t.Contact
    custom = Get-TaskCustom $t
  }
}
function Get-TaskCustom($t) {
  $map = [ordered]@{}
  if ($null -eq $script:CustomFieldsToRead) { return $map }
  foreach ($prop in $script:CustomFieldsToRead) {
    try {
      $v = $t.$($prop)
      if ($null -eq $v) { continue }
      $kind = $script:TaskFieldNames[$prop]
      if ($kind -eq 'date' -or $kind -eq 'dateFinish') { $s = To-DateStr $v; if ($null -ne $s) { $map[$prop] = $s } }
      elseif ($kind -eq 'minutes') { $m = To-Minutes $v; if ($null -ne $m -and $m -ne 0) { $map[$prop] = $m } }
      elseif ($kind -eq 'bool') { if ([bool]$v) { $map[$prop] = $true } }
      elseif ($kind -eq 'number') { $d = To-NumberOrNull $v; if ($null -ne $d) { $map[$prop] = $d } }
      else { $s = [string]$v; if ($s -ne '') { $map[$prop] = $s } }
    } catch { }
  }
  return $map
}
$script:CustomFieldsToRead = $null

# ---------- 字段写入 ----------
function Get-ConstraintCode($value) {
  if ($null -eq $value) { return $null }
  if ($value -is [int] -or $value -is [long] -or $value -is [double]) { return [int]$value }
  $s = ([string]$value).Trim().ToLowerInvariant()
  $map = @{
    'asap' = 0; 'as soon as possible' = 0; '越早越好' = 0; '越快越好' = 0; '0' = 0
    'alap' = 1; 'as late as possible' = 1; '越晚越好' = 1; '1' = 1
    'mso' = 2; 'must start on' = 2; '必须开始于' = 2; '2' = 2
    'mfo' = 3; 'must finish on' = 3; '必须完成于' = 3; '3' = 3
    'snet' = 4; 'start no earlier than' = 4; '不得早于...开始' = 4; '不得早于…开始' = 4; '开始时间不得早于' = 4; '4' = 4
    'snlt' = 5; 'start no later than' = 5; '不得晚于...开始' = 5; '不得晚于…开始' = 5; '开始时间不得晚于' = 5; '5' = 5
    'fnet' = 6; 'finish no earlier than' = 6; '不得早于...完成' = 6; '不得早于…完成' = 6; '完成时间不得早于' = 6; '6' = 6
    'fnlt' = 7; 'finish no later than' = 7; '不得晚于...完成' = 7; '不得晚于…完成' = 7; '完成时间不得晚于' = 7; '7' = 7
  }
  if ($map.ContainsKey($s)) { return [int]$map[$s] }
  throw "无法识别的约束类型「$value」"
}

function Test-TaskFieldName([string]$name) {
  if ($script:TaskFieldNames.ContainsKey($name)) { return $true }
  return ($name -match '^(Text([1-9]|1\d|2\d|30)|Number([1-9]|1\d|20)|Flag([1-9]|1\d|20)|Date([1-9]|10)|Duration([1-9]|10)|Start([1-9]|10)|Finish([1-9]|10)|Cost([1-9]|10))$')
}
$script:TaskFieldNames = @{
  'Name' = 'text'; 'Notes' = 'text'; 'Contact' = 'text'; 'Hyperlink' = 'text'; 'HyperlinkAddress' = 'text'
  'Duration' = 'minutes'; 'DurationText' = 'text'; 'RemainingDuration' = 'minutes'
  'Start' = 'date'; 'Finish' = 'dateFinish'; 'ActualStart' = 'date'; 'ActualFinish' = 'dateFinish'; 'Deadline' = 'dateFinish'; 'ConstraintDate' = 'dateFinish'
  'PercentComplete' = 'percent'; 'Milestone' = 'bool'; 'Priority' = 'int'; 'ConstraintType' = 'constraint'; 'FixedCost' = 'number'
  'Predecessors' = 'text'; 'ResourceNames' = 'text'; 'OutlineLevel' = 'int'
} + @{}
foreach ($i in 1..30) { $script:TaskFieldNames["Text$i"] = 'text' }
foreach ($i in 1..20) { $script:TaskFieldNames["Number$i"] = 'number'; $script:TaskFieldNames["Flag$i"] = 'bool' }
foreach ($i in 1..10) { $script:TaskFieldNames["Date$i"] = 'date'; $script:TaskFieldNames["Duration$i"] = 'minutes'; $script:TaskFieldNames["Start$i"] = 'date'; $script:TaskFieldNames["Finish$i"] = 'dateFinish'; $script:TaskFieldNames["Cost$i"] = 'number' }

function Get-FieldValueForReport($task, [string]$name) {
  try {
    switch ($script:TaskFieldNames[$name]) {
      'date' { return (To-DateStr $task.$($name)) }
      'dateFinish' { return (To-DateStr $task.$($name)) }
      'minutes' { return (To-Minutes $task.$($name)) }
      'percent' { return [int]$task.$($name) }
      'bool' { return [bool]$task.$($name) }
      'int' { return [int]$task.$($name) }
      'number' { return (To-NumberOrNull $task.$($name)) }
      'constraint' { return [int]$task.$($name) }
      default { return [string]$task.$($name) }
    }
  } catch { return $null }
}

function Set-TaskField($task, [string]$name, $value) {
  if (-not (Test-TaskFieldName $name)) { throw "不支持的任务字段「$name」" }
  $kind = $script:TaskFieldNames[$name]
  switch ($kind) {
    'minutes' { $m = To-Minutes $value; if ($null -eq $m) { throw "工期「$value」无法解析为分钟" }; $task.$($name) = [int]$m }
    'date' { $d = From-DateValue $value $false; if ($null -eq $d) { throw "日期「$value」无法解析" }; $task.$($name) = $d }
    'dateFinish' { $d = From-DateValue $value $true; if ($null -eq $d) { throw "日期「$value」无法解析" }; $task.$($name) = $d }
    'percent' { $p = [int][math]::Round([double]$value); if ($p -lt 0 -or $p -gt 100) { throw "百分比 0–100：$value" }; $task.$($name) = $p }
    'bool' { $task.$($name) = [bool]$value }
    'int' { $task.$($name) = [int]$value }
    'number' { $task.$($name) = [double]$value }
    'constraint' { $task.$($name) = (Get-ConstraintCode $value) }
    default { $task.$($name) = [string]$value }
  }
}

# ---------- 资源 ----------
function Find-Resource([string]$name) {
  $key = $name.ToLowerInvariant()
  foreach ($r in $script:Proj.Resources) {
    if ($null -ne $r -and ([string]$r.Name).ToLowerInvariant() -eq $key) { return $r }
  }
  return $null
}
function Get-ResourceType($t) {
  switch ([int]$t) { 0 { return 'work' } 1 { return 'material' } 2 { return 'cost' } default { return 'work' } }
}
function Get-ResourceTypeCode($t) {
  $s = ([string]$t).ToLowerInvariant()
  switch -Regex ($s) {
    '^(1|mat|material|材料)' { return 1 }
    '^(2|cost|成本)' { return 2 }
    default { return 0 }
  }
}
function Get-ResourceInfo($r) {
  return [ordered]@{
    id = [int]$r.ID; uid = [int]$r.UniqueID; name = [string]$r.Name; type = (Get-ResourceType $r.Type)
    maxUnits = $(try { [double]$r.MaxUnits } catch { $null }); standardRate = [string]$r.StandardRate
    group = [string]$r.Group; email = [string]$r.EmailAddress; initials = [string]$r.Initials
    cost = To-NumberOrNull $r.Cost; work = To-Minutes $r.Work; notes = [string]$r.Notes
  }
}

# ---------- 前置关系字符串 ----------
function Get-LinkTypeCode($type) {
  $t = if ($null -eq $type) { 'FS' } else { ([string]$type).ToUpperInvariant() }
  switch ($t) {
    'FS' { return 'FS' } 'FF' { return 'FF' } 'SS' { return 'SS' } 'SF' { return 'SF' }
    '0' { return 'FF' } '1' { return 'FS' } '2' { return 'SF' } '3' { return 'SS' }
    default { throw "无法识别的链接类型「$type」（FS/SS/FF/SF）" }
  }
}
function Format-LagText($lag) {
  if ($null -eq $lag) { return '' }
  $s = ([string]$lag).Trim()
  if ($s -eq '' -or $s -eq '0' -or $s -eq '+0') { return '' }
  if ($s -match '^[+-]?\d') { if ($s -notmatch '^[+-]') { $s = '+' + $s }; return $s }
  return $s
}
# 把一条链接写进 Predecessors 字符串（同一个前置任务已存在则替换）
function Add-PredecessorEntry([string]$existing, $predTask, [string]$typeCode, [string]$lagText) {
  $entries = @()
  foreach ($e in ($existing -split '[,;]')) {
    $e = $e.Trim()
    if ($e -eq '') { continue }
    if ($e -match ('^' + [regex]::Escape([string]$predTask.ID) + '(?![0-9])')) { continue }
    $entries += $e
  }
  $entry = [string]$predTask.ID + $typeCode + $lagText
  $entries += $entry
  return ($entries -join $script:Sep)
}
function Remove-PredecessorEntry([string]$existing, $predTask) {
  $entries = @()
  foreach ($e in ($existing -split '[,;]')) {
    $e = $e.Trim()
    if ($e -eq '') { continue }
    if ($e -match ('^' + [regex]::Escape([string]$predTask.ID) + '(?![0-9])')) { continue }
    $entries += $e
  }
  return ($entries -join $script:Sep)
}

# ---------- 应用 op ----------
function New-OpResult($op, [int]$index) {
  return [ordered]@{ index = $index; op = [string]$op.op; status = 'ok'; target = $null; before = $null; after = $null; message = ''; key = $(if ($op.PSObject.Properties['key']) { [string]$op.key } else { $null }) }
}
function Set-OpTarget($result, $task, [string]$how) {
  $result.target = [ordered]@{ id = [int]$task.ID; uid = [int]$task.UniqueID; wbs = [string]$task.OutlineNumber; name = [string]$task.Name; resolvedBy = $how }
}

function Apply-SetFields($op, $result, [bool]$dryRun) {
  $r = Resolve-TaskRef $(if ($op.PSObject.Properties['task']) { $op.task } else { $null })
  if ($null -eq $r.task) {
    if ($r.pending -and $dryRun) { $result.target = [ordered]@{ pending = $true; key = $r.key }; $result.message = '目标是本次新插入的任务，应用时按顺序执行'; return }
    throw $r.error
  }
  $task = $r.task
  Set-OpTarget $result $task $r.how
  $fields = @{}
  if ($op.PSObject.Properties['fields'] -and $null -ne $op.fields) {
    foreach ($p in $op.fields.PSObject.Properties) { $fields[$p.Name] = $p.Value }
  }
  if ($fields.Count -eq 0) { throw 'setFields 没有 fields' }
  $before = [ordered]@{}; $after = [ordered]@{}
  # 进度自动补实际日期：有进度没实际开始 → 用当前开始；100% 没实际完成 → 用当前完成
  if ($fields.ContainsKey('PercentComplete') -and -not $fields.ContainsKey('ActualStart') -and ($op.autoActuals -ne $false)) {
    $pct = [int][math]::Round([double]$fields['PercentComplete'])
    $curStart = To-DateStr $task.Start
    if ($pct -gt 0 -and $null -ne $curStart -and $null -eq (To-DateStr $task.ActualStart)) { $fields['ActualStart'] = $curStart; $result.message += '自动补 ActualStart=当前开始；' }
    if ($pct -ge 100 -and $null -ne (To-DateStr $task.Finish) -and $null -eq (To-DateStr $task.ActualFinish)) { $fields['ActualFinish'] = (To-DateStr $task.Finish); $result.message += '自动补 ActualFinish=当前完成；' }
  }
  $fieldOrder = { param($n) switch ($n) { 'PercentComplete' { 0 } 'ActualStart' { 1 } 'ActualFinish' { 2 } 'Notes' { 9 } default { 5 } } }
  $names = @($fields.Keys | Sort-Object -Property @{ Expression = { & $fieldOrder $_ } })
  foreach ($name in $names) {
    if (-not (Test-TaskFieldName $name)) { throw "不支持的任务字段「$name」" }
    if ([bool]$task.Summary -and @('Duration','Start','Finish','PercentComplete','ActualStart','ActualFinish','Milestone','RemainingDuration','Predecessors') -contains $name) {
      $result.message += "「$name」对汇总任务只读，已跳过；"; continue
    }
    $before[$name] = Get-FieldValueForReport $task $name
    if ($dryRun) {
      $v = $fields[$name]
      switch ($script:TaskFieldNames[$name]) {
        'minutes' { $after[$name] = To-Minutes $v }
        'date' { $after[$name] = $(if ($null -ne (From-DateValue $v $false)) { (From-DateValue $v $false).ToString('yyyy-MM-ddTHH:mm:ss') } else { $null }) }
        'dateFinish' { $after[$name] = $(if ($null -ne (From-DateValue $v $true)) { (From-DateValue $v $true).ToString('yyyy-MM-ddTHH:mm:ss') } else { $null }) }
        'constraint' { $after[$name] = Get-ConstraintCode $v }
        'percent' { $after[$name] = [int][math]::Round([double]$v) }
        'int' { $after[$name] = [int]$v }
        'bool' { $after[$name] = [bool]$v }
        'number' { $after[$name] = [double]$v }
        default { $after[$name] = [string]$v }
      }
    }
    else {
      Set-TaskField $task $name $fields[$name]
      $after[$name] = Get-FieldValueForReport $task $name
    }
  }
  $result.before = $before; $result.after = $after
}

function Insert-TaskRow($op, $result, [bool]$dryRun) {
  $name = if ($op.PSObject.Properties['name'] -and $null -ne $op.name) { [string]$op.name } elseif ($op.PSObject.Properties['fields'] -and $op.fields.PSObject.Properties['Name']) { [string]$op.fields.Name } else { throw 'insertTask 缺少 name' }
  $level = if ($op.PSObject.Properties['outlineLevel'] -and $null -ne $op.outlineLevel) { [int]$op.outlineLevel } else { 1 }
  $after = $null; $pendingAfter = $false
  if ($op.PSObject.Properties['afterTask'] -and $null -ne $op.afterTask) {
    $r = Resolve-TaskRef $op.afterTask
    if ($null -eq $r.task) {
      if ($r.pending -and $dryRun) { $pendingAfter = $true } else { throw ("afterTask 解析失败：" + $r.error) }
    }
    else { $after = $r.task }
  }
  if ($op.PSObject.Properties['key'] -and $null -ne $op.key) {
    if ($dryRun) { $script:NewKeys[[string]$op.key] = 'pending' }
  }
  if ($dryRun) {
    $pos = if ($pendingAfter) { '插在本次新插入的上一个任务之后' } elseif ($null -ne $after) { "插在 ID=$($after.ID)「$($after.Name)」之后" } elseif ($op.atTop -eq $true) { '插在最前' } else { '追加到末尾' }
    $result.after = [ordered]@{ name = $name; outlineLevel = $level; position = $pos }
    $result.message = $pos
    return
  }
  $new = $null
  $taskCount = 0
  try { $taskCount = [int]$script:Proj.Tasks.Count } catch { $taskCount = 0 }
  # 定位插入行：EditGoTo(行) + InsertTask() 会在该行之上插入；新行默认名是本地化的「<新任务>」，
  # 所以用「行上的 UniqueID 变了 + 总行数 +1」判断是否真的插进去了，否则追加到末尾。
  $targetRow = 0
  if ($null -ne $after) { $targetRow = [int]$after.ID + 1 }
  elseif ($op.atTop -eq $true -and $taskCount -gt 0) { $targetRow = 1 }
  # 目标行超出当前行数 = 插在最后一行之后，直接追加（EditGoTo 会报「参数值无效」）
  if ($targetRow -gt $taskCount) { $targetRow = 0 }
  if ($targetRow -gt 0) {
    try {
      $prevUid = -1
      $prev = $script:Proj.Tasks.Item($targetRow)
      if ($null -ne $prev) { $prevUid = [int]$prev.UniqueID }
      [void]$script:App.EditGoTo($targetRow)
      [void]$script:App.InsertTask()
      $candidate = $script:Proj.Tasks.Item($targetRow)
      if ($null -ne $candidate -and [int]$candidate.UniqueID -ne $prevUid -and [int]$script:Proj.Tasks.Count -eq ($taskCount + 1)) { $new = $candidate }
      else { Write-Log 'InsertTask 未生效，改为追加' }
    } catch { Write-Log ("EditGoTo/InsertTask 失败，改为追加: " + $_.Exception.Message) }
  }
  if ($null -eq $new) { $new = $script:Proj.Tasks.Add($name) }
  $new.Name = $name
  try { $new.OutlineLevel = $level } catch { Write-Log ("OutlineLevel 设置失败: " + $_.Exception.Message) }
  $fields = @{}
  if ($op.PSObject.Properties['fields'] -and $null -ne $op.fields) { foreach ($p in $op.fields.PSObject.Properties) { $fields[$p.Name] = $p.Value } }
  $fields.Remove('Name')
  foreach ($n in @($fields.Keys)) { Set-TaskField $new $n $fields[$n] }
  if ($op.PSObject.Properties['key'] -and $null -ne $op.key) { $script:NewKeys[[string]$op.key] = [int]$new.UniqueID }
  $script:ByUid[[int]$new.UniqueID] = $new
  $script:ById[[int]$new.ID] = $new
  try { $wbs = [string]$new.OutlineNumber; if ($wbs -ne '' -and -not $script:ByWbs.ContainsKey($wbs)) { $script:ByWbs[$wbs] = $new } } catch { }
  Set-OpTarget $result $new 'new'
  $result.after = Get-TaskInfo $new
  $result.message = "新任务 ID=$($new.ID) UID=$($new.UniqueID) WBS=$($new.OutlineNumber)"
}

function Apply-DeleteTask($op, $result, [bool]$dryRun) {
  $r = Resolve-TaskRef $(if ($op.PSObject.Properties['task']) { $op.task } else { $null })
  if ($null -eq $r.task) {
    if ($r.pending -and $dryRun) { $result.target = [ordered]@{ pending = $true; key = $r.key }; $result.message = '目标是本次新插入的任务，应用时按顺序执行'; return }
    throw $r.error
  }
  $task = $r.task
  Set-OpTarget $result $task $r.how
  $result.before = Get-TaskInfo $task
  if ([bool]$task.Summary) {
    $children = @()
    $cid = [int]$task.ID; $clevel = [int]$task.OutlineLevel
    for ($i = $cid + 1; $i -le [int]$script:Proj.Tasks.Count; $i++) {
      $c = $script:Proj.Tasks.Item($i)
      if ($null -eq $c) { continue }
      if ([int]$c.OutlineLevel -le $clevel) { break }
      $children += [string]$c.Name
    }
    if ($children.Count -gt 0) { $result.message = "汇总任务，将连同 $($children.Count) 个子任务一起删除：" + ($children -join '、') }
  }
  if (-not $dryRun) { $task.Delete() }
}

function Apply-Link($op, $result, [bool]$dryRun, [bool]$unlink) {
  $pr = Resolve-TaskRef $(if ($op.PSObject.Properties['predecessor']) { $op.predecessor } else { $null })
  $sr = Resolve-TaskRef $(if ($op.PSObject.Properties['successor']) { $op.successor } else { $null })
  if (($null -eq $pr.task -and -not ($pr.pending -and $dryRun)) -or ($null -eq $sr.task -and -not ($sr.pending -and $dryRun))) {
    if ($null -eq $pr.task) { throw ("predecessor 解析失败：" + $pr.error) } else { throw ("successor 解析失败：" + $sr.error) }
  }
  if ($null -eq $pr.task -or $null -eq $sr.task) {
    $result.target = [ordered]@{ pending = $true }
    $result.message = '前置或后继任务为本次新插入的任务，应用时按顺序建立链接'
    return
  }
  $pred = $pr.task; $succ = $sr.task
  Set-OpTarget $result $succ $sr.how
  $existing = [string]$succ.Predecessors
  $result.before = [ordered]@{ predecessors = $existing }
  $typeCode = 'FS'; $lagText = ''
  if (-not $unlink) {
    $typeCode = Get-LinkTypeCode $(if ($op.PSObject.Properties['type'] -and $null -ne $op.type) { [string]$op.type } else { 'FS' })
    $lagText = Format-LagText $(if ($op.PSObject.Properties['lag'] -and $null -ne $op.lag) { $op.lag } else { '' })
  }
  if ($unlink) { $newText = Remove-PredecessorEntry $existing $pred; $desc = "解除 $($pred.ID)→$($succ.ID)" }
  else { $newText = Add-PredecessorEntry $existing $pred $typeCode $lagText; $desc = "链接 $($pred.ID)$typeCode$lagText → $($succ.ID)" }
  $result.after = [ordered]@{ predecessors = $newText }
  $result.message = "$desc（前置「$($pred.Name)」→ 后继「$($succ.Name)」）"
  Write-Log ("link: existing='" + $existing + "' newText='" + $newText + "' sep='" + $script:Sep + "'")
  if (-not $dryRun) { $succ.Predecessors = $newText; $result.after.predecessors = [string]$succ.Predecessors }
}

function Apply-SetLinks($op, $result, [bool]$dryRun) {
  $r = Resolve-TaskRef $(if ($op.PSObject.Properties['task']) { $op.task } else { $null })
  if ($null -eq $r.task) {
    if ($r.pending -and $dryRun) { $result.target = [ordered]@{ pending = $true; key = $r.key }; $result.message = '目标是本次新插入的任务，应用时按顺序执行'; return }
    throw $r.error
  }
  $task = $r.task
  Set-OpTarget $result $task $r.how
  $desired = @()
  if ($op.PSObject.Properties['links'] -and $null -ne $op.links) { foreach ($l in @($op.links)) { $desired += , $l } }
  $entries = @(); $descs = @(); $pendingCount = 0
  foreach ($l in $desired) {
    $pr = Resolve-TaskRef $l.predecessor
    if ($null -eq $pr.task) {
      if ($pr.pending -and $dryRun) { $pendingCount++; continue }
      throw ("前置任务解析失败：" + $pr.error)
    }
    $tc = Get-LinkTypeCode $(if ($l.PSObject.Properties['type'] -and $null -ne $l.type) { [string]$l.type } else { 'FS' })
    $lt = Format-LagText $(if ($l.PSObject.Properties['lag'] -and $null -ne $l.lag) { $l.lag } else { '' })
    $entries += ([string]$pr.task.ID + $tc + $lt)
    $descs += ("$($pr.task.ID)$tc$lt")
  }
  $newText = ($entries -join $script:Sep)
  $result.before = [ordered]@{ predecessors = [string]$task.Predecessors }
  $result.after = [ordered]@{ predecessors = $newText }
  $result.message = '前置任务：' + $(if ($newText -eq '') { '（清空）' } else { $newText }) + $(if ($pendingCount -gt 0) { "；另有 $pendingCount 个前置为本次新插入任务" } else { '' })
  if (-not $dryRun) { $task.Predecessors = $newText; $result.after.predecessors = [string]$task.Predecessors }
}

function Get-AssignmentNames($task) {
  $map = [ordered]@{}
  try {
    foreach ($a in $task.Assignments) {
      if ($null -eq $a) { continue }
      $map[([string]$a.ResourceName).ToLowerInvariant()] = @{ units = $(try { [double]$a.Units } catch { 1.0 }); assignment = $a }
    }
  } catch { Write-Log ("Assignments 读取失败: " + $_.Exception.Message) }
  return $map
}
function Apply-SetAssignments($op, $result, [bool]$dryRun) {
  $r = Resolve-TaskRef $(if ($op.PSObject.Properties['task']) { $op.task } else { $null })
  if ($null -eq $r.task) {
    if ($r.pending -and $dryRun) { $result.target = [ordered]@{ pending = $true; key = $r.key }; $result.message = '目标是本次新插入的任务，应用时按顺序执行'; return }
    throw $r.error
  }
  $task = $r.task
  Set-OpTarget $result $task $r.how
  if ([bool]$task.Summary) { throw '汇总任务不能分配资源' }
  $desired = @()
  if ($op.PSObject.Properties['resources'] -and $null -ne $op.resources) { foreach ($x in @($op.resources)) { $desired += , $x } }
  $autoCreate = ($op.autoCreateResources -ne $false)
  $current = Get-AssignmentNames $task
  $result.before = [ordered]@{ resourceNames = [string]$task.ResourceNames }
  $remove = @(); $add = @(); $notes = @()
  $want = @{}
  foreach ($x in $desired) {
    $name = [string]$x.name; $units = $(if ($x.PSObject.Properties['units'] -and $null -ne $x.units) { [double]$x.units } else { $null })
    $want[$name.ToLowerInvariant()] = $true
    if ($current.Contains($name.ToLowerInvariant())) {
      if ($null -ne $units -and [math]::Abs([double]$current[$name.ToLowerInvariant()].units - $units) -gt 0.0001) {
        $remove += $name; $add += @{ name = $name; units = $units }
      }
    }
    else { $add += @{ name = $name; units = $units } }
  }
  foreach ($k in @($current.Keys)) { if (-not $want.ContainsKey($k)) { $remove += $k } }
  foreach ($name in $remove) { if (-not $dryRun) { $current[$name.ToLowerInvariant()].assignment.Delete() }; $notes += "移除 $name" }
  foreach ($x in $add) {
    $res = Find-Resource $x.name
    if ($null -eq $res) {
      if (-not $autoCreate) { throw "资源「$($x.name)」不存在（autoCreateResources=false）" }
      if ($dryRun) { $notes += "新建资源 $($x.name)" }
      else { $res = $script:Proj.Resources.Add($x.name); $res.Type = 0; $notes += "新建资源 $($x.name)" }
    }
    $piece = $x.name
    if ($null -ne $x.units) { $piece = $x.name + '[' + ([math]::Round([double]$x.units * 100)).ToString('0', [System.Globalization.CultureInfo]::InvariantCulture) + '%]' }
    if (-not $dryRun) {
      $cur = [string]$task.ResourceNames
      $task.ResourceNames = $(if ($cur -eq '') { $piece } else { $cur + $script:Sep + $piece })
    }
    $notes += "分配 $piece"
  }
  $result.after = [ordered]@{ resourceNames = $(if ($dryRun) { (($desired | ForEach-Object { $_.name }) -join ';') } else { [string]$task.ResourceNames }) }
  $result.message = ($notes -join '；')
}

function Apply-AddResource($op, $result, [bool]$dryRun) {
  $name = [string]$op.name
  if ($name -eq '') { throw 'addResource 缺少 name' }
  $res = Find-Resource $name
  $created = $false
  if ($null -eq $res) {
    if ($dryRun) { $result.message = "新建资源「$name」"; $result.after = [ordered]@{ name = $name }; return }
    $res = $script:Proj.Resources.Add($name); $created = $true
  }
  if (-not $dryRun) {
    if ($op.PSObject.Properties['type'] -and $null -ne $op.type) { $res.Type = (Get-ResourceTypeCode $op.type) }
    if ($op.PSObject.Properties['maxUnits'] -and $null -ne $op.maxUnits) { $res.MaxUnits = [double]$op.maxUnits }
    if ($op.PSObject.Properties['standardRate'] -and $null -ne $op.standardRate) { $res.StandardRate = [double]$op.standardRate }
    if ($op.PSObject.Properties['group'] -and $null -ne $op.group) { $res.Group = [string]$op.group }
    if ($op.PSObject.Properties['email'] -and $null -ne $op.email) { $res.EmailAddress = [string]$op.email }
    if ($op.PSObject.Properties['initials'] -and $null -ne $op.initials) { $res.Initials = [string]$op.initials }
    if ($op.PSObject.Properties['notes'] -and $null -ne $op.notes) { $res.Notes = [string]$op.notes }
  }
  $result.target = [ordered]@{ id = [int]$res.ID; uid = [int]$res.UniqueID; name = [string]$res.Name }
  $result.after = Get-ResourceInfo $res
  $result.message = $(if ($created) { '已新建' } else { '已存在，更新字段' })
}

$script:ProjectFieldNames = @{ 'Title' = 'text'; 'Subject' = 'text'; 'Author' = 'text'; 'Company' = 'text'; 'Manager' = 'text'; 'Comments' = 'text'; 'StatusDate' = 'date'; 'StartDate' = 'date'; 'Keywords' = 'text'; 'Category' = 'text' }
function Apply-SetProject($op, $result, [bool]$dryRun) {
  $before = [ordered]@{}; $after = [ordered]@{}
  if (-not ($op.PSObject.Properties['fields'] -and $null -ne $op.fields)) { throw 'setProject 缺少 fields' }
  foreach ($p in $op.fields.PSObject.Properties) {
    $n = $p.Name
    if (-not $script:ProjectFieldNames.ContainsKey($n)) { throw "不支持的工程字段「$n」" }
    $before[$n] = $(try { To-DateStr $script:Proj.$($n) } catch { $null })
    if ($script:ProjectFieldNames[$n] -eq 'date') {
      $d = From-DateValue $p.Value $false
      if ($null -eq $d) { throw "日期「$($p.Value)」无法解析" }
      if (-not $dryRun) { $script:Proj.$($n) = $d }
      $after[$n] = $d.ToString('yyyy-MM-ddTHH:mm:ss')
    }
    else {
      if (-not $dryRun) { $script:Proj.$($n) = [string]$p.Value }
      $after[$n] = [string]$p.Value
    }
  }
  $result.before = $before; $result.after = $after
  $result.target = [ordered]@{ name = [string]$script:Proj.Name }
  $result.message = '工程属性已更新'
}
function Apply-DeleteAllTasks($op, $result, [bool]$dryRun) {
  $count = 0
  try { $count = [int]$script:Proj.Tasks.Count } catch { }
  $result.before = [ordered]@{ taskCount = $count }
  $result.message = "删除全部 $count 行任务"
  if ($dryRun) { $result.after = [ordered]@{ taskCount = 0 }; return }
  for ($i = $count; $i -ge 1; $i--) {
    $t = $script:Proj.Tasks.Item($i)
    if ($null -ne $t) { $t.Delete() }
  }
  Build-Index
  try { $result.after = [ordered]@{ taskCount = [int]$script:Proj.Tasks.Count } } catch { $result.after = [ordered]@{ taskCount = 0 } }
}

# 把引用冻结成 { uid }；引用本次新插入任务（key）的保持原样，执行到那一步再解析。
function Freeze-Ref($ref) {
  if ($null -eq $ref) { return $null }
  $isKey = $false
  if ($ref -is [string]) { if (([string]$ref).Trim() -match '^@') { $isKey = $true } }
  elseif ($null -ne $ref.PSObject.Properties['key'] -or $null -ne $ref.PSObject.Properties['rowKey']) { $isKey = $true }
  if ($isKey) { return $ref }
  $r = Resolve-TaskRef $ref
  if ($null -ne $r.task) { return [pscustomobject]@{ uid = [int]$r.task.UniqueID } }
  return $ref
}

function Apply-Ops($ops, [bool]$dryRun) {
  $results = New-Object System.Collections.ArrayList
  $order = @{ 'deleteAllTasks' = 0; 'setProject' = 1; 'addResource' = 2; 'deleteTask' = 3; 'insertTask' = 4; 'setFields' = 5; 'setLinks' = 6; 'link' = 6; 'unlink' = 6; 'setAssignments' = 7; 'calculate' = 8 }
  $i = -1
  $indexed = @()
  foreach ($op in @($ops)) { $i++; $indexed += , @{ op = $op; index = $i } }
  # 先把所有按 ID / WBS / 名称写的引用冻结成 UniqueID：插入任务会让后面的行号整体后移，
  # 执行到后面几条时 ID 已经不是请求写的时候那个了，而 UniqueID 不变。
  foreach ($item in $indexed) {
    $op = $item.op
    foreach ($prop in @('task', 'afterTask', 'predecessor', 'successor')) {
      if ($op.PSObject.Properties[$prop] -and $null -ne $op.$prop) { $op.$prop = (Freeze-Ref $op.$prop) }
    }
    if ($op.PSObject.Properties['links'] -and $null -ne $op.links) {
      foreach ($l in @($op.links)) { if ($l.PSObject.Properties['predecessor'] -and $null -ne $l.predecessor) { $l.predecessor = (Freeze-Ref $l.predecessor) } }
    }
  }
  $sorted = $indexed | Sort-Object -Property @{ Expression = { if ($order.ContainsKey([string]$_.op.op)) { $order[[string]$_.op.op] } else { 9 } } }, @{ Expression = { $_.index } }
  $failed = 0
  foreach ($item in $sorted) {
    $op = $item.op; $index = $item.index
    $result = New-OpResult $op $index
    try {
      switch ([string]$op.op) {
        'setFields' { Apply-SetFields $op $result $dryRun }
        'insertTask' { Insert-TaskRow $op $result $dryRun }
        'deleteTask' { Apply-DeleteTask $op $result $dryRun }
        'link' { Apply-Link $op $result $dryRun $false }
        'unlink' { Apply-Link $op $result $dryRun $true }
        'setLinks' { Apply-SetLinks $op $result $dryRun }
        'setAssignments' { Apply-SetAssignments $op $result $dryRun }
        'addResource' { Apply-AddResource $op $result $dryRun }
        'setProject' { Apply-SetProject $op $result $dryRun }
        'deleteAllTasks' { Apply-DeleteAllTasks $op $result $dryRun }
        'calculate' { if (-not $dryRun) { [void]$script:App.CalculateAll() }; $result.message = '已重算' }
        default { throw "未知操作「$($op.op)」" }
      }
    }
    catch {
      $failed++
      $result.status = 'error'
      $result.message = ([string]$result.message + ' ' + $_.Exception.Message).Trim()
      Write-Log ("op #$index $($op.op) 失败: " + $_.Exception.Message)
    }
    [void]$results.Add($result)
  }
  $ordered = @($results | Sort-Object { $_['index'] })
  return @{ results = $ordered; failed = $failed }
}

# ---------- 工程读取 ----------
function Get-ProjectInfo {
  $p = $script:Proj
  return [ordered]@{
    name = [string]$p.Name; fullName = $(try { [string]$p.FullName } catch { '' }); path = $(try { [string]$p.Path } catch { '' })
    title = [string]$p.Title; subject = [string]$p.Subject; author = [string]$p.Author; company = [string]$p.Company; manager = [string]$p.Manager
    comments = [string]$p.Comments
    start = To-DateStr $p.ProjectStart; finish = To-DateStr $p.ProjectFinish; statusDate = To-DateStr $p.StatusDate
    hoursPerDay = $(try { [double]$p.HoursPerDay } catch { 8 }); hoursPerWeek = $(try { [double]$p.HoursPerWeek } catch { 40 }); daysPerMonth = $(try { [double]$p.DaysPerMonth } catch { 20 })
    defaultStartTime = $(try { ([datetime]$p.DefaultStartTime).ToString('HH:mm') } catch { '08:00' }); defaultFinishTime = $(try { ([datetime]$p.DefaultFinishTime).ToString('HH:mm') } catch { '17:00' })
    taskCount = $(try { [int]$p.Tasks.Count } catch { 0 }); resourceCount = $(try { [int]$p.Resources.Count } catch { 0 })
    summaryPercentComplete = $(try { [int]$p.ProjectSummaryTask.PercentComplete } catch { $null })
    readOnly = [bool]$p.ReadOnly; saved = [bool]$p.Saved
  }
}
function Read-Project([bool]$includeTasks, [bool]$includeResources) {
  Ensure-Index
  $tasks = New-Object System.Collections.ArrayList
  if ($includeTasks) {
    foreach ($t in $script:Proj.Tasks) {
      if ($null -eq $t) { continue }
      if ([int]$t.UniqueID -eq 0) { continue }
      [void]$tasks.Add((Get-TaskInfo $t))
    }
  }
  $resources = New-Object System.Collections.ArrayList
  if ($includeResources) {
    foreach ($r in $script:Proj.Resources) { if ($null -ne $r -and [int]$r.UniqueID -ne 0) { [void]$resources.Add((Get-ResourceInfo $r)) } }
  }
  $assignments = New-Object System.Collections.ArrayList
  if ($includeTasks) {
    foreach ($t in $script:Proj.Tasks) {
      if ($null -eq $t) { continue }
      try {
        foreach ($a in $t.Assignments) {
          if ($null -eq $a) { continue }
          [void]$assignments.Add([ordered]@{ taskUid = [int]$t.UniqueID; resourceId = [int]$a.ResourceID; resourceName = [string]$a.ResourceName; units = $(try { [double]$a.Units } catch { $null }); work = To-Minutes $a.Work; actualWork = To-Minutes $a.ActualWork; cost = To-NumberOrNull $a.Cost; start = To-DateStr $a.Start; finish = To-DateStr $a.Finish })
        }
      } catch { }
    }
  }
  return [ordered]@{ project = (Get-ProjectInfo); tasks = @($tasks.ToArray()); resources = @($resources.ToArray()); assignments = @($assignments.ToArray()) }
}

function Find-OpenProject([string]$file) {
  $full = [IO.Path]::GetFullPath($file).ToLowerInvariant()
  foreach ($p in $script:App.Projects) {
    try { if (([string]$p.FullName).ToLowerInvariant() -eq $full) { return $p } } catch { }
  }
  return $null
}

# ---------- 主流程 ----------
$exitCode = 0
try {
  $req = [IO.File]::ReadAllText($RequestFile, $script:Utf8) | ConvertFrom-Json
  $action = [string]$req.action
  Write-Log ("action=" + $action)
  $script:WasRunning = (Get-Process winproj -ErrorAction SilentlyContinue) -ne $null
  Write-Log ("project running before: " + $script:WasRunning)

  # 连接 / 拉起 Project
  $app = $null
  if ($script:WasRunning) {
    try { $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject('MSProject.Application'); Write-Log 'attached to running instance' } catch { Write-Log ("GetActiveObject 失败: " + $_.Exception.Message) }
  }
  if ($null -eq $app) { $app = New-Object -ComObject MSProject.Application; Write-Log 'created new instance' }
  $script:App = $app
  if (-not $script:WasRunning) {
    $show = ($req.PSObject.Properties['visible'] -and $req.visible -eq $true)
    try { $app.Visible = [bool]$show } catch { Write-Log ("Visible 设置失败: " + $_.Exception.Message) }
  }
  try { $script:PrevAlerts = $app.DisplayAlerts; $app.DisplayAlerts = $false } catch { Write-Log ("DisplayAlerts 设置失败: " + $_.Exception.Message) }
  $version = ''; try { $version = [string]$app.Version } catch { }
  $build = ''; try { $build = [string]$app.Build } catch { }

  $openProjects = @()
  try { foreach ($p in $app.Projects) { $openProjects += [ordered]@{ name = [string]$p.Name; fullName = [string]$p.FullName; readOnly = [bool]$p.ReadOnly; saved = [bool]$p.Saved } } } catch { }

  $result = [ordered]@{}
  $file = $(if ($req.PSObject.Properties['file'] -and $null -ne $req.file) { [string]$req.file } else { '' })

  if ($action -eq 'doctor') {
    $result = [ordered]@{ running = $script:WasRunning; version = $version; build = $build; openProjects = @($openProjects); projectsCount = $(try { [int]$app.Projects.Count } catch { 0 }) }
  }
  elseif ($action -eq 'read' -or $action -eq 'apply') {
    # 定位工程：已在 Project 里打开的优先（可能含未保存修改），否则按 file 打开
    $proj = $null
    if ($file -ne '') {
      $proj = Find-OpenProject $file
      if ($null -ne $proj) { Write-Log ("using already-open project: " + $proj.FullName) }
    }
    elseif ($req.attach -eq $true) {
      try { if ($app.Projects.Count -gt 0) { $proj = $app.ActiveProject; Write-Log ("attached to active project: " + $proj.FullName) } } catch { }
      if ($null -eq $proj) { throw 'attach=true 但 Project 里没有打开的工程' }
    }
    if ($null -eq $proj -and $req.newProject -eq $true) {
      $proj = $app.Projects.Add()
      $script:OpenedByUs = $true
      Write-Log 'created new project'
    }
    if ($null -eq $proj) {
      if ($file -eq '') { throw '缺少 file（或 attach=true / newProject=true）' }
      if (-not (Test-Path -LiteralPath $file)) { throw ("文件不存在：" + $file) }
      $readOnly = ($action -eq 'read') -or ($req.dryRun -eq $true)
      if ($readOnly) { [void]$app.FileOpenEx($file, $true) } else { [void]$app.FileOpenEx($file, $false) }
      $proj = $app.ActiveProject
      $script:OpenedByUs = $true
      Write-Log ("opened " + $file + " readOnly=" + $readOnly)
    }
    $script:Proj = $proj
    if ($req.PSObject.Properties['customFields'] -and $null -ne $req.customFields) {
      $script:CustomFieldsToRead = @(@($req.customFields) | ForEach-Object { [string]$_ } | Where-Object { $_ -ne '' })
    }
    Build-Index
    $result.file = [string]$proj.FullName
    $result.attached = (-not $script:OpenedByUs)
    if ($action -eq 'read') {
      $incTasks = ($req.PSObject.Properties['includeTasks'] -and $req.includeTasks -eq $false) -eq $false
      $incRes = ($req.PSObject.Properties['includeResources'] -and $req.includeResources -eq $false) -eq $false
      $snap = Read-Project $incTasks $incRes
      foreach ($k in @($snap.Keys)) { $result[$k] = $snap[$k] }
      $result.ok = $true
    }
    else {
      $dryRun = ($req.dryRun -eq $true)
      $ops = @()
      if ($req.PSObject.Properties['ops'] -and $null -ne $req.ops) { foreach ($o in @($req.ops)) { $ops += , $o } }
      $applied = Apply-Ops $ops $dryRun
      $result.dryRun = $dryRun
      $result.ops = @($applied.results)
      $result.failedCount = [int]$applied.failed
      $result.okCount = [int](@($applied.results).Count - $applied.failed)
      $savedTo = $null
      $allowPartial = ($req.allowPartial -eq $true)
      if (-not $dryRun) {
        $wantSave = ($req.PSObject.Properties['save'] -and $req.save -eq $false) -eq $false
        if ($wantSave -and ($applied.failed -eq 0 -or $allowPartial)) {
          $saveAs = $(if ($req.PSObject.Properties['saveAs'] -and $null -ne $req.saveAs) { [string]$req.saveAs } else { '' })
          try {
            if ($saveAs -ne '') {
              $dir = Split-Path -Parent $saveAs
              if ($dir -ne '' -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
              [void]$app.FileSaveAs($saveAs)
              $savedTo = [string]$app.ActiveProject.FullName
              Write-Log ("saved as " + $savedTo)
            }
            else {
              if ([bool]$proj.ReadOnly) { throw '工程以只读方式打开，无法保存' }
              [void]$app.FileSave()
              $savedTo = [string]$proj.FullName
              Write-Log ("saved " + $savedTo)
            }
          }
          catch { $result.saveError = $_.Exception.Message; Write-Log ("保存失败: " + $_.Exception.Message); $exitCode = 3 }
        }
        elseif (-not $wantSave) { Write-Log 'save=false：修改保留在打开的工程里，不落盘' }
        elseif ($applied.failed -gt 0) { Write-Log ("有 $($applied.failed) 个操作失败，未保存（allowPartial=false）") }
      }
      $result.savedTo = $savedTo
      $result.ok = ($exitCode -eq 0)
      $result.project = Get-ProjectInfo
    }
  }
  else { throw "未知 action「$action」" }

  Write-Response ([ordered]@{ ok = ($exitCode -eq 0); error = $null; action = $action; version = $version; launched = (-not $script:WasRunning); result = $result })
}
catch {
  $exitCode = 2
  $msg = $_.Exception.Message
  if ($_.Exception.InnerException -ne $null) { $msg += ' | ' + $_.Exception.InnerException.Message }
  Write-Log ("ERROR: " + $msg)
  try {
    Write-Response ([ordered]@{ ok = $false; error = $msg; action = $(if ($null -ne $req) { [string]$req.action } else { '' }); result = $null })
  } catch { [IO.File]::WriteAllText($ResponseFile, ('{"ok":false,"error":' + (ConvertTo-Json $msg -Compress) + '}'), $script:Utf8) }
}
finally {
  # 收尾：只关我们自己打开的工程；只退我们自己拉起的 Project；恢复 DisplayAlerts
  try {
    if ($null -ne $script:App) {
      if ($script:OpenedByUs -and $null -ne $script:Proj) {
        $keep = ($null -ne $req -and $req.PSObject.Properties['keepOpen'] -and $req.keepOpen -eq $true)
        if (-not $keep) {
          try { if ($null -ne $script:Proj -and -not [bool]$script:Proj.Saved) { $script:Proj.Saved = $true } } catch { }
          try { [void]$script:App.FileCloseEx(0); Write-Log 'closed project' } catch { Write-Log ("close 失败: " + $_.Exception.Message) }
        }
      }
      if ($null -ne $script:PrevAlerts) { try { $script:App.DisplayAlerts = $script:PrevAlerts } catch { } }
      if (-not $script:WasRunning) {
        try { if ([int]$script:App.Projects.Count -eq 0) { [void]$script:App.Quit(); Write-Log 'quit project' } else { Write-Log 'other projects still open, not quitting' } } catch { }
      }
    }
  } catch { Write-Log ("cleanup 失败: " + $_.Exception.Message) }
  # 刻意不调 ReleaseComObject / GC.WaitForPendingFinalizers：实测 Quit 之后对这些 RCW 做 Release
  # 有概率卡死（服务端正在退出），而响应文件早已写完；宿主侧读走响应后会直接结束本进程。
}
exit $exitCode
