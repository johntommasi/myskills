param(
    [Parameter(Mandatory=$true)][string]$Workspace,
    [Parameter(Mandatory=$true)][ValidateSet('Lesson','Timed')][string]$Mode,
    [Parameter(ValueFromRemainingArguments=$true)][string[]]$ToolArgs
)
$ErrorActionPreference='Stop'
$entry=Join-Path (Resolve-Path -LiteralPath $Workspace).Path '工具脚本/教学材料/制作入口.ps1'
if(-not(Test-Path -LiteralPath $entry)){throw "工作区入口不存在：$entry"}
& $entry -Workspace $Workspace -Mode $Mode -ToolArgs $ToolArgs
exit $LASTEXITCODE
