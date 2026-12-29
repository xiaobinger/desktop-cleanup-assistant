#Requires -Version 5.1
<#
    桌面清理助手 - 一键安装脚本 / Desktop Cleanup Assistant - installer
    ------------------------------------------------------------------
    把主脚本和图标装到当前用户桌面，并创建一个带图标、无黑窗的快捷方式。

    用法：
        powershell -ExecutionPolicy Bypass -File .\install.ps1
        powershell -ExecutionPolicy Bypass -File .\install.ps1 -ShowFiles   # 不隐藏源文件
        powershell -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall    # 卸载

    桌面最终形态：
        桌面清理助手.lnk        <- 可见，双击即用（无黑色控制台）
        桌面清理助手.ps1        <- 隐藏
        双击运行.vbs            <- 隐藏
        桌面清理助手.ico        <- 隐藏
#>
[CmdletBinding()]
param(
    [switch]$Uninstall,
    [switch]$ShowFiles
)

$ErrorActionPreference = 'Stop'

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$SrcPs1    = Join-Path $ScriptDir 'src\DesktopCleanup.ps1'
$SrcIco    = Join-Path $ScriptDir 'src\DesktopCleanup.ico'

$Desktop  = [Environment]::GetFolderPath('Desktop')
$TargetPs1 = Join-Path $Desktop '桌面清理助手.ps1'
$TargetIco = Join-Path $Desktop '桌面清理助手.ico'
$TargetVbs = Join-Path $Desktop '双击运行.vbs'
$TargetLnk = Join-Path $Desktop '桌面清理助手.lnk'

function Write-Step([string]$Text) { Write-Host ('  ' + $Text) }

function Set-Hidden([string]$Path, [bool]$Hidden) {
    try {
        $item = Get-Item -LiteralPath $Path -Force
        if ($Hidden) { $item.Attributes = $item.Attributes -bor [System.IO.FileAttributes]::Hidden }
        else { $item.Attributes = $item.Attributes -bxor [System.IO.FileAttributes]::Hidden }
    } catch { }
}

# ---------------- 卸载 ----------------
if ($Uninstall) {
    Write-Host '正在卸载桌面清理助手…' -ForegroundColor Cyan
    foreach ($f in @($TargetLnk, $TargetVbs, $TargetPs1, $TargetIco)) {
        if (Test-Path -LiteralPath $f) {
            Set-Hidden -Path $f -Hidden $false
            Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue
            Write-Step ('已移除 ' + (Split-Path -Leaf $f))
        }
    }
    Write-Host '卸载完成（你的桌面文件未被触碰）。' -ForegroundColor Green
    return
}

# ---------------- 校验源文件 ----------------
if (-not (Test-Path -LiteralPath $SrcPs1)) { throw ('找不到主脚本：' + $SrcPs1) }
if (-not (Test-Path -LiteralPath $SrcIco)) { throw ('找不到图标：' + $SrcIco) }
if (-not (Test-Path -LiteralPath $Desktop)) { throw ('找不到桌面目录：' + $Desktop) }

Write-Host '正在安装桌面清理助手…' -ForegroundColor Cyan

# ---------------- 复制主脚本与图标 ----------------
foreach ($pair in @(@($SrcPs1, $TargetPs1), @($SrcIco, $TargetIco))) {
    $src = $pair[0]; $dst = $pair[1]
    if (Test-Path -LiteralPath $dst) { Set-Hidden -Path $dst -Hidden $false }
    Copy-Item -LiteralPath $src -Destination $dst -Force
    Write-Step ('已安装 ' + (Split-Path -Leaf $dst))
}
# 源脚本按 UTF-8 BOM 存一份，兼容 PowerShell 5.1 的中文解析
$utf8bom = New-Object System.Text.UTF8Encoding($true)
$code = [System.IO.File]::ReadAllText($TargetPs1, (New-Object System.Text.UTF8Encoding($false)))
$code = $code.TrimStart([char]0xFEFF)   # 去掉可能残留的 BOM，避免写出双 BOM
[System.IO.File]::WriteAllText($TargetPs1, $code, $utf8bom)

# ---------------- 生成无黑窗启动器（VBS，GBK 编码） ----------------
$vbs = @(
    "' 桌面清理助手 - 无黑窗启动器（由 install.ps1 生成）",
    'Option Explicit',
    'Dim fso, shell, folder, script, cmd',
    'Set fso = CreateObject("Scripting.FileSystemObject")',
    'Set shell = CreateObject("WScript.Shell")',
    'folder = fso.GetParentFolderName(WScript.ScriptFullName)',
    'script = fso.BuildPath(folder, "桌面清理助手.ps1")',
    'If Not fso.FileExists(script) Then',
    '    MsgBox "找不到清理脚本：" & vbCrLf & script, vbExclamation, "桌面清理助手"',
    '    WScript.Quit 1',
    'End If',
    'cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File """ & script & """"',
    "' 0 = 隐藏窗口运行，全程不会出现黑色控制台",
    'shell.Run cmd, 0, False'
) -join "`r`n"
if (Test-Path -LiteralPath $TargetVbs) { Set-Hidden -Path $TargetVbs -Hidden $false }
[System.IO.File]::WriteAllText($TargetVbs, $vbs + "`r`n", [System.Text.Encoding]::GetEncoding(936))
Write-Step ('已生成 ' + (Split-Path -Leaf $TargetVbs))

# ---------------- 创建带图标的快捷方式 ----------------
$wscript = (Get-Command wscript.exe -ErrorAction SilentlyContinue).Source
if (-not $wscript) { $wscript = Join-Path ([System.Environment]::GetFolderPath('System')) 'wscript.exe' }
if (-not (Test-Path -LiteralPath $wscript)) { $wscript = 'wscript.exe' }

$sh = New-Object -ComObject WScript.Shell
if (Test-Path -LiteralPath $TargetLnk) { Remove-Item -LiteralPath $TargetLnk -Force -ErrorAction SilentlyContinue }
$lnk = $sh.CreateShortcut($TargetLnk)
$lnk.TargetPath       = $wscript
$lnk.Arguments        = '"' + $TargetVbs + '"'
$lnk.WorkingDirectory = $Desktop
$lnk.IconLocation     = $TargetIco + ',0'
$lnk.Description      = '桌面清理助手 - 清理长期未打开的桌面文件'
$lnk.Save()
Write-Step ('已创建 ' + (Split-Path -Leaf $TargetLnk))

# ---------------- 隐藏支撑文件 ----------------
if (-not $ShowFiles) {
    foreach ($f in @($TargetPs1, $TargetVbs, $TargetIco)) { Set-Hidden -Path $f -Hidden $true }
    Write-Step '已隐藏 ps1 / vbs / ico（桌面只剩一个带图标的快捷方式）'
}

Write-Host ''
Write-Host '安装完成，双击桌面上的「桌面清理助手」即可使用。' -ForegroundColor Green
Write-Host '提示：脚本只扫描你当前用户的桌面；勾选「彻底删除」才会跳过回收站。' -ForegroundColor DarkGray
