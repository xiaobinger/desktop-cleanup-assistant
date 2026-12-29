#Requires -Version 5.1
<#
    桌面清理助手 (Desktop Cleanup Assistant)
    ----------------------------------------
    扫描桌面上的普通文件，排除快捷方式与系统文件，找出「一个月及以上没有点开过」的文件，
    在图形界面里分层列出：
        建议删除（临时 / 日志 / 缓存 / 空文件）      -> 默认勾选
        可能误删（工作文档 / 安装包 / 素材等）        -> 默认不勾选，由人工确认
    确认后，被勾选的文件移入回收站（可随时还原），也可选择彻底删除，并保存清理日志。
    勾选「删除后自动排列图标补齐缺口」后，删除完成会把桌面剩余图标按原网格排紧，填掉空位。

    判定基准：
    资源管理器渲染桌面图标时会成批打开文件，把「最后访问时间」刷成同一时刻，
    那是系统行为不是人真的打开过。脚本会识别这类「批量刷新时间点」并忽略它们，
    改以「最后修改时间」判定；其余文件按「最后打开 / 最后修改中较晚的那个」判定。

    性能：
    扫描跑在独立后台进程里（-ScanOnly 模式），界面全程可响应，带进度显示与「取消扫描」；
    文件流式枚举、只保留候选，最多列出 $MaxItems 条，避免海量文件把内存和界面拖死。

    用法：
        双击桌面上的「桌面清理助手」快捷方式（无黑窗）
        powershell -ExecutionPolicy Bypass -File .\桌面清理助手.ps1 -Days 60 -IncludeSubfolders
#>
[CmdletBinding()]
param(
    [int]    $Days             = 30,
    [switch] $IncludeSubfolders,
    [switch] $SelfTest,
    [switch] $ScanOnly,          # 后台扫描模式：只扫描，结果写到 -OutFile
    [string]$OutFile,            # ScanOnly 的结果文件
    [string]$ProgressFile,       # ScanOnly 的进度文件
    [int]    $MaxItems          = 2000
)

$ErrorActionPreference = 'Stop'
$script:ScriptPath = $PSCommandPath

# 依赖程序集必须最先加载：下面的主题常量用到了 System.Drawing.Color
try {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    Add-Type -AssemblyName Microsoft.VisualBasic
    [System.Windows.Forms.Application]::EnableVisualStyles()
    [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)
} catch {
    Write-Host ('无法加载所需的程序集：' + $_.Exception.Message)
    exit 1
}

# 任务栏图标：宿主是控制台程序 powershell.exe，Windows 默认会用 exe 的图标，
# 给进程设一个显式 AppUserModelID 之后，任务栏按钮才会显示应用自己的 logo。
# 必须在创建任何窗口之前调用。
if (-not $SelfTest -and -not $ScanOnly) {
    try {
        if (-not ('Win32.AppId' -as [type])) {
            Add-Type -Namespace 'Win32' -Name 'AppId' -MemberDefinition @'
[DllImport("shell32.dll", CharSet = CharSet.Unicode)]
public static extern int SetCurrentProcessExplicitAppUserModelID(string appID);
'@
        }
        [Win32.AppId]::SetCurrentProcessExplicitAppUserModelID('Xiaobinger.DesktopCleanupAssistant') | Out-Null
    } catch {
        # 设置失败不影响功能，只是任务栏图标会退回 PowerShell 的图标
    }
}

# ============================ 主题 ============================
$script:C = @{
    Accent  = [System.Drawing.Color]::FromArgb(37, 99, 235)
    Accent2 = [System.Drawing.Color]::FromArgb(29, 78, 216)
    Bg      = [System.Drawing.Color]::FromArgb(244, 246, 250)
    Card    = [System.Drawing.Color]::White
    Text    = [System.Drawing.Color]::FromArgb(15, 23, 42)
    Sub     = [System.Drawing.Color]::FromArgb(100, 116, 139)
    Line    = [System.Drawing.Color]::FromArgb(226, 232, 240)
    Warn    = [System.Drawing.Color]::FromArgb(217, 119, 6)
    Good    = [System.Drawing.Color]::FromArgb(22, 163, 74)
    Danger  = [System.Drawing.Color]::FromArgb(220, 38, 38)
    Hover   = [System.Drawing.Color]::FromArgb(238, 244, 255)
}

# ============================ 分类规则 ============================
$script:ShortcutExt = @('.lnk', '.url', '.website', '.appref-ms', '.lnk-ms', '.desktop')
$script:JunkExt     = @('.tmp', '.temp', '.log', '.bak', '.old', '.orig', '.dmp', '.crdownload',
                        '.part', '.partial', '.download', '.cache', '.etl', '.swp', '.swo',
                        '.gid', '.nib', '.stackdump', '.wer', '.chk', '.trash', '.tmp2', '.asc')
$script:ArchiveExt  = @('.zip', '.rar', '.7z', '.tar', '.gz', '.bz2', '.xz', '.iso', '.img',
                        '.cab', '.msi', '.msix', '.exe', '.apk', '.deb', '.rpm', '.pkg', '.jar')
$script:DocExt      = @('.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx', '.pdf', '.rtf',
                        '.wps', '.et', '.odt', '.txt', '.md', '.csv', '.vsd', '.pub', '.sql')
$script:MediaExt    = @('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.psd', '.ai', '.svg',
                        '.mp4', '.mov', '.mkv', '.avi', '.mp3', '.wav', '.flac', '.srt')

# ============================ 小工具 ============================
function Format-Size {
    param([long]$Bytes)
    if ($Bytes -lt 0) { $Bytes = 0 }
    if ($Bytes -lt 1024)      { return ('{0} B' -f $Bytes) }
    if ($Bytes -lt 1MB)      { return ('{0:N1} KB' -f ($Bytes / 1KB)) }
    if ($Bytes -lt 1GB)      { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    return ('{0:N2} GB' -f ($Bytes / 1GB))
}

function Get-DesktopRoot {
    $p = [Environment]::GetFolderPath('Desktop')
    if ([string]::IsNullOrWhiteSpace($p)) { $p = Join-Path $env:USERPROFILE 'Desktop' }
    return $p
}

# 删除前再判断文件是否被占用（扫描阶段不做，避免几十万个文件全被打开一遍）
function Test-FileLocked {
    param([string]$Path)
    try {
        $fs = [System.IO.File]::Open($Path,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                [System.IO.FileShare]::None)
        $fs.Close()
        return $false
    } catch {
        return $true
    }
}

# ============================ 桌面图标补齐 ============================
# 「删除后自动排列图标补齐缺口」：删除文件后桌面会留下空格子。
# 这里直接读桌面 SysListView32 里图标的坐标（资源管理器不提供其它接口），
# 按原有网格「列优先、保持原有行数」把剩余图标排紧，从而补上删除留下的缺口。
# 注意：LVM_ARRANGE(0x1016) 在自由排布的桌面上实测完全无效，所以自己算网格。
$script:DeskGridType   = $null
$script:DeskGridSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

public static class DeskIconGrid {
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent, IntPtr child, string cls, string title);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("kernel32.dll")] static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
    [DllImport("kernel32.dll")] static extern IntPtr VirtualAllocEx(IntPtr h, IntPtr addr, IntPtr size, uint type, uint protect);
    [DllImport("kernel32.dll")] static extern bool VirtualFreeEx(IntPtr h, IntPtr addr, IntPtr size, uint type);
    [DllImport("kernel32.dll")] static extern bool ReadProcessMemory(IntPtr h, IntPtr addr, out POINT buf, int size, out IntPtr read);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr h, IntPtr r, IntPtr rg, uint f);

    static IntPtr FindDesktopListView() {
        IntPtr prog = FindWindowEx(IntPtr.Zero, IntPtr.Zero, "Progman", null);
        IntPtr dv = IntPtr.Zero;
        if (prog != IntPtr.Zero) dv = FindWindowEx(prog, IntPtr.Zero, "SHELLDLL_DefView", null);
        if (dv == IntPtr.Zero) {
            IntPtr w = IntPtr.Zero;
            while ((w = FindWindowEx(IntPtr.Zero, w, "WorkerW", null)) != IntPtr.Zero) {
                IntPtr d2 = FindWindowEx(w, IntPtr.Zero, "SHELLDLL_DefView", null);
                if (d2 != IntPtr.Zero) { dv = d2; break; }
            }
        }
        if (dv == IntPtr.Zero) return IntPtr.Zero;
        return FindWindowEx(dv, IntPtr.Zero, "SysListView32", null);
    }

    // 返回每个图标的 "索引\tX\tY"；找不到桌面图标列表时返回空列表
    public static List<string> ReadPositions() {
        var res = new List<string>();
        IntPtr lv = FindDesktopListView();
        if (lv == IntPtr.Zero) return res;
        int pid; GetWindowThreadProcessId(lv, out pid);
        IntPtr hp = OpenProcess(0x001F0FFF, false, pid);
        if (hp == IntPtr.Zero) return res;
        try {
            int count = (int)SendMessage(lv, 0x1004, IntPtr.Zero, IntPtr.Zero);
            IntPtr remotePoint = VirtualAllocEx(hp, IntPtr.Zero, (IntPtr)8, 0x3000, 0x04);
            if (remotePoint == IntPtr.Zero) return res;
            try {
                for (int i = 0; i < count; i++) {
                    SendMessage(lv, 0x1010, (IntPtr)i, remotePoint);
                    POINT pt; IntPtr rd;
                    if (!ReadProcessMemory(hp, remotePoint, out pt, 8, out rd)) continue;
                    res.Add(i + "\t" + pt.X + "\t" + pt.Y);
                }
            } finally {
                VirtualFreeEx(hp, remotePoint, IntPtr.Zero, 0x8000);
            }
        } finally {
            CloseHandle(hp);
        }
        return res;
    }

    public static int Count() {
        IntPtr lv = FindDesktopListView();
        if (lv == IntPtr.Zero) return -1;
        return (int)SendMessage(lv, 0x1004, IntPtr.Zero, IntPtr.Zero);
    }

    public static void SetPosition(int index, int x, int y) {
        IntPtr lv = FindDesktopListView();
        if (lv == IntPtr.Zero) return;
        IntPtr lp = (IntPtr)(((y & 0xFFFF) << 16) | (x & 0xFFFF));
        SendMessage(lv, 0x100F, (IntPtr)index, lp);
    }

    public static void Redraw() {
        IntPtr lv = FindDesktopListView();
        if (lv != IntPtr.Zero) RedrawWindow(lv, IntPtr.Zero, IntPtr.Zero, 0x0001 | 0x0080 | 0x0100);
    }
}
'@

function Initialize-DeskIconGrid {
    if ($script:DeskGridType) { return $true }
    try {
        if (-not ('DeskIconGrid' -as [type])) {
            Add-Type -TypeDefinition $script:DeskGridSource -Language CSharp -ErrorAction Stop
        }
        $script:DeskGridType = [DeskIconGrid]
        return ($null -ne $script:DeskGridType)
    } catch {
        return $false
    }
}

# 网格步长：图标都吸附在网格上，相邻坐标差的最小值就是步长（缺口只会让差值成倍变大）
function Get-GridStep {
    param([int[]]$Values)
    $u = @($Values | Sort-Object -Unique)
    if ($u.Count -lt 2) { return 0 }
    $min = [int]::MaxValue
    for ($i = 1; $i -lt $u.Count; $i++) {
        $d = [int]($u[$i] - $u[$i - 1])
        if ($d -gt 0 -and $d -lt $min) { $min = $d }
    }
    if ($min -eq [int]::MaxValue) { return 0 }
    return $min
}

# 等删除后的桌面图标数量稳定（资源管理器是异步移除图标的），最多等 5 秒
function Wait-DeskIconSettled {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $prev = -1
    $stable = 0
    while ($sw.ElapsedMilliseconds -lt 5000) {
        $c = [DeskIconGrid]::Count()
        if ($c -lt 0) { return $false }
        if ($c -eq $prev) { $stable++ } else { $stable = 0 }
        if ($stable -ge 2 -and $sw.ElapsedMilliseconds -ge 500) { break }
        $prev = $c
        Start-Sleep -Milliseconds 250
    }
    return $true
}

# 补齐桌面缺口：把剩余图标按原网格排紧
# 返回 @{ Ok = 是否找到桌面图标列表; Moved = 需要移动的图标数; Message = 失败原因 }
function Invoke-DesktopGapFill {
    $result = @{ Ok = $false; Moved = 0; Message = '' }
    if (-not (Initialize-DeskIconGrid)) { $result.Message = '无法加载桌面图标接口'; return $result }
    if (-not (Wait-DeskIconSettled)) { $result.Message = '找不到桌面图标列表'; return $result }

    $plan = $null
    $rows = 0
    # 目标格可能暂时被还没挪走的图标占着，所以应用后要重读校验、没到位的重试
    for ($round = 0; $round -lt 6; $round++) {
        $snap = New-Object System.Collections.Generic.List[object]
        foreach ($line in [DeskIconGrid]::ReadPositions()) {
            $p = $line -split "`t"
            if ($p.Count -ge 3) {
                $snap.Add([pscustomobject]@{ Idx = [int]$p[0]; X = [int]$p[1]; Y = [int]$p[2] })
            }
        }
        if ($snap.Count -lt 2) { $result.Ok = $true; return $result }

        if ($null -eq $plan) {
            $xs = @($snap | ForEach-Object { $_.X } | Sort-Object -Unique)
            $ys = @($snap | ForEach-Object { $_.Y } | Sort-Object -Unique)
            $ox = [int]$xs[0]
            $oy = [int]$ys[0]
            $stepX = Get-GridStep $xs
            $stepY = Get-GridStep $ys
            # 保持原有形状：以当前占用的行数为列高（单行时 rows=1，单列时 rows=图标数）
            $rows = $ys.Count
            if ($rows -lt 1) { $rows = 1 }

            # 列优先：同一列自上而下，再排下一列
            $ordered = @($snap | Sort-Object `
                @{ Expression = { if ($stepX -gt 0) { [int][Math]::Round(($_.X - $ox) / $stepX) } else { 0 } } }, `
                @{ Expression = { $_.Y } }, `
                @{ Expression = { $_.X } }, `
                @{ Expression = { $_.Idx } })
            $plan = New-Object System.Collections.Generic.List[object]
            for ($i = 0; $i -lt $ordered.Count; $i++) {
                $c = [int][Math]::Floor($i / $rows)
                $r = $i % $rows
                $tx = if ($stepX -gt 0) { $ox + $c * $stepX } else { $ox }
                $ty = if ($stepY -gt 0) { $oy + $r * $stepY } else { $oy }
                $plan.Add([pscustomobject]@{
                    Idx   = $ordered[$i].Idx
                    FromX = $ordered[$i].X; FromY = $ordered[$i].Y
                    ToX   = $tx;            ToY   = $ty
                })
            }
            $result.Moved = @($plan | Where-Object { $_.FromX -ne $_.ToX -or $_.FromY -ne $_.ToY }).Count
        }

        $cur = @{}
        foreach ($s in $snap) { $cur[$s.Idx] = $s }
        $pending = 0
        foreach ($m in $plan) {
            $now = $cur[$m.Idx]
            if ($null -eq $now) { continue }
            if ($now.X -ne $m.ToX -or $now.Y -ne $m.ToY) {
                [DeskIconGrid]::SetPosition($m.Idx, $m.ToX, $m.ToY)
                $pending++
            }
        }
        if ($pending -eq 0) { break }
        Start-Sleep -Milliseconds 350
        [DeskIconGrid]::Redraw()
        Start-Sleep -Milliseconds 250
    }

    # 最后再核对一次：个别图标可能仍被还没挪走的图标占着位
    if ($plan) {
        $final = @{}
        foreach ($line in [DeskIconGrid]::ReadPositions()) {
            $p = $line -split "`t"
            if ($p.Count -ge 3) { $final[[int]$p[0]] = [pscustomobject]@{ X = [int]$p[1]; Y = [int]$p[2] } }
        }
        $left = 0
        foreach ($m in $plan) {
            $now = $final[$m.Idx]
            if ($null -ne $now -and ($now.X -ne $m.ToX -or $now.Y -ne $m.ToY)) { $left++ }
        }
        if ($left -gt 0) { $result.Message = ('{0} 个图标未能到位' -f $left) }
    }

    $result.Ok = $true
    return $result
}

# ============================ 扫描（流式，内存友好） ============================
function Invoke-Scan {
    param(
        [string]$Root,
        [int]$MinDays,
        [bool]$Recurse,
        [int]$ItemCap,
        [string]$ProgFile
    )

    $now    = Get-Date
    $cutoff = $now.AddDays(-$MinDays)
    $sw     = [Diagnostics.Stopwatch]::StartNew()

    $items          = New-Object System.Collections.Generic.List[object]
    $counts         = @{}
    $minuteCount    = @{}
    $candidateTotal = 0
    $scanned        = 0

    function Write-Prog([int]$n) {
        $txt = 'SCANPROG {0} {1}' -f $n, [math]::Round($sw.Elapsed.TotalSeconds, 1)
        if ($ProgFile) {
            try { [System.IO.File]::WriteAllText($ProgFile, $txt) } catch { }
        } else {
            Write-Output $txt
        }
    }
    function Add-Count([string]$Reason) {
        if ($counts.ContainsKey($Reason)) { $counts[$Reason] = [int]$counts[$Reason] + 1 } else { $counts[$Reason] = 1 }
    }

    # ---- 第 1 遍：统计「最后访问时间」的分钟分布 ----
    # 同一分钟里有 5 个以上文件共享访问时间 => 资源管理器批量刷新图标，不是人打开过
    Write-Prog 0
    Get-ChildItem -LiteralPath $Root -Recurse:$Recurse -File -Force -ErrorAction SilentlyContinue |
        ForEach-Object {
            $scanned++
            if (($scanned % 500) -eq 0) { Write-Prog $scanned }
            $k = $_.LastAccessTime.ToString('yyyy-MM-dd HH:mm')
            if ($minuteCount.ContainsKey($k)) { $minuteCount[$k] = [int]$minuteCount[$k] + 1 } else { $minuteCount[$k] = 1 }
        }

    $bulk = New-Object System.Collections.Generic.List[string]
    foreach ($kv in $minuteCount.GetEnumerator()) {
        if ($kv.Value -ge 5) { $bulk.Add([string]$kv.Key) }
    }
    $minuteCount = $null

    # ---- 第 2 遍：按规则挑出候选 ----
    $scanned = 0
    Write-Prog $scanned
    Get-ChildItem -LiteralPath $Root -Recurse:$Recurse -File -Force -ErrorAction SilentlyContinue |
        ForEach-Object {
            $f = $_
            $scanned++
            if (($scanned % 500) -eq 0) { Write-Prog $scanned }

            $ext = $f.Extension.ToLowerInvariant()
            if ($script:ShortcutExt -contains $ext) { Add-Count '快捷方式'; return }
            if (($f.Attributes -band [System.IO.FileAttributes]::Hidden) -or
                ($f.Attributes -band [System.IO.FileAttributes]::System)) { Add-Count '隐藏或系统文件'; return }

            $acc    = $f.LastAccessTime
            $wr     = $f.LastWriteTime
            $isBulk = $bulk.Contains($acc.ToString('yyyy-MM-dd HH:mm'))

            if ($isBulk) {
                # 访问时间不可信 -> 按最后修改时间判定
                $eff   = $wr
                $basis = 'write'
            } else {
                $eff   = if ($acc -gt $wr) { $acc } else { $wr }
                $basis = 'touch'
            }
            $age = ($now - $eff).TotalDays

            if ($eff -gt $cutoff) {
                if ($basis -eq 'touch' -and $acc -gt $wr) { Add-Count '最近打开过' } else { Add-Count '最近修改过' }
                return
            }

            # ---- 风险分层 ----
            $tier = 'B'
            $why  = '普通文件，请确认是否仍需要'
            $name = $f.Name.ToLowerInvariant()
            if ($script:JunkExt -contains $ext -or $name -match '^~\$') {
                $tier = 'A'; $why = '临时 / 日志 / 缓存类，可放心清理'
            } elseif ($f.Length -eq 0) {
                $tier = 'A'; $why = '空文件（0 字节）'
            } elseif ($script:DocExt -contains $ext) {
                $tier = 'B'; $why = '文档/工作资料，建议人工确认'
            } elseif ($script:ArchiveExt -contains $ext) {
                $tier = 'B'; $why = '安装包/压缩包，确认无需保留再删'
            } elseif ($script:MediaExt -contains $ext) {
                $tier = 'B'; $why = '图片/音视频素材，确认已备份'
            }
            if ($isBulk) { $why += '；访问时间被批量刷新' }

            $candidateTotal++
            if ($items.Count -lt $ItemCap) {
                $items.Add([pscustomobject]@{
                    Name       = $f.Name
                    Path       = $f.FullName
                    Size       = [long]$f.Length
                    Tier       = $tier
                    Why        = $why
                    AccessTime = $acc
                    WriteTime  = $wr
                    Effective  = $eff
                    AgeDays    = [math]::Round($age, 1)
                    Basis      = $basis
                })
            }
        }

    # 排序：A 级在前，同级按「多久没动」从久到近
    $sorted = @($items | Sort-Object @{ Expression = { if ($_.Tier -eq 'A') { 0 } else { 1 } } }, @{ Expression = { $_.Effective } })

    return [pscustomobject]@{
        Items          = $sorted
        Counts         = $counts
        TotalFiles     = $scanned
        CandidateTotal = $candidateTotal
        Shown          = $sorted.Count
        BulkMinutes    = @($bulk)
        ElapsedSeconds = [math]::Round($sw.Elapsed.TotalSeconds, 1)
    }
}

# ============================ UI 构件 ============================
function New-UiFont {
    param([double]$Size = 9, [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular)
    return New-Object System.Drawing.Font('Microsoft YaHei UI', $Size, $Style)
}

# ============================ 应用图标 ============================
# 图标取自脚本同目录下的 .ico（按通配符找，便于改名 / 分发）。
# 注意：安装后 .ico 是隐藏文件，这里必须带 -Force，
# 否则找不到图标，标题栏和任务栏会退化成 PowerShell 的默认图标。
$script:LogoIcoPath = $null
$script:LogoIconCache = @{}
$script:HeaderIcon = $null

function Resolve-LogoPath {
    if ($script:LogoIcoPath) { return $script:LogoIcoPath }
    try {
        $dir = Split-Path -Parent $script:ScriptPath
        $f = Get-ChildItem -LiteralPath $dir -Filter '*.ico' -File -Force -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($f) { $script:LogoIcoPath = $f.FullName }
    } catch { }
    return $script:LogoIcoPath
}

function Get-AppIcon {
    param([int]$Size = 32)
    if ($script:LogoIconCache.ContainsKey($Size)) { return $script:LogoIconCache[$Size] }
    $ico = $null
    $p = Resolve-LogoPath
    if ($p) {
        try { $ico = New-Object System.Drawing.Icon($p, $Size, $Size) } catch { $ico = $null }
    }
    $script:LogoIconCache[$Size] = $ico
    return $ico
}

function New-FlatButton {
    param(
        [string]$Text,
        [int]$Width = 88,
        [int]$Height = 32,
        [switch]$Primary,
        [System.Drawing.Color]$AccentColor
    )
    if ($null -eq $AccentColor -or $AccentColor.IsEmpty) { $AccentColor = $script:C.Accent }
    $darker = [System.Drawing.Color]::FromArgb(255,
        [int]($AccentColor.R * 0.85), [int]($AccentColor.G * 0.85), [int]($AccentColor.B * 0.85))

    $b = New-Object System.Windows.Forms.Button
    $b.Text           = $Text
    $b.Size           = New-Object System.Drawing.Size($Width, $Height)
    $b.FlatStyle      = [System.Windows.Forms.FlatStyle]::Flat
    $b.Cursor         = [System.Windows.Forms.Cursors]::Hand
    $b.Font           = New-UiFont 9
    $b.UseVisualStyleBackColor = $false
    # Tag 里存住配色，方便运行中切换（普通按钮 / 主按钮 / 危险按钮）
    $b.Tag = @{ Accent = $AccentColor; AccentHover = $darker; Soft = $script:C.Hover }
    if ($Primary) {
        $b.BackColor = $AccentColor
        $b.ForeColor = [System.Drawing.Color]::White
        $b.FlatAppearance.BorderSize = 0
        $b.Add_MouseEnter({ param($s, $e) $s.BackColor = $s.Tag.AccentHover })
        $b.Add_MouseLeave({ param($s, $e) $s.BackColor = $s.Tag.Accent })
    } else {
        $b.BackColor = $script:C.Card
        $b.ForeColor = $script:C.Text
        $b.FlatAppearance.BorderColor = $script:C.Line
        $b.Add_MouseEnter({ param($s, $e) $s.BackColor = $s.Tag.Soft })
        $b.Add_MouseLeave({ param($s, $e) $s.BackColor = $script:C.Card })
    }
    return $b
}

function New-DialogShell {
    param(
        [string]$Title,
        [string]$Symbol,
        [System.Drawing.Color]$SymbolColor,
        [string]$Headline,
        [string]$Body
    )
    $f = New-Object System.Windows.Forms.Form
    $f.ClientSize     = New-Object System.Drawing.Size(470, 268)
    $f.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $f.MaximizeBox    = $false
    $f.MinimizeBox    = $false
    $f.StartPosition  = [System.Windows.Forms.FormStartPosition]::CenterParent
    $f.BackColor      = $script:C.Card
    $f.Font           = New-UiFont 9
    $f.TopMost        = $true
    $f.Text           = $Title

    # 弹窗标题栏也用应用图标
    $dlgIcon = Get-AppIcon -Size 32
    if ($dlgIcon) { $f.Icon = $dlgIcon }

    $ic = New-Object System.Windows.Forms.Label
    $ic.Text       = $Symbol
    $ic.Font       = New-Object System.Drawing.Font('Segoe UI Symbol', 30, [System.Drawing.FontStyle]::Bold)
    $ic.ForeColor  = $SymbolColor
    $ic.BackColor  = [System.Drawing.Color]::Transparent
    $ic.Size       = New-Object System.Drawing.Size(56, 56)
    $ic.Location   = New-Object System.Drawing.Point(26, 26)
    $ic.TextAlign  = [System.Drawing.ContentAlignment]::MiddleCenter
    $f.Controls.Add($ic)

    $hl = New-Object System.Windows.Forms.Label
    $hl.Text       = $Headline
    $hl.Font       = New-UiFont 13 ([System.Drawing.FontStyle]::Bold)
    $hl.ForeColor  = $script:C.Text
    $hl.BackColor  = [System.Drawing.Color]::Transparent
    $hl.Size       = New-Object System.Drawing.Size(360, 30)
    $hl.Location   = New-Object System.Drawing.Point(92, 34)
    $f.Controls.Add($hl)

    $bd = New-Object System.Windows.Forms.Label
    $bd.Text       = $Body
    $bd.Font       = New-UiFont 9.5
    $bd.ForeColor  = $script:C.Sub
    $bd.BackColor  = [System.Drawing.Color]::Transparent
    $bd.Size       = New-Object System.Drawing.Size(418, 96)
    $bd.Location   = New-Object System.Drawing.Point(26, 92)
    $f.Controls.Add($bd)

    return $f
}

# ============================ 主界面 ============================
function Show-CleanupWindow {
    param(
        [string]$Root,
        [int]$MinDays,
        [bool]$Recurse
    )

    $form = New-Object System.Windows.Forms.Form
    $form.Text             = '桌面清理助手'
    $form.ClientSize       = New-Object System.Drawing.Size(1000, 700)
    $form.MinimumSize      = New-Object System.Drawing.Size(900, 600)
    $form.StartPosition    = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.BackColor        = $script:C.Bg
    $form.Font             = New-UiFont 9
    $form.AutoScaleMode    = [System.Windows.Forms.AutoScaleMode]::Font

    # 窗口图标：标题栏 / 任务栏 / Alt-Tab 都用它
    $form.ShowInTaskbar = $true
    $winIcon = Get-AppIcon -Size 32
    if ($winIcon) { $form.Icon = $winIcon }

    # 标题区左侧的大 logo（找不到 .ico 时自动退化成纯文字标题）
    $script:HeaderIcon = Get-AppIcon -Size 48
    $logoPad = 0
    if ($script:HeaderIcon) { $logoPad = 78 }

    # ---------- 顶部标题栏 ----------
    $header = New-Object System.Windows.Forms.Panel
    $header.Dock   = [System.Windows.Forms.DockStyle]::Top
    $header.Height = 92
    $header.Add_Paint({
        param($s, $e)
        try {
            $g = $e.Graphics
            $r  = New-Object System.Drawing.Rectangle(0, 0, $s.Width, $s.Height)
            $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush($r, $script:C.Accent, $script:C.Accent2, 0.0)
            $g.FillRectangle($br, $r)
            $br.Dispose()

            # 左侧 logo：白色圆角底板 + 应用图标（蓝色渐变上需要白底才有对比度）
            if ($script:HeaderIcon) {
                $chip = New-Object System.Drawing.Rectangle(20, 15, 62, 62)
                $d = 30
                $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
                $gp.AddArc($chip.X, $chip.Y, $d, $d, 180, 90)
                $gp.AddArc($chip.Right - $d, $chip.Y, $d, $d, 270, 90)
                $gp.AddArc($chip.Right - $d, $chip.Bottom - $d, $d, $d, 0, 90)
                $gp.AddArc($chip.X, $chip.Bottom - $d, $d, $d, 90, 90)
                $gp.CloseFigure()
                # 轻微投影：用变换矩阵偏移，而不是克隆 Graphics（Graphics 没有 Clone 方法）
                $g.TranslateTransform(0, 2)
                $shadow = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(48, 0, 0, 0))
                $g.FillPath($shadow, $gp)
                $shadow.Dispose()
                $g.ResetTransform()
                # 白色底板
                $white = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
                $g.FillPath($white, $gp)
                $white.Dispose()
                $gp.Dispose()
                # 图标本体
                $g.DrawIcon($script:HeaderIcon, (New-Object System.Drawing.Rectangle(27, 22, 48, 48)))
            }
        } catch {
            # 绘制异常绝不能冒泡成未处理异常，否则整个应用会被弹窗打断
        }
    })
    $form.Controls.Add($header)

    $hTitle = New-Object System.Windows.Forms.Label
    $hTitle.Text       = '桌面清理助手'
    $hTitle.Font       = New-Object System.Drawing.Font('Microsoft YaHei UI', 16, [System.Drawing.FontStyle]::Bold)
    $hTitle.ForeColor  = [System.Drawing.Color]::White
    $hTitle.BackColor  = [System.Drawing.Color]::Transparent
    $hTitle.Location   = New-Object System.Drawing.Point((24 + $logoPad), 12)
    $hTitle.Size       = New-Object System.Drawing.Size(420, 32)
    $header.Controls.Add($hTitle)

    $hPath = New-Object System.Windows.Forms.Label
    $hPath.Text       = $Root
    $hPath.Font       = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    $hPath.ForeColor  = [System.Drawing.Color]::FromArgb(199, 210, 254)
    $hPath.BackColor  = [System.Drawing.Color]::Transparent
    $hPath.Location   = New-Object System.Drawing.Point((26 + $logoPad), 52)
    $hPath.Size       = New-Object System.Drawing.Size(640, 22)
    $header.Controls.Add($hPath)

    $hStat = New-Object System.Windows.Forms.Label
    $hStat.Font       = New-Object System.Drawing.Font('Microsoft YaHei UI', 10, [System.Drawing.FontStyle]::Bold)
    $hStat.ForeColor  = [System.Drawing.Color]::White
    $hStat.BackColor  = [System.Drawing.Color]::Transparent
    $hStat.TextAlign  = [System.Drawing.ContentAlignment]::MiddleRight
    $hStat.Location   = New-Object System.Drawing.Point(600, 14)
    $hStat.Size       = New-Object System.Drawing.Size(376, 34)
    $header.Controls.Add($hStat)

    # ---------- 工具条 ----------
    $toolbar = New-Object System.Windows.Forms.Panel
    $toolbar.Dock     = [System.Windows.Forms.DockStyle]::Top
    $toolbar.Height   = 58
    $toolbar.BackColor = $script:C.Card
    $toolbar.Add_Paint({
        param($s, $e)
        $pen = New-Object System.Drawing.Pen($script:C.Line, 1)
        $e.Graphics.DrawLine($pen, 0, $s.Height - 1, $s.Width, $s.Height - 1)
        $pen.Dispose()
    })
    $form.Controls.Add($toolbar)

    $lblDays = New-Object System.Windows.Forms.Label
    $lblDays.Text      = '超过'
    $lblDays.Location  = New-Object System.Drawing.Point(22, 20)
    $lblDays.Size      = New-Object System.Drawing.Size(40, 22)
    $lblDays.ForeColor = $script:C.Text
    $toolbar.Controls.Add($lblDays)

    $num = New-Object System.Windows.Forms.NumericUpDown
    $num.Minimum    = 1
    $num.Maximum    = 3650
    $num.Value      = $MinDays
    $num.Location   = New-Object System.Drawing.Point(60, 17)
    $num.Size       = New-Object System.Drawing.Size(70, 24)
    $num.Font       = New-UiFont 9
    $num.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $toolbar.Controls.Add($num)

    $lblDays2 = New-Object System.Windows.Forms.Label
    $lblDays2.Text      = '天没有打开过的文件'
    $lblDays2.Location  = New-Object System.Drawing.Point(138, 20)
    $lblDays2.Size      = New-Object System.Drawing.Size(160, 22)
    $lblDays2.ForeColor = $script:C.Text
    $toolbar.Controls.Add($lblDays2)

    $chkSub = New-Object System.Windows.Forms.CheckBox
    $chkSub.Text     = '包含子文件夹'
    $chkSub.Checked  = $Recurse
    $chkSub.AutoSize = $true
    $chkSub.Location = New-Object System.Drawing.Point(300, 20)
    $chkSub.ForeColor = $script:C.Text
    $toolbar.Controls.Add($chkSub)

    $btnScan = New-FlatButton -Text '重新扫描' -Width 104
    $btnScan.Location = New-Object System.Drawing.Point(396, 13)
    $toolbar.Controls.Add($btnScan)

    $btnStop = New-FlatButton -Text '取消扫描' -Width 96
    $btnStop.Location = New-Object System.Drawing.Point(508, 13)
    $btnStop.Visible = $false
    $toolbar.Controls.Add($btnStop)

    $btnRestore = New-FlatButton -Text '恢复默认勾选' -Width 94
    $btnRestore.Location = New-Object System.Drawing.Point(890, 13)
    $toolbar.Controls.Add($btnRestore)

    $btnInvert = New-FlatButton -Text '反选' -Width 64
    $btnInvert.Location = New-Object System.Drawing.Point(818, 13)
    $toolbar.Controls.Add($btnInvert)

    $btnNone = New-FlatButton -Text '全不选' -Width 72
    $btnNone.Location = New-Object System.Drawing.Point(738, 13)
    $toolbar.Controls.Add($btnNone)

    $btnAll = New-FlatButton -Text '全选' -Width 64
    $btnAll.Location = New-Object System.Drawing.Point(666, 13)
    $toolbar.Controls.Add($btnAll)

    # ---------- 底部操作栏 ----------
    $footer = New-Object System.Windows.Forms.Panel
    $footer.Dock      = [System.Windows.Forms.DockStyle]::Bottom
    $footer.Height    = 96
    $footer.BackColor = $script:C.Card
    $footer.Add_Paint({
        param($s, $e)
        $pen = New-Object System.Drawing.Pen($script:C.Line, 1)
        $e.Graphics.DrawLine($pen, 0, 0, $s.Width, 0)
        $pen.Dispose()
    })
    $form.Controls.Add($footer)

    $status = New-Object System.Windows.Forms.Label
    $status.Font      = New-UiFont 10 ([System.Drawing.FontStyle]::Bold)
    $status.ForeColor = $script:C.Text
    $status.Location  = New-Object System.Drawing.Point(22, 36)
    $status.Size      = New-Object System.Drawing.Size(370, 24)
    $footer.Controls.Add($status)

    $chkLog = New-Object System.Windows.Forms.CheckBox
    $chkLog.Text     = '保存清理日志到桌面'
    $chkLog.Checked  = $true
    $chkLog.AutoSize = $true
    $chkLog.Location = New-Object System.Drawing.Point(396, 20)
    $chkLog.ForeColor = $script:C.Text
    $footer.Controls.Add($chkLog)

    # 彻底删除：默认不勾选，勾上后主按钮变红并改为永久删除
    $chkPerm = New-Object System.Windows.Forms.CheckBox
    $chkPerm.Text     = '彻底删除（不入回收站）'
    $chkPerm.Checked  = $false
    $chkPerm.AutoSize = $true
    $chkPerm.Location = New-Object System.Drawing.Point(545, 20)
    $chkPerm.ForeColor = $script:C.Text
    $footer.Controls.Add($chkPerm)

    # 删除后自动补齐：把剩余的桌面图标按原网格排紧，填掉被删文件留下的空位
    $chkGap = New-Object System.Windows.Forms.CheckBox
    $chkGap.Text     = '删除后自动排列图标补齐缺口'
    $chkGap.Checked  = $true
    $chkGap.AutoSize = $true
    $chkGap.Location = New-Object System.Drawing.Point(396, 50)
    $chkGap.ForeColor = $script:C.Text
    $footer.Controls.Add($chkGap)

    $btnCancel = New-FlatButton -Text '取消' -Width 84 -Height 36
    $btnCancel.Location   = New-Object System.Drawing.Point(706, 30)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $footer.Controls.Add($btnCancel)

    $btnDelete = New-FlatButton -Text '清理所选文件' -Width 184 -Height 36 -Primary
    $btnDelete.Location = New-Object System.Drawing.Point(800, 30)
    $footer.Controls.Add($btnDelete)

    # ---------- 文件列表 ----------
    $listHost = New-Object System.Windows.Forms.Panel
    $listHost.Dock    = [System.Windows.Forms.DockStyle]::Fill
    $listHost.Padding = New-Object System.Windows.Forms.Padding(16, 10, 16, 10)
    $listHost.BackColor = $script:C.Bg
    $form.Controls.Add($listHost)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock        = [System.Windows.Forms.DockStyle]::Fill
    $lv.View        = [System.Windows.Forms.View]::Details
    $lv.CheckBoxes  = $true
    $lv.FullRowSelect = $true
    $lv.MultiSelect = $true
    $lv.GridLines   = $false
    $lv.HideSelection = $false
    $lv.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $lv.BackColor   = $script:C.Card
    $lv.ForeColor   = $script:C.Text
    $lv.Font        = New-UiFont 9
    $lv.ShowItemToolTips = $true
    $lv.ShowGroups  = $true
    [void]$lv.Columns.Add('文件', 336)
    [void]$lv.Columns.Add('大小', 82)
    [void]$lv.Columns.Add('最后动过', 128)
    [void]$lv.Columns.Add('多久没动', 76)
    [void]$lv.Columns.Add('判断依据', 300)
    $listHost.Controls.Add($lv)

    $empty = New-Object System.Windows.Forms.Label
    $empty.Dock     = [System.Windows.Forms.DockStyle]::Fill
    $empty.Text     = '没有符合条件的文件，桌面很干净 ✨'
    $empty.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $empty.Font     = New-UiFont 11
    $empty.ForeColor = $script:C.Sub
    $empty.Visible  = $false
    $listHost.Controls.Add($empty)

    # 注意：本机 .NET Framework 的 ListViewGroup 没有 HeaderText 属性，
    # Header 本身就是显示文本；只能用构造函数逐个属性赋值，否则参数会绑错。
    $grpA = New-Object System.Windows.Forms.ListViewGroup
    $grpA.Header = '建议删除（已默认勾选）'
    $grpA.HeaderAlignment = [System.Windows.Forms.HorizontalAlignment]::Left
    $grpB = New-Object System.Windows.Forms.ListViewGroup
    $grpB.Header = '可能误删（默认不勾选，请人工确认）'
    $grpB.HeaderAlignment = [System.Windows.Forms.HorizontalAlignment]::Left
    [void]$lv.Groups.Add($grpA)
    [void]$lv.Groups.Add($grpB)

    # WinForms 按控件索引【从大到小】依次停靠：Fill 的容器必须最后停靠，
    # 顶部停靠的控件里索引越大的越贴上边。
    $form.Controls.SetChildIndex($listHost, 0)
    $form.Controls.SetChildIndex($footer, 1)
    $form.Controls.SetChildIndex($toolbar, 2)
    $form.Controls.SetChildIndex($header, 3)

    # ---------- 状态计算 ----------
    function Update-Status {
        $selCount = 0
        $selSize  = [long]0
        $cntA = 0
        $cntB = 0
        foreach ($it in $lv.Items) {
            if ($it.Tag.Tier -eq 'A') { $cntA++ } else { $cntB++ }
            if ($it.Checked) { $selCount++; $selSize += [long]$it.Tag.Size }
        }
        $mode = if ($chkPerm.Checked) { ' · 永久删除' } else { '' }
        $status.Text = ('已勾选 {0} 项 · {1}{2}    |    共 {3} 项（建议 {4} / 待确认 {5}）' -f $selCount, (Format-Size $selSize), $mode, $lv.Items.Count, $cntA, $cntB)
        $btnDelete.Enabled = ($selCount -gt 0)
    }

    function Populate-List {
        param([object[]]$Records)

        $lv.BeginUpdate()
        try {
            $lv.Items.Clear()
            foreach ($r in $Records) {
                $item = New-Object System.Windows.Forms.ListViewItem($r.Name)
                [void]$item.SubItems.Add((Format-Size $r.Size))
                $stamp = $r.Effective.ToString('yyyy-MM-dd HH:mm')
                if ($r.Basis -eq 'write') { $stamp += ' ≈' }
                [void]$item.SubItems.Add($stamp)
                [void]$item.SubItems.Add(([int]$r.AgeDays).ToString() + ' 天')
                [void]$item.SubItems.Add($r.Why)
                $item.Tag = $r
                $item.Checked = ($r.Tier -eq 'A')
                if ($r.Tier -eq 'A') { $item.Group = $grpA } else { $item.Group = $grpB }
                $basis = if ($r.Basis -eq 'write') { '最后修改时间（访问时间被系统批量刷新，不可信）' } else { '最后打开 / 最后修改中较晚的那个' }
                $item.ToolTipText = ('{0}{1}大小：{2}{1}最后打开：{3}{1}最后修改：{4}{1}判定依据：{5}（{6}）' -f $r.Path, [Environment]::NewLine, (Format-Size $r.Size), $r.AccessTime, $r.WriteTime, $r.Why, $basis)
                [void]$lv.Items.Add($item)
            }
        } finally {
            $lv.EndUpdate()
        }

        $empty.Visible = ($lv.Items.Count -eq 0)
        Update-Status
    }

    # ---------- 后台扫描 ----------
    $script:ScanProc      = $null
    $script:ScanTimer     = $null
    $script:ScanOutFile   = $null
    $script:ScanProgFile  = $null
    $script:ScanCancelled = $false

    function Finish-Scan {
        $script:ScanTimer.Stop()
        $btnStop.Visible = $false
        $btnScan.Enabled = $true
        if ($script:ScanCancelled) {
            $status.Text = '扫描已取消'
            $hStat.Text  = '已取消'
            Update-Status
            return
        }
        try {
            if (-not (Test-Path -LiteralPath $script:ScanOutFile)) {
                $status.Text = '扫描没有返回结果'
                return
            }
            $res = Import-Clixml -LiteralPath $script:ScanOutFile
            try { Remove-Item -LiteralPath $script:ScanOutFile -Force -ErrorAction SilentlyContinue } catch { }
            try { Remove-Item -LiteralPath $script:ScanProgFile -Force -ErrorAction SilentlyContinue } catch { }
            Populate-List -Records $res.Items

            $a = @($res.Items | Where-Object { $_.Tier -eq 'A' }).Count
            $b = @($res.Items | Where-Object { $_.Tier -eq 'B' }).Count
            $sizeAll = [long](($res.Items | Measure-Object -Property Size -Sum).Sum)
            if ($null -eq $sizeAll) { $sizeAll = 0 }
            $hStat.Text = ('候选 {0} 项 · {1}{2}建议删除 {3} 项 · 待确认 {4} 项' -f $res.CandidateTotal, (Format-Size $sizeAll), [Environment]::NewLine, $a, $b)
            $bulkNote = ''
            if ($res.BulkMinutes.Count -gt 0) {
                $bulkNote = ' · 已识别 ' + $res.BulkMinutes.Count + ' 个系统批量刷新时间点'
            }
            $hPath.Text = ('{0} · 扫描 {1:N0} 个文件，用时 {2} 秒{3}' -f $Root, $res.TotalFiles, $res.ElapsedSeconds, $bulkNote)
            if ($res.CandidateTotal -gt $res.Shown) {
                $status.Text = ('已勾选 0 项 · 0 B    |    候选 {0} 项，仅列出前 {1} 项（可调大天数阈值）' -f $res.CandidateTotal, $res.Shown)
            }
        } catch {
            $status.Text = '读取扫描结果失败'
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, '扫描失败', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
    }

    function Start-Scan {
        if ($script:ScanProc -and -not $script:ScanProc.HasExited) { return }
        $script:ScanCancelled = $false
        $btnScan.Enabled = $false
        $btnStop.Visible = $true
        $status.Text = '正在扫描…'
        $hStat.Text  = '扫描中…'
        $lv.Items.Clear()
        Update-Status

        $script:ScanOutFile  = Join-Path $env:TEMP ('cleanupscan_{0}.xml' -f [guid]::NewGuid().ToString('N'))
        $script:ScanProgFile = Join-Path $env:TEMP ('cleanupscan_{0}.txt' -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($script:ScanProgFile, 'SCANPROG 0 0')

        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName  = (Join-Path $PSHOME 'powershell.exe')
        $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -ScanOnly -OutFile "{1}" -Days {2} -MaxItems {3}' -f $script:ScriptPath, $script:ScanOutFile, [int]$num.Value, $MaxItems
        if ($chkSub.Checked) { $psi.Arguments += ' -IncludeSubfolders' }
        $psi.UseShellExecute        = $false
        $psi.CreateNoWindow         = $true
        $psi.WindowStyle            = [System.Diagnostics.ProcessWindowStyle]::Hidden
        # 不重定向输出：子进程只往进度文件写，重定向反而可能在管道写满时卡死

        $proc = New-Object System.Diagnostics.Process
        $proc.StartInfo = $psi
        [void]$proc.Start()
        $script:ScanProc = $proc

        $script:ScanTimer = New-Object System.Windows.Forms.Timer
        $script:ScanTimer.Interval = 350
        $script:ScanTimer.Add_Tick({
            if ($script:ScanProc.HasExited) {
                Finish-Scan
                return
            }
            try {
                $line = [System.IO.File]::ReadAllText($script:ScanProgFile)
                if ($line -match 'SCANPROG\s+(\d+)\s+([\d\.]+)') {
                    $status.Text = ('正在扫描…已检查 {0:N0} 个文件（{1} 秒）' -f [int]$matches[1], $matches[2])
                }
            } catch { }
        })
        $script:ScanTimer.Start()
    }

    # ---------- 事件 ----------
    $lv.Add_ItemChecked({ param($s, $e) Update-Status })

    $btnScan.Add_Click({ Start-Scan })
    $btnStop.Add_Click({
        $script:ScanCancelled = $true
        try { if ($script:ScanProc -and -not $script:ScanProc.HasExited) { $script:ScanProc.Kill() } } catch { }
    })
    $num.Add_ValueChanged({ param($s, $e) Start-Scan })
    $chkSub.Add_CheckedChanged({ param($s, $e) Start-Scan })

    # 勾上「彻底删除」：主按钮变成红色的永久删除
    $chkPerm.Add_CheckedChanged({
        if ($chkPerm.Checked) {
            $btnDelete.Tag.Accent = $script:C.Danger
            $btnDelete.Tag.AccentHover = [System.Drawing.Color]::FromArgb(255, 178, 34, 34)
            $btnDelete.BackColor = $script:C.Danger
            $btnDelete.Text = '永久删除所选文件'
        } else {
            $btnDelete.Tag.Accent = $script:C.Accent
            $btnDelete.Tag.AccentHover = [System.Drawing.Color]::FromArgb(255, 25, 84, 185)
            $btnDelete.BackColor = $script:C.Accent
            $btnDelete.Text = '清理所选文件'
        }
        Update-Status
    })

    $btnAll.Add_Click({
        foreach ($it in $lv.Items) { $it.Checked = $true }
        Update-Status
    })
    $btnNone.Add_Click({
        foreach ($it in $lv.Items) { $it.Checked = $false }
        Update-Status
    })
    $btnInvert.Add_Click({
        foreach ($it in $lv.Items) { $it.Checked = -not $it.Checked }
        Update-Status
    })
    $btnRestore.Add_Click({
        foreach ($it in $lv.Items) { $it.Checked = ($it.Tag.Tier -eq 'A') }
        Update-Status
    })

    $btnDelete.Add_Click({
        $targets = @()
        foreach ($it in $lv.Items) { if ($it.Checked) { $targets += $it } }
        if ($targets.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show('还没有勾选任何文件。', '提示', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }

        $sum = ($targets | ForEach-Object { $_.Tag.Size } | Measure-Object -Sum).Sum
        $selSize = [long]$sum
        $permanent = [bool]$chkPerm.Checked

        # ---- 确认弹窗 ----
        if ($permanent) {
            $dlg = New-DialogShell -Title '确认永久删除' -Symbol ([char]0x26A0) -SymbolColor $script:C.Danger `
                                 -Headline '确认永久删除这些文件？' `
                                 -Body ('将永久删除 {0} 个文件（合计 {1}）。{2}此操作不可恢复，无法从回收站还原！' -f $targets.Count, (Format-Size $selSize), [Environment]::NewLine)
            $btnOk = New-FlatButton -Text '永久删除' -Width 104 -Height 34 -Primary -AccentColor $script:C.Danger
        } else {
            $dlg = New-DialogShell -Title '确认清理' -Symbol ([char]0x26A0) -SymbolColor $script:C.Warn `
                                 -Headline '确认清理这些文件？' `
                                 -Body ('将把 {0} 个文件（合计 {1}）移入回收站。{2}移入回收站后仍可随时还原，不会直接删除。' -f $targets.Count, (Format-Size $selSize), [Environment]::NewLine)
            $btnOk = New-FlatButton -Text '确认清理' -Width 104 -Height 34 -Primary
        }
        $btnOk.Location   = New-Object System.Drawing.Point(332, 216)
        $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dlg.Controls.Add($btnOk)
        $btnNo = New-FlatButton -Text '再想想' -Width 84 -Height 34
        $btnNo.Location   = New-Object System.Drawing.Point(240, 216)
        $btnNo.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $dlg.Controls.Add($btnNo)
        $dlg.AcceptButton = $btnOk
        $dlg.CancelButton = $btnNo
        if ($dlg.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) { $dlg.Dispose(); return }
        $dlg.Dispose()

        # ---- 执行删除（移入回收站 / 永久删除） ----
        $logLines = New-Object System.Collections.Generic.List[string]
        $logLines.Add('桌面清理助手 清理日志')
        $logLines.Add('时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
        $logLines.Add('目录：' + $Root)
        $logLines.Add('阈值：超过 ' + [int]$num.Value + ' 天未打开；包含子文件夹：' + ([bool]$chkSub.Checked))
        $logLines.Add('删除方式：' + $(if ($permanent) { '永久删除（不走回收站，不可恢复）' } else { '移入回收站（可还原）' }))
        $logLines.Add('-' * 60)

        $recycleOpt = if ($permanent) {
            [Microsoft.VisualBasic.FileIO.RecycleOption]::DeletePermanently
        } else {
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
        }

        $okCount = 0
        $failCount = 0
        $okSize = [long]0

        foreach ($it in $targets) {
            $rec = $it.Tag
            try {
                if (Test-FileLocked -Path $rec.Path) { throw '文件正被其他程序占用' }
                [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
                    $rec.Path,
                    [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
                    $recycleOpt)
                $okCount++
                $okSize += $rec.Size
                $logLines.Add(('[删除] {0}    ({1})' -f $rec.Path, (Format-Size $rec.Size)))
                [void]$lv.Items.Remove($it)
            } catch {
                $failCount++
                $logLines.Add(('[失败] {0}    {1}' -f $rec.Path, $_.Exception.Message))
            }
        }
        Update-Status
        $empty.Visible = ($lv.Items.Count -eq 0)

        # ---- 删除后自动排列桌面图标：补齐缺口 ----
        $gapState = 'off'   # off / done / failed
        $gapMoved = 0
        $gapNote  = ''
        if ($okCount -gt 0 -and $chkGap.Checked) {
            $status.Text = '正在补齐桌面缺口…'
            $form.UseWaitCursor = $true
            [System.Windows.Forms.Application]::DoEvents()
            try {
                $gap = Invoke-DesktopGapFill
                if ($gap.Ok) {
                    $gapState = 'done'
                    $gapMoved = [int]$gap.Moved
                    if ($gapMoved -gt 0) {
                        $gapNote = ('已自动排列桌面图标补齐缺口（移动 {0} 个图标）。' -f $gapMoved)
                    } else {
                        $gapNote = '桌面图标无需调整（没有需要补齐的缺口）。'
                    }
                    if ($gap.Message) { $gapNote += ('；' + $gap.Message + '。') }
                } else {
                    $gapState = 'failed'
                    $gapNote  = '桌面缺口补齐失败：' + $gap.Message
                }
            } catch {
                $gapState = 'failed'
                $gapNote  = '桌面缺口补齐失败：' + $_.Exception.Message
            } finally {
                $form.UseWaitCursor = $false
                [System.Windows.Forms.Application]::DoEvents()
                Update-Status
            }
            $logLines.Add('')
            $logLines.Add(('[补齐] ' + $gapNote))
        }

        # ---- 日志 ----
        $logPath = $null
        if ($chkLog.Checked) {
            try {
                $dir = Get-DesktopRoot
                if ([string]::IsNullOrWhiteSpace($dir)) { $dir = Split-Path -Parent $script:ScriptPath }
                $logPath = Join-Path $dir ('清理日志_{0}.txt' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
                $utf8bom = New-Object System.Text.UTF8Encoding($true)
                [System.IO.File]::WriteAllLines($logPath, $logLines, $utf8bom)
            } catch {
                $logPath = $null
            }
        }

        # ---- 完成弹窗 ----
        if ($permanent) {
            $body = ('已永久删除 {0} 个文件，释放 {1}（此操作不可恢复）。' -f $okCount, (Format-Size $okSize))
        } else {
            $body = ('成功移入回收站 {0} 个文件，释放 {1}。' -f $okCount, (Format-Size $okSize))
        }
        if ($failCount -gt 0) { $body += [Environment]::NewLine + ('{0} 个文件删除失败{1}（详见日志）。' -f $failCount, [Environment]::NewLine) }
        if ($gapState -eq 'done' -or $gapState -eq 'failed') { $body += [Environment]::NewLine + '桌面图标：' + $gapNote }
        if ($logPath) { $body += [Environment]::NewLine + '日志：' + $logPath }
        $rdlg = New-DialogShell -Title '清理完成' -Symbol ([char]0x2714) -SymbolColor $script:C.Good `
                              -Headline '清理完成' -Body $body
        $btnDone = New-FlatButton -Text '完成' -Width 92 -Height 34 -Primary
        $btnDone.Location   = New-Object System.Drawing.Point(344, 216)
        $btnDone.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $rdlg.Controls.Add($btnDone)
        if ($logPath) {
            $btnOpen = New-FlatButton -Text '打开日志' -Width 92 -Height 34
            $btnOpen.Location = New-Object System.Drawing.Point(244, 216)
            $btnOpen.Add_Click({
                try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $logPath + '"') } catch { }
                $rdlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
                $rdlg.Close()
            })
            $rdlg.Controls.Add($btnOpen)
        }
        $rdlg.AcceptButton = $btnDone
        $rdlg.CancelButton = $btnDone
        [void]$rdlg.ShowDialog($form)
        $rdlg.Dispose()
    })

    # ---------- 启动 ----------
    Start-Scan
    [void]$form.ShowDialog()
    $form.Dispose()
}

# ============================ 入口 ============================
function Main {
    $root = Get-DesktopRoot
    if (-not (Test-Path -LiteralPath $root)) {
        throw ('找不到桌面目录：' + $root)
    }

    # ---- 后台扫描模式：只扫描并把结果写文件 ----
    if ($ScanOnly) {
        $res = Invoke-Scan -Root $root -MinDays $Days -Recurse ([bool]$IncludeSubfolders) `
                           -ItemCap $MaxItems -ProgFile $ProgressFile
        if ($OutFile) {
            $res | Export-Clixml -LiteralPath $OutFile -Depth 5
        }
        return
    }

    if ($SelfTest) {
        $res = Invoke-Scan -Root $root -MinDays $Days -Recurse ([bool]$IncludeSubfolders) -ItemCap $MaxItems -ProgFile ''
        '根目录    : {0}' -f $root
        '阈值      : {0} 天    递归: {1}' -f $Days, [bool]$IncludeSubfolders
        '扫描文件  : {0:N0} 个    用时 {1} 秒' -f $res.TotalFiles, $res.ElapsedSeconds
        '候选      : {0} 项（列出 {1}）' -f $res.CandidateTotal, $res.Shown
        '批量刷新点: {0}' -f ($(if ($res.BulkMinutes.Count) { $res.BulkMinutes -join ', ' } else { '无' }))
        ''
        '{0,-4} {1,-10} {2,-18} {3}' -f '层级', '大小', '最后动过', '文件'
        foreach ($r in $res.Items) {
            $mark = if ($r.Basis -eq 'write') { '≈' } else { ' ' }
            '{0,-4} {1,-10} {2}{3,-16} {4}' -f $r.Tier, (Format-Size $r.Size), $r.Effective.ToString('yyyy-MM-dd HH:mm'), $mark, $r.Name
        }
        ''
        '--- 跳过的文件 ---'
        foreach ($k in ($res.Counts.GetEnumerator() | Sort-Object Value -Descending)) {
            '  {0,8:N0} 项  {1}' -f $k.Value, $k.Key
        }
        return
    }

    Show-CleanupWindow -Root $root -MinDays $Days -Recurse ([bool]$IncludeSubfolders)
}

try {
    Main
} catch {
    $msg = $_.Exception.Message
    Write-Host ('[错误] ' + $msg)
    Write-Host ($_.ScriptStackTrace)
    if (-not $SelfTest -and -not $ScanOnly) {
        try {
            [System.Windows.Forms.MessageBox]::Show($msg, '桌面清理助手 启动失败', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        } catch { }
    }
    exit 1
}
