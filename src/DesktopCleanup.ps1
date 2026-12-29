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
using System.Text;

public static class DeskIconGrid {
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L; public int T; public int R; public int B; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct LVITEMW {
        public uint mask; public int iItem; public int iSubItem; public uint state; public uint stateMask;
        public IntPtr pszText; public int cchTextMax; public int iImage; public IntPtr lParam;
        public int iIndent; public int iGroupId; public uint cColumns; public IntPtr puColumns; public IntPtr piColFmt; public int iGroup;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent, IntPtr child, string cls, string title);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("kernel32.dll")] static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
    [DllImport("kernel32.dll")] static extern IntPtr VirtualAllocEx(IntPtr h, IntPtr addr, IntPtr size, uint type, uint protect);
    [DllImport("kernel32.dll")] static extern bool VirtualFreeEx(IntPtr h, IntPtr addr, IntPtr size, uint type);
    [DllImport("kernel32.dll")] static extern bool ReadProcessMemory(IntPtr h, IntPtr addr, out POINT buf, int size, out IntPtr read);
    [DllImport("kernel32.dll")] static extern bool ReadProcessMemory(IntPtr h, IntPtr addr, byte[] buf, int size, out IntPtr read);
    [DllImport("kernel32.dll")] static extern bool WriteProcessMemory(IntPtr h, IntPtr addr, ref LVITEMW buf, int size, out IntPtr written);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr h, IntPtr r, IntPtr rg, uint f);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr h, out RECT r);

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

    // 返回每个图标的 "索引\tX\tY\t显示名"；读不到名字时名字为空
    public static List<string> ReadItems() {
        var res = new List<string>();
        IntPtr lv = FindDesktopListView();
        if (lv == IntPtr.Zero) return res;
        int pid; GetWindowThreadProcessId(lv, out pid);
        IntPtr hp = OpenProcess(0x001F0FFF, false, pid);
        if (hp == IntPtr.Zero) return res;
        try {
            int count = (int)SendMessage(lv, 0x1004, IntPtr.Zero, IntPtr.Zero);
            int itemSize = Marshal.SizeOf(typeof(LVITEMW));
            IntPtr remoteItem  = VirtualAllocEx(hp, IntPtr.Zero, (IntPtr)itemSize, 0x3000, 0x04);
            IntPtr remoteText  = VirtualAllocEx(hp, IntPtr.Zero, (IntPtr)1024, 0x3000, 0x04);
            IntPtr remotePoint = VirtualAllocEx(hp, IntPtr.Zero, (IntPtr)8, 0x3000, 0x04);
            try {
                if (remoteItem == IntPtr.Zero || remoteText == IntPtr.Zero || remotePoint == IntPtr.Zero) return res;
                for (int i = 0; i < count; i++) {
                    SendMessage(lv, 0x1010, (IntPtr)i, remotePoint);
                    POINT pt; IntPtr rd;
                    if (!ReadProcessMemory(hp, remotePoint, out pt, 8, out rd)) continue;

                    LVITEMW it = new LVITEMW();
                    it.mask = 0x1; it.iItem = i; it.iSubItem = 0;
                    it.pszText = remoteText; it.cchTextMax = 512;
                    IntPtr wr;
                    if (!WriteProcessMemory(hp, remoteItem, ref it, itemSize, out wr)) continue;
                    SendMessage(lv, 0x1073, (IntPtr)i, remoteItem);   // LVM_GETITEMTEXTW
                    byte[] buf = new byte[1024];
                    if (!ReadProcessMemory(hp, remoteText, buf, 1024, out rd)) continue;

                    string name = Encoding.Unicode.GetString(buf);
                    int z = name.IndexOf('\0');
                    if (z >= 0) name = name.Substring(0, z);
                    name = name.Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");
                    res.Add(i + "\t" + pt.X + "\t" + pt.Y + "\t" + name);
                }
            } finally {
                if (remoteItem != IntPtr.Zero) VirtualFreeEx(hp, remoteItem, IntPtr.Zero, 0x8000);
                if (remoteText != IntPtr.Zero) VirtualFreeEx(hp, remoteText, IntPtr.Zero, 0x8000);
                if (remotePoint != IntPtr.Zero) VirtualFreeEx(hp, remotePoint, IntPtr.Zero, 0x8000);
            }
        } finally {
            CloseHandle(hp);
        }
        return res;
    }

    // 桌面图标列表的客户区大小，"宽x高"
    public static string ClientSize() {
        IntPtr lv = FindDesktopListView();
        if (lv == IntPtr.Zero) return "0x0";
        RECT r;
        if (!GetClientRect(lv, out r)) return "0x0";
        return (r.R - r.L) + "x" + (r.B - r.T);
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

# ============================ 桌面图标整理 ============================
# 「整理图标」：把桌面图标重新摆放成「按类型归类分区」或「固定图案」。
# 只移动图标位置，不改动任何文件；应用后可「撤销上次整理」（仅本次运行内有效）。
$script:IconCatOrder = @('文件夹', '快捷方式', '文档表格', '图片音视频', '压缩包程序', '其他')
$script:IconCatColor = @{
    '文件夹'     = [System.Drawing.Color]::FromArgb(217, 119, 6)
    '快捷方式'   = [System.Drawing.Color]::FromArgb(37, 99, 235)
    '文档表格'   = [System.Drawing.Color]::FromArgb(22, 163, 74)
    '图片音视频' = [System.Drawing.Color]::FromArgb(147, 51, 234)
    '压缩包程序' = [System.Drawing.Color]::FromArgb(220, 38, 38)
    '其他'       = [System.Drawing.Color]::FromArgb(100, 116, 139)
}
$script:IconPatternList = @(
    @{ Key = 'grid';     Name = '网格';   Desc = '按列从上到下排满，再排下一列，整齐紧凑' },
    @{ Key = 'ring';     Name = '环形';   Desc = '一圈套一圈的同心圆，从外向内绕排' },
    @{ Key = 'heart';    Name = '心形';   Desc = '把图标摆成一颗心，适合图标不太多的时候' },
    @{ Key = 'star';     Name = '星形';   Desc = '把图标摆成一颗五角星' },
    @{ Key = 'diamond';  Name = '菱形';   Desc = '上下左右对称展开的菱形' },
    @{ Key = 'diagonal'; Name = '对角线'; Desc = '沿左上到右下的对角线均匀铺开' },
    @{ Key = 'columns';  Name = '分栏';   Desc = '把图标均分成几竖栏，每栏从上到下铺满' }
)
$script:LastIconArrangeUndo = $null
$script:ArrangeDialogState = $null

function ConvertTo-RoundInt {
    param([double]$Value)
    return [int][Math]::Floor($Value + 0.5)
}

function Get-IconCategoryName {
    param([string]$Ext, [bool]$IsFolder)
    if ($IsFolder) { return '文件夹' }
    $e = ''
    if ($Ext) { $e = $Ext.ToLowerInvariant() }
    if ($script:ShortcutExt -contains $e) { return '快捷方式' }
    if ($script:DocExt -contains $e)      { return '文档表格' }
    if ($script:MediaExt -contains $e)    { return '图片音视频' }
    if ($script:ArchiveExt -contains $e)  { return '压缩包程序' }
    return '其他'
}

# 读桌面图标：位置、名称、分类，并算出网格（原点、步长、列数、行数）
function Get-DesktopIconGeo {
    $res = @{
        Ok = $false; Message = ''; Items = @()
        Ox = 0; Oy = 0; StepX = 76; StepY = 100
        Cols = 0; Rows = 0; ClientW = 0; ClientH = 0
    }
    if (-not (Initialize-DeskIconGrid)) { $res.Message = '无法加载桌面图标接口'; return $res }
    $raw = [DeskIconGrid]::ReadItems()
    if ($null -eq $raw -or $raw.Count -eq 0) { $res.Message = '找不到桌面图标列表'; return $res }

    $cw = 0; $ch = 0
    try {
        $sz = [DeskIconGrid]::ClientSize() -split 'x'
        if ($sz.Count -ge 2) { $cw = [int]$sz[0]; $ch = [int]$sz[1] }
    } catch { }
    if ($cw -le 0 -or $ch -le 0) {
        try {
            $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
            $cw = $b.Width; $ch = $b.Height
        } catch { }
    }
    if ($cw -le 0 -or $ch -le 0) { $res.Message = '找不到桌面图标列表'; return $res }
    $res.ClientW = $cw; $res.ClientH = $ch

    # 桌面图标名称对已知类型会隐藏扩展名，所以要按「显示名 ↔ 文件系统条目」匹配
    $exact = @{}; $base = @{}
    $dirs = New-Object System.Collections.Generic.List[string]
    try { $dirs.Add((Get-DesktopRoot)) } catch { }
    try {
        $cd = [Environment]::GetFolderPath('CommonDesktopDirectory')
        if ($cd -and -not $dirs.Contains($cd)) { $dirs.Add($cd) }
    } catch { }
    foreach ($d in $dirs) {
        if (-not $d) { continue }
        $entries = @()
        try { $entries = @(Get-ChildItem -LiteralPath $d -Force -ErrorAction SilentlyContinue | Sort-Object Name) } catch { $entries = @() }
        foreach ($e in $entries) {
            if ($null -eq $e) { continue }
            $attr = [int]$e.Attributes
            if (($attr -band 2) -ne 0 -or ($attr -band 4) -ne 0) { continue }   # Hidden / System
            $k = $e.Name.ToLowerInvariant()
            if (-not $exact.ContainsKey($k)) { $exact[$k] = $e }
            if (-not $e.PSIsContainer) {
                $b = [IO.Path]::GetFileNameWithoutExtension($e.Name).ToLowerInvariant()
                if ($b -and -not $base.ContainsKey($b)) { $base[$b] = $e }
            }
        }
    }

    $items = New-Object System.Collections.Generic.List[object]
    $xs = New-Object System.Collections.Generic.List[int]
    $ys = New-Object System.Collections.Generic.List[int]
    foreach ($line in $raw) {
        if (-not $line) { continue }
        $p = $line -split "`t", 4
        if ($p.Count -lt 3) { continue }
        $idx = 0; $ix = 0; $iy = 0
        if (-not [int]::TryParse($p[0], [ref]$idx)) { continue }
        if (-not [int]::TryParse($p[1], [ref]$ix)) { continue }
        if (-not [int]::TryParse($p[2], [ref]$iy)) { continue }
        $nm = ''
        if ($p.Count -ge 4) { $nm = [string]$p[3] }
        $entry = $null
        $lk = $nm.ToLowerInvariant()
        if ($exact.ContainsKey($lk)) { $entry = $exact[$lk] }
        elseif ($base.ContainsKey($lk)) { $entry = $base[$lk] }
        $isFolder = $false
        $ext = ''
        $path = ''
        if ($entry) {
            $isFolder = [bool]$entry.PSIsContainer
            $ext = [IO.Path]::GetExtension($entry.Name)
            try { $path = [string]$entry.FullName } catch { $path = '' }
        } else {
            $ext = [IO.Path]::GetExtension($nm)
        }
        $cat = Get-IconCategoryName -Ext $ext -IsFolder $isFolder
        $items.Add([pscustomobject]@{ Idx = $idx; X = $ix; Y = $iy; Name = $nm; Category = $cat; Path = $path })
        $xs.Add($ix); $ys.Add($iy)
    }
    if ($items.Count -eq 0) { $res.Message = '找不到桌面图标列表'; return $res }

    $ox = [int](($xs | Measure-Object -Minimum).Minimum)
    $oy = [int](($ys | Measure-Object -Minimum).Minimum)
    $sx = Get-GridStep @($xs.ToArray())
    $sy = Get-GridStep @($ys.ToArray())
    if ($sx -le 0) { $sx = 76 }
    if ($sy -le 0) { $sy = 100 }

    $cols = [int][Math]::Floor(($cw - $ox) / $sx)
    $rows = [int][Math]::Floor(($ch - $oy) / $sy)
    if ($cols -lt 1) { $cols = 1 }
    if ($rows -lt 1) { $rows = 1 }
    $maxC = 0; $maxR = 0
    foreach ($it in $items) {
        $c = [int][Math]::Round(($it.X - $ox) / $sx); if ($c -lt 0) { $c = 0 }
        $rr = [int][Math]::Round(($it.Y - $oy) / $sy); if ($rr -lt 0) { $rr = 0 }
        if ($c -gt $maxC) { $maxC = $c }
        if ($rr -gt $maxR) { $maxR = $rr }
    }
    if ($maxC + 1 -gt $cols) { $cols = $maxC + 1 }
    if ($maxR + 1 -gt $rows) { $rows = $maxR + 1 }

    # 保持用户原有图标顺序：列优先（先左后右、同列自上而下）
    $ordered = @($items | Sort-Object `
        @{ Expression = { [int][Math]::Round(($_.X - $ox) / $sx) } }, `
        @{ Expression = { $_.Y } }, `
        @{ Expression = { $_.X } }, `
        @{ Expression = { $_.Idx } })

    $res.Items = $ordered
    $res.Ox = $ox; $res.Oy = $oy; $res.StepX = $sx; $res.StepY = $sy
    $res.Cols = $cols; $res.Rows = $rows
    $res.Ok = $true
    return $res
}

# 按类型归类分区：每类一块（类内列优先），类与类之间空一列
function New-GroupArrangePlan {
    param($Geo)
    if ($null -eq $Geo -or -not $Geo.Ok) {
        return @{ Ok = $false; Message = $(if ($Geo -and $Geo.Message) { $Geo.Message } else { '读不到桌面图标' }); Moves = @(); Info = ''; Legend = @() }
    }
    $items = @($Geo.Items)
    $n = $items.Count
    if ($n -lt 1) { return @{ Ok = $false; Message = '桌面上没有图标'; Moves = @(); Info = ''; Legend = @() } }
    $cols = [int]$Geo.Cols; $rows = [int]$Geo.Rows

    $groups = @{}
    foreach ($cat in $script:IconCatOrder) { $groups[$cat] = New-Object System.Collections.Generic.List[object] }
    foreach ($it in $items) {
        $c = $it.Category
        if (-not $groups.ContainsKey($c)) { $c = '其他' }
        $groups[$c].Add($it)
    }
    $nonEmpty = @()
    foreach ($cat in $script:IconCatOrder) {
        if ($groups[$cat].Count -gt 0) { $nonEmpty += $cat }
    }
    $k = $nonEmpty.Count

    # 块高优先取最大（类越矮越宽也越好看）：穷举找到放得下的最大块高；类间优先空 1 列
    $bestH = 0; $bestGap = 1; $bestTotal = 0
    foreach ($gapTry in @(1, 0)) {
        for ($h = $rows; $h -ge 1; $h--) {
            $blocks = 0
            foreach ($cat in $nonEmpty) { $blocks += [int][Math]::Ceiling($groups[$cat].Count / $h) }
            $total = $blocks + $gapTry * ($k - 1)
            if ($total -le $cols) { $bestH = $h; $bestGap = $gapTry; $bestTotal = $total; break }
        }
        if ($bestH -gt 0) { break }
    }
    if ($bestH -le 0) {
        $msg = ('图标太多，按类型归类分区放不下（当前约可放 {0} 个）' -f ($cols * $rows))
        return @{ Ok = $false; Message = $msg; Moves = @(); Info = ''; Legend = @() }
    }

    $moves = New-Object System.Collections.Generic.List[object]
    $legend = New-Object System.Collections.Generic.List[object]
    $col = 0
    foreach ($cat in $nonEmpty) {
        $list = $groups[$cat]
        $cnt = $list.Count
        $color = $script:IconCatColor[$cat]
        $legend.Add([pscustomobject]@{ Name = $cat; Count = $cnt; Color = $color })
        $usedBlocks = [int][Math]::Ceiling($cnt / $bestH)
        for ($j = 0; $j -lt $cnt; $j++) {
            $b = [int][Math]::Floor($j / $bestH)
            $rr = $j % $bestH
            $cc = $col + $b
            $it = $list[$j]
            $tx = [int]$Geo.Ox + $cc * [int]$Geo.StepX
            $ty = [int]$Geo.Oy + $rr * [int]$Geo.StepY
            $moves.Add([pscustomobject]@{
                Idx = $it.Idx; FromX = $it.X; FromY = $it.Y; ToX = $tx; ToY = $ty
                Name = $it.Name; Category = $cat; Color = $color
            })
        }
        $col += $usedBlocks + $bestGap
    }
    if ($k -gt 1) {
        $info = ('共 {0} 个图标，分 {1} 类；每列最多 {2} 个，类与类之间{3}。' -f $n, $k, $bestH, $(if ($bestGap -gt 0) { '空一列' } else { '不空列' }))
    } else {
        $info = ('共 {0} 个图标，只有 1 类；每列最多 {1} 个。' -f $n, $bestH)
    }
    return @{ Ok = $true; Message = ''; Moves = $moves.ToArray(); Info = $info; Legend = $legend.ToArray() }
}

function Get-HeartPolygon {
    $pts = New-Object System.Collections.Generic.List[object]
    $steps = 120
    for ($i = 0; $i -lt $steps; $i++) {
        $t = 2 * [Math]::PI * $i / $steps
        $x = 16 * [Math]::Pow([Math]::Sin($t), 3)
        $y = 13 * [Math]::Cos($t) - 5 * [Math]::Cos(2 * $t) - 2 * [Math]::Cos(3 * $t) - [Math]::Cos(4 * $t)
        $pts.Add([pscustomobject]@{ X = $x / 16.0; Y = -($y + 2.5) / 14.5 })
    }
    return $pts.ToArray()
}

function Get-StarPolygon {
    param([double]$Inner = 0.44)
    $pts = New-Object System.Collections.Generic.List[object]
    for ($k = 0; $k -lt 10; $k++) {
        $ang = (-90.0 + $k * 36.0) * [Math]::PI / 180.0
        if ($k % 2 -eq 0) { $rad = 1.0 } else { $rad = $Inner }
        $pts.Add([pscustomobject]@{ X = [Math]::Cos($ang) * $rad; Y = [Math]::Sin($ang) * $rad })
    }
    return $pts.ToArray()
}

function Test-PointInPolygon {
    param([double]$X, [double]$Y, $Poly)
    $inside = $false
    $n = $Poly.Count
    $j = $n - 1
    for ($i = 0; $i -lt $n; $i++) {
        $xi = [double]$Poly[$i].X; $yi = [double]$Poly[$i].Y
        $xj = [double]$Poly[$j].X; $yj = [double]$Poly[$j].Y
        if ((($yi -gt $Y) -ne ($yj -gt $Y)) -and ($X -lt ($xj - $xi) * ($Y - $yi) / ($yj - $yi) + $xi)) {
            $inside = -not $inside
        }
        $j = $i
    }
    return $inside
}

function Get-DistToPolygon {
    param([double]$X, [double]$Y, $Poly)
    $best = [double]::MaxValue
    $n = $Poly.Count
    $j = $n - 1
    for ($i = 0; $i -lt $n; $i++) {
        $ax = [double]$Poly[$j].X; $ay = [double]$Poly[$j].Y
        $bx = [double]$Poly[$i].X; $by = [double]$Poly[$i].Y
        $dx = $bx - $ax; $dy = $by - $ay
        $len2 = $dx * $dx + $dy * $dy
        $t = 0.0
        if ($len2 -gt 0) { $t = (($X - $ax) * $dx + ($Y - $ay) * $dy) / $len2 }
        if ($t -lt 0) { $t = 0.0 } elseif ($t -gt 1) { $t = 1.0 }
        $px = $ax + $t * $dx; $py = $ay + $t * $dy
        $d = [Math]::Sqrt(($X - $px) * ($X - $px) + ($Y - $py) * ($Y - $py))
        if ($d -lt $best) { $best = $d }
        $j = $i
    }
    return $best
}

# 计算某个图案的 N 个目标格子（按图标摆放顺序返回）
function Get-PatternCells {
    param([string]$Pattern, $Geo, [int]$IconCount)
    $res = @{ Ok = $false; Message = ''; Cells = @() }
    if ($null -eq $Geo -or -not $Geo.Ok) { $res.Message = '读不到桌面图标'; return $res }
    $colCount = [int]$Geo.Cols; $rowCount = [int]$Geo.Rows
    if ($colCount -lt 1 -or $rowCount -lt 1) { $res.Message = '桌面图标网格异常'; return $res }
    if ($IconCount -lt 1) { $res.Message = '桌面上没有图标'; return $res }
    $cap = $colCount * $rowCount
    if ($IconCount -gt $cap) {
        $res.Message = ('图标太多，这个图案最多放得下 {0} 个' -f $cap)
        return $res
    }

    if ($Pattern -eq 'grid') {
        $useRows = [Math]::Min($rowCount, $IconCount)
        if ($useRows -lt 1) { $useRows = 1 }
        $cells = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt $IconCount; $i++) {
            $cells.Add([pscustomobject]@{ C = [int][Math]::Floor($i / $useRows); R = ($i % $useRows) })
        }
        $res.Cells = $cells.ToArray(); $res.Ok = $true
        return $res
    }

    if ($Pattern -eq 'columns') {
        $k = [int][Math]::Ceiling($IconCount / [double]$rowCount)
        if ($k -gt $colCount) { $k = $colCount }
        if ($k -lt 1) { $k = 1 }
        $colPos = @()
        if ($k -eq 1) {
            $colPos = @([int][Math]::Floor(($colCount - 1) / 2))
        } else {
            for ($j = 0; $j -lt $k; $j++) {
                $pos = ConvertTo-RoundInt ($j * ($colCount - 1) / ($k - 1))
                if ($pos -lt 0) { $pos = 0 }
                if ($pos -ge $colCount) { $pos = $colCount - 1 }
                $colPos += $pos
            }
            for ($j = 1; $j -lt $k; $j++) {
                if ($colPos[$j] -le $colPos[$j - 1]) { $colPos[$j] = $colPos[$j - 1] + 1 }
            }
            for ($j = $k - 2; $j -ge 0; $j--) {
                if ($colPos[$j] -ge $colPos[$j + 1]) { $colPos[$j] = $colPos[$j + 1] - 1 }
                if ($colPos[$j] -lt 0) { $colPos[$j] = 0 }
            }
        }
        $base = [int][Math]::Floor($IconCount / $k)
        $rem = $IconCount % $k
        $cells = New-Object System.Collections.Generic.List[object]
        for ($j = 0; $j -lt $k; $j++) {
            $cnt = $base
            if ($j -lt $rem) { $cnt++ }
            $cc = [int]$colPos[$j]
            for ($i = 0; $i -lt $cnt; $i++) {
                # 每栏从上往下铺满
                $cells.Add([pscustomobject]@{ C = $cc; R = $i })
            }
        }
        $res.Cells = $cells.ToArray(); $res.Ok = $true
        return $res
    }

    if ($Pattern -eq 'diagonal') {
        # 满屏斜向平行条纹（左上到右下方向）：条纹间距让条纹上的格子数接近图标数
        $total = $colCount * $rowCount
        $step = ConvertTo-RoundInt ($total / [double]$IconCount)
        if ($step -lt 1) { $step = 1 }
        $all = New-Object System.Collections.Generic.List[object]
        for ($rr = 0; $rr -lt $rowCount; $rr++) {
            for ($cc = 0; $cc -lt $colCount; $cc++) {
                $d = $cc - $rr
                $mres = $d % $step
                if ($mres -lt 0) { $mres += $step }
                $prio = [Math]::Min($mres, $step - $mres)
                $all.Add([pscustomobject]@{ C = $cc; R = $rr; Prio = $prio })
            }
        }
        $chosen = New-Object System.Collections.Generic.List[object]
        $onLine = @($all | Where-Object { $_.Prio -eq 0 } | Sort-Object @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
        if ($onLine.Count -ge $IconCount) {
            # 条纹格子多了：按行优先顺序均匀采样
            $m = $onLine.Count
            for ($i = 0; $i -lt $IconCount; $i++) {
                $pos = [int][Math]::Floor(($i + 0.5) * $m / $IconCount)
                if ($pos -ge $m) { $pos = $m - 1 }
                $chosen.Add($onLine[$pos])
            }
        } else {
            foreach ($x in $onLine) { $chosen.Add($x) }
            # 不够的：从紧邻条纹的格子开始，按行均匀分散补满
            $need = $IconCount - $chosen.Count
            $rest = @($all | Where-Object { $_.Prio -gt 0 } | Sort-Object @{ Expression = { $_.Prio } }, @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
            if ($need -gt 0) {
                $near = @()
                foreach ($x in $rest) {
                    if ($x.Prio -eq 1) { $near += $x } else { break }
                }
                if ($near.Count -ge $need) {
                    for ($i = 0; $i -lt $need; $i++) {
                        $pos = [int][Math]::Floor(($i + 0.5) * $near.Count / $need)
                        if ($pos -ge $near.Count) { $pos = $near.Count - 1 }
                        $chosen.Add($near[$pos])
                    }
                } else {
                    foreach ($x in $rest) {
                        if ($need -le 0) { break }
                        $chosen.Add($x)
                        $need--
                    }
                }
            }
        }
        $cells = @($chosen | Sort-Object @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
        $res.Cells = $cells; $res.Ok = $true
        return $res
    }

    if ($Pattern -eq 'ring') {
        # 像素坐标里画真正的圆：圆心在网格中心，从外环向内、每环顺时针排
        $sx = [double]$Geo.StepX; $sy = [double]$Geo.StepY
        $gridW = $colCount * $sx; $gridH = $rowCount * $sy
        $cx = [double]$Geo.Ox + $gridW / 2.0
        $cy = [double]$Geo.Oy + $gridH / 2.0
        $rMax = [Math]::Min($gridW / 2.0, $gridH / 2.0)
        $minStep = [Math]::Min($sx, $sy)
        $tol = 0.52 * $minStep
        $ringStep = 0.82 * $minStep

        $all = New-Object System.Collections.Generic.List[object]
        for ($rr = 0; $rr -lt $rowCount; $rr++) {
            for ($cc = 0; $cc -lt $colCount; $cc++) {
                $px = [double]$Geo.Ox + $cc * $sx + $sx / 2.0
                $py = [double]$Geo.Oy + $rr * $sy + $sy / 2.0
                $dx = $px - $cx; $dy = $py - $cy
                $d = [Math]::Sqrt($dx * $dx + $dy * $dy)
                $ang = [Math]::Atan2($dx, -$dy)   # 0 在正上方，顺时针递增
                if ($ang -lt 0) { $ang += 2 * [Math]::PI }
                $all.Add([pscustomobject]@{ C = $cc; R = $rr; D = $d; Ang = $ang; Used = $false })
            }
        }
        $picked = New-Object System.Collections.Generic.List[object]
        $rad = $rMax
        while ($rad -ge -$tol -and $picked.Count -lt $IconCount) {
            $band = @($all | Where-Object { (-not $_.Used) -and ([Math]::Abs($_.D - $rad) -le $tol) } | Sort-Object Ang)
            foreach ($b in $band) {
                if ($picked.Count -ge $IconCount) { break }
                $b.Used = $true
                $picked.Add($b)
            }
            $rad -= $ringStep
        }
        if ($picked.Count -lt $IconCount) {
            $rest = @($all | Where-Object { -not $_.Used } | Sort-Object @{ Expression = { $_.D } }, @{ Expression = { $_.Ang } })
            foreach ($b in $rest) {
                if ($picked.Count -ge $IconCount) { break }
                $b.Used = $true
                $picked.Add($b)
            }
        }
        $cells = New-Object System.Collections.Generic.List[object]
        foreach ($b in $picked) { $cells.Add([pscustomobject]@{ C = $b.C; R = $b.R }) }
        $res.Cells = $cells.ToArray(); $res.Ok = $true
        return $res
    }

    if ($Pattern -eq 'diamond' -or $Pattern -eq 'star' -or $Pattern -eq 'heart') {
        $poly = $null
        if ($Pattern -eq 'star') { $poly = Get-StarPolygon -Inner 0.44 }
        elseif ($Pattern -eq 'heart') { $poly = Get-HeartPolygon }

        # 统计某个缩放比例下落在图案里的格子数
        $countAt = {
            param([double]$scale)
            $cnt = 0
            for ($ir = 0; $ir -lt $rowCount; $ir++) {
                $ny0 = (2.0 * $ir + 1.0) / $rowCount - 1.0
                $ny = $ny0 / $scale
                for ($ic = 0; $ic -lt $colCount; $ic++) {
                    $nx0 = (2.0 * $ic + 1.0) / $colCount - 1.0
                    $nx = $nx0 / $scale
                    if ($Pattern -eq 'diamond') {
                        if (([Math]::Abs($nx0) + [Math]::Abs($ny0)) -le ($scale + 0.000001)) { $cnt++ }
                    } elseif (Test-PointInPolygon -X $nx -Y $ny -Poly $poly) { $cnt++ }
                }
            }
            return $cnt
        }

        # 图案铺满时格子比图标多：等比缩小图案，直到图案内的格子不超过图标数
        $bestS = 1.0
        $cFull = [int](& $countAt 1.0)
        if ($cFull -gt $IconCount) {
            $lo = 0.05; $hi = 1.0
            $cLo = [int](& $countAt $lo)
            if ($cLo -le $IconCount) {
                for ($iter = 0; $iter -lt 10; $iter++) {
                    $mid = ($lo + $hi) / 2.0
                    $cm = [int](& $countAt $mid)
                    if ($cm -le $IconCount) { $lo = $mid } else { $hi = $mid }
                }
                $bestS = $lo
            } else {
                $bestS = 0.0
            }
        }

        $inside = New-Object System.Collections.Generic.List[object]
        if ($bestS -le 0.0) {
            # 图标极少：直接取最靠近中心的 N 个格子
            $allNear = New-Object System.Collections.Generic.List[object]
            for ($rr = 0; $rr -lt $rowCount; $rr++) {
                $ny = (2.0 * $rr + 1.0) / $rowCount - 1.0
                for ($cc = 0; $cc -lt $colCount; $cc++) {
                    $nx = (2.0 * $cc + 1.0) / $colCount - 1.0
                    $allNear.Add([pscustomobject]@{ C = $cc; R = $rr; D = ($nx * $nx + $ny * $ny) })
                }
            }
            $sortedNear = @($allNear | Sort-Object @{ Expression = { $_.D } }, @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
            for ($i = 0; $i -lt $IconCount -and $i -lt $sortedNear.Count; $i++) {
                $inside.Add([pscustomobject]@{ C = $sortedNear[$i].C; R = $sortedNear[$i].R })
            }
        } else {
            $outside = New-Object System.Collections.Generic.List[object]
            for ($rr = 0; $rr -lt $rowCount; $rr++) {
                $ny0 = (2.0 * $rr + 1.0) / $rowCount - 1.0
                $ny = $ny0 / $bestS
                for ($cc = 0; $cc -lt $colCount; $cc++) {
                    $nx0 = (2.0 * $cc + 1.0) / $colCount - 1.0
                    $nx = $nx0 / $bestS
                    $hit = $false
                    $dist = 0.0
                    if ($Pattern -eq 'diamond') {
                        $score = [Math]::Abs($nx0) + [Math]::Abs($ny0)
                        $hit = ($score -le ($bestS + 0.000001))
                        $dist = $score - $bestS
                    } else {
                        $hit = Test-PointInPolygon -X $nx -Y $ny -Poly $poly
                        if (-not $hit) { $dist = (Get-DistToPolygon -X $nx -Y $ny -Poly $poly) * $bestS }
                    }
                    if ($hit) {
                        $inside.Add([pscustomobject]@{ C = $cc; R = $rr })
                    } else {
                        $ang = [Math]::Atan2($ny0, $nx0)
                        $outside.Add([pscustomobject]@{ C = $cc; R = $rr; Dist = $dist; Ang = $ang })
                    }
                }
            }
            # 还差几个图标：把最贴近轮廓的外围格子补进来（内部保持实心，不挖洞）；
            # 同一距离档里按绕中心的角度等距挑，避免总往上方或一侧堆
            $need = $IconCount - $inside.Count
            if ($need -gt 0) {
                $outSorted = @($outside | Sort-Object @{ Expression = { $_.Dist } })
                if ($need -gt $outSorted.Count) { $need = $outSorted.Count }
                $thresh = [double]$outSorted[$need - 1].Dist
                $deepList = New-Object System.Collections.Generic.List[object]
                $tierList = New-Object System.Collections.Generic.List[object]
                foreach ($x in $outside) {
                    if ($x.Dist -lt ($thresh - 1e-6)) { $deepList.Add($x) }
                    elseif ([Math]::Abs($x.Dist - $thresh) -le 1e-6) { $tierList.Add($x) }
                }
                foreach ($x in $deepList) {
                    $inside.Add([pscustomobject]@{ C = $x.C; R = $x.R })
                }
                $k2 = $need - $deepList.Count
                if ($k2 -gt 0) {
                    $tierAng = @($tierList | Sort-Object @{ Expression = { $_.Ang } }, @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
                    $m = $tierAng.Count
                    for ($j = 0; $j -lt $k2 -and $j -lt $m; $j++) {
                        $pos = [int][Math]::Floor(($j + 0.5) * $m / $k2)
                        if ($pos -ge $m) { $pos = $m - 1 }
                        $inside.Add([pscustomobject]@{ C = $tierAng[$pos].C; R = $tierAng[$pos].R })
                    }
                }
            }
        }
        if ($inside.Count -lt $IconCount) { $res.Message = '这个图案在当前桌面上放不下图标'; return $res }
        $cells = @($inside | Sort-Object @{ Expression = { $_.R } }, @{ Expression = { $_.C } })
        $res.Cells = $cells; $res.Ok = $true
        return $res
    }

    $res.Message = '未知的图案'
    return $res
}

function New-PatternArrangePlan {
    param($Geo, [string]$Pattern)
    $failInfo = @{ Ok = $false; Message = ''; Moves = @(); Info = ''; Legend = @() }
    if ($null -eq $Geo -or -not $Geo.Ok) { $failInfo.Message = '读不到桌面图标'; return $failInfo }
    $items = @($Geo.Items)
    $n = $items.Count
    if ($n -lt 1) { $failInfo.Message = '桌面上没有图标'; return $failInfo }
    $cres = Get-PatternCells -Pattern $Pattern -Geo $Geo -IconCount $n
    if (-not $cres.Ok) { $failInfo.Message = $cres.Message; return $failInfo }
    $cells = @($cres.Cells)
    if ($cells.Count -lt $n) { $failInfo.Message = '这个图案放不下当前所有图标'; return $failInfo }

    $moves = New-Object System.Collections.Generic.List[object]
    $accent = $script:C.Accent
    for ($i = 0; $i -lt $n; $i++) {
        $it = $items[$i]
        $cell = $cells[$i]
        $tx = [int]$Geo.Ox + [int]$cell.C * [int]$Geo.StepX
        $ty = [int]$Geo.Oy + [int]$cell.R * [int]$Geo.StepY
        $moves.Add([pscustomobject]@{
            Idx = $it.Idx; FromX = $it.X; FromY = $it.Y; ToX = $tx; ToY = $ty
            Name = $it.Name; Category = $it.Category; Color = $accent
        })
    }
    $pname = $Pattern
    $pdesc = ''
    foreach ($pdef in $script:IconPatternList) {
        if ($pdef.Key -eq $Pattern) { $pname = $pdef.Name; $pdesc = $pdef.Desc }
    }
    $info = ('共 {0} 个图标，摆成「{1}」图案。' -f $n, $pname)
    return @{ Ok = $true; Message = ''; Moves = $moves.ToArray(); Info = $info; Desc = $pdesc; Legend = @() }
}

# 把图标摆到目标位置：目标格可能被还没挪走的图标占着，所以要重读校验、多轮重试
function Invoke-DeskIconMoves {
    param($Moves)
    $result = @{ Ok = $false; Moved = 0; Left = 0; Message = '' }
    if ($null -eq $Moves) { $result.Ok = $true; return $result }
    $plan = $Moves
    if (-not ($plan -is [array])) {
        $tmp = New-Object System.Collections.Generic.List[object]
        foreach ($x in $plan) { $tmp.Add($x) }
        $plan = $tmp.ToArray()
    }
    if ($plan.Count -eq 0) { $result.Ok = $true; return $result }
    if (-not (Initialize-DeskIconGrid)) { $result.Message = '无法加载桌面图标接口'; return $result }
    $result.Moved = @($plan | Where-Object { $_.FromX -ne $_.ToX -or $_.FromY -ne $_.ToY }).Count

    $left = 0
    for ($round = 0; $round -lt 8; $round++) {
        $cur = @{}
        foreach ($line in [DeskIconGrid]::ReadPositions()) {
            $p = $line -split "`t"
            if ($p.Count -ge 3) { $cur[[int]$p[0]] = [pscustomobject]@{ X = [int]$p[1]; Y = [int]$p[2] } }
        }
        if ($cur.Count -eq 0) { $result.Message = '找不到桌面图标列表'; return $result }
        $pending = 0
        foreach ($m in $plan) {
            $now = $cur[$m.Idx]
            if ($null -eq $now) { continue }
            if ($now.X -ne $m.ToX -or $now.Y -ne $m.ToY) {
                [DeskIconGrid]::SetPosition($m.Idx, $m.ToX, $m.ToY)
                $pending++
            }
        }
        if ($pending -eq 0) { $left = 0; break }
        Start-Sleep -Milliseconds 320
        [DeskIconGrid]::Redraw()
        Start-Sleep -Milliseconds 220
        $left = $pending
    }
    if ($left -gt 0) {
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
    }
    $result.Left = $left
    $result.Ok = ($left -eq 0)
    if ($left -gt 0) { $result.Message = ('{0} 个图标未能到位' -f $left) }
    return $result
}

# 整理桌面图标弹窗：选模式 → 预览 → 应用 / 撤销上次整理
function Show-ArrangeDialog {
    param($Owner)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = '整理桌面图标'
    $dlg.ClientSize      = New-Object System.Drawing.Size(660, 592)
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox     = $false
    $dlg.MinimizeBox     = $false
    $dlg.StartPosition   = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.BackColor       = $script:C.Card
    $dlg.Font            = New-UiFont 9
    $dlg.TopMost         = $true
    $dlgIcon = Get-AppIcon -Size 32
    if ($dlgIcon) { $dlg.Icon = $dlgIcon }

    $title = New-Object System.Windows.Forms.Label
    $title.Text      = '整理桌面图标'
    $title.Font      = New-UiFont 13 ([System.Drawing.FontStyle]::Bold)
    $title.ForeColor = $script:C.Text
    $title.Location  = New-Object System.Drawing.Point(24, 16)
    $title.Size      = New-Object System.Drawing.Size(420, 30)
    $dlg.Controls.Add($title)

    $sub = New-Object System.Windows.Forms.Label
    $sub.Text      = '只移动桌面图标的位置，不改动任何文件，也不会增删图标。'
    $sub.Font      = New-UiFont 9
    $sub.ForeColor = $script:C.Sub
    $sub.Location  = New-Object System.Drawing.Point(24, 48)
    $sub.Size      = New-Object System.Drawing.Size(612, 22)
    $dlg.Controls.Add($sub)

    $rbGroup = New-Object System.Windows.Forms.RadioButton
    $rbGroup.Text      = '按类型归类分区'
    $rbGroup.AutoSize  = $true
    $rbGroup.Location  = New-Object System.Drawing.Point(24, 86)
    $rbGroup.ForeColor = $script:C.Text
    $rbGroup.Checked   = $true
    $dlg.Controls.Add($rbGroup)

    $rbPattern = New-Object System.Windows.Forms.RadioButton
    $rbPattern.Text      = '按图案排列'
    $rbPattern.AutoSize  = $true
    $rbPattern.Location  = New-Object System.Drawing.Point(210, 86)
    $rbPattern.ForeColor = $script:C.Text
    $dlg.Controls.Add($rbPattern)

    $cbPattern = New-Object System.Windows.Forms.ComboBox
    $cbPattern.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cbPattern.Location      = New-Object System.Drawing.Point(318, 83)
    $cbPattern.Size          = New-Object System.Drawing.Size(150, 24)
    $cbPattern.Font          = New-UiFont 9
    $cbPattern.Enabled       = $false
    foreach ($pdef in $script:IconPatternList) { [void]$cbPattern.Items.Add($pdef.Name) }
    $cbPattern.SelectedIndex = 0
    $dlg.Controls.Add($cbPattern)

    $preview = New-Object System.Windows.Forms.Panel
    $preview.Location    = New-Object System.Drawing.Point(24, 122)
    $preview.Size        = New-Object System.Drawing.Size(612, 298)
    $preview.BackColor   = [System.Drawing.Color]::FromArgb(246, 248, 251)
    $preview.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $preview.Add_Paint({
        param($s, $e)
        try {
            $g = $e.Graphics
            $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
            $pw = [int]$s.Width; $ph = [int]$s.Height
            $st = $script:ArrangeDialogState
            if ($null -eq $st) { return }
            $geo = $st.Geo
            if ($null -eq $geo -or -not $geo.Ok) { return }
            $cw = [double]$geo.ClientW; $ch = [double]$geo.ClientH
            if ($cw -le 0 -or $ch -le 0) { return }
            $pad = 14.0
            $scale = [Math]::Min(($pw - 2 * $pad) / $cw, ($ph - 2 * $pad) / $ch)
            if ($scale -le 0) { return }
            $offX = ($pw - $cw * $scale) / 2.0
            $offY = ($ph - $ch * $scale) / 2.0
            $deskBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 233, 244))
            $g.FillRectangle($deskBrush, [single]$offX, [single]$offY, [single]($cw * $scale), [single]($ch * $scale))
            $deskBrush.Dispose()
            $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(203, 213, 225), 1)
            $g.DrawRectangle($pen, [single]$offX, [single]$offY, [single]($cw * $scale), [single]($ch * $scale))
            $pen.Dispose()

            $plan = $st.Plan
            if ($null -eq $plan -or -not $plan.Ok) { return }
            $sx = [double]$geo.StepX * $scale; $sy = [double]$geo.StepY * $scale
            $dia = [Math]::Max(4.0, [Math]::Min($sx, $sy) * 0.52)
            $rad = $dia / 2.0
            $lastColor = $null
            $brush = $null
            foreach ($m in $plan.Moves) {
                $col = $m.Color
                if ($null -eq $col) { $col = $script:C.Accent }
                if ($null -eq $lastColor -or $col -ne $lastColor) {
                    if ($brush) { $brush.Dispose() }
                    $brush = New-Object System.Drawing.SolidBrush($col)
                    $lastColor = $col
                }
                $cx = $offX + (([double]$m.ToX + [double]$geo.StepX / 2.0) * $scale)
                $cy = $offY + (([double]$m.ToY + [double]$geo.StepY / 2.0) * $scale)
                $g.FillEllipse($brush, [single]($cx - $rad), [single]($cy - $rad), [single]$dia, [single]$dia)
            }
            if ($brush) { $brush.Dispose() }
        } catch { }
    })
    $dlg.Controls.Add($preview)

    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Location  = New-Object System.Drawing.Point(24, 430)
    $lblInfo.Size      = New-Object System.Drawing.Size(612, 52)
    $lblInfo.Font      = New-UiFont 9.5
    $lblInfo.ForeColor = $script:C.Text
    $lblInfo.BackColor = [System.Drawing.Color]::Transparent
    $dlg.Controls.Add($lblInfo)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Location  = New-Object System.Drawing.Point(24, 492)
    $lblStatus.Size      = New-Object System.Drawing.Size(612, 22)
    $lblStatus.Font      = New-UiFont 9
    $lblStatus.ForeColor = $script:C.Sub
    $lblStatus.BackColor = [System.Drawing.Color]::Transparent
    $dlg.Controls.Add($lblStatus)

    $btnApply = New-FlatButton -Text '应用排列' -Width 120 -Primary
    $btnApply.Location = New-Object System.Drawing.Point(512, 532)
    $dlg.Controls.Add($btnApply)

    $btnUndo = New-FlatButton -Text '撤销上次整理' -Width 124
    $btnUndo.Location = New-Object System.Drawing.Point(374, 532)
    $btnUndo.Enabled  = ($null -ne $script:LastIconArrangeUndo)
    $dlg.Controls.Add($btnUndo)

    $btnClose = New-FlatButton -Text '关闭' -Width 84
    $btnClose.Location     = New-Object System.Drawing.Point(280, 532)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnClose)
    $dlg.CancelButton = $btnClose

    $script:ArrangeDialogState = @{ Geo = $null; Mode = 'group'; Pattern = 'grid'; Plan = $null; Desc = '' }

    function Update-ArrangePreview {
        $st = $script:ArrangeDialogState
        $geo = $st.Geo
        if ($null -eq $geo -or -not $geo.Ok) {
            $plan = @{ Ok = $false; Message = $(if ($geo -and $geo.Message) { $geo.Message } else { '读不到桌面图标' }); Moves = @(); Info = ''; Legend = @(); Desc = '' }
        } elseif ($st.Mode -eq 'group') {
            $plan = New-GroupArrangePlan -Geo $geo
        } else {
            $plan = New-PatternArrangePlan -Geo $geo -Pattern $st.Pattern
        }
        $st.Plan = $plan
        $lblStatus.Text = ''
        $lblStatus.ForeColor = $script:C.Sub
        if ($plan.Ok) {
            $btnApply.Enabled = $true
            $text = $plan.Info
            $legendParts = @()
            foreach ($lg in $plan.Legend) { $legendParts += ('{0} {1}' -f $lg.Name, $lg.Count) }
            if ($legendParts.Count -gt 0) {
                $text = $text + [Environment]::NewLine + ($legendParts -join ' · ')
            } elseif ($st.Mode -eq 'pattern' -and $plan.Desc) {
                $text = $text + [Environment]::NewLine + $plan.Desc
            }
            $lblInfo.Text = $text
        } else {
            $btnApply.Enabled = $false
            $lblInfo.Text = ''
            $lblStatus.ForeColor = $script:C.Danger
            $lblStatus.Text = $plan.Message
        }
        $preview.Invalidate()
    }

    $rbGroup.Add_CheckedChanged({
        if ($rbGroup.Checked) {
            $script:ArrangeDialogState.Mode = 'group'
            $cbPattern.Enabled = $false
            Update-ArrangePreview
        }
    })
    $rbPattern.Add_CheckedChanged({
        if ($rbPattern.Checked) {
            $script:ArrangeDialogState.Mode = 'pattern'
            $cbPattern.Enabled = $true
            Update-ArrangePreview
        }
    })
    $cbPattern.Add_SelectedIndexChanged({
        if ($cbPattern.SelectedIndex -ge 0 -and $cbPattern.SelectedIndex -lt $script:IconPatternList.Count) {
            $script:ArrangeDialogState.Pattern = $script:IconPatternList[$cbPattern.SelectedIndex].Key
            if ($rbPattern.Checked) { Update-ArrangePreview }
        }
    })

    $btnApply.Add_Click({
        $st = $script:ArrangeDialogState
        if ($null -eq $st.Plan -or -not $st.Plan.Ok) { return }
        $moves = @($st.Plan.Moves)
        if ($moves.Count -eq 0) {
            $lblStatus.ForeColor = $script:C.Sub
            $lblStatus.Text = '桌面上没有可排列的图标。'
            return
        }
        $needMove = @($moves | Where-Object { $_.FromX -ne $_.ToX -or $_.FromY -ne $_.ToY }).Count

        $undo = @()
        foreach ($m in $moves) {
            if ($m.FromX -ne $m.ToX -or $m.FromY -ne $m.ToY) {
                $undo += [pscustomobject]@{ Idx = $m.Idx; X = $m.FromX; Y = $m.FromY; Name = $m.Name }
            }
        }
        $dlg.UseWaitCursor = $true
        $btnApply.Enabled = $false
        $btnUndo.Enabled = $false
        $lblInfo.Text = ''
        $lblStatus.ForeColor = $script:C.Sub
        $lblStatus.Text = '正在排列桌面图标…'
        [System.Windows.Forms.Application]::DoEvents()

        $ok = $false; $msg = ''
        try {
            $res = Invoke-DeskIconMoves -Moves $moves
            if ($res.Ok) { $ok = $true } else { $msg = [string]$res.Message }
        } catch {
            $ok = $false; $msg = $_.Exception.Message
        } finally {
            $dlg.UseWaitCursor = $false
        }
        # 只要动过图标就记下撤销快照（哪怕只动了一部分，也能撤回去）
        if ($undo.Count -gt 0 -and $needMove -gt 0) { $script:LastIconArrangeUndo = $undo }
        elseif ($needMove -eq 0) { $script:LastIconArrangeUndo = $null }

        $script:ArrangeDialogState.Geo = Get-DesktopIconGeo
        Update-ArrangePreview
        if ($ok) {
            $lblStatus.ForeColor = $script:C.Good
            if ($needMove -gt 0) { $lblStatus.Text = ('已排列 {0} 个图标。' -f $needMove) }
            else { $lblStatus.Text = '图标已经排好了，无需移动。' }
        } else {
            $lblStatus.ForeColor = $script:C.Danger
            $lblStatus.Text = '排列失败：' + $msg
        }
        $btnUndo.Enabled = ($null -ne $script:LastIconArrangeUndo)
        $btnApply.Enabled = ($st.Plan -and $st.Plan.Ok)
    })

    $btnUndo.Add_Click({
        $undoRaw = $script:LastIconArrangeUndo
        if ($null -eq $undoRaw) { $undo = @() } else { $undo = @($undoRaw) }
        if ($undo.Count -eq 0) {
            $btnUndo.Enabled = $false
            $lblStatus.ForeColor = $script:C.Sub
            $lblStatus.Text = '没有可撤销的整理记录。'
            return
        }
        $dlg.UseWaitCursor = $true
        $btnUndo.Enabled = $false
        $btnApply.Enabled = $false
        $lblStatus.ForeColor = $script:C.Sub
        $lblStatus.Text = '正在撤销上次整理…'
        [System.Windows.Forms.Application]::DoEvents()

        $ok = $false; $msg = ''; $missing = 0; $matched = 0
        try {
            $geo = Get-DesktopIconGeo
            if (-not $geo.Ok) {
                $msg = $(if ($geo.Message) { $geo.Message } else { '读不到桌面图标' })
            } else {
                $byName = @{}
                foreach ($it in $geo.Items) {
                    $k = $it.Name.ToLowerInvariant()
                    if (-not $byName.ContainsKey($k)) { $byName[$k] = $it }
                }
                $moves = New-Object System.Collections.Generic.List[object]
                foreach ($u in $undo) {
                    $k = [string]$u.Name
                    if ($null -eq $k) { $k = '' }
                    $k = $k.ToLowerInvariant()
                    $it = $null
                    if ($k -and $byName.ContainsKey($k)) { $it = $byName[$k] }
                    if ($null -eq $it) { $missing++; continue }
                    $matched++
                    if ($it.X -eq $u.X -and $it.Y -eq $u.Y) { continue }
                    $moves.Add([pscustomobject]@{
                        Idx = $it.Idx; FromX = $it.X; FromY = $it.Y; ToX = [int]$u.X; ToY = [int]$u.Y
                        Name = $it.Name; Category = $it.Category; Color = $script:C.Sub
                    })
                }
                if ($matched -eq 0) {
                    $msg = '上次整理过的图标已不在桌面上，无法撤销'
                } elseif ($moves.Count -eq 0) {
                    $ok = $true
                } else {
                    $res = Invoke-DeskIconMoves -Moves $moves.ToArray()
                    $ok = [bool]$res.Ok
                    if (-not $ok) { $msg = [string]$res.Message }
                }
            }
        } catch {
            $ok = $false; $msg = $_.Exception.Message
        } finally {
            $dlg.UseWaitCursor = $false
        }
        if ($ok -or $matched -eq 0) { $script:LastIconArrangeUndo = $null }

        $script:ArrangeDialogState.Geo = Get-DesktopIconGeo
        Update-ArrangePreview
        $btnUndo.Enabled = ($null -ne $script:LastIconArrangeUndo)
        $btnApply.Enabled = ($script:ArrangeDialogState.Plan -and $script:ArrangeDialogState.Plan.Ok)
        if ($ok) {
            $lblStatus.ForeColor = $script:C.Good
            if ($missing -gt 0) { $lblStatus.Text = ('已撤销上次整理（{0} 个图标后来消失了，已跳过）。' -f $missing) }
            else { $lblStatus.Text = '已撤销上次整理，图标回到整理前的位置。' }
        } else {
            $lblStatus.ForeColor = $script:C.Danger
            $lblStatus.Text = '撤销失败：' + $msg
        }
    })

    # 打开时先读一次桌面布局，算好预览
    $script:ArrangeDialogState.Geo = Get-DesktopIconGeo
    Update-ArrangePreview
    [void]$dlg.ShowDialog($Owner)
    $dlg.Dispose()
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
    $form.MinimumSize      = New-Object System.Drawing.Size(1000, 600)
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

    $btnRestore = New-FlatButton -Text '恢复默认勾选' -Width 86
    $btnRestore.Location = New-Object System.Drawing.Point(814, 13)
    $toolbar.Controls.Add($btnRestore)

    $btnInvert = New-FlatButton -Text '反选' -Width 56
    $btnInvert.Location = New-Object System.Drawing.Point(750, 13)
    $toolbar.Controls.Add($btnInvert)

    $btnNone = New-FlatButton -Text '全不选' -Width 64
    $btnNone.Location = New-Object System.Drawing.Point(678, 13)
    $toolbar.Controls.Add($btnNone)

    $btnAll = New-FlatButton -Text '全选' -Width 56
    $btnAll.Location = New-Object System.Drawing.Point(614, 13)
    $toolbar.Controls.Add($btnAll)

    $btnArrange = New-FlatButton -Text '整理图标' -Width 76
    $btnArrange.Location = New-Object System.Drawing.Point(908, 13)
    $toolbar.Controls.Add($btnArrange)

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
    $btnArrange.Add_Click({ Show-ArrangeDialog -Owner $form })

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
