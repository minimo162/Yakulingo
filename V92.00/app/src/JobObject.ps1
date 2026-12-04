# JobObject.ps1 — Win32 Job Object・HWND 前面化・スリープ（時刻ジャンプ）検知ヘルパ。

$script:YakuJobObjectHandle = [IntPtr]::Zero

function Initialize-YakuNativeTypes {
    if ('YakuLingo92.Native.Win32' -as [type]) { return }
    Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
namespace YakuLingo92.Native {
  [StructLayout(LayoutKind.Sequential)] public struct IO_COUNTERS { public UInt64 ReadOperationCount, WriteOperationCount, OtherOperationCount, ReadTransferCount, WriteTransferCount, OtherTransferCount; }
  [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_BASIC_LIMIT_INFORMATION { public Int64 PerProcessUserTimeLimit, PerJobUserTimeLimit; public UInt32 LimitFlags; public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize; public UInt32 ActiveProcessLimit; public UIntPtr Affinity; public UInt32 PriorityClass, SchedulingClass; }
  [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION { public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation; public IO_COUNTERS IoInfo; public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed; }
  public static class Win32 {
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] public static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string lpName);
    [DllImport("kernel32.dll", SetLastError=true)] public static extern bool SetInformationJobObject(IntPtr hJob, int infoClass, IntPtr lpJobObjectInfo, uint cbJobObjectInfoLength);
    [DllImport("kernel32.dll", SetLastError=true)] public static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);
    [DllImport("kernel32.dll")] public static extern IntPtr GetCurrentProcess();
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc cb, IntPtr lParam);
    public static IntPtr[] FindTopWindows(string titlePrefix, string className) {
      var list = new List<IntPtr>();
      EnumWindows(delegate(IntPtr h, IntPtr l) {
        if (!IsWindowVisible(h) && !IsIconic(h)) return true;
        var sb = new StringBuilder(512); GetWindowText(h, sb, 512);
        var cls = new StringBuilder(256); GetClassName(h, cls, 256);
        string t = sb.ToString();
        if (titlePrefix != null && !t.StartsWith(titlePrefix, StringComparison.OrdinalIgnoreCase)) return true;
        if (className != null && cls.ToString() != className) return true;
        list.Add(h); return true;
      }, IntPtr.Zero);
      return list.ToArray();
    }
  }
}
"@
}

function Initialize-YakuJobObject {
    # 親 PowerShell が異常終了しても UI 窓・補助ワーカーを孤児にしない（KILL_ON_JOB_CLOSE）。
    try {
        Initialize-YakuNativeTypes
        $hJob = [YakuLingo92.Native.Win32]::CreateJobObject([IntPtr]::Zero, $null)
        if ($hJob -eq [IntPtr]::Zero) { throw "CreateJobObject failed. Win32=$([Runtime.InteropServices.Marshal]::GetLastWin32Error())" }
        $info = New-Object YakuLingo92.Native.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        $info.BasicLimitInformation.LimitFlags = 0x2000
        $size = [Runtime.InteropServices.Marshal]::SizeOf($info)
        $ptr = [Runtime.InteropServices.Marshal]::AllocHGlobal($size)
        try {
            [Runtime.InteropServices.Marshal]::StructureToPtr($info, $ptr, $false)
            if (-not [YakuLingo92.Native.Win32]::SetInformationJobObject($hJob, 9, $ptr, [uint32]$size)) { throw "SetInformationJobObject failed." }
        } finally { [Runtime.InteropServices.Marshal]::FreeHGlobal($ptr) }
        if (-not [YakuLingo92.Native.Win32]::AssignProcessToJobObject($hJob, [YakuLingo92.Native.Win32]::GetCurrentProcess())) { throw "AssignProcessToJobObject failed." }
        $script:YakuJobObjectHandle = $hJob
        return $true
    } catch {
        Write-YakuLog ("Job Object を設定できませんでした: " + $_.Exception.Message) 'WARN'
        return $false
    }
}

function Show-YakuWindow {
    # [IntPtr]::Zero は非空オブジェクトとして $true になるため必ず明示比較する（METHODS.md）。
    param([IntPtr]$Hwnd)
    if ($Hwnd -eq [IntPtr]::Zero) { return $false }
    Initialize-YakuNativeTypes
    [void][YakuLingo92.Native.Win32]::ShowWindow($Hwnd, 9)   # SW_RESTORE
    return [YakuLingo92.Native.Win32]::SetForegroundWindow($Hwnd)
}

function Find-YakuWindowByTitle {
    param([string]$TitlePrefix)
    Initialize-YakuNativeTypes
    $handles = @([YakuLingo92.Native.Win32]::FindTopWindows($TitlePrefix, 'Chrome_WidgetWin_1'))
    foreach ($h in $handles) { if ($h -ne [IntPtr]::Zero) { return $h } }
    return [IntPtr]::Zero
}

function Find-YakuWindowByProcessIds {
    param([int[]]$ProcessIds)
    Initialize-YakuNativeTypes
    foreach ($h in @([YakuLingo92.Native.Win32]::FindTopWindows($null, 'Chrome_WidgetWin_1'))) {
        if ($h -eq [IntPtr]::Zero) { continue }
        [uint32]$procId = 0
        [void][YakuLingo92.Native.Win32]::GetWindowThreadProcessId($h, [ref]$procId)
        if ($ProcessIds -contains [int]$procId) { return $h }
    }
    return [IntPtr]::Zero
}

# ---------------------------------------------------------------- スリープ（時刻ジャンプ）補正

function New-YakuDeadline {
    # deadlineUtc と前回観測時刻を持つ。45 秒超の UtcNow ジャンプはスリープ復帰とみなし期限を延長する。
    param([Parameter(Mandatory=$true)][double]$Seconds)
    $now = [DateTime]::UtcNow
    return @{ DeadlineUtc = $now.AddSeconds($Seconds); LastUtc = $now; JumpSeconds = 0.0 }
}

function Test-YakuDeadlineExpired {
    param([Parameter(Mandatory=$true)][hashtable]$Deadline, [double]$JumpThresholdSeconds = 45, [double]$ExpectedTickSeconds = 0)
    $now = [DateTime]::UtcNow
    $delta = ($now - [DateTime]$Deadline.LastUtc).TotalSeconds
    if ($delta -gt ($JumpThresholdSeconds + $ExpectedTickSeconds)) {
        $jump = $delta - $ExpectedTickSeconds
        $Deadline.DeadlineUtc = ([DateTime]$Deadline.DeadlineUtc).AddSeconds($jump)
        $Deadline.JumpSeconds = [double]$Deadline.JumpSeconds + $jump
        Write-YakuLog ("時刻ジャンプ（スリープ復帰）を検知しました。期限を {0:N0} 秒延長します。" -f $jump) 'WARN'
    }
    $Deadline.LastUtc = $now
    return ($now -gt [DateTime]$Deadline.DeadlineUtc)
}
