function Initialize-YakuNativeTypes {
    if ('YakuLingoV0.Native.Win32' -as [type]) { return }
    Add-Type -TypeDefinition @"
using System;

using System.Runtime.InteropServices;
namespace YakuLingoV0.Native {
  [StructLayout(LayoutKind.Sequential)] public struct IO_COUNTERS { public UInt64 ReadOperationCount, WriteOperationCount, OtherOperationCount, ReadTransferCount, WriteTransferCount, OtherTransferCount; }
  [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_BASIC_LIMIT_INFORMATION { public Int64 PerProcessUserTimeLimit, PerJobUserTimeLimit; public UInt32 LimitFlags; public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize; public UInt32 ActiveProcessLimit; public UIntPtr Affinity; public UInt32 PriorityClass, SchedulingClass; }
  [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION { public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation; public IO_COUNTERS IoInfo; public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed; }
  public static class Win32 {
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] public static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string lpName);
    [DllImport("kernel32.dll", SetLastError=true)] public static extern bool SetInformationJobObject(IntPtr hJob, int infoClass, IntPtr lpJobObjectInfo, uint cbJobObjectInfoLength);
    [DllImport("kernel32.dll", SetLastError=true)] public static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);
    [DllImport("kernel32.dll")] public static extern IntPtr GetCurrentProcess();
  }
}
"@
}

function Initialize-YakuJobObject {
    # 親 PowerShell が異常終了しても UI 窓・補助ワーカーを孤児にしない（KILL_ON_JOB_CLOSE）。
        Initialize-YakuNativeTypes
        $hJob = [YakuLingoV0.Native.Win32]::CreateJobObject([IntPtr]::Zero, $null)
        if ($hJob -eq [IntPtr]::Zero) { throw "CreateJobObject failed. Win32=$([Runtime.InteropServices.Marshal]::GetLastWin32Error())" }
        $info = New-Object YakuLingoV0.Native.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        $limits = $info.BasicLimitInformation
        $limits.LimitFlags = 0x2000
        $info.BasicLimitInformation = $limits
        $size = [Runtime.InteropServices.Marshal]::SizeOf($info)
        $ptr = [Runtime.InteropServices.Marshal]::AllocHGlobal($size)
        try {
            [Runtime.InteropServices.Marshal]::StructureToPtr($info, $ptr, $false)
            if (-not [YakuLingoV0.Native.Win32]::SetInformationJobObject($hJob, 9, $ptr, [uint32]$size)) { throw "SetInformationJobObject failed." }
        } finally { [Runtime.InteropServices.Marshal]::FreeHGlobal($ptr) }
        if (-not [YakuLingoV0.Native.Win32]::AssignProcessToJobObject($hJob, [YakuLingoV0.Native.Win32]::GetCurrentProcess())) { throw "AssignProcessToJobObject failed." }
}
