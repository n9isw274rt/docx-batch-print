param(
    [Parameter(Mandatory)][int]$TargetPid,
    [Parameter(Mandatory)][string]$OutPath,
    [int]$W = 1000,
    [int]$H = 700,
    [int]$X = 40,
    [int]$Y = 40
)

Add-Type -AssemblyName System.Drawing
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class UiCap {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr hWnd, int x, int y, int w, int hh, bool repaint);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hWnd, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
}
"@

$proc = Get-Process -Id $TargetPid
$proc.Refresh()
$hwnd = $proc.MainWindowHandle
if ($hwnd -eq [IntPtr]::Zero) { throw "no main window" }

[void][UiCap]::MoveWindow($hwnd, $X, $Y, $W, $H, $true)
Start-Sleep -Milliseconds 300
[void][UiCap]::MoveWindow($hwnd, $X, $Y, $W, $H, $true)
[void][UiCap]::SetForegroundWindow($hwnd)
Start-Sleep -Milliseconds 700

$rect = New-Object UiCap+RECT
[void][UiCap]::GetWindowRect($hwnd, [ref]$rect)
$cw = $rect.Right - $rect.Left
$ch = $rect.Bottom - $rect.Top

$bmp = New-Object System.Drawing.Bitmap $cw, $ch
$g = [System.Drawing.Graphics]::FromImage($bmp)
$hdc = $g.GetHdc()
$ok = [UiCap]::PrintWindow($hwnd, $hdc, 2)
$g.ReleaseHdc($hdc)
$g.Dispose()
$bmp.Save($OutPath, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()

"$OutPath  ${cw}x${ch}  printwindow=$ok"
