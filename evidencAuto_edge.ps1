$OutputEncoding = [Console]::InputEncoding = [Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

# =============================================
# 設定（空欄の場合は自動選択）
# =============================================
$CFG_FILENAME   = ""     # 例: "テスト証跡" (部分一致)。空欄=アクティブなファイル
$CFG_SHEETNAME  = ""     # 例: "証跡"。空欄=アクティブシート
$CFG_COLUMN     = "A"     # 例: "C"。空欄=C列
$CFG_BROWSER    = ""     # 例: "chrome" or "msedge"。空欄=両方監視
$CFG_SHOW_DATE  = $true  # $true=日付を貼付画像の1行上に記録 / $false=記録しない
$IMG_WIDTH      = 400
$IMG_HEIGHT     = 300
$ROW_STEP       = 20
$START_ROW      = 3
# =============================================

if (-not ([System.Management.Automation.PSTypeName]'ScreenCapture').Type) {
    Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Drawing;

public class ScreenCapture {
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hWnd, IntPtr hdcBlt, int nFlags);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int Left, Top, Right, Bottom; }

    // DPIスケーリングを無効化（物理ピクセルでサイズ取得）
    static ScreenCapture() { SetProcessDPIAware(); }

    public static Bitmap CaptureWindow(IntPtr hWnd) {
        RECT rect;
        GetWindowRect(hWnd, out rect);
        int width  = rect.Right  - rect.Left;
        int height = rect.Bottom - rect.Top;
        if (width <= 0 || height <= 0) return null;
        var bmp = new Bitmap(width, height);
        using (var g = Graphics.FromImage(bmp)) {
            IntPtr hdc = g.GetHdc();
            PrintWindow(hWnd, hdc, 2);
            g.ReleaseHdc(hdc);
        }
        return bmp;
    }
}
"@ -ReferencedAssemblies "System.Drawing"
}

function Get-ImageHash($img) {
    if ($null -eq $img) { return $null }
    $ms = New-Object System.IO.MemoryStream
    $img.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $hash = [Convert]::ToBase64String($sha.ComputeHash($ms.ToArray()))
    $ms.Dispose()
    return $hash
}

function Get-ColumnNumber($colLetter) {
    $col = 0
    foreach ($c in $colLetter.ToUpper().ToCharArray()) {
        $col = $col * 26 + ([int][char]$c - [int][char]'A' + 1)
    }
    return $col
}

function Get-BrowserWindow() {
    $browserNames = if ($CFG_BROWSER -ne "") { @($CFG_BROWSER) } else { @("chrome", "msedge") }
    foreach ($name in $browserNames) {
        $proc = Get-Process | Where-Object {
            $_.ProcessName -like "*$name*" -and $_.MainWindowHandle -ne 0
        } | Select-Object -First 1
        if ($proc) { return $proc }
    }
    return $null
}

function Get-BrowserURL($hwnd) {
    try {
        $ae = [System.Windows.Automation.AutomationElement]::FromHandle($hwnd)
        $condition = New-Object System.Windows.Automation.AndCondition(
            (New-Object System.Windows.Automation.PropertyCondition(
                [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
                [System.Windows.Automation.ControlType]::Edit)),
            (New-Object System.Windows.Automation.PropertyCondition(
                [System.Windows.Automation.AutomationElement]::IsValuePatternAvailableProperty,
                $true))
        )
        $el = $ae.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $condition)
        if ($null -eq $el) { return $null }
        $vp = $el.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
        return $vp.Current.Value
    } catch {
        return $null
    }
}

function Wait-UntilBothStable($hwnd) {
    $prevURL     = $null
    $prevImgHash = $null
    $bmp         = $null
    $stableCount = 0
    $timeout     = [System.Diagnostics.Stopwatch]::StartNew()

    while ($stableCount -lt 2) {
        if ($timeout.ElapsedMilliseconds -gt 5000) {
            Write-Host "Timeout: force capture"
            break
        }

        Start-Sleep -Milliseconds 50
        $url     = Get-BrowserURL $hwnd
        $bmp     = [ScreenCapture]::CaptureWindow($hwnd)
        $imgHash = Get-ImageHash $bmp

        if ($null -eq $url) {
            $stableCount = 0
            continue
        }

        if ($url -eq $prevURL -and $imgHash -eq $prevImgHash) {
            $stableCount++
        } else {
            $stableCount = 0
        }

        $prevURL     = $url
        $prevImgHash = $imgHash
    }

    return @{ Bmp = $bmp; URL = $prevURL }
}

# --- Excel 接続 ---
$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")

$wb = $null
if ($CFG_FILENAME -ne "") {
    for ($i = 1; $i -le $excel.Workbooks.Count; $i++) {
        if ($excel.Workbooks.Item($i).Name -like "*$CFG_FILENAME*") {
            $wb = $excel.Workbooks.Item($i); break
        }
    }
    if ($null -eq $wb) { Write-Host "File not found: $CFG_FILENAME. Using active workbook." }
}
if ($null -eq $wb) { $wb = $excel.ActiveWorkbook }

$ws = $null
if ($CFG_SHEETNAME -ne "") {
    try { $ws = $wb.Sheets.Item($CFG_SHEETNAME) } catch {
        Write-Host "Sheet not found: $CFG_SHEETNAME. Using active sheet."
    }
}
if ($null -eq $ws) { $ws = $wb.ActiveSheet }

$colInput = if ($CFG_COLUMN -ne "") { $CFG_COLUMN } else { "C" }
$COL_NUM  = Get-ColumnNumber $colInput

Write-Host "File     : $($wb.Name)"
Write-Host "Sheet    : $($ws.Name)"
Write-Host "Column   : $colInput"
Write-Host "Show date: $CFG_SHOW_DATE"
Write-Host ""
Write-Host "Watching clipboard and browser URL... Press Ctrl+C to stop"

$currentRow     = $START_ROW
$lastHash       = Get-ImageHash([System.Windows.Forms.Clipboard]::GetImage())
$lastURL        = ""
$browserPasting = $false

function Paste-ToExcel($img) {
    [System.Windows.Forms.Clipboard]::SetImage($img)

    if ($CFG_SHOW_DATE) {
        $ws.Cells($currentRow - 1, $COL_NUM).Value = (Get-Date).ToString("yyyy/MM/dd HH:mm:ss")
    }

    $ws.Paste($ws.Cells($currentRow, $COL_NUM))
    $shape = $ws.Shapes.Item($ws.Shapes.Count)
    $shape.Top    = $ws.Cells($currentRow, $COL_NUM).Top
    $shape.Left   = $ws.Cells($currentRow, $COL_NUM).Left
    $shape.Width  = $IMG_WIDTH
    $shape.Height = $IMG_HEIGHT
    $ws.Cells($currentRow, $COL_NUM).Activate()
    Write-Host "Pasted: $((Get-Date).ToString('HH:mm:ss')) (row: $currentRow)"
    $script:currentRow += $ROW_STEP
    $script:lastHash = Get-ImageHash([System.Windows.Forms.Clipboard]::GetImage())
}

while ($true) {
    try {
        # ① ブラウザのURL変化を監視
        $browser = Get-BrowserWindow
        if ($null -ne $browser) {
            $url = Get-BrowserURL $browser.MainWindowHandle
            if ($null -ne $url -and $url -ne $lastURL -and $lastURL -ne "") {
                $browserPasting = $true
                Write-Host "URL changing: $url"
                $result = Wait-UntilBothStable $browser.MainWindowHandle
                Write-Host "Stable: $($result.URL)"
                if ($null -ne $result.Bmp) {
                    Paste-ToExcel $result.Bmp
                }
                $lastURL = $result.URL
                $browserPasting = $false
                continue
            }
            $lastURL = $url
        }

        # ② 手動Alt+PrintScreen（ブラウザ自動撮影時はスキップ）
        if (-not $browserPasting) {
            $current = [System.Windows.Forms.Clipboard]::GetImage()
            $currentHash = Get-ImageHash $current
            if ($null -ne $currentHash -and $currentHash -ne $lastHash) {
                $lastHash = $currentHash
                Paste-ToExcel $current
            }
        }

    } catch {}

    Start-Sleep -Milliseconds 500
}