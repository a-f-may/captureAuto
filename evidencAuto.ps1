$OutputEncoding = [Console]::InputEncoding = [Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# =============================================
# 設定（空欄の場合は自動選択）
# =============================================
$CFG_FILENAME  = ""   # 例: "テスト証跡" (部分一致)。空欄=起動中の最初のファイル
$CFG_SHEETNAME = ""   # 例: "証跡"。空欄=アクティブシート
$CFG_COLUMN    = "O"   # 例: "C"。空欄=C列
$IMG_WIDTH     = 400
$IMG_HEIGHT    = 300
$ROW_STEP      = 20
$START_ROW     = 3
# =============================================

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

# --- Excel 接続 ---
$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")

# ファイル
$wb = $null
if ($CFG_FILENAME -ne "") {
    for ($i = 1; $i -le $excel.Workbooks.Count; $i++) {
        if ($excel.Workbooks.Item($i).Name -like "*$CFG_FILENAME*") {
            $wb = $excel.Workbooks.Item($i)
            break
        }
    }
    if ($null -eq $wb) { Write-Host "File not found: $CFG_FILENAME. Using active workbook." }
}
if ($null -eq $wb) { $wb = $excel.ActiveWorkbook }

# シート
$ws = $null
if ($CFG_SHEETNAME -ne "") {
    try { $ws = $wb.Sheets.Item($CFG_SHEETNAME) } catch {
        Write-Host "Sheet not found: $CFG_SHEETNAME. Using active sheet."
    }
}
if ($null -eq $ws) { $ws = $wb.ActiveSheet }

# 列
$colInput     = if ($CFG_COLUMN -ne "") { $CFG_COLUMN } else { "C" }
$COL_NUM      = Get-ColumnNumber $colInput
$DATE_COL_NUM = $COL_NUM - 1

Write-Host "File  : $($wb.Name)"
Write-Host "Sheet : $($ws.Name)"
Write-Host "Column: $colInput"
Write-Host ""
Write-Host "Watching clipboard... Press Ctrl+C to stop"

$currentRow = $START_ROW
$lastHash = Get-ImageHash([System.Windows.Forms.Clipboard]::GetImage())

while ($true) {
    try {
        $current = [System.Windows.Forms.Clipboard]::GetImage()
        $currentHash = Get-ImageHash $current

        if ($null -ne $currentHash -and $currentHash -ne $lastHash) {
            $lastHash = $currentHash

            if ($DATE_COL_NUM -ge 1) {
                $ws.Cells($currentRow, $DATE_COL_NUM).Value = (Get-Date).ToString("yyyy/MM/dd HH:mm:ss")
            }

            $ws.Paste($ws.Cells($currentRow, $COL_NUM))

            $shape = $ws.Shapes.Item($ws.Shapes.Count)
            $shape.Top    = $ws.Cells($currentRow, $COL_NUM).Top
            $shape.Left   = $ws.Cells($currentRow, $COL_NUM).Left
            $shape.Width  = $IMG_WIDTH
            $shape.Height = $IMG_HEIGHT

            $ws.Cells($currentRow, $COL_NUM).Activate()

            Write-Host "Pasted: $((Get-Date).ToString('HH:mm:ss')) (row: $currentRow)"

            $currentRow += $ROW_STEP
        }
    } catch {}

    Start-Sleep -Milliseconds 500
}