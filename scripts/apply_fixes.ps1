# Creates a corrected COPY of a workbook through Microsoft Excel.
# The source file is never opened or changed. Keep this file ASCII-only:
# Windows PowerShell 5.1 misreads non-ASCII text in scripts saved without a BOM.
#
# .\apply_fixes.ps1 -Source book.xlsx -Destination copy.xlsx -Plan plan.json
#
# plan.json (UTF-8):
# {
#   "logSheet": "<name of the change log sheet>",
#   "logHeader": ["sheet", "cell", "old formula", "new formula", "old result", "new result", "reason"],
#   "fixes":  [ { "sheet": "..", "cell": "K69", "old": "=B33-J69", "formula": "=B32-J69", "why": ".." } ],
#   "charts": [ { "sheet": "..", "lastRow": 32 } ]
# }
# Formulas use English function names and commas, whatever the Excel locale.
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Destination,
    [Parameter(Mandatory = $true)][string]$Plan
)
$ErrorActionPreference = 'Stop'
$Source = (Resolve-Path -LiteralPath $Source).Path
$Destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Destination)
$planPath = (Resolve-Path -LiteralPath $Plan).Path
$spec = [IO.File]::ReadAllText($planPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
if (Test-Path -LiteralPath $Destination) { throw "Destination already exists: $Destination" }

# Check the whole plan before touching anything: a missing "formula" would blank a cell.
if (-not $spec.logSheet -or @($spec.logHeader).Count -ne 7) { throw 'Plan needs logSheet and 7 logHeader names' }
foreach ($fix in $spec.fixes) {
    foreach ($field in 'sheet', 'cell', 'formula', 'why') {
        if ([string]::IsNullOrEmpty([string]$fix.$field)) { throw "Plan fix is missing '$field': $($fix | ConvertTo-Json -Compress)" }
    }
    if ($fix.PSObject.Properties.Name -notcontains 'old') { throw "Plan fix is missing 'old': $($fix.sheet)!$($fix.cell)" }
    if ($fix.cell -cnotmatch '^[A-Z]+[0-9]+$') { throw "Cell must look like K69 (one cell, no dollar signs): $($fix.cell)" }
}
foreach ($item in $spec.charts) {
    if (-not $item.sheet -or [int]$item.lastRow -lt 29 -or [int]$item.lastRow -gt 32) { throw 'Chart entry needs sheet and lastRow 29..32' }
}
$sourceHash = (Get-FileHash -LiteralPath $Source).Hash
Copy-Item -LiteralPath $Source -Destination $Destination
(Get-Item -LiteralPath $Destination).IsReadOnly = $false   # the copy inherits a read-only flag

function Get-CellMap($book) {
    $map = @{}
    foreach ($ws in $book.Worksheets) {
        foreach ($c in $ws.UsedRange.Cells) {
            $v = $c.Value2
            # Excel returns cell errors as Int32 codes; show the visible text instead
            if ($v -is [int]) { $v = $c.Text }
            if ($null -ne $v) { $map["$($ws.Name)!$($c.Address($false, $false))"] = $v }
        }
    }
    return $map
}

# All COM work lives in a function: its references go out of scope on return,
# so the garbage collection below can let Excel exit.
function Update-Copy($state) {
$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3   # macros disabled
    $book = $excel.Workbooks.Open($Destination, 0, $false)   # 0 = do not update links
    foreach ($ws in $book.Worksheets) {
        if ($ws.Name -eq $spec.logSheet) { throw "Sheet '$($spec.logSheet)' already exists: run from the original workbook" }
    }
    $excel.CalculateFull()
    $before = Get-CellMap $book

    $log = New-Object System.Collections.ArrayList
    foreach ($fix in $spec.fixes) {
        $cell = $book.Worksheets.Item($fix.sheet).Range($fix.cell)
        $old = [string]$cell.Formula
        if ($old -cne [string]$fix.old) {
            throw "$($fix.sheet)!$($fix.cell) holds '$old', plan expects '$($fix.old)'"
        }
        if ($old -ceq $fix.formula) { "warning: $($fix.sheet)!$($fix.cell) already has this formula, skipped"; continue }
        $cell.Formula = $fix.formula
        [void]$log.Add(@($fix.sheet, $fix.cell, $old, $fix.formula, $fix.why))
    }

    foreach ($item in $spec.charts) {
        $ws = $book.Worksheets.Item($item.sheet)
        $matched = 0
        foreach ($holder in $ws.ChartObjects()) {
            foreach ($series in $holder.Chart.SeriesCollection()) {
                $text = $series.Formula
                # only daily charts: values in column B starting at row 2
                if ($text -match '\$B\$2:\$B\$\d+') {
                    $series.Formula = $text -replace '(\$[AB]\$2:\$[AB]\$)\d+', ('${1}' + $item.lastRow)
                    $matched++
                    "chart: $($series.Formula)"
                }
            }
        }
        if (-not $matched) { "warning: no daily chart series found on sheet $($item.sheet)" }
    }

    $excel.CalculateFull()
    $after = Get-CellMap $book

    '--- changed values'
    $keys = @($before.Keys) + @($after.Keys) | Sort-Object -Unique
    foreach ($key in $keys) {
        $a = $before[$key]; $b = $after[$key]
        if ($a -is [double] -and $b -is [double]) { $same = [math]::Abs($a - $b) -lt 0.005 }
        else { $same = [string]$a -ceq [string]$b }
        if (-not $same) { "{0}: {1} -> {2}" -f $key, $a, $b }
    }

    $sheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
    $sheet.Name = $spec.logSheet
    $rows = $log.Count + 1
    $data = New-Object 'object[,]' $rows, 7
    for ($j = 0; $j -lt 7; $j++) { $data[0, $j] = $spec.logHeader[$j] }
    for ($i = 0; $i -lt $log.Count; $i++) {
        $entry = $log[$i]
        $key = "$($entry[0])!$($entry[1])"
        $data[($i + 1), 0] = $entry[0]
        $data[($i + 1), 1] = $entry[1]
        $data[($i + 1), 2] = "'" + $entry[2]   # apostrophe keeps formulas as text
        $data[($i + 1), 3] = "'" + $entry[3]
        $data[($i + 1), 4] = $before[$key]
        $data[($i + 1), 5] = $after[$key]
        $data[($i + 1), 6] = "'" + $entry[4]
    }
    $range = $sheet.Range("A1:G$rows")
    $range.Value2 = $data
    $range.Font.Name = 'Arial'
    $range.Font.Size = 10
    $range.WrapText = $true
    $range.VerticalAlignment = -4160   # top
    $sheet.Range('A1:G1').Font.Bold = $true
    $widths = 12, 9, 46, 46, 16, 16, 50
    for ($j = 0; $j -lt 7; $j++) { $sheet.Columns.Item($j + 1).ColumnWidth = $widths[$j] }

    $book.Worksheets.Item(1).Activate()
    $book.Save()
    $state.saved = $true
    $book.Close($false)
    "--- formula changes: $($log.Count)"
}
finally {
    $excel.Quit()
}
}

$state = @{ saved = $false }
try {
    Update-Copy $state
}
finally {
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    # an unfinished copy looks like a corrected one, so remove it
    if (-not $state.saved) { Remove-Item -LiteralPath $Destination -Force }
}
"source unchanged: $((Get-FileHash -LiteralPath $Source).Hash -eq $sourceHash)"
