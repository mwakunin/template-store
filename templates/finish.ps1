# Step 3 of `pnpm templates`. Opens every file in real Excel, calculates it,
# looks for formula errors, runs the checks, and only then writes the file the
# store sells. Needs Windows, with Excel installed and its licence accepted.
# -Only clinic-pack,cafe-pack does just those.
param([string]$Only = '')
$ErrorActionPreference = 'Stop'
$jobs = Get-Content (Join-Path $PSScriptRoot 'out\jobs.json') -Raw -Encoding UTF8 | ConvertFrom-Json
if ($Only) {
    $names = $Only -split ','
    $jobs = @($jobs | Where-Object { $names -contains $_.slug })
    if ($jobs.Count -ne $names.Count) { throw "Not every name in '$Only' is a template" }
}
$script:failures = 0
$script:passed = 0

# Excel answers "busy" while it calculates a big file, and to everything while a
# message is open on its screen. Wait for the first. The second says nothing about
# the template, so stop instead of reporting a wrong figure.
function Assert-ExcelFree([int]$seconds = 60) {
    $clock = [Diagnostics.Stopwatch]::StartNew()
    do {
        # 1 = calculating
        try { $free = $excel.Ready -and $excel.Interactive -and $excel.CalculationState -ne 1 } catch { $free = $false }
        if ($free) { return }
        Start-Sleep -Milliseconds 100
    } while ($clock.Elapsed.TotalSeconds -lt $seconds)
    throw 'EXCEL-WAITING'
}

function Open-Book([string]$path) {
    $opened = $excel.Workbooks.Open($path)
    Assert-ExcelFree
    $excel.CalculateFull()
    Assert-ExcelFree
    return $opened
}

function Write-Failure([string]$message) {
    $script:failures++
    Write-Host "  FAIL  $message" -ForegroundColor Red
}

# Plain "$range.Value2 = $x" remembers the type it was first given, so a number
# fails after a text. Calling the setter by name has no such memory.
function Set-Cell($range, $value) {
    if ($value -is [string]) { $plain = [string]$value } else { $plain = [double]$value }
    $null = [System.__ComObject].InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $range, @($plain))
}

# Asks Excel to count the cells with an error. A sheet passes only on a clear 0:
# no answer, or any other one, is a problem. Excel's own search for errors
# (SpecialCells) can't be used, because it refuses to look at a protected sheet.
function Test-NoErrors($book, [string]$label) {
    foreach ($sheet in $book.Worksheets) {
        $area = $sheet.UsedRange.Address($false, $false)
        $count = $null
        try { $count = $sheet.Evaluate("SUMPRODUCT(--ISERROR($area))") }
        catch { Write-Failure "$label, sheet '$($sheet.Name)': could not look for errors. $_"; continue }
        if ($count -isnot [double]) { Write-Failure "$label, sheet '$($sheet.Name)': could not look for errors in $area" }
        elseif ($count -ne 0) {
            $row = $sheet.Evaluate("MIN(IF(ISERROR($area),ROW($area)))")
            Write-Failure "$label, sheet '$($sheet.Name)': $count formula errors, the first in row $row"
        }
    }
}

function Invoke-Checks($book, $checks, [string]$label) {
    # Work things out once per check, not after every cell typed.
    $excel.Calculation = -4135
    foreach ($check in $checks) {
        $before = $script:failures
        foreach ($s in $check.set) {
            $value = $s.value
            if ($value -is [string] -and $value -match '^\d{4}-\d{2}-\d{2}$') { $value = ([datetime]$value).ToOADate() }
            # The sheets are protected, so this also proves the cell is one a customer can type in.
            try { Set-Cell $book.Worksheets.Item($s.sheet).Range($s.cell) $value }
            catch { Assert-ExcelFree; Write-Failure "$label, $($check.name): cannot type in $($s.sheet)!$($s.cell)" }
        }
        $excel.Calculate()
        Assert-ExcelFree
        foreach ($e in $check.expect) {
            $got = $book.Worksheets.Item($e.sheet).Range($e.cell).Value2
            if ($null -eq $got) { $got = '' }
            if ($e.value -is [string]) { $ok = ([string]$got) -ceq $e.value }
            else { $ok = ($got -is [double]) -and ([math]::Abs($got - [double]$e.value) -lt 0.005) }
            if (-not $ok) { Write-Failure "$label, $($check.name): $($e.sheet)!$($e.cell) is '$got', expected '$($e.value)'" }
        }
        if ($script:failures -eq $before) { $script:passed++ }
    }
}

# Take the old files off sale first. If this run stops or finds a problem, the
# store has no file to sell, which is better than selling a wrong one.
foreach ($job in $jobs) { if (Test-Path $job.final) { Remove-Item $job.final } }

# Remember which Excel is ours, so an Excel window you have open is never closed.
Add-Type -Namespace Store -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);'
$excel = New-Object -ComObject Excel.Application
[uint32]$ours = 0
$null = [Store.Win]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$ours)
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    foreach ($job in $jobs) {
        Write-Host $job.slug
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $before = $script:failures

        $book = Open-Book $job.blank
        Test-NoErrors $book 'blank'
        Invoke-Checks $book $job.checks 'blank'
        Test-NoErrors $book 'after the checks'
        $book.Close($false)

        $book = Open-Book $job.demo
        Test-NoErrors $book 'demo'
        Invoke-Checks $book $job.demoChecks 'demo'
        $book.Close($false)

        # Open it again so nothing typed by the checks can be saved.
        if ($script:failures -eq $before) {
            $book = Open-Book $job.blank
            $excel.Calculation = -4105 # automatic: the file remembers this
            Assert-ExcelFree
            $book.Worksheets.Item(1).Activate()
            $book.RemovePersonalInformation = $true
            $null = New-Item -ItemType Directory -Force (Split-Path $job.final)
            $book.SaveAs($job.final, 51)
            $book.Close($false)
            Write-Host "  ok    $(Split-Path $job.final -Leaf), $([math]::Round((Get-Item $job.final).Length / 1KB)) KB, $([math]::Round($clock.Elapsed.TotalSeconds)) s"
        }
    }
} catch {
    Write-Host "  $_ (line $($_.InvocationInfo.ScriptLineNumber))"
    try { Assert-ExcelFree 5; $free = $true } catch { $free = $false }
    if ($free) { throw }
    Write-Host 'Stopped: Excel is busy or waiting for you. Run this again on its own. If it stops again, open Excel yourself, answer anything it asks (such as its licence), close it and retry.' -ForegroundColor Yellow
    $script:failures++
} finally {
    try { $excel.Quit() } catch { if ($ours) { Stop-Process -Id $ours -Force -Confirm:$false } }
    $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
Write-Host "$($script:passed) checks passed, $($script:failures) problems"
if ($script:failures -gt 0) { exit 1 }
