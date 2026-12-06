# Builds NYC_Traffic_Crashes_Dashboard.xlsm with Excel automation.
# Trust access to the VBA project object model is switched on only for the build, then restored.
#   -StartAt N    continue from the copy saved after step N-1 (stage<N-1>.xlsm), skipping the slow data load
#   -StopAfter N  stop after step N and save stage<N>.xlsm
#   -KeepBuilder  leave modBuild in the output (for debugging)
param([switch]$KeepBuilder, [int]$StartAt = 1, [int]$StopAfter = 13)
$ErrorActionPreference = 'Stop'
$Proj = $PSScriptRoot
$SP = Join-Path $Proj '.build'
$VbaSource = Join-Path $Proj 'vba'
$PatchScript = Join-Path $Proj 'patch_slicers.py'
$Out = Join-Path $Proj 'NYC_Traffic_Crashes_Dashboard.xlsm'
$Csv = Join-Path $Proj 'data\nyc_crashes_2025.csv'
$Log = Join-Path $SP 'build_log.txt'
$Flag = Join-Path $SP 'build_done.flag'
$WatchLog = Join-Path $SP 'watchdog_log.txt'
New-Item -ItemType Directory -Force $SP | Out-Null
Remove-Item $Log, $Flag, $WatchLog -ErrorAction SilentlyContinue
$clock = [Diagnostics.Stopwatch]::StartNew()
$buildError = $null

function Write-Log([string]$msg) {
    $line = "{0:HH:mm:ss} [{1,4:0}s] {2}" -f (Get-Date), $clock.Elapsed.TotalSeconds, $msg
    Add-Content -Path $Log -Value $line
    Write-Output $line
}

# 1. VBA imports expect ANSI text with CRLF line endings
$ansi = Join-Path $SP 'vba_ansi'
New-Item -ItemType Directory -Force $ansi | Out-Null
$enc = [Text.Encoding]::GetEncoding(1252)
foreach ($f in Get-ChildItem $VbaSource -Filter *.bas) {
    $text = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $ansi $f.Name), $text, $enc)
}

# 2. Trust access to the VBA project model, for this build only
$key = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$prev = (Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $key -Name AccessVBOM -Value 1 -Type DWord
Write-Log "AccessVBOM was '$prev'; set to 1 for the build"

$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    Add-Type -Namespace W32 -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
    $xlPid = [uint32]0
    [void][W32.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
    Write-Log "Excel started: PID $xlPid, version $($xl.Version), build $($xl.Build)"
    Start-Process powershell.exe -WindowStyle Hidden -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $Proj 'watchdog.ps1'), '-ProcessId', $xlPid, '-FlagFile', $Flag, '-LogFile', $WatchLog)
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false

    if (Test-Path $Out) { Remove-Item $Out -Force }
    if ($StartAt -le 1) {
        $wb = $xl.Workbooks.Add()
        $wb.SaveAs($Out, 52)
        Write-Log "Saved a new workbook as $Out"
    } else {
        $stage = Join-Path $SP ("stage{0}.xlsm" -f ($StartAt - 1))
        if (-not (Test-Path $stage)) { throw "No saved stage at $stage" }
        Copy-Item $stage $Out -Force
        $wb = $xl.Workbooks.Open($Out)
        foreach ($c in @($wb.VBProject.VBComponents)) {
            if ($c.Type -eq 1) { $wb.VBProject.VBComponents.Remove($c) }
        }
        Write-Log "Opened the copy saved after step $($StartAt - 1) as $Out"
    }

    foreach ($m in 'modUtil', 'modData', 'modDashboard', 'modExport', 'modAudit', 'modBuild') {
        [void]$wb.VBProject.VBComponents.Import((Join-Path $ansi "$m.bas"))
    }
    Write-Log "Imported the VBA modules"

    $prefix = "'" + $wb.Name + "'!modBuild."
    Write-Log ("Step0_NoRestart -> " + $xl.Run($prefix + 'Step0_NoRestart'))

    $mcode = [IO.File]::ReadAllText((Join-Path $Proj 'qCrashes.m'), [Text.Encoding]::UTF8)
    $steps = @(
        [pscustomobject]@{ Name = 'Step1_Setup'; Args = @() },
        [pscustomobject]@{ Name = 'Step2_Data'; Args = @($mcode, $Csv) },
        [pscustomobject]@{ Name = 'Step3_Settings'; Args = @($Csv) },
        [pscustomobject]@{ Name = 'Step4_Lists'; Args = @() },
        [pscustomobject]@{ Name = 'Step5_Pivots'; Args = @() },
        [pscustomobject]@{ Name = 'Step6_Dashboard'; Args = @() },
        [pscustomobject]@{ Name = 'Step7_Heatmap'; Args = @() },
        [pscustomobject]@{ Name = 'Step8_ZipExplorer'; Args = @() },
        [pscustomobject]@{ Name = 'Step9_Map'; Args = @() },
        [pscustomobject]@{ Name = 'Step10_Mappings'; Args = @() },
        [pscustomobject]@{ Name = 'Step11_Quality'; Args = @() },
        [pscustomobject]@{ Name = 'Step12_About'; Args = @() },
        [pscustomobject]@{ Name = 'Step13_Finish'; Args = @() })
    $n = 0
    foreach ($s in $steps) {
        $n++
        if ($n -lt $StartAt -or $n -gt $StopAfter) { continue }
        switch ($s.Args.Count) {
            0 { $r = $xl.Run($prefix + $s.Name) }
            1 { $r = $xl.Run($prefix + $s.Name, $s.Args[0]) }
            2 { $r = $xl.Run($prefix + $s.Name, $s.Args[0], $s.Args[1]) }
        }
        Write-Log "$($s.Name) -> $r"
        if (-not ("$r".StartsWith('OK'))) { throw "Build stopped at $($s.Name)" }
        if ($n -eq 5 -or ($n -eq $StopAfter -and $n -lt 13)) {
            $wb.SaveCopyAs((Join-Path $SP "stage$n.xlsm"))
            Write-Log "Saved a copy after step $n (stage$n.xlsm)"
        }
    }

    Write-Log ("CheckErrors -> " + $xl.Run($prefix + 'CheckErrors'))
    Write-Log ("Describe ->`n" + $xl.Run($prefix + 'Describe'))
    $probe = 'Dashboard!B2:B4|Dashboard!B7|Dashboard!B8:X10|Pivots!E13:F25|Pivots!L13:M20|Pivots!O13:P23|Pivots!R13:U19|Pivots!W13:X26|' +
             'Heatmap!C8:J9|Heatmap!L9:L12|ZIP Explorer!C5|ZIP Explorer!D8:E14|ZIP Explorer!B8:C12|ZIP Explorer!D22:E26|ZIP Explorer!B30:H31|' +
             'Map!F5|Map!L9:P13|Map!L16|Mappings!B6|Mappings!F6|Data Quality!B5|Data Quality!C8:G21|Settings!C16:C20'
    Write-Log ("Inspect ->`n" + $xl.Run($prefix + 'Inspect', $probe))

    if ($StopAfter -lt 13) {
        $wb.Close($false)
        Write-Log "Partial build: stopped after step $StopAfter"
    } else {
        if (-not $KeepBuilder) {
            $builder = $null
            for ($componentIndex = 1; $componentIndex -le $wb.VBProject.VBComponents.Count; $componentIndex++) {
                $component = $wb.VBProject.VBComponents.Item($componentIndex)
                if ($component.Name -eq 'modBuild') {
                    $builder = $component
                    break
                }
            }
            if (-not $builder) { throw "The builder module was not found in the completed workbook" }
            $wb.VBProject.VBComponents.Remove($builder)
            Write-Log "Removed the builder module"
        }
        $wb.Save()
        Write-Log "Saved $Out ($([math]::Round((Get-Item $Out).Length / 1MB, 1)) MB)"
        foreach ($c in $wb.VBProject.VBComponents) {
            if ($c.Type -eq 1 -and $c.Name -ne 'modBuild') { $c.Export((Join-Path $Proj "vba\$($c.Name).bas")) }
        }
        Write-Log "Exported the VBA modules to vba\"
        $wb.Close($false)
    }
}
catch {
    $buildError = $_
    Write-Log "FAILED: $($_.Exception.Message)"
}
finally {
    New-Item -ItemType File -Force $Flag | Out-Null
    if ($xl) {
        try { $xl.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    }
    if ($null -eq $prev) {
        Remove-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue
    } else {
        Set-ItemProperty -Path $key -Name AccessVBOM -Value $prev -Type DWord
    }
    $now = (Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
    Write-Log "AccessVBOM restored to '$now'"
    if (Test-Path $WatchLog) { Write-Log ("Watchdog: " + (Get-Content $WatchLog -Raw)) }
}

if ($buildError) { throw $buildError }

if ($StopAfter -eq 13) {
    $patchOutput = & python -I $PatchScript $Out 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Slicer patch failed: $patchOutput" }
    Write-Log $patchOutput
}
