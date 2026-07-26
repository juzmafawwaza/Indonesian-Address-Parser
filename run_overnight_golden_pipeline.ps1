param(
    [int]$BboxLimit = 0,
    [int]$OsmLimit = 0,
    [double]$BboxSleep = 1.2,
    [int]$OsmSleep = 90,
    [int]$OverpassTimeout = 240,
    [int]$Retries = 2,
    [int]$RetrySleep = 600,
    [switch]$SkipBboxGeneration,
    [switch]$SkipOsmCollect,
    [switch]$SkipCandidateRebuild
)

$ErrorActionPreference = "Continue"
$BaseDir = Split-Path -Parent $PSCommandPath
$LogPath = Join-Path $BaseDir "overnight_golden_pipeline.log"
$env:PYTHONUNBUFFERED = "1"

function Write-Log {
    param([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$timestamp] $Message"
    Write-Host $line
    Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
}

function Invoke-PythonStep {
    param(
        [string]$Title,
        [string[]]$Arguments
    )

    Write-Log "============================================================"
    Write-Log $Title
    Write-Log "python -u $($Arguments -join ' ')"

    & python -u @Arguments 2>&1 | ForEach-Object {
        $text = $_.ToString()
        Write-Host $text
        Add-Content -LiteralPath $LogPath -Value $text -Encoding UTF8
    }

    $exitCode = $LASTEXITCODE
    Write-Log "Exit code: $exitCode"
    return $exitCode
}

Write-Log "START overnight Golden pipeline"
Write-Log "BaseDir: $BaseDir"

if (-not $SkipBboxGeneration) {
    Invoke-PythonStep `
        -Title "[1/3] Generate bbox targets from Golden" `
        -Arguments @(
            (Join-Path $BaseDir "generate_osm_bbox_targets_from_golden.py"),
            "--append",
            "--skip-existing",
            "--limit", "$BboxLimit",
            "--sleep", "$BboxSleep",
            "--timeout", "60",
            "--save-each"
        )
}
else {
    Write-Log "[1/3] Skipped bbox generation"
}

if (-not $SkipOsmCollect) {
    Invoke-PythonStep `
        -Title "[2/3] Collect OSM street/place data slowly" `
        -Arguments @(
            (Join-Path $BaseDir "build_osm_street_golden_index.py"),
            "--bbox-file", (Join-Path $BaseDir "osm_bbox_targets_generated_from_golden.csv"),
            "--areas=",
            "--append",
            "--skip-existing-labels",
            "--limit", "$OsmLimit",
            "--timeout", "$OverpassTimeout",
            "--sleep", "$OsmSleep",
            "--save-each",
            "--retries", "$Retries",
            "--retry-sleep", "$RetrySleep"
        )
}
else {
    Write-Log "[2/3] Skipped OSM collect"
}

if (-not $SkipCandidateRebuild) {
    Invoke-PythonStep `
        -Title "[3/3] Rebuild Golden Jalan/Location candidates" `
        -Arguments @(
            (Join-Path $BaseDir "build_golden_jalan_candidates.py")
        )
}
else {
    Write-Log "[3/3] Skipped candidate rebuild"
}

Write-Log "END overnight Golden pipeline"
Write-Log "Log file: $LogPath"
