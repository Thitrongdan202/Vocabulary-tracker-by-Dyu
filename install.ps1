[CmdletBinding()]
param(
    [ValidateSet("", "pro_macro", "excel_universal_offline", "google_sheets_edition", "mobile_portrait_sheets", "all")]
    [string]$Edition = "",
    [ValidateSet("", "cats", "dogs", "capybaras", "bears", "friends", "wild", "christmas", "all")]
    [string]$Group = "",
    [string]$Ids = "",
    [switch]$All,
    [string]$OutDir = "",
    [switch]$CheckOnly
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$REPO_BASE_URL = "https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-by-Dyu/main"
$MANIFEST_URL  = "$REPO_BASE_URL/manifest.json"

function Write-Banner {
    Write-Host ""
    Write-Host "  ================================================================" -ForegroundColor Magenta
    Write-Host "    Vocabulary Tracker for Everyone by Dyu (English Edition)" -ForegroundColor White
    Write-Host "    30 Cozy Companions x 4 Editions (120 Templates)" -ForegroundColor Cyan
    Write-Host "  ================================================================" -ForegroundColor Magenta
    Write-Host ""
}

function Load-Manifest {
    if ($CheckOnly -and $PSScriptRoot) {
        $localManifest = Join-Path $PSScriptRoot "manifest.json"
        if (Test-Path $localManifest) {
            return (Get-Content -Raw -Encoding UTF8 $localManifest | ConvertFrom-Json)
        }
    }
    if ([string]::IsNullOrWhiteSpace($REPO_BASE_URL)) {
        throw "REPO_BASE_URL is empty."
    }
    Write-Host "  Fetching template catalog (manifest.json)..." -ForegroundColor Cyan
    return Invoke-RestMethod -Uri $MANIFEST_URL -UseBasicParsing -TimeoutSec 30
}

function Download-WithRetry {
    param(
        [string]$Url,
        [string]$DestPath,
        [int]$MaxRetries = 2
    )
    $parent = Split-Path -Parent $DestPath
    if (-not (Test-Path $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    for ($attempt = 0; $attempt -le $MaxRetries; $attempt++) {
        try {
            Invoke-WebRequest -Uri $Url -OutFile $DestPath -UseBasicParsing -TimeoutSec 60
            Unblock-File -Path $DestPath -ErrorAction SilentlyContinue
            return $true
        }
        catch {
            if ($attempt -eq $MaxRetries) {
                throw "Failed downloading $Url after $($MaxRetries + 1) attempts: $($_.Exception.Message)"
            }
            Start-Sleep -Seconds 1
        }
    }
    return $false
}

Write-Banner

if ($CheckOnly) {
    Write-Host "  [CheckOnly] PowerShell parser & environment check OK (PS $($PSVersionTable.PSVersion))." -ForegroundColor Green
    $localManifestPath = if ($PSScriptRoot) { Join-Path $PSScriptRoot "manifest.json" } else { ".\manifest.json" }
    if (Test-Path $localManifestPath) {
        $m = Get-Content -Raw -Encoding UTF8 $localManifestPath | ConvertFrom-Json
        Write-Host "  [CheckOnly] Local manifest.json loaded: $($m.templates.Count) themes." -ForegroundColor Green
    } else {
        Write-Host "  [CheckOnly] Note: manifest.json not generated yet at $localManifestPath." -ForegroundColor Yellow
    }
    return
}

$manifest = Load-Manifest

# Step 1: Select Edition
if ([string]::IsNullOrWhiteSpace($Edition)) {
    if ($All) {
        $Edition = "all"
    } else {
        Write-Host "  STEP 1 - Choose your edition:" -ForegroundColor Yellow
        Write-Host "    [1] Excel Pro Macro (.xlsm)           - Ease-Out animations, Roll Dice, Auto-Save [Recommended on Windows]"
        Write-Host "    [2] Excel Universal Offline (.xlsx)   - Works cleanly on Excel 2016-365, zero macros"
        Write-Host "    [3] Google Sheets Desktop (.xlsx)     - Ready to import into Google Drive"
        Write-Host "    [4] Google Sheets Mobile (.xlsx)      - Single-column portrait layout for phones"
        Write-Host "    [5] All 4 Editions (120 files)"
        Write-Host ""
        $pick = (Read-Host "  Enter choice [1-5] (default 1)").Trim()
        switch ($pick) {
            ""  { $Edition = "pro_macro" }
            "1" { $Edition = "pro_macro" }
            "2" { $Edition = "excel_universal_offline" }
            "3" { $Edition = "google_sheets_edition" }
            "4" { $Edition = "mobile_portrait_sheets" }
            "5" { $Edition = "all" }
            default { throw "Invalid edition choice: $pick" }
        }
    }
}

$selectedEditions = if ($Edition -eq "all") {
    @("pro_macro", "excel_universal_offline", "google_sheets_edition", "mobile_portrait_sheets")
} else {
    @($Edition)
}

# Step 2: Select Companion Group or Individual IDs
$selectedIds = @()
if ($All) {
    $selectedIds = $manifest.templates | ForEach-Object { [int]$_.num }
} elseif (-not [string]::IsNullOrWhiteSpace($Ids)) {
    $selectedIds = $Ids -split "," | ForEach-Object { [int]$_.Trim() } | Where-Object { $_ -ge 1 -and $_ -le 30 }
} elseif (-not [string]::IsNullOrWhiteSpace($Group)) {
    if ($Group -eq "all") {
        $selectedIds = $manifest.templates | ForEach-Object { [int]$_.num }
    } else {
        $selectedIds = $manifest.templates | Where-Object { $_.group -eq $Group } | ForEach-Object { [int]$_.num }
    }
} else {
    Write-Host ""
    Write-Host "  STEP 2 - Choose companions to download:" -ForegroundColor Yellow
    Write-Host "    [All] All 30 Themes"
    Write-Host "    [X]   Christmas Special (26-30) | [W] Red Panda / Otter / Quokka / Fennec / Hamster (21-25)"
    Write-Host "    [C]   Cats (01-05)              | [D] Japanese Dogs (06-10)"
    Write-Host "    [P]   Capybaras (11-13)         | [B] Bears (14-17)"
    Write-Host "    [F]   Bunny / Penguin / Seal (18-20)"
    Write-Host "    Or enter specific numbers separated by commas (e.g. 1, 6, 11, 26, 30)"
    Write-Host ""
    $pickT = (Read-Host "  Enter selection (default All)").Trim()
    switch ($pickT.ToLowerInvariant()) {
        ""    { $selectedIds = $manifest.templates | ForEach-Object { [int]$_.num } }
        "all" { $selectedIds = $manifest.templates | ForEach-Object { [int]$_.num } }
        "c"   { $selectedIds = 1..5 }
        "cats" { $selectedIds = 1..5 }
        "d"   { $selectedIds = 6..10 }
        "dogs" { $selectedIds = 6..10 }
        "p"   { $selectedIds = 11..13 }
        "capybaras" { $selectedIds = 11..13 }
        "b"   { $selectedIds = 14..17 }
        "bears" { $selectedIds = 14..17 }
        "f"   { $selectedIds = 18..20 }
        "friends" { $selectedIds = 18..20 }
        "w"   { $selectedIds = 21..25 }
        "wild" { $selectedIds = 21..25 }
        "x"   { $selectedIds = 26..30 }
        "xmas" { $selectedIds = 26..30 }
        "noel" { $selectedIds = 26..30 }
        "christmas" { $selectedIds = 26..30 }
        default {
            $selectedIds = $pickT -split "," | ForEach-Object { [int]$_.Trim() } | Where-Object { $_ -ge 1 -and $_ -le 30 }
        }
    }
}

if (-not $selectedIds -or $selectedIds.Count -eq 0) {
    throw "No valid templates selected."
}

# Step 3: Destination Directory
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $defaultDir = Join-Path ([Environment]::GetFolderPath("Desktop")) "Vocabulary-Tracker-by-Dyu"
    if ($All) {
        $OutDir = $defaultDir
    } else {
        Write-Host ""
        $inDir = (Read-Host "  STEP 3 - Save folder (Press Enter for '$defaultDir')").Trim()
        $OutDir = if ([string]::IsNullOrWhiteSpace($inDir)) { $defaultDir } else { $inDir }
    }
}

if (-not (Test-Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

# Build download queue
$queue = @()
foreach ($tpl in $manifest.templates) {
    if ($selectedIds -contains [int]$tpl.num) {
        foreach ($ed in $selectedEditions) {
            $relPath = $tpl.editions.$ed
            if ($relPath) {
                $queue += [PSCustomObject]@{
                    Num     = $tpl.num
                    Name    = $tpl.en_name
                    Edition = $ed
                    RelPath = $relPath
                }
            }
        }
    }
}

$total = $queue.Count
Write-Host ""
Write-Host "  Downloading $total file(s) into: $OutDir" -ForegroundColor Cyan
Write-Host ""

$idx = 0
foreach ($item in $queue) {
    $idx++
    $pct = [int](($idx / $total) * 100)
    Write-Progress -Activity "Downloading Vocabulary Tracker by Dyu" -Status "[$idx/$total] $($item.Name) ($($item.Edition))" -PercentComplete $pct
    $url = "$REPO_BASE_URL/$($item.RelPath)"
    $subDest = Join-Path $OutDir $item.Edition
    $fileName = Split-Path -Leaf $item.RelPath
    $destPath = Join-Path $subDest $fileName
    Download-WithRetry -Url $url -DestPath $destPath | Out-Null
    Write-Host ("  [{0:D2}/{1:D2}] OK + Unblocked: {2}\{3}" -f $idx, $total, $item.Edition, $fileName) -ForegroundColor Green
}

Write-Progress -Activity "Downloading Vocabulary Tracker by Dyu" -Completed
Write-Host ""
Write-Host "  All $total file(s) downloaded and unblocked successfully!" -ForegroundColor Green
Write-Host "  Folder: $OutDir" -ForegroundColor White

if (-not $All) {
    $openNow = (Read-Host "  Open destination folder now? [Y/n]").Trim().ToLowerInvariant()
    if ($openNow -eq "" -or $openNow -eq "y" -or $openNow -eq "yes") {
        Start-Process explorer.exe $OutDir
    }
}
