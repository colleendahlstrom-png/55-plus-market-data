param([string]$InventoryDate = '')
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
try {
    $dailyPython = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
    $dailyPythonArgs = @()
    if (-not (Test-Path -LiteralPath $dailyPython)) {
        if (Get-Command py -ErrorAction SilentlyContinue) {
            $dailyPython = 'py'
            $dailyPythonArgs = @('-3')
        } elseif (Get-Command python -ErrorAction SilentlyContinue) {
            $dailyPython = 'python'
        } else {
            throw 'Python was not found. Ask for setup assistance; nothing was published.'
        }
    }
    if (-not $InventoryDate.Trim()) {
        $InventoryDate = Read-Host 'Enter the confirmed inventory snapshot date (YYYY-MM-DD; required)'
    }
    & $dailyPython @dailyPythonArgs -B (Join-Path $PSScriptRoot 'daily_inventory.py') ("--inventory-date=" + $InventoryDate.Trim())
    exit $LASTEXITCODE
} catch {
    Write-Host 'DAILY INVENTORY STOPPED - NOTHING PUBLISHED' -ForegroundColor Red
    Write-Host $_.Exception.Message
    Write-Host 'Check the runtime/date entry and request assistance. No repair was attempted.'
    try {
        $receiptDirectory = Join-Path $env:LOCALAPPDATA '55-Plus-Market-Data\daily-inventory'
        New-Item -ItemType Directory -Path $receiptDirectory -Force | Out-Null
        $receiptPath = Join-Path $receiptDirectory ('launcher-' + [guid]::NewGuid().ToString() + '.json')
        @{
            time_utc = [DateTime]::UtcNow.ToString('o'); inventory_date = $InventoryDate
            source_fingerprint = $null; starting_sha = $null; ending_sha = $null
            stages = @{ launcher = 'failed' }; tests = $null
            publication = 'not_attempted'; verification = 'not_run'; status = 'blocked'
            reason = 'Launcher failed; check Python setup and date entry.'; changed_files = @()
        } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $receiptPath -Encoding UTF8
        Write-Host ('Receipt: ' + $receiptPath)
    } catch {
        Write-Host 'Receipt could not be saved. Check access to the external state directory.'
    }
    exit 1
}
