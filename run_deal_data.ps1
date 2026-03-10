<#
.SYNOPSIS
    Run the Deal_Data extraction pipeline.

.DESCRIPTION
    Wrapper script that mirrors run_greenlight.ps1.
    Optionally loads an OPENAI_API_KEY from the Windows Credential Store
    via the -ProjectTag parameter.

.PARAMETER RequestPath
    Path to the JSON run request file (required).

.PARAMETER ProjectTag
    Credential Manager tag used to retrieve the API key (default: DEAL_DATA).

.PARAMETER RequireOpenAI
    If specified, the pipeline will fail if no API key is found.

.EXAMPLE
    .\run_deal_data.ps1 -RequestPath examples\run_request.sample.json

.EXAMPLE
    .\run_deal_data.ps1 -RequestPath examples\run_request.sample.json -ProjectTag DEAL_DATA -RequireOpenAI
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$RequestPath,

    [string]$ProjectTag = "DEAL_DATA",

    [switch]$RequireOpenAI
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Resolve script root ---
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
Push-Location $ScriptDir

try {
    # --- Build argument list ---
    $Args = @("Deal_Data.py", "--request", $RequestPath, "--project-tag", $ProjectTag)

    if ($RequireOpenAI) {
        $Args += "--require-openai"
    }

    Write-Host "[run_deal_data] Launching Deal_Data pipeline..." -ForegroundColor Cyan
    Write-Host "  Request : $RequestPath"
    Write-Host "  Project : $ProjectTag"
    Write-Host ""

    # --- Execute ---
    $proc = Start-Process -FilePath "python" `
        -ArgumentList $Args `
        -NoNewWindow `
        -PassThru `
        -Wait

    if ($proc.ExitCode -eq 0) {
        Write-Host "" 
        Write-Host "[run_deal_data] Completed successfully." -ForegroundColor Green
    }
    elseif ($proc.ExitCode -eq 1) {
        Write-Host ""
        Write-Host "[run_deal_data] Pipeline completed with warnings or partial results." -ForegroundColor Yellow
    }
    else {
        Write-Host ""
        Write-Host "[run_deal_data] Pipeline FAILED (exit code $($proc.ExitCode))." -ForegroundColor Red
        exit $proc.ExitCode
    }
}
finally {
    Pop-Location
}
