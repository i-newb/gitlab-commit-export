$ErrorActionPreference = "Stop"
$Task = if ($args.Count -gt 0) { $args[0] } else { "export" }
if ($Task -notin @("export", "test")) {
    throw "Unknown task: $Task"
}
$RemainingArguments = if ($args.Count -gt 1) { @($args[1..($args.Count - 1)]) } else { @() }
if ($RemainingArguments.Count -gt 0 -and $RemainingArguments[0] -eq "--") {
    $RemainingArguments = @($RemainingArguments | Select-Object -Skip 1)
}
$projectRoot = Split-Path -Parent $PSScriptRoot

function Find-NodeExecutable {
    $nodeCommand = Get-Command node.exe -ErrorAction SilentlyContinue
    if ($nodeCommand) {
        return $nodeCommand.Source
    }

    $candidates = @()
    $pnpmCommand = Get-Command pnpm.cmd -ErrorAction SilentlyContinue
    if ($pnpmCommand) {
        $pnpmDirectory = Split-Path -Parent $pnpmCommand.Source
        $candidates += [System.IO.Path]::GetFullPath((Join-Path $pnpmDirectory "..\..\node\bin\node.exe"))
    }
    if ($env:NVM_SYMLINK) {
        $candidates += Join-Path $env:NVM_SYMLINK "node.exe"
    }
    if ($env:ProgramFiles) {
        $candidates += Join-Path $env:ProgramFiles "nodejs\node.exe"
    }

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }
    return $null
}

function Install-DependenciesIfMissing {
    $excelJsPath = Join-Path $projectRoot "node_modules\exceljs"
    $dotenvPath = Join-Path $projectRoot "node_modules\dotenv"
    if ((Test-Path -LiteralPath $excelJsPath) -and (Test-Path -LiteralPath $dotenvPath)) {
        return
    }

    $pnpmCommand = Get-Command pnpm.cmd -ErrorAction SilentlyContinue
    if (-not $pnpmCommand) {
        throw "Dependencies are missing and pnpm was not found. Install Node.js 18+ and run pnpm install."
    }

    Write-Host "Installing project dependencies for the first run..."
    Push-Location $projectRoot
    try {
        & $pnpmCommand.Source install --frozen-lockfile
        if ($LASTEXITCODE -ne 0) {
            throw "pnpm install failed with exit code $LASTEXITCODE."
        }
    }
    finally {
        Pop-Location
    }
}

$nodeExecutable = Find-NodeExecutable
if (-not $nodeExecutable) {
    throw "Node.js was not found. Install Node.js 18 or later and try again."
}

Install-DependenciesIfMissing

if ($Task -eq "test") {
    $nodeArguments = @("--test") + $RemainingArguments
}
else {
    $nodeArguments = @((Join-Path $projectRoot "gitlab_commits.js")) + $RemainingArguments
}

Push-Location $projectRoot
try {
    & $nodeExecutable @nodeArguments
    exit $LASTEXITCODE
}
finally {
    Pop-Location
}
