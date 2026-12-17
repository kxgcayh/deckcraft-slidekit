# Dependency installer for slide-deck AI skills (Windows PowerShell)
$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "=== Slide Deck Skills: Dependency Setup ===" -ForegroundColor Cyan

# Check uv, which provides Python and the packages each script declares
if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Host "ERROR: uv not found. Install it from https://docs.astral.sh/uv/" -ForegroundColor Red
    exit 1
}
Write-Host "✓ $(uv --version)"
foreach ($script in @("extract_template", "convert_to_markdown", "create_template", "generate_deck")) {
    uv sync --quiet --script (Join-Path $PSScriptRoot "$script.py")
    if ($LASTEXITCODE -ne 0) { exit 3 }
}
Write-Host "✓ Python packages installed"

# Check Node.js
if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
    Write-Host "ERROR: Node.js not found. Install Node.js 18+ from https://nodejs.org" -ForegroundColor Red
    exit 2
}
Write-Host "✓ Node.js: $(node --version)"

# Install npm packages
Write-Host "Installing npm packages (pptxgenjs, uuid)..."
Push-Location $ScriptDir
npm install --quiet
try {
    node -e "require('pptxgenjs')" 2>$null
} catch {
    Pop-Location
    Write-Host "ERROR: pptxgenjs installation failed." -ForegroundColor Red
    exit 4
}
Pop-Location
Write-Host "✓ pptxgenjs installed"

Write-Host ""
Write-Host "=== Setup complete. All dependencies ready. ===" -ForegroundColor Green
