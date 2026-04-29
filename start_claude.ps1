# Claude Code Startup Script (Xiaomi Cloud API)
# Usage: Run in PowerShell

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Claude Code Startup (Xiaomi Cloud)" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# 1. Clear Anthropic official env vars
Write-Host "[1/5] Clearing Anthropic env vars..." -ForegroundColor Yellow
Remove-Item Env:\ANTHROPIC_AUTH_TOKEN -ErrorAction SilentlyContinue
Remove-Item Env:\ANTHROPIC_BASE_URL -ErrorAction SilentlyContinue
Remove-Item Env:\ANTHROPIC_MODEL -ErrorAction SilentlyContinue
Remove-Item Env:\ANTHROPIC_DEFAULT_SONNET_MODEL -ErrorAction SilentlyContinue
Remove-Item Env:\ANTHROPIC_DEFAULT_OPUS_MODEL -ErrorAction SilentlyContinue
Remove-Item Env:\ANTHROPIC_DEFAULT_HAIKU_MODEL -ErrorAction SilentlyContinue
Write-Host "  OK - Cleared" -ForegroundColor Green

# 2. Set Xiaomi Cloud API env vars
Write-Host "[2/5] Setting Xiaomi Cloud API env vars..." -ForegroundColor Yellow
$env:ANTHROPIC_BASE_URL = "https://token-plan-cn.xiaomimimo.com/anthropic"

$settingsFile = "$env:USERPROFILE\.claude\settings.json"
if (Test-Path $settingsFile) {
    $settings = Get-Content $settingsFile -Raw | ConvertFrom-Json
    $apiKey = $settings.env.ANTHROPIC_AUTH_TOKEN
    
    if ($apiKey -and $apiKey -ne "YOUR_MIMO_API_KEY") {
        $env:ANTHROPIC_AUTH_TOKEN = $apiKey
        Write-Host "  OK - API Key loaded" -ForegroundColor Green
    } else {
        Write-Host "  ERROR: API Key not configured. Edit: $settingsFile" -ForegroundColor Red
        Read-Host "Press Enter to exit"
        exit
    }
} else {
    Write-Host "  ERROR: Config file not found: $settingsFile" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit
}

$env:ANTHROPIC_MODEL = "mimo-v2.5-pro"
$env:ANTHROPIC_DEFAULT_SONNET_MODEL = "mimo-v2.5-pro"
$env:ANTHROPIC_DEFAULT_OPUS_MODEL = "mimo-v2.5-pro"
$env:ANTHROPIC_DEFAULT_HAIKU_MODEL = "mimo-v2.5-pro"
Write-Host "  OK - Model configured" -ForegroundColor Green

# 3. Switch to project directory
$defaultProject = "D:\Documents\AICode\ClaudeCode"
Write-Host "[3/5] Switching to: $defaultProject" -ForegroundColor Yellow
if (Test-Path $defaultProject) {
    Set-Location $defaultProject
    Write-Host "  OK - Directory switched" -ForegroundColor Green
} else {
    Write-Host "  Creating directory..." -ForegroundColor Yellow
    New-Item -ItemType Directory -Path $defaultProject -Force | Out-Null
    Set-Location $defaultProject
    Write-Host "  OK - Directory created and switched" -ForegroundColor Green
}

# 4. Verify config
Write-Host "[4/5] Verifying config..." -ForegroundColor Yellow
Write-Host "  BASE_URL: $env:ANTHROPIC_BASE_URL" -ForegroundColor Gray
Write-Host "  MODEL: $env:ANTHROPIC_MODEL" -ForegroundColor Gray
Write-Host "  API_KEY: $($env:ANTHROPIC_AUTH_TOKEN.Substring(0,10))..." -ForegroundColor Gray
Write-Host "  OK - Config verified" -ForegroundColor Green

# 5. Start Claude Code
Write-Host "[5/5] Starting Claude Code..." -ForegroundColor Yellow
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Starting Claude Code..." -ForegroundColor Green
Write-Host "  Model: mimo-v2.5-pro" -ForegroundColor Green
Write-Host "  Project: $defaultProject" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

claude

Write-Host ""
Write-Host "Claude Code exited" -ForegroundColor Yellow
Read-Host "Press Enter to close"
