# ==============================================================================
# 3_Registrar_Tarefa_Agendada.ps1
# Registers a Windows Scheduled Task to run 2_Novo_UsuarioAD.ps1 every 10 minutes.
#
# RUN ONCE as Administrator to register the task.
#
# NOTE: The task runs as "Administrator" (not SYSTEM) because it needs access
# to files on the Desktop and uses Excel COM automation.
# ==============================================================================

$ConfirmPreference  = 'None'
$ProgressPreference = 'SilentlyContinue'

# ---------------------------------------------------------------------------
# CONFIGURATION — edit these values for your environment
# ---------------------------------------------------------------------------
$NomeTarefa = "AD-Automation - Process New Users"
$Descricao  = "Runs 2_Novo_UsuarioAD.ps1 every 10 minutes to create AD accounts."
$ScriptPath = "C:\Scripts\AD-Automation\2_Novo_UsuarioAD.ps1"   # <-- update path
$LogDir     = "C:\Scripts\AD-Automation\logs"

# On a Domain Controller: uses domain\Administrator
# On a member server: uses computername\Administrator
$isDC    = (Get-WmiObject Win32_ComputerSystem).DomainRole -ge 4
$Usuario = if ($isDC) { "$env:USERDOMAIN\Administrator" } else { "$env:COMPUTERNAME\Administrator" }

# ==============================================================================
Write-Host ""
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  Register Windows Scheduled Task"           -ForegroundColor Cyan
Write-Host "  $NomeTarefa"                               -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ""

# Verify script exists
if (-not (Test-Path $ScriptPath)) {
    Write-Host "[ERROR] Script not found: $ScriptPath" -ForegroundColor Red
    exit 1
}

# Ensure log directory exists
if (-not (Test-Path $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
    Write-Host "[OK] Log directory created: $LogDir" -ForegroundColor Green
}

# Required fix: create COM desktop folders so Excel COM works in non-interactive sessions
$desktopSystem32 = "C:\Windows\System32\config\systemprofile\Desktop"
$desktopSysWOW64 = "C:\Windows\SysWOW64\config\systemprofile\Desktop"
foreach ($p in @($desktopSystem32, $desktopSysWOW64)) {
    if (-not (Test-Path $p)) {
        New-Item -ItemType Directory -Path $p -Force | Out-Null
        Write-Host "[OK] COM desktop folder created: $p" -ForegroundColor Green
    }
}

# Remove existing task if present
$tarefaExistente = Get-ScheduledTask -TaskName $NomeTarefa -ErrorAction SilentlyContinue
if ($tarefaExistente) {
    Unregister-ScheduledTask -TaskName $NomeTarefa -Confirm:$false
    Write-Host "[INFO] Previous task removed." -ForegroundColor Yellow
}

# Prompt for the service account password (only human action — done once)
Write-Host ""
Write-Host "  Account that will run the task: $Usuario" -ForegroundColor Cyan
Write-Host "  Enter the password to register the task:"  -ForegroundColor Yellow
$Senha = Read-Host "  Password" -AsSecureString
$SenhaPlain = [Runtime.InteropServices.Marshal]::PtrToStringAuto(
    [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Senha)
)

# ==============================================================================
# Register task using schtasks.exe (most reliable on Windows Server 2019
# when passing credentials)
# ==============================================================================
$argumento = "-NonInteractive -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$ScriptPath`""

$resultado = schtasks /Create /F `
    /SC MINUTE /MO 10 `
    /TN "$NomeTarefa" `
    /TR "powershell.exe $argumento" `
    /RU "$Usuario" /RP "$SenhaPlain" `
    /RL HIGHEST `
    /IT 2>&1

# Clear password from memory immediately
$SenhaPlain = $null
[System.GC]::Collect()

if ($LASTEXITCODE -eq 0) {
    Write-Host ""
    Write-Host "[OK] Task registered successfully!" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Name     : $NomeTarefa"               -ForegroundColor White
    Write-Host "  Script   : $ScriptPath"               -ForegroundColor White
    Write-Host "  Interval : Every 10 minutes"          -ForegroundColor White
    Write-Host "  Account  : $Usuario"                  -ForegroundColor White
    Write-Host "  Logs     : $LogDir"                   -ForegroundColor White
    Write-Host ""
    Write-Host "  Verify: taskschd.msc > Task Scheduler Library"  -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  Run now:"                                         -ForegroundColor Cyan
    Write-Host "    Start-ScheduledTask -TaskName '$NomeTarefa'"   -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Pause:"                                           -ForegroundColor Cyan
    Write-Host "    Disable-ScheduledTask -TaskName '$NomeTarefa'" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Resume:"                                          -ForegroundColor Cyan
    Write-Host "    Enable-ScheduledTask -TaskName '$NomeTarefa'"  -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  Remove:"                                          -ForegroundColor Cyan
    Write-Host "    schtasks /Delete /TN '$NomeTarefa' /F"         -ForegroundColor Yellow
} else {
    Write-Host ""
    Write-Host "[ERROR] Failed to register: $resultado" -ForegroundColor Red
    Write-Host "  Check that the password is correct and that you are running as Administrator." -ForegroundColor Red
}

Write-Host ""
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ""
