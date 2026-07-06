# =============================================================================
# Script: 1_Criar_OUs_AD.ps1
# Description: Creates the complete Organizational Unit (OU) structure
#              in Active Directory for a multi-company holding group.
#
# Version: 7.0
#
# OU Structure (root level, all in UPPERCASE):
#   COMPANY_A, COMPANY_B, COMPANY_C, COMPANY_D, COMPANY_E, SOCIOS
#   TERCEIROS, COMPUTADORES DESATIVADOS
#
# Default sub-OUs created inside each department:
#   Usuarios, Grupos, Computadores, Desativados, Contas de Servicos
#
# USAGE: Run once as Domain Admin to build the entire OU tree.
#        Script is idempotent — safe to re-run; existing OUs are skipped.
# =============================================================================

Import-Module ActiveDirectory -ErrorAction Stop

# ---------------------------------------------------------------------------
# CONFIGURATION — edit these values for your environment
# ---------------------------------------------------------------------------
$domainDN = "DC=yourdomain,DC=com"   # Replace with your domain DN
$logFile  = "$PSScriptRoot\log_ous_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"

# Pin all AD operations to the PDC to avoid "Directory object not found" errors
$dc = (Get-ADDomainController -Discover -Service PrimaryDC).HostName[0]
Write-Host "  Using DC: $dc" -ForegroundColor DarkGray

# Default sub-OUs created inside every department
$subOUs = @("Usuarios", "Grupos", "Computadores", "Desativados", "Contas de Servicos")

# ---------------------------------------------------------------------------
# Helper: create OU safely (idempotent)
# ---------------------------------------------------------------------------
function New-OUSafe {
    param(
        [string]$Name,
        [string]$Path,
        [string]$Description = ""
    )
    try {
        $existing = Get-ADOrganizationalUnit `
            -Filter "Name -eq '$Name'" `
            -SearchBase $Path `
            -SearchScope OneLevel `
            -Server $dc `
            -ErrorAction SilentlyContinue

        if (-not $existing) {
            New-ADOrganizationalUnit `
                -Name $Name `
                -Path $Path `
                -Description $Description `
                -Server $dc `
                -ProtectedFromAccidentalDeletion $true
            $msg = "[CREATED]  OU=$Name  Path: $Path"
            Write-Host "  $msg" -ForegroundColor Green
            Add-Content -Path $logFile -Value "$(Get-Date -Format 'HH:mm:ss') $msg"
        } else {
            $msg = "[EXISTS]   OU=$Name  Path: $Path"
            Write-Host "  $msg" -ForegroundColor Yellow
            Add-Content -Path $logFile -Value "$(Get-Date -Format 'HH:mm:ss') $msg"
        }
    }
    catch {
        $msg = "[ERROR]    OU=$Name  Path: $Path - $($_.Exception.Message)"
        Write-Host "  $msg" -ForegroundColor Red
        Add-Content -Path $logFile -Value "$(Get-Date -Format 'HH:mm:ss') $msg"
    }
}

# Helper: create a department OU + all default sub-OUs
function New-Area {
    param(
        [string]$Name,
        [string]$Path
    )
    New-OUSafe -Name $Name -Path $Path -Description "Department: $Name"
    $areaPath = "OU=$Name,$Path"
    foreach ($sub in $subOUs) {
        New-OUSafe -Name $sub -Path $areaPath -Description "Sub-OU: $sub"
    }
}

# =============================================================================
Write-Host ""
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  AD OU Structure Creator"                    -ForegroundColor Cyan
Write-Host "  $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')" -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ""
Add-Content -Path $logFile -Value "=== Start: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss') ==="

# =============================================================================
# COMPANY_A  (example: holding / main company — has Backoffice + Tech teams)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] COMPANY_A" -ForegroundColor Magenta
New-OUSafe -Name "COMPANY_A" -Path $domainDN -Description "Company: COMPANY_A"
$pathA = "OU=COMPANY_A,$domainDN"

# COMPANY_A > Backoffice
Write-Host "  [TEAM] Backoffice" -ForegroundColor Blue
New-OUSafe -Name "Backoffice" -Path $pathA -Description "Team: Backoffice"
$pathBO = "OU=Backoffice,$pathA"
foreach ($area in @(
    "Operations","Finance and Controlling","HR - People","Legal and Compliance",
    "Credit Recovery","Marketing and Digital Products","Quality Assurance",
    "Risk Operations","Administration"
)) { New-Area -Name $area -Path $pathBO }

# COMPANY_A > Tech
Write-Host "  [TEAM] Tech" -ForegroundColor Blue
New-OUSafe -Name "Tech" -Path $pathA -Description "Team: Tech"
$pathTech = "OU=Tech,$pathA"
foreach ($area in @(
    "Field and Service Desk","Infrastructure","Cybersecurity","Data and Innovation",
    "Support and Sustaining","Engineering","Product and Design","Quality",
    "Data Intelligence","Governance","HR - Tech","IT Directors","SRE",
    "IT Operations Director","Product Director","HR Director",
    "Quality Director","Engineering Director","Governance Director",
    "Data Director","AI Engineering Director"
)) { New-Area -Name $area -Path $pathTech }

# COMPANY_A > Commercial (direct sub-OUs, no intermediate area)
Write-Host "  [TEAM] Commercial" -ForegroundColor Blue
New-OUSafe -Name "Commercial" -Path $pathA -Description "Team: Commercial"
$pathComercial = "OU=Commercial,$pathA"
foreach ($sub in $subOUs) {
    New-OUSafe -Name $sub -Path $pathComercial -Description "Sub-OU: $sub"
}

# COMPANY_A > Board
Write-Host "  [DEPT] Board" -ForegroundColor DarkGreen
New-Area -Name "Board" -Path $pathA

# COMPANY_A > Partners Office
Write-Host "  [DEPT] Partners Office" -ForegroundColor DarkGreen
New-Area -Name "Partners Office" -Path $pathA

# =============================================================================
# COMPANY_B  (example: asset management / fund manager)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] COMPANY_B" -ForegroundColor Magenta
New-OUSafe -Name "COMPANY_B" -Path $domainDN -Description "Company: COMPANY_B"
$pathB = "OU=COMPANY_B,$domainDN"
foreach ($area in @(
    "Business and Structuring","Legal and Compliance",
    "Operations","Active Management","Business Development","Board"
)) { New-Area -Name $area -Path $pathB }

# =============================================================================
# COMPANY_C  (example: securitization / SPE)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] COMPANY_C" -ForegroundColor Magenta
New-OUSafe -Name "COMPANY_C" -Path $domainDN -Description "Company: COMPANY_C"
$pathC = "OU=COMPANY_C,$domainDN"
foreach ($area in @("Operations","Commercial","Board")) {
    New-Area -Name $area -Path $pathC
}

# =============================================================================
# COMPANY_D  (example: capital / investment)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] COMPANY_D" -ForegroundColor Magenta
New-OUSafe -Name "COMPANY_D" -Path $domainDN -Description "Company: COMPANY_D"
$pathD = "OU=COMPANY_D,$domainDN"
foreach ($area in @("Commercial Capital","Board")) {
    New-Area -Name $area -Path $pathD
}

# =============================================================================
# COMPANY_E  (example: ventures / startup portfolio)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] COMPANY_E" -ForegroundColor Magenta
New-OUSafe -Name "COMPANY_E" -Path $domainDN -Description "Company: COMPANY_E"
New-Area -Name "Board" -Path "OU=COMPANY_E,$domainDN"

# =============================================================================
# SOCIOS  (shareholders / partners)
# =============================================================================
Write-Host ""
Write-Host "[COMPANY] SOCIOS" -ForegroundColor Magenta
New-OUSafe -Name "SOCIOS" -Path $domainDN -Description "Shareholders"
$pathSocios = "OU=SOCIOS,$domainDN"
foreach ($sub in $subOUs) {
    New-OUSafe -Name $sub -Path $pathSocios -Description "Sub-OU: $sub"
}

# =============================================================================
# TERCEIROS  (third-parties / contractors)
# =============================================================================
Write-Host ""
Write-Host "[ROOT OU] TERCEIROS" -ForegroundColor Cyan
New-OUSafe -Name "TERCEIROS" -Path $domainDN -Description "Third Parties"
New-Area -Name "Facilities" -Path "OU=TERCEIROS,$domainDN"

# =============================================================================
# COMPUTADORES DESATIVADOS  (decommissioned computers — standalone root OU)
# =============================================================================
Write-Host ""
Write-Host "[ROOT OU] COMPUTADORES DESATIVADOS" -ForegroundColor Cyan
New-OUSafe -Name "COMPUTADORES DESATIVADOS" -Path $domainDN -Description "Decommissioned Computers"

# =============================================================================
Add-Content -Path $logFile -Value "=== End: $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss') ==="
Write-Host ""
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "  Done! Log saved to:"                        -ForegroundColor Cyan
Write-Host "  $logFile"                                   -ForegroundColor White
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host ""
