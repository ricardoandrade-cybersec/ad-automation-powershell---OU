# =============================================================================
# Script: 4_Criar_Usuario_Teste.ps1
# Description: Creates a test user with interactive OU selection.
#              Useful for validating the OU structure before running full automation.
# =============================================================================

Import-Module ActiveDirectory -ErrorAction Stop

# ---------------------------------------------------------------------------
# CONFIGURATION — edit these values for your environment
# ---------------------------------------------------------------------------
$domainDN     = "DC=yourdomain,DC=com"   # Replace with your domain DN
$samAccount   = "john.doe"               # Test user login
$nomeCompleto = "John Doe"
$upn          = "$samAccount@yourdomain.com"
$senha        = ConvertTo-SecureString "Change@Me123!" -AsPlainText -Force

# =============================================================================
# LIST OF AVAILABLE USER OUs
# Edit this list to match the OU structure created by 1_Criar_OUs_AD.ps1
# =============================================================================
$ouList = @(

    # --- COMPANY_A > Backoffice ---
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Operations";                Path = "OU=Usuarios,OU=Operations,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Finance and Controlling";   Path = "OU=Usuarios,OU=Finance and Controlling,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "HR - People";               Path = "OU=Usuarios,OU=HR - People,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Legal and Compliance";      Path = "OU=Usuarios,OU=Legal and Compliance,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Credit Recovery";           Path = "OU=Usuarios,OU=Credit Recovery,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Marketing and Digital";     Path = "OU=Usuarios,OU=Marketing and Digital Products,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Risk Operations";           Path = "OU=Usuarios,OU=Risk Operations,OU=Backoffice,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Backoffice";  Label = "Administration";            Path = "OU=Usuarios,OU=Administration,OU=Backoffice,OU=COMPANY_A,$domainDN" },

    # --- COMPANY_A > Tech ---
    @{ Grupo = "COMPANY_A > Tech";  Label = "Field and Service Desk";   Path = "OU=Usuarios,OU=Field and Service Desk,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "Infrastructure";           Path = "OU=Usuarios,OU=Infrastructure,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "Cybersecurity";            Path = "OU=Usuarios,OU=Cybersecurity,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "Data and Innovation";      Path = "OU=Usuarios,OU=Data and Innovation,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "Engineering";              Path = "OU=Usuarios,OU=Engineering,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "Product and Design";       Path = "OU=Usuarios,OU=Product and Design,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "SRE";                      Path = "OU=Usuarios,OU=SRE,OU=Tech,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A > Tech";  Label = "AI Engineering";           Path = "OU=Usuarios,OU=AI Engineering Director,OU=Tech,OU=COMPANY_A,$domainDN" },

    # --- COMPANY_A direct ---
    @{ Grupo = "COMPANY_A";  Label = "Commercial";     Path = "OU=Usuarios,OU=Commercial,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A";  Label = "Board";          Path = "OU=Usuarios,OU=Board,OU=COMPANY_A,$domainDN" },
    @{ Grupo = "COMPANY_A";  Label = "Partners Office"; Path = "OU=Usuarios,OU=Partners Office,OU=COMPANY_A,$domainDN" },

    # --- COMPANY_B ---
    @{ Grupo = "COMPANY_B";  Label = "Business and Structuring";  Path = "OU=Usuarios,OU=Business and Structuring,OU=COMPANY_B,$domainDN" },
    @{ Grupo = "COMPANY_B";  Label = "Legal and Compliance";      Path = "OU=Usuarios,OU=Legal and Compliance,OU=COMPANY_B,$domainDN" },
    @{ Grupo = "COMPANY_B";  Label = "Operations";                Path = "OU=Usuarios,OU=Operations,OU=COMPANY_B,$domainDN" },
    @{ Grupo = "COMPANY_B";  Label = "Active Management";         Path = "OU=Usuarios,OU=Active Management,OU=COMPANY_B,$domainDN" },
    @{ Grupo = "COMPANY_B";  Label = "Business Development";      Path = "OU=Usuarios,OU=Business Development,OU=COMPANY_B,$domainDN" },
    @{ Grupo = "COMPANY_B";  Label = "Board";                     Path = "OU=Usuarios,OU=Board,OU=COMPANY_B,$domainDN" },

    # --- COMPANY_C ---
    @{ Grupo = "COMPANY_C";  Label = "Operations";  Path = "OU=Usuarios,OU=Operations,OU=COMPANY_C,$domainDN" },
    @{ Grupo = "COMPANY_C";  Label = "Commercial";  Path = "OU=Usuarios,OU=Commercial,OU=COMPANY_C,$domainDN" },
    @{ Grupo = "COMPANY_C";  Label = "Board";       Path = "OU=Usuarios,OU=Board,OU=COMPANY_C,$domainDN" },

    # --- COMPANY_D ---
    @{ Grupo = "COMPANY_D";  Label = "Commercial Capital";  Path = "OU=Usuarios,OU=Commercial Capital,OU=COMPANY_D,$domainDN" },
    @{ Grupo = "COMPANY_D";  Label = "Board";               Path = "OU=Usuarios,OU=Board,OU=COMPANY_D,$domainDN" },

    # --- COMPANY_E ---
    @{ Grupo = "COMPANY_E";  Label = "Board";  Path = "OU=Usuarios,OU=Board,OU=COMPANY_E,$domainDN" },

    # --- SOCIOS ---
    @{ Grupo = "SOCIOS";  Label = "Usuarios";  Path = "OU=Usuarios,OU=SOCIOS,$domainDN" },

    # --- TERCEIROS ---
    @{ Grupo = "TERCEIROS";  Label = "Facilities";  Path = "OU=Usuarios,OU=Facilities,OU=TERCEIROS,$domainDN" }
)

# =============================================================================
# DISPLAY MENU
# =============================================================================
Clear-Host
Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  CREATE TEST USER: $samAccount"                             -ForegroundColor Cyan
Write-Host "  Domain: yourdomain.com"                                    -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Select the destination OU:" -ForegroundColor Yellow
Write-Host ""

$grupoAtual = ""
for ($i = 0; $i -lt $ouList.Count; $i++) {
    $item = $ouList[$i]
    if ($item.Grupo -ne $grupoAtual) {
        $grupoAtual = $item.Grupo
        Write-Host ""
        Write-Host "  [ $grupoAtual ]" -ForegroundColor Magenta
    }
    $num = "{0,2}" -f ($i + 1)
    Write-Host "    $num. $($item.Label)" -ForegroundColor White
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan

# =============================================================================
# READ SELECTION
# =============================================================================
do {
    Write-Host ""
    $escolha = Read-Host "  Enter the OU number (1-$($ouList.Count))"
    $valido  = ($escolha -match '^\d+$') -and ([int]$escolha -ge 1) -and ([int]$escolha -le $ouList.Count)
    if (-not $valido) {
        Write-Host "  Invalid option. Enter a number between 1 and $($ouList.Count)." -ForegroundColor Red
    }
} while (-not $valido)

$ouSelecionada = $ouList[[int]$escolha - 1]

# =============================================================================
# CONFIRM
# =============================================================================
Write-Host ""
Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray
Write-Host "  User   : $nomeCompleto ($samAccount)"                    -ForegroundColor White
Write-Host "  UPN    : $upn"                                           -ForegroundColor White
Write-Host "  OU     : $($ouSelecionada.Grupo) > $($ouSelecionada.Label)" -ForegroundColor Green
Write-Host "  Path   : $($ouSelecionada.Path)"                         -ForegroundColor DarkGray
Write-Host "  Password: Change@Me123! (must be changed at first login)" -ForegroundColor Yellow
Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray
Write-Host ""
$confirma = Read-Host "  Confirm creation? (Y/N)"

if ($confirma -notin @("Y","y","Yes","yes")) {
    Write-Host ""
    Write-Host "  Operation cancelled." -ForegroundColor Yellow
    Write-Host ""
    exit
}

# =============================================================================
# CREATE USER
# =============================================================================
try {
    $existente = Get-ADUser -Filter "SamAccountName -eq '$samAccount'" -ErrorAction SilentlyContinue
    if ($existente) {
        Write-Host ""
        Write-Host "  [WARNING] User '$samAccount' already exists in AD." -ForegroundColor Yellow
        $mover = Read-Host "  Move to the selected OU? (Y/N)"
        if ($mover -in @("Y","y","Yes","yes")) {
            Move-ADObject -Identity $existente.DistinguishedName -TargetPath $ouSelecionada.Path
            Write-Host "  [OK] User moved to: $($ouSelecionada.Path)" -ForegroundColor Green
        } else {
            Write-Host "  Operation cancelled." -ForegroundColor Yellow
        }
    } else {
        New-ADUser `
            -SamAccountName    $samAccount `
            -Name              $nomeCompleto `
            -GivenName         "John" `
            -Surname           "Doe" `
            -DisplayName       $nomeCompleto `
            -UserPrincipalName $upn `
            -Path              $ouSelecionada.Path `
            -AccountPassword   $senha `
            -ChangePasswordAtLogon $true `
            -Enabled           $true `
            -Description       "Test user - $($ouSelecionada.Grupo) > $($ouSelecionada.Label)"

        Write-Host ""
        Write-Host "  [OK] User created successfully!" -ForegroundColor Green
        Write-Host ""
        Write-Host "  SamAccountName : $samAccount"             -ForegroundColor White
        Write-Host "  OU             : $($ouSelecionada.Path)"  -ForegroundColor White
        Write-Host "  Initial pwd    : Change@Me123!"           -ForegroundColor Yellow
    }
}
catch {
    Write-Host ""
    Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""
