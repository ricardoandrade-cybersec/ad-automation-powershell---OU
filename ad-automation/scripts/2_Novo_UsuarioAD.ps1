#Requires -Modules ActiveDirectory
# ==============================================================================
#  2_Novo_UsuarioAD.ps1  |  v5.4
#
#  Reads Novo-UsuarioAD.xlsx and creates Active Directory user accounts.
#
#  OU HIERARCHY
#  ----------------------------------------
#  Companies at domain root: COMPANY_A, COMPANY_B, COMPANY_C, COMPANY_D, COMPANY_E
#  Each department has default sub-OUs: Computadores, Desativados, Grupos, Usuarios
#  Path: OU=Usuarios, OU=<Department>, OU=<Company>, DC=yourdomain, DC=com
#
#  BEHAVIOR
#  --------
#  - Processes only rows where Status (col Y) = "Pendente"
#  - Users are created DISABLED (Enabled = $false)
#  - Duplicate logins: tries alternative surnames before adding numeric suffix
#  - Temporary password is generated and stored ENCRYPTED in col X (DPAPI)
#  - Destination OU is written to col W after creation
#  - Columns W through AA are auto-filled — do NOT edit manually
#
#  REQUIRED SPREADSHEET FIELDS
#  ----------------------------
#    A -- Login        C -- First Name      D -- Last Name
#    E -- Display Name    I -- Department    J -- Company
#
#  TO ENABLE AFTER ACCESS PROVISIONING
#  ------------------------------------
#    Enable-ADAccount -Identity "login"
# ==============================================================================

$ConfirmPreference   = 'None'
$ProgressPreference  = 'SilentlyContinue'
$WarningPreference   = 'SilentlyContinue'

Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process -Force

# ==============================================================================
# CONFIGURATION — edit these values for your environment
# ==============================================================================

$PlanilhaPath = "C:\Scripts\AD-Automation\Novo-UsuarioAD.xlsx"   # path to your spreadsheet
$LogDir       = "C:\Scripts\AD-Automation\logs"
$LogFile      = Join-Path $LogDir ("novo_usuario_" + (Get-Date -Format "yyyy-MM-dd") + ".log")

$DomainDNS = "yourdomain.com"         # Replace with your DNS domain
$DomainDN  = "DC=yourdomain,DC=com"   # Replace with your domain DN

# Must match the root-level OU names created by 1_Criar_OUs_AD.ps1 (UPPERCASE)
$EmpresasValidas = @("COMPANY_A","COMPANY_B","COMPANY_C","COMPANY_D","COMPANY_E","SOCIOS","TERCEIROS")

$TrocarSenhaPrimeiroLogon = $true

# ==============================================================================
# SPREADSHEET COLUMN MAP  (1-based index; data rows start at row 5)
# ==============================================================================

$COL_LOGIN      =  1   # A
$COL_UPN        =  2   # B
$COL_NOME       =  3   # C  First name
$COL_SOBRENOME  =  4   # D  Last name
$COL_DISPLAY    =  5   # E  Display name
$COL_EMAIL      =  6   # F  Corporate email
$COL_EMAILPESS  =  7   # G  Personal email
$COL_CARGO      =  8   # H  Job title
$COL_DEPTO      =  9   # I  Department
$COL_EMPRESA    = 10   # J  Company (must match $EmpresasValidas)
$COL_GESTOR     = 11   # K  Manager login
$COL_CPF        = 12   # L  Tax ID (Brazil CPF) — stored in ipPhone attribute
$COL_ADMISSAO   = 13   # M  Hire date
$COL_NASCIMENTO = 14   # N  Birth date
$COL_CELULAR    = 15   # O  Mobile phone
$COL_ENDERECO   = 16   # P  Street address
$COL_CIDADE     = 17   # Q  City
$COL_ESTADO     = 18   # R  State
$COL_CEP        = 19   # S  ZIP / postal code
$COL_ESCRITORIO = 20   # T  Office
$COL_ANDAR      = 21   # U  Floor
$COL_SITE       = 22   # V  Website / intranet link
$COL_OUDESTINO  = 23   # W  [SCRIPT] Destination OU (auto-filled)
$COL_SENHA      = 24   # X  [SCRIPT] DPAPI-encrypted temp password (auto-filled)
$COL_STATUS     = 25   # Y  [SCRIPT] Status — set to "Pendente" to trigger processing
$COL_DATACRIA   = 26   # Z  [SCRIPT] Creation timestamp (auto-filled)
$COL_OBS        = 27   # AA [SCRIPT] Notes / error message (auto-filled)

$LINHA_INICIO   =  5   # First data row (rows 1–4 are headers)

# ==============================================================================
# FUNCTIONS
# ==============================================================================

if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir | Out-Null }

function Write-Log {
    param([string]$Level, [string]$Msg)
    $ts   = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Msg"
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
    switch ($Level) {
        "OK"    { Write-Host $line -ForegroundColor Green  }
        "INFO"  { Write-Host $line -ForegroundColor Cyan   }
        "WARN"  { Write-Host $line -ForegroundColor Yellow }
        "ERROR" { Write-Host $line -ForegroundColor Red    }
        default { Write-Host $line }
    }
}

# ------------------------------------------------------------------------------
# Removes diacritics/accents, returns plain ASCII letters
# ------------------------------------------------------------------------------
function Remove-Acentos {
    param([string]$Texto)
    $norm = $Texto.Normalize([System.Text.NormalizationForm]::FormD)
    $sb   = New-Object System.Text.StringBuilder
    foreach ($c in $norm.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($c)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($c)
        }
    }
    return $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
}

# ------------------------------------------------------------------------------
# Resolves a unique login using surname variants before falling back to numeric suffix.
# Ignored particles: de da do dos das e di del van von
# ------------------------------------------------------------------------------
function Get-LoginUnico {
    param(
        [string]$LoginPlanilha,
        [string]$NomeCompleto
    )

    $particulas = @("de","da","do","dos","das","e","di","del","van","von")

    $partes = (Remove-Acentos ($NomeCompleto.Trim())) -split '\s+' |
              ForEach-Object { ($_ -replace '[^a-zA-Z]','').ToLower() } |
              Where-Object   { $_ -ne '' }

    if ($partes.Count -eq 0) { $partes = @("user") }

    $primeiro = $partes[0]

    $sobrenomes = @()
    for ($i = $partes.Count - 1; $i -ge 1; $i--) {
        $p = $partes[$i]
        if ($particulas -notcontains $p -and $p.Length -gt 1) {
            $sobrenomes += $p
        }
    }
    if ($sobrenomes.Count -eq 0) { $sobrenomes = @("x") }

    $candidatos = [System.Collections.Generic.List[string]]::new()

    if (-not [string]::IsNullOrWhiteSpace($LoginPlanilha) -and $LoginPlanilha.Length -ge 2) {
        $candidatos.Add(($LoginPlanilha.ToLower() -replace '[^a-z0-9.\-_]',''))
    }

    foreach ($sob in $sobrenomes) {
        $c = "$primeiro.$sob"
        if (-not $candidatos.Contains($c)) { $candidatos.Add($c) }
    }

    if ($sobrenomes.Count -ge 2) {
        $c = "$primeiro.$($sobrenomes[0])$($sobrenomes[1])"
        if (-not $candidatos.Contains($c)) { $candidatos.Add($c) }
    }

    foreach ($login in $candidatos) {
        $existe = Get-ADUser -Filter "SamAccountName -eq '$login'" -Server $dc -ErrorAction SilentlyContinue
        if (-not $existe) {
            return $login
        }
    }

    # All surname variants taken — append numeric suffix
    $base = $candidatos[0]
    $n    = 2
    do {
        $login = "$base$n"
        $n++
        $existe = Get-ADUser -Filter "SamAccountName -eq '$login'" -Server $dc -ErrorAction SilentlyContinue
    } while ($existe)

    Write-Log "WARN" "  All surname variants taken. Using numeric suffix: '$login'"
    return $login
}

# ------------------------------------------------------------------------------
# Ensures the UPN is unique forest-wide
# ------------------------------------------------------------------------------
function Get-UPNUnico {
    param([string]$BaseLogin, [string]$Dominio)

    $upn    = "$BaseLogin@$Dominio"
    $existe = Get-ADUser -Filter "UserPrincipalName -eq '$upn'" -Server $dc -ErrorAction SilentlyContinue
    if (-not $existe) { return $upn }

    $n = 2
    do {
        $upn    = "$BaseLogin$n@$Dominio"
        $existe = Get-ADUser -Filter "UserPrincipalName -eq '$upn'" -Server $dc -ErrorAction SilentlyContinue
        $n++
    } while ($existe)

    Write-Log "WARN" "  UPN '$BaseLogin@$Dominio' already exists. Using: '$upn'"
    return $upn
}

# ------------------------------------------------------------------------------
# Ensures an OU exists directly under BaseDN; creates it if missing.
# Returns the OU DN.
# ------------------------------------------------------------------------------
function Ensure-OU {
    param([string]$NomeOU, [string]$BaseDN)

    $ouDN = "OU=$NomeOU,$BaseDN"

    $existe = Get-ADOrganizationalUnit -Filter "Name -eq '$NomeOU'" -SearchBase $BaseDN -SearchScope OneLevel -Server $dc -ErrorAction SilentlyContinue

    if (-not $existe) {
        try {
            New-ADOrganizationalUnit -Name $NomeOU -Path $BaseDN -Server $dc -ErrorAction Stop | Out-Null
            Write-Log "OK"   "    OU created: $ouDN"
        } catch {
            $msg = $_.Exception.Message
            if ($msg -notmatch "already exists" -and $msg -notmatch "00002071") {
                throw "Failed to create OU '$NomeOU' under '$BaseDN': $msg"
            }
        }
    } else {
        Write-Log "INFO" "    OU exists: $ouDN"
    }

    return $ouDN
}

$SubOUsPadrao = @("Computadores","Desativados","Grupos","Usuarios","Contas de Servicos")

# ------------------------------------------------------------------------------
# Builds and ensures the OU hierarchy for a user:
#   OU=Usuarios, OU=<Department>, OU=<Company>, DC=yourdomain, DC=com
# ------------------------------------------------------------------------------
function Resolve-OUDestino {
    param([string]$Empresa, [string]$Departamento)

    $EmpresaUpper = $Empresa.ToUpper().Trim()

    if ($EmpresasValidas -notcontains $EmpresaUpper) {
        $aceitos = $EmpresasValidas -join " | "
        throw "Company '$Empresa' is invalid. Accepted values: $aceitos"
    }

    if ([string]::IsNullOrWhiteSpace($Departamento)) {
        throw "Department (col I) is required and cannot be empty."
    }

    $ouEmpresaDN = "OU=$EmpresaUpper,$DomainDN"

    try {
        Get-ADOrganizationalUnit -Identity $ouEmpresaDN -Server $dc -ErrorAction Stop | Out-Null
    } catch {
        throw "Company OU not found: '$ouEmpresaDN'. Run 1_Criar_OUs_AD.ps1 first."
    }
    Write-Log "INFO" "    Company: $ouEmpresaDN  [OK]"

    # Search for the department at ANY level under the company (Subtree).
    # Handles multi-level hierarchies like COMPANY_A > Backoffice > Finance.
    $deptoExistente = Get-ADOrganizationalUnit `
        -Filter "Name -eq '$Departamento'" `
        -SearchBase $ouEmpresaDN `
        -SearchScope Subtree `
        -Server $dc `
        -ErrorAction SilentlyContinue

    if ($deptoExistente) {
        $ouDeptoDN = $deptoExistente.DistinguishedName
        Write-Log "INFO" "    Dept: $ouDeptoDN  [OK]"
        Ensure-OU -NomeOU "Usuarios" -BaseDN $ouDeptoDN | Out-Null
    } else {
        # Department not found — create directly under company OU
        Write-Log "WARN" "    Dept '$Departamento' not found. Creating directly under $ouEmpresaDN"
        $ouDeptoDN = "OU=$Departamento,$ouEmpresaDN"
        try {
            New-ADOrganizationalUnit -Name $Departamento -Path $ouEmpresaDN `
                -Server $dc -ErrorAction Stop | Out-Null
            Write-Log "OK" "    Dept created: $ouDeptoDN"
        } catch {
            $msg = $_.Exception.Message
            if ($msg -notmatch "already exists" -and $msg -notmatch "00002071") {
                throw "Failed to create department '$Departamento': $msg"
            }
        }
        foreach ($subOU in $SubOUsPadrao) {
            try {
                New-ADOrganizationalUnit -Name $subOU -Path $ouDeptoDN `
                    -Server $dc -ErrorAction Stop | Out-Null
                Write-Log "OK" "    Sub-OU created: OU=$subOU,$ouDeptoDN"
            } catch { }
        }
    }

    $ouUsuariosDN = "OU=Usuarios,$ouDeptoDN"
    Write-Log "INFO" "    Target OU: $ouUsuariosDN"
    return $ouUsuariosDN
}

function Protect-Senha {
    param([string]$Senha)
    try {
        return (ConvertTo-SecureString $Senha -AsPlainText -Force | ConvertFrom-SecureString)
    } catch {
        return "ENCRYPT_ERROR:$($_.Exception.Message)"
    }
}

function Get-SenhaTemporaria {
    # Generates a temporary password in the format: Corp@YYYY<random4digits>!
    # Change the prefix to match your organization's password policy
    $ano  = Get-Date -Format "yyyy"
    $rand = (Get-Random -Minimum 1000 -Maximum 9999).ToString()
    return "Corp@$ano$rand!"
}

function Set-StatusCelula {
    param($Celula, [string]$Status)
    switch ($Status) {
        "Criado" {
            $Celula.Interior.Color = 14281698
            $Celula.Font.Color     = 3636003
        }
        "Ja Existe" {
            $Celula.Interior.Color = 16763904
            $Celula.Font.Color     = 8026746
        }
        "Erro" {
            $Celula.Interior.Color = 13561818
            $Celula.Font.Color     = 843012
        }
    }
    $Celula.Font.Bold = $true
    $Celula.Value2    = $Status
}

# ==============================================================================
# INITIALIZATION
# ==============================================================================

Write-Log "INFO" "============================================================"
Write-Log "INFO" " 2_Novo_UsuarioAD.ps1  v5.4  |  $DomainDNS"
Write-Log "INFO" " Spreadsheet : $PlanilhaPath"
Write-Log "INFO" " Accounts will be created DISABLED"
Write-Log "INFO" "============================================================"

if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    Write-Log "ERROR" "ActiveDirectory module not found. Install RSAT."
    exit 1
}
Import-Module ActiveDirectory -ErrorAction Stop

try {
    Get-ADDomain -ErrorAction Stop | Out-Null
    Write-Log "INFO" "Active Directory connection: OK"
} catch {
    Write-Log "ERROR" "Cannot connect to AD: $($_.Exception.Message)"
    exit 1
}

$dc = (Get-ADDomainController -Discover -Service PrimaryDC).HostName[0]
Write-Log "INFO" "Using DC: $dc"

if (-not (Test-Path $PlanilhaPath)) {
    Write-Log "ERROR" "Spreadsheet not found: $PlanilhaPath"
    exit 1
}

# ==============================================================================
# PROCESS SPREADSHEET
# ==============================================================================

$excel = New-Object -ComObject Excel.Application
$excel.Visible       = $false
$excel.DisplayAlerts = $false

$wb           = $null
$ws           = $null
$totalLinhas  = 0
$criados      = 0
$ignorados    = 0
$erros        = 0
$listaCriados = @()

try {

    $wb = $excel.Workbooks.Open($PlanilhaPath)

    $ws = $null
    foreach ($nomeAba in @("Usuarios","usuarios","Sheet1","Plan1")) {
        try { $ws = $wb.Sheets.Item($nomeAba); break } catch { }
    }
    if (-not $ws) {
        $ws = $wb.Sheets.Item(1)
        Write-Log "WARN" "Tab 'Usuarios' not found — using first tab: '$($ws.Name)'"
    } else {
        Write-Log "INFO" "Tab found: '$($ws.Name)'"
    }

    # Find last real data row (avoids iterating thousands of empty formatted rows)
    $ultimaLinha  = $ws.Cells($ws.Rows.Count, $COL_LOGIN).End(-4162).Row  # -4162 = xlUp
    $linhasVazias = 0

    Write-Log "INFO" "Data rows: $LINHA_INICIO to $ultimaLinha"
    Write-Log "INFO" "------------------------------------------------------------"

    for ($row = $LINHA_INICIO; $row -le $ultimaLinha; $row++) {

        $login   = ([string]$ws.Cells.Item($row, $COL_LOGIN).Text).Trim()
        $display = ([string]$ws.Cells.Item($row, $COL_DISPLAY).Text).Trim()
        $empresa = ([string]$ws.Cells.Item($row, $COL_EMPRESA).Text).Trim()
        $depto   = ([string]$ws.Cells.Item($row, $COL_DEPTO).Text).Trim()
        $status  = ([string]$ws.Cells.Item($row, $COL_STATUS).Text).Trim()

        if (-not $login -and -not $display -and -not $empresa) {
            $linhasVazias++
            if ($linhasVazias -ge 3) {
                Write-Log "INFO" "End of data detected at row $row."
                break
            }
            continue
        }
        $linhasVazias = 0

        if ($status -eq "Criado" -or $status -eq "Ja Existe") {
            Write-Log "INFO" "Row $row — already processed ($status). Skipping."
            $ignorados++
            $totalLinhas++
            continue
        }

        $totalLinhas++
        Write-Log "INFO" "Row $row — Login: '$login' | Company: '$empresa' | Dept: '$depto'"

        $upn        = ([string]$ws.Cells.Item($row, $COL_UPN).Text).Trim()
        $nome       = ([string]$ws.Cells.Item($row, $COL_NOME).Text).Trim()
        $sobrenome  = ([string]$ws.Cells.Item($row, $COL_SOBRENOME).Text).Trim()
        $email      = ([string]$ws.Cells.Item($row, $COL_EMAIL).Text).Trim()
        $emailPess  = ([string]$ws.Cells.Item($row, $COL_EMAILPESS).Text).Trim()
        $cargo      = ([string]$ws.Cells.Item($row, $COL_CARGO).Text).Trim()
        $gestorLogin= ([string]$ws.Cells.Item($row, $COL_GESTOR).Text).Trim()
        $cpf        = ([string]$ws.Cells.Item($row, $COL_CPF).Text).Trim()
        $admissao   = ([string]$ws.Cells.Item($row, $COL_ADMISSAO).Text).Trim()
        $nascimento = ([string]$ws.Cells.Item($row, $COL_NASCIMENTO).Text).Trim()
        $celular    = ([string]$ws.Cells.Item($row, $COL_CELULAR).Text).Trim()
        $endereco   = ([string]$ws.Cells.Item($row, $COL_ENDERECO).Text).Trim()
        $cidade     = ([string]$ws.Cells.Item($row, $COL_CIDADE).Text).Trim()
        $estado     = ([string]$ws.Cells.Item($row, $COL_ESTADO).Text).Trim()
        $cep        = ([string]$ws.Cells.Item($row, $COL_CEP).Text).Trim()
        $escritorio = ([string]$ws.Cells.Item($row, $COL_ESCRITORIO).Text).Trim()
        $andar      = ([string]$ws.Cells.Item($row, $COL_ANDAR).Text).Trim()
        $site       = ([string]$ws.Cells.Item($row, $COL_SITE).Text).Trim()

        if (-not $display) {
            if ($nome -and $sobrenome) {
                $display = "$nome $sobrenome"
            } else {
                $display = $login
            }
        }

        try {

            # 1. RESOLVE UNIQUE LOGIN
            $loginFinal = Get-LoginUnico -LoginPlanilha $login -NomeCompleto $display

            if ($loginFinal -ne $login) {
                Write-Log "WARN" "  Login '$login' already exists. Replacing with: '$loginFinal'"
                $ws.Cells.Item($row, $COL_LOGIN).Value2 = $loginFinal
                $ws.Cells.Item($row, $COL_UPN).Value2   = "$loginFinal@$DomainDNS"
            }

            $login = $loginFinal

            $upn = Get-UPNUnico -BaseLogin $login -Dominio $DomainDNS
            $ws.Cells.Item($row, $COL_UPN).Value2 = $upn

            if (-not $email) { $email = "$login@$DomainDNS" }

            # 2. RESOLVE DESTINATION OU
            Write-Log "INFO" "  Resolving OUs: $empresa -> $depto -> Usuarios"
            $ouDestino = Resolve-OUDestino -Empresa $empresa -Departamento $depto

            # 3. RESOLVE MANAGER (optional)
            $managerDN = $null
            if ($gestorLogin) {
                try {
                    $managerDN = (Get-ADUser -Identity $gestorLogin -Server $dc -ErrorAction Stop).DistinguishedName
                    Write-Log "INFO" "  Manager: $gestorLogin"
                } catch {
                    Write-Log "WARN" "  Manager '$gestorLogin' not found in AD. Continuing without Manager."
                }
            }

            # 4. GENERATE TEMPORARY PASSWORD
            $senha       = Get-SenhaTemporaria
            $senhaSegura = ConvertTo-SecureString $senha -AsPlainText -Force

            # 5. CREATE USER — DISABLED
            $parametros = @{
                SamAccountName        = $login
                UserPrincipalName     = $upn
                Name                  = $display
                DisplayName           = $display
                GivenName             = $nome
                Surname               = $sobrenome
                EmailAddress          = $email
                Title                 = $cargo
                Department            = $depto
                Company               = $empresa
                Description           = $depto
                City                  = $cidade
                State                 = $estado
                Country               = "BR"
                PostalCode            = $cep
                Office                = $escritorio
                MobilePhone           = $celular
                HomePage              = $site
                Path                  = $ouDestino
                AccountPassword       = $senhaSegura
                Enabled               = $false
                ChangePasswordAtLogon = $TrocarSenhaPrimeiroLogon
                Server                = $dc
                ErrorAction           = "Stop"
            }
            if ($managerDN) { $parametros["Manager"] = $managerDN }

            New-ADUser @parametros

            Write-Log "OK" "  User created DISABLED: $login"
            Write-Log "OK" "  Target OU: $ouDestino"

            # 6. EXTRA ATTRIBUTES
            $extras = @{}
            $extras["countryCode"] = 76
            $extras["co"]          = "Brazil"

            if ($cpf)        { $extras["ipPhone"]      = "CPF: $cpf"  }
            if ($admissao)   { $extras["HomePhone"]     = $admissao    }
            if ($nascimento) { $extras["pager"]         = $nascimento  }
            if ($andar)      { $extras["postOfficeBox"] = $andar       }
            if ($email)      { $extras["mail"]          = $email       }

            $infoVal = ""
            if ($emailPess) { $infoVal  = "Personal email: $emailPess" }
            if ($endereco)  {
                if ($infoVal) {
                    $infoVal = "$infoVal | Address: $endereco"
                } else {
                    $infoVal = "Address: $endereco"
                }
            }
            if ($infoVal) { $extras["info"] = $infoVal }

            Set-ADUser -Identity $login -Replace $extras -Server $dc -ErrorAction SilentlyContinue
            Write-Log "OK" "  Extra attributes applied."

            # 7. WRITE RESULTS BACK TO SPREADSHEET
            $ws.Cells.Item($row, $COL_OUDESTINO).Value2       = $ouDestino
            $ws.Cells.Item($row, $COL_OUDESTINO).Font.Size    = 8
            $ws.Cells.Item($row, $COL_OUDESTINO).Font.Italic  = $true

            $senhaCript = Protect-Senha -Senha $senha
            $ws.Cells.Item($row, $COL_SENHA).Value2           = $senhaCript
            $ws.Cells.Item($row, $COL_SENHA).Interior.Color   = 3947580
            $ws.Cells.Item($row, $COL_SENHA).Font.Color       = 10132122
            $ws.Cells.Item($row, $COL_SENHA).Font.Size        = 8

            Set-StatusCelula -Celula $ws.Cells.Item($row, $COL_STATUS) -Status "Criado"
            $ws.Cells.Item($row, $COL_DATACRIA).Value2 = (Get-Date -Format "dd/MM/yyyy HH:mm")
            $ws.Cells.Item($row, $COL_OBS).Value2      = "Created DISABLED. Enable after access provisioning."

            $listaCriados += [PSCustomObject]@{
                Login   = $login
                Display = $display
                Empresa = $empresa
                Depto   = $depto
                OU      = $ouDestino
            }
            $criados++

        } catch {
            $errMsg   = $_.Exception.Message
            $jaExiste = $errMsg -match "already exists" -or $errMsg -match "object already exists" -or $errMsg -match "00002071"
            $upnDupl  = $errMsg -match "UPN value" -or $errMsg -match "not unique forest"

            if ($jaExiste) {
                Write-Log "INFO" "  '$login' already exists in AD."
                Set-StatusCelula -Celula $ws.Cells.Item($row, $COL_STATUS) -Status "Ja Existe"
                $ws.Cells.Item($row, $COL_DATACRIA).Value2 = (Get-Date -Format "dd/MM/yyyy HH:mm")
                $ws.Cells.Item($row, $COL_OBS).Value2      = "User already registered in AD"
                $ignorados++
            } elseif ($upnDupl) {
                # Duplicate UPN: leave as Pendente for next run to retry with new UPN
                Write-Log "WARN" "  Duplicate UPN for '$login'. Will retry on next run."
                $ws.Cells.Item($row, $COL_STATUS).Value2   = "Pendente"
                $ws.Cells.Item($row, $COL_STATUS).Interior.ColorIndex = 0
                $ws.Cells.Item($row, $COL_UPN).Value2      = ""
                $ws.Cells.Item($row, $COL_OBS).Value2      = "Duplicate UPN — awaiting reprocessing"
                $erros++
            } else {
                Write-Log "ERROR" "  Failed to create '$login': $errMsg"
                Set-StatusCelula -Celula $ws.Cells.Item($row, $COL_STATUS) -Status "Erro"
                $ws.Cells.Item($row, $COL_DATACRIA).Value2 = (Get-Date -Format "dd/MM/yyyy HH:mm")
                $ws.Cells.Item($row, $COL_OBS).Value2      = $errMsg
                $erros++
            }
        }

    }

    $wb.Save()
    Write-Log "INFO" "Spreadsheet saved successfully."

} catch {
    Write-Log "ERROR" "Unexpected error: $($_.Exception.Message)"
} finally {
    if ($wb)    { try { $wb.Close($false) } catch { } }
    if ($excel) { try { $excel.Quit()     } catch { } }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# ==============================================================================
# SUMMARY
# ==============================================================================

Write-Log "INFO" "============================================================"
Write-Log "INFO" " SUMMARY"
Write-Log "INFO" "  Total rows processed  : $totalLinhas"
Write-Log "INFO" "  Users created         : $criados  (DISABLED)"
Write-Log "INFO" "  Already existed       : $ignorados"
Write-Log "INFO" "  Errors                : $erros"
Write-Log "INFO" "============================================================"

if ($listaCriados.Count -gt 0) {
    Write-Log "OK" "Created users (DISABLED — require manual activation):"
    foreach ($u in $listaCriados) {
        Write-Log "OK" "  $($u.Login.PadRight(24)) $($u.Empresa) > $($u.Depto)"
        Write-Log "OK" "  $(' ' * 26)$($u.OU)"
    }
    Write-Log "INFO" ""
    Write-Log "INFO" "To ENABLE a single user:"
    Write-Log "INFO" "  Enable-ADAccount -Identity '<login>'"
    Write-Log "INFO" ""
    Write-Log "INFO" "To ENABLE all disabled accounts under a company OU:"
    Write-Log "INFO" "  Get-ADUser -SearchBase 'OU=COMPANY_A,$DomainDN' -Filter {Enabled -eq `$false} | Enable-ADAccount"
}

Write-Log "INFO" ""
Write-Log "INFO" "To DECRYPT a stored password (same account, same server):"
Write-Log "INFO" "  `$hash = '<paste value from column X>'"
Write-Log "INFO" "  `$s = `$hash | ConvertTo-SecureString"
Write-Log "INFO" "  [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR(`$s))"
