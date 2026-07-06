# AD Automation — PowerShell Scripts for Active Directory Management

Automated provisioning of users and OU structure in Active Directory using PowerShell.  
Built for multi-company environments (holding groups) running Windows Server 2019+ / AD DS.

---

## 📋 Overview

This project solves a common corporate challenge: HR submits new hires in a spreadsheet and IT needs to create AD accounts automatically, placing each user in the correct Organizational Unit based on company + department.

**What it does:**
- Creates the entire OU tree for a multi-company group from scratch
- Reads a spreadsheet (`Novo-UsuarioAD.xlsx`) and creates AD accounts automatically
- Runs as a Windows Scheduled Task every 10 minutes — fully unattended
- Accounts are created **disabled** and require manual activation after access provisioning
- Writes results (OU path, encrypted temp password, status) back to the spreadsheet

---

## 🗂️ Project Structure

```
ad-automation/
├── scripts/
│   ├── 1_Criar_OUs_AD.ps1            # Step 1 — Build the OU tree
│   ├── 2_Novo_UsuarioAD.ps1          # Step 2 — User provisioning engine
│   ├── 3_Registrar_Tarefa_Agendada.ps1  # Step 3 — Register Windows Scheduled Task
│   └── 4_Criar_Usuario_Teste.ps1     # Utility — Create a test user interactively
├── docs/
│   └── estrutura_planilha.md         # Spreadsheet column reference
└── README.md
```

---

## ⚙️ Prerequisites

| Requirement | Details |
|---|---|
| OS | Windows Server 2019 or later |
| PowerShell | 5.1+ |
| RSAT | ActiveDirectory module (`Install-WindowsFeature RSAT-AD-PowerShell`) |
| Excel | Microsoft Excel installed (COM automation for spreadsheet read/write) |
| Permissions | Domain Admin or delegated OU Create/Write permissions |

---

## 🚀 Quick Start

### Step 1 — Create the OU structure (run once)
```powershell
# Edit $domainDN and company/department names to match your environment
.\scripts\1_Criar_OUs_AD.ps1
```

### Step 2 — Prepare the spreadsheet
Fill `Novo-UsuarioAD.xlsx` with employee data (see `docs/estrutura_planilha.md`).  
Set column Y (`Status`) = `Pendente` for rows you want processed.

### Step 3 — Register the Scheduled Task (run once as Administrator)
```powershell
.\scripts\3_Registrar_Tarefa_Agendada.ps1
```
This registers a task that runs `2_Novo_UsuarioAD.ps1` every **10 minutes**, automatically.

### Step 4 — Enable accounts after access provisioning
```powershell
# Enable a single account
Enable-ADAccount -Identity "john.doe"

# Enable all disabled accounts in a company OU
Get-ADUser -SearchBase "OU=COMPANY_A,DC=yourdomain,DC=com" -Filter {Enabled -eq $false} | Enable-ADAccount
```

---

## 🔐 Security Notes

- Temporary passwords are generated per-run and stored **DPAPI-encrypted** in the spreadsheet (column X). Only the service account that created them can decrypt.
- Accounts are created **disabled** by design — enabling is a deliberate manual step.
- The scheduled task runs as a domain administrator account. Follow least-privilege principles and consider a dedicated service account with delegated rights only.
- Never commit the `.xlsx` file with real employee data to version control.

---

## 🗺️ OU Design

The scripts implement a 3-level hierarchy:

```
DC=yourdomain,DC=com
└── OU=COMPANY_A
    ├── OU=BACKOFFICE
    │   ├── OU=Finance
    │   │   ├── OU=Usuarios
    │   │   ├── OU=Grupos
    │   │   ├── OU=Computadores
    │   │   ├── OU=Desativados
    │   │   └── OU=Contas de Servicos
    │   └── OU=...
    ├── OU=TECH
    │   └── OU=...
    └── OU=COMERCIAL
        ├── OU=Usuarios
        └── OU=...
└── OU=COMPANY_B
    └── OU=...
└── OU=TERCEIROS
└── OU=COMPUTADORES DESATIVADOS
```

Each leaf department automatically gets 5 sub-OUs: `Usuarios`, `Grupos`, `Computadores`, `Desativados`, `Contas de Servicos`.

---

## 📊 Spreadsheet Columns (`Novo-UsuarioAD.xlsx`)

See full reference in [`docs/estrutura_planilha.md`](docs/estrutura_planilha.md).

Key columns filled by the script (do not edit manually):
| Column | Field | Description |
|---|---|---|
| W | OU Destino | Full DN of the OU where the user was created |
| X | Senha | DPAPI-encrypted temporary password |
| Y | Status | `Pendente` → `Criado` / `Ja Existe` / `Erro` |
| Z | Data Criação | Timestamp of creation |
| AA | Observação | Error message or notes |

---

## 🧪 Testing

Use `4_Criar_Usuario_Teste.ps1` to interactively create a test account in any OU — useful for validating the OU structure before running the full automation.

---

## 📄 License

MIT — free to use, modify and share.

---

## 🤝 Contributing

Pull requests welcome. If you adapt this for your environment, consider sharing your OU design as an example.
