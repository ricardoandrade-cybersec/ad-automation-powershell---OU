# Spreadsheet Reference — Novo-UsuarioAD.xlsx

## Tab Name
The script looks for a tab named `Usuarios` (case-insensitive). If not found, it uses the first tab.

## Row Layout
- Rows 1–4: Headers (script skips these)
- Row 5 onwards: Employee data

## Column Map

| Col | Field | Required | Notes |
|-----|-------|----------|-------|
| A | Login (SamAccountName) | Yes | e.g. `john.doe` |
| B | UPN | No | Auto-filled by script if blank |
| C | First Name | Yes | |
| D | Last Name | Yes | |
| E | Display Name | Yes | Full name shown in AD |
| F | Corporate Email | No | Defaults to `login@yourdomain.com` |
| G | Personal Email | No | Stored in AD `info` field |
| H | Job Title | No | |
| I | Department | Yes | Must match an existing OU name under the company |
| J | Company | Yes | Must be one of: `COMPANY_A`, `COMPANY_B`, etc. (UPPERCASE) |
| K | Manager Login | No | SamAccountName of the manager; sets AD Manager attribute |
| L | Tax ID (CPF) | No | Stored in AD `ipPhone` attribute |
| M | Hire Date | No | Stored in AD `HomePhone` attribute |
| N | Birth Date | No | Stored in AD `pager` attribute |
| O | Mobile Phone | No | |
| P | Street Address | No | Stored in AD `info` field |
| Q | City | No | |
| R | State | No | |
| S | ZIP / Postal Code | No | |
| T | Office | No | |
| U | Floor | No | Stored in AD `postOfficeBox` attribute |
| V | Website | No | |
| W | **[SCRIPT]** OU Destination | — | Auto-filled after creation |
| X | **[SCRIPT]** Encrypted Password | — | DPAPI-encrypted; do not edit |
| Y | **[SCRIPT]** Status | — | Set to `Pendente` to trigger processing |
| Z | **[SCRIPT]** Creation Date | — | Auto-filled after creation |
| AA | **[SCRIPT]** Notes / Error | — | Auto-filled after creation |

## Status Values (Column Y)

| Value | Meaning |
|-------|---------|
| `Pendente` | Row will be processed on next script run |
| `Criado` | User created successfully (account is **disabled**) |
| `Ja Existe` | User already exists in AD — skipped |
| `Erro` | Error occurred — see column AA for details |

## Important Notes

1. **Columns W–AA are auto-managed by the script.** Do not edit them manually.
2. The script only processes rows where **column Y = `Pendente`**.
3. Accounts are created **disabled**. After provisioning access (M365, VPN, etc.), run:
   ```powershell
   Enable-ADAccount -Identity "john.doe"
   ```
4. The temp password (col X) is encrypted with Windows DPAPI — only the service account that created it can decrypt it. To decrypt:
   ```powershell
   $hash = "<paste col X value>"
   $s = $hash | ConvertTo-SecureString
   [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($s))
   ```
5. **Do not commit this spreadsheet to version control** — it contains employee personal data.

## Example Row

| A | C | D | E | H | I | J | Y |
|---|---|---|---|---|---|---|---|
| john.doe | John | Doe | John Doe | Software Engineer | Engineering | COMPANY_A | Pendente |
