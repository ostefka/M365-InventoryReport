# M365-InventoryReport

> **A multi-sheet Excel inventory of a Microsoft 365 tenant — designed as the first step in a tenant-to-tenant migration.**

Generates a comprehensive **Excel workbook** (`.xlsx`) inventorying every major service area of an M365 tenant (Entra ID, Exchange Online, SharePoint, OneDrive, Teams, Intune, security, licensing, etc.). Optionally extracts **deep configuration snapshots** via the Tenant Configuration Management (TCM) API for Exchange, Teams, Entra ID, and Intune.

The output is a single `.xlsx` with **22 sheets** — easy to share, easy to filter, easy to use as input for migration scoping.

---

## Quick start

```powershell
# 1. Clone
git clone https://github.com/<your-org>/M365-InventoryReport.git
cd M365-InventoryReport

# 2. Create & activate venv
python -m venv .venv
.\.venv\Scripts\Activate.ps1            # Windows
# source .venv/bin/activate              # macOS/Linux

# 3. Install dependencies
pip install -r requirements.txt

# 4. Create an app registration (one-time per tenant — see "App registration" below)
python setup_app.py

# 5. Run the report
python run_excel_report.py `
  --tenant-id <TENANT_ID> `
  --client-id <CLIENT_ID> `
  --client-secret "<CLIENT_SECRET>" `
  --tcm
```

The output file is named `<OrgName>_Migration_Scope_<YYYYMMDD>.xlsx`.

---

## Authentication options

| Mode | Flags | When to use |
|------|-------|-------------|
| **Client credentials** | `--tenant-id` + `--client-id` + `--client-secret` | **Recommended.** App-only, no user interaction. Required for usage reports and TCM. |
| **Azure CLI** | `--az-cli` | Quick test with your own delegated token. Usage reports and TCM will be empty. |
| **Device code** | `--tenant-id` + `--client-id` | Interactive browser sign-in. Delegated permissions. |

---

## App registration setup

`setup_app.py` automates the steps below, but you can also do them manually in the Azure Portal.

### 1. Create the app

```powershell
az login --tenant <TENANT_ID>
python setup_app.py                        # uses default name "M365-TenantInventoryReport"
# or:
python setup_app.py --name "MyOwnAppName"
```

The script:
- Creates the app registration (or reuses one with the same name)
- Creates a new client secret (valid 1 year)
- Creates the service principal
- Grants application permissions on Microsoft Graph
- Attempts admin consent (you may still need to confirm in the portal)

The output prints `tenant-id`, `client-id`, and `client-secret` — save the secret immediately, it won't be shown again.

### 2. Required Graph API permissions (application type)

| Permission | Purpose |
|-----------|---------|
| `User.Read.All` | User inventory |
| `Directory.Read.All` | Groups, roles, admin units |
| `Group.Read.All` | Group counts, Teams-enabled groups |
| `Organization.Read.All` | Tenant info, domains |
| `Application.Read.All` | App registrations, enterprise apps |
| `Reports.Read.All` | Usage reports (EXO, SPO, OneDrive, Teams) |
| `Sites.Read.All` | SharePoint site inventory |
| `Policy.Read.All` | Conditional access, authorization policies |
| `RoleManagement.Read.Directory` | Directory roles |
| `AuditLog.Read.All` | Auth methods, MFA stats |
| `IdentityRiskyUser.Read.All` | Risky user counts |
| `SecurityEvents.Read.All` | Secure Score |
| `DeviceManagementManagedDevices.Read.All` | Intune devices |
| `DeviceManagementConfiguration.Read.All` | Intune policies |
| `DeviceManagementServiceConfig.Read.All` | Intune service config |
| `CrossTenantInformation.ReadBasic.All` | Cross-tenant access partners |
| `InformationProtectionPolicy.Read.All` | Sensitivity labels |
| `Bookings.Read.All` | Microsoft Bookings |
| `ConfigurationMonitoring.ReadWrite.All` | **TCM** snapshots (optional) |

All are **read-only** except `ConfigurationMonitoring.ReadWrite.All`, which is the canonical TCM permission (the "Write" allows creating snapshot *jobs* — the data returned is still read-only).

### 3. Grant admin consent

In the Azure Portal: **App registrations → \<your app\> → API permissions → Grant admin consent for \<tenant\>**.

---

## CLI reference

```
python run_excel_report.py [OPTIONS]

Options:
  --tenant-id        Azure AD Tenant ID
  --client-id        App Registration Client ID
  --client-secret    Client secret (enables app-only auth)
  --az-cli           Use Azure CLI token instead
  --tcm              Include TCM deep configuration snapshots
  --output           Custom output file path
  -v, --verbose      Debug-level logging
```

### Examples

```powershell
# Full report with TCM (recommended)
python run_excel_report.py --tenant-id <TID> --client-id <CID> --client-secret "<SECRET>" --tcm

# Without TCM (faster, ~1 min vs ~10 min)
python run_excel_report.py --tenant-id <TID> --client-id <CID> --client-secret "<SECRET>"

# Quick test with Azure CLI auth (limited data)
python run_excel_report.py --az-cli

# Custom output name
python run_excel_report.py --tenant-id <TID> --client-id <CID> --client-secret "<SECRET>" --tcm --output "Contoso_report.xlsx"
```

---

## Report structure (22 sheets)

| # | Sheet | Source | Content |
|---|-------|--------|---------|
| 1 | **Overview** | Graph API | Org info, domains, all license SKUs with counts |
| 2 | **Entra ID** | Graph API | Users (full list), groups, directory roles, admin units |
| 3 | **Entra ID_2** | TCM | Entra config: CA policies, auth methods, cross-tenant, security defaults, token lifetime (11 resource types) |
| 4 | **Exchange Online** | Usage reports | Mailbox inventory with storage, items, archive status, email activity, client usage |
| 5 | **Exchange Online_2** | TCM | EXO config: transport rules, connectors, anti-phish/spam/malware policies, DKIM, shared mailboxes, RBAC roles (40 resource types) |
| 6 | **SharePoint Online** | Graph API + reports | Site inventory via getAllSites (URLs, storage) |
| 7 | **OneDrive** | Usage reports | Per-account storage, files, last active |
| 8 | **Teams** | Usage reports | Teams groups, user activity (messages/calls/meetings), device platforms |
| 9 | **Teams_2** | TCM | Teams config: meeting/messaging/calling policies, federation, guest config, emergency calling (29 resource types) |
| 10 | **Security & Compliance** | Graph API | Secure Score, Conditional Access policies, named locations, MFA/SSPR stats, risky users, sensitivity labels, cross-tenant partners |
| 11 | **Intune** | Graph API | Managed devices (OS, compliance, ownership), compliance policies, config profiles, Autopilot |
| 12 | **Intune_2** | TCM | Intune config: compliance/config policies per platform, app protection, enrollment, EDR (13 resource types) |
| 13 | **Applications** | Graph API | App registrations (credential health), enterprise apps (SP type, SSO mode) |
| 14 | **M365 Apps Usage** | Usage reports | Office app activations by platform |
| 15 | **Yammer** | Usage reports | Activity counts (if in use) |
| 16 | **Planner** | Graph API | Plans found across groups |
| 17 | **Forms** | License check | Forms license presence |
| 18 | **Power Platform** | License check | Power Apps/Automate license inventory |
| 19 | **Bookings** | Graph API | Booking businesses |
| 20 | **To Do** | License check | To Do presence |
| 21 | **Project** | License check | Project license inventory |
| 22 | **Visio** | License check | Visio license inventory |

Sheets marked **_2** contain TCM deep configuration data (only present when `--tcm` is used).

---

## TCM (Tenant Configuration Management)

TCM extracts the actual **policy/configuration objects** from Exchange, Teams, Entra ID, and Intune via the Graph `/admin/configurationManagement/configurationSnapshots` API.

### Supported resource types (93 total)

| Workload | Count | Examples |
|----------|-------|---------|
| **Exchange** | 40 | transportRule, acceptedDomain, antiPhishPolicy, inboundConnector, dkimSigningConfig, sharedMailbox, roleGroup, quarantinePolicy |
| **Teams** | 29 | meetingPolicy, messagingPolicy, callingPolicy, federationConfiguration, emergencyCallingPolicy, voiceRoutingPolicy |
| **Entra ID** | 11 | conditionalAccessPolicy, authenticationMethodPolicy, authorizationPolicy, crossTenantAccessPolicy, securityDefaults |
| **Intune** | 13 | deviceCompliancePolicyWindows10, deviceConfigurationPolicyiOS, appProtectionPolicyAndroid, endpointDetectionAndResponsePolicyWindows10 |

TCM only supports these 4 workloads. SharePoint, OneDrive, Purview, Defender, Viva, and Power Platform are **not** supported by TCM.

### TCM API limits
- 20,000 resources / month / tenant
- Max 12 visible snapshots
- 7-day retention

### Required permission
`ConfigurationMonitoring.ReadWrite.All` (application type)

> **TCM requires app-only auth.** `--az-cli` mode cannot be combined with `--tcm` because `ConfigurationMonitoring.ReadWrite.All` is an application permission that is not available via delegated user tokens.

---

## File structure

```
run_excel_report.py      CLI entry point
excel_collectors.py      22 data collectors (18 service areas + 4 TCM)
excel_report.py          Excel writer (openpyxl, styled sheets)
graph_api.py             GraphClient — auth + HTTP helpers (pagination, retry, TCM)
setup_app.py             One-shot app registration creator
perms.json               Graph API permission GUID reference
tcm_discovery_results.json   List of TCM-supported resource types
requirements.txt         msal, requests, openpyxl
```

See [ARCHITECTURE.md](./ARCHITECTURE.md) for the detailed design.

---

## Troubleshooting

| Problem | Cause | Fix |
|---------|-------|-----|
| EXO/SPO/OneDrive/Teams sheets empty | Missing `Reports.Read.All` | Use client credentials auth, not `--az-cli` |
| SPO shows sites but no URLs | Tenant privacy obfuscates usage reports | SPO uses `getAllSites` API — confirm `Sites.Read.All` is granted |
| TCM returns 403 | Missing `ConfigurationMonitoring.ReadWrite.All` | Grant the permission and admin consent |
| TCM snapshot "partiallySuccessful" | Some resource types have no data in tenant | Normal — empty types are skipped |
| Planner shows 403 errors | App permissions can't enumerate all groups' plans | Expected with app-only auth — shows plans from accessible groups |
| Slow runtime (~10 min) | TCM snapshots take 1–3 min each (4 snapshots) | Drop `--tcm` for a fast ~1 min run |

---

## Security notes

- **Never commit `tenant_data.json` or any generated `.xlsx` / `.docx` file** — they contain real tenant data (users, group names, mailbox sizes, policy content). The included `.gitignore` excludes them.
- **Never commit a client secret.** Keep secrets in environment variables, a password manager, or Key Vault. The CLI accepts `--client-secret` from the command line.
- All Graph permissions used are **read-only** except `ConfigurationMonitoring.ReadWrite.All` (which only creates snapshot jobs — the returned data is read-only configuration).
- The app uses `signInAudience = AzureADMyOrg`, so it can only be used in the tenant where it was created.

---

## License

[MIT](./LICENSE)
