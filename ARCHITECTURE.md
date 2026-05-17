# M365-InventoryReport – Architecture

## Overview

Generates a multi-sheet **Excel workbook** (`.xlsx`) inventorying every major service area of a Microsoft 365 tenant. Designed as the first step in a tenant-to-tenant migration: understand what exists before you plan the move.

The tool authenticates via **Microsoft Graph API (beta)** and collects data from ~18 service areas. Optionally, it can also extract deep configuration data via the **Tenant Configuration Management (TCM)** snapshot API.

---

## Module layout

```
run_excel_report.py    CLI entry point — auth orchestration, run modes
graph_api.py           GraphClient — auth + HTTP helpers (pagination, retry, CSV/JSON reports, TCM)
excel_collectors.py    22 data collectors (18 service areas + 4 TCM)
excel_report.py        Excel writer (openpyxl, styled sheets)
setup_app.py           One-shot app registration creator
perms.json             Graph API permission GUID reference
tcm_discovery_results.json   List of TCM-supported resource types
requirements.txt       msal, requests, openpyxl
```

### Data flow

```
Azure CLI / Device Code / Client Secret
        │
        ▼
   GraphClient          ← graph_api.py  (auth + HTTP)
        │
        ▼
   collect_all_excel()  ← excel_collectors.py (22 collectors → dict)
        │
        ▼
   (optional TCM)       ← collect_tcm_*() — snapshot create/poll/download
        │
        ▼
   write_excel_report() ← excel_report.py (dict → .xlsx)
        │
        ▼
   <Org>_Migration_Scope_<date>.xlsx
```

---

## Authentication modes

| Mode | Flag | Notes |
|------|------|-------|
| **Azure CLI token** | `--az-cli` | Uses `az account get-access-token --resource https://graph.microsoft.com`. Delegated permissions only — usage reports and TCM will return empty. |
| **Device code (delegated)** | `--tenant-id` + `--client-id` | Interactive browser sign-in. Requires app registration with delegated permissions. |
| **Client secret (app-only)** | `--tenant-id` + `--client-id` + `--client-secret` | Recommended. Required for usage reports and TCM. |

### Required Graph API permissions

```
User.Read.All
Directory.Read.All
Group.Read.All
Organization.Read.All
Application.Read.All
Reports.Read.All
Sites.Read.All
Policy.Read.All
RoleManagement.Read.Directory
AuditLog.Read.All
IdentityRiskyUser.Read.All
SecurityEvents.Read.All
DeviceManagementManagedDevices.Read.All
DeviceManagementConfiguration.Read.All
DeviceManagementServiceConfig.Read.All
CrossTenantInformation.ReadBasic.All
InformationProtectionPolicy.Read.All
Bookings.Read.All
ConfigurationMonitoring.ReadWrite.All     # TCM only
```

---

## Collectors

Each collector is a `@_safe`-decorated function that catches exceptions and returns `None` on failure, so one broken endpoint doesn't crash the whole run.

The 22 sheets break down as:

| # | Sheet | Source |
|---|-------|--------|
| 1 | Overview | Graph API |
| 2 | Entra ID | Graph API |
| 3 | Entra ID_2 | TCM |
| 4 | Exchange Online | Usage reports |
| 5 | Exchange Online_2 | TCM |
| 6 | SharePoint Online | Graph API + reports |
| 7 | OneDrive | Usage reports |
| 8 | Teams | Usage reports |
| 9 | Teams_2 | TCM |
| 10 | Security & Compliance | Graph API |
| 11 | Intune | Graph API |
| 12 | Intune_2 | TCM |
| 13 | Applications | Graph API |
| 14 | M365 Apps Usage | Usage reports |
| 15 | Yammer | Usage reports |
| 16 | Planner | Graph API |
| 17 | Forms | License check |
| 18 | Power Platform | License check |
| 19 | Bookings | Graph API |
| 20 | To Do | License check |
| 21 | Project | License check |
| 22 | Visio | License check |

### SKU friendly-name mapping

`excel_collectors.py` includes a `SKU_NAMES` dictionary (~100 entries) that maps raw `skuPartNumber` values (e.g. `SPE_E3`) to human-readable names (e.g. `Microsoft 365 E3`).

---

## Key design patterns

- **`@_safe` decorator** — wraps each collector; logs errors but returns `None` so other collectors still run
- **Retry with backoff** — `_request_with_retry()` handles 429 (throttle) and 502/503/504 automatically
- **Pagination** — `get_all_pages()` follows `@odata.nextLink` until exhaustion
- **CSV + JSON report parsing** — `get_report_csv()` handles both CSV and JSON responses from `/reports/*` endpoints
- **`$count` with filters** — efficient counting via `ConsistencyLevel: eventual` header

---

## Dependencies

```
msal>=1.28.0        # Microsoft Authentication Library
requests>=2.31.0    # HTTP client
openpyxl>=3.1.0     # Excel (.xlsx) generation
```

---

## TCM — Tenant Configuration Management

The TCM API provides deep configuration extraction for Exchange Online, Teams, Entra ID, and Intune — covering policy-level settings that are not available through standard Graph API endpoints.

### How it works

1. **Create a snapshot job** — POST a list of resource types you want
2. **Poll for completion** — the job runs asynchronously (typically 30–120 seconds)
3. **Download results** — the completed snapshot provides a `resourceLocation` URL with full config data

### Prerequisites (one-time tenant setup)

Before using `--tcm`, the target tenant needs two Microsoft-owned service principals provisioned and permissions granted to your app.

> **Important**: TCM requires **app-only** (client credential) authentication. `--az-cli` mode uses delegated tokens which do **not** carry `ConfigurationMonitoring.ReadWrite.All`. Use `--client-secret` mode for TCM.

#### Step 1: Provision the TCM service principal

```bash
az rest --method POST --url "https://graph.microsoft.com/v1.0/servicePrincipals" \
  --body '{"appId": "03b07b79-c5bc-4b5e-9bfa-13acf4a99998"}'
```

- **TCM SP appId**: `03b07b79-c5bc-4b5e-9bfa-13acf4a99998`
- This is a Microsoft first-party app; creating the SP in your tenant "activates" TCM.

#### Step 2: Provision the M365 Admin Services service principal

```bash
az rest --method POST --url "https://graph.microsoft.com/v1.0/servicePrincipals" \
  --body '{"appId": "6b91db1b-f05b-405a-a0b2-e3f60b28d645"}'
```

#### Step 3: Grant permissions to the TCM service principal

The TCM SP needs **22 app role assignments** across two resource SPs, plus **2 directory roles** to retrieve configuration for all 4 workloads.

##### 3a. Microsoft Graph permissions (21)

Granted via `POST /v1.0/servicePrincipals/{graphSpId}/appRoleAssignments`:

| Permission | App Role GUID | Required by |
|---|---|---|
| `ConfigurationMonitoring.ReadWrite.All` | `cfa85bfb-2ee8-4e13-8e7f-489e57a015a1` | All (base TCM) |
| `Organization.Read.All` | `498476ce-e0fe-48b0-b801-37ba7e2685c6` | All |
| `Group.Read.All` | `5b567255-7703-4780-807c-7be8301ae99b` | Teams |
| `DeviceManagementConfiguration.Read.All` | `dc377aa6-52d8-4e23-b271-2a7ae04cedf3` | Intune |
| `DeviceManagementApps.Read.All` | `7a6ee1e7-141e-4cec-ae74-d9db155731ff` | Intune |
| `DeviceManagementManagedDevices.Read.All` | `2f51be20-0bb4-4fed-bf7b-db946066c75e` | Intune |
| `DeviceManagementServiceConfig.Read.All` | `06a5fe6d-c49d-46a7-b082-56b1b14103c7` | Intune |
| `DeviceManagementRBAC.Read.All` | `58ca0d9a-1575-47e1-a3cb-007ef2e4583b` | Intune |
| `DeviceManagementScripts.Read.All` | `c7a5be92-2b3d-4540-8a67-c96dcaae8b43` | Intune |
| `Policy.Read.All` | `246dd0d5-5bd0-4def-940b-0421030a5b68` | Entra |
| `Policy.Read.AuthenticationMethod` | `8e3bc81b-d2f3-4b7b-838c-32c88218d2f0` | Entra |
| `Policy.Read.ConditionalAccess` | `37730810-e9ba-4e46-b07e-8ca78d182097` | Entra |
| `Application.Read.All` | `9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30` | Entra |
| `User.Read.All` | `df021288-bdef-4463-88db-98f22de89214` | Entra |
| `RoleManagement.Read.Directory` | `483bed4a-2ad3-4361-a73b-c83ccdbdc53c` | Entra |
| `Directory.Read.All` | `7ab1d382-f21e-4acd-a863-ba3e13f7da61` | Entra |
| `EntitlementManagement.Read.All` | `c74fd47d-ed3c-45c3-9a9e-b8676de685d2` | Entra |
| `AdministrativeUnit.Read.All` | `134fd756-38ce-4afd-ba33-e9623dbe66c2` | Entra |
| `IdentityProvider.Read.All` | `e321f0bb-e7f7-481e-bb28-e3b0b32d4bd0` | Entra |
| `RoleEligibilitySchedule.Read.Directory` | `ff278e11-4a33-4d0c-83d2-d01dc58929a5` | Entra |
| `Team.ReadBasic.All` | `2280dda6-0bfd-44ee-a2f4-cb867cfc4c1e` | Teams |

##### 3b. Office 365 Exchange Online permission (1)

Granted via `POST /v1.0/servicePrincipals/{exchangeSpId}/appRoleAssignments`:

| Permission | App Role GUID | Exchange Online SP appId |
|---|---|---|
| `Exchange.ManageAsApp` | `dc50a0fb-09a3-484d-be87-e023b12c6440` | `00000002-0000-0ff1-ce00-000000000000` |

##### 3c. Directory roles (2)

Assigned via `POST /v1.0/roleManagement/directory/roleAssignments`:

| Role | Role Template ID | Purpose |
|---|---|---|
| **Global Reader** | `f2ef992c-3afb-46b9-b7cf-a126ee74c451` | Read-only access across all services |
| **Security Reader** | `5d6b6bb7-de71-4623-b4af-96380a352509` | Read security configuration data |

##### Granting permissions (Python example)

`az rest --body` has JSON quoting issues on Windows. Use Python with `urllib.request`:

```python
import json, subprocess, urllib.request

token = subprocess.check_output(
    ["az", "account", "get-access-token",
     "--resource", "https://graph.microsoft.com", "--query", "accessToken", "-o", "tsv"],
).decode().strip()

def grant(url, body):
    req = urllib.request.Request(url, json.dumps(body).encode(),
        {"Authorization": f"Bearer {token}", "Content-Type": "application/json"})
    try:
        urllib.request.urlopen(req)
        print(f"OK: {body.get('appRoleId', body.get('roleDefinitionId', ''))}")
    except urllib.error.HTTPError as e:
        print(f"ERR {e.code}: {e.read().decode()[:200]}")

GRAPH_SP    = "<graph-sp-objectId>"       # az ad sp show --id 00000003-0000-0000-c000-000000000000 --query id -o tsv
EXCHANGE_SP = "<exchange-sp-objectId>"    # az ad sp show --id 00000002-0000-0ff1-ce00-000000000000 --query id -o tsv
TCM_SP      = "<tcm-sp-objectId>"         # az ad sp show --id 03b07b79-c5bc-4b5e-9bfa-13acf4a99998 --query id -o tsv

# Grant Graph permissions (repeat for each GUID in §3a)
for role_id in ["cfa85bfb-...", "498476ce-...", ...]:
    grant(f"https://graph.microsoft.com/v1.0/servicePrincipals/{GRAPH_SP}/appRoleAssignments",
          {"principalId": TCM_SP, "resourceId": GRAPH_SP, "appRoleId": role_id})

# Grant Exchange.ManageAsApp
grant(f"https://graph.microsoft.com/v1.0/servicePrincipals/{EXCHANGE_SP}/appRoleAssignments",
      {"principalId": TCM_SP, "resourceId": EXCHANGE_SP, "appRoleId": "dc50a0fb-09a3-484d-be87-e023b12c6440"})

# Assign directory roles
for role_tmpl in ["f2ef992c-3afb-46b9-b7cf-a126ee74c451", "5d6b6bb7-de71-4623-b4af-96380a352509"]:
    grant("https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments",
          {"@odata.type": "#microsoft.graph.unifiedRoleAssignment",
           "roleDefinitionId": role_tmpl, "principalId": TCM_SP,
           "directoryScopeId": "/"})
```

#### Step 4: Create your own app registration

Your app registration needs `ConfigurationMonitoring.ReadWrite.All` (application permission) with admin consent. This is the app whose `--client-id` and `--client-secret` you pass on the command line.

`setup_app.py` automates this for you.

### API limits

| Limit | Value |
|-------|-------|
| Resources per month per tenant | 20,000 |
| Visible snapshots | 12 |
| Snapshot retention | 7 days |
| Resources per day (monitors) | 800 |
| Max monitors | 30 |

### TCM displayName rules

The `createSnapshot` API requires a `displayName` for each job with strict validation:
- **Allowed characters**: alphabets, numbers, and spaces only (no hyphens, underscores, etc.)
- **Length**: 8–32 characters
- The tool uses the format `Inv YYYYMMDD HHMMSS` (e.g. `Inv 20260325 183949`)

### Snapshot job status values

| Status | Meaning |
|--------|---------|
| `notStarted` | Job queued but not yet processing |
| `running` | Actively collecting configuration data |
| `succeeded` | All requested resources collected successfully |
| `partiallySuccessful` | Some resources collected; others failed (usually missing permissions or workload-specific issues) |
| `failed` | Job failed entirely |

### 409 conflict handling

If `createSnapshot` returns HTTP 409 (duplicate name), the collector falls back to listing existing jobs via `GET configurationSnapshotJobs` and reuses the most recent job with `running`, `succeeded`, or `partiallySuccessful` status.

### Available resource types

`tcm_discovery_results.json` ships with the tool and lists all resource types supported by TCM.

Resource type names follow the convention `microsoft.<workload>.<resourceType>` in camelCase.

#### Exchange Online (~50 types)

Key types used: `acceptedDomain`, `antiPhishPolicy`, `antiPhishRule`, `dkimSigningConfig`, `hostedConnectionFilterPolicy`, `hostedContentFilterPolicy`, `hostedOutboundSpamFilterPolicy`, `inboundConnector`, `malwareFilterPolicy`, `omeConfiguration`, `organizationConfig`, `outboundConnector`, `owaMailboxPolicy`, `remoteDomain`, `safeAttachmentPolicy`, `safeLinksPolicy`, `sharingPolicy`, `transportConfig`, `transportRule`.

#### Microsoft Teams (~40 types)

Key types used: `callingPolicy`, `channelsPolicy`, `clientConfiguration`, `federationConfiguration`, `meetingPolicy`, `messagingPolicy`, `appPermissionPolicy`, `appSetupPolicy`, `guestCallingConfiguration`, `guestMeetingConfiguration`, `guestMessagingConfiguration`, `updateManagementPolicy`, `upgradeConfiguration`.

#### Microsoft Entra (~30 types)

Key types used: `authenticationMethodPolicy`, `authorizationPolicy`, `conditionalAccessPolicy`, `crossTenantAccessPolicy`, `crossTenantAccessPolicyConfigurationDefault`, `externalIdentityPolicy`, `groupLifecyclePolicy`, `namedLocationPolicy`, `securityDefaults`, `tokenLifetimePolicy`.

#### Microsoft Intune (~50 types)

Key types used: `deviceCompliancePolicyWindows10`, `deviceConfigurationPolicyWindows10`, `deviceEnrollmentLimitRestriction`, `deviceEnrollmentPlatformRestriction`, `appProtectionPolicyAndroid`, `appProtectionPolicyiOS`, `endpointDetectionAndResponsePolicyWindows10`.

---

## Run

```powershell
# Standard inventory + TCM snapshot (all workloads) — MUST use client-secret mode
python run_excel_report.py --tenant-id <TID> --client-id <CID> --client-secret <SECRET> --tcm

# Without TCM (faster, ~1 min vs ~10 min)
python run_excel_report.py --tenant-id <TID> --client-id <CID> --client-secret <SECRET>

# Quick test with Azure CLI auth (limited data)
python run_excel_report.py --az-cli
```
