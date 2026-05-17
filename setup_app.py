"""
Create (or reuse) an app registration for the M365 Tenant Inventory Report.
Grants application permissions for Reports, Directory, etc.
Creates a client secret and outputs the credentials.

Usage:
    python setup_app.py                       # uses default app name
    python setup_app.py --name MyOwnAppName   # custom app name
"""
from graph_api import GraphClient
import argparse, subprocess, json, datetime, time, sys

DEFAULT_APP_NAME = "M365-TenantInventoryReport"

# Microsoft Graph resource app ID
GRAPH_RESOURCE_ID = "00000003-0000-0000-c000-000000000000"

# Application permissions (Role type) we need
REQUIRED_PERMISSIONS = {
    # Reports
    "230c1aed-a721-4c5d-9cb4-a90514e508ef": "Reports.Read.All",
    # Directory
    "7ab1d382-f21e-4acd-a863-ba3e13f7da61": "Directory.Read.All",
    # Users
    "df021288-bdef-4463-88db-98f22de89214": "User.Read.All",
    # Groups
    "5b567255-7703-4780-807c-7be8301ae99b": "Group.Read.All",
    # Applications
    "9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30": "Application.Read.All",
    # Organization
    "498476ce-e0fe-48b0-b801-37ba7e2685c6": "Organization.Read.All",
    # Audit Logs
    "b0afded3-3588-46d8-8b3d-9842eff778da": "AuditLog.Read.All",
    # Intune managed devices
    "2f51be20-0bb4-4fed-bf7b-db946066c75e": "DeviceManagementManagedDevices.Read.All",
    # Intune config
    "dc377aa6-52d8-4e23-b271-b3b7f0e1d211": "DeviceManagementConfiguration.Read.All",
    # Intune service config
    "06a5fe6d-c49d-46a7-b082-56b1b14103c7": "DeviceManagementServiceConfig.Read.All",
    # Role management
    "483bed4a-2ad3-4361-a73b-c83ccdbdc53c": "RoleManagement.Read.Directory",
    # Security
    "bf394140-e372-4bf9-a898-299cfc7564e5": "SecurityEvents.Read.All",
    # Policy
    "246dd0d5-5bd0-4def-940b-0421030a5b68": "Policy.Read.All",
    # Identity risky users
    "dc5007c0-2d7d-4c42-879c-2dab87571379": "IdentityRiskyUser.Read.All",
    # Cross tenant
    "cac88765-0571-4571-967d-5b0e2bcc26ce": "CrossTenantInformation.ReadBasic.All",
    # Bookings
    "6e0aced3-e1bb-4c25-8823-3021e8571b94": "Bookings.Read.All",
    # Mail (for mailbox settings read)
    "810c84a8-4a9e-49e6-bf7d-12d183f40d01": "Mail.Read",
    # Sites (for SPO)
    "332a536c-c7ef-4017-ab91-336970924f0d": "Sites.Read.All",
    # InformationProtection
    "19da66cb-0fb0-4390-b071-ebc76a349482": "InformationProtectionPolicy.Read.All",
}


def main():
    parser = argparse.ArgumentParser(description="Create or reuse an Entra ID app registration for the M365 Tenant Inventory Report.")
    parser.add_argument("--name", default=DEFAULT_APP_NAME, help=f"App registration display name (default: {DEFAULT_APP_NAME}).")
    args = parser.parse_args()
    app_name = args.name

    proc = subprocess.run(
        ['az', 'account', 'get-access-token', '--resource', 'https://graph.microsoft.com', '--output', 'json'],
        capture_output=True, text=True, shell=True
    )
    if proc.returncode != 0:
        print(f"ERROR: {proc.stderr}")
        sys.exit(1)
    token_data = json.loads(proc.stdout)
    token = token_data['accessToken']
    tenant_id = token_data.get('tenant', '')

    c = GraphClient(tenant_id, 'az-cli')
    c.authenticate_with_token(token)

    # Check if app already exists
    existing = c.get_json(f"applications", params={"$filter": f"displayName eq '{app_name}'", "$select": "id,appId,displayName,passwordCredentials"})
    apps = existing.get("value", []) if existing else []

    if apps:
        app = apps[0]
        print(f"Found existing app: {app['displayName']}")
        print(f"  AppId (client_id): {app['appId']}")
        print(f"  ObjectId: {app['id']}")

        # Check if it has a valid secret
        creds = app.get('passwordCredentials', []) or []
        valid_secret = None
        now = datetime.datetime.now(datetime.timezone.utc)
        for cr in creds:
            end = cr.get('endDateTime', '')
            if end:
                try:
                    end_dt = datetime.datetime.fromisoformat(end.replace('Z', '+00:00'))
                    if end_dt > now:
                        valid_secret = cr
                        print(f"  Has valid secret (hint={cr.get('hint','')}, expires={str(end)[:10]})")
                except: pass

        if not valid_secret:
            print("  No valid secret found. Creating one...")
            secret = _create_secret(c, app['id'])
            if secret:
                print(f"\n  NEW SECRET VALUE: {secret}")
                print(f"  (Save this — it won't be shown again)")
        else:
            print("  Secret already exists. If you need a new one, delete the old ones first.")
            print("  Or create a new secret manually.")
            # Create a new one anyway for this run
            secret = _create_secret(c, app['id'])
            if secret:
                print(f"\n  NEW SECRET VALUE: {secret}")

        app_id = app['appId']
        obj_id = app['id']
    else:
        print(f"Creating new app registration: {app_name}")
        body = {
            "displayName": app_name,
            "signInAudience": "AzureADMyOrg",
            "requiredResourceAccess": [
                {
                    "resourceAppId": GRAPH_RESOURCE_ID,
                    "resourceAccess": [
                        {"id": pid, "type": "Role"}
                        for pid in REQUIRED_PERMISSIONS.keys()
                    ]
                }
            ],
        }
        result = c.post_json("applications", body)
        if not result:
            print("ERROR: Failed to create app registration")
            sys.exit(1)

        app_id = result.get('appId', '')
        obj_id = result.get('id', '')
        print(f"  Created! AppId: {app_id}")
        print(f"  ObjectId: {obj_id}")

        # Create a secret
        secret = _create_secret(c, obj_id)
        if secret:
            print(f"\n  SECRET VALUE: {secret}")
            print(f"  (Save this — it won't be shown again)")

        # Create service principal
        print("\nCreating service principal...")
        sp_body = {"appId": app_id}
        sp = c.post_json("servicePrincipals", sp_body)
        if sp:
            sp_id = sp.get('id', '')
            print(f"  Service principal created: {sp_id}")

            # Grant admin consent
            print("\nGranting admin consent for all permissions...")
            _grant_admin_consent(c, sp_id, tenant_id)
        else:
            print("  WARNING: Failed to create service principal. Grant consent manually.")

    print(f"\n{'='*60}")
    print(f"Tenant ID:  {tenant_id}")
    print(f"Client ID:  {app_id}")
    print(f"Permissions: {len(REQUIRED_PERMISSIONS)} Graph API application permissions")
    print(f"\nRequired permissions:")
    for name in sorted(REQUIRED_PERMISSIONS.values()):
        print(f"  - {name}")
    print(f"\nUsage:")
    print(f"  python run_excel_report.py --tenant-id {tenant_id} --client-id {app_id} --client-secret <SECRET>")


def _create_secret(c, obj_id):
    """Add a client secret to the app registration."""
    body = {
        "passwordCredential": {
            "displayName": "TenantInventoryReport",
            "endDateTime": (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(days=365)).isoformat(),
        }
    }
    result = c.post_json(f"applications/{obj_id}/addPassword", body)
    if result:
        return result.get('secretText', '')
    return None


def _grant_admin_consent(c, sp_id, tenant_id):
    """Grant admin consent by creating appRoleAssignments for the service principal."""
    import requests

    # Get the Microsoft Graph service principal ID in this tenant
    graph_sp = c.get_json("servicePrincipals", params={"$filter": f"appId eq '{GRAPH_RESOURCE_ID}'", "$select": "id"})
    if not graph_sp or not graph_sp.get('value'):
        print("  WARNING: Could not find Microsoft Graph service principal")
        return

    graph_sp_id = graph_sp['value'][0]['id']
    granted = 0
    failed = 0

    for perm_id, perm_name in REQUIRED_PERMISSIONS.items():
        body = {
            "principalId": sp_id,
            "resourceId": graph_sp_id,
            "appRoleId": perm_id,
        }
        result = c.post_json(f"servicePrincipals/{sp_id}/appRoleAssignments", body)
        if result:
            granted += 1
        else:
            failed += 1
            print(f"  Failed to grant: {perm_name}")

    print(f"  Granted {granted}/{len(REQUIRED_PERMISSIONS)} permissions ({failed} failed)")


if __name__ == "__main__":
    main()
