"""
M365 Tenant Migration Scope Report – Excel edition.

Generates a comprehensive multi-sheet Excel workbook covering ~18 service areas
to understand the scale of a tenant-to-tenant migration.

Usage:
    python run_excel_report.py --az-cli
    python run_excel_report.py --az-cli --output custom_name.xlsx
    python run_excel_report.py --az-cli -v
"""

import argparse
import json
import logging
import os
import sys
import datetime
import shutil
import subprocess

from graph_api import GraphClient
from excel_collectors import collect_all_excel
from excel_report import write_excel_report


def setup_logging(verbose: bool = False):
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s  %(levelname)-8s  %(name)s  %(message)s",
        datefmt="%H:%M:%S",
    )


def parse_args():
    p = argparse.ArgumentParser(
        description="Generate a comprehensive M365 Tenant Migration Scope Report (Excel)."
    )
    p.add_argument("--tenant-id", required=False, help="Azure AD Tenant ID.")
    p.add_argument("--client-id", required=False, help="App Registration Client ID.")
    p.add_argument("--client-secret", default=None, help="Client secret (app-only auth).")
    p.add_argument("--az-cli", action="store_true", help="Use Azure CLI token.")
    p.add_argument("--output", default=None, help="Output .xlsx file path.")
    p.add_argument("--tcm", action="store_true", help="Include TCM deep configuration snapshots (EXO, Teams, Entra, Intune).")
    p.add_argument("--verbose", "-v", action="store_true", help="Enable debug logging.")
    return p.parse_args()


def main():
    args = parse_args()
    setup_logging(args.verbose)

    # ── Validate ───────────────────────────────────────────────────
    if not args.az_cli and (not args.tenant_id or not args.client_id):
        print("ERROR: provide --az-cli, or --tenant-id + --client-id.")
        sys.exit(1)

    print("\n═══════════════════════════════════════════════")
    print("  M365 Tenant Migration Scope Report (Excel)")
    print("═══════════════════════════════════════════════\n")

    # ── Authenticate ───────────────────────────────────────────────
    if args.az_cli:
        print("Getting token from Azure CLI ...")
        az_cmd = shutil.which("az") or "az.cmd"
        proc = subprocess.run(
            [az_cmd, "account", "get-access-token", "--resource", "https://graph.microsoft.com", "--output", "json"],
            capture_output=True, text=True, timeout=30, shell=True
        )
        if proc.returncode != 0:
            print(f"ERROR: az account get-access-token failed:\n{proc.stderr}")
            sys.exit(1)
        token_data = json.loads(proc.stdout)
        token = token_data["accessToken"]
        tenant_id = args.tenant_id or token_data.get("tenant", "unknown")
        client = GraphClient(tenant_id, "az-cli")
        client.authenticate_with_token(token)
    elif args.client_secret:
        client = GraphClient(args.tenant_id, args.client_id)
        print("Authenticating with client credentials ...")
        client.authenticate_client_secret(args.client_secret)
    else:
        client = GraphClient(args.tenant_id, args.client_id)
        print("Authenticating with device code flow ...")
        client.authenticate_device_code()

    print("✓ Authenticated.\n")

    # ── Get org name for output file ───────────────────────────────
    org_data = client.get_json("organization")
    orgs = org_data.get("value", []) if org_data else []
    org_name = orgs[0].get("displayName", "M365_Tenant") if orgs else "M365_Tenant"
    safe_name = "".join(c if c.isalnum() or c in " _-" else "_" for c in org_name).strip()
    date_str = datetime.date.today().strftime("%Y%m%d")

    output = args.output or f"{safe_name}_Migration_Scope_{date_str}.xlsx"

    # ── Collect ────────────────────────────────────────────────────
    if args.tcm:
        print("Collecting data from all service areas + TCM deep config ...\n")
    else:
        print("Collecting data from all service areas ...\n")
    data = collect_all_excel(client, include_tcm=args.tcm)

    # ── Write Excel ────────────────────────────────────────────────
    print(f"\nGenerating Excel report: {output}")
    write_excel_report(data, output)

    sheets = len(data)
    total_rows = sum(
        sum(len(t.get("rows", [])) for t in s.get("tables", {}).values())
        for s in data.values()
    )
    print(f"\n✓ Report saved: {output}")
    print(f"  {sheets} sheets, {total_rows:,} total data rows")
    print("  Open in Excel to review.\n")


if __name__ == "__main__":
    main()
