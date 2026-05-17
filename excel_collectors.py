"""
Comprehensive M365 tenant data collectors for the Excel migration-scope report.

Each collector returns a dict with:
  - "summary": list of (metric, value) tuples for a summary sub-sheet
  - "tables":  dict of { table_name: { "headers": [...], "rows": [[...], ...] } }

Goal: understand the SCALE of a tenant-to-tenant migration, not a deep technical export.
"""

import logging
import datetime
from graph_api import GraphClient

logger = logging.getLogger(__name__)

# ── helpers ────────────────────────────────────────────────────────────

def _safe(func):
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except Exception as exc:
            logger.error("Collector %s failed: %s", func.__name__, exc, exc_info=True)
            return None
    wrapper.__name__ = func.__name__
    return wrapper

def _int(v, d=0):
    try: return int(v)
    except (TypeError, ValueError): return d

def _float(v, d=0.0):
    try: return float(v)
    except (TypeError, ValueError): return d

def _fmt_bytes(b):
    if not b: return "0 B"
    b = float(b)
    for u in ("B","KB","MB","GB","TB","PB"):
        if abs(b) < 1024: return f"{b:,.1f} {u}"
        b /= 1024
    return f"{b:,.1f} EB"

def _csv_val(row, *keys, default=0):
    for k in keys:
        v = row.get(k)
        if v is not None and v != '':
            return _int(v, default)
    return default

def _csv_max(rows, *keys):
    return max((_csv_val(r, *keys) for r in rows), default=0) if rows else 0


# ═══════════════════════════════════════════════════════════════════════
# SKU friendly names (subset)
# ═══════════════════════════════════════════════════════════════════════

SKU_NAMES = {
    "ENTERPRISEPACK": "Office 365 E3",
    "ENTERPRISEPREMIUM": "Office 365 E5",
    "SPE_E3": "Microsoft 365 E3",
    "SPE_E5": "Microsoft 365 E5",
    "SPB": "Microsoft 365 Business Premium",
    "O365_BUSINESS_ESSENTIALS": "Microsoft 365 Business Basic",
    "O365_BUSINESS_PREMIUM": "Microsoft 365 Business Standard",
    "OFFICESUBSCRIPTION": "Microsoft 365 Apps for Enterprise",
    "EXCHANGESTANDARD": "Exchange Online Plan 1",
    "EXCHANGEENTERPRISE": "Exchange Online Plan 2",
    "EXCHANGEDESKLESS": "Exchange Online Kiosk",
    "EMS": "Enterprise Mobility + Security E3",
    "EMSPREMIUM": "Enterprise Mobility + Security E5",
    "FLOW_FREE": "Power Automate Free",
    "FLOW_P1": "Power Automate Plan 1",
    "POWER_BI_STANDARD": "Power BI (Free)",
    "POWER_BI_PRO": "Power BI Pro",
    "POWERAPPS_VIRAL": "Power Apps Trial",
    "PROJECTPREMIUM": "Project Plan 5",
    "PROJECTPROFESSIONAL": "Project Plan 3",
    "VISIOCLIENT": "Visio Plan 2",
    "ATP_ENTERPRISE": "Defender for Office 365 P1",
    "THREAT_INTELLIGENCE": "Defender for Office 365 P2",
    "INTUNE_A": "Microsoft Intune Plan 1",
    "AAD_PREMIUM": "Azure AD Premium P1",
    "AAD_PREMIUM_P2": "Azure AD Premium P2",
    "M365_F1": "Microsoft 365 F1",
    "SPE_F1": "Microsoft 365 F3",
    "TEAMS_EXPLORATORY": "Teams Exploratory",
    "WIN_DEF_ATP": "Defender for Endpoint",
    "MCOEV": "Teams Phone Standard",
    "MCOPSTN1": "Domestic Calling Plan",
    "MCOMEETADV": "Audio Conferencing",
    "Microsoft_365_Copilot": "Microsoft 365 Copilot",
    "TEAMS_PREMIUM": "Teams Premium",
    "PBI_PREMIUM_PER_USER": "Power BI Premium Per User",
    "POWERAUTOMATE_ATTENDED_RPA": "Power Automate Premium",
    "POWERAPPS_PER_USER": "Power Apps per User",
    "POWERAPPS_PER_APP": "Power Apps per App",
    "CPC_E_2C_8GB_OS": "Windows 365 Enterprise 2vCPU/8GB",
    "MICROSOFT_ENTRA_SUITE": "Microsoft Entra Suite",
    "VIVA_SUITE": "Microsoft Viva Suite",
}


# ═══════════════════════════════════════════════════════════════════════
# 1. OVERVIEW  (tenant info + licensing summary)
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_overview(client: GraphClient) -> dict:
    org_data = client.get_json("organization")
    orgs = org_data.get("value", []) if org_data else []
    org = orgs[0] if orgs else {}

    domains_data = client.get_json("domains")
    domains = domains_data.get("value", []) if domains_data else []

    skus_data = client.get_json("subscribedSkus")
    skus = skus_data.get("value", []) if skus_data else []

    lic_rows = []
    for s in sorted(skus, key=lambda x: _int(x.get("consumedUnits", 0)), reverse=True):
        part = s.get("skuPartNumber", "")
        total = _int(s.get("prepaidUnits", {}).get("enabled", 0))
        consumed = _int(s.get("consumedUnits", 0))
        lic_rows.append([
            SKU_NAMES.get(part, part),
            part,
            total,
            consumed,
            max(total - consumed, 0),
            s.get("appliesTo", ""),
            s.get("capabilityStatus", ""),
        ])

    domain_rows = []
    for d in domains:
        domain_rows.append([
            d.get("id", ""),
            "Yes" if d.get("isDefault") else "",
            "Yes" if d.get("isInitial") else "",
            d.get("authenticationType", ""),
            "Yes" if d.get("isVerified") else "",
        ])

    summary = [
        ("Organization Name", org.get("displayName", "N/A")),
        ("Tenant ID", org.get("id", "N/A")),
        ("Country", org.get("countryLetterCode", "N/A")),
        ("Created", str(org.get("createdDateTime", "N/A"))[:10]),
        ("Preferred Language", org.get("preferredLanguage", "N/A")),
        ("Technical Contacts", ", ".join(org.get("technicalNotificationMails", []))),
        ("Verified Domains", len(domains)),
        ("Total License SKUs", len(skus)),
        ("Total Licenses Purchased", sum(r[2] for r in lic_rows)),
        ("Total Licenses Assigned", sum(r[3] for r in lic_rows)),
    ]

    return {
        "summary": summary,
        "tables": {
            "Licenses": {
                "headers": ["License Name", "SKU Part Number", "Total", "Assigned", "Available", "Applies To", "Status"],
                "rows": lic_rows,
            },
            "Domains": {
                "headers": ["Domain", "Default", "Initial", "Auth Type", "Verified"],
                "rows": domain_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 2. ENTRA ID  (users, guests, groups, roles, admin units, CA, auth methods)
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_entra_id(client: GraphClient) -> dict:
    # ── User counts ─────
    total = client.get_count("users") or 0
    members = client.get_count("users", "userType eq 'Member'") or 0
    guests = client.get_count("users", "userType eq 'Guest'") or 0
    enabled = client.get_count("users", "accountEnabled eq true") or 0
    disabled = client.get_count("users", "accountEnabled eq false") or 0
    licensed = client.get_count("users", "assignedLicenses/$count ne 0") or 0

    # ── User sample (essentials only) ─────
    users_raw = client.get_all_pages(
        "users",
        params={
            "$select": "displayName,userPrincipalName,mail,userType,accountEnabled,assignedLicenses,createdDateTime,department,companyName,usageLocation,onPremisesSyncEnabled",
            "$top": "999",
        },
        max_items=10000,
    )
    user_rows = []
    for u in users_raw:
        user_rows.append([
            u.get("displayName", ""),
            u.get("userPrincipalName", ""),
            u.get("mail", ""),
            u.get("userType", ""),
            "Yes" if u.get("accountEnabled") else "No",
            len(u.get("assignedLicenses", [])),
            u.get("department", ""),
            u.get("companyName", ""),
            u.get("usageLocation", ""),
            "Yes" if u.get("onPremisesSyncEnabled") else "No",
            str(u.get("createdDateTime", ""))[:10],
        ])

    # ── Groups ─────
    total_groups = client.get_count("groups") or 0
    m365_groups = client.get_count("groups", "groupTypes/any(g:g eq 'Unified')") or 0
    security_groups = client.get_count("groups", "securityEnabled eq true and mailEnabled eq false") or 0
    dist_lists = client.get_count("groups", "securityEnabled eq false and mailEnabled eq true and NOT groupTypes/any(g:g eq 'Unified')") or 0
    dynamic = client.get_count("groups", "groupTypes/any(g:g eq 'DynamicMembership')") or 0
    teams_enabled = client.get_count("groups", "resourceProvisioningOptions/any(x:x eq 'Team')") or 0

    # ── Directory Roles ─────
    roles_data = client.get_json("directoryRoles", params={"$expand": "members($select=id,displayName,userPrincipalName)"})
    roles_list = roles_data.get("value", []) if roles_data else []
    role_rows = []
    for r in sorted(roles_list, key=lambda x: len(x.get("members", [])), reverse=True):
        mbrs = r.get("members", [])
        role_rows.append([
            r.get("displayName", ""),
            len(mbrs),
            "; ".join(m.get("userPrincipalName", m.get("displayName", "")) for m in mbrs[:10]),
        ])

    # ── Admin Units ─────
    au_data = client.get_json("directory/administrativeUnits", params={"$top": "999"})
    aus = au_data.get("value", []) if au_data else []
    au_rows = [[a.get("displayName", ""), a.get("membershipType", "assigned"), a.get("description", "")] for a in aus]

    summary = [
        ("Total Users", total),
        ("Members", members),
        ("Guests", guests),
        ("Enabled", enabled),
        ("Disabled", disabled),
        ("Licensed Users", licensed),
        ("Synced from On-Prem", sum(1 for u in users_raw if u.get("onPremisesSyncEnabled"))),
        ("Total Groups", total_groups),
        ("Microsoft 365 Groups", m365_groups),
        ("Security Groups", security_groups),
        ("Distribution Lists", dist_lists),
        ("Dynamic Groups", dynamic),
        ("Teams-enabled Groups", teams_enabled),
        ("Activated Directory Roles", len(roles_list)),
        ("Admin Units", len(aus)),
    ]

    return {
        "summary": summary,
        "tables": {
            "Users": {
                "headers": ["Display Name", "UPN", "Mail", "Type", "Enabled", "License Count", "Department", "Company", "Usage Location", "Synced", "Created"],
                "rows": user_rows,
            },
            "Directory Roles": {
                "headers": ["Role", "Member Count", "Members (up to 10)"],
                "rows": role_rows,
            },
            "Admin Units": {
                "headers": ["Name", "Membership Type", "Description"],
                "rows": au_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 3. EXCHANGE ONLINE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_exchange(client: GraphClient) -> dict:
    detail = client.get_report_csv("reports/getMailboxUsageDetail(period='D30')")

    if not detail:
        logger.warning("EXO: No mailbox usage data (need Reports.Read.All). Using user directory fallback.")
        # Fallback: derive from users with mail
        users_with_mail = client.get_count("users", "mail ne null") or 0
        summary = [
            ("Users with Mailbox (estimated)", users_with_mail),
            ("Note", "Reports.Read.All permission is required for detailed mailbox data."),
            ("Note", "Use --client-secret (app-only) auth for full usage data."),
        ]
        return {"summary": summary, "tables": {}}

    type_counts = {}
    total_storage = 0
    has_archive = 0
    total_items = 0
    active = 0

    mbx_rows = []
    for row in detail:
        upn = row.get("userPrincipalName", row.get("User Principal Name", ""))
        dn = row.get("displayName", row.get("Display Name", ""))
        rtype = row.get("recipientType", row.get("Recipient Type", "Unknown"))
        type_counts[rtype] = type_counts.get(rtype, 0) + 1
        storage = _int(row.get("storageUsedInBytes", row.get("Storage Used (Byte)", 0)))
        total_storage += storage
        items = _int(row.get("itemCount", row.get("Item Count", 0)))
        total_items += items
        archive = str(row.get("hasArchive", row.get("Has Archive", ""))).lower() in ("true", "yes", "1")
        if archive: has_archive += 1
        deleted = str(row.get("isDeleted", row.get("Is Deleted", ""))).lower() in ("true", "yes", "1")
        last_active = row.get("lastActivityDate", row.get("Last Activity Date", ""))
        if not deleted and last_active: active += 1

        mbx_rows.append([
            dn, upn, rtype,
            _fmt_bytes(storage), items,
            "Yes" if archive else "No",
            last_active or "N/A",
        ])

    # Email activity
    email_act = client.get_report_csv("reports/getEmailActivityCounts(period='D30')")
    send_total = sum(_csv_val(r, "Send Count", "send", "Send") for r in email_act)
    recv_total = sum(_csv_val(r, "Receive Count", "receive", "Receive") for r in email_act)

    # Email app usage
    app_usage = client.get_report_csv("reports/getEmailAppUsageAppsUserCounts(period='D30')")
    latest = app_usage[-1] if app_usage else {}

    summary = [
        ("Total Mailboxes", len(detail)),
        ("Active Mailboxes (30d)", active),
        ("Archive-enabled", has_archive),
        ("Total Storage", _fmt_bytes(total_storage)),
        ("Total Items", f"{total_items:,}"),
        ("Emails Sent (30d)", f"{send_total:,}"),
        ("Emails Received (30d)", f"{recv_total:,}"),
        ("Outlook Desktop Users", _csv_val(latest, "Outlook For Windows", "outlookForWindows", "Outlook")),
        ("Outlook Web Users", _csv_val(latest, "Outlook For Web", "outlookForWeb")),
        ("Outlook Mobile Users", _csv_val(latest, "Outlook For Mobile", "outlookForMobile")),
    ]
    for rt, cnt in sorted(type_counts.items(), key=lambda x: x[1], reverse=True):
        summary.append((f"Mailbox Type: {rt}", cnt))

    return {
        "summary": summary,
        "tables": {
            "Mailboxes": {
                "headers": ["Display Name", "UPN", "Type", "Storage", "Item Count", "Archive", "Last Active"],
                "rows": mbx_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 4. SHAREPOINT ONLINE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_sharepoint(client: GraphClient) -> dict:
    # ── Primary: getAllSites API (requires Sites.Read.All) ─────
    all_sites = client.get_all_pages(
        "sites/getAllSites",
        params={"$select": "displayName,webUrl,lastModifiedDateTime,siteCollection,isPersonalSite,createdDateTime", "$top": "999"},
        max_items=50000,
    )

    # ── Supplement: Usage report (for storage/file counts) ─────
    detail = client.get_report_csv("reports/getSharePointSiteUsageDetail(period='D30')")
    sp_activity = client.get_report_csv("reports/getSharePointActivityUserCounts(period='D30')")

    # Aggregate usage report stats
    total_storage = 0
    total_files = 0
    active_usage = 0
    site_types_usage = {}
    for row in (detail or []):
        storage = _int(row.get("storageUsedInBytes", row.get("Storage Used (Byte)", 0)))
        files = _int(row.get("fileCount", row.get("File Count", 0)))
        template = row.get("rootWebTemplate", row.get("Root Web Template", ""))
        last_active = row.get("lastActivityDate", row.get("Last Activity Date", ""))
        total_storage += storage
        total_files += files
        if last_active: active_usage += 1
        if template: site_types_usage[template] = site_types_usage.get(template, 0) + 1

    # Build site rows from getAllSites (non-personal = SPO team/comm sites)
    team_sites = []
    personal_sites = 0
    for s in all_sites:
        if s.get("isPersonalSite"):
            personal_sites += 1
            continue
        team_sites.append([
            s.get("webUrl", ""),
            s.get("displayName", ""),
            str(s.get("lastModifiedDateTime", ""))[:10],
            str(s.get("createdDateTime", ""))[:10],
        ])

    summary = [
        ("Total Sites (from API)", len(all_sites)),
        ("Team/Communication Sites", len(team_sites)),
        ("Personal Sites (OneDrive)", personal_sites),
        ("Active Sites (30d, usage report)", active_usage),
        ("Sites in Usage Report", len(detail) if detail else 0),
        ("Total Storage (usage report)", _fmt_bytes(total_storage)),
        ("Total Files (usage report)", f"{total_files:,}"),
        ("Users Who Visited Pages", _csv_max(sp_activity, "Visited Page", "visitedPage")),
        ("Users Who Viewed/Edited", _csv_max(sp_activity, "Viewed Or Edited", "viewedOrEdited")),
        ("Users Who Synced", _csv_max(sp_activity, "Synced", "synced")),
        ("Users Shared Externally", _csv_max(sp_activity, "Shared Externally", "sharedExternally")),
    ]
    for st, cnt in sorted(site_types_usage.items(), key=lambda x: x[1], reverse=True):
        if st:
            summary.append((f"Site Template: {st}", cnt))

    return {
        "summary": summary,
        "tables": {
            "SharePoint Sites": {
                "headers": ["URL", "Display Name", "Last Modified", "Created"],
                "rows": team_sites,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 5. ONEDRIVE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_onedrive(client: GraphClient) -> dict:
    detail = client.get_report_csv("reports/getOneDriveUsageAccountDetail(period='D30')")

    if not detail:
        logger.warning("OneDrive: No usage data (need Reports.Read.All). Using fallback.")
        licensed = client.get_count("users", "assignedLicenses/$count ne 0") or 0
        summary = [
            ("Licensed Users (potential OneDrive accounts)", licensed),
            ("Note", "Reports.Read.All permission is required for detailed OneDrive data."),
            ("Note", "Use --client-secret (app-only) auth for full usage data."),
        ]
        return {"summary": summary, "tables": {}}

    total_storage = 0
    total_files = 0
    active = 0

    od_rows = []
    for row in detail:
        owner = row.get("ownerDisplayName", row.get("Owner Display Name", ""))
        upn = row.get("ownerPrincipalName", row.get("Owner Principal Name", ""))
        storage = _int(row.get("storageUsedInBytes", row.get("Storage Used (Byte)", 0)))
        total_storage += storage
        files = _int(row.get("fileCount", row.get("File Count", 0)))
        total_files += files
        last_active = row.get("lastActivityDate", row.get("Last Activity Date", ""))
        if last_active: active += 1

        od_rows.append([owner, upn, _fmt_bytes(storage), files, last_active or "N/A"])

    od_activity = client.get_report_csv("reports/getOneDriveActivityUserCounts(period='D30')")

    summary = [
        ("Total Accounts", len(detail)),
        ("Active Accounts (30d)", active),
        ("Total Storage", _fmt_bytes(total_storage)),
        ("Total Files", f"{total_files:,}"),
        ("Users Viewed/Edited", _csv_max(od_activity, "Viewed Or Edited", "viewedOrEdited")),
        ("Users Synced", _csv_max(od_activity, "Synced", "synced")),
        ("Users Shared Externally", _csv_max(od_activity, "Shared Externally", "sharedExternally")),
    ]

    return {
        "summary": summary,
        "tables": {
            "Accounts": {
                "headers": ["Owner", "UPN", "Storage", "Files", "Last Active"],
                "rows": od_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 6. MICROSOFT TEAMS
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_teams(client: GraphClient) -> dict:
    teams_groups = client.get_count("groups", "resourceProvisioningOptions/any(x:x eq 'Team')") or 0

    # Team activity counts
    user_activity = client.get_report_csv("reports/getTeamsUserActivityCounts(period='D30')")
    total_msgs = sum(_csv_val(r, "Team Chat Messages", "teamChatMessages") for r in user_activity)
    total_private = sum(_csv_val(r, "Private Chat Messages", "privateChatMessages") for r in user_activity)
    total_calls = sum(_csv_val(r, "Calls", "calls") for r in user_activity)
    total_meetings = sum(_csv_val(r, "Meetings", "meetings") for r in user_activity)

    # Teams user detail
    user_detail = client.get_report_csv("reports/getTeamsUserActivityUserDetail(period='D30')")
    if not user_detail:
        logger.warning("Teams: No user activity detail (need Reports.Read.All).")

    detail_rows = []
    for row in (user_detail or []):
        deleted = str(row.get("isDeleted", row.get("Is Deleted", ""))).lower() in ("true","yes","1")
        if deleted: continue
        detail_rows.append([
            row.get("userPrincipalName", row.get("User Principal Name", "")),
            row.get("lastActivityDate", row.get("Last Activity Date", "")),
            _csv_val(row, "Team Chat Message Count", "teamChatMessageCount"),
            _csv_val(row, "Private Chat Message Count", "privateChatMessageCount"),
            _csv_val(row, "Call Count", "callCount"),
            _csv_val(row, "Meeting Count", "meetingCount"),
            _csv_val(row, "Meetings Organized Count", "meetingsOrganizedCount"),
            _csv_val(row, "Meetings Attended Count", "meetingsAttendedCount"),
            str(row.get("hasOtherAction", row.get("Has Other Action", ""))),
        ])

    # Device usage
    device_usage = client.get_report_csv("reports/getTeamsDeviceUsageUserCounts(period='D30')")

    summary = [
        ("Teams-enabled Groups", teams_groups),
        ("Team Chat Messages (30d)", f"{total_msgs:,}"),
        ("Private Chat Messages (30d)", f"{total_private:,}"),
        ("Calls (30d)", f"{total_calls:,}"),
        ("Meetings (30d)", f"{total_meetings:,}"),
        ("Active Users (from detail)", len(detail_rows)),
        ("Windows Users", _csv_max(device_usage, "Windows", "windows")),
        ("Mac Users", _csv_max(device_usage, "Mac", "mac")),
        ("Web Users", _csv_max(device_usage, "Web", "web")),
        ("iOS Users", _csv_max(device_usage, "iOS", "ios")),
        ("Android Users", _csv_max(device_usage, "Android Phone", "androidPhone")),
    ]

    return {
        "summary": summary,
        "tables": {
            "User Activity": {
                "headers": ["UPN", "Last Active", "Team Chat Msgs", "Private Chat Msgs", "Calls", "Meetings", "Meetings Organized", "Meetings Attended", "Other Action"],
                "rows": detail_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 7. SECURITY & COMPLIANCE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_security(client: GraphClient) -> dict:
    # Secure Score
    score_data = client.get_json("security/secureScores", params={"$top": "1"})
    scores = score_data.get("value", []) if score_data else []
    score = scores[0] if scores else {}
    current = _float(score.get("currentScore", 0))
    max_score = _float(score.get("maxScore", 1))

    # Risky users
    risky = client.get_count("identityProtection/riskyUsers") or 0
    at_risk = client.get_count("identityProtection/riskyUsers", "riskState eq 'atRisk'") or 0

    # Conditional Access Policies
    ca_data = client.get_json("identity/conditionalAccess/policies")
    ca_policies = ca_data.get("value", []) if ca_data else []
    ca_rows = []
    ca_enabled = 0
    ca_report = 0
    for p in ca_policies:
        grant = p.get("grantControls", {}) or {}
        conditions = p.get("conditions", {}) or {}
        users = conditions.get("users", {}) or {}
        state = p.get("state", "")
        if state == "enabled": ca_enabled += 1
        elif state == "enabledForReportingButNotEnforced": ca_report += 1
        include_users = users.get("includeUsers", [])
        include_groups = users.get("includeGroups", [])
        ca_rows.append([
            p.get("displayName", ""),
            state,
            ", ".join(grant.get("builtInControls", [])) if grant else "",
            ", ".join(conditions.get("clientAppTypes", [])),
            "All" if "All" in include_users else f"{len(include_users)} users, {len(include_groups)} groups",
            str(p.get("modifiedDateTime", ""))[:10],
        ])

    # Named Locations
    nl_data = client.get_json("identity/conditionalAccess/namedLocations")
    named_locs = nl_data.get("value", []) if nl_data else []
    nl_rows = []
    for loc in named_locs:
        otype = loc.get("@odata.type", "")
        if "ipNamedLocation" in otype:
            nl_rows.append([loc.get("displayName",""), "IP", str(loc.get("isTrusted", False)), str(len(loc.get("ipRanges", [])))])
        elif "countryNamedLocation" in otype:
            nl_rows.append([loc.get("displayName",""), "Country", "", ", ".join(loc.get("countriesAndRegions", []))])

    # Sensitivity labels
    labels_data = client.get_json("security/informationProtection/sensitivityLabels")
    labels = labels_data.get("value", []) if labels_data else []
    label_rows = [[l.get("name", l.get("displayName", "")), str(l.get("isActive", True)), (l.get("tooltip","") or "")[:100]] for l in labels]

    # Cross-tenant access
    partners_data = client.get_json("policies/crossTenantAccessPolicy/partners")
    partners = partners_data.get("value", []) if partners_data else []
    partner_rows = [[p.get("tenantId",""), p.get("displayName","")] for p in partners]

    # External collaboration
    ext_data = client.get_json("policies/authorizationPolicy")
    ext = {}
    if ext_data:
        vals = ext_data.get("value", [ext_data])
        if vals:
            auth_pol = vals[0] if isinstance(vals, list) else vals
            ext = {"allowInvitesFrom": auth_pol.get("allowInvitesFrom", ""), "guestUserRoleId": auth_pol.get("guestUserRoleId", "")}

    # Auth Methods summary
    auth_data = client.get_json("reports/authenticationMethods/usersRegisteredByFeature")
    mfa_registered = 0
    sspr_registered = 0
    if auth_data:
        for feat in auth_data.get("userRegistrationFeatureCounts", []):
            name = feat.get("feature", "")
            if name == "mfaRegistered":
                mfa_registered = _int(feat.get("userCount", 0))
            elif name == "ssprRegistered":
                sspr_registered = _int(feat.get("userCount", 0))

    summary = [
        ("Secure Score", f"{current:.1f} / {max_score:.1f} ({round(current/max_score*100,1) if max_score else 0}%)"),
        ("Conditional Access Policies", len(ca_policies)),
        ("  Enabled", ca_enabled),
        ("  Report-only", ca_report),
        ("  Disabled", len(ca_policies) - ca_enabled - ca_report),
        ("Named Locations", len(named_locs)),
        ("MFA Registered Users", mfa_registered),
        ("SSPR Registered Users", sspr_registered),
        ("Total Risky Users", risky),
        ("Users at Risk", at_risk),
        ("Sensitivity Labels", len(labels)),
        ("Cross-Tenant Partner Orgs", len(partners)),
        ("External Invite Policy", ext.get("allowInvitesFrom", "N/A")),
    ]

    tables = {}
    if ca_rows:
        tables["Conditional Access Policies"] = {
            "headers": ["Policy Name", "State", "Grant Controls", "Client App Types", "Scope", "Last Modified"],
            "rows": ca_rows,
        }
    if nl_rows:
        tables["Named Locations"] = {
            "headers": ["Name", "Type", "Trusted", "Details"],
            "rows": nl_rows,
        }
    if label_rows:
        tables["Sensitivity Labels"] = {
            "headers": ["Label Name", "Active", "Tooltip"],
            "rows": label_rows,
        }
    if partner_rows:
        tables["Cross-Tenant Partners"] = {
            "headers": ["Tenant ID", "Display Name"],
            "rows": partner_rows,
        }

    return {"summary": summary, "tables": tables}


# ═══════════════════════════════════════════════════════════════════════
# 8. INTUNE / ENDPOINT MANAGEMENT
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_intune(client: GraphClient) -> dict:
    devices = client.get_all_pages(
        "deviceManagement/managedDevices",
        params={"$select": "deviceName,operatingSystem,osVersion,complianceState,managedDeviceOwnerType,userPrincipalName,enrolledDateTime,lastSyncDateTime,isEncrypted,model,manufacturer"},
    )

    os_counts = {}
    compliance = {"compliant": 0, "noncompliant": 0, "unknown": 0}
    ownership = {"company": 0, "personal": 0, "unknown": 0}

    dev_rows = []
    for d in devices:
        os_name = d.get("operatingSystem", "Unknown")
        os_counts[os_name] = os_counts.get(os_name, 0) + 1
        state = d.get("complianceState", "unknown")
        compliance[state] = compliance.get(state, 0) + 1
        owner = d.get("managedDeviceOwnerType", "unknown")
        ownership[owner] = ownership.get(owner, 0) + 1

        dev_rows.append([
            d.get("deviceName", ""),
            d.get("userPrincipalName", ""),
            os_name,
            d.get("osVersion", ""),
            d.get("manufacturer", ""),
            d.get("model", ""),
            state,
            owner,
            "Yes" if d.get("isEncrypted") else "No",
            str(d.get("enrolledDateTime", ""))[:10],
            str(d.get("lastSyncDateTime", ""))[:10],
        ])

    # Compliance policies
    comp_data = client.get_json("deviceManagement/deviceCompliancePolicies", params={"$select": "displayName,lastModifiedDateTime"})
    comp_policies = comp_data.get("value", []) if comp_data else []

    # Config profiles
    config_data = client.get_json("deviceManagement/deviceConfigurations", params={"$select": "displayName,lastModifiedDateTime"})
    config_profs = config_data.get("value", []) if config_data else []

    # Autopilot
    ap_data = client.get_json("deviceManagement/windowsAutopilotDeploymentProfiles", params={"$select": "displayName"})
    ap_profiles = ap_data.get("value", []) if ap_data else []

    # App protection policies
    app_prot = client.get_json("deviceAppManagement/managedAppPolicies", params={"$select": "displayName"})
    app_prot_list = app_prot.get("value", []) if app_prot else []

    summary = [
        ("Total Managed Devices", len(devices)),
        ("Compliant", compliance.get("compliant", 0)),
        ("Non-Compliant", compliance.get("noncompliant", 0)),
        ("Company-owned", ownership.get("company", 0)),
        ("Personal", ownership.get("personal", 0)),
        ("Compliance Policies", len(comp_policies)),
        ("Configuration Profiles", len(config_profs)),
        ("Autopilot Profiles", len(ap_profiles)),
        ("App Protection Policies", len(app_prot_list)),
    ]
    for os_name, cnt in sorted(os_counts.items(), key=lambda x: x[1], reverse=True):
        summary.append((f"OS: {os_name}", cnt))

    pol_rows = [[p.get("displayName",""), "Compliance", str(p.get("lastModifiedDateTime",""))[:10]] for p in comp_policies]
    pol_rows += [[p.get("displayName",""), "Configuration", str(p.get("lastModifiedDateTime",""))[:10]] for p in config_profs]
    pol_rows += [[p.get("displayName",""), "Autopilot", ""] for p in ap_profiles]
    pol_rows += [[p.get("displayName",""), "App Protection", ""] for p in app_prot_list]

    return {
        "summary": summary,
        "tables": {
            "Managed Devices": {
                "headers": ["Device Name", "UPN", "OS", "OS Version", "Manufacturer", "Model", "Compliance", "Ownership", "Encrypted", "Enrolled", "Last Sync"],
                "rows": dev_rows,
            },
            "Policies & Profiles": {
                "headers": ["Name", "Type", "Last Modified"],
                "rows": pol_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 9. APPLICATIONS  (App Registrations + Enterprise Apps)
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_applications(client: GraphClient) -> dict:
    import datetime as _dt

    # App registrations
    apps = client.get_all_pages(
        "applications",
        params={"$select": "displayName,appId,passwordCredentials,keyCredentials,signInAudience,createdDateTime", "$top": "999"},
        max_items=2000,
    )

    now = _dt.datetime.now(_dt.timezone.utc)
    app_rows = []
    expired = 0
    expiring_soon = 0
    for app in apps:
        name = app.get("displayName", "")
        app_id = app.get("appId", "")
        creds = (app.get("passwordCredentials", []) or []) + (app.get("keyCredentials", []) or [])
        status = "No Credentials"
        earliest_exp = None
        for c in creds:
            end_str = c.get("endDateTime", "")
            if not end_str: continue
            try:
                end_dt = _dt.datetime.fromisoformat(end_str.replace("Z", "+00:00"))
                if earliest_exp is None or end_dt < earliest_exp:
                    earliest_exp = end_dt
                if end_dt < now:
                    status = "EXPIRED"
                elif end_dt < now + _dt.timedelta(days=90):
                    status = "Expiring <90d"
                else:
                    if status not in ("EXPIRED", "Expiring <90d"):
                        status = "Healthy"
            except (ValueError, TypeError): pass

        if status == "EXPIRED": expired += 1
        elif status == "Expiring <90d": expiring_soon += 1

        app_rows.append([
            name, app_id,
            app.get("signInAudience", ""),
            len(creds),
            status,
            str(earliest_exp)[:10] if earliest_exp else "",
            str(app.get("createdDateTime", ""))[:10],
        ])

    # Enterprise apps (service principals)
    sps = client.get_all_pages(
        "servicePrincipals",
        params={"$select": "displayName,appId,servicePrincipalType,preferredSingleSignOnMode,accountEnabled,tags", "$top": "999"},
        max_items=2000,
    )
    sp_rows = []
    sso_modes = {}
    types = {}
    for sp in sps:
        sp_type = sp.get("servicePrincipalType", "Unknown")
        types[sp_type] = types.get(sp_type, 0) + 1
        sso = sp.get("preferredSingleSignOnMode") or "none"
        sso_modes[sso] = sso_modes.get(sso, 0) + 1
        tags = sp.get("tags", []) or []
        is_gallery = "Yes" if any("Gallery" in t or "IntegratedApp" in t for t in tags) else "No"
        sp_rows.append([
            sp.get("displayName", ""),
            sp.get("appId", ""),
            sp_type,
            sso,
            "Yes" if sp.get("accountEnabled", True) else "No",
            is_gallery,
        ])

    summary = [
        ("App Registrations", len(apps)),
        ("Expired Credentials", expired),
        ("Expiring Soon (<90d)", expiring_soon),
        ("Enterprise Apps (Service Principals)", len(sps)),
    ]
    for t, c in sorted(types.items(), key=lambda x: x[1], reverse=True):
        summary.append((f"SP Type: {t}", c))
    for s, c in sorted(sso_modes.items(), key=lambda x: x[1], reverse=True):
        summary.append((f"SSO Mode: {s}", c))

    return {
        "summary": summary,
        "tables": {
            "App Registrations": {
                "headers": ["Name", "App ID", "Sign-in Audience", "Credentials", "Credential Status", "Earliest Expiry", "Created"],
                "rows": app_rows,
            },
            "Enterprise Apps": {
                "headers": ["Name", "App ID", "Type", "SSO Mode", "Enabled", "Gallery App"],
                "rows": sp_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 10. M365 APPS & OFFICE USAGE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_m365_apps(client: GraphClient) -> dict:
    activations = client.get_report_csv("reports/getOffice365ActivationCounts")
    act_rows = []
    platforms = {}
    for row in activations:
        product = row.get("productType", row.get("Product Type", "Unknown"))
        for plat in ["windows", "mac", "android", "ios", "windows10Mobile"]:
            key = plat.capitalize() if plat != "windows10Mobile" else "Windows 10 Mobile"
            val = _int(row.get(plat, row.get(key, 0)))
            platforms[plat] = platforms.get(plat, 0) + val
        shared = _int(row.get("activatedOnSharedComputer", row.get("Activated On Shared Computer", 0)))
        act_rows.append([product, _int(row.get("windows", row.get("Windows", 0))),
                         _int(row.get("mac", row.get("Mac", 0))),
                         _int(row.get("android", row.get("Android", 0))),
                         _int(row.get("ios", row.get("iOS", 0))),
                         shared])

    app_users = client.get_report_csv("reports/getM365AppUserCounts(period='D30')")

    summary = [
        ("Outlook Users (30d)", _csv_max(app_users, "Outlook", "outlook")),
        ("Word Users (30d)", _csv_max(app_users, "Word", "word")),
        ("Excel Users (30d)", _csv_max(app_users, "Excel", "excel")),
        ("PowerPoint Users (30d)", _csv_max(app_users, "PowerPoint", "powerPoint")),
        ("OneNote Users (30d)", _csv_max(app_users, "OneNote", "oneNote")),
        ("Teams Users (30d)", _csv_max(app_users, "Teams", "teams")),
    ]
    for p, c in sorted(platforms.items(), key=lambda x: x[1], reverse=True):
        summary.append((f"Activation Platform: {p}", c))

    return {
        "summary": summary,
        "tables": {
            "Activation Counts": {
                "headers": ["Product", "Windows", "Mac", "Android", "iOS", "Shared Computer"],
                "rows": act_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 11. YAMMER / VIVA ENGAGE
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_yammer(client: GraphClient) -> dict:
    activity = client.get_report_csv("reports/getYammerActivityUserCounts(period='D30')")
    latest = activity[-1] if activity else {}

    group_data = client.get_report_csv("reports/getYammerGroupsActivityGroupCounts(period='D30')")
    latest_g = group_data[-1] if group_data else {}

    summary = [
        ("Users Who Posted (30d)", _int(latest.get("posted", latest.get("Posted", 0)))),
        ("Users Who Read (30d)", _int(latest.get("read", latest.get("Read", 0)))),
        ("Users Who Liked (30d)", _int(latest.get("liked", latest.get("Liked", 0)))),
        ("Total Groups", _int(latest_g.get("total", latest_g.get("Total", 0)))),
        ("Active Groups", _int(latest_g.get("active", latest_g.get("Active", 0)))),
    ]

    return {"summary": summary, "tables": {}}


# ═══════════════════════════════════════════════════════════════════════
# 12. PLANNER
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_planner(client: GraphClient) -> dict:
    """Planner plans via groups that use Planner. Enumerate M365 groups and check for plans."""
    # Get M365 groups (Planner plans belong to groups)
    groups = client.get_all_pages(
        "groups",
        params={"$filter": "groupTypes/any(g:g eq 'Unified')", "$select": "id,displayName", "$top": "999"},
        max_items=5000,
    )

    plan_count = 0
    task_count = 0
    plan_rows = []
    consecutive_403 = 0

    # Sample up to 200 groups (bail early if 5 consecutive 403s = likely no permission)
    for g in groups[:200]:
        if consecutive_403 >= 5:
            break
        gid = g.get("id", "")
        plans_data = client.get_json(f"groups/{gid}/planner/plans")
        if not plans_data:
            consecutive_403 += 1
            continue
        consecutive_403 = 0  # reset on success
        plans = plans_data.get("value", [])
        for p in plans:
            plan_count += 1
            pid = p.get("id", "")
            title = p.get("title", "")
            created = str(p.get("createdDateTime", ""))[:10]
            # Get task count for this plan
            tasks_data = client.get_json(f"planner/plans/{pid}/tasks", params={"$count": "true", "$top": "1"})
            tc = 0
            if tasks_data:
                tc = _int(tasks_data.get("@odata.count", len(tasks_data.get("value", []))))
            task_count += tc
            plan_rows.append([title, g.get("displayName", ""), tc, created])

    summary = [
        ("M365 Groups Checked", min(len(groups), 200)),
        ("Total M365 Groups", len(groups)),
        ("Plans Found", plan_count),
        ("Total Tasks (sampled)", task_count),
    ]

    return {
        "summary": summary,
        "tables": {
            "Planner Plans": {
                "headers": ["Plan Title", "Group", "Task Count", "Created"],
                "rows": plan_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 13. MICROSOFT FORMS
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_forms(client: GraphClient) -> dict:
    """Forms usage from M365 usage reports (no direct Forms API via Graph for tenant-wide)."""
    # Forms activity is not directly available as a usage report in Graph API
    # But M365 activation counts may include Forms
    # We'll try the M365 app usage report which sometimes includes Forms data

    # The best we can do: report on M365 apps activation which may reference Forms
    # For scale understanding, the main indicator is license presence

    summary = [
        ("Note", "Microsoft Forms does not expose a tenant-wide usage API via Graph."),
        ("Note", "Forms are available to all users with an M365/O365 license."),
        ("Note", "Forms data is stored in the creator's OneDrive/SharePoint."),
    ]

    return {"summary": summary, "tables": {}}


# ═══════════════════════════════════════════════════════════════════════
# 14. POWER PLATFORM  (Power Apps, Power Automate, Power BI)
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_power_platform(client: GraphClient) -> dict:
    """Power Platform data that's accessible via Graph API + Power Platform admin APIs."""

    # Power BI – available via Graph usage reports
    pbi_activity = client.get_report_csv("reports/getM365AppUserCounts(period='D30')")
    # Not a direct PBI report, but we see if PBI appears in SKUs

    # Try to get Power Apps / Power Automate usage from management API
    # These require PowerApps admin endpoints, but let's try what Graph offers

    summary = [
        ("Note", "Power Platform (Power Apps, Power Automate, Power BI) admin APIs"),
        ("Note", "are outside Microsoft Graph. The data below is from license counts."),
    ]

    # Check SKUs for Power Platform licenses
    skus_data = client.get_json("subscribedSkus")
    skus = skus_data.get("value", []) if skus_data else []

    pp_skus = []
    pp_keywords = ["POWER", "FLOW", "PBI", "POWERAPPS", "POWERAUTOMATE", "POWER_BI"]
    for s in skus:
        part = s.get("skuPartNumber", "")
        if any(kw in part.upper() for kw in pp_keywords):
            total = _int(s.get("prepaidUnits", {}).get("enabled", 0))
            consumed = _int(s.get("consumedUnits", 0))
            pp_skus.append([
                SKU_NAMES.get(part, part),
                part,
                total,
                consumed,
                max(total - consumed, 0),
            ])
            summary.append((SKU_NAMES.get(part, part), f"{consumed} / {total} assigned"))

    return {
        "summary": summary,
        "tables": {
            "Power Platform Licenses": {
                "headers": ["License Name", "SKU", "Total", "Assigned", "Available"],
                "rows": pp_skus,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 15. MICROSOFT BOOKINGS
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_bookings(client: GraphClient) -> dict:
    data = client.get_json("solutions/bookingBusinesses", params={"$select": "displayName,email"})
    businesses = data.get("value", []) if data else []

    bk_rows = [[b.get("displayName",""), b.get("email","")] for b in businesses]

    summary = [("Booking Businesses", len(businesses))]

    return {
        "summary": summary,
        "tables": {
            "Booking Businesses": {
                "headers": ["Name", "Email"],
                "rows": bk_rows,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 16. MICROSOFT TO DO / TASKS
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_todo(client: GraphClient) -> dict:
    """To Do / Tasks - no tenant-wide API, just note availability."""
    summary = [
        ("Note", "Microsoft To Do is available to all licensed users."),
        ("Note", "Task data is per-user and not queryable tenant-wide via Graph."),
        ("Note", "Planner tasks (group-based) are captured in the Planner sheet."),
    ]
    return {"summary": summary, "tables": {}}


# ═══════════════════════════════════════════════════════════════════════
# 17. MICROSOFT PROJECT
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_project(client: GraphClient) -> dict:
    """Project Online / Project for the web – derive from license presence."""
    skus_data = client.get_json("subscribedSkus")
    skus = skus_data.get("value", []) if skus_data else []

    proj_skus = []
    proj_keywords = ["PROJECT"]
    for s in skus:
        part = s.get("skuPartNumber", "")
        if any(kw in part.upper() for kw in proj_keywords):
            total = _int(s.get("prepaidUnits", {}).get("enabled", 0))
            consumed = _int(s.get("consumedUnits", 0))
            proj_skus.append([SKU_NAMES.get(part, part), part, total, consumed, max(total - consumed, 0)])

    summary = [("Project/Planner Licenses", len(proj_skus))]
    for row in proj_skus:
        summary.append((row[0], f"{row[3]} / {row[2]} assigned"))

    return {
        "summary": summary,
        "tables": {
            "Project Licenses": {
                "headers": ["License Name", "SKU", "Total", "Assigned", "Available"],
                "rows": proj_skus,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 18. VISIO
# ═══════════════════════════════════════════════════════════════════════

@_safe
def collect_visio(client: GraphClient) -> dict:
    skus_data = client.get_json("subscribedSkus")
    skus = skus_data.get("value", []) if skus_data else []

    visio_skus = []
    for s in skus:
        part = s.get("skuPartNumber", "")
        if "VISIO" in part.upper():
            total = _int(s.get("prepaidUnits", {}).get("enabled", 0))
            consumed = _int(s.get("consumedUnits", 0))
            visio_skus.append([SKU_NAMES.get(part, part), part, total, consumed, max(total - consumed, 0)])

    summary = [("Visio Licenses", len(visio_skus))]
    for row in visio_skus:
        summary.append((row[0], f"{row[3]} / {row[2]} assigned"))

    return {
        "summary": summary,
        "tables": {
            "Visio Licenses": {
                "headers": ["License Name", "SKU", "Total", "Assigned", "Available"],
                "rows": visio_skus,
            },
        },
    }


# ═══════════════════════════════════════════════════════════════════════
# 19. TCM – EXO CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════

TCM_EXO_RESOURCES = [
    "microsoft.exchange.acceptedDomain",
    "microsoft.exchange.activeSyncDeviceAccessRule",
    "microsoft.exchange.antiPhishPolicy",
    "microsoft.exchange.antiPhishRule",
    "microsoft.exchange.authenticationPolicy",
    "microsoft.exchange.availabilityConfig",
    "microsoft.exchange.casMailboxPlan",
    "microsoft.exchange.dkimSigningConfig",
    "microsoft.exchange.emailAddressPolicy",
    "microsoft.exchange.hostedConnectionFilterPolicy",
    "microsoft.exchange.hostedContentFilterPolicy",
    "microsoft.exchange.hostedContentFilterRule",
    "microsoft.exchange.hostedOutboundSpamFilterPolicy",
    "microsoft.exchange.hostedOutboundSpamFilterRule",
    "microsoft.exchange.inboundConnector",
    "microsoft.exchange.irMConfiguration",
    "microsoft.exchange.journalRule",
    "microsoft.exchange.mailboxPlan",
    "microsoft.exchange.malwareFilterPolicy",
    "microsoft.exchange.malwareFilterRule",
    "microsoft.exchange.managementRole",
    "microsoft.exchange.managementRoleAssignment",
    "microsoft.exchange.mobileDeviceMailboxPolicy",
    "microsoft.exchange.omeConfiguration",
    "microsoft.exchange.organizationConfig",
    "microsoft.exchange.organizationRelationship",
    "microsoft.exchange.outboundConnector",
    "microsoft.exchange.owaMailboxPolicy",
    "microsoft.exchange.quarantinePolicy",
    "microsoft.exchange.remoteDomain",
    "microsoft.exchange.roleAssignmentPolicy",
    "microsoft.exchange.roleGroup",
    "microsoft.exchange.safeAttachmentPolicy",
    "microsoft.exchange.safeAttachmentRule",
    "microsoft.exchange.safeLinksPolicy",
    "microsoft.exchange.safeLinksRule",
    "microsoft.exchange.sharedMailbox",
    "microsoft.exchange.sharingPolicy",
    "microsoft.exchange.transportConfig",
    "microsoft.exchange.transportRule",
]

TCM_TEAMS_RESOURCES = [
    "microsoft.teams.appPermissionPolicy",
    "microsoft.teams.appSetupPolicy",
    "microsoft.teams.audioConferencingPolicy",
    "microsoft.teams.callingPolicy",
    "microsoft.teams.callParkPolicy",
    "microsoft.teams.channelsPolicy",
    "microsoft.teams.clientConfiguration",
    "microsoft.teams.complianceRecordingPolicy",
    "microsoft.teams.cortanaPolicy",
    "microsoft.teams.emergencyCallingPolicy",
    "microsoft.teams.emergencyCallRoutingPolicy",
    "microsoft.teams.enhancedEncryptionPolicy",
    "microsoft.teams.eventsPolicy",
    "microsoft.teams.feedbackPolicy",
    "microsoft.teams.federationConfiguration",
    "microsoft.teams.guestCallingConfiguration",
    "microsoft.teams.guestMeetingConfiguration",
    "microsoft.teams.guestMessagingConfiguration",
    "microsoft.teams.ipPhonePolicy",
    "microsoft.teams.meetingBroadcastPolicy",
    "microsoft.teams.meetingConfiguration",
    "microsoft.teams.meetingPolicy",
    "microsoft.teams.messagingPolicy",
    "microsoft.teams.mobilityPolicy",
    "microsoft.teams.networkRoamingPolicy",
    "microsoft.teams.tenantDialPlan",
    "microsoft.teams.updateManagementPolicy",
    "microsoft.teams.upgradeConfiguration",
    "microsoft.teams.voiceRoutingPolicy",
]

TCM_ENTRA_RESOURCES = [
    "microsoft.entra.authenticationMethodPolicy",
    "microsoft.entra.authenticationStrengthPolicy",
    "microsoft.entra.authorizationPolicy",
    "microsoft.entra.conditionalAccessPolicy",
    "microsoft.entra.crossTenantAccessPolicy",
    "microsoft.entra.crossTenantAccessPolicyConfigurationDefault",
    "microsoft.entra.externalIdentityPolicy",
    "microsoft.entra.groupLifecyclePolicy",
    "microsoft.entra.namedLocationPolicy",
    "microsoft.entra.securityDefaults",
    "microsoft.entra.tokenLifetimePolicy",
]

TCM_INTUNE_RESOURCES = [
    "microsoft.intune.appProtectionPolicyAndroid",
    "microsoft.intune.appProtectionPolicyiOS",
    "microsoft.intune.deviceCategory",
    "microsoft.intune.deviceCompliancePolicyAndroid",
    "microsoft.intune.deviceCompliancePolicyiOS",
    "microsoft.intune.deviceCompliancePolicyMacOS",
    "microsoft.intune.deviceCompliancePolicyWindows10",
    "microsoft.intune.deviceConfigurationPolicyiOS",
    "microsoft.intune.deviceConfigurationPolicyMacOS",
    "microsoft.intune.deviceConfigurationPolicyWindows10",
    "microsoft.intune.deviceEnrollmentLimitRestriction",
    "microsoft.intune.deviceEnrollmentPlatformRestriction",
    "microsoft.intune.endpointDetectionAndResponsePolicyWindows10",
]


def _run_tcm_snapshot(client: GraphClient, resources: list[str], label: str, timeout: int = 300) -> list:
    """Create a TCM snapshot, wait for completion, download and return resource items."""
    import datetime as _dt

    snap_name = f"Excel {label} {_dt.datetime.utcnow():%Y%m%d %H%M}"
    logger.info("TCM %s: creating snapshot with %d resources...", label, len(resources))

    job = client.tcm_create_snapshot(
        display_name=snap_name,
        resources=resources,
        description=f"Excel report – {label}",
    )
    if not job:
        logger.warning("TCM %s: createSnapshot failed", label)
        return []

    snapshot_id = job.get("id")
    status = job.get("status", "")

    if status in ("succeeded", "partiallySuccessful") and job.get("resourceLocation"):
        final = job
    elif snapshot_id:
        final = client.tcm_wait_for_snapshot(snapshot_id, timeout=timeout)
        if not final:
            return []
    else:
        logger.error("TCM %s: no snapshot ID", label)
        return []

    if final.get("status") == "failed":
        logger.error("TCM %s: snapshot failed – %s", label, final.get("errorDetails", ""))
        return []

    resource_location = final.get("resourceLocation", "")
    if not resource_location:
        return []

    data = client.tcm_download_snapshot(resource_location)
    if data is None:
        return []

    items = []
    if isinstance(data, list):
        items = data
    elif isinstance(data, dict):
        items = data.get("value", data.get("resources", []))
        if not isinstance(items, list):
            items = [data]
    return items


def _tcm_items_to_tables(items: list) -> dict:
    """Convert TCM resource items into tables grouped by resource type."""
    by_type = {}
    for item in items:
        rt = item.get("resourceType", item.get("@odata.type", "unknown"))
        # Clean up resource type name
        short = rt.split(".")[-1] if "." in rt else rt
        by_type.setdefault(short, []).append(item)

    tables = {}
    summary = []
    for rt_name, rt_items in sorted(by_type.items()):
        summary.append((rt_name, len(rt_items)))
        # Build table from the items
        if not rt_items:
            continue
        # Get all unique keys across items (properties)
        all_keys = []
        seen = set()
        for item in rt_items:
            props = item.get("properties", item)
            if isinstance(props, dict):
                for k in props:
                    if k not in seen and not k.startswith("@") and k not in ("resourceType", "id"):
                        all_keys.append(k)
                        seen.add(k)
        # Limit to first 15 columns
        display_keys = all_keys[:15]
        if not display_keys:
            continue
        rows = []
        for item in rt_items:
            props = item.get("properties", item)
            if isinstance(props, dict):
                row = []
                for k in display_keys:
                    val = props.get(k, "")
                    if isinstance(val, (list, dict)):
                        val = str(val)[:200]
                    row.append(val)
                rows.append(row)
        tables[rt_name] = {"headers": display_keys, "rows": rows}

    return {"summary": summary, "tables": tables}


@_safe
def collect_tcm_exchange(client: GraphClient) -> dict:
    """TCM deep configuration snapshot for Exchange Online."""
    items = _run_tcm_snapshot(client, TCM_EXO_RESOURCES, "Exchange")
    if not items:
        summary = [("Note", "TCM snapshot not available. Requires delegated permissions (--az-cli).")]
        return {"summary": summary, "tables": {}}
    return _tcm_items_to_tables(items)


@_safe
def collect_tcm_teams(client: GraphClient) -> dict:
    """TCM deep configuration snapshot for Microsoft Teams."""
    items = _run_tcm_snapshot(client, TCM_TEAMS_RESOURCES, "Teams")
    if not items:
        summary = [("Note", "TCM snapshot not available. Requires delegated permissions (--az-cli).")]
        return {"summary": summary, "tables": {}}
    return _tcm_items_to_tables(items)


@_safe
def collect_tcm_entra(client: GraphClient) -> dict:
    """TCM deep configuration snapshot for Entra ID."""
    items = _run_tcm_snapshot(client, TCM_ENTRA_RESOURCES, "Entra")
    if not items:
        summary = [("Note", "TCM snapshot not available. Requires delegated permissions (--az-cli).")]
        return {"summary": summary, "tables": {}}
    return _tcm_items_to_tables(items)


@_safe
def collect_tcm_intune(client: GraphClient) -> dict:
    """TCM deep configuration snapshot for Intune."""
    items = _run_tcm_snapshot(client, TCM_INTUNE_RESOURCES, "Intune")
    if not items:
        summary = [("Note", "TCM snapshot not available. Requires delegated permissions (--az-cli).")]
        return {"summary": summary, "tables": {}}
    return _tcm_items_to_tables(items)


# ═══════════════════════════════════════════════════════════════════════
# MASTER collect_all
# ═══════════════════════════════════════════════════════════════════════

# Each entry: (sheet_name, collector_function)
ALL_COLLECTORS = [
    ("Overview",            collect_overview),
    ("Entra ID",            collect_entra_id),
    ("Exchange Online",     collect_exchange),
    ("SharePoint Online",   collect_sharepoint),
    ("OneDrive",            collect_onedrive),
    ("Teams",               collect_teams),
    ("Security & Compliance", collect_security),
    ("Intune",              collect_intune),
    ("Applications",        collect_applications),
    ("M365 Apps Usage",     collect_m365_apps),
    ("Yammer",              collect_yammer),
    ("Planner",             collect_planner),
    ("Forms",               collect_forms),
    ("Power Platform",      collect_power_platform),
    ("Bookings",            collect_bookings),
    ("To Do",               collect_todo),
    ("Project",             collect_project),
    ("Visio",               collect_visio),
]

TCM_COLLECTORS = [
    ("Exchange Online_2",   collect_tcm_exchange),
    ("Teams_2",             collect_tcm_teams),
    ("Entra ID_2",          collect_tcm_entra),
    ("Intune_2",            collect_tcm_intune),
]


def collect_all_excel(client: GraphClient, include_tcm: bool = False) -> dict:
    """Run all collectors and return {sheet_name: collector_result}.
    
    When TCM is enabled, _2 sheets are interleaved after their parent sheet.
    """
    # Build ordered list: for each base collector, optionally add TCM right after
    tcm_map = {c[0]: c for c in TCM_COLLECTORS}  # e.g. "Exchange Online_2" -> (name, func)
    # Map parent sheet name to its _2 counterpart
    parent_to_tcm = {}
    for tname, tfunc in TCM_COLLECTORS:
        parent = tname.replace("_2", "").strip()
        parent_to_tcm[parent] = (tname, tfunc)

    collectors = []
    for sheet_name, collector in ALL_COLLECTORS:
        collectors.append((sheet_name, collector))
        if include_tcm and sheet_name in parent_to_tcm:
            collectors.append(parent_to_tcm[sheet_name])

    results = {}
    for sheet_name, collector in collectors:
        logger.info("Collecting: %s ...", sheet_name)
        print(f"  ▸ {sheet_name} ...", end=" ", flush=True)
        data = collector(client)
        if data:
            results[sheet_name] = data
            table_count = len(data.get("tables", {}))
            total_rows = sum(len(t.get("rows", [])) for t in data.get("tables", {}).values())
            print(f"✓ ({table_count} tables, {total_rows} rows)")
        else:
            print("⚠ no data")
    return results
