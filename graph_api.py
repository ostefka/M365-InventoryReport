"""
Microsoft Graph API client with authentication and report helpers.
"""

import csv
import io
import time
import logging
import msal
import requests

logger = logging.getLogger(__name__)

GRAPH_BASE = "https://graph.microsoft.com/beta"

DEFAULT_SCOPES = [
    "User.Read.All",
    "Reports.Read.All",
    "Directory.Read.All",
    "Group.Read.All",
    "Application.Read.All",
    "Policy.Read.All",
    "Organization.Read.All",
    "SecurityEvents.Read.All",
    "DeviceManagementManagedDevices.Read.All",
    "DeviceManagementConfiguration.Read.All",
    "DeviceManagementServiceConfig.Read.All",
    "RoleManagement.Read.Directory",
    "AuditLog.Read.All",
    "IdentityRiskyUser.Read.All",
    "CrossTenantInformation.ReadBasic.All",
    "InformationProtectionPolicy.Read",
    "Bookings.Read.All",
]


class GraphClient:
    """Handles authentication and requests to Microsoft Graph API (beta)."""

    def __init__(self, tenant_id: str, client_id: str):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.token = None
        self._session = requests.Session()

    # ── Authentication ─────────────────────────────────────────────

    def authenticate_device_code(self, scopes: list[str] | None = None):
        """Interactive device-code flow (delegated permissions)."""
        scopes = scopes or DEFAULT_SCOPES
        authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        app = msal.PublicClientApplication(self.client_id, authority=authority)

        flow = app.initiate_device_flow(scopes=scopes)
        if "user_code" not in flow:
            raise RuntimeError(f"Device code flow failed: {flow.get('error_description', 'unknown error')}")

        print(f"\n  To sign in, open https://microsoft.com/devicelogin")
        print(f"  and enter the code: {flow['user_code']}\n")

        result = app.acquire_token_by_device_flow(flow)
        if "access_token" not in result:
            raise RuntimeError(f"Authentication failed: {result.get('error_description', 'unknown error')}")

        self.token = result["access_token"]
        logger.info("Authentication successful.")
        return self

    def authenticate_with_token(self, token: str):
        """Use an existing access token (e.g. from Azure CLI)."""
        self.token = token
        logger.info("Using provided access token.")
        return self

    def authenticate_client_secret(self, client_secret: str, scopes: list[str] | None = None):
        """App-only client credentials flow (application permissions)."""
        scopes = scopes or ["https://graph.microsoft.com/.default"]
        authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        app = msal.ConfidentialClientApplication(
            self.client_id, authority=authority, client_credential=client_secret
        )
        result = app.acquire_token_for_client(scopes=scopes)
        if "access_token" not in result:
            raise RuntimeError(f"Authentication failed: {result.get('error_description', 'unknown error')}")

        self.token = result["access_token"]
        logger.info("Authentication successful (app-only).")
        return self

    # ── Private helpers ────────────────────────────────────────────

    def _headers(self) -> dict:
        if not self.token:
            raise RuntimeError("Not authenticated. Call authenticate_* first.")
        return {
            "Authorization": f"Bearer {self.token}",
            "Accept": "application/json",
            "ConsistencyLevel": "eventual",
        }

    def _request_with_retry(self, method: str, url: str, **kwargs) -> requests.Response:
        """Make a request with retry on 429 (throttle) and transient errors."""
        max_retries = 5
        for attempt in range(max_retries):
            resp = self._session.request(method, url, **kwargs)
            if resp.status_code == 429:
                retry_after = int(resp.headers.get("Retry-After", 30))
                logger.warning("Throttled (429). Waiting %d seconds...", retry_after)
                time.sleep(retry_after)
                continue
            if resp.status_code in (502, 503, 504) and attempt < max_retries - 1:
                wait = 2 ** attempt
                logger.warning("Transient %d. Retrying in %d s...", resp.status_code, wait)
                time.sleep(wait)
                continue
            return resp
        return resp  # return last response even if still failing

    # ── Public API methods ─────────────────────────────────────────

    def get_json(self, endpoint: str, params: dict | None = None) -> dict | list | None:
        """GET a single JSON response from a Graph endpoint."""
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}" if not endpoint.startswith("http") else endpoint
        resp = self._request_with_retry("GET", url, headers=self._headers(), params=params)
        if resp.status_code == 200:
            return resp.json()
        logger.warning("GET %s → %d: %s", endpoint, resp.status_code, resp.text[:300])
        return None

    def get_all_pages(self, endpoint: str, params: dict | None = None, max_items: int = 0) -> list[dict]:
        """GET all pages of a paginated collection. max_items=0 means no limit."""
        items = []
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}"
        while url:
            resp = self._request_with_retry("GET", url, headers=self._headers(), params=params)
            if resp.status_code != 200:
                logger.warning("GET %s → %d: %s", url, resp.status_code, resp.text[:300])
                break
            data = resp.json()
            items.extend(data.get("value", []))
            if max_items and len(items) >= max_items:
                items = items[:max_items]
                break
            url = data.get("@odata.nextLink")
            params = None  # nextLink already contains params
        return items

    def get_count(self, endpoint: str, filter_expr: str | None = None) -> int | None:
        """Get $count for a collection endpoint."""
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}/$count"
        params = {}
        if filter_expr:
            params["$filter"] = filter_expr
        headers = self._headers()
        headers["Accept"] = "text/plain"
        resp = self._request_with_retry("GET", url, headers=headers, params=params or None)
        if resp.status_code == 200:
            try:
                return int(resp.text.strip())
            except ValueError:
                return None
        logger.warning("COUNT %s → %d: %s", endpoint, resp.status_code, resp.text[:200])
        return None

    def get_report_csv(self, endpoint: str) -> list[dict]:
        """
        Call a /reports/* endpoint and return parsed rows as list of dicts.
        Report endpoints redirect to a temporary CSV download URL.
        """
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}"
        headers = self._headers()
        # Allow redirect to CSV download
        resp = self._request_with_retry("GET", url, headers=headers, allow_redirects=True)
        if resp.status_code != 200:
            logger.warning("REPORT %s → %d: %s", endpoint, resp.status_code, resp.text[:300])
            return []
        # Check if response is JSON (some beta endpoints return JSON directly)
        content_type = resp.headers.get("Content-Type", "")
        if "application/json" in content_type:
            data = resp.json()
            return data.get("value", [data] if isinstance(data, dict) else data)
        # Otherwise parse as CSV
        text = resp.text
        # Remove BOM if present
        if text.startswith("\ufeff"):
            text = text[1:]
        reader = csv.DictReader(io.StringIO(text))
        return list(reader)

    def get_report_json(self, endpoint: str) -> list[dict]:
        """Call a /reports/* endpoint requesting JSON format."""
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}"
        sep = "&" if "?" in url else "?"
        url_json = f"{url}{sep}$format=application/json"
        headers = self._headers()
        resp = self._request_with_retry("GET", url_json, headers=headers, allow_redirects=False)
        if resp.status_code == 200:
            data = resp.json()
            return data.get("value", [data] if isinstance(data, dict) else data)
        # Fallback to CSV
        logger.info("JSON format not available for %s, falling back to CSV.", endpoint)
        return self.get_report_csv(endpoint)

    def post_json(self, endpoint: str, body: dict) -> dict | None:
        """POST JSON to a Graph endpoint and return the response body."""
        url = f"{GRAPH_BASE}/{endpoint.lstrip('/')}" if not endpoint.startswith("http") else endpoint
        headers = self._headers()
        headers["Content-Type"] = "application/json"
        resp = self._request_with_retry("POST", url, headers=headers, json=body)
        logger.debug("POST %s → %d", endpoint, resp.status_code)
        if resp.status_code in (200, 201, 202):
            return resp.json()
        logger.warning("POST %s → %d: %s", endpoint, resp.status_code, resp.text[:300])
        return None

    def download_url(self, url: str) -> dict | list | None:
        """Download JSON from an arbitrary URL (e.g. TCM snapshot resourceLocation)."""
        headers = self._headers()
        resp = self._request_with_retry("GET", url, headers=headers)
        if resp.status_code == 200:
            return resp.json()
        logger.warning("DOWNLOAD %s → %d: %s", url, resp.status_code, resp.text[:300])
        return None

    # ── TCM (Tenant Configuration Management) methods ──────────────

    def tcm_create_snapshot(self, display_name: str, resources: list[str],
                            description: str = "") -> dict | None:
        """
        Create a TCM configuration snapshot job.
        POST /admin/configurationManagement/configurationSnapshots/createSnapshot
        Returns a configurationSnapshotJob object with id and status.
        """
        body = {
            "displayName": display_name,
            "resources": resources,
        }
        if description:
            body["description"] = description
        return self.post_json(
            "admin/configurationManagement/configurationSnapshots/createSnapshot",
            body,
        )

    def tcm_get_snapshot(self, snapshot_id: str) -> dict | None:
        """
        Poll snapshot job status.
        GET /admin/configurationManagement/configurationSnapshotJobs/{id}
        """
        return self.get_json(
            f"admin/configurationManagement/configurationSnapshotJobs/{snapshot_id}"
        )

    def tcm_wait_for_snapshot(self, snapshot_id: str, timeout: int = 300,
                               poll_interval: int = 10) -> dict | None:
        """
        Poll a TCM snapshot until it completes or times out.
        Returns the final snapshot job dict with resourceLocation on success.
        """
        import time as _time
        elapsed = 0
        while elapsed < timeout:
            job = self.tcm_get_snapshot(snapshot_id)
            if job is None:
                logger.error("TCM: failed to poll snapshot %s", snapshot_id)
                return None
            status = job.get("status", "unknown")
            logger.info("TCM snapshot %s status: %s (%ds)", snapshot_id, status, elapsed)
            if status in ("succeeded", "partiallySuccessful"):
                return job
            if status == "failed":
                logger.error("TCM snapshot failed: %s", job.get("errorDetails", ""))
                return job
            _time.sleep(poll_interval)
            elapsed += poll_interval
        logger.error("TCM snapshot %s timed out after %ds", snapshot_id, timeout)
        return None

    def tcm_download_snapshot(self, resource_location: str) -> dict | list | None:
        """Download completed snapshot data from its resourceLocation URL."""
        return self.download_url(resource_location)
