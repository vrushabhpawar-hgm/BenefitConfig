import datetime
import os
import time
from pathlib import Path

import requests
from requests.exceptions import HTTPError
import urllib3
from dotenv import load_dotenv

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

_BLOCK_ENV = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), ".env")
load_dotenv(_BLOCK_ENV if os.path.exists(_BLOCK_ENV) else ".env")

VALID_CUSTOMERS = ("sap", "qchp", "hh", "pphp", "emp", "empower", "ghp", "aspirus", "cigna")

def uat_customer(customer, is_uat=True):
    """Resolve customer to client UAT environment."""
    if not customer:
        return "sap"
    c = str(customer).lower().replace("_prod", "").replace("prod", "").strip()
    return c or "sap"

def resolve_env_customer(customer, is_prod=False, is_uat=True):
    """Always resolves to client UAT test environment."""
    return uat_customer(customer)

def _get_config(customer: str):
    """Return (client_id, client_secret, base_url) for a customer's Test/UAT environment."""
    c = uat_customer(customer)
    prefix = c.upper()
    client_id = os.environ.get(f"{prefix}_CLIENT_ID")
    client_secret = os.environ.get(f"{prefix}_CLIENT_SECRET")
    base_url = os.environ.get(f"{prefix}_BASE_URL") or os.environ.get(f"{prefix}_REST_URL")
    missing = [v for v, val in ((f"{prefix}_CLIENT_ID", client_id), (f"{prefix}_CLIENT_SECRET", client_secret), (f"{prefix}_BASE_URL", base_url)) if not val]
    if missing:
        raise EnvironmentError(
            f"Missing required env vars for customer '{c}': {', '.join(missing)}. "
            f"Set them before running against a live tenant."
        )
    return client_id, client_secret, base_url


_CUSTOMER_URLS = {}


def _urls_for(customer: str) -> dict:
    """Return cached URL dict for a customer."""
    c = customer.lower()
    if c not in _CUSTOMER_URLS:
        _, _, base = _get_config(c)
        prefix = c.upper()
        graphql_url = (
            os.environ.get(f"{prefix}_GRAPHQL_URL")
            or os.environ.get("HEALTHAXIS_GRAPHQL_URL")
            or (f"{base}".replace('core', 'graphsvc').replace('pphp-graphsvc', 'pphpgraphsvc') + "/graphql/")
        )
        if not graphql_url.endswith("/graphql/"):
            graphql_url = graphql_url.rstrip("/") + "/graphql/"
        token_base = os.environ.get(f"{prefix}_TOKEN_URL") or f"{base}/identityserver/connect/token"
        if not token_base.endswith("/token"):
            token_base = token_base.rstrip("/") + "/identityserver/connect/token"
        _CUSTOMER_URLS[c] = {
            "token": token_base,
            "member": f"{base}/Member/Member",
            "claim": f"{base}/Claim/Claim",
            "authorization": f"{base}/Authorization/Authorization",
            "provider": f"{base}/Provider/Provider",
            "common": f"{base}/Common",
            "graphsvc": graphql_url,
        }
    return _CUSTOMER_URLS[c]


AUTOMATION_CLAIM_BASE = "https://automationapi.qa.healthaxis.net/Claim/Claim"

API_ROUTES = {
    # -- Authorization --
    "GetAuthorizationSearch":       "/Authorization/Authorization",
    "GetAuthorizationByNumber":     "/Authorization/Authorization/{authNumber}",
    "GetAuthorizationAttachments":  "/Authorization/Authorization/{authNumber}/Attachment",
    "GetAuthorizationNotes":        "/Authorization/Authorization/{authNumber}/Note",
    "GetAuthorizationObLogs":       "/Authorization/Authorization/{authNumber}/ObLog",
    "PostAuthorization":            "/Authorization/Authorization",
    "PostAuthorization278":         "/Authorization/Authorization/Save278Request",
    "PostAuthorizationAttachments": "/Authorization/Authorization/{authNumber}/Attachment",
    "PostAuthorizationNote":        "/Authorization/Authorization/{authNumber}/Note",
    # -- Claim --
    "GetClaimSearch":               "/Claim/Claim",
    "GetClaimSearchWithLineItem":   "/Claim/Claim/searchclaimwithlineitem",
    "GetClaimByNumber":             "/Claim/Claim/{claimNumber}",
    "GetBenefitIndexDetails":       "/Claim/Claim/GetBenefitIndexDetails",
    "GetAdjudicationLog":           "/Claim/Claim/GetAdjudicationLog",
    "GetPayerPdfDetails":           "/Claim/Claim/GetPayerPdfDetails/{claim_id}",
    "GetEOCDOCDetails":             "/Claim/Claim/GetEOCDOCDetails",
    "GetReferralClaimSearch":       "/Claim/Claim/GetReferralClaimSearch",
    "GetClaimAttachments":          "/Claim/Claim/{claimNumber}/Attachment",
    "GetClaimAudit":                "/Claim/Claim/{claimNumber}/Audit",
    "GetPlaceOfService":            "/Claim/PlaceOfService",
    "FinalizeHCFAClaimManually":    "/Claim/Claim/FinalizeHCFAClaimManually",
    "FinalizeUBClaimManually":      "/Claim/Claim/FinalizeUBClaimManually",
    "PostClaimAttachments":         "/Claim/Claim/{claimNumber}/Attachment",
    "Create_refund":                "/Claim/Claim/Create_refund",
    "Create_adjustment":            "/Claim/Claim/Create_adjustment",
    "PostClaimRefund":              "/Claim/Claim/ClaimRefundProcess",
    "PostClaimAdjustment":          "/Claim/Claim/ClaimAdjustProcess",
    "ReAdjudicate":                 "/Claim/Claim/ReAdjudicate/{claimNumber}",
    "AttachAuthToClaim":            "/Claim/Claim/AttachAuthToClaim",
    # -- Common --
    "GetAttachment":                "/Common/Attachment/{fileName}",
    "GetDxCodesDetail":             "/Common/Common/DxCode",
    "GetServiceCodesDetail":        "/Common/Common/ServiceCode",
    "GetCounties":                  "/Common/County",
    "GetDeterminant":               "/Common/Determinant",
    "GetDxCodeSearch":              "/Common/DxCode",
    "GetPortalReceiptSetting":      "/Common/PortalReceiptSetting",
    "GetServiceCodeSearch":         "/Common/ServiceCode",
    "GetUser":                      "/Common/User",
    "GetZipCode":                   "/Common/ZipCode/{code}",
    "PostEncryption":               "/Common/Encryption",
    "CreateNewTicket":              "/Common/CustomerService/CreateNewTicket",
    # -- Member --
    "GetMember":                    "/Member/Member",
    "GetMemberCCSEligibility":      "/Member/Member/{memberNumber}/CCSEligibility",
    "GetMemberByNumber":            "/Member/Member/{memberNumber}",
    "GetMemberIdCard":              "/Member/Member/{memberNumber}/Attachment/IDCard",
    "GetMemberClaims":              "/Member/Member/Claims",
    "GetMemberClaimById":           "/Member/Member/Claims/{claimId}",
    "GetMemberContactsPoa":         "/Member/Member/Contacts/Poa",
    "GetMemberContactsProviders":   "/Member/Member/Contacts/Providers",
    "GetMemberCoveragePlan":        "/Member/Member/Coverage/Plan",
    "GetMemberCoveragePrimaryCare": "/Member/Member/Coverage/PrimaryCare",
    "GetMemberDeductible":          "/Member/Member/Deductible",
    "GetMemberDirectorySpecialties": "/Member/Member/Directory/Specialties",
    "GetMemberIdCards":             "/Member/Member/IdCards",
    "GetMemberAddress":             "/Member/Member/{memberId}/Address",
    "GetMemberAlertCase":           "/Member/Member/{memberNumber}/alert/case/{caseId}",
    "GetMemberAttachments":         "/Member/Member/{memberNumber}/Attachment",
    "GetMemberCensus":              "/Member/Member/{memberNumber}/Census",
    "GetMemberCoordinationOfBenefit": "/Member/Member/{memberNumber}/CoordinationOfBenefit",
    "GetMemberCoverageHistory":     "/Member/Member/{memberNumber}/CoverageHistory",
    "GetMemberER":                  "/Member/Member/{memberNumber}/ER",
    "GetMemberExternalCases":       "/Member/Member/{memberNumber}/externalcase",
    "GetMemberLab":                 "/Member/Member/{memberNumber}/Lab",
    "GetMemberPowerOfAttorney":     "/Member/Member/{memberNumber}/PowerOfAttorney",
    "GetMemberPrescriptions":       "/Member/Member/{memberNumber}/Prescription",
    "GetMemberProviders":           "/Member/Member/{memberNumber}/Provider",
    "GetMemberSpecializedProgram":  "/Member/Member/{memberNumber}/specializedprogram",
    "GetMemberTransportation":      "/Member/Member/{memberNumber}/Transportation",
    "PostCheckValidMember":         "/Member/Member/CheckValidMember",
    "PostMemberDirectorySearch":    "/Member/Member/Directory/Search",
    "PostMemberExternalPortalSync": "/Member/Member/ExternalPortalSync",
    "PostGetMemberDetail":          "/Member/Member/GetMemberDetail",
    "PostGetPrimaryHolderEmail":    "/Member/Member/GetPrimaryHolderEmail",
    "PostGetRelationship":          "/Member/Member/GetRelationship",
    "PostMemberAlert":              "/Member/Member/{memberNumber}/alert",
    "PostTerminateMemberAlertCase": "/Member/Member/{memberNumber}/alert/case/{caseId}",
    # -- Provider --
    "GetProviderSearch":            "/Provider/Provider",
    "GetProviderById":              "/Provider/Provider/{providerId}",
    "GetProviderDirectory":         "/Provider/Provider/Directory",
    "GetProviderAttachments":       "/Provider/Provider/{providerId}/Attachment",
    "GetProviderSpecialty":         "/Provider/Provider/Specialty",
    "GetVendorByTaxId":             "/Provider/Vendor/TIN/{taxId}",
    "GetProviderLocations":         "/Provider/Provider/ProviderLocations",
}

#region general helper
def normalize_date(date_str: str, input_fmt: str = None) -> str:
    """Parse date_str with optional input_fmt and return 'YYYY-MM-DD'. If input_fmt is None, assume already YYYY-MM-DD or try %Y%m%d."""
    if not date_str:
        return date_str
    if input_fmt is None:
        # Already YYYY-MM-DD or try common format
        if len(date_str) == 10 and date_str[4] == "-" and date_str[7] == "-":
            return date_str
        try:
            dt = datetime.datetime.strptime(date_str, "%Y%m%d")
        except ValueError:
            return date_str  # return as-is if we can't parse
    else:
        dt = datetime.datetime.strptime(date_str, input_fmt)
    return dt.strftime("%Y-%m-%d")
#endregion


# region general api
_CUSTOMER_SCOPES = {
    "emp": "Claim Authorization",
    "emp_prod": "Claim Authorization",
}
_DEFAULT_SCOPE = "Provider Member Claim Common Authorization"

# Health Axis access-token lifetime. The identity server returns ``expires_in``
# in the token response (observed = 600s for pphp_prod, matching a measured
# ~10 min expiry). We fall back to this constant only if ``expires_in`` is
# missing from the response.
DEFAULT_TOKEN_TTL = 600  # seconds
# Refresh a token this many seconds before it expires so long-running callers
# never block on a reactive 401/refresh (or the 30s throttle wait) mid-run.
TOKEN_REFRESH_MARGIN = 60  # seconds


def get_token_with_expiry(customer: str, _max_retries: int = 3, _retry_wait: int = 2):
    """Generate a token and return ``(access_token, expires_at)``."""
    client_id, client_secret, _ = _get_config(customer)
    token_url = _urls_for(customer)["token"]
    scope = _CUSTOMER_SCOPES.get(customer.lower(), _DEFAULT_SCOPE)
    payload = {
        "client_id": client_id,
        "client_secret": client_secret,
        "scope": scope,
        "grant_type": "client_credentials",
    }
    for attempt in range(1, _max_retries + 1):
        print(f"getting token from health axis ({customer}) [attempt {attempt}/{_max_retries}]")
        try:
            r = requests.post(token_url, data=payload, headers={"Content-Type": "application/x-www-form-urlencoded"}, timeout=15, verify=False)
            print(r.url)
            r.raise_for_status()
            data = r.json()
            token = data["access_token"]
            ttl = float(data.get("expires_in") or DEFAULT_TOKEN_TTL)
            expires_at = time.monotonic() + ttl
            print(f"token for {customer} valid ~{int(ttl)}s (will refresh {TOKEN_REFRESH_MARGIN}s early)")
            return token, expires_at
        except (requests.exceptions.RequestException, Exception) as exc:
            print(f"failed to get HA token ({customer}): {exc}")
            if attempt < _max_retries:
                print(f"waiting {_retry_wait}s before retry ...")
                time.sleep(_retry_wait)
            else:
                raise


def get_token(customer: str, _max_retries: int = 3, _retry_wait: int = 60):
    """Generate a token and return just the ``access_token`` string.

    Thin wrapper over :func:`get_token_with_expiry` for callers that don't need
    the expiry deadline.
    """
    token, _ = get_token_with_expiry(customer, _max_retries=_max_retries, _retry_wait=_retry_wait)
    return token


class HATokenManager:
    """Caches a Health Axis token per instance and refreshes it proactively.

    The cached token is re-fetched once it is within :data:`TOKEN_REFRESH_MARGIN`
    seconds of expiry (or on first use / after :meth:`invalidate`), so
    long-running loops never wait on a reactive mid-request refresh.

    Usage::

        tok = HATokenManager("pphp_prod")
        result, _ = call_ha_api(func, param, token=tok.get(), customer="pphp_prod")
    """

    def __init__(self, customer: str, margin: float = TOKEN_REFRESH_MARGIN):
        self.customer = customer
        self.margin = margin
        self._token = None
        self._expires_at = 0.0

    def get(self) -> str:
        """Return a valid token, refreshing proactively when near expiry."""
        if self._token is None or time.monotonic() >= (self._expires_at - self.margin):
            self._token, self._expires_at = get_token_with_expiry(self.customer)
        return self._token

    def invalidate(self) -> None:
        """Force the next :meth:`get` call to fetch a fresh token."""
        self._token = None
        self._expires_at = 0.0

    @property
    def seconds_left(self) -> float:
        """Seconds until the cached token expires (0 if none/expired)."""
        if self._token is None:
            return 0.0
        return max(0.0, self._expires_at - time.monotonic())


def call_ha_api(func, param, token: str = None, *, customer: str,
                _max_retries: int = 3, _retry_wait: int = 30):
    if token is None:
        token = get_token(customer)

    for attempt in range(1, _max_retries + 1):
        try:
            r = func(**param, token=token, customer=customer)
            return r, token
        except HTTPError as e:
            status = e.response.status_code if e.response is not None else None
            if status == 401:
                print(f"Authentication failed: {status} Unauthorized — refreshing token")
                token = get_token(customer)
                try:
                    r = func(**param, token=token, customer=customer)
                    return r, token
                except Exception as e2:
                    return e2, token
            elif status == 403:
                # A 403 on these endpoints is token-related: a fresh token
                # resolves it (confirmed in prod logs). Wait a short 10s (down
                # from 30s) then refresh the token and retry.
                print(f"HTTP 403 Forbidden (attempt {attempt}/{_max_retries}): {e}")
                if attempt < _max_retries:
                    print("waiting 10s before retry ...")
                    time.sleep(10)
                    token = get_token(customer)
                else:
                    return e, token
            else:
                print(f"An HTTP error occurred: {status}")
                return e, token
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
            print(f"Connection/timeout error (attempt {attempt}/{_max_retries}): {e}")
            if attempt < _max_retries:
                print(f"waiting {_retry_wait}s before retry ...")
                time.sleep(_retry_wait)
                token = get_token(customer)
            else:
                return e, token
        except requests.exceptions.RequestException as e:
            print(f"A general request error occurred: {e}")
            return e, token
#endregion

# region Authorization

def get_authorization_search(start_date: str = None, end_date: str = None, token: str = None, date_format: str = None, *, customer: str, **kwarg):
    """GET /Authorization — matching authorizations for member_number, start_date, end_date, optional npi. Dates normalized to YYYY-MM-DD; use date_format (e.g. '%Y%m%d') if input is in another format."""
    url = _urls_for(customer)["authorization"]

    params = kwarg
    if start_date:
        params["StartDate"] = normalize_date(start_date, date_format)
    if end_date:
        params["ExpirationDate"] = normalize_date(end_date, date_format)

    if params == {}:
        params = {
            "PageNumber": 1, 
            "DisplayLength": 100,
        }

    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, params=params, headers=headers)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_authorization_by_number(auth_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Authorization/{authNumber} — auth details for given authNumber."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_authorization_attachments(auth_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Authorization/{authNumber}/Attachment — list of attachments for given authNumber."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}/Attachment"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_authorization_notes(auth_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Authorization/{authNumber}/Note — notes for given authNumber."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}/Note"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_authorization_oblogs(auth_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Authorization/{authNumber}/ObLog — OB logs for given authNumber."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}/ObLog"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_authorization(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Authorization — create or update an authorization. Body is JSON."""
    url = _urls_for(customer)["authorization"]
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_authorization_278(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Authorization/Save278Request — create or update a 278 authorization. Body is JSON."""
    url = f"{_urls_for(customer)['authorization']}/Save278Request"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_authorization_attachments(auth_number: str, payload: list, token: str = None, *, customer: str, **kwarg):
    """POST /Authorization/{authNumber}/Attachment — upload attachments. Body is a JSON array of attachment objects."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}/Attachment"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_authorization_note(auth_number: str, payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Authorization/{authNumber}/Note — save a note for given authNumber. Body is JSON (Message, Category)."""
    url = f"{_urls_for(customer)['authorization']}/{auth_number}/Note"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()

# endregion

# region Claim

def get_claim_search(start_date: str = None, end_date: str = None, token: str = None, date_format: str = None, *, customer: str, **kwarg):
    """GET /Claim — matching claims for member_number, start_date, end_date, optional npi. Dates normalized to YYYY-MM-DD; use date_format (e.g. '%Y%m%d') if input is in another format."""
    url = _urls_for(customer)["claim"]
    params = kwarg

    if start_date:
        params["DateOfServiceFrom"] = normalize_date(start_date, date_format)
    if end_date:
        params["DateOfServiceTo"] = normalize_date(end_date, date_format)

    if params == {}:
        params = {
            "PageNumber": 1, 
            "DisplayLength": 100,
        }

    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, params=params, headers=headers)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_claim_search_with_line_item(token: str = None, *, customer: str, **kwarg):
    """GET /Claim/Claim/searchclaimwithlineitem — claim search that returns claims
    *with* their line items, filterable by reason code at the API level.

    Unlike get_claim_search (which only returns claim headers and requires a
    follow-up get_claim_by_number to inspect reason codes), this endpoint accepts
    a comma-separated ``reasoncode`` param and returns matching claims already
    carrying their line items. All params are passed through verbatim as query
    string (e.g. EntryDateFrom, EntryDateTo, PageNumber, reasoncode,
    DisplayLength, StatusID, SortBy)."""
    url = f"{_urls_for(customer)['claim']}/searchclaimwithlineitem"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, params=params, headers=headers, timeout=120)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_claim_by_number(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Claim/Claim/{claimNumber}?claimNumber={claimNumber} — claim details for given claimNumber."""
    url = f"{_urls_for(customer)['claim']}/{claim_number}"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"claimNumber": claim_number, **kwarg}
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


# --- Claim-staleness baseline ----------------------------------------------
# ExportResults refuses to dispatch a claim that changed since we decided what to
# do with it, so it needs a reference reading of the claim's last-modified stamp.
# The Listener's intake value cannot serve: a microservice may itself write to the
# claim before ER runs (MS_Multi_Redu fires post_readjudicate_claim), which would
# make ER read our own write as someone else's edit. So each microservice stamps
# this baseline as the LAST thing it does, once its own API work is finished.
CLAIM_MODIFIED_BASELINE_KEY = "Claim_Modified_Baseline"


def stamp_claim_modified_baseline(payload: dict, claim_number: str, *, customer: str,
                                  token: str = None, block: str = "",
                                  log_fn=None, warn_fn=None):
    """Record the claim's current ModifiedDate on `payload` as the staleness baseline.

    Call this at the END of a microservice's API work (after any write of its own).
    Returns the token so the caller can keep reusing it.

    A failed read leaves no baseline, which makes ExportResults fall back to the
    Listener's intake value rather than skip its check.
    """
    label = block or "stamp_claim_modified_baseline"
    detail, token = call_ha_api(
        get_claim_by_number, {"claim_number": claim_number},
        token=token, customer=customer,
    )
    if isinstance(detail, Exception):
        if warn_fn:
            warn_fn(f"{label}: could not read ModifiedDate baseline for "
                    f"{claim_number}: {detail}")
        return token

    if isinstance(detail, list):
        detail = detail[0] if detail else None
    header = detail if isinstance(detail, dict) else {}

    payload[CLAIM_MODIFIED_BASELINE_KEY] = {
        "ModifiedDate": header.get("ModifiedDate"),
        "ModifiedBy": header.get("ModifiedBy"),
        "Block": block,
    }
    if log_fn:
        log_fn(f"{label}: claim-modified baseline for {claim_number} = "
               f"{header.get('ModifiedDate')!r}")
    return token


def get_benefit_index_details(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """GET GetBenefitIndexDetails — benefit index rows for a claim."""
    url = f"{_urls_for(customer)['claim']}/GetBenefitIndexDetails"
    params = dict(kwarg)
    params["claimNumber"] = claim_number
    r = requests.get(
        url,
        params=params,
        headers={"Authorization": f"Bearer {token}", "Accept": "application/json"},
        timeout=120,
    )
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_adjudication_log(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Claim/Claim/GetAdjudicationLog — adjudication service log for a claim.

    Flattens the various response shapes into a list of
    ``ClaimAdjudicationServiceLogDetail`` rows, then prefers fee-schedule/price
    adjustment entries (falling back to the first 20 rows when none match) and
    returns them wrapped in the standard ``entries`` envelope.
    """
    url = f"{_urls_for(customer)['claim']}/GetAdjudicationLog"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"claimNumber": claim_number, **kwarg}
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    data = r.json()

    all_logs = []
    if isinstance(data, dict) and "entries" in data:
        for entry in data["entries"]:
            all_logs.extend(entry.get("ClaimAdjudicationServiceLogDetail", []))
    elif isinstance(data, dict) and "adjudication_log" in data:
        for entry in data["adjudication_log"].get("entries", []):
            all_logs.extend(entry.get("ClaimAdjudicationServiceLogDetail", []))
    elif isinstance(data, dict) and "ClaimAdjudicationServiceLogDetail" in data:
        all_logs.extend(data.get("ClaimAdjudicationServiceLogDetail", []))
    elif isinstance(data, list):
        for entry in data:
            all_logs.extend(entry.get("ClaimAdjudicationServiceLogDetail", []))

    if not all_logs:
        print("WARNING: No logs extracted. Check API structure.")
        print("DEBUG keys:", data.keys() if isinstance(data, dict) else type(data))

    base_logs = all_logs[:20] if all_logs else []
    filtered_logs = [
        log for log in all_logs
        if log.get("Step") in ["FeeScheduleHelper", "PriceHelper"]
        and any(term in log.get("LogText", "").lower() for term in [
            "adjust", "adjusting", "adjusted", "adjustment",
            "allowed adjusted %",
            "new allowed amount"
        ])
    ]
    final_logs = filtered_logs if filtered_logs else base_logs
    return {
        "entries": [
            {
                "Success": True,
                "ClaimAdjudicationServiceLogDetail": final_logs,
                "RecordCount": len(final_logs)
            }
        ]
    }


def get_payer_pdf_details(claim_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Claim/Claim/GetPayerPdfDetails/{claim_id} — payer (PayerCompass) PDF details for a claim."""
    url = f"{_urls_for(customer)['claim']}/GetPayerPdfDetails/{claim_id}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_eoc_doc_details(claim_number: str, modifier: str = None, cpt_code: str = None, token: str = None, *, customer: str, include_modifier: bool = True, **kwarg):
    """GET /Claim/Claim/GetEOCDOCDetails?claimNumber={claimNumber}&modifier={modifier}&cpt_code={cpt_code} — EOC doc details (fee schedule, withhold, etc.) for a claim."""
    url = f"{_urls_for(customer)['claim']}/GetEOCDOCDetails"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"claimNumber": claim_number, **kwarg}
    if include_modifier and modifier is not None:
        params["modifier"] = modifier
    if cpt_code is not None:
        params["cpt_code"] = cpt_code
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_referral_claim_search(start_date: str = None, end_date: str = None, token: str = None, date_format: str = None, *, customer: str, **kwarg):
    """GET /Claim/GetReferralClaimSearch — referral claim search. Dates normalized to YYYY-MM-DD; use date_format (e.g. '%Y%m%d') if input is in another format."""
    url = f"{_urls_for(customer)['claim']}/GetReferralClaimSearch"
    params = kwarg
    if start_date:
        params["DateOfServiceFrom"] = normalize_date(start_date, date_format)
    if end_date:
        params["DateOfServiceTo"] = normalize_date(end_date, date_format)
    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, params=params, headers=headers)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_claim_attachments(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Claim/Claim/{claimNumber}/Attachment?claimNumber={claimNumber} — list of attachments for given claimNumber."""
    url = f"{_urls_for(customer)['claim']}/{claim_number}/Attachment"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"claimNumber": claim_number, **kwarg}
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_claim_audit(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Claim/{claimNumber}/Audit — claim audit trail for given claimNumber."""
    url = f"{_urls_for(customer)['claim']}/{claim_number}/Audit"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_place_of_service(token: str = None, *, customer: str, **kwarg):
    """GET /PlaceOfService — list of place of service codes."""
    _, _, base_url = _get_config(customer)
    url = f"{base_url}/Claim/PlaceOfService"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_claim_institutional(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Institutional — create or update an institutional claim. Body is JSON."""
    url = f"{_urls_for(customer)['claim']}/Institutional"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_claim_professional(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Professional — create or update a professional (HCFA) claim. Body is JSON.

    FINDINGS (PA remediation 2026-07, confirmed in pphp UAT + prod) — read before
    re-POSTing a live professional claim (e.g. to attach an auth):

    1. ServiceLocation DUPLICATION — DROP ``RenderingProviderWorkingLocationID``.
       This endpoint synthesizes an extra ``ServiceLocation`` provider from
       ``RenderingProviderNPI`` + ``RenderingProviderWorkingLocationID`` and
       ACCUMULATES it on every POST whenever the rendering NPI already appears as a
       ServiceLocation. Each call grows the provider list by one duplicate. Remove
       ``RenderingProviderWorkingLocationID`` from the body before POSTing; Rendering
       is still rebuilt from the flat ``RenderingProviderNPI`` (no data loss). After
       the fix, provider counts may SHRINK (de-dup) — verify by NPI SET, not count:
       no distinct NPI should disappear (a ServiceLocation NPI is retained as
       ``FacilityNPI``).

    2. Endpoint rebuilds providers from FLAT NPI fields (RenderingProviderNPI,
       ReferringProviderNPI, FacilityNPI). Do NOT try to send a trimmed ``Providers``
       list or omit a flat NPI to "clean up" — that DROPS providers.

    3. NO-DROP guard -> route to SME. If the claim carries data this body cannot
       represent without loss, do NOT send a lossy body — route to SME. Known cases:
         * Ordering provider present  -> no field here; sending drops it.
         * ServiceLocation NPI not in registry -> POST rejects it; NPI lost.

    4. ``VendorLocationID`` is REQUIRED. Missing it returns HTTP 400
       "Vndor is required." Vendor lookup by TaxID may return multiple locations with
       no resolvable VendorLocationID -> unresolvable, route to SME.

    5. Re-adjudication can revert a landed change. A successful POST is not terminal;
       always re-GET later (not just the immediate post-POST GET, which can read a
       stale state) and reconcile.
    """
    url = f"{_urls_for(customer)['claim']}/Professional"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_claim_attachments(claim_number: str, payload: list, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Claim/{claimNumber}/Attachment?claimNumber={claimNumber} — upload claim attachments. Body is a JSON array."""
    url = f"{_urls_for(customer)['claim']}/{claim_number}/Attachment"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    params = {"claimNumber": claim_number, **kwarg}
    r = requests.post(url, json=payload, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_process_hh_review_claims(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/ProcessHHReviewClaims — process HH review claims. Body is JSON."""
    url = f"{_urls_for(customer)['claim']}/ProcessHHReviewClaims"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_add_claim_internal_memo(claim_number: str, claim_memo: str, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/AddClaimInternalMemo — add internal memo to a claim. Params passed as query string."""
    url = f"{_urls_for(customer)['claim']}/AddClaimInternalMemo"
    params = {"claimNumber": claim_number, "claimMemo": claim_memo}
    params.update(kwarg)
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    r = requests.post(url, params=params, headers=headers, timeout=15)
    print(r.url)
    r.raise_for_status()
    return r.json()


# Fields the finalize API must NEVER receive from us. HA_CORE derives both
# itself: AdjustedAmount is auto-adjusted outside COB, and Deductible comes from
# the member accumulator that is already on the claim line. Sending our own
# values is wrong (AdjustedAmount) or clobbers the real per-line deductible with
# a recomputed/zeroed value. These are stripped from EVERY finalize body as a
# hard block, independent of what the flow/tty api_param happens to map.
BLOCKED_FINALIZE_FIELDS = ("AdjustedAmount", "Deductible")


def _strip_blocked_finalize_fields(payload, bypass: bool = False):
    """Remove BLOCKED_FINALIZE_FIELDS from a finalize body before it is POSTed.

    Returns a cleaned copy (never mutates the caller's object). Handles a single
    body dict or a list of body dicts. When ``bypass`` is True the payload is
    returned unchanged — the ONLY way to send these fields (e.g. a genuine COB
    ``AdjustedAmount``). Even when a caller sets a value, it is dropped unless
    ``bypass`` is explicitly True.
    """
    if bypass:
        return payload

    def _clean(body):
        if isinstance(body, dict):
            return {k: v for k, v in body.items() if k not in BLOCKED_FINALIZE_FIELDS}
        return body

    if isinstance(payload, list):
        return [_clean(b) for b in payload]
    return _clean(payload)


def post_finalize_hcfa_claim_manually(payload: dict, token: str = None, *, customer: str, bypass: bool = False, **kwarg):
    """POST /Claim/FinalizeHCFAClaimManually — finalize a professional (HCFA) claim manually.

    Body is JSON (built by core/ExportResults/processBatchOutput._build_finalize_body).
    New per-reason format — only the AFFECTED Reason positions (1-6) are sent::

        {
          "Hash": "", "StatusCodeID": 6109, "InternalNote": "",
          "ClaimNumber": "2026...", "ClaimLineItemID": 14191532,
          "StatusCodeID2": 6109, "ReasonID2": 707,
          "ReasonCode2": "U0097", "ReasonCode2Description": "DENIED - DUPLICATE...",
          "AllowedAmount": 80.0, "AdjustedAmount": 0.0, "Copay": 0.0,
          "Coinsurance": 0.0, "Deductible": 0.0, "WithHoldInterest": 0.0
        }

    StatusCodeID ints come from StatusCode_MasterList.xlsx; ReasonID + description
    from ReasonCode_MasterList.xlsx. Headers: Authorization Bearer + JSON.

    FINDINGS (PA remediation 2026-07) — cost-share + reason-slot rules:

    1. WithHoldInterest — when the member/provider has a withhold % (calculator
       ``ApplyWithHoldValue > 0``), the body MUST carry the computed withhold as
       ``WithHoldInterest`` (= ceil2(NetAmount * WH%/100)); defaults to 0 otherwise.
       Source of the value: cost_share_calculator ``WithholdAmount`` -> mapped in
       processBatchOutput._handle_cost_share -> tty api_param
       ``WithHoldInterest: calculation_cost_share.WithHoldInterest``. Note the exact
       casing ``WithHoldInterest`` (NOT the calculator's internal ``WithholdAmount``).

    2. AdjustedAmount + Deductible — HARD-BLOCKED. Both are stripped from every
       finalize body here before the POST (see ``BLOCKED_FINALIZE_FIELDS`` /
       ``_strip_blocked_finalize_fields``), regardless of what the flow/tty
       api_param maps. HA_CORE auto-adjusts AdjustedAmount (outside COB) and the
       per-line Deductible is already applied on the claim line by the member
       accumulator, so sending our values is wrong/clobbering. Pass
       ``bypass=True`` to send them anyway (e.g. a genuine COB AdjustedAmount);
       otherwise they are removed even if present in the payload.

    3. Single approval code per line — if a line carries MULTIPLE clearable trigger
       codes, write the decision code to the FIRST matched Reason slot only and BLANK
       the other matched slots (StatusCodeID{n}/ReasonID{n}/ReasonCode{n}=""). Do NOT
       write the same approval code into every matched slot.

    4. Post-finalize re-adjudication can REVERT the write. A successful finalize is
       not terminal — the system may re-adjudicate and restore a pend code (e.g.
       U0077 "AUTH ON FILE" flipping back to AU003 "AUTH NOT ON FILE"). Re-GET later
       and reconcile; do not trust the immediate post-finalize GET alone.

    5. Amounts-only finalize does NOT change disposition/status. Sending only
       amounts (AllowedAmount/Copay/Coinsurance/Deductible/WithHoldInterest) with NO
       StatusCodeID/ReasonID slots leaves the line's status and reason untouched — a
       Pended line stays Pended, a Denied line stays Denied (and a $0-net Denied line
       simply ignores the withhold). Verified live in UAT 2026-07: an amounts-only
       push on a Pended S0003 line kept it Pended with amounts unchanged. To actually
       clear/flip a disposition you MUST pass StatusCodeID + ReasonID. NOTE: such a
       manual finalize can relabel the claim header from "AA Pend" (auto-adjudication
       pend) to "MA Pend" (manual-adjudication pend) — for our purposes these are
       EQUIVALENT (both unresolved pends; neither is paid/finalized).
    """
    url = f"{_urls_for(customer)['claim']}/FinalizeHCFAClaimManually"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    payload = _strip_blocked_finalize_fields(payload, bypass=bypass)
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_finalize_ub_claim_manually(payload: dict, token: str = None, *, customer: str, bypass: bool = False, **kwarg):
    """POST /Claim/FinalizeUBClaimManually — finalize an institutional (UB) claim manually.

    Body is JSON in the same per-reason format as
    post_finalize_hcfa_claim_manually (see that docstring). Only AFFECTED Reason
    positions (1-6) are sent; StatusCodeID/ReasonID/description come from the
    master-list xlsx. Headers: Authorization Bearer + JSON.

    AdjustedAmount + Deductible are HARD-BLOCKED (stripped before POST) exactly
    as in post_finalize_hcfa_claim_manually; pass ``bypass=True`` to send them.
    """
    url = f"{_urls_for(customer)['claim']}/FinalizeUBClaimManually"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    payload = _strip_blocked_finalize_fields(payload, bypass=bypass)
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_readjudicate_claim(claim_number: str, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Claim/ReAdjudicate/{claimNumber}?claimNumber={claimNumber} — re-adjudicate a claim. Claim number passed in URL path and as query param, no body."""
    url = f"{_urls_for(customer)['claim']}/ReAdjudicate/{claim_number}"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    params = {"claimNumber": claim_number, **kwarg}
    r = requests.post(url, headers=headers, params=params, timeout=120)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_claim_refund(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Claim/ClaimRefundProcess — create a claim refund request.

    Body is JSON, e.g.::

        {
          "ClaimNumber": "2026052600322980",
          "LetterText": "Lettertext Test",
          "LetterReasonID": 149,
          "FirstRefundLetterDate": "2026-07-25",
          "FirstAmountRequested": 94.75,
          "SecondRefundLetterDate": "2026-08-26",
          "SecondAmountRequested": 5.25,
          "ClaimRefundComments": [{"comment": "Comments From API"}]
        }

    Returns dict with ``Success`` (bool), ``Message`` (str), and ``ClaimRefundID`` (int).
    """
    url = f"{_urls_for(customer)['claim']}/ClaimRefundProcess"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_claim_adjustment(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Claim/ClaimAdjustProcess — create a claim adjustment.

    Body is JSON built by the caller (flow/tty ``api_param``); all parameters
    are supplied dynamically. e.g.::

        {
          "ClaimNumber": "2026052900323157",   # historical/original claim
          "AdjustmentReasonID": 72,
          "mergedClaimNumber": "2026052900323999"  # current claim (or null)
        }

    Returns dict with ``IsSuccess`` (bool), ``Message`` (str), and
    ``NewClaimNumber`` (str).
    """
    url = f"{_urls_for(customer)['claim']}/ClaimAdjustProcess"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return _raise_if_body_reports_failure(
        r.json(), f"ClaimAdjustProcess claim {payload.get('ClaimNumber')}"
    )


# -- Shared claim-type classifier (single source of truth for UB vs HCFA) --

def is_institutional_claim_type(value) -> bool:
    """True when *value* represents an institutional (UB) claim type."""
    return str(value or "").strip().lower() in ("institutional", "ub")


# -- Attach Authorization to Claim --

_RECEIVED_TYPE_MAP = {
    "Electronic Claim": "Electronic",
    "OCM/OCR Claim": "OCR",
    "Paper Claim": "Paper",
}

_LINE_DROP_FIELDS_UB = ("NdcCode", "NdcQuantity", "NdcUnit")


def _provider_npi_by_type(response: dict, *types) -> str:
    """Return the NPI of the first Providers[] entry whose Type matches any of *types."""
    wanted = [t.lower() for t in types]
    for p in (response.get("Providers") or []):
        if isinstance(p, dict) and str(p.get("Type") or "").strip().lower() in wanted:
            npi = str(p.get("NPI") or "").strip()
            if npi:
                return npi
    return ""


def _build_attach_auth_body(response: dict, auth_number: str) -> dict:
    """Build a full-claim re-POST body that carries the CLAIM-LEVEL AuthNumber.

    LEGACY for attaching auths. ``attach_auth_to_claim`` no longer uses this —
    there is a dedicated ``/Claim/Claim/AttachAuthToClaim`` endpoint that sets the
    auth without resubmitting the claim. Kept because the remediation and probe
    scripts under ``scripts/`` still build a full claim body, and because the
    findings below apply to ANY re-POST of a live claim, not just auth attachment.

    Mirrors the live claim shape. Institutional (UB) claims carry extra required
    fields; Professional (HCFA) claims use the simpler form.

    FINDINGS (PA remediation 2026-07) — read before re-POSTing any live claim:

    * THIS IS LOSSY. Only a WHITELIST of fields is copied from the live claim.
      Anything not in that whitelist is NOT sent, so a re-POST can drop or reset
      data it doesn't explicitly carry. Confirm every field the claim needs is
      either in the whitelist or safe to lose. If a present field has no home in
      the body and would be lost, do NOT send — route to SME (no-drop rule). Build
      a ``_before.json`` snapshot and diff ``_after.json`` by NPI SET (not count).

    * Fields AUTO-ADJUSTED by HA_CORE — do NOT hand-set these; the core recomputes
      them on ingest and a manually-supplied value is overwritten:
        - ``AdmissionDate`` / ``Admissiondate`` (UB — the body defaults it from
          StatementCoverFromDate but HA_CORE re-derives it).
        - ``AdjustedAmount`` (auto-adjusted unless COB — see
          post_finalize_hcfa_claim_manually).
      When adding fields here, first check whether HA_CORE owns that value; if so,
      leave it out rather than fight the auto-adjust.

    * RenderingProviderWorkingLocationID (WLID) — for Professional claims the WLID
      MUST be dropped from the POST body: it drives the ServiceLocation-duplication
      bug (the endpoint synthesizes and accumulates a ServiceLocation from
      RenderingProviderNPI + WLID on every POST). Rendering is rebuilt from the flat
      ``RenderingProviderNPI`` so no data is lost. See ``post_claim_professional``.

    * Re-GET after any such POST to verify: there is a reflection lag, and
      re-adjudication can later revert the state.
    """
    line_items = response.get("LineItems", []) or []
    ctype = str(response.get("Type") or response.get("ClaimType") or "").strip()
    institutional = is_institutional_claim_type(ctype)

    if institutional:
        line_items = [
            {k: v for k, v in li.items() if k not in _LINE_DROP_FIELDS_UB}
            for li in line_items if isinstance(li, dict)
        ]

    received_type = _RECEIVED_TYPE_MAP.get(
        response.get("ReceivedType"), response.get("ReceivedType")
    )

    body = {"LineItems": line_items}

    for i, dx in enumerate(response.get("DxCodes", []) or []):
        if isinstance(dx, dict):
            body[f"Dx{chr(65 + i)}"] = dx.get("Code")

    body.update({
        "VendorLocationID": (
            response.get("VendorLocationID")
            or (response.get("Vendor") or {}).get("VendorLocationID")
            if isinstance(response.get("Vendor"), dict) else response.get("VendorLocationID")
        ),
        "ClaimNumber": response.get("ClaimNumber"),
        "OriginalReceivedDate": response.get("OriginalReceivedDate"),
        "TotalCharges": response.get("TotalCharges"),
        "ReceivedType": received_type,
        "Type": response.get("Type") or response.get("ClaimType"),
        "PatientNumber": response.get("PatientNumber"),
        "InsuredNumber": response.get("InsuredNumber"),
        "AuthNumber": auth_number,
    })

    if institutional:
        stmt_from = response.get("StatementCoverFromDate") or response.get("FirstDateofService") or ""
        attending_npi = _provider_npi_by_type(response, "Attending")
        operating_npi = _provider_npi_by_type(response, "OperatingPhysician") or attending_npi
        body.update({
            "TypeOfBill": response.get("TypeOfBill") or "",
            "StatementCoverFromDate": stmt_from,
            "StatementCoverToDate": response.get("StatementCoverToDate") or stmt_from,
            "Admissiondate": response.get("AdmissionDate") or stmt_from,
            "RenderingProviderNPI": _provider_npi_by_type(response, "Rendering"),
            "AttendingProviderNPI": attending_npi,
            "OperatingProviderNPI": operating_npi,
        })

    return body


# Body-level success flags. Several endpoints answer HTTP 200 and report their
# own failure inside the body, so raise_for_status alone would pass a rejected
# call off as a success.
_BODY_SUCCESS_FLAGS = ("IsSuccess", "Success")


def _raise_if_body_reports_failure(result, what: str):
    """Raise when a 200 response carries an explicit body-level failure flag.

    Only an explicit ``False`` counts. An absent flag is left alone, so
    endpoints that do not report one keep working unchanged.
    """
    if isinstance(result, dict):
        for flag in _BODY_SUCCESS_FLAGS:
            if result.get(flag) is False:
                raise RuntimeError(f"{what} rejected: {result.get('Message')!r}")
    return result


def attach_auth_to_claim(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Claim/Claim/AttachAuthToClaim — attach an auth to ONE claim line.

    *payload* needs ``ClaimNumber``, ``ClaimLineItemDetailId`` and
    ``AuthorizationNumber``. ``ClaimLineItemDetailId`` is the claim's own
    ``LineItems[].LineItemID`` (verified against a live claim; despite the name
    there is no separate detail-level id to look up).

    The endpoint is common to Professional and Institutional claims — it needs no
    claim Type and does not resubmit the claim, so none of the full-claim re-POST
    hazards in ``_build_attach_auth_body`` apply here. Prefer this over re-POSTing.

    The wire body nests the line under ``ClaimLineItems``, which accepts several
    entries per call. One call per line item is sent instead, because each service
    line is adjudicated independently and there is no cross-line accumulator to
    batch them with. The endpoint is additive, so per-line calls compose.

    Header vs SERVICE-LINE auth are separate fields. This sets the per-line auth at
    ``LineItems[].AuthNumber``; the claim header carries its own
    ``Authorization.Number``. A claim can legitimately hold a different auth per
    line than the header, so verify an attach by reading the line, not the header.

    Raises on failure, including the ``IsSuccess: false`` case below, so
    ``dispatch_api_calls`` records the call as failed rather than silently OK.
    """
    claim_number = payload.get("ClaimNumber")
    auth_number = payload.get("AuthorizationNumber")
    line_item_id = payload.get("ClaimLineItemDetailId")
    missing = [
        name for name, value in (
            ("ClaimNumber", claim_number),
            ("ClaimLineItemDetailId", line_item_id),
            ("AuthorizationNumber", auth_number),
        ) if value in (None, "")
    ]
    if missing:
        # A null here means the flow could not single out one surviving auth (or one
        # line), so there is nothing safe to attach. Raising keeps the guess out of
        # the claim and surfaces the line for rework.
        raise ValueError(
            f"attach_auth_to_claim: missing required {', '.join(missing)} "
            f"(got {payload!r})"
        )

    body = {
        "ClaimNumber": str(claim_number),
        "ClaimLineItems": [{
            "ClaimLineItemDetailId": line_item_id,
            "AuthorizationNumber": str(auth_number),
        }],
    }

    url = f"{_urls_for(customer)['claim']}/AttachAuthToClaim"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=body, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return _raise_if_body_reports_failure(
        r.json(),
        f"AttachAuthToClaim claim {claim_number} line {line_item_id} auth {auth_number}",
    )


# endregion

# region Common

def get_attachment(file_name: str, token: str = None, *, customer: str, **kwarg):
    """GET /Attachment/{fileName} — download attachment by unique file name. Returns JSON with FileContent bytes."""
    url = f"{_urls_for(customer)['common']}/Attachment/{file_name}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_dx_codes_detail(token: str = None, *, customer: str, **kwarg):
    """GET /Common/DxCode — get Dx code details by exact codes (pass codes via kwarg)."""
    url = f"{_urls_for(customer)['common']}/Common/DxCode"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_service_codes_detail(token: str = None, *, customer: str, **kwarg):
    """GET /Common/ServiceCode — get service code details by exact codes (pass codes via kwarg)."""
    url = f"{_urls_for(customer)['common']}/Common/ServiceCode"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_counties(token: str = None, *, customer: str, **kwarg):
    """GET /County — list of all US counties."""
    url = f"{_urls_for(customer)['common']}/County"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_determinant(token: str = None, *, customer: str, **kwarg):
    """GET /Determinant — get determinant by type (pass Type via kwarg)."""
    url = f"{_urls_for(customer)['common']}/Determinant"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_dx_code_search(token: str = None, *, customer: str, **kwarg):
    """GET /DxCode — search Dx codes by parameters."""
    url = f"{_urls_for(customer)['common']}/DxCode"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_portal_receipt_setting(token: str = None, *, customer: str, **kwarg):
    """GET /PortalReceiptSetting — portal receipt settings by LOBID and IPAID."""
    url = f"{_urls_for(customer)['common']}/PortalReceiptSetting"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_service_code_search(token: str = None, *, customer: str, **kwarg):
    """GET /ServiceCode — search service (procedure) codes by parameters."""
    url = f"{_urls_for(customer)['common']}/ServiceCode"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_user(token: str = None, *, customer: str, **kwarg):
    """GET /User — get user by ID (pass UserID via kwarg)."""
    url = f"{_urls_for(customer)['common']}/User"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_zip_code(code: str, token: str = None, *, customer: str, **kwarg):
    """GET /ZipCode/{code} — get state, county, and cities for a zip code."""
    url = f"{_urls_for(customer)['common']}/ZipCode/{code}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_encryption(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Encryption — generate encrypted string from dynamic object. Body is JSON."""
    url = f"{_urls_for(customer)['common']}/Encryption"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def create_new_ticket(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Common/CustomerService/CreateNewTicket — create a customer-service ticket.

    Required payload fields:
        MemberId                        (str)  e.g. "Y03000950" — MemberNumber from GET /Claim/Claim search results
        CustomerServiceQueueID          (int)  e.g. 32
        TicketDetailComment             (str)
        CustomerServiceCategoryTypeID   (int)  e.g. 317
        CustomerServiceSubCategoryTypeID(int)  e.g. 1513

    ``TicketDetailComment`` may carry ``{dot.path}`` markers; ExportResults
    resolves them before dispatch, so this receives finished text.

    Returns dict with ``Success`` (bool) and ``Message`` (str, includes Tracking ID
    on success). A rejected ticket answers 200 with ``Success`` false, so that is
    raised rather than reported as a created ticket.
    """
    url = f"{_urls_for(customer)['common']}/CustomerService/CreateNewTicket"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return _raise_if_body_reports_failure(
        r.json(), f"CreateNewTicket member {payload.get('MemberId')}"
    )

# endregion

# region Member

def get_member(token: str = None, *, customer: str, **kwarg):
    """Get member details by member number (requires Bearer token from get_token)."""
    url = _urls_for(customer)["member"]
    params = kwarg
    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, params=params, headers=headers)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_ccs_eligibility(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/CCSEligibility. Header: Authorization Bearer token (401 when expired).
    Success 200: MemberLastName, MemberFirstName, MemberDOB, CaseNumber, Diagnosis, EligibilityStatus,
    EligibilityReason, StartDate, EndDate, ReferrerName, MedicalHomeName, HomeNameStatus, DXOnly."""
    url = f"{_urls_for(customer)['member']}/{member_number}/CCSEligibility"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_by_number(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber} — full member details for given memberNumber."""
    url = f"{_urls_for(customer)['member']}/{member_number}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_id_card(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Attachment/IDCard — member ID card attachment."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Attachment/IDCard"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_claims(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Claims — all claims for a member (pass MemberNumber via kwarg)."""
    url = f"{_urls_for(customer)['member']}/Claims"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_claim_by_id(claim_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/Claims/{claimId} — single claim for a member by claimId."""
    url = f"{_urls_for(customer)['member']}/Claims/{claim_id}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_contacts_poa(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Contacts/Poa — active Power of Attorney records for a member."""
    url = f"{_urls_for(customer)['member']}/Contacts/Poa"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_contacts_providers(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Contacts/Providers — provider addresses from member's claims."""
    url = f"{_urls_for(customer)['member']}/Contacts/Providers"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_coverage_plan(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Coverage/Plan — member's health plan."""
    url = f"{_urls_for(customer)['member']}/Coverage/Plan"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_coverage_primary_care(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Coverage/PrimaryCare — member's PCP."""
    url = f"{_urls_for(customer)['member']}/Coverage/PrimaryCare"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_deductible(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Deductible — member deductible limit and claim sum."""
    url = f"{_urls_for(customer)['member']}/Deductible"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_directory_specialties(token: str = None, *, customer: str, **kwarg):
    """GET /Member/Directory/Specialties — list of all specialties."""
    url = f"{_urls_for(customer)['member']}/Directory/Specialties"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_id_cards(token: str = None, *, customer: str, **kwarg):
    """GET /Member/IdCards — member ID cards."""
    url = f"{_urls_for(customer)['member']}/IdCards"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_address(member_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberID}/Address — member addresses by memberID (primary key)."""
    url = f"{_urls_for(customer)['member']}/{member_id}/Address"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_alert_case(member_number: str, case_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/alert/case/{caseID} — case member alert."""
    url = f"{_urls_for(customer)['member']}/{member_number}/alert/case/{case_id}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_attachments(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Attachment — list of member attachments."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Attachment"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_census(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Census — member census data."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Census"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_coordination_of_benefit(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/CoordinationOfBenefit — member COB data."""
    url = f"{_urls_for(customer)['member']}/{member_number}/CoordinationOfBenefit"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_coverage_history(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/CoverageHistory — member coverage history."""
    url = f"{_urls_for(customer)['member']}/{member_number}/CoverageHistory"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_er(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/ER — member ER data."""
    url = f"{_urls_for(customer)['member']}/{member_number}/ER"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_external_cases(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/externalcase — member external cases."""
    url = f"{_urls_for(customer)['member']}/{member_number}/externalcase"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_lab(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Lab — member lab data."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Lab"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_power_of_attorney(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/PowerOfAttorney — member power of attorney records."""
    url = f"{_urls_for(customer)['member']}/{member_number}/PowerOfAttorney"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_prescriptions(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Prescription — member prescriptions."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Prescription"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_providers(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Provider — member providers."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Provider"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_specialized_program(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/specializedprogram — member specialized program."""
    url = f"{_urls_for(customer)['member']}/{member_number}/specializedprogram"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_member_transportation(member_number: str, token: str = None, *, customer: str, **kwarg):
    """GET /Member/{memberNumber}/Transportation — member transportation records."""
    url = f"{_urls_for(customer)['member']}/{member_number}/Transportation"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_check_valid_member(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/CheckValidMember — check if MemberCode exists in HP system. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/CheckValidMember"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_member_directory_search(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/Directory/Search — search provider directory. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/Directory/Search"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_member_external_portal_sync(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/ExternalPortalSync — sync member from external portal. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/ExternalPortalSync"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_get_member_detail(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/GetMemberDetail — returns basic detail of a member. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/GetMemberDetail"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_get_primary_holder_email(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/GetPrimaryHolderEmail — get primary holder's email. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/GetPrimaryHolderEmail"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_get_relationship(payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/GetRelationship — get relationship from HP system. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/GetRelationship"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_member_alert(member_number: str, payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/{memberNumber}/alert — create/save member alert. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/{member_number}/alert"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()


def post_terminate_member_alert_case(member_number: str, case_id: str, payload: dict, token: str = None, *, customer: str, **kwarg):
    """POST /Member/{memberNumber}/alert/case/{caseID} — terminate case member alert. Body is JSON."""
    url = f"{_urls_for(customer)['member']}/{member_number}/alert/case/{case_id}"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    r = requests.post(url, json=payload, headers=headers, params=kwarg)
    print(r.url)
    r.raise_for_status()
    return r.json()

# endregion

# region Provider

def get_provider_search(token: str = None, *, customer: str, **kwarg):
    """GET /Provider — matching providers for member_number, npi."""
    url = _urls_for(customer)["provider"]
    params = kwarg
    if params == {}:
        params = {
            "PageNumber": 1,
            "DisplayLength": 100,
        }

    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, params=params, headers=headers)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_provider_by_id(provider_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Provider/{providerID} — provider details for given providerID."""
    url = f"{_urls_for(customer)['provider']}/{provider_id}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_provider_directory(token: str = None, *, customer: str, **kwarg):
    """GET /Provider/Directory — provider directory search. Returns up to 500 matching providers."""
    url = f"{_urls_for(customer)['provider']}/Directory"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_provider_attachments(provider_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Provider/{ProviderID}/Attachment — provider attachments by provider ID."""
    url = f"{_urls_for(customer)['provider']}/{provider_id}/Attachment"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_provider_specialty(token: str = None, *, customer: str, **kwarg):
    """GET /Provider/Specialty — list of provider specialties."""
    url = f"{_urls_for(customer)['provider']}/Specialty"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_vendor_by_tax_id(tax_id: str, token: str = None, *, customer: str, **kwarg):
    """GET /Vendor/TIN/{taxID} — vendor details by tax ID."""
    _, _, _base = _get_config(customer)
    url = f"{_base}/Provider/Vendor/TIN/{tax_id}"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()


def get_provider_locations(token: str = None, *, customer: str, **kwarg):
    """GET /Provider/ProviderLocations — search provider locations by name or provider number."""
    url = f"{_urls_for(customer)['provider']}/ProviderLocations"
    headers = {"Authorization": f"Bearer {token}"}
    params = kwarg
    r = requests.get(url, headers=headers, params=params)
    print(r.url)
    r.raise_for_status()
    return r.json()

# endregion
def search_determinants_graphql(token: str, customer: str, search_by: str, search_for: str, det_type: str = "", page_number: int = 1):
    url = _urls_for(customer)['graphsvc']
    query = """
    query DeterminantSearch($input: DeterminantSearchInput) {
      determinantSearch(input: $input) {
        success
        results { determinantId determinantName determinantType }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {
            "input": {
                "searchBy": search_by,
                "searchFor": search_for,
                "determinantType": det_type,
                "pageNumber": page_number,
                "pageSize": 200,
                "sortDescending": True
            }
        }
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {token}"}, json=payload)
    r.raise_for_status()
    import json
    data = r.json()
    print(f"\n--- API RESPONSE FOR {search_for} ---")
    print(json.dumps(data.get('data', {}).get('determinantSearch', {}).get('results', []), indent=2)[:500] + "\n... [TRUNCATED] ..." if len(json.dumps(data.get('data', {}).get('determinantSearch', {}).get('results', []))) > 500 else json.dumps(data.get('data', {}).get('determinantSearch', {}).get('results', []), indent=2))
    print("--------------------------------------\n")
    return data

def update_contract_exception_graphql(token: str, customer: str, input_data: dict):
    url = _urls_for(customer)['graphsvc']
    query = """
    mutation UpdateContractException($input: UpdateContractExceptionInput!) {
      updateContractException(input: $input) {
        success
        errors
        data {
          exceptionId
          exceptionOfContract
          formType
          exceptionType
          determinant
          authReqd
          payAction
          adjCode
          effectiveDate
          terminationDate
          isLesserOfApplies
          isWholeClaim
          isTurnOffSequestration
          turnOffNcciEdits
          turnOffDuplicateLogic
          isLesserOfBilledTotal
          modifiedBy
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {
            "input": input_data
        }
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {token}"}, json=payload)
    r.raise_for_status()
    return r.json()
def create_contract_default_graphql(token: str, customer: str, input_data: dict):
    url = _urls_for(customer)['graphsvc']
    query = """
    mutation CreateContractDefault($input: CreateContractDefaultInput!) {
      createContractDefault(input: $input) {
        success
        errors
        data {
          id
          name
          isAllHealthPlan
          lineOfBusinessId
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {
            "input": input_data
        }
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {token}"}, json=payload)
    r.raise_for_status()
    return r.json()


def create_benefit_index_graphql(token: str, customer: str, input_data: dict) -> dict:
    url = _urls_for(customer)['graphsvc']
    query = """
    mutation CreateBenefitIndex($input: CreateBenefitIndexInput!) {
      createBenefitIndex(input: $input) {
        success
        statusCode
        errorCode
        message
        errors {
          field
          message
        }
        benefitIndexId
        createdItemsCount
        createdItems {
          benefitIndexItemId
          network
          determinant
          benefitIndexActionIds
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {
            "input": input_data
        }
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"}, json=payload)
    return r.json()


def get_determinant_group_graphql(token: str, customer: str, determinant_id: str, group_name: str) -> dict:
    url = _urls_for(customer)['graphsvc']
    query = """
    query GetGroupConfiguration($determinantId: String!, $groupName: String!) {
      determinantGroup(determinantId: $determinantId, groupName: $groupName) {
        success
        errorCode
        message
        groupId
        groupName
        totalCriteria
        criteria {
          sourceTable
          subSource
          include
          exclude
          includeRange {
            from
            to
          }
          excludeRange {
            from
            to
          }
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {
            "determinantId": determinant_id,
            "groupName": group_name
        }
    }
    r = requests.post(url, headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"}, json=payload)
    return r.json()


def save_benefit_plan_rest(
    payload: dict,
    auth_header: str = None,
    user_ip: str = "127.0.0.1",
    base_url: str = "https://sapsvc.test.healthaxis.net",
    timeout: int = 30
) -> dict:
    """
    POST /api/Benefit/SaveBenefitPlan - Creates or updates a Benefit Plan in HealthAxis SAP REST API.
    Returns the created benefit plan object including BenefitPlanID and IsBenefitIndexItemsExists boolean.
    """
    url = f"{base_url.rstrip('/')}/api/Benefit/SaveBenefitPlan"
    auth = auth_header or os.environ.get(
        "SAP_SVC_AUTH",
        "Basic QXV0aGVudGljYXRpb25UeXBlOjN8QWNjZXNzVG9rZW46NzI2Ni0yfGhhc2g6YjI3ZjJiYzBhYmVhYTQ2YzM0ZTM2NGZlMzM2ZTA5OGYzN2Y4NzA5NTg3ZGE4NjUwMDg5MzllOTI0ODY3NTVlY3xTaXRlSUQ6MQ=="
    )
    headers = {
        "Authorization": auth,
        "UserIPAddress": user_ip,
        "Content-Type": "application/json"
    }
    r = requests.post(url, headers=headers, json=payload, verify=False, timeout=timeout)
    r.raise_for_status()
    return r.json()



def edit_benefit_index_graphql(token: str, customer: str, input_data: dict) -> dict:
    """GraphQL mutation: editBenefitIndex — modifies or appends items on an existing Benefit Index."""
    url = _urls_for(customer)['graphsvc']
    query = """
    mutation EditBenefitIndex($input: EditBenefitIndexInput!) {
      editBenefitIndex(input: $input) {
        success
        statusCode
        status
        message
        errorCode
        planCode
        benefitPlanId
        benefitIndexId
        createdItemsCount
        createdItems {
          benefitIndexItemId
          network
          determinant
          benefitIndexActionIds
        }
        errors {
          field
          message
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {"input": input_data}
    }
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    r = requests.post(url, json=payload, headers=headers, verify=False, timeout=30)
    if r.status_code >= 500 or r.status_code == 429:
        r.raise_for_status()
    return r.json()


def bulk_create_benefit_list_graphql(token: str, customer: str, inputs: list) -> dict:
    """
    GraphQL mutation: bulkCreateBenefitList — creates multiple Benefit List entries in HealthAxis.
    Each entry in inputs follows CreateBenefitListInput:
      benefitPlanId (str planCode), year (int), determinantId (str),
      benefitType (Optional[str]), description (Optional[str]), addBy (int).
    """
    url = _urls_for(customer)['graphsvc']
    query = """
    mutation BulkCreateBenefitList($inputs: [CreateBenefitListInput!]!) {
      bulkCreateBenefitList(inputs: $inputs) {
        totalCount
        successCount
        failedCount
        results {
          index
          success
          message
          errorCode
          errors {
            field
            message
          }
        }
      }
    }
    """
    payload = {
        "query": query,
        "variables": {"inputs": inputs}
    }
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    r = requests.post(url, json=payload, headers=headers, verify=False, timeout=30)
    if r.status_code >= 500 or r.status_code == 429:
        r.raise_for_status()
    return r.json()


update_contract_exception = update_contract_exception_graphql
