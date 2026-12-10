"""
HealthAxis API & Environment Configuration for Benefit Configuration Blocks.
Exposes base URLs, GraphQL endpoints, IdentityServer token endpoints, and client credentials.
"""

import os
from dotenv import load_dotenv

# Search and load .env from current directory, parent directories, or workspace root
_curr = os.path.dirname(os.path.abspath(__file__))
for _d in [_curr, os.path.dirname(_curr), os.path.dirname(os.path.dirname(_curr)), r"v:\benefit_config_pipeline"]:
    _ef = os.path.join(_d, ".env")
    if os.path.exists(_ef):
        load_dotenv(_ef, override=False)

# ── HealthAxis Environment Endpoints ─────────────────────────────────────────

ENVIRONMENTS = {
    "pphp": {
        "base_url": os.getenv("PPHP_BASE_URL", "https://pphp-core.test.healthaxis.net"),
        "graphql_url": os.getenv("PPHP_GRAPHQL_URL", "https://pphpgraphsvc.test.healthaxis.net/graphql/"),
        "client_id": os.getenv("PPHP_CLIENT_ID", ""),
        "client_secret": os.getenv("PPHP_CLIENT_SECRET", ""),
    },
    "qchp": {
        "base_url": os.getenv("QCHP_BASE_URL", "https://qc-hpcore.test.healthaxis.net"),
        "graphql_url": os.getenv("QCHP_GRAPHQL_URL", "https://qchpgraphsvc.test.healthaxis.net/graphql/"),
        "client_id": os.getenv("QCHP_CLIENT_ID", ""),
        "client_secret": os.getenv("QCHP_CLIENT_SECRET", ""),
    },
    "sap": {
        "base_url": os.getenv("SAP_BASE_URL", "https://sapcore.test.healthaxis.net"),
        "graphql_url": os.getenv("SAP_GRAPHQL_URL", "https://sapgraphsvc.test.healthaxis.net/graphql/"),
        "client_id": os.getenv("SAP_CLIENT_ID", ""),
        "client_secret": os.getenv("SAP_CLIENT_SECRET", ""),
    }
}

DEFAULT_ENV = os.getenv("HA_DEFAULT_CLIENT", "pphp").lower()
API_TIMEOUT = int(os.getenv("HA_API_TIMEOUT", "30"))
OAUTH_SCOPE = os.getenv("HA_OAUTH_SCOPE", "Provider Member Claim Common Authorization")

# SSL Verification Setting: 'true', 'false', or path to CA bundle
_ssl_env = os.getenv("HEALTHAXIS_VERIFY_SSL", "true").strip().lower()
if _ssl_env in ("false", "0", "no"):
    VERIFY_SSL = False
elif _ssl_env in ("true", "1", "yes"):
    VERIFY_SSL = True
else:
    VERIFY_SSL = os.getenv("HEALTHAXIS_VERIFY_SSL")
