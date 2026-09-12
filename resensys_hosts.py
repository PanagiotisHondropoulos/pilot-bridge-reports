"""
resensys_hosts.py
=================
The single place Resensys / Bridges-API host names live.

Before this module existed the same three hosts were hardcoded across 27
separate string literals in 10 files, so changing one (e.g. moving the v3
API from api.resensys.cloud to greece-api.resensys.cloud) meant editing
every copy and hoping none was missed. Import from here instead of
writing a host literal anywhere else.

THE GREEK DEPLOYMENT, AND ONLY IT
---------------------------------
Everything here points at the Greek server, on 134.149.35.202:

    Web portal      https://greece.resensys.cloud
    v3 REST API     https://greece-api.resensys.cloud/api/v3
    Change SID      https://greece-api.resensys.cloud/api/v3/change_sid
    API gateway     http://greece.resensys.cloud:5002
    Algorithms dash http://greece.resensys.cloud:8501
    SSH / SFTP      port 22

By instruction: "in all report files, always use the greek server ... do
not switch to the other server when problems occur." When the Greek
server is failing, the report must fail and say so. It must not quietly
read the same measurements from another deployment: that produces a
document built on a different server's data with nothing recording the
fact, and it hides the outage that needs taking up with Resensys.

Each value can still be overridden from the environment (secrets/.env is
already loaded by the modules that read these), because a host can
legitimately move:

    RESENSYS_API_ROOT=https://greece-api.resensys.cloud/api/v3
    RESENSYS_PORTAL_HOST=greece.resensys.cloud
    BRIDGES_API_HOST=lms4.globiled.com

That override is for a MOVE, not for a failover. An override aimed
somewhere other than greece*.resensys.cloud prints a warning on import
(see _warn_if_not_greek), so the switch cannot happen silently -- which
is the failure mode the instruction above is about.
"""
from __future__ import annotations

import os
import sys

#: Hosts that count as the Greek deployment. Matched as a suffix so both
#: greece.resensys.cloud and greece-api.resensys.cloud qualify.
_GREEK_HOSTS = ("greece.resensys.cloud", "greece-api.resensys.cloud")


def _warn_if_not_greek(value: str, env_var: str) -> str:
    """Pass `value` through, complaining loudly if it left the Greek server.

    Only fires when the value came from the environment, so the built-in
    defaults never warn. Deliberately a warning rather than a hard error:
    a host really can move, and refusing to start would be the wrong
    answer to a legitimate rename. What must not happen is a switch
    nobody notices.
    """
    if not value:
        return value
    host = value.split("//")[-1].split("/")[0].split(":")[0].lower()
    if not any(host == g or host.endswith("." + g) for g in _GREEK_HOSTS):
        print(f"  ! {env_var} points at {host!r}, which is NOT the Greek "
              f"deployment. Reports are supposed to use the Greek server "
              f"only; unset {env_var} unless this host really has moved.",
              file=sys.stderr)
    return value


# v3 REST API (X-API-Key auth) -- the *_status endpoints and data_acquire.
_DEFAULT_API_ROOT = "https://greece-api.resensys.cloud/api/v3"
API_ROOT = os.getenv("RESENSYS_API_ROOT") or _DEFAULT_API_ROOT
if API_ROOT != _DEFAULT_API_ROOT:
    _warn_if_not_greek(API_ROOT, "RESENSYS_API_ROOT")

# Legacy web portal (session-cookie auth) -- /login, /ajax/plot_if_active/, ...
_DEFAULT_PORTAL_HOST = "greece.resensys.cloud"
PORTAL_HOST = os.getenv("RESENSYS_PORTAL_HOST") or _DEFAULT_PORTAL_HOST
if PORTAL_HOST != _DEFAULT_PORTAL_HOST:
    _warn_if_not_greek(PORTAL_HOST, "RESENSYS_PORTAL_HOST")
PORTAL_BASE = f"https://{PORTAL_HOST}"
PORTAL_LOGIN_URL = f"{PORTAL_BASE}/login"
PORTAL_PLOT_URL = f"{PORTAL_BASE}/ajax/plot_if_active/"
PORTAL_SITENAME_URL = f"{PORTAL_BASE}/ajax/getSiteName/"
PORTAL_REGISTRATION_URL = f"{PORTAL_BASE}/api/v2/registration2"

# Globiled bridge metadata aggregator -- a separate system from Resensys,
# needs no authentication at all.
BRIDGES_API_HOST = os.getenv("BRIDGES_API_HOST", "lms4.globiled.com")
BRIDGES_API_URL = f"https://{BRIDGES_API_HOST}/Bridges_api/bridges_api_new.php"


def portal_graph_referer(site_id: str) -> str:
    """The Referer header plot_if_active/getSiteName expect, which embeds
    the site id being graphed."""
    return f"{PORTAL_BASE}/graph/{site_id}/"
