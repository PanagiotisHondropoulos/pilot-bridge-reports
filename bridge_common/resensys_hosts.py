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
SHARED: edited in 75 Software/bridge_common and copied into Pilot, TER and
the GUI by bridge_common/sync_common.py. Do not edit a project copy. The
report generators use the env-overridable names (API_ROOT, PORTAL_*,
BRIDGES_API_URL); the GUI also uses the fixed defaults it seeds
credentials.json with (DEFAULT_*, the gateway and dashboard URLs) and
server_env(), which hands its configured server to every generator.

The API key is issued from the web portal under Tools -> Admin Console ->
API Keys, and belongs in credentials.json or secrets/.env -- never here.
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
# The second server, «New server» in the GUI's Settings ▸ Server: Resensys's
# read-only staging API, same routes under /api/v3, its own key.
NEW_API_ROOT_DEFAULT = "https://greece-api.resensys.cloud/staging/api/v3"
# Which server a STANDALONE run uses (29/10/2026). Run from the GUI nothing
# here applies: the GUI exports the chosen server's root and key as
# RESENSYS_API_ROOT / API_KEY (server_env below). On its own, a script picks
# the new server with RESENSYS_API_SERVER=new, optionally
# RESENSYS_API_ROOT_NEW, and API_KEY_NEW, which becomes the API_KEY every
# caller reads.
def _gui_credentials() -> dict:
    """The Smart Bridges GUI's credentials.json, for a standalone run to
    find the New server's root and key in: $RESENSYS_CREDENTIALS, else a
    GUI_Smart_Bridges/credentials.json beside some parent folder of this
    file, else the GUI's per-user folder. {} when there is none."""
    import json
    from pathlib import Path
    here = Path(__file__).resolve()
    candidates = []
    if os.getenv("RESENSYS_CREDENTIALS"):
        candidates.append(Path(os.environ["RESENSYS_CREDENTIALS"]))
    candidates += [p / "GUI_Smart_Bridges" / "credentials.json" for p in here.parents]
    candidates += [p / "credentials.json" for p in here.parents if p.name == "GUI_Smart_Bridges"]
    if sys.platform == "darwin":
        candidates.append(Path.home() / "Library/Application Support/SmartBridges/credentials.json")
    elif sys.platform.startswith("win"):
        candidates.append(Path(os.environ.get("APPDATA", Path.home())) / "SmartBridges/credentials.json")
    for path in candidates:
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if isinstance(data, dict):
            return data
    return {}


# The New server is the default (30/10/2026); RESENSYS_API_SERVER=old keeps
# the old server. The GUI always exports RESENSYS_API_SERVER, so a report it
# launches follows its Settings choice whatever the default.
API_SERVER = (os.getenv("RESENSYS_API_SERVER") or "new").strip().lower()
if API_SERVER == "new":
    _gui = _gui_credentials()
    # A base URL (…/staging, as Edit Credentials stores it) or a full root
    # (…/staging/api/v3): the v3 routes are under /api/v3 either way.
    _root = ((os.getenv("RESENSYS_API_ROOT_NEW") or "").strip()
             or str(_gui.get("API_ROOT_NEW") or "").strip()).rstrip("/")
    API_ROOT = (_root if _root.endswith("/api/v3") else _root + "/api/v3") if _root else NEW_API_ROOT_DEFAULT
    _new_key = (os.getenv("API_KEY_NEW") or "").strip() or str(_gui.get("API_KEY_NEW") or "").strip()
    if _new_key:
        os.environ["API_KEY"] = _new_key
        os.environ["RESENSYS_API_ROOT"] = API_ROOT
        os.environ["RESENSYS_API_V3_URL"] = API_ROOT
        _header = str(_gui.get("API_KEY_HEADER_NEW") or "").strip()
        if _header and not os.environ.get("RESENSYS_API_KEY_HEADER"):
            os.environ["RESENSYS_API_KEY_HEADER"] = _header
    else:
        # No key for it anywhere: say so and stay on the old server rather
        # than send the old key to the staging API, which refuses it.
        print("[resensys_hosts] The New server server is the default, but no key for it "
              "was found (API_KEY_NEW, or API_KEY_NEW in the GUI's credentials.json); "
              "using the old server.", file=sys.stderr)
        API_SERVER = "old"
# The portal login (raw water-level charts, acceleration events) and the
# MySQL login (data consumption), for a STANDALONE run: from the GUI's
# credentials.json, like the New server's key above, when the environment
# does not have them. The GUI exports its own, and nothing already set is
# overridden. Before 08/12/2026 a command-line Pilot run had no water-level
# charts while the same report from the app had them.
_LOGIN_KEYS = (("RESENSYS_USERNAME", "USERNAME"), ("RESENSYS_PASSWORD", "PASSWORD"),
               ("SQL_USERNAME", "SQL_USERNAME"), ("SQL_PASSWORD", "SQL_PASSWORD"),
               ("SQL_HOST", "SQL_HOST"), ("SQL_PORT", "SQL_PORT"))
if not all(os.getenv(env_name) for env_name, _ in _LOGIN_KEYS):
    _gui_logins = _gui_credentials()
    for _env_name, _cred_key in _LOGIN_KEYS:
        _value = str(_gui_logins.get(_cred_key) or "").strip()
        if _value and not os.getenv(_env_name):
            os.environ[_env_name] = _value
    del _gui_logins
if API_SERVER != "new":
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


# ---------------------------------------------------------------------------
# Fixed defaults for the GUI (credentials.json is seeded from these, and a
# credentials dict lacking a key falls back to them). Not env-overridable:
# the GUI's live values are in credentials.json.
# ---------------------------------------------------------------------------
SERVER_IP = "134.149.35.202"

DEFAULT_RESENSYS_HOST = "greece.resensys.cloud"

# The regional API for this deployment, and the host this account is
# meant to use long-term.
REGIONAL_API_ROOT = "https://greece-api.resensys.cloud/api/v3"

# This deployment's own API is what we target, and the ONLY server any of
# this code talks to. By instruction: "in all report files, always use
# the greek server ... do not switch to the other server when problems
# occur."
#
# It is not reliably healthy -- greece-api's /data_acquire has returned a
# server-side "UnboundLocalError: cannot access local variable 'conn'"
# HTTP 500 (reproducing 2026-09-09 for every device and DF tried). The
# answer to that is to report the failure and take it up with Resensys,
# NOT to read the data from somewhere else: a block served by another
# deployment produces a report built on the wrong server's data with
# nothing in the document saying so, and it hides exactly the outages
# that need chasing.
#
# credentials.json's API_ROOT is the live value; this constant seeds a
# fresh install and is the fallback for a credentials dict lacking the key.
DEFAULT_API_ROOT = REGIONAL_API_ROOT

# The other host that answers the same v3 API. Recorded for reference
# only -- it is NOT wired in as a fallback, and must not be. resensys_v3's
# ALT_API_ROOTS is left empty by every caller (_configure_shared_fetch in
# main.py here, and resensys_v3's own auto-configure in the report
# projects), which is what makes this single-host behaviour.
GENERIC_API_ROOT = "https://api.resensys.cloud/api/v3"

# Reassigns a device's SID. Recorded for completeness -- nothing in this
# app calls it, and it mutates server-side configuration, so it should be
# driven deliberately rather than wired into a pipeline. Kept on the
# REGIONAL root: it's an admin action against this deployment's own
# server, unrelated to which host currently serves data_acquire.
CHANGE_SID_URL = f"{REGIONAL_API_ROOT}/change_sid"

# Additional services on the same host. No fetch path uses them yet, but
# they are seeded into credentials.json and shown in Settings ▸ Edit
# Credentials… so the whole deployment is visible and editable in one
# place instead of living only in this file's docstring.
API_GATEWAY_URL = f"http://{DEFAULT_RESENSYS_HOST}:5002"
API_GATEWAY_URL_BY_IP = f"http://{SERVER_IP}:5002"
ALGORITHMS_DASHBOARD_URL = f"http://{DEFAULT_RESENSYS_HOST}:8501"
WEB_PORTAL_URL = f"https://{DEFAULT_RESENSYS_HOST}"
SSH_PORT = "22"


def server_env(creds: dict | None = None) -> dict[str, str]:
    """The server settings every report generator should run with, as
    environment variables.

    Run from the GUI, all three report kinds must talk to the SAME server
    as the GUI itself -- the deployment is configured in one place
    (Settings ▸ Edit Credentials…, stored in credentials.json) and a
    report that quietly used a different host than the app that launched
    it would be indefensible. Each report adapter applies this to the
    environment before importing its generator, so the setting reaches
    all of them without four copies of the resolution logic.

    The projects disagree about the NAMES, which is why each value is
    exported twice:

        v3 API root   RESENSYS_API_V3_URL   (Bimonthly/TQR)
                      RESENSYS_API_ROOT     (Pilot, TER)
        portal host   RESENSYS_HOST         (Bimonthly/TQR)
                      RESENSYS_PORTAL_HOST  (Pilot, TER)
        bridges API   BRIDGES_API_HOST      (all)

    Values come from the GUI's credentials, falling back to this module's
    Greek defaults, so a blank or missing key cannot silently send a
    report somewhere else. Nothing here can select a non-Greek host by
    itself: that would take someone editing credentials.json, and the
    generators' own resensys_hosts prints a warning when an override
    leaves the Greek deployment.
    """
    creds = creds or {}
    api_root = (creds.get("API_ROOT") or "").strip() or DEFAULT_API_ROOT
    portal = (creds.get("RESENSYS_HOST") or "").strip() or DEFAULT_RESENSYS_HOST
    bridges = (creds.get("BRIDGES_API_HOST") or "").strip()
    env = {
        "RESENSYS_API_V3_URL": api_root,
        "RESENSYS_API_ROOT": api_root,
        "RESENSYS_HOST": portal,
        "RESENSYS_PORTAL_HOST": portal,
    }
    if bridges:
        env["BRIDGES_API_HOST"] = bridges
    # The header the key goes in (resensys_v3.API_KEY_HEADER). Set by the
    # GUI's effective_credentials for the server chosen in Settings.
    header = (creds.get("API_KEY_HEADER") or "").strip()
    if header:
        env["RESENSYS_API_KEY_HEADER"] = header
    # Which server, stated explicitly, so a generator's own default never
    # overrides the GUI's choice; for the New server also the variables a
    # standalone run would use, so the hosts module above resolves to the
    # same root and key the GUI is using.
    # The MySQL login (Edit Credentials ▸ MySQL…), under both names the
    # generators read: Pilot's data-consumption table uses SQL_*, the
    # Monthly generator DATABASE_USER / DATABASE_PASSWORD. They used to stop
    # at the GUI's own Raw Endpoints window (30/10/2026). A blank field is
    # not exported, so a generator's own secrets/.env still applies.
    for _key, _names in (("SQL_HOST", ("SQL_HOST",)), ("SQL_PORT", ("SQL_PORT",)),
                         ("SQL_DB", ("SQL_DB",)),
                         ("SQL_USERNAME", ("SQL_USERNAME", "DATABASE_USER")),
                         ("SQL_PASSWORD", ("SQL_PASSWORD", "DATABASE_PASSWORD"))):
        _value = str(creds.get(_key) or "").strip()
        if _value:
            for _name in _names:
                env[_name] = _value
    server = str(creds.get("API_SERVER") or "").strip().lower()
    if server in ("new", "old"):
        env["RESENSYS_API_SERVER"] = server
        if server == "new":
            env["RESENSYS_API_ROOT_NEW"] = api_root
            key = (creds.get("API_KEY") or "").strip()
            if key:
                env["API_KEY_NEW"] = key
    return env
