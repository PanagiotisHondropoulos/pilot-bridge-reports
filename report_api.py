"""Explicit Resensys destination and credential selection, without changing secrets."""
from dataclasses import dataclass, field
import hashlib
import os
from pathlib import Path
from urllib.parse import urlsplit

LIVE_ROOT = 'https://greece-api.resensys.cloud/api/v3'
STAGING_ROOT = 'https://greece-api.resensys.cloud/staging/api/v3'


def normalize_server(value):
    aliases = {'new': 'staging', 'staging': 'staging', 'old': 'live', 'live': 'live'}
    try:
        return aliases[str(value).strip().lower()]
    except KeyError:
        raise ValueError('API server must be staging/new or live/old') from None


@dataclass(frozen=True)
class ApiProfile:
    server: str
    root: str
    key: str = field(repr=False)
    header: str = 'X-API-Key'

    def require_key(self):
        if not self.key:
            name = 'API_KEY_NEW' if self.server == 'staging' else 'API_KEY'
            raise ValueError(f'{name} is required for the selected {self.server} API; no fallback is performed')
        return self.key


def resolve_api(environment=None, stored=None, default='live', *, allow_custom_header=False):
    env = os.environ if environment is None else environment
    saved = stored or {}
    explicit = str(env.get('RESENSYS_API_SERVER') or '').strip()
    url = str(env.get('RESENSYS_API_V3_URL') or '').strip().rstrip('/')
    if explicit:
        choice = explicit
    elif url:
        choice = 'staging' if '/staging' in url else 'live'
    else:
        choice = default
    server = normalize_server(choice)
    if server == 'staging':
        root = str(env.get('RESENSYS_API_ROOT_NEW') or saved.get('API_ROOT_NEW') or
                   (url if '/staging' in url else '') or STAGING_ROOT).rstrip('/')
        key = str(env.get('API_KEY_NEW') or env.get('RESENSYS_API_KEY_NEW') or saved.get('API_KEY_NEW') or '').strip()
    else:
        saved_root = str(saved.get('API_ROOT') or '').strip()
        root = str((url if '/staging' not in url else '') or
                   (saved_root if '/staging' not in saved_root else '') or LIVE_ROOT).rstrip('/')
        key = str(env.get('API_KEY') or env.get('RESENSYS_API_KEY') or saved.get('API_KEY') or '').strip()
    if not root.endswith('/api/v3'):
        root += '/api/v3'
    parts = urlsplit(root)
    if parts.scheme != 'https' or not parts.netloc or parts.username or parts.password or parts.query or parts.fragment:
        raise ValueError('API root must be an HTTPS URL without credentials, query or fragment')
    header = str(env.get('RESENSYS_API_KEY_HEADER') or saved.get('API_KEY_HEADER_NEW') or 'X-API-Key')
    if header != 'X-API-Key' and not allow_custom_header:
        raise ValueError('Configured authentication header must be X-API-Key; existing setting was preserved')
    return ApiProfile(server, root, key, header)


def api_cache_directory(base, api_root):
    identity = hashlib.sha256(api_root.rstrip('/').encode()).hexdigest()[:16]
    return Path(base) / ('api-' + identity)
