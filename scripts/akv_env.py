import json
import os
import subprocess
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path


VAULT_SCOPE = "https://vault.azure.net/.default"
VAULT_RESOURCE = "https://vault.azure.net"


def _post_form(url, data):
    encoded = urllib.parse.urlencode(data).encode("utf-8")
    request = urllib.request.Request(url, data=encoded, method="POST")
    request.add_header("Content-Type", "application/x-www-form-urlencoded")
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.loads(response.read().decode("utf-8"))


def _get_json(url, headers=None):
    request = urllib.request.Request(url, method="GET")
    for key, value in (headers or {}).items():
        request.add_header(key, value)
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.loads(response.read().decode("utf-8"))


def _token_from_service_principal():
    tenant_id = os.environ.get("AZURE_TENANT_ID")
    client_id = os.environ.get("AZURE_CLIENT_ID")
    client_secret = os.environ.get("AZURE_CLIENT_SECRET")
    if not (tenant_id and client_id and client_secret):
        return None
    token = _post_form(
        f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token",
        {
            "client_id": client_id,
            "client_secret": client_secret,
            "grant_type": "client_credentials",
            "scope": VAULT_SCOPE,
        },
    )
    return token["access_token"]


def _token_from_managed_identity():
    url = (
        "http://169.254.169.254/metadata/identity/oauth2/token"
        "?api-version=2018-02-01"
        f"&resource={urllib.parse.quote(VAULT_RESOURCE, safe='')}"
    )
    client_id = os.environ.get("AZURE_CLIENT_ID")
    if client_id:
        url += f"&client_id={urllib.parse.quote(client_id, safe='')}"
    try:
        token = _get_json(url, headers={"Metadata": "true"})
    except Exception:
        return None
    return token["access_token"]


def _token_from_azure_cli():
    try:
        result = subprocess.run(
            ["az", "account", "get-access-token", "--resource", VAULT_RESOURCE, "-o", "json"],
            check=True,
            capture_output=True,
            text=True,
            timeout=30,
        )
    except Exception:
        az_cmd = r"C:\Program Files (x86)\Microsoft SDKs\Azure\CLI2\wbin\az.cmd"
        if not Path(az_cmd).exists():
            return None
        try:
            result = subprocess.run(
                [az_cmd, "account", "get-access-token", "--resource", VAULT_RESOURCE, "-o", "json"],
                check=True,
                capture_output=True,
                text=True,
                timeout=30,
            )
        except Exception:
            return None
    return json.loads(result.stdout)["accessToken"]


def _get_access_token():
    token = _token_from_service_principal() or _token_from_managed_identity() or _token_from_azure_cli()
    if not token:
        raise RuntimeError(
            "Unable to authenticate to Azure Key Vault. Configure managed identity, "
            "AZURE_TENANT_ID/AZURE_CLIENT_ID/AZURE_CLIENT_SECRET, or temporary az login."
        )
    return token


def _get_secret(vault_name, secret_name, token):
    encoded_name = urllib.parse.quote(secret_name, safe="")
    url = f"https://{vault_name}.vault.azure.net/secrets/{encoded_name}?api-version=7.4"
    try:
        payload = _get_json(url, headers={"Authorization": f"Bearer {token}"})
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Failed to read Key Vault secret {secret_name}: {exc.code} {detail}") from exc
    return payload["value"]


def load_keyvault_env(repo_root=None, vault_name=None, map_path=None):
    repo = Path(repo_root or Path(__file__).resolve().parents[1])
    secret_map_path = Path(map_path or repo / ".migration" / "keyvault-secrets.json")
    if not secret_map_path.exists():
        raise FileNotFoundError(f"Secret map not found: {secret_map_path}")

    vault = vault_name or os.environ.get("AZURE_KEY_VAULT_NAME") or "ingest-prod"
    secret_map = json.loads(secret_map_path.read_text())
    token = _get_access_token()

    for env_name, secret_name in secret_map.items():
        os.environ[env_name] = _get_secret(vault, secret_name, token)

    os.environ["AKV_SECRETS_LOADED_AT"] = str(int(time.time()))
    return sorted(secret_map)
