import json
import logging
from pathlib import Path
import time

import requests
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.serialization import pkcs12
from msal import ConfidentialClientApplication

from modules.config import WorkloadAppConfig
from modules.powershell_runner import run_powershell

_logger = logging.getLogger(__name__)


class GraphClient:
    def __init__(self, config: WorkloadAppConfig):
        if (
            not config.client_secret
            and not config.certificate_path
            and not config.certificate_thumbprint
        ):
            raise ValueError(
                "GraphClient requires a client secret, certificate file, or certificate "
                "thumbprint for app-only auth."
            )

        self.config = config
        self.base_url = config.graph_base_url.rstrip("/")
        self._access_token: str | None = None

    def acquire_token(self) -> str:
        if self._access_token:
            return self._access_token

        if self.config.client_secret:
            self._access_token = self._acquire_token_with_client_secret()
            return self._access_token

        if self.config.certificate_path:
            self._access_token = self._acquire_token_with_certificate_file()
            return self._access_token

        self._access_token = self._acquire_token_with_certificate_thumbprint()
        return self._access_token

    def _acquire_token_with_client_secret(self) -> str:
        authority = f"https://login.microsoftonline.com/{self.config.tenant_id}"
        app = ConfidentialClientApplication(
            client_id=self.config.client_id,
            authority=authority,
            client_credential=self.config.client_secret,
        )
        token_result = app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )

        if "access_token" not in token_result:
            raise RuntimeError("Microsoft Graph app authentication failed.")

        return token_result["access_token"]

    def _acquire_token_with_certificate_file(self) -> str:
        certificate_path = Path(self.config.certificate_path or "")
        if not certificate_path.is_file():
            raise FileNotFoundError(
                f"Certificate file does not exist: {certificate_path}"
            )

        password = (
            self.config.certificate_password.encode("utf-8")
            if self.config.certificate_password
            else None
        )
        private_key, certificate, _ = pkcs12.load_key_and_certificates(
            certificate_path.read_bytes(),
            password,
        )
        if private_key is None or certificate is None:
            raise ValueError("Certificate file does not contain a private key and certificate.")

        thumbprint = certificate.fingerprint(hashes.SHA1()).hex().upper()  # nosec B303
        expected_thumbprint = (
            (self.config.certificate_thumbprint or "").replace(" ", "").upper()
        )
        if expected_thumbprint and thumbprint != expected_thumbprint:
            raise ValueError(
                "Certificate file thumbprint does not match EXCHANGE_CERT_THUMBPRINT."
            )

        private_key_pem = private_key.private_bytes(
            encoding=serialization.Encoding.PEM,
            format=serialization.PrivateFormat.PKCS8,
            encryption_algorithm=serialization.NoEncryption(),
        ).decode("ascii")
        public_certificate = certificate.public_bytes(
            encoding=serialization.Encoding.PEM
        ).decode("ascii")
        authority = f"https://login.microsoftonline.com/{self.config.tenant_id}"
        app = ConfidentialClientApplication(
            client_id=self.config.client_id,
            authority=authority,
            client_credential={
                "private_key": private_key_pem,
                "thumbprint": thumbprint,
                "public_certificate": public_certificate,
            },
        )
        token_result = app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )
        if "access_token" not in token_result:
            error = token_result.get("error", "unknown_error")
            description = token_result.get(
                "error_description", "No description provided."
            )
            raise RuntimeError(
                f"Failed to acquire Graph token: {error} - {description}"
            )

        return token_result["access_token"]

    def _acquire_token_with_certificate_thumbprint(self) -> str:
        thumbprint = self.config.certificate_thumbprint

        if not thumbprint:
            raise ValueError(
                "Certificate-based Graph auth requires a certificate thumbprint."
            )

        script = f"""
$ErrorActionPreference = "Stop"
Import-Module Microsoft.PowerShell.Security

function ConvertTo-Base64Url([byte[]]$bytes) {{
    [Convert]::ToBase64String($bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}}

$thumbprint = '{thumbprint}'
$tenantId = '{self.config.tenant_id}'
$clientId = '{self.config.client_id}'
$scope = 'https://graph.microsoft.com/.default'
$tokenUri = "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token"

$cert = Get-ChildItem -Path Cert:\\CurrentUser\\My |
    Where-Object Thumbprint -eq $thumbprint |
    Select-Object -First 1

if (-not $cert) {{
    throw "Certificate with thumbprint $thumbprint was not found in Cert:\\CurrentUser\\My."
}}

if (-not $cert.HasPrivateKey) {{
    throw "Certificate with thumbprint $thumbprint does not have an accessible private key."
}}

$rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
if (-not $rsa) {{
    throw "Unable to access RSA private key for certificate $thumbprint."
}}

$now = [DateTimeOffset]::UtcNow
$headerJson = @{{ alg = 'RS256'; typ = 'JWT'; x5t = ConvertTo-Base64Url($cert.GetCertHash()) }} | ConvertTo-Json -Compress
$payloadJson = @{{
    aud = $tokenUri
    iss = $clientId
    sub = $clientId
    jti = [guid]::NewGuid().Guid
    nbf = [int][Math]::Floor($now.ToUnixTimeSeconds())
    exp = [int][Math]::Floor($now.AddMinutes(10).ToUnixTimeSeconds())
}} | ConvertTo-Json -Compress

$unsignedToken = "$(ConvertTo-Base64Url([System.Text.Encoding]::UTF8.GetBytes($headerJson))).$(ConvertTo-Base64Url([System.Text.Encoding]::UTF8.GetBytes($payloadJson)))"
$signatureBytes = $rsa.SignData(
    [System.Text.Encoding]::UTF8.GetBytes($unsignedToken),
    [System.Security.Cryptography.HashAlgorithmName]::SHA256,
    [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
)
$clientAssertion = "$unsignedToken.$(ConvertTo-Base64Url($signatureBytes))"

$response = Invoke-RestMethod -Method Post -Uri $tokenUri -ContentType 'application/x-www-form-urlencoded' -Body @{{
    client_id = $clientId
    scope = $scope
    grant_type = 'client_credentials'
    client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
    client_assertion = $clientAssertion
}}

$response | ConvertTo-Json -Compress
"""
        result = run_powershell(
            script,
            timeout=120,
            use_windows_powershell=True,
        )

        if result.returncode != 0:
            raise RuntimeError(
                "Failed to acquire certificate-based Graph token: "
                f"{result.stderr or result.stdout}"
            )

        payload = json.loads(result.stdout)
        access_token = payload.get("access_token")

        if not access_token:
            raise RuntimeError(f"Failed to acquire Graph token: {payload}")

        return access_token

    def headers(self) -> dict[str, str]:
        return {
            "Authorization": f"Bearer {self.acquire_token()}",
            "Content-Type": "application/json",
        }

    def request(self, method: str, path_or_url: str, **kwargs) -> requests.Response:
        method = method.upper()
        url = (
            path_or_url
            if path_or_url.startswith("https://")
            else f"{self.base_url}/{path_or_url.lstrip('/')}"
        )
        self._validate_role_management_write(method, url, kwargs.get("json"))
        max_retries = kwargs.pop("max_retries", 3)
        throttle_backoff = kwargs.pop("throttle_backoff", 0)
        timeout = kwargs.pop("timeout", 60)
        retryable_methods = {"GET", "HEAD", "OPTIONS"}

        last_response: requests.Response | None = None

        for attempt in range(max_retries + 1):
            try:
                last_response = requests.request(
                    method=method,
                    url=url,
                    headers=self.headers(),
                    timeout=timeout,
                    **kwargs,
                )
            except (
                requests.exceptions.ConnectionError,
                requests.exceptions.Timeout,
            ) as exc:
                if method not in retryable_methods or attempt >= max_retries:
                    raise
                backoff = min(2 ** (attempt + 1), 30)
                _logger.warning(
                    "Transport error (%s) on %s %s - retrying in %ds "
                    "(attempt %d/%d).",
                    type(exc).__name__, method, self._safe_url(url),
                    backoff, attempt + 1, max_retries,
                )
                time.sleep(backoff)
                continue

            # Retry on 429 Too Many Requests
            if (
                last_response.status_code == 429
                and method in retryable_methods
                and attempt < max_retries
            ):
                retry_after = max(
                    int(last_response.headers.get("Retry-After", 5)),
                    min(throttle_backoff * (2 ** attempt), 120),
                )
                _logger.warning(
                    "Rate limited (429) on %s %s — retrying in %ds "
                    "(attempt %d/%d).",
                    method, self._safe_url(url),
                    retry_after, attempt + 1, max_retries,
                )
                time.sleep(retry_after)
                continue

            # Retry on 5xx server errors
            if (
                last_response.status_code >= 500
                and method in retryable_methods
                and attempt < max_retries
            ):
                backoff = min(2 ** (attempt + 1), 30)
                _logger.warning(
                    "Server error (%d) on %s %s — retrying in %ds "
                    "(attempt %d/%d).",
                    last_response.status_code, method, self._safe_url(url),
                    backoff, attempt + 1, max_retries,
                )
                time.sleep(backoff)
                continue

            # Success or non-retryable error — stop
            break

        assert last_response is not None
        last_response.raise_for_status()
        return last_response

    @staticmethod
    def _validate_role_management_write(
        method: str, url: str, payload: dict | None
    ) -> None:
        """Fail closed on the PIM operation that destroys eligibility.

        Entra treats an ``adminUpdate`` submitted to the active-assignment
        schedule endpoint as a replacement operation. In this tenant it also
        removes the principal's permanent eligibility. Keep this check in the
        shared HTTP boundary so callers cannot bypass it by using ``request``
        instead of ``post``.
        """
        endpoint = "/rolemanagement/directory/roleassignmentschedulerequests"
        if (
            method == "POST"
            and endpoint in url.casefold()
            and isinstance(payload, dict)
            and str(payload.get("action", "")).casefold() == "adminupdate"
        ):
            raise ValueError(
                "Blocked unsafe Entra PIM action 'adminUpdate'. Create a new "
                "time-bound adminAssign after the current assignment expires; "
                "adminUpdate can remove permanent eligibility."
            )

    @staticmethod
    def _safe_url(url: str) -> str:
        """Return URL with query params truncated for safe logging."""
        if "?" in url:
            return url.split("?")[0] + "?..."
        return url

    def get(self, path_or_url: str, **kwargs) -> dict:
        return self.request("GET", path_or_url, **kwargs).json()

    def post(self, path_or_url: str, payload: dict, **kwargs) -> dict:
        response = self.request("POST", path_or_url, json=payload, **kwargs)
        return response.json() if response.content else {}

    def patch(self, path_or_url: str, payload: dict, **kwargs) -> None:
        self.request("PATCH", path_or_url, json=payload, **kwargs)

    def delete(self, path_or_url: str, **kwargs) -> None:
        self.request("DELETE", path_or_url, **kwargs)

    def paginate(self, path_or_url: str, **request_options) -> list[dict]:
        items: list[dict] = []
        url = path_or_url

        while url:
            data = self.get(url, **request_options)
            items.extend(data.get("value", []))
            url = data.get("@odata.nextLink")

        return items
