import os
from dataclasses import dataclass
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
INPUT_DIR = PROJECT_ROOT / "input"
LOG_DIR = PROJECT_ROOT / "logs"
REPORT_DIR = PROJECT_ROOT / "reports"
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


def load_environment() -> None:
    if os.environ.get("AGENT_SECRETS_ACTIVE") != "1":
        raise RuntimeError("Run credentialed commands through agent-secrets with the documented workload profile; plaintext .env loading is retired.")


def env_value(name: str, default: str | None = None) -> str | None:
    load_environment()
    return os.getenv(name, default)


def require_env(name: str) -> str:
    value = env_value(name)

    if not value:
        raise ValueError(f"Missing required environment variable: {name}")

    return value


def first_env(*names: str) -> str | None:
    for name in names:
        value = env_value(name)
        if value:
            return value

    return None


def require_first_env(*names: str) -> str:
    value = first_env(*names)

    if not value:
        joined_names = ", ".join(names)
        raise ValueError(f"Missing one of required environment variables: {joined_names}")

    return value


@dataclass(frozen=True)
class WorkloadAppConfig:
    tenant_id: str
    client_id: str
    client_secret: str | None = None
    certificate_thumbprint: str | None = None
    certificate_path: str | None = None
    certificate_password: str | None = None
    organization: str | None = None
    admin_url: str | None = None
    graph_base_url: str = GRAPH_BASE_URL


def identity_app_config() -> WorkloadAppConfig:
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_first_env("IDENTITY_CLIENT_ID", "CLIENT_ID"),
        client_secret=require_first_env("IDENTITY_CLIENT_SECRET", "CLIENT_SECRET"),
        graph_base_url=env_value("GRAPH_BASE_URL", GRAPH_BASE_URL) or GRAPH_BASE_URL,
    )


def sharepoint_app_config() -> WorkloadAppConfig:
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_first_env("SHAREPOINT_APP_ID", "CLIENT_ID"),
        client_secret=first_env("SHAREPOINT_CLIENT_SECRET", "CLIENT_SECRET"),
        certificate_thumbprint=first_env("SHAREPOINT_CERT_THUMBPRINT"),
        certificate_path=first_env("SHAREPOINT_CERT_PATH"),
        certificate_password=first_env("SHAREPOINT_CERT_PASSWORD"),
        admin_url=first_env("SHAREPOINT_ADMIN_URL"),
        graph_base_url=env_value("GRAPH_BASE_URL", GRAPH_BASE_URL) or GRAPH_BASE_URL,
    )


def sharepoint_admin_app_config() -> WorkloadAppConfig:
    certificate_thumbprint = first_env("SHAREPOINT_CERT_THUMBPRINT")
    certificate_path = first_env("SHAREPOINT_CERT_PATH")
    certificate_password = first_env("SHAREPOINT_CERT_PASSWORD")
    if not certificate_thumbprint and not certificate_path:
        raise ValueError(
            "SharePoint admin authentication requires SHAREPOINT_CERT_PATH "
            "or SHAREPOINT_CERT_THUMBPRINT."
        )
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_env("SHAREPOINT_APP_ID"),
        certificate_thumbprint=certificate_thumbprint,
        certificate_path=certificate_path,
        certificate_password=certificate_password,
        admin_url=require_env("SHAREPOINT_ADMIN_URL"),
    )


def exchange_app_config() -> WorkloadAppConfig:
    certificate_thumbprint = first_env("EXCHANGE_CERT_THUMBPRINT")
    certificate_path = first_env("EXCHANGE_CERT_PATH")
    certificate_password = first_env("EXCHANGE_CERT_PASSWORD")
    if not certificate_thumbprint and not certificate_path:
        raise ValueError(
            "Missing Exchange certificate configuration: set "
            "EXCHANGE_CERT_PATH or EXCHANGE_CERT_THUMBPRINT"
        )
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_env("EXCHANGE_APP_ID"),
        certificate_thumbprint=certificate_thumbprint,
        certificate_path=certificate_path,
        certificate_password=certificate_password,
        organization=require_env("EXCHANGE_ORGANIZATION"),
    )


def exchange_graph_app_config() -> WorkloadAppConfig:
    client_secret = first_env("EXCHANGE_CLIENT_SECRET")
    certificate_thumbprint = first_env("EXCHANGE_CERT_THUMBPRINT")
    certificate_path = first_env("EXCHANGE_CERT_PATH")
    if not client_secret and not certificate_thumbprint and not certificate_path:
        raise ValueError(
            "Missing Exchange Graph credential: set EXCHANGE_CLIENT_SECRET, "
            "EXCHANGE_CERT_PATH, or EXCHANGE_CERT_THUMBPRINT"
        )
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_env("EXCHANGE_APP_ID"),
        client_secret=client_secret,
        certificate_thumbprint=certificate_thumbprint,
        certificate_path=certificate_path,
        certificate_password=first_env("EXCHANGE_CERT_PASSWORD"),
        organization=require_env("EXCHANGE_ORGANIZATION"),
        graph_base_url=env_value("GRAPH_BASE_URL", GRAPH_BASE_URL) or GRAPH_BASE_URL,
    )


def teams_app_config() -> WorkloadAppConfig:
    path = first_env("TEAMS_CERT_PATH")
    thumbprint = first_env("TEAMS_CERT_THUMBPRINT")
    if not path and not thumbprint:
        raise ValueError("Teams requires TEAMS_CERT_PATH or TEAMS_CERT_THUMBPRINT.")
    return WorkloadAppConfig(
        tenant_id=require_env("TENANT_ID"),
        client_id=require_env("TEAMS_APP_ID"),
        certificate_path=path,
        certificate_password=first_env("TEAMS_CERT_PASSWORD"),
        certificate_thumbprint=thumbprint,
        graph_base_url=env_value("GRAPH_BASE_URL", GRAPH_BASE_URL) or GRAPH_BASE_URL,
    )


def teams_graph_app_config() -> WorkloadAppConfig:
    return teams_app_config()
