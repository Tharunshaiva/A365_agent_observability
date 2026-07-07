"""
config.py - Configuration loader for the Fact Teller A365 Agent

Loads environment variables from the local .env file.
Exposes A365 Blueprint credentials and Azure OpenAI settings.
"""

import os
from dotenv import load_dotenv

# Load local environment variables from .env file
load_dotenv()


class DefaultConfig:
    """
    Configuration values for the Fact Teller A365 agent.
    """

    # === Server Settings ===
    PORT = int(os.environ.get("PORT", 8080))

    # === Azure AD / A365 Blueprint Settings ===
    APP_ID = os.environ.get("MicrosoftAppId", "")
    APP_PASSWORD = os.environ.get("MicrosoftAppPassword", "")
    APP_TENANT_ID = os.environ.get("MicrosoftAppTenantId", "")
    APP_TYPE = os.environ.get("MicrosoftAppType", "SingleTenant")

    # === Azure OpenAI Settings ===
    AZURE_OPENAI_ENDPOINT = os.environ.get("AZURE_OPENAI_ENDPOINT", "")
    AZURE_OPENAI_API_KEY = os.environ.get("AZURE_OPENAI_API_KEY", "")
    AZURE_OPENAI_DEPLOYMENT_NAME = os.environ.get("AZURE_OPENAI_DEPLOYMENT_NAME", "gpt-4o")
    AZURE_OPENAI_API_VERSION = os.environ.get("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")

    # === Observability Settings ===
    ENABLE_A365_OBSERVABILITY = os.environ.get(
        "ENABLE_A365_OBSERVABILITY_EXPORTER", "false"
    ).lower() == "true"

    SERVICE_NAME = os.environ.get("SERVICE_NAME", "fact-teller-a365-agent")
    SERVICE_NAMESPACE = os.environ.get("SERVICE_NAMESPACE", "acuvate.factteller")
