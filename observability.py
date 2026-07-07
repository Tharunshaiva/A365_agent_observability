"""
observability.py - Agent 365 Observability Setup (Microsoft OpenTelemetry Distro)

Uses the official `microsoft-opentelemetry` unified distro to configure
traces export to the A365 Admin Portal. Implements the two-step S2S
(service-to-service) agentic identity chain for token acquisition.
"""

import os
import logging
import msal
from config import DefaultConfig

logger = logging.getLogger(__name__)

# ============================================================
# S2S Token Cache & Resolver (Two-Step Agentic Identity Chain)
# ============================================================

# S2S client_credentials flow REQUIRES /.default suffix on the resource URI.
OBSERVABILITY_S2S_SCOPE = "api://9b975845-388f-4429-889e-eab1ef63949c/.default"

# In-memory token cache keyed by "agent_instance_id:tenant_id" -> (token, cached_at)
_token_cache: dict[str, tuple[str, float]] = {}


def is_token_expired(agent_id: str, tenant_id: str) -> bool:
    """
    Check if the cached token for the given agent and tenant is expired or near expiration.
    Returns True if no token exists or if it has been in cache for more than 50 minutes.
    """
    import time
    cache_key = f"{agent_id}:{tenant_id}"
    cache_entry = _token_cache.get(cache_key)
    if not cache_entry:
        return True
    _, cached_at = cache_entry
    # Entra ID access tokens expire in 60 minutes.
    # Cache TTL of 50 minutes (3000 seconds) prevents using an expired token.
    return (time.time() - cached_at) >= 3000


def token_resolver(agent_id: str, tenant_id: str) -> str | None:
    """
    Synchronous token resolver called by the A365 exporter's BatchSpanProcessor.
    Returns a cached token string, or None if not yet cached or expired.
    """
    cache_key = f"{agent_id}:{tenant_id}"
    cache_entry = _token_cache.get(cache_key)
    
    if not cache_entry:
        logger.warning(
            f"[Observability] token_resolver called but no cached token found "
            f"for agent={agent_id}, tenant={tenant_id}"
        )
        return None

    token, cached_at = cache_entry
    import time
    if (time.time() - cached_at) >= 3600:  # Hard expiry of 60 minutes
        logger.warning(
            f"[Observability] token_resolver found hard-expired token in cache "
            f"for agent={agent_id[:8]}... tenant={tenant_id[:8]}..."
        )
        return None

    logger.info(
        f"[Observability] token_resolver successfully resolved cached token "
        f"for agent={agent_id[:8]}... tenant={tenant_id[:8]}..."
    )
    return token


def cache_s2s_token_step2(
    agent_instance_id: str,
    tenant_id: str,
    app_token: str,
) -> str | None:
    """
    Step 2 of the agentic identity chain:
    Exchange the agentic application token (from Step 1 via SDK) for an
    observability-scoped token using the agent_instance_id as client_id
    and the app_token as client_assertion.

    Step 1 (getting the agentic app token) is done by the SDK's
    MsalAuth.get_agentic_application_token() — called from bot.py.
    """
    import time
    cache_key = f"{agent_instance_id}:{tenant_id}"

    # Return cached token if still valid (checked by is_token_expired)
    if not is_token_expired(agent_instance_id, tenant_id):
        cache_entry = _token_cache.get(cache_key)
        if cache_entry:
            return cache_entry[0]

    authority = f"https://login.microsoftonline.com/{tenant_id}"

    try:
        # Use the agentic app token as a client_assertion
        cca = msal.ConfidentialClientApplication(
            client_id=agent_instance_id,
            client_credential={"client_assertion": app_token},
            authority=authority,
        )
        result = cca.acquire_token_for_client(scopes=[OBSERVABILITY_S2S_SCOPE])

        if "access_token" in result:
            token = result["access_token"]
            _token_cache[cache_key] = (token, time.time())
            logger.info(
                f"[Observability] S2S observability token cached "
                f"for agent_instance={agent_instance_id[:12]}..."
            )
            return token
        else:
            logger.warning(
                f"[Observability] Step 2 (token exchange) failed: "
                f"{result.get('error_description', result)}"
            )
            return None

    except Exception as e:
        logger.error(f"[Observability] Step 2 token exchange error: {e}")
        return None


# ============================================================
# Distro Setup
# ============================================================

def setup_observability(config: DefaultConfig):
    """
    Initialize observability using the Microsoft OpenTelemetry Distro.
    """
    # Try 1: Microsoft OpenTelemetry Distro (unified package)
    try:
        from microsoft.opentelemetry import use_microsoft_opentelemetry

        use_microsoft_opentelemetry(
            enable_a365=True,
            a365_token_resolver=token_resolver,
            a365_use_s2s_endpoint=True,
            a365_enable_observability_exporter=True,
            service_name=config.SERVICE_NAME,
        )

        logger.info("[OK] Microsoft OpenTelemetry Distro configured (A365 exporter enabled)")
        return

    except ImportError:
        logger.info(
            "[INFO] microsoft-opentelemetry not installed. "
            "Trying standard OpenTelemetry..."
        )
    except Exception as e:
        logger.warning(f"[WARN] Microsoft OpenTelemetry Distro setup failed: {e}. Falling back...")

    # Try 2: Standard OpenTelemetry (console-only fallback)
    try:
        from opentelemetry import trace
        from opentelemetry.sdk.trace import TracerProvider
        from opentelemetry.sdk.trace.export import (
            ConsoleSpanExporter,
            SimpleSpanProcessor,
        )
        from opentelemetry.sdk.resources import Resource

        resource = Resource.create({
            "service.name": config.SERVICE_NAME,
            "service.namespace": config.SERVICE_NAMESPACE,
            "service.version": "1.0.0",
        })

        provider = TracerProvider(resource=resource)
        provider.add_span_processor(
            SimpleSpanProcessor(ConsoleSpanExporter())
        )
        trace.set_tracer_provider(provider)

        logger.info("[OK] Standard OpenTelemetry configured (console exporter)")
        return

    except ImportError:
        logger.info(
            "[INFO] OpenTelemetry not installed. Using basic logging for observability."
        )
    except Exception as e:
        logger.warning(f"[WARN] OpenTelemetry setup failed: {e}")

    logger.info("[NOTE] Using basic Python logging for observability")
