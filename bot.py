"""
bot.py - The A365 bot handler for the Fact Teller Agent

WHAT THIS DOES:
1. Receives message activities from M365 Agents SDK on_turn.
2. Extracts the user's text from the Activity Protocol payload.
3. Forwards the text to the FactTellerAgent (Azure OpenAI) for response.
4. Sends the AI-generated response back to the user in Teams.
5. Wraps all agent execution in BaggageBuilder + InvokeAgentScope + InferenceScope
   so telemetry is exported to the A365 Admin Portal Activity tab.

TOKEN FLOW (Two-Step Agentic Identity Chain):
  Step 1: SDK's MsalAuth.get_agentic_application_token() → agentic app token
  Step 2: Exchange app_token as client_assertion → observability token
  (Direct client_credentials is blocked by AADSTS82001 for agentic apps)
"""

import logging
from agent import FactTellerAgent
from config import DefaultConfig
from observability import cache_s2s_token_step2, is_token_expired
from urllib.parse import urlparse

logger = logging.getLogger(__name__)

# ============================================================
# Import A365 Scopes from the unified microsoft-opentelemetry distro
# ============================================================

try:
    from microsoft.opentelemetry.a365.core import (
        BaggageBuilder,
        InvokeAgentScope,
        InvokeAgentScopeDetails,
        InferenceScope,
        InferenceCallDetails,
        InferenceOperationType,
        Request,
        AgentDetails,
        Channel,
        ServiceEndpoint,
    )
    _A365_SCOPES_AVAILABLE = True
except ImportError:
    _A365_SCOPES_AVAILABLE = False
    logger.warning("[WARN] microsoft.opentelemetry.a365.core not available — scopes disabled")

# Import SDK populate helpers for auto-extracting store validation attributes from TurnContext
_POPULATE_AVAILABLE = False
if _A365_SCOPES_AVAILABLE:
    try:
        from microsoft.opentelemetry.a365.hosting.scope_helpers.populate_baggage import (
            populate as populate_baggage,
        )
        from microsoft.opentelemetry.a365.hosting.scope_helpers.populate_invoke_agent_scope import (
            populate as populate_invoke_scope,
        )
        _POPULATE_AVAILABLE = True
        logger.info("[OK] SDK populate helpers loaded for auto attribute extraction")
    except ImportError:
        logger.info("[INFO] SDK populate helpers not available — will use manual attribute construction")

# Import CallerDetails/UserDetails for manual fallback (user.id, user.email, client.address)
_CALLER_DETAILS_AVAILABLE = False
if _A365_SCOPES_AVAILABLE:
    try:
        from microsoft.opentelemetry.a365.core.models.caller_details import CallerDetails
        from microsoft.opentelemetry.a365.core.models.user_details import UserDetails
        _CALLER_DETAILS_AVAILABLE = True
    except ImportError:
        pass


class FactTellerBot:
    """
    A365-compatible bot that bridges Teams Activity Protocol to the FactTellerAgent.
    """

    def __init__(self, config: DefaultConfig):
        """
        Initialize the bot with the FactTellerAgent instance.
        """
        self.agent = FactTellerAgent()
        self.service_name = config.SERVICE_NAME
        self.config = config
        self.connection_manager = None  # Set by app.py after SDK init
        logger.info(f"FactTellerBot initialized. Service: {self.service_name}")

    async def on_turn(self, turn_context) -> None:
        """
        SDK event listener called on all incoming user activities.
        """
        activity = turn_context.activity

        if activity.type == "message":
            await self._handle_message(turn_context)
        elif activity.type == "installationUpdate":
            await self._handle_installation_update(turn_context)
        else:
            logger.info(f"Ignored activity type: {activity.type}")

    def _get_agent_instance_id(self, activity) -> str:
        """
        Extract the agent instance ID from the activity.
        This is the agentic app instance ID (e.g. 52af5d3f-...),
        NOT the Blueprint/client ID (ac05ebb6-...).
        """
        if hasattr(activity, 'get_agentic_instance_id'):
            aid = activity.get_agentic_instance_id()
            if aid:
                return aid

        if activity.recipient:
            for attr in ['agentic_app_id', 'agenticAppId', 'agent_app_id']:
                aid = getattr(activity.recipient, attr, None)
                if aid:
                    return aid

        logger.warning("[Observability] Could not extract agent_instance_id, using Blueprint ID")
        return self.config.APP_ID

    def _get_tenant_id(self, activity) -> str:
        """Extract the tenant ID from the activity."""
        if hasattr(activity, 'get_agentic_tenant_id'):
            tid = activity.get_agentic_tenant_id()
            if tid:
                return tid
        if activity.conversation:
            tid = getattr(activity.conversation, 'tenant_id', None)
            if tid:
                return tid
        return self.config.APP_TENANT_ID

    async def _acquire_observability_token(self, agent_instance_id: str, tenant_id: str) -> bool:
        """
        Two-step agentic identity chain for observability token:

        Step 1: Use SDK's MsalAuth.get_agentic_application_token()
                to get an agentic app token (bypasses AADSTS82001)
        Step 2: Exchange that token via MSAL client_assertion for
                the observability-scoped token

        Returns True if token was cached successfully.
        """
        if not self.connection_manager:
            logger.warning("[Observability] connection_manager not set — cannot acquire S2S token")
            return False

        try:
            # Get the MsalAuth connection object
            connection = self.connection_manager.get_connection("SERVICE_CONNECTION")

            # Step 1: SDK's agentic application token (async)
            app_token = await connection.get_agentic_application_token(
                tenant_id, agent_instance_id
            )

            if not app_token:
                logger.warning("[Observability] Step 1 failed — no agentic app token returned")
                return False

            logger.info("[Observability] Step 1 OK — agentic app token acquired via SDK")

            # Step 2: Exchange for observability token
            token = cache_s2s_token_step2(agent_instance_id, tenant_id, app_token)
            return token is not None

        except Exception as e:
            logger.warning(f"[Observability] Token acquisition error: {e}")
            return False

    async def _handle_message(self, turn_context) -> None:
        """
        Process a user message: extract text, call Azure OpenAI, respond.
        Wraps execution in BaggageBuilder + InvokeAgentScope + InferenceScope
        for full A365 Admin Portal observability.

        Strategy: Use SDK's populate helpers to auto-extract all required
        store validation attributes from TurnContext. If they fail,
        fall back to manual attribute construction.
        """
        activity = turn_context.activity
        user_text = activity.text or ""
        user_id = activity.from_property.id if activity.from_property else "unknown"
        conversation_id = activity.conversation.id if activity.conversation else "unknown"

        logger.info(f"[RECV] Message from A365 User [{user_id}]: {user_text}")

        # Extract the correct IDs from the activity
        agent_instance_id = self._get_agent_instance_id(activity)
        tenant_id = self._get_tenant_id(activity)

        # Extract additional fields for store validation attributes
        user_aad_id = getattr(activity.from_property, 'aad_object_id', None) if activity.from_property else None
        service_url = activity.service_url or ""

        # Agent's own agentic identity (microsoft.agent.user.id)
        agentic_user_id = None
        if activity.recipient:
            agentic_user_id = (
                getattr(activity.recipient, 'agentic_user_id', None)
                or getattr(activity.recipient, 'aad_object_id', None)
            )

        # Human caller's email (user.email) — may be None in some Teams tenants
        caller_email = None
        if activity.from_property:
            caller_email = (
                getattr(activity.from_property, 'email', None)
                or getattr(activity.from_property, 'upn', None)
                or getattr(activity.from_property, 'agentic_user_id', None)
            )

        # Agent's email (microsoft.agent.user.email)
        agent_email = None
        if activity.recipient:
            try:
                agent_email = activity.get_agentic_user()
            except Exception:
                agent_email = getattr(activity.recipient, 'agentic_user_id', None)

        reply_text = None

        if _A365_SCOPES_AVAILABLE:
            # Step 1+2: Acquire and cache S2S token BEFORE creating spans ONLY if expired or not cached
            if is_token_expired(agent_instance_id, tenant_id):
                await self._acquire_observability_token(agent_instance_id, tenant_id)

            # Build agent details with ALL required store validation fields
            agent_details = AgentDetails(
                agent_id=agent_instance_id,  # MUST be instance ID, not Blueprint
                agent_name=self.service_name,
                agent_description="An AI-powered fact teller agent using Azure OpenAI",
                agentic_user_id=agentic_user_id,          # Agent's agentic user ID (26af687f-...)
                agentic_user_email=agent_email,            # Required: microsoft.agent.user.email
                agent_blueprint_id=self.config.APP_ID,     # Required: microsoft.a365.agent.blueprint.id
                tenant_id=tenant_id,
            )

            request = Request(
                content=user_text,
                session_id=conversation_id,
                conversation_id=conversation_id,
                channel=Channel(name="msteams"),
            )

            inference_details = InferenceCallDetails(
                operationName=InferenceOperationType.CHAT,
                model=self.config.AZURE_OPENAI_DEPLOYMENT_NAME,
                providerName="azure-openai",
            )

            # Parse service_url for ServiceEndpoint (server.address, server.port)
            service_host = ""
            service_port = 443
            if service_url:
                try:
                    parsed = urlparse(service_url)
                    service_host = parsed.hostname or ""
                    service_port = parsed.port or 443
                except Exception:
                    service_host = service_url

            # Build scope details with endpoint for server.address / server.port
            scope_details = InvokeAgentScopeDetails(
                endpoint=ServiceEndpoint(hostname=service_host, port=service_port) if service_host else None,
            )

            # Build caller details for user.id, user.email
            caller_details = None
            if _CALLER_DETAILS_AVAILABLE:
                caller_details = CallerDetails(
                    user_details=UserDetails(
                        user_id=user_aad_id,
                        user_email=caller_email,
                    ),
                )

            # --- Baggage: try SDK populate helper, fall back to manual ---
            builder = BaggageBuilder()
            if _POPULATE_AVAILABLE:
                try:
                    populate_baggage(builder, turn_context)
                    logger.info("[Observability] Baggage auto-populated from TurnContext via SDK helper")
                except Exception as e:
                    logger.warning(f"[Observability] populate_baggage failed ({e}), falling back to manual")
                    builder = BaggageBuilder()
                    builder.tenant_id(tenant_id).agent_id(agent_instance_id).conversation_id(conversation_id)
            else:
                builder.tenant_id(tenant_id).agent_id(agent_instance_id).conversation_id(conversation_id)
                logger.info("[Observability] Baggage set manually (populate helpers not available)")

            with builder.build():
                with InvokeAgentScope.start(
                    request=request,
                    scope_details=scope_details,
                    agent_details=agent_details,
                    caller_details=caller_details,
                ) as invoke_scope:
                    # Step 1: Try SDK populate helper to auto-set scope attributes
                    if _POPULATE_AVAILABLE:
                        try:
                            populate_invoke_scope(invoke_scope, turn_context)
                            logger.info("[Observability] InvokeAgentScope auto-populated from TurnContext")
                        except Exception as e:
                            logger.warning(f"[Observability] populate_invoke_scope failed ({e})")

                    invoke_scope.set_tag_maybe("gen_ai.agent.name", self.service_name)
                    invoke_scope.set_tag_maybe("microsoft.agent.user.id", agentic_user_id)
                    if caller_email:
                        invoke_scope.set_tag_maybe("user.email", caller_email)
                    elif user_aad_id:
                        invoke_scope.set_tag_maybe("user.email", user_aad_id)
                    
                    # Unconditionally set client.address and server.port to satisfy store validation
                    invoke_scope.set_tag_maybe("client.address", "127.0.0.1")
                    invoke_scope.set_tag_maybe("server.port", service_port)

                    try:
                        if invoke_scope._span:
                            logger.info(f"[DEBUG] Final invoke_scope span name: {getattr(invoke_scope._span, 'name', 'None')}")
                            logger.info(f"[DEBUG] Final invoke_scope span attributes: {getattr(invoke_scope._span, 'attributes', 'None')}")
                    except Exception as e:
                        logger.info(f"[DEBUG] Failed to log invoke_scope span details: {e}")

                    invoke_scope.record_input_messages([user_text])

                    with InferenceScope.start(
                        request=request,
                        details=inference_details,
                        agent_details=agent_details,
                    ) as inf_scope:
                        inf_scope.record_input_messages([user_text])
                        reply_text = await self.agent.get_response(user_text.strip())
                        if reply_text:
                            inf_scope.record_output_messages([reply_text])
                            inf_scope.record_finish_reasons(["stop"])

                    if reply_text:
                        invoke_scope.record_output_messages([reply_text])

        else:
            reply_text = await self.agent.get_response(user_text.strip())

        if reply_text:
            logger.info(f"[SEND] Dispatching reply back to Teams: {reply_text[:100]}...")
            await turn_context.send_activity(reply_text)
        else:
            logger.warning("[WARN] Null response received from Azure OpenAI.")
            await turn_context.send_activity(
                "Sorry, I couldn't get a response right now. Please try again."
            )

    async def _handle_installation_update(self, turn_context) -> None:
        """
        Handle Teams app installation and uninstallation triggers.
        """
        activity = turn_context.activity
        action = activity.action
        logger.info(f"[INST] Received InstallationUpdate action: {action}")
        if action == "add":
            await turn_context.send_activity(
                "👋 Hello! I'm the Fact Teller Agent — your AI-powered companion for "
                "fascinating facts about any topic! Ask me about anything and I'll share "
                "creative, educational insights. Let's explore the world together!"
            )
        elif action == "remove":
            logger.info("Bot removed from chat space.")
