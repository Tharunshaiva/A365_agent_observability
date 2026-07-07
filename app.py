"""
app.py - Main entry point for the Fact Teller A365 Agent

WHAT THIS DOES:
1. Starts an aiohttp web server.
2. Listens for Teams POST requests on /api/messages.
3. Automatically authenticates all incoming Microsoft requests using A365 SDK middleware.
4. Processes the activity through the CloudAdapter and forwards to the FactTellerBot.
"""

import sys
import logging
import traceback
from os import environ

from aiohttp import web
from aiohttp.web_middlewares import middleware as web_middleware

from config import DefaultConfig
from bot import FactTellerBot
from observability import setup_observability

# ============================================================
# LOGGING SETUP
# ============================================================
logging.basicConfig(
    level=logging.DEBUG,
    format="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    stream=sys.stdout,
)
logger = logging.getLogger(__name__)

# Silence noisy libraries to keep logs clean
for noisy_logger in ["urllib3", "msal", "httpx", "aiohttp", "microsoft_agents", "azure"]:
    logging.getLogger(noisy_logger).setLevel(logging.INFO)

# Load local configuration
CONFIG = DefaultConfig()

# Configure trace metrics
setup_observability(CONFIG)

# Initialize the bot
BOT = FactTellerBot(CONFIG)
ADAPTER = None
JWT_MIDDLEWARE = None
auth_config = None

# Initialize standard CloudAdapter and JWT middleware using the A365 SDK
try:
    from microsoft_agents.activity import load_configuration_from_env
    from microsoft_agents.hosting.aiohttp import (
        CloudAdapter,
        jwt_authorization_middleware,
    )
    from microsoft_agents.authentication.msal import MsalConnectionManager
    from microsoft_agents.hosting.core import AgentAuthConfiguration

    # Load from environment variables
    agents_sdk_config = load_configuration_from_env(environ)

    # Initialize connection manager
    connection_manager = MsalConnectionManager(**agents_sdk_config)
    ADAPTER = CloudAdapter(connection_manager=connection_manager)

    # Construct security context
    auth_config = AgentAuthConfiguration(
        client_id=CONFIG.APP_ID,
        tenant_id=CONFIG.APP_TENANT_ID,
        client_secret=CONFIG.APP_PASSWORD,
    )

    # Custom authorization middleware that permits open checks on welcome/health probes
    @web_middleware
    async def jwt_with_health_bypass(request, handler):
        if request.path in ["/api/health", "/", "/robots933456.txt"]:
            return await handler(request)
        return await jwt_authorization_middleware(request, handler)

    JWT_MIDDLEWARE = jwt_with_health_bypass

    # Provide the connection_manager to the bot for S2S observability token flow
    BOT.connection_manager = connection_manager

    logger.info("[OK] M365 Agents SDK CloudAdapter initialized successfully.")

except Exception as e:
    logger.error(f"[CRITICAL] Failed to load M365 Agents SDK CloudAdapter: {e}")
    traceback.print_exc()
    sys.exit(1)


# ============================================================
# REQUEST HANDLERS
# ============================================================

async def messages(req: web.Request) -> web.Response:
    """
    Handle incoming Teams/M365 chat activities.
    """
    try:
        response = await ADAPTER.process(req, BOT)
        return response
    except Exception as error:
        logger.error(f"[ERROR] Exception occurred while processing activity: {error}")
        traceback.print_exc()
        return web.json_response(
            {"error": "Internal server error"},
            status=500,
        )


from opentelemetry import trace
tracer = trace.get_tracer(__name__)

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
    )
    _A365_SCOPES_AVAILABLE = True
except ImportError:
    _A365_SCOPES_AVAILABLE = False

# Note: The test endpoint cannot do the agentic S2S token flow
# (requires real activity context). It will skip A365 scopes.

async def health(req: web.Request) -> web.Response:
    """
    Health check endpoint for Azure App Service probes.
    """
    return web.json_response({
        "status": "healthy",
        "service": CONFIG.SERVICE_NAME,
        "blueprint_configured": bool(CONFIG.APP_ID),
        "openai_configured": bool(CONFIG.AZURE_OPENAI_API_KEY),
    })


async def test_endpoint(req: web.Request) -> web.Response:
    """
    Direct test endpoint bypassing SDK adapter to avoid Entra ID auth.
    Instruments A365 scopes with BaggageBuilder for full telemetry export.
    """
    with tracer.start_as_current_span("http_test_endpoint") as span:
        try:
            data = await req.json()
        except Exception:
            return web.json_response({"error": "Invalid JSON payload"}, status=400)
        
        user_text = data.get("text") or data.get("message") or ""
        if not user_text:
            return web.json_response({"error": "Missing 'text' or 'message' property"}, status=400)
        
        span.set_attribute("http.user_text", user_text)

        # Test endpoint uses a simple OpenTelemetry span only.
        # Full A365 observability (BaggageBuilder + InvokeAgentScope) requires
        # a real Teams activity with agent_instance_id and the SDK's agentic
        # token flow — not available in direct HTTP calls.
        response_text = await BOT.agent.get_response(user_text)

        return web.json_response({
            "response": response_text
        })


async def welcome(req: web.Request) -> web.Response:
    """
    Root page layout.
    """
    html = """
    <!DOCTYPE html>
    <html>
    <head>
        <title>Fact Teller A365 Agent</title>
        <style>
            body {
                font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
                max-width: 600px;
                margin: 60px auto;
                padding: 20px;
                background: #fafafa;
                color: #333;
            }
            .card {
                background: white;
                border-radius: 12px;
                padding: 40px;
                box-shadow: 0 4px 12px rgba(0,0,0,0.05);
                border: 1px solid #eaeaea;
            }
            h1 { color: #0078d4; margin-top: 0; font-size: 1.8em; }
            .status { color: #107c10; font-weight: bold; margin-bottom: 20px; }
            code {
                background: #f4f4f6;
                padding: 3px 8px;
                border-radius: 4px;
                font-size: 0.9em;
                font-family: SFMono-Regular, Consolas, Monaco, monospace;
            }
        </style>
    </head>
    <body>
        <div class="card">
            <h1>Fact Teller A365 Agent</h1>
            <p class="status">● Active & Secure</p>
            <p>This AI Teammate uses Azure OpenAI (GPT-4o) to share fascinating,
               creative facts about any topic you ask about.</p>
            <hr style="border: 0; border-top: 1px solid #eee; margin: 25px 0;">
            <p><strong>Endpoints:</strong></p>
            <ul>
                <li><code>POST /api/messages</code> — Secure Bot Endpoint</li>
                <li><code>GET /api/health</code> — Health Monitoring</li>
            </ul>
        </div>
    </body>
    </html>
    """
    return web.Response(text=html, content_type="text/html")


# ============================================================
# APP ASSEMBLY
# ============================================================


middlewares = [JWT_MIDDLEWARE] if JWT_MIDDLEWARE else []
app = web.Application(middlewares=middlewares)

# Store security settings in web context so the SDK middleware can fetch it
if auth_config:
    app["agent_configuration"] = auth_config

# Routes
app.router.add_post("/api/messages", messages)
app.router.add_post("/api/test", test_endpoint)
app.router.add_get("/api/health", health)
app.router.add_get("/robots933456.txt", lambda _: web.Response(text="User-agent: *\nDisallow: /", status=200))
app.router.add_get("/", welcome)

if __name__ == "__main__":
    logger.info("=" * 60)
    logger.info("[START] Fact Teller A365 Agent booting...")
    logger.info(f"[NET] Port: {CONFIG.PORT}")
    logger.info(f"[AI] Azure OpenAI Deployment: {CONFIG.AZURE_OPENAI_DEPLOYMENT_NAME}")
    logger.info("=" * 60)

    web.run_app(app, host="0.0.0.0", port=CONFIG.PORT)
