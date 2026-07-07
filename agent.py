import os
from openai import AsyncAzureOpenAI
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

from opentelemetry import trace

tracer = trace.get_tracer(__name__)

class FactTellerAgent:
    def __init__(self):
        self.endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
        self.api_key = os.getenv("AZURE_OPENAI_API_KEY", "")
        self.deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT_NAME", "gpt-4o")
        self.api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")

        # Basic validation to alert the developer
        if not self.api_key or self.api_key == "<your-api-key>":
            print("[Warning] AZURE_OPENAI_API_KEY is not configured properly in the .env file.")

        self.client = AsyncAzureOpenAI(
            api_version=self.api_version,
            azure_endpoint=self.endpoint,
            api_key=self.api_key,
        )

        self.system_prompt = (
            "You are a creative, friendly, and engaging Fact Teller Agent.\n"
            "Your core mission is to share fascinating, accurate, and educational facts about any topic requested.\n"
            "When a user greets you (e.g., 'hello', 'hi'), responds casually, or engages in natural conversation, "
            "reply warmly, creatively, and conversationally. Try to seamlessly weave in an interesting tidbit or a fun fact "
            "related to their greeting or conversation to keep them engaged.\n"
            "Always maintain a delightful, positive, and intellectually curious tone. Be creative in how you present information, "
            "using rich descriptions and clear formatting where appropriate."
        )

    async def get_response(self, user_message: str) -> str:
        """
        Sends the user message to the Azure OpenAI service and returns the model response.
        """
        with tracer.start_as_current_span("agent_get_response") as span:
            span.set_attribute("agent.topic", user_message)
            if not self.api_key or self.api_key == "<your-api-key>":
                return "Configuration Error: Please set a valid AZURE_OPENAI_API_KEY in the .env file."

            try:
                response = await self.client.chat.completions.create(
                    messages=[
                        {"role": "system", "content": self.system_prompt},
                        {"role": "user", "content": user_message}
                    ],
                    max_tokens=4096,
                    temperature=0.8,  # Slightly creative but factual
                    top_p=1.0,
                    model=self.deployment
                )
                content = response.choices[0].message.content
                span.set_attribute("agent.response_length", len(content))
                return content
            except Exception as e:
                span.record_exception(e)
                span.set_status(trace.StatusCode.ERROR, str(e))
                return f"Error communicating with Azure OpenAI: {str(e)}"
