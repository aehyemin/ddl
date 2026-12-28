# Langflow Custom Component. Connect Language Model to the existing Batch Runner.
# Use the approved OpenAI-compatible API root and a dedicated credential.
# Do not put real addresses or keys in source code.
from urllib.parse import urlsplit

from lfx.custom import Component
from lfx.field_typing import LanguageModel
from lfx.io import IntInput, Output, SecretStrInput, StrInput


class Iter0NemotronModel(Component):
    display_name = "Iter0 Nemotron Model"
    description = "OpenAI-compatible Chat Completions with a separate endpoint for this component."
    name = "Iter0NemotronModel"
    icon = "Cpu"

    inputs = [
        StrInput(name="endpoint_url", display_name="Base URL", required=True,
                 info="Use the API root including any required /v1 prefix, without /chat/completions."),
        SecretStrInput(name="endpoint_key", display_name="API Key", required=True,
                       info="Select a dedicated credential for this endpoint."),
        StrInput(name="model_id", display_name="Model ID", required=True,
                 info="Exact model identifier accepted by this endpoint."),
        IntInput(name="timeout_seconds", display_name="Request Timeout Seconds", value=180),
    ]
    outputs = [
        Output(name="language_model", display_name="Language Model", method="build_model"),
    ]

    def build_model(self) -> LanguageModel:
        from langchain_openai import ChatOpenAI
        from pydantic import SecretStr

        url = str(self.endpoint_url or "").strip().rstrip("/")
        parts = urlsplit(url)
        if (parts.scheme not in ("https", "http") or not parts.hostname
                or parts.username is not None or parts.password is not None
                or parts.query or parts.fragment or any(c.isspace() for c in url)):
            raise ValueError("Base URL must be an API root without credentials, query or fragment.")
        if parts.path.lower().endswith(("/chat/completions", "/models", "/responses")):
            raise ValueError("Remove /chat/completions, /models or /responses from Base URL.")
        model = str(self.model_id or "").strip()
        secret = self.endpoint_key
        if hasattr(secret, "get_secret_value"):
            secret = secret.get_secret_value()
        key = str(secret or "").strip()
        seconds = int(self.timeout_seconds)
        if not model or not key or key == "**********" or seconds < 1:
            raise ValueError("Set Model ID, API Key and a positive request timeout.")
        # Runner owns retries. Do not modify shared provider or environment settings.
        options = dict(model=model, base_url=url, api_key=SecretStr(key),
                       timeout=seconds, max_retries=0, streaming=False)
        if "use_responses_api" in getattr(ChatOpenAI, "model_fields", {}):
            options["use_responses_api"] = False
        return ChatOpenAI(**options)
