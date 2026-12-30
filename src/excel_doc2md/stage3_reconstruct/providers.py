"""Stage 3 LLM provider abstractions: AWS Bedrock Claude, OpenAI-compatible, and retry logic."""

from __future__ import annotations

import os
import time
from abc import ABC, abstractmethod
from collections.abc import Callable
from dataclasses import dataclass
from typing import Any

from excel_doc2md.config import BedrockClaudeConfig, OpenAICompatibleConfig, Stage3Config
from excel_doc2md.models import LLMMode


@dataclass(frozen=True)
class LLMResponse:
    """Normalized response returned by any Stage 3 LLM provider."""

    content: str
    model: str
    input_tokens: int | None = None
    output_tokens: int | None = None
    stop_reason: str | None = None


class LLMProvider(ABC):
    """Abstract interface for Stage 3 Markdown reconstruction providers."""

    provider_name: str
    model_name: str

    @abstractmethod
    def generate(
        self,
        system_prompt: str,
        user_prompt: str,
        *,
        max_output_tokens: int,
        temperature: float,
    ) -> LLMResponse:
        """Send system + user prompts and return reconstructed Markdown."""


def call_with_retry(
    fn: Callable[[], LLMResponse],
    *,
    max_attempts: int = 3,
    backoff_sec: float = 2.0,
    sleep_fn: Callable[[float], None] = time.sleep,
) -> LLMResponse:
    """Execute an LLM call with exponential backoff on transient exceptions."""
    attempts = max(1, max_attempts)
    last_exc: Exception | None = None
    for attempt in range(1, attempts + 1):
        try:
            return fn()
        except Exception as exc:
            last_exc = exc
            if attempt >= attempts:
                break
            delay = backoff_sec * (2 ** (attempt - 1))
            if delay > 0:
                sleep_fn(delay)
    assert last_exc is not None
    raise last_exc


class BedrockClaudeProvider(LLMProvider):
    """AWS Bedrock adapter for Anthropic Claude (supports boto3 converse and AnthropicBedrock).

    Authentication supports:
      - Amazon Bedrock API key via AWS_BEARER_TOKEN_BEDROCK environment variable (.env)
      - Standard AWS credential chain (AWS_PROFILE, IAM role, AWS_ACCESS_KEY_ID, etc.)

    Note: Sampling parameters (temperature / top_p / top_k) are intentionally NOT sent to
    Claude on Bedrock because Anthropic SDK 1.x/2.x and Claude 4.7+/5.x removed them.
    """

    provider_name = "bedrock_claude"

    def __init__(
        self,
        cfg: BedrockClaudeConfig,
        *,
        anthropic_client: Any | None = None,
        boto3_client: Any | None = None,
    ) -> None:
        self._cfg = cfg
        self.model_name = cfg.model_id
        self._anthropic_client = anthropic_client
        self._boto3_client = boto3_client

    def _ensure_client(self) -> tuple[str, Any]:
        if self._anthropic_client is not None:
            return "anthropic", self._anthropic_client
        if self._boto3_client is not None:
            return "boto3", self._boto3_client

        # Guard against empty env vars (e.g. `AWS_PROFILE=` or `AWS_BEARER_TOKEN_BEDROCK=`
        # copied from .env) causing boto3 ProfileNotFound: () or breaking SigV4 auth.
        for env_key in ("AWS_PROFILE", "AWS_DEFAULT_PROFILE", "AWS_BEARER_TOKEN_BEDROCK"):
            raw_val = os.environ.get(env_key)
            if raw_val is not None and not raw_val.strip():
                os.environ.pop(env_key, None)

        raw_bearer = os.environ.get("AWS_BEARER_TOKEN_BEDROCK")
        bearer_token = raw_bearer.strip() if raw_bearer else None

        # Prefer boto3 bedrock-runtime converse API: works across Claude 4.x/5.x models,
        # natively supports AWS_BEARER_TOKEN_BEDROCK (boto3>=1.39), with 300s read timeout.
        try:
            import boto3
            from botocore.config import Config as BotocoreConfig

            session_kwargs: dict[str, Any] = {"region_name": self._cfg.region}
            if self._cfg.profile_name and not bearer_token:
                session_kwargs["profile_name"] = self._cfg.profile_name
            session = boto3.Session(**session_kwargs)
            self._boto3_client = session.client(
                "bedrock-runtime",
                config=BotocoreConfig(
                    read_timeout=300,
                    connect_timeout=30,
                    retries={"max_attempts": 1},
                ),
            )
            return "boto3", self._boto3_client
        except ImportError:
            pass

        # Fallback to AnthropicBedrock SDK if boto3 is unavailable
        try:
            from anthropic import AnthropicBedrock

            kwargs: dict[str, Any] = {"aws_region": self._cfg.region}
            if bearer_token:
                kwargs["api_key"] = bearer_token
            elif self._cfg.profile_name:
                kwargs["aws_profile"] = self._cfg.profile_name
            self._anthropic_client = AnthropicBedrock(**kwargs)
            return "anthropic", self._anthropic_client
        except ImportError as exc:
            raise RuntimeError(
                "AWS Bedrock dependencies are not installed. "
                "Install with: pip install -e '.[bedrock]'"
            ) from exc

    def generate(
        self,
        system_prompt: str,
        user_prompt: str,
        *,
        max_output_tokens: int,
        temperature: float,
    ) -> LLMResponse:
        del temperature  # Intentionally unused: removed in Anthropic SDK 1.x/2.x & Claude 4.7+/5.x
        if not self._cfg.model_id:
            raise ValueError("stage3.bedrock_claude.model_id must not be empty.")

        backend, client = self._ensure_client()

        if backend == "anthropic":
            resp = client.messages.create(
                model=self._cfg.model_id,
                max_tokens=max_output_tokens,
                system=system_prompt,
                messages=[{"role": "user", "content": user_prompt}],
            )
            text_parts = [
                getattr(block, "text", "")
                for block in getattr(resp, "content", [])
                if getattr(block, "type", "") == "text"
            ]
            usage = getattr(resp, "usage", None)
            return LLMResponse(
                content="\n".join(p for p in text_parts if p).strip(),
                model=getattr(resp, "model", self._cfg.model_id) or self._cfg.model_id,
                input_tokens=getattr(usage, "input_tokens", None) if usage else None,
                output_tokens=getattr(usage, "output_tokens", None) if usage else None,
                stop_reason=getattr(resp, "stop_reason", None),
            )

        # boto3 bedrock-runtime converse API
        resp = client.converse(
            modelId=self._cfg.model_id,
            system=[{"text": system_prompt}],
            messages=[{"role": "user", "content": [{"text": user_prompt}]}],
            inferenceConfig={"maxTokens": max_output_tokens},
        )
        content_blocks = resp.get("output", {}).get("message", {}).get("content", [])
        text_parts = [b["text"] for b in content_blocks if isinstance(b, dict) and "text" in b]
        usage = resp.get("usage", {})
        return LLMResponse(
            content="\n".join(p for p in text_parts if p).strip(),
            model=self._cfg.model_id,
            input_tokens=usage.get("inputTokens"),
            output_tokens=usage.get("outputTokens"),
            stop_reason=resp.get("stopReason"),
        )


class OpenAICompatibleProvider(LLMProvider):
    """Runtime-agnostic OpenAI-compatible Chat Completions adapter.

    Works with local LLM servers (Ollama, vLLM, LM Studio, llama.cpp server, LiteLLM)
    as well as OpenAI-compatible cloud endpoints via base_url configuration.
    """

    provider_name = "openai_compatible"

    def __init__(
        self,
        cfg: OpenAICompatibleConfig,
        *,
        client: Any | None = None,
    ) -> None:
        self._cfg = cfg
        self.model_name = cfg.model
        self._client = client

    def _ensure_client(self) -> Any:
        if self._client is not None:
            return self._client
        try:
            from openai import OpenAI
        except ImportError as exc:
            raise RuntimeError(
                "OpenAI-compatible client dependency is not installed. "
                "Install with: pip install -e '.[openai]'"
            ) from exc

        self._client = OpenAI(
            base_url=self._cfg.base_url,
            api_key=self._cfg.api_key or "not-needed",
            timeout=float(self._cfg.timeout_sec),
        )
        return self._client

    def generate(
        self,
        system_prompt: str,
        user_prompt: str,
        *,
        max_output_tokens: int,
        temperature: float,
    ) -> LLMResponse:
        if not self._cfg.model:
            raise ValueError(
                "stage3.openai_compatible.model must be set "
                "(e.g. via LOCAL_LLM_MODEL in .env or config)."
            )

        client = self._ensure_client()
        kwargs: dict[str, Any] = {
            "model": self._cfg.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            "max_tokens": max_output_tokens,
            "temperature": temperature,
        }
        if self._cfg.extra_body:
            kwargs["extra_body"] = dict(self._cfg.extra_body)

        resp = client.chat.completions.create(**kwargs)
        choices = getattr(resp, "choices", [])
        text = ""
        finish_reason = None
        if choices:
            first = choices[0]
            msg = getattr(first, "message", None)
            text = (getattr(msg, "content", None) or "").strip()
            finish_reason = getattr(first, "finish_reason", None)

        usage = getattr(resp, "usage", None)
        return LLMResponse(
            content=text,
            model=getattr(resp, "model", self._cfg.model) or self._cfg.model,
            input_tokens=getattr(usage, "prompt_tokens", None) if usage else None,
            output_tokens=getattr(usage, "completion_tokens", None) if usage else None,
            stop_reason=finish_reason,
        )


def create_provider(
    cfg: Stage3Config,
    *,
    mode_override: LLMMode | None = None,
) -> LLMProvider | None:
    """Create the configured LLMProvider instance, or None for export_only mode."""
    effective_mode = mode_override or cfg.mode
    if effective_mode == "export_only":
        return None
    if effective_mode == "bedrock_claude":
        return BedrockClaudeProvider(cfg.bedrock_claude)
    if effective_mode == "openai_compatible":
        return OpenAICompatibleProvider(cfg.openai_compatible)
    raise ValueError(f"Unsupported Stage 3 mode: {effective_mode}")
