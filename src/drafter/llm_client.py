"""Lightweight BYOK multi-provider LLM client (Gemini, OpenAI-compatible, Groq, Fallback)."""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Literal

import httpx
from dotenv import load_dotenv

load_dotenv(override=False)

ProviderType = Literal["gemini", "openai", "groq", "fallback"]


@dataclass
class LLMConfig:
    provider: ProviderType = "gemini"
    api_key: str = ""
    model: str = ""
    base_url: str = ""


def resolve_llm_config(
    provider: str = "gemini",
    api_key: str = "",
    model: str = "",
    base_url: str = "",
) -> LLMConfig:
    """Resolve effective BYOK configuration from session input first, then .env / env vars."""
    prov = (provider or "gemini").strip().lower()
    if prov not in ("gemini", "openai", "groq", "fallback"):
        prov = "gemini"

    key = (api_key or "").strip()
    if not key and prov == "gemini":
        key = os.getenv("GEMINI_API_KEY", "").strip()
    elif not key and prov == "openai":
        key = os.getenv("OPENAI_API_KEY", "").strip()
    elif not key and prov == "groq":
        key = os.getenv("GROQ_API_KEY", "").strip()

    if not key or prov == "fallback":
        return LLMConfig(provider="fallback", api_key="", model="live-abstract-synthesizer", base_url="")

    eff_model = (model or "").strip()
    eff_base = (base_url or "").strip()
    if prov == "gemini":
        eff_model = eff_model or os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
    elif prov == "openai":
        eff_model = eff_model or os.getenv("OPENAI_MODEL", "gpt-4o-mini")
        eff_base = eff_base or os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1")
    elif prov == "groq":
        eff_model = eff_model or os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile")
        eff_base = eff_base or "https://api.groq.com/openai/v1"

    return LLMConfig(
        provider=prov,  # type: ignore[arg-type]
        api_key=key,
        model=eff_model,
        base_url=eff_base,
    )


def generate_text(
    prompt: str,
    system_prompt: str,
    config: LLMConfig,
    max_tokens: int = 4096,
    temperature: float = 0.4,
) -> str:
    """Call Gemini, OpenAI-compatible, or Groq Chat API via httpx."""
    if config.provider == "fallback" or not config.api_key:
        raise ValueError("LLMConfig is in fallback mode without an active API key.")

    with httpx.Client(timeout=90.0) as client:
        if config.provider == "gemini":
            url = (
                f"https://generativelanguage.googleapis.com/v1beta/models/"
                f"{config.model}:generateContent?key={config.api_key}"
            )
            payload = {
                "system_instruction": {"parts": [{"text": system_prompt}]},
                "contents": [{"role": "user", "parts": [{"text": prompt}]}],
                "generationConfig": {
                    "temperature": temperature,
                    "maxOutputTokens": max_tokens,
                },
            }
            resp = client.post(url, json=payload)
            resp.raise_for_status()
            data = resp.json()
            candidates = data.get("candidates") or []
            if not candidates:
                raise RuntimeError(f"Gemini returned no candidates: {data}")
            parts = candidates[0].get("content", {}).get("parts", [])
            return "\n".join(p.get("text", "") for p in parts).strip()

        # OpenAI-compatible or Groq
        base = config.base_url.rstrip("/")
        url = f"{base}/chat/completions"
        headers = {
            "Authorization": f"Bearer {config.api_key}",
            "Content-Type": "application/json",
        }
        payload = {
            "model": config.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": prompt},
            ],
            "temperature": temperature,
            "max_tokens": max_tokens,
        }
        resp = client.post(url, headers=headers, json=payload)
        resp.raise_for_status()
        data = resp.json()
        choices = data.get("choices") or []
        if not choices:
            raise RuntimeError(f"{config.provider} returned no choices: {data}")
        return (choices[0].get("message", {}).get("content") or "").strip()
