"""BYOK Auto-Drafting Engine: multi-provider LLM client + docxtpl academic synthesizer."""

from .llm_client import LLMConfig, generate_text, resolve_llm_config
from .synthesizer import DraftRequest, DraftResult, synthesize_draft

__all__ = [
    "DraftRequest",
    "DraftResult",
    "LLMConfig",
    "generate_text",
    "resolve_llm_config",
    "synthesize_draft",
]
