"""Conservative token budgeting for Ollama requests.

Qwen tokenization of mixed Persian text and digits is close to 1.5 characters
per token.  We round up and keep a safety margin so the request never relies on
an HTTP 400 retry to discover that the prompt is too long.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any

from local_office_ai.ai.policies import OperationPolicy
from local_office_ai.core.settings import Settings

CHARS_PER_TOKEN = 1.5
SAFETY_RATIO = 0.9
OUTPUT_SAFETY_TOKENS = 256


def estimate_tokens_from_chars(chars: int) -> int:
    return max(1, math.ceil(chars / CHARS_PER_TOKEN))


def estimate_tokens(text: str) -> int:
    return estimate_tokens_from_chars(len(text or ""))


@dataclass(frozen=True)
class TokenBudget:
    num_ctx: int
    num_predict: int
    reserved_output_tokens: int
    max_input_tokens: int
    max_context_chars: int
    max_prompt_chars: int

    def to_dict(self) -> dict[str, Any]:
        return {
            "num_ctx": self.num_ctx,
            "num_predict": self.num_predict,
            "reserved_output_tokens": self.reserved_output_tokens,
            "max_input_tokens": self.max_input_tokens,
            "max_context_chars": self.max_context_chars,
            "max_prompt_chars": self.max_prompt_chars,
            "chars_per_token": CHARS_PER_TOKEN,
            "safety_ratio": SAFETY_RATIO,
        }


def resolve_budget(settings: Settings, policy: OperationPolicy) -> TokenBudget:
    num_ctx = max(512, int(policy.num_ctx))
    reserved = min(
        max(64, policy.num_predict + OUTPUT_SAFETY_TOKENS),
        max(64, num_ctx - 256),
    )
    max_input_tokens = max(256, num_ctx - reserved)
    char_capacity = int(max_input_tokens * CHARS_PER_TOKEN * SAFETY_RATIO)
    return TokenBudget(
        num_ctx=num_ctx,
        num_predict=policy.num_predict,
        reserved_output_tokens=reserved,
        max_input_tokens=max_input_tokens,
        max_context_chars=max(500, min(policy.max_context_chars, char_capacity)),
        max_prompt_chars=max(500, min(policy.max_prompt_chars, char_capacity)),
    )
