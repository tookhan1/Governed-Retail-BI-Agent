"""Dual-mode tool-calling client supporting Gemini REST API and offline policy mode."""

from __future__ import annotations

import json
import os
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any


@dataclass
class AgentDecision:
    """Structured decision returned by either live Gemini or offline policy mode."""

    provider: str
    model: str
    reasoning: str
    tool_calls: list[dict[str, Any]] = field(default_factory=list)
    text: str = ""


class ToolCallingClient:
    """Calls Gemini tool-calling when configured, with deterministic offline fallback."""

    def __init__(self, mode: str = "offline", model: str = "gemini-2.5-flash") -> None:
        self.api_key = os.environ.get("GEMINI_API_KEY", "").strip()
        if mode == "gemini" and not self.api_key:
            raise ValueError("GEMINI_API_KEY environment variable is required for --mode gemini.")
        self.use_live_llm = (mode == "gemini") or (mode == "auto" and bool(self.api_key))
        self.model = model
        self.provider = "gemini-rest" if self.use_live_llm else "local-policy"

    def request_gemini(
        self,
        system_prompt: str,
        user_prompt: str,
        tool_declarations: list[dict[str, Any]],
    ) -> AgentDecision:
        """Send a structured function-calling request to the Gemini REST API."""
        url = (
            f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{self.model}:generateContent?key={self.api_key}"
        )
        payload = {
            "system_instruction": {"parts": [{"text": system_prompt}]},
            "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
            "tools": [{"functionDeclarations": tool_declarations}],
            "toolConfig": {"functionCallingConfig": {"mode": "ANY"}},
            "generationConfig": {"temperature": 0.1},
        }
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                body = json.loads(resp.read().decode("utf-8"))
        except urllib.error.URLError as exc:
            raise RuntimeError(f"Gemini API request failed: {exc}") from exc

        parts = body.get("candidates", [{}])[0].get("content", {}).get("parts", [])
        tool_calls: list[dict[str, Any]] = []
        text_chunks: list[str] = []
        for part in parts:
            if "functionCall" in part:
                fc = part["functionCall"]
                tool_calls.append({"name": fc["name"], "args": fc.get("args", {})})
            elif "text" in part:
                text_chunks.append(part["text"])

        return AgentDecision(
            provider=self.provider,
            model=self.model,
            reasoning="Live Gemini function-calling decision.",
            tool_calls=tool_calls,
            text="\n".join(text_chunks).strip(),
        )
