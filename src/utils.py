from __future__ import annotations

from pathlib import Path

from dotenv import load_dotenv
from langchain_openai import ChatOpenAI


def build_llm(model: str = "gpt-5.4") -> ChatOpenAI:
    """Build the Vision-capable chat model used by capture_poc."""
    root = Path(__file__).resolve().parents[1]
    load_dotenv(root / ".env.local", override=False)
    load_dotenv(root / ".env", override=False)
    return ChatOpenAI(model=model)
