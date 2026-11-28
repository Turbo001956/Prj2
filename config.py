"""Central environment configuration for the report editor."""

from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent

# AI provider -----------------------------------------------------------------
GROQ_API_KEY = os.environ.get("GROQ_API_KEY", "").strip()
LEGACY_API_KEY = os.environ.get("OPENROUTER_API_KEY", "").strip()
GROQ_MODEL = os.environ.get("GROQ_MODEL", "openai/gpt-oss-120b")
GROQ_MODEL_JSON = os.environ.get("GROQ_MODEL_JSON", "").strip()
GROQ_VISION_MODEL = os.environ.get("GROQ_VISION_MODEL", "").strip()
GROQ_TEMPERATURE = float(os.environ.get("GROQ_TEMPERATURE", "0.3"))
GROQ_REASONING_EFFORT = os.environ.get("GROQ_REASONING_EFFORT", "low")

# Web server ------------------------------------------------------------------
WEB_HOST = os.environ.get("WEB_HOST", "127.0.0.1")
WEB_PORT = int(os.environ.get("WEB_PORT", "5000"))
APP_TOKEN = os.environ.get("APP_TOKEN", "").strip()

# Session lifecycle -----------------------------------------------------------
SESSION_TTL_DAYS = int(os.environ.get("SESSION_TTL_DAYS", "14"))
GC_INTERVAL_SECONDS = int(os.environ.get("GC_INTERVAL_SECONDS", "3600"))
