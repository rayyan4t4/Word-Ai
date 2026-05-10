"""
Configuration management for Word AI Agent
Supports: Groq (recommended, free), OpenRouter (free models), Google AI Studio (Gemini)
"""

import json
import os

CONFIG_FILE = os.path.join(os.path.dirname(__file__), "config.json")

# Provider configurations
PROVIDERS = {
    "groq": {
        "name": "Groq",
        "base_url": "https://api.groq.com/openai/v1",
        "models": [
            "llama-3.1-8b-instant",
            "llama-3.3-70b-versatile",
            "gemma2-9b-it",
            "mixtral-8x7b-32768",
        ],
        "default_model": "llama-3.1-8b-instant",
        "api_key_url": "https://console.groq.com/keys",
        "note": "Free tier with fast inference. Get your key at console.groq.com",
    },
    "openrouter": {
        "name": "OpenRouter",
        "base_url": "https://openrouter.ai/api/v1",
        "models": [
            "meta-llama/llama-3.1-8b-instruct:free",
            "meta-llama/llama-3.2-3b-instruct:free",
            "google/gemma-2-9b-it:free",
            "mistralai/mistral-7b-instruct:free",
            "microsoft/phi-3-mini-128k-instruct:free",
        ],
        "default_model": "meta-llama/llama-3.1-8b-instruct:free",
        "api_key_url": "https://openrouter.ai/keys",
        "note": "Access many free models. Get your key at openrouter.ai",
    },
    "google": {
        "name": "Google AI Studio (Gemini)",
        "base_url": "https://generativelanguage.googleapis.com/v1beta/openai",
        "models": [
            "gemini-2.0-flash",
            "gemini-1.5-flash",
            "gemini-1.5-flash-8b",
        ],
        "default_model": "gemini-2.0-flash",
        "api_key_url": "https://aistudio.google.com/app/apikey",
        "note": "Generous free tier. Get your key at aistudio.google.com",
    },
}

DEFAULT_CONFIG = {
    "provider": "groq",
    "model": "llama-3.1-8b-instant",
    "api_key": "",
    "base_url": "",
    "temperature": 0.7,
    "max_tokens": 2048,
}


class Config:
    @staticmethod
    def load() -> dict:
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r") as f:
                    cfg = json.load(f)
                    return {**DEFAULT_CONFIG, **cfg}
            except Exception:
                pass
        return DEFAULT_CONFIG.copy()

    @staticmethod
    def save(data: dict):
        existing = Config.load()
        existing.update(data)
        with open(CONFIG_FILE, "w") as f:
            json.dump(existing, f, indent=2)

    @staticmethod
    def get_provider_info(provider_name: str) -> dict:
        return PROVIDERS.get(provider_name, {})

    @staticmethod
    def get_all_providers() -> dict:
        return PROVIDERS

    @staticmethod
    def get_api_settings() -> dict:
        """Returns the settings needed to make API calls."""
        cfg = Config.load()
        provider = cfg.get("provider", "groq")
        provider_info = PROVIDERS.get(provider, {})

        base_url = cfg.get("base_url") or provider_info.get("base_url", "")
        model = cfg.get("model") or provider_info.get("default_model", "")

        return {
            "provider": provider,
            "api_key": cfg.get("api_key", ""),
            "base_url": base_url,
            "model": model,
            "temperature": cfg.get("temperature", 0.7),
            "max_tokens": cfg.get("max_tokens", 2048),
        }
