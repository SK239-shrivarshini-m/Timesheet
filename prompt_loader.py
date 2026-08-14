"""
prompt_loader.py — Loads and routes prompts from prompts.yaml.

Usage:
    from prompt_loader import get_prompt

    # With schema injection (most extractors)
    prompt = get_prompt("hitachi", schema=json.dumps(OUTPUT_SCHEMA, indent=2))

    # Without schema (email parser, employee reranker)
    prompt = get_prompt("email_parser", subject=..., sender=..., body=..., today=...)
"""

import json
import os
from functools import lru_cache

import yaml

_YAML_PATH = os.path.join(os.path.dirname(__file__), "prompts.yaml")

# ── Client name → prompt key routing ─────────────────────────────────────────

_CLIENT_ROUTES = {
    # key fragments (lowercase) → prompt key
    "airtel ": "airtelbank",
    "schneider":   "sap",
    "quess":       "quess_singapore",
    "singapore":   "quess_singapore",
    "cognizant":   "cts",
    "cts":         "cts",
    "avaya":       "avaya",
    "cba":         "cba",
    "loreal":      "loreal",
    "l'oreal":     "loreal",
    "essilor":     "essilor",
    "gi-de":       "gide",
    "gieseck":     "gide",
    "fis":         "fis",
    "honeywell":   "honeywell_system",
    "hitachi":     "hitachi",
    "o2f":         "o2f",
    "jcpenney":    "jcpenney",
    "jcp":         "jcpenney",
    "jc penney":   "jcpenney",
    "j c penney":  "jcpenney",
    "unisys":      "unisys",
    "samsung":     "samsung",
    "sagility":    "sagility",
    "havells":     "havells",
    "fca":         "fca",
    "pca automobiles": "fca",
    "psa avtec":   "fca",
    "infovision":  "infovision",
    "crowley":     "infovision",
    "dxc":         "dxc",
    "fieldglass":  "dxc",
    "nomura":      "nomura",
    "virtusa":     "virtusa",
    "shell":       "shell",
    "vonage":      "vonage",
    "sopra":       "sopra_attendance",
    "sopra steria": "sopra_attendance",
    "greenrider":  "green_rider",
    "green rider": "green_rider",
    "robert bosch": "robert_bosh",
    "bosch":        "robert_bosh",
    "bgsw":         "robert_bosh",
    "consolidated analytics":   "consolidate",
    "blueyonder":  "unilever",
    "blue yonder": "unilever",
    "unilever":    "unilever",
    "jda":         "unilever",
    "unilever_body": "unilever_body",
    "bmc":         "bmc",
    "mobily":      "mobily",
    "mufg":        "mufg",
    "ab ":         "sap",
    "kpmg":        "sap",
}


@lru_cache(maxsize=1)
def _load_yaml() -> dict:
    with open(_YAML_PATH, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def get_prompt_key(client_name: str) -> str:
    """Return the prompt key for a given client name."""
    n = client_name.lower()
    for fragment, key in _CLIENT_ROUTES.items():
        if fragment in n:
            return key
    return "sap"  # default fallback


def get_prompt(key_or_client: str, **kwargs) -> str:
    """
    Load a prompt by key or client name and format with kwargs.

    Examples:
        get_prompt("hitachi", schema="...")
        get_prompt("HITACHI CONSULTING ...", schema="...")
        get_prompt("email_parser", subject="...", sender="...", body="...", today="2026-07-31")
    """
    data = _load_yaml()
    prompts = data.get("prompts", {})

    # Try direct key lookup first, then route by client name
    key = key_or_client if key_or_client in prompts else get_prompt_key(key_or_client)

    template = prompts.get(key)
    if not template:
        raise KeyError(f"No prompt found for key '{key}' (resolved from '{key_or_client}')")

    if kwargs:
        return template.format(**kwargs)
    return template


def list_prompt_keys() -> list[str]:
    """Return all available prompt keys."""
    return list(_load_yaml().get("prompts", {}).keys())
