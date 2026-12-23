from __future__ import annotations

import json
import re
from typing import Optional

import requests

from app.models import AIConfig, CheckoffDocument


SYSTEM_PROMPT = """You are a Senior Regulatory Compliance Engineer.
You will be given JSON clauses extracted from a regulatory law, ordinance, or technical standard.
Your job is to refine and/or translate them into clean, verifiable compliance checkoff items.
Rules:
1. Preserve exact clause_id numbers.
2. Keep requirements atomic and verifiable.
3. Return ONLY valid JSON matching the exact input schema (list of chapters -> sections -> clauses -> items).
"""


def _call_gemini(prompt: str, api_key: str, model: str = "gemini-2.5-flash") -> str:
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    payload = {
        "contents": [{"parts": [{"text": f"{SYSTEM_PROMPT}\n\n{prompt}"}]}],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }
    resp = requests.post(url, json=payload, timeout=90)
    resp.raise_for_status()
    data = resp.json()
    return data["candidates"][0]["content"]["parts"][0]["text"]


def _call_ollama(prompt: str, endpoint: str = "http://localhost:11434", model: str = "llama3.1") -> str:
    url = f"{endpoint.rstrip('/')}/api/chat"
    payload = {
        "model": model,
        "format": "json",
        "stream": False,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ],
    }
    resp = requests.post(url, json=payload, timeout=120)
    resp.raise_for_status()
    return resp.json()["message"]["content"]


def _call_azure_openai(prompt: str, endpoint: str, api_key: str, deployment: str) -> str:
    url = f"{endpoint.rstrip('/')}/openai/deployments/{deployment}/chat/completions?api-version=2024-10-21"
    headers = {"api-key": api_key, "Content-Type": "application/json"}
    payload = {
        "response_format": {"type": "json_object"},
        "temperature": 0.1,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ],
    }
    resp = requests.post(url, headers=headers, json=payload, timeout=90)
    resp.raise_for_status()
    return resp.json()["choices"][0]["message"]["content"]


def enhance_document_with_ai(doc: CheckoffDocument, ai_config: AIConfig) -> CheckoffDocument:
    """Optionally refine or translate extracted chapters using a $0 or enterprise LLM."""
    if ai_config.provider == "none":
        return doc

    task_instructions = (
        "Translate all requirement texts and titles cleanly into formal regulatory English while preserving exact clause numbers."
        if ai_config.translate_to_english
        else "Clean up any broken sentence fragments, ensure each item's `testable` boolean is accurately set (true only for verifiable normative obligations, false for pure stems/notes/definitions), and give each clause a concise descriptive title if generic."
    )

    # Process included chapters in bounded batches to stay within free-tier context limits
    updated_chapters = []
    for ch in doc.chapters:
        if not ch.included or ch.is_informational or not ch.sections:
            updated_chapters.append(ch)
            continue

        ch_json = ch.model_dump_json()
        prompt = f"Task: {task_instructions}\n\nReturn a single JSON object matching this chapter schema:\n{ch_json}"

        try:
            if ai_config.provider == "gemini":
                if not ai_config.api_key:
                    raise ValueError("Gemini API key is required for Gemini mode.")
                raw = _call_gemini(prompt, ai_config.api_key, ai_config.model or "gemini-2.5-flash")
            elif ai_config.provider == "ollama":
                raw = _call_ollama(
                    prompt,
                    endpoint=ai_config.endpoint or "http://localhost:11434",
                    model=ai_config.model or "llama3.1",
                )
            elif ai_config.provider == "azure_openai":
                if not (ai_config.endpoint and ai_config.api_key and ai_config.model):
                    raise ValueError("Azure OpenAI requires endpoint, api_key, and deployment name.")
                raw = _call_azure_openai(prompt, ai_config.endpoint, ai_config.api_key, ai_config.model)
            else:
                updated_chapters.append(ch)
                continue

            # Strip accidental markdown fences
            cleaned = re.sub(r"^```json\s*|\s*```$", "", raw.strip())
            parsed = json.loads(cleaned)
            updated_chapters.append(type(ch).model_validate(parsed))
        except Exception:
            # Graceful fallback: never lose deterministic verbatim extraction if free-tier rate-limits
            updated_chapters.append(ch)

    doc.chapters = updated_chapters
    doc.parser_mode = f"hybrid_{ai_config.provider}"
    return doc
