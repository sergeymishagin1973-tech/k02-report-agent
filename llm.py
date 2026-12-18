# -*- coding: utf-8 -*-
"""
K02 — LLM-слой. Два бэкенда, одна функция ask().

  GigaChat API (Сбер) — основной: для хостинга и портфолио.
      Ключ: developers.sber.ru → проект GigaChat API → «Получить ключ».
      Секрет/переменная: GIGACHAT_KEY (строка Base64 из личного кабинета).
      Модель: GIGACHAT_MODEL (по умолчанию «GigaChat» = Lite).

  Ollama — локальный вариант: модель крутится на своём компьютере.
      Переменные: OLLAMA_URL (по умолчанию http://localhost:11434),
                  OLLAMA_MODEL (по умолчанию qwen2.5:7b).

LLM получает только «пакет фактов» — готовые числа. Считать его не просим.
"""
from __future__ import annotations

import os
import time
import uuid
import warnings

import requests

warnings.filterwarnings("ignore")   # GigaChat: сертификат Минцифры → verify=False

DEFAULT_OAUTH = "https://ngw.devices.sberbank.ru:9443/api/v2/oauth"
DEFAULT_CHAT = "https://gigachat.devices.sberbank.ru/api/v1/chat/completions"
DEFAULT_SCOPE = "GIGACHAT_API_PERS"
DEFAULT_OLLAMA = "http://localhost:11434"


class LLMError(RuntimeError):
    pass


# ------------------------------------------------------------------ промпты

SYSTEM_ANALYST = """Ты — аналитик продаж. Тебе дают «пакет фактов» — готовые числа из отчёта.
Правила:
1. Используй только числа из пакета фактов. Не придумывай чисел и не пересчитывай.
2. Если для вывода не хватает данных — скажи об этом прямо.
3. Если месяц помечен «неполный» — не называй его падением; для сравнения используй «сравнимое окно».
4. Не делай выводов, которых нет в фактах.
5. Пиши по-русски, коротко, без воды.

Ответь строго в таком виде:
**Главное** — 2–4 пункта
**Что проверить** — 1–3 пункта
**Осторожно** — 1–2 пункта"""

SYSTEM_CHAT = """Ты — аналитик, отвечающий на вопросы по отчёту о продажах.
Отвечай только по «пакету фактов» из сообщения пользователя.
Если ответа в пакете нет — так и скажи: «в отчёте этого нет».
Не придумывай чисел. Пиши по-русски, коротко, по делу."""


# ------------------------------------------------------------------ GigaChat

_token_cache: dict = {"token": None, "exp": 0.0}


def gigachat_token(key: str) -> str:
    """OAuth-токен GigaChat (живёт ~30 минут — кэшируем)."""
    now = time.time()
    if _token_cache["token"] and now < _token_cache["exp"] - 60:
        return _token_cache["token"]

    url = os.getenv("GIGACHAT_OAUTH_URL", DEFAULT_OAUTH)
    r = requests.post(
        url,
        headers={
            "Authorization": f"Basic {key}",
            "RqUID": str(uuid.uuid4()),
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        },
        data={"scope": os.getenv("GIGACHAT_SCOPE", DEFAULT_SCOPE)},
        verify=False,
        timeout=30,
    )
    if r.status_code >= 400:
        raise LLMError(f"GigaChat OAuth {r.status_code}: {r.text[:200]}")
    j = r.json()
    _token_cache["token"] = j["access_token"]
    _token_cache["exp"] = float(j.get("expires_at", 0)) / 1000.0
    return _token_cache["token"]


def ask_gigachat(system: str, user: str, key: str, model: str | None = None,
                 temperature: float = 0.3, max_tokens: int = 1500) -> str:
    token = gigachat_token(key)
    url = os.getenv("GIGACHAT_CHAT_URL", DEFAULT_CHAT)
    model = model or os.getenv("GIGACHAT_MODEL", "GigaChat")
    r = requests.post(
        url,
        headers={"Authorization": f"Bearer {token}",
                 "Content-Type": "application/json",
                 "Accept": "application/json"},
        json={
            "model": model,
            "messages": [{"role": "system", "content": system},
                         {"role": "user", "content": user}],
            "temperature": temperature,
            "max_tokens": max_tokens,
        },
        verify=False,
        timeout=120,
    )
    if r.status_code >= 400:
        raise LLMError(f"GigaChat {r.status_code}: {r.text[:200]}")
    return r.json()["choices"][0]["message"]["content"]


# ------------------------------------------------------------------ Ollama

def ask_ollama(system: str, user: str, url: str | None = None,
               model: str | None = None, temperature: float = 0.3) -> str:
    url = (url or os.getenv("OLLAMA_URL", DEFAULT_OLLAMA)).rstrip("/")
    model = model or os.getenv("OLLAMA_MODEL", "qwen2.5:7b")
    r = requests.post(
        f"{url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "options": {"temperature": temperature},
            "messages": [{"role": "system", "content": system},
                         {"role": "user", "content": user}],
        },
        timeout=300,
    )
    if r.status_code >= 400:
        raise LLMError(f"Ollama {r.status_code}: {r.text[:200]}")
    return r.json()["message"]["content"]


# ------------------------------------------------------------------ общий вход

def llm_ready(gigachat_key: str | None = None, ollama_url: str | None = None) -> str | None:
    """Какой LLM доступен: 'gigachat' | 'ollama' | None."""
    if gigachat_key:
        return "gigachat"
    if ollama_url:
        return "ollama"
    return None


def ask(system: str, user: str, gigachat_key: str | None = None,
        ollama_url: str | None = None, model: str | None = None) -> str:
    """Один вход для обоих бэкендов."""
    if gigachat_key:
        return ask_gigachat(system, user, gigachat_key, model=model)
    if ollama_url:
        return ask_ollama(system, user, url=ollama_url)
    raise LLMError("LLM не подключён: нет ни GIGACHAT_KEY, ни OLLAMA_URL")
