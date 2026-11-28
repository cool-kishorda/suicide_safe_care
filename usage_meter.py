"""Process-wide OpenAI token metering (opt-in; used to measure real run cost).

install() patches the OpenAI SDK's chat-completion and embedding `create` methods (sync
and async) so every call made by this process, whether from the pipeline's own client,
LangChain or RAGAS, adds its reported token usage to a shared counter. Sync calls come
from the extraction/answering pipeline; async calls come from RAGAS scoring, so the two
stages can be costed separately.

Call install() before any OpenAI client is created, and report() at the end.
"""
import functools
import json
import threading
from collections import defaultdict

_lock = threading.Lock()
_usage = defaultdict(lambda: {"calls": 0, "prompt_tokens": 0, "completion_tokens": 0})
_installed = False

# USD per 1M tokens (input, output), OpenAI list prices; confirm on openai.com/api/pricing
# before reporting a cost.
PRICES = {
    "gpt-4o-mini": (0.15, 0.60),
    "text-embedding-3-small": (0.02, 0.0),
    "text-embedding-ada-002": (0.10, 0.0),
}


def _record(kind: str, stage: str, result, model_hint):
    obj = result
    if not hasattr(obj, "usage") and hasattr(obj, "parse"):
        try:  # raw-response wrappers (LangChain uses with_raw_response); parse() is cached
            obj = obj.parse()
        except Exception:
            return
    usage = getattr(obj, "usage", None)
    if usage is None:
        return
    model = getattr(obj, "model", None) or model_hint or "unknown"
    key = (stage, kind, str(model))
    with _lock:
        u = _usage[key]
        u["calls"] += 1
        u["prompt_tokens"] += getattr(usage, "prompt_tokens", 0) or 0
        u["completion_tokens"] += getattr(usage, "completion_tokens", 0) or 0


def _wrap_sync(fn, kind):
    @functools.wraps(fn)
    def wrapper(self, *args, **kwargs):
        result = fn(self, *args, **kwargs)
        _record(kind, "pipeline (sync)", result, kwargs.get("model"))
        return result
    return wrapper


def _wrap_async(fn, kind):
    @functools.wraps(fn)
    async def wrapper(self, *args, **kwargs):
        result = await fn(self, *args, **kwargs)
        _record(kind, "ragas (async)", result, kwargs.get("model"))
        return result
    return wrapper


def install():
    global _installed
    if _installed:
        return
    from openai.resources.chat.completions import AsyncCompletions, Completions
    from openai.resources.embeddings import AsyncEmbeddings, Embeddings
    Completions.create = _wrap_sync(Completions.create, "chat")
    AsyncCompletions.create = _wrap_async(AsyncCompletions.create, "chat")
    Embeddings.create = _wrap_sync(Embeddings.create, "embedding")
    AsyncEmbeddings.create = _wrap_async(AsyncEmbeddings.create, "embedding")
    _installed = True


def _price(model: str):
    for name, p in PRICES.items():
        if model.startswith(name):
            return p
    return None


def report(path: str = None) -> dict:
    rows, total = [], 0.0
    with _lock:
        items = sorted(_usage.items())
    for (stage, kind, model), u in items:
        p = _price(model)
        cost = None if p is None else (u["prompt_tokens"] * p[0] + u["completion_tokens"] * p[1]) / 1e6
        total += cost or 0.0
        rows.append({"stage": stage, "kind": kind, "model": model, **u,
                     "cost_usd": None if cost is None else round(cost, 5)})
    out = {"rows": rows, "total_cost_usd": round(total, 5),
           "prices_per_1M_tokens": PRICES,
           "note": "Token counts as reported by the API; costs use the PRICES table above."}
    if path:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(out, f, indent=2)
    return out
