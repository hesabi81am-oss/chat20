"""Flat deployment core for GitHub/Railway uploads that cannot preserve folders.

The canonical development modules live under ``barsan_core/``. This file keeps
the production release self-contained so Railway never depends on that folder
being present in the Docker build context.
"""

from __future__ import annotations

import ast
import copy
import re
import threading
import time
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, getcontext
from typing import Any, Callable, Generic, Hashable, TypeVar

K = TypeVar("K", bound=Hashable)
V = TypeVar("V")


@dataclass(frozen=True)
class CacheStats:
    hits: int
    misses: int
    evictions: int
    size: int


class LruTtlCache(Generic[K, V]):
    """Process-local thread-safe LRU/TTL cache backed by copied values."""

    def __init__(self, max_size: int = 2_000, ttl_seconds: float = 300.0) -> None:
        self.max_size = max(1, int(max_size))
        self.ttl_seconds = max(0.05, float(ttl_seconds))
        self._items: OrderedDict[K, tuple[float, V]] = OrderedDict()
        self._lock = threading.RLock()
        self._hits = 0
        self._misses = 0
        self._evictions = 0

    def get(self, key: K) -> V | None:
        now = time.monotonic()
        with self._lock:
            item = self._items.get(key)
            if item is None:
                self._misses += 1
                return None
            expires_at, value = item
            if expires_at <= now:
                self._items.pop(key, None)
                self._misses += 1
                return None
            self._items.move_to_end(key)
            self._hits += 1
            return copy.deepcopy(value)

    def set(self, key: K, value: V, ttl_seconds: float | None = None) -> None:
        ttl = self.ttl_seconds if ttl_seconds is None else max(0.05, float(ttl_seconds))
        with self._lock:
            self._items[key] = (time.monotonic() + ttl, copy.deepcopy(value))
            self._items.move_to_end(key)
            while len(self._items) > self.max_size:
                self._items.popitem(last=False)
                self._evictions += 1

    def pop(self, key: K) -> None:
        with self._lock:
            self._items.pop(key, None)

    def clear(self) -> None:
        with self._lock:
            self._items.clear()

    def stats(self) -> CacheStats:
        with self._lock:
            return CacheStats(self._hits, self._misses, self._evictions, len(self._items))


getcontext().prec = 50
_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
_OPERATORS = str.maketrans({"×": "*", "÷": "/", "−": "-", "—": "-", "–": "-", "٫": ".", "٬": ""})


def normalize_expression(value: str) -> str:
    expression = str(value or "").translate(_DIGITS).translate(_OPERATORS)
    expression = expression.replace(",", "")
    expression = re.sub(r"(?<=\d)\s+(?=\d)", "", expression)
    return expression.strip()


def _eval_math(node: ast.AST) -> Decimal:
    if isinstance(node, ast.Expression):
        return _eval_math(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
        return Decimal(str(node.value))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        value = _eval_math(node.operand)
        return value if isinstance(node.op, ast.UAdd) else -value
    if isinstance(node, ast.BinOp):
        left, right = _eval_math(node.left), _eval_math(node.right)
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if isinstance(node.op, ast.Div):
            if right == 0:
                raise ZeroDivisionError("تقسیم بر صفر مجاز نیست.")
            return left / right
        if isinstance(node.op, ast.Mod):
            if right == 0:
                raise ZeroDivisionError("باقی‌مانده تقسیم بر صفر تعریف نشده است.")
            return left % right
        if isinstance(node.op, ast.Pow):
            if right != right.to_integral_value() or abs(int(right)) > 20:
                raise ValueError("توان باید یک عدد صحیح بین منفی ۲۰ و ۲۰ باشد.")
            return left ** int(right)
    raise ValueError("عبارت ریاضی نامعتبر است.")


def safe_calculate(expression: str) -> Decimal:
    normalized = normalize_expression(expression).replace("^", "**")
    if len(normalized) > 220 or not re.fullmatch(r"[0-9+\-*/().%\s]+", normalized):
        raise ValueError("عبارت فقط باید شامل عدد، پرانتز و عملگرهای استاندارد باشد.")
    return _eval_math(ast.parse(normalized, mode="eval"))


def format_decimal(value: Decimal) -> str:
    if value == value.to_integral_value():
        return f"{int(value):,}"
    text = format(value.normalize(), "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _number(value: str) -> str:
    return normalize_expression(value).replace(" ", "")


def calculate_from_question(question: str) -> tuple[str, Decimal, str] | None:
    normalized = normalize_expression(question)
    number = r"[-+]?\d+(?:\.\d+)?"
    match = re.search(rf"({number})\s*درصد\s*(?:از|ِ)\s*({number})", normalized)
    if match:
        percent, base = _number(match.group(1)), _number(match.group(2))
        expression = f"({base}*{percent})/100"
        return f"{percent}% از {base}", safe_calculate(expression), "درصد"
    match = re.search(rf"({number})\s*(?:با|به همراه)\s*({number})\s*درصد\s*(افزایش|کاهش)", normalized)
    if match:
        base, percent, direction = _number(match.group(1)), _number(match.group(2)), match.group(3)
        sign = "+" if direction == "افزایش" else "-"
        expression = f"{base}{sign}({base}*{percent}/100)"
        return f"{base} با {percent}% {direction}", safe_calculate(expression), direction
    candidates = re.findall(
        r"(?<!\w)([-+]?\d+(?:\.\d+)?(?:\s*(?:\*\*|[+\-*/%^])\s*[-+]?\d+(?:\.\d+)?)+(?:\s*(?:\*\*|[+\-*/%^])\s*[-+]?\d+(?:\.\d+)?)*)",
        normalized,
    )
    if not candidates:
        return None
    expression = max(candidates, key=len).strip()
    if len(re.findall(number, expression)) < 2:
        return None
    return expression, safe_calculate(expression), "محاسبه"


@dataclass(frozen=True)
class ProviderRequest:
    url: str
    headers: dict[str, str]
    params: dict[str, str] | None
    payload: dict[str, Any]


def _path_get(value: Any, path: str, default: Any = None) -> Any:
    current = value
    for part in (path or "").split("."):
        if not part:
            continue
        if isinstance(current, list):
            try:
                current = current[int(part)]
            except (ValueError, IndexError):
                return default
        elif isinstance(current, dict):
            current = current.get(part, default)
        else:
            return default
    return current


def build_provider_request(
    *, protocol: str, base_url: str, path: str, api_key: str, model: str,
    messages: list[dict[str, str]], max_tokens: int, temperature: float,
    token_parameter: str = "max_tokens", auth_header: str = "Authorization",
    auth_scheme: str = "Bearer", extra_headers: dict[str, str] | None = None,
    send_temperature: bool = True,
) -> ProviderRequest:
    protocol = (protocol or "openai").strip().lower()
    headers = {"Content-Type": "application/json", **(extra_headers or {})}
    base = base_url.rstrip("/")
    if protocol in {"openai", "openai_compatible", "azure"}:
        headers[auth_header or ("api-key" if protocol == "azure" else "Authorization")] = f"{auth_scheme} {api_key}".strip() if auth_scheme else api_key
        payload: dict[str, Any] = {"model": model, "messages": messages, token_parameter: max_tokens, "stream": False}
        if send_temperature:
            payload["temperature"] = temperature
        return ProviderRequest(f"{base}/{path.lstrip('/')}", headers, None, payload)
    if protocol == "anthropic":
        headers.update({"x-api-key": api_key, "anthropic-version": headers.get("anthropic-version", "2023-06-01")})
        system = "\n\n".join(item.get("content", "") for item in messages if item.get("role") == "system")
        conversation = [{"role": item.get("role", "user"), "content": item.get("content", "")} for item in messages if item.get("role") != "system"]
        payload = {"model": model, "messages": conversation, "max_tokens": max_tokens}
        if system:
            payload["system"] = system
        if send_temperature:
            payload["temperature"] = temperature
        return ProviderRequest(f"{base}/{(path or '/v1/messages').lstrip('/')}", headers, None, payload)
    if protocol == "gemini":
        prompt = "\n\n".join(f"{item.get('role', 'user')}: {item.get('content', '')}" for item in messages)
        generation: dict[str, Any] = {"maxOutputTokens": max_tokens}
        if send_temperature:
            generation["temperature"] = temperature
        payload = {"contents": [{"role": "user", "parts": [{"text": prompt}]}], "generationConfig": generation}
        endpoint = path or f"/v1beta/models/{model}:generateContent"
        return ProviderRequest(f"{base}/{endpoint.lstrip('/')}", headers, {"key": api_key}, payload)
    headers[auth_header] = f"{auth_scheme} {api_key}".strip() if auth_scheme else api_key
    payload = {"model": model, "messages": messages, token_parameter: max_tokens}
    if send_temperature:
        payload["temperature"] = temperature
    return ProviderRequest(f"{base}/{path.lstrip('/')}", headers, None, payload)


def parse_provider_response(
    protocol: str, data: dict[str, Any], *, text_path: str = "",
    prompt_tokens_path: str = "", output_tokens_path: str = "",
    total_tokens_path: str = "", finish_reason_path: str = "",
) -> tuple[str, dict[str, int], str]:
    protocol = (protocol or "openai").strip().lower()
    if text_path:
        answer = str(_path_get(data, text_path, "") or "").strip()
        prompt = int(_path_get(data, prompt_tokens_path, 0) or 0) if prompt_tokens_path else 0
        output = int(_path_get(data, output_tokens_path, 0) or 0) if output_tokens_path else 0
        total = int(_path_get(data, total_tokens_path, 0) or prompt + output) if total_tokens_path else prompt + output
        finish = str(_path_get(data, finish_reason_path, "stop") or "stop") if finish_reason_path else "stop"
        return answer, {"prompt_tokens": prompt, "output_tokens": output, "total_tokens": total}, finish.lower()
    if protocol == "anthropic":
        answer = "\n".join(str(part.get("text") or "") for part in data.get("content", []) if isinstance(part, dict)).strip()
        usage = data.get("usage") or {}
        prompt, output = int(usage.get("input_tokens") or 0), int(usage.get("output_tokens") or 0)
        return answer, {"prompt_tokens": prompt, "output_tokens": output, "total_tokens": prompt + output}, str(data.get("stop_reason") or "stop").lower()
    if protocol == "gemini":
        candidate = (data.get("candidates") or [{}])[0]
        answer = "\n".join(str(part.get("text") or "") for part in candidate.get("content", {}).get("parts", []) if part.get("text")).strip()
        usage = data.get("usageMetadata") or {}
        prompt, output = int(usage.get("promptTokenCount") or 0), int(usage.get("candidatesTokenCount") or 0)
        total = int(usage.get("totalTokenCount") or prompt + output)
        return answer, {"prompt_tokens": prompt, "output_tokens": output, "total_tokens": total}, str(candidate.get("finishReason") or "stop").lower()
    choice = (data.get("choices") or [{}])[0]
    message = choice.get("message") or {}
    raw = message.get("content") if isinstance(message, dict) else choice.get("text")
    if isinstance(raw, list):
        answer = "\n".join(str(part.get("text") or part.get("content") or "") for part in raw if isinstance(part, dict)).strip()
    else:
        answer = str(raw or choice.get("text") or "").strip()
    usage = data.get("usage") or {}
    prompt = int(usage.get("prompt_tokens") or usage.get("input_tokens") or 0)
    output = int(usage.get("completion_tokens") or usage.get("output_tokens") or 0)
    total = int(usage.get("total_tokens") or prompt + output)
    return answer, {"prompt_tokens": prompt, "output_tokens": output, "total_tokens": total}, str(choice.get("finish_reason") or "stop").lower()


def _topic_from_message(message: str) -> str:
    clean = re.sub(r"\s+", " ", message).strip(" .،؛:!?؟")
    labelled = re.search(r"(?:موضوع|عنوان)\s*[:：]\s*([^\n،؛]{2,160})", clean, flags=re.IGNORECASE)
    if labelled:
        return labelled.group(1).strip()[:160]
    first_clause = re.split(r"\s+(?:این است که|عبارت است از|باید|نباید|می‌شود|میشود|است|هست|برابر است با)\s+", clean, maxsplit=1)[0]
    first_clause = re.sub(r"^(?:آموزش|قانون|قاعده|دستور|پاسخ)\s*[:：-]?\s*", "", first_clause).strip()
    return (" ".join(first_clause.split()[:14]) or clean[:100])[:160]


def parse_training_locally(
    message: str, effective_from: str | None,
    infer_effective_date: Callable[[str, str | None], str] | None = None,
) -> dict[str, str]:
    clean = re.sub(r"[ \t]+", " ", str(message or "")).strip()
    if not clean:
        raise ValueError("متن آموزش خالی است.")
    effective = infer_effective_date(clean, effective_from) if infer_effective_date else effective_from or datetime.now(timezone.utc).isoformat()
    return {"topic": _topic_from_message(clean), "answer": clean, "effective_from": effective}
